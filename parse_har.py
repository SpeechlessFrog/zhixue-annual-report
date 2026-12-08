import base64
import json
import sys
from pathlib import Path
from urllib.parse import parse_qs, urlparse

BASE_DIR = Path(__file__).resolve().parent
HAR_CANDIDATES = [
    BASE_DIR / "www.zhixue.com.har",
    BASE_DIR / "zhixue.har",
]
CAPTURED_FILE = BASE_DIR / "captured_apis.json"
AUTH_FILE = BASE_DIR / "auth.json"


def configure_console_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def find_har_file() -> Path:
    for candidate in HAR_CANDIDATES:
        if candidate.exists():
            return candidate
    hars = sorted(BASE_DIR.glob("*.har"), key=lambda p: p.stat().st_mtime, reverse=True)
    if hars:
        return hars[0]
    raise FileNotFoundError("未找到 .har 文件")


def headers_to_dict(headers_list: list[dict]) -> dict[str, str]:
    result: dict[str, str] = {}
    for item in headers_list or []:
        name = item.get("name", "")
        value = item.get("value", "")
        if not name or name.startswith(":"):
            continue
        if name in result:
            result[name] = f"{result[name]}; {value}"
        else:
            result[name] = value
    return result


def parse_post_data(post_data_obj: dict | None) -> tuple[str | None, object]:
    if not post_data_obj:
        return None, None
    text = post_data_obj.get("text")
    params = post_data_obj.get("params")
    if text:
        stripped = text.strip()
        if stripped.startswith(("{", "[")):
            try:
                return text, json.loads(stripped)
            except Exception:
                pass
        if "=" in text and "\n" not in text:
            try:
                raw = parse_qs(text, keep_blank_values=True)
                if raw:
                    return text, {k: v[0] if len(v) == 1 else v for k, v in raw.items()}
            except Exception:
                pass
        return text, text
    if params:
        parsed = {}
        for p in params:
            k = p.get("name", "")
            v = p.get("value", "")
            parsed[k] = v
        return None, parsed
    return None, None


def decode_response_text(content: dict) -> str:
    text = content.get("text") or ""
    if not text:
        return ""
    if content.get("encoding") == "base64":
        try:
            return base64.b64decode(text).decode("utf-8", errors="replace")
        except Exception:
            return ""
    return text


def summarize_json(obj: object) -> str:
    if isinstance(obj, dict):
        keys = list(obj.keys())[:8]
        parts = []
        for k in keys:
            v = obj[k]
            if isinstance(v, list):
                parts.append(f"{k}:list[{len(v)}]")
            elif isinstance(v, dict):
                subkeys = list(v.keys())[:4]
                parts.append(f"{k}:dict({','.join(subkeys)})")
            elif isinstance(v, str):
                s = v.replace("\n", " ")[:30]
                parts.append(f"{k}={s!r}")
            else:
                parts.append(f"{k}={v!r}")
        if len(obj) > 8:
            parts.append(f"...+{len(obj)-8}")
        return "{" + ", ".join(parts) + "}"
    if isinstance(obj, list):
        return f"list[{len(obj)}]"
    return repr(obj)[:80]


def main() -> None:
    configure_console_encoding()
    har_path = find_har_file()
    print(f"正在解析 HAR: {har_path.name} ({har_path.stat().st_size / 1024 / 1024:.2f} MB)")

    har_data = json.loads(har_path.read_text(encoding="utf-8"))
    entries = har_data.get("log", {}).get("entries", [])
    print(f"HAR 总请求数: {len(entries)}")

    captured: list[dict] = []
    cookie_map: dict[str, dict] = {}
    auth_header_samples: dict[str, str] = {}

    for entry in entries:
        req = entry.get("request", {})
        resp = entry.get("response", {})
        url = req.get("url", "")
        method = req.get("method", "GET")
        resource_type = (entry.get("_resourceType") or "").lower()

        req_headers = headers_to_dict(req.get("headers", []))
        resp_headers = headers_to_dict(resp.get("headers", []))

        # Collect cookies/auth headers from zhixue.com requests
        parsed_url = urlparse(url)
        if "zhixue.com" in (parsed_url.hostname or ""):
            for c in req.get("cookies", []):
                cname = c.get("name")
                cval = c.get("value")
                if cname:
                    cookie_map[cname] = {
                        "name": cname,
                        "value": cval,
                        "domain": ".zhixue.com",
                        "path": "/",
                    }
            for hname, hval in req_headers.items():
                hl = hname.lower()
                if hl in ("cookie", "authorization", "token", "x-token", "xtoken", "zhixue-token"):
                    if hval:
                        auth_header_samples[hname] = hval

        if method.upper() == "OPTIONS":
            continue

        content = resp.get("content", {})
        mime = (content.get("mimeType") or resp_headers.get("content-type") or "").lower()
        text = decode_response_text(content).strip()
        if not text:
            continue

        is_xhr_or_fetch = resource_type in ("xhr", "fetch", "")
        looks_like_json = "json" in mime or text.startswith(("{", "["))
        if not (is_xhr_or_fetch and looks_like_json):
            continue

        # Skip static .json assets like translations/manifests unless zhixue api
        if parsed_url.path.endswith((".js", ".css", ".png", ".jpg", ".svg", ".woff2")):
            continue

        try:
            resp_json = json.loads(text)
        except Exception:
            continue

        raw_qs = parse_qs(parsed_url.query, keep_blank_values=True)
        query_params = {k: v[0] if len(v) == 1 else v for k, v in raw_qs.items()}
        post_raw, post_parsed = parse_post_data(req.get("postData"))

        record = {
            "index": len(captured) + 1,
            "timestamp": entry.get("startedDateTime", ""),
            "method": method,
            "url": url,
            "host": parsed_url.hostname,
            "path": parsed_url.path,
            "query_params": query_params,
            "resource_type": resource_type or "unknown",
            "status": resp.get("status"),
            "request_headers": req_headers,
            "post_data_raw": post_raw,
            "post_data_parsed": post_parsed,
            "response_headers": resp_headers,
            "response_json": resp_json,
        }
        captured.append(record)

    CAPTURED_FILE.write_text(
        json.dumps(captured, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    auth_payload = {
        "cookies": list(cookie_map.values()),
        "auth_headers_found": list(auth_header_samples.keys()),
        "has_cookie": bool(cookie_map) or any(k.lower() == "cookie" for k in auth_header_samples),
        "raw_auth_headers": auth_header_samples,
    }
    AUTH_FILE.write_text(
        json.dumps(auth_payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print(f"已提取 JSON 接口数: {len(captured)} -> {CAPTURED_FILE.name}")
    print(
        f"Cookie 数量: {len(cookie_map)}, 敏感认证头: {list(auth_header_samples.keys())} -> {AUTH_FILE.name}"
    )
    print("\n--- 捕获的 JSON 接口汇总 ---")
    for rec in captured:
        qkeys = list(rec["query_params"].keys())
        pkeys = list(rec["post_data_parsed"].keys()) if isinstance(rec["post_data_parsed"], dict) else []
        params_desc = []
        if qkeys:
            params_desc.append(f"Q:{','.join(qkeys)}")
        if pkeys:
            params_desc.append(f"P:{','.join(pkeys)}")
        param_str = f" [{' | '.join(params_desc)}]" if params_desc else ""
        print(
            f"#{rec['index']:02d} [{rec['resource_type']}] {rec['method']} {rec['status']} "
            f"{rec['host']}{rec['path']}{param_str}"
        )
        print(f"    -> {summarize_json(rec['response_json'])}")


if __name__ == "__main__":
    main()
