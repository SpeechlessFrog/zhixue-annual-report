import asyncio
import json
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from playwright.async_api import Response, async_playwright

BASE_DIR = Path(__file__).resolve().parent
CAPTURED_FILE = BASE_DIR / "captured_apis.json"
AUTH_FILE = BASE_DIR / "auth.json"
START_URL = "https://www.zhixue.com/"


def configure_console_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def parse_query_params(url: str) -> dict:
    parsed = urlparse(url)
    raw = parse_qs(parsed.query, keep_blank_values=True)
    return {k: v[0] if len(v) == 1 else v for k, v in raw.items()}


def parse_post_data(post_data: str | None) -> object:
    if not post_data:
        return None
    stripped = post_data.strip()
    if stripped.startswith(("{", "[")):
        try:
            return json.loads(stripped)
        except Exception:
            pass
    if "=" in post_data and "\n" not in post_data:
        try:
            raw = parse_qs(post_data, keep_blank_values=True)
            if raw:
                return {k: v[0] if len(v) == 1 else v for k, v in raw.items()}
        except Exception:
            pass
    return post_data


def save_captured(records: list[dict]) -> None:
    tmp_path = CAPTURED_FILE.with_suffix(".json.tmp")
    tmp_path.write_text(
        json.dumps(records, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    tmp_path.replace(CAPTURED_FILE)


async def main() -> None:
    configure_console_encoding()

    captured_records: list[dict] = []
    pending_tasks: set[asyncio.Task] = set()
    save_lock = asyncio.Lock()

    async def process_response(response: Response) -> None:
        request = response.request
        if request.resource_type not in ("xhr", "fetch"):
            return
        if request.method.upper() == "OPTIONS":
            return

        try:
            text = await response.text()
        except Exception:
            return

        if not text:
            return

        stripped = text.strip()
        content_type = (response.headers.get("content-type") or "").lower()
        looks_like_json = "json" in content_type or stripped.startswith(("{", "["))
        if not looks_like_json:
            return

        try:
            response_json = json.loads(stripped)
        except Exception:
            return

        try:
            req_headers = await request.all_headers()
        except Exception:
            req_headers = dict(request.headers)

        try:
            resp_headers = await response.all_headers()
        except Exception:
            resp_headers = dict(response.headers)

        raw_post_data = request.post_data
        record = {
            "index": len(captured_records) + 1,
            "timestamp": datetime.now().isoformat(timespec="seconds"),
            "method": request.method,
            "url": request.url,
            "query_params": parse_query_params(request.url),
            "resource_type": request.resource_type,
            "status": response.status,
            "request_headers": req_headers,
            "post_data_raw": raw_post_data,
            "post_data_parsed": parse_post_data(raw_post_data),
            "response_headers": resp_headers,
            "response_json": response_json,
        }

        async with save_lock:
            record["index"] = len(captured_records) + 1
            captured_records.append(record)
            save_captured(captured_records)
            short_url = request.url.split("?")[0]
            print(
                f"[捕获 #{record['index']}] {request.method} {response.status} {short_url}",
                flush=True,
            )

    def on_response(response: Response) -> None:
        task = asyncio.create_task(process_response(response))
        pending_tasks.add(task)
        task.add_done_callback(pending_tasks.discard)

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=False,
            args=["--start-maximized"],
        )
        context = await browser.new_context(no_viewport=True)
        context.on("response", on_response)

        page = await context.new_page()
        print(f"正在打开智学网: {START_URL}", flush=True)
        try:
            await page.goto(START_URL, wait_until="domcontentloaded", timeout=60000)
        except Exception as exc:
            print(f"首页加载提示（可继续在浏览器操作）: {exc}", flush=True)

        print("\n" + "=" * 60, flush=True)
        print("浏览器已打开，请在浏览器窗口中手动完成以下操作：", flush=True)
        print("  1. 输入账号密码并通过验证码登录智学网", flush=True)
        print("  2. 进入【成绩 / 报告】页面（特别是高中历史相关考试列表）", flush=True)
        print("  3. 随便点开 1~2 场包含高中历史的考试详情页", flush=True)
        print("期间所有 XHR/Fetch 返回的 JSON 请求都会实时保存到 captured_apis.json", flush=True)
        print("=" * 60, flush=True)
        print("操作完成后，请回到终端按【回车键】保存登录状态并关闭浏览器...", flush=True)

        try:
            await asyncio.to_thread(sys.stdin.readline)
        except KeyboardInterrupt:
            print("\n收到中断信号，正在保存当前数据...", flush=True)

        if pending_tasks:
            await asyncio.gather(*list(pending_tasks), return_exceptions=True)

        async with save_lock:
            save_captured(captured_records)

        try:
            await context.storage_state(path=str(AUTH_FILE))
            print(f"已保存登录状态到: {AUTH_FILE}", flush=True)
        except Exception as exc:
            print(f"保存登录状态失败（请确认浏览器未提前手动关闭）: {exc}", flush=True)

        print(f"共捕获 {len(captured_records)} 条 JSON 接口记录，已保存到: {CAPTURED_FILE}", flush=True)

        try:
            await browser.close()
        except Exception:
            pass


if __name__ == "__main__":
    asyncio.run(main())
