import argparse
import base64
import hashlib
import io
import json
import math
import sys
import threading
import time
import uuid
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import numpy as np
import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image

BASE_DIR = Path(__file__).resolve().parent
AUTH_FILE = BASE_DIR / "auth.json"
RAW_CACHE_FILE = BASE_DIR / "raw_export_data.json"
EXCEL_FILE = BASE_DIR / "智学网全部历史成绩总表.xlsx"

BASE_URL = "https://www.zhixue.com"
AUTH_SECRET = "iflytek!@#123student"
AUTH_BIZ_CODE = "0001"

PREFERRED_SUBJECT_ORDER = [
    "语文",
    "数学",
    "英语",
    "物理",
    "化学",
    "生物学",
    "生物",
    "历史",
    "政治",
    "思想政治",
    "地理",
    "技术",
    "通用技术",
    "信息技术",
    "理综",
    "文综",
]

# All bounds stored in unified TOP-DOWN rank percentile:
# 0.0 = #1 (best), 100.0 = last place (worst).
DEFAULT_TOP_DOWN_BOUNDS: dict[str, tuple[float, float]] = {
    "A1": (0.0, 1.0),
    "A2": (1.0, 3.0),
    "A3": (3.0, 6.0),
    "A4": (6.0, 10.0),
    "A5": (10.0, 15.0),
    "B1": (15.0, 22.0),
    "B2": (22.0, 30.0),
    "B3": (30.0, 39.0),
    "B4": (39.0, 47.0),
    "B5": (47.0, 50.0),
    "C1": (50.0, 59.0),
    "C2": (59.0, 67.0),
    "C3": (67.0, 75.0),
    "C4": (75.0, 80.0),
    "C5": (80.0, 84.0),
    "D1": (84.0, 89.0),
    "D2": (89.0, 99.0),
    "E": (99.0, 100.0),
    # 5-tier system (Zhixuewang returns bottom-up [85,100]..[0,40]; normalized to top-down here)
    "A等": (0.0, 15.0),
    "B等": (15.0, 30.0),
    "C等": (30.0, 40.0),
    "D等": (40.0, 60.0),
    "E等": (60.0, 100.0),
}


def configure_console_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def ts_ms_to_date(ts_ms: int | str | None) -> str:
    if not ts_ms:
        return ""
    try:
        val = int(ts_ms)
        if val > 1e12:
            val /= 1000.0
        return datetime.fromtimestamp(val).strftime("%Y-%m-%d")
    except Exception:
        return ""


def normalize_level_list(level_list: list[dict] | None) -> dict[str, tuple[float, float]]:
    """
    Convert a Zhixuewang levelList into unified top-down rank percentiles (0=best, 100=worst).
    Handles both:
      - 18-tier top-down: A1=[0,1], ..., E=[99,100]
      - 5-tier bottom-up: A等=[85,100], ..., E等=[0,40] -> flipped to A等=[0,15], ..., E等=[60,100]
    """
    raw: dict[str, tuple[float, float]] = {}
    if not isinstance(level_list, list):
        return raw
    for item in level_list:
        if not isinstance(item, dict):
            continue
        name = item.get("name")
        low = item.get("lowBound")
        high = item.get("upperBound")
        if name and low is not None and high is not None:
            raw[str(name)] = (float(low), float(high))
    if not raw:
        return raw

    # Detect bottom-up scale (e.g. A等 has lowBound >= 50 or E等 has upperBound <= 50)
    is_bottom_up = any(
        (k.startswith("A") and v[0] >= 50.0) or (k.startswith("E") and v[1] <= 50.0)
        for k, v in raw.items()
    )
    if is_bottom_up:
        return {k: (round(100.0 - v[1], 4), round(100.0 - v[0], 4)) for k, v in raw.items()}
    return raw


def normalize_bounds_dict(raw_bounds: dict | None) -> dict[str, tuple[float, float]]:
    """Normalize a cached levelBounds dict that may mix top-down and bottom-up scales."""
    result = dict(DEFAULT_TOP_DOWN_BOUNDS)
    if not isinstance(raw_bounds, dict):
        return result
    for k, v in raw_bounds.items():
        if not isinstance(v, (list, tuple)) or len(v) != 2:
            continue
        low, high = float(v[0]), float(v[1])
        # Fix inverted bottom-up entries like A等=[85,100]..E等=[0,40]
        if k in ("A等", "B等", "C等", "D等", "E等") and (
            (k == "A等" and low >= 50.0)
            or (k == "B等" and low >= 50.0)
            or (k == "C等" and low >= 50.0)
            or (k == "D等" and low >= 40.0 and high <= 60.0)
            or (k == "E等" and low == 0.0 and high <= 50.0)
        ):
            result[k] = (round(100.0 - high, 4), round(100.0 - low, 4))
        else:
            result[k] = (low, high)
    return result


def level_sort_key(level: str, bounds_map: dict[str, tuple[float, float]]) -> tuple[float, float, str]:
    b = bounds_map.get(level)
    if b:
        return ((b[0] + b[1]) / 2.0, b[0], level)
    return (999.0, 999.0, level)


def decode_trend_image_positions(
    dim: dict,
    dim_bounds: dict[str, tuple[float, float]],
) -> dict[str, dict]:
    """
    Decode high-precision top-down percentiles from Zhixuewang's 2400x810 trendImage WebP.
    Returns {item_id: {"exact_top_pct": float, "source": "flagpole"|"dot_y"}}.
    """
    ti = dim.get("trendImage")
    data_list = dim.get("dataList") or []
    if not isinstance(ti, dict) or not ti.get("base64") or not data_list:
        return {}

    try:
        img = Image.open(io.BytesIO(base64.b64decode(ti["base64"]))).convert("RGB")
        arr = np.array(img)
    except Exception:
        return {}

    H, W, _ = arr.shape
    results: dict[str, dict] = {}
    selected_id = str(ti.get("selectedId") or "")

    # 1) Measure flagpole X along top horizontal bar (2400px wide => ~0.04% resolution!)
    bar_y = int(round(float(ti.get("barY", 0.0938)) * H))
    y_b0, y_b1 = max(0, bar_y - 4), min(H, bar_y + 5)
    bar_band = arr[y_b0:y_b1, :, :]
    non_white = np.any(bar_band < 245, axis=2)
    bar_xs = np.where(np.any(non_white, axis=0))[0]
    b_left = int(bar_xs[0]) if len(bar_xs) else 0
    b_right = int(bar_xs[-1]) if len(bar_xs) else (W - 1)

    flag_top_pct: float | None = None
    if bar_y > 10 and b_right > b_left + 100:
        flag_slice = arr[0 : max(1, bar_y - 5), :, :]
        teal = (
            (flag_slice[:, :, 1].astype(int) - flag_slice[:, :, 0].astype(int) > 30)
            & (flag_slice[:, :, 2].astype(int) - flag_slice[:, :, 0].astype(int) > 15)
        )
        col_counts = teal.sum(axis=0)
        if int(col_counts.max()) >= 15:
            pole_x = int(np.argmax(col_counts))
            flag_top_pct = (b_right - pole_x) / float(b_right - b_left) * 100.0

    # 2) Measure all dot Y positions inside the horizontal grid bands
    p_top = int(round(float(ti.get("plotTop", 0.242)) * H))
    p_bot = int(round(float(ti.get("plotBottom", 1.0)) * H))
    p_left = int(round(float(ti.get("plotLeft", 0.1)) * W))
    p_right = int(round(float(ti.get("plotRight", 0.9)) * W))

    sorted_levels = sorted(dim_bounds.items(), key=lambda kv: (kv[1][0], kv[1][1]))
    level_to_idx = {name: idx for idx, (name, _) in enumerate(sorted_levels)}
    M = len(sorted_levels)

    grid_centers: list[float] = []
    if p_bot > p_top + 50 and p_right > p_left + 50:
        mid_band = arr[p_top:p_bot, p_left:p_right, :]
        is_gray = (
            (np.abs(mid_band[:, :, 0].astype(int) - mid_band[:, :, 1].astype(int)) < 5)
            & (np.abs(mid_band[:, :, 1].astype(int) - mid_band[:, :, 2].astype(int)) < 5)
            & (mid_band[:, :, 0] > 200)
            & (mid_band[:, :, 0] < 248)
        )
        grid_ys = [p_top + int(y) for y in np.where(is_gray.mean(axis=1) > 0.55)[0]]
        merged: list[list[int]] = []
        for y in grid_ys:
            if not merged or y > merged[-1][-1] + 3:
                merged.append([y])
            else:
                merged[-1].append(y)
        grid_centers = [sum(g) / len(g) for g in merged]

    grid_offset = 1 if len(grid_centers) == M + 2 else (0 if len(grid_centers) == M + 1 else None)
    n = len(data_list)

    for i, item in enumerate(data_list):
        item_id = str(item.get("id") or "")
        level = str(item.get("level") or (item.get("improveBar") or {}).get("levelScale") or "")
        if not item_id or level not in dim_bounds:
            continue
        top_low, top_high = dim_bounds[level]

        # First try dot Y inside its known band
        dot_pct: float | None = None
        if grid_offset is not None and level in level_to_idx:
            band_i = level_to_idx[level]
            y_top = grid_centers[band_i + grid_offset]
            y_bot = grid_centers[band_i + grid_offset + 1]
            if y_bot > y_top + 2:
                y0 = max(p_top, int(math.floor(y_top)) - 14)
                y1 = min(H, int(math.ceil(y_bot)) + 14)
                if n > 1:
                    ex_x = p_left + (p_right - p_left) * (i / (n - 1))
                    x0, x1 = max(0, int(ex_x) - 16), min(W, int(ex_x) + 17)
                else:
                    x0, x1 = p_left, p_right

                patch = arr[y0:y1, x0:x1, :]
                is_orange = (patch[:, :, 0] > 200) & (patch[:, :, 1] > 100) & (patch[:, :, 2] < 80)
                is_cyan = (patch[:, :, 2] > 170) & (patch[:, :, 1] > 150) & (patch[:, :, 0] < 90)

                cy: float | None = None
                if int(is_orange.sum()) > 15:
                    cy = y0 + float(np.median(np.where(is_orange)[0]))
                elif int(is_cyan.sum()) > 15:
                    cy = y0 + float(np.median(np.where(is_cyan)[0]))

                if cy is not None:
                    frac = max(0.0, min(1.0, (cy - y_top) / (y_bot - y_top)))
                    dot_pct = top_low + frac * (top_high - top_low)

        # For the selected item, prefer flagpole X (higher precision) if consistent with band
        if item_id == selected_id and flag_top_pct is not None:
            if (top_low - 1.5) <= flag_top_pct <= (top_high + 1.5):
                clamped = max(top_low, min(top_high, flag_top_pct))
                results[item_id] = {
                    "exact_top_pct": round(clamped, 3),
                    "dot_top_pct": round(dot_pct, 3) if dot_pct is not None else None,
                    "source": "flagpole",
                }
                continue

        if dot_pct is not None:
            results[item_id] = {
                "exact_top_pct": round(dot_pct, 3),
                "source": "dot_y",
            }

    return results


def compute_rank_fields(
    entry: dict | None,
    bounds_map: dict[str, tuple[float, float]],
) -> tuple[str, float | None, str, int | None, int | None, str]:
    """
    Return:
      (level, exact_pct_ratio, pct_range_str, exact_rank_int, total_num, trend_tag)
    where exact_pct_ratio is 0.0..1.0 (for Excel 0.0% formatting).
    """
    if not isinstance(entry, dict) or not entry:
        return "", None, "", None, None, ""
    level = str(entry.get("level") or "")
    total_num = entry.get("statTotalNum") or entry.get("totalNum")
    total_int = int(total_num) if isinstance(total_num, (int, float)) and total_num > 0 else None
    trend_tag = str(entry.get("trend_tag") or "")

    bounds = bounds_map.get(level)
    pct_range = f"前{bounds[0]:g}%~{bounds[1]:g}%" if bounds else ""

    exact_top_pct = entry.get("exact_top_pct")
    if exact_top_pct is not None:
        pct_val = max(0.0, min(100.0, float(exact_top_pct)))
        pct_ratio = pct_val / 100.0
        est_rank = (
            max(1, min(total_int, int(round(pct_ratio * total_int))))
            if total_int
            else None
        )
        return level, pct_ratio, pct_range, est_rank, total_int, trend_tag

    # Fallback when trendImage hasn't been decoded yet
    if bounds and total_int:
        mid_ratio = ((bounds[0] + bounds[1]) / 2.0) / 100.0
        r_low = max(1, math.floor(total_int * bounds[0] / 100.0) + 1 if bounds[0] > 0 else 1)
        r_high = max(r_low, min(total_int, math.ceil(total_int * bounds[1] / 100.0)))
        est_rank_mid = max(1, min(total_int, int(round(mid_ratio * total_int))))
        return level, mid_ratio, f"{pct_range} (约{r_low}~{r_high}名)", est_rank_mid, total_int, trend_tag

    return level, None, pct_range, None, total_int, trend_tag


class ZhixueClient:
    def __init__(self, auth_path: Path, delay: float = 0.02) -> None:
        if not auth_path.exists():
            raise FileNotFoundError(f"未找到登录态文件: {auth_path}")
        auth = json.loads(auth_path.read_text(encoding="utf-8"))
        raw_headers = auth.get("raw_auth_headers", {})
        self.cookie_str = raw_headers.get("Cookie", "")
        if not self.cookie_str and auth.get("cookies"):
            self.cookie_str = "; ".join(
                f"{c['name']}={c['value']}" for c in auth["cookies"] if c.get("name")
            )
        self.xtoken = raw_headers.get("XToken") or raw_headers.get("token") or ""
        self.delay = delay
        self._local = threading.local()
        self._lock = threading.Lock()
        self.request_count = 0

    def _get_session(self) -> requests.Session:
        sess = getattr(self._local, "session", None)
        if sess is None:
            sess = requests.Session()
            sess.trust_env = False
            sess.headers.update(
                {
                    "User-Agent": (
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/132.0.0.0 Safari/537.36"
                    ),
                    "Referer": "https://www.zhixue.com/",
                    "Accept": "application/json, text/plain, */*",
                    "Accept-Language": "zh-CN,zh;q=0.9",
                    "role": "student",
                    "Cookie": self.cookie_str,
                }
            )
            self._local.session = sess
        return sess

    def _signed_headers(self) -> dict[str, str]:
        guid = str(uuid.uuid4())
        ts = str(int(time.time() * 1000))
        sig = hashlib.md5(f"{guid}{ts}{AUTH_SECRET}".encode("utf-8")).hexdigest()
        tok = self.xtoken
        return {
            "XToken": tok,
            "token": tok,
            "authbizcode": AUTH_BIZ_CODE,
            "authguid": guid,
            "authtimestamp": ts,
            "authtoken": sig,
        }

    def refresh_xtoken(self) -> bool:
        with self._lock:
            try:
                sess = self._get_session()
                resp = sess.get(f"{BASE_URL}/addon/error/book/index", timeout=15)
                data = resp.json()
                if data.get("errorCode") == 0 and data.get("result"):
                    self.xtoken = str(data["result"])
                    print("已通过 Cookie 自动刷新 XToken。", flush=True)
                    return True
            except Exception as exc:
                print(f"刷新 XToken 失败: {exc}", flush=True)
            return False

    def get_json(
        self,
        path: str,
        params: dict | None = None,
        retries: int = 3,
    ) -> dict:
        url = f"{BASE_URL}{path}"
        last_err = None
        sess = self._get_session()
        for attempt in range(1, retries + 1):
            if self.delay > 0:
                time.sleep(self.delay)
            try:
                with self._lock:
                    self.request_count += 1
                resp = sess.get(
                    url,
                    params=params,
                    headers=self._signed_headers(),
                    timeout=20,
                )
                if resp.status_code in (401, 403):
                    if attempt == 1 and self.refresh_xtoken():
                        continue
                    raise RuntimeError(f"认证失败 HTTP {resp.status_code}，请重新导出 HAR 更新登录态")
                resp.raise_for_status()
                data = resp.json()
                err_code = data.get("errorCode")
                if err_code in (401, 403, 10001, 10002, 20001) and attempt == 1:
                    if self.refresh_xtoken():
                        continue
                return data
            except Exception as exc:
                last_err = exc
                if attempt < retries:
                    time.sleep(0.4 * attempt)
        return {"errorCode": -1, "errorInfo": str(last_err), "result": None}


def extract_trend_entries(
    trend_result: dict | None,
) -> tuple[dict[str, tuple[float, float]], dict[str, dict[str, dict]]]:
    """
    Parse getLevelTrend response result (including pixel-decoded exact percentiles from trendImage).
    """
    if not isinstance(trend_result, dict):
        return {}, {}

    top_bounds = normalize_level_list(trend_result.get("levelList"))
    all_bounds = dict(top_bounds)
    by_id: dict[str, dict[str, dict]] = {}

    for dim in trend_result.get("list") or []:
        if not isinstance(dim, dict):
            continue
        dim_bounds = normalize_level_list(dim.get("levelList")) or dict(top_bounds)
        all_bounds.update(dim_bounds)
        tag = dim.get("tag") or {}
        dim_code = str(tag.get("code") or "unknown")
        dim_name = str(tag.get("name") or dim_code)

        # Decode exact sub-level percentages from trendImage!
        decoded_map = decode_trend_image_positions(dim, dim_bounds)

        for item in dim.get("dataList") or []:
            if not isinstance(item, dict):
                continue
            item_id = item.get("id")
            if not item_id:
                continue
            item_id_str = str(item_id)
            improve_bar = item.get("improveBar") or {}
            improve_tag = improve_bar.get("tag") or {}
            dec = decoded_map.get(item_id_str) or {}
            entry = {
                "dim_code": dim_code,
                "dim_name": dim_name,
                "level": item.get("level") or improve_bar.get("levelScale") or "",
                "statTotalNum": item.get("statTotalNum") or item.get("totalNum") or dim.get("statTotalNum"),
                "totalNum": item.get("totalNum") or dim.get("totalNum"),
                "trend_tag": improve_tag.get("name") or "",
                "dateDisp": item.get("dateDisp") or "",
                "name": item.get("name") or "",
                "exact_top_pct": dec.get("exact_top_pct"),
                "rank_source": dec.get("source"),
            }
            by_id.setdefault(item_id_str, {})[dim_code] = entry

    return all_bounds, by_id


def merge_trend_entry(existing: dict | None, new_entry: dict) -> dict:
    """Prefer entries with flagpole exact_top_pct over dot_y, and dot_y over none."""
    if not existing:
        return dict(new_entry)
    rank_prio = {"flagpole": 3, "dot_y": 2, None: 1, "": 1}
    old_p = rank_prio.get(existing.get("rank_source"), 1)
    new_p = rank_prio.get(new_entry.get("rank_source"), 1)
    if new_p >= old_p:
        merged = dict(existing)
        merged.update({k: v for k, v in new_entry.items() if v is not None})
        return merged
    return existing


def refresh_precise_ranks_on_cache(
    client: ZhixueClient,
    payload: dict,
    workers: int = 8,
) -> dict:
    """
    Fast mode: reuse all scores/diagnostics already in raw_export_data.json,
    and concurrently fetch getLevelTrend + decode trendImage pixels for all exams & papers!
    """
    exams = payload.get("exams") or []
    global_bounds = normalize_bounds_dict(payload.get("levelBounds"))
    bounds_lock = threading.Lock()
    exam_trends: dict[str, dict[str, dict]] = {}
    paper_trends: dict[str, dict[str, dict]] = {}

    tasks: list[tuple] = []
    for exam in exams:
        eid = exam["examId"]
        begin_t = exam["beginTime"]
        end_t = exam["endTime"]
        papers = (exam.get("reportMain") or {}).get("paperList") or []
        if len(papers) > 1:
            tasks.append(("exam", eid, begin_t, end_t, None, None, exam.get("examName", "")))
        for p in papers:
            pid = p.get("paperId")
            scode = p.get("subjectCode")
            if pid:
                tasks.append(("paper", eid, begin_t, end_t, pid, scode, p.get("paperName", "")))

    total_tasks = len(tasks)
    print(
        f"快速精准排名补全模式: 共 {total_tasks} 个趋势图任务（{workers} 线程并发，预计 15~30 秒）...",
        flush=True,
    )
    t0 = time.time()
    done_cnt = 0
    decoded_cnt = 0

    def run_one(task: tuple) -> tuple[str, dict, dict]:
        kind, eid, begin_t, end_t, pid, scode, _ = task
        if kind == "exam":
            resp = client.get_json(
                "/zhixuebao/report/exam/getLevelTrend",
                params={
                    "examId": eid,
                    "pageIndex": 1,
                    "pageSize": 5,
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                },
            )
        else:
            resp = client.get_json(
                "/zhixuebao/report/paper/getLevelTrend",
                params={
                    "examId": eid,
                    "pageIndex": 1,
                    "pageSize": 5,
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                    "paperId": pid,
                    "subjectCode": scode,
                },
            )
        if resp.get("errorCode") == 0 and isinstance(resp.get("result"), dict):
            bmap, parsed = extract_trend_entries(resp["result"])
            return kind, bmap, parsed
        return kind, {}, {}

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(run_one, t): t for t in tasks}
        for fut in as_completed(futures):
            done_cnt += 1
            try:
                kind, bmap, parsed = fut.result()
                with bounds_lock:
                    global_bounds.update(bmap)
                    target_cache = exam_trends if kind == "exam" else paper_trends
                    for item_id, dim_map in parsed.items():
                        slot = target_cache.setdefault(item_id, {})
                        for dcode, entry in dim_map.items():
                            slot[dcode] = merge_trend_entry(slot.get(dcode), entry)
                            if entry.get("exact_top_pct") is not None:
                                decoded_cnt += 1
            except Exception as exc:
                print(f"  [警告] 任务异常: {exc}", flush=True)

            if done_cnt % 40 == 0 or done_cnt == total_tasks:
                elapsed = time.time() - t0
                print(
                    f"  进度: {done_cnt}/{total_tasks} ({done_cnt/total_tasks*100:.0f}%) | "
                    f"已耗时 {elapsed:.1f}s | 已解析精准像素位次 {decoded_cnt} 条",
                    flush=True,
                )

    # Write back into payload
    for exam in exams:
        eid = exam["examId"]
        if eid in exam_trends:
            merged_exam = dict(exam.get("examLevelTrend") or {})
            for dcode, entry in exam_trends[eid].items():
                merged_exam[dcode] = merge_trend_entry(merged_exam.get(dcode), entry)
            exam["examLevelTrend"] = merged_exam
        pdetails = exam.setdefault("paperDetails", {})
        for pid, pdata in pdetails.items():
            if pid in paper_trends:
                merged_paper = dict(pdata.get("levelTrend") or {})
                for dcode, entry in paper_trends[pid].items():
                    merged_paper[dcode] = merge_trend_entry(merged_paper.get(dcode), entry)
                pdata["levelTrend"] = merged_paper

    payload["levelBounds"] = global_bounds
    payload["ranksRefreshedAt"] = datetime.now().isoformat(timespec="seconds")
    RAW_CACHE_FILE.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(
        f"精准排名已写入缓存: {RAW_CACHE_FILE.name}（总耗时 {time.time()-t0:.1f}s，请求 {client.request_count} 次）",
        flush=True,
    )
    return payload


def fetch_all_data(
    client: ZhixueClient,
    include_diagnostics: bool = True,
    workers: int = 8,
) -> dict:
    t0 = time.time()
    print("步骤 1/4: 获取用户信息与全部学年列表...", flush=True)
    user_info = client.get_json("/zhixuebao/base/common/getUserInfo")
    if user_info.get("errorCode") != 0:
        if client.refresh_xtoken():
            user_info = client.get_json("/zhixuebao/base/common/getUserInfo")

    years_resp = client.get_json("/zhixuebao/base/common/academicYear")
    if years_resp.get("errorCode") != 0 or not isinstance(years_resp.get("result"), list):
        raise RuntimeError(
            f"获取学年列表失败: errorCode={years_resp.get('errorCode')}, "
            f"errorInfo={years_resp.get('errorInfo')}。登录态可能已失效，请重新导出 HAR。"
        )
    academic_years = years_resp["result"]
    print(f"共获取到 {len(academic_years)} 个学年。", flush=True)

    print("\n步骤 2/4: 遍历全部学年拉取考试列表...", flush=True)
    exams_by_id: dict[str, dict] = {}

    for year in academic_years:
        y_name = year.get("name", "")
        y_code = year.get("code", "")
        begin_t = str(year.get("beginTime", ""))
        end_t = str(year.get("endTime", ""))
        year_exam_ids: set[str] = set()

        page_index = 1
        actual_pos = 0
        for _ in range(50):
            resp = client.get_json(
                "/zhixuebao/report/getPageExamList",
                params={
                    "actualPosition": actual_pos,
                    "pageIndex": page_index,
                    "pageSize": 20,
                    "reportType": "exam",
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                },
            )
            if resp.get("errorCode") != 0 or not isinstance(resp.get("result"), dict):
                break
            res = resp["result"]
            items = res.get("examInfoList") or []
            if not items:
                break
            new_in_page = 0
            for item in items:
                eid = item.get("examId")
                if not eid:
                    continue
                if eid not in exams_by_id:
                    exams_by_id[eid] = {
                        "examId": eid,
                        "examName": item.get("examName", ""),
                        "examCreateDateTime": item.get("examCreateDateTime"),
                        "examDate": ts_ms_to_date(item.get("examCreateDateTime")),
                        "examType": item.get("examType", ""),
                        "isFinal": item.get("isFinal"),
                        "academicYearName": y_name,
                        "academicYearCode": y_code,
                        "beginTime": begin_t,
                        "endTime": end_t,
                        "rawListMeta": item,
                    }
                    new_in_page += 1
                year_exam_ids.add(eid)
            if not res.get("hasNextPage") or new_in_page == 0:
                break
            pag = res.get("pagination") or {}
            next_page = pag.get("pageIndex")
            actual_pos = pag.get("actualPosition", actual_pos)
            page_index = int(next_page) if next_page and int(next_page) > page_index else page_index + 1

        page_index = 1
        for _ in range(50):
            resp = client.get_json(
                "/zhixuebao/report/exam/getUserExamList",
                params={
                    "pageIndex": page_index,
                    "pageSize": 20,
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                },
            )
            if resp.get("errorCode") != 0 or not isinstance(resp.get("result"), dict):
                break
            res = resp["result"]
            items = res.get("examList") or []
            if not items:
                break
            new_in_page = 0
            for item in items:
                eid = item.get("examId")
                if not eid:
                    continue
                if eid not in exams_by_id:
                    exams_by_id[eid] = {
                        "examId": eid,
                        "examName": item.get("examName", ""),
                        "examCreateDateTime": item.get("examCreateDateTime"),
                        "examDate": ts_ms_to_date(item.get("examCreateDateTime")),
                        "examType": item.get("examType", ""),
                        "isFinal": item.get("isFinal"),
                        "academicYearName": y_name,
                        "academicYearCode": y_code,
                        "beginTime": begin_t,
                        "endTime": end_t,
                        "rawListMeta": item,
                    }
                    new_in_page += 1
                year_exam_ids.add(eid)
            if not res.get("hasNextPage") or new_in_page == 0:
                break
            page_index += 1

        if year_exam_ids:
            print(f"  [{y_name}] 找到 {len(year_exam_ids)} 场考试", flush=True)

    exams_list = sorted(
        exams_by_id.values(),
        key=lambda x: (x.get("examCreateDateTime") or 0, x.get("examName") or ""),
    )
    print(f"合计发现 {len(exams_list)} 场不重复的考试。", flush=True)

    print(f"\n步骤 3/4: 并发拉取全部成绩、精准年段/班级排名与学情诊断（{workers} 线程）...", flush=True)
    global_level_bounds = dict(DEFAULT_TOP_DOWN_BOUNDS)
    lock = threading.Lock()
    exam_trend_cache: dict[str, dict[str, dict]] = {}
    paper_trend_cache: dict[str, dict[str, dict]] = {}
    done_exams = 0
    total_exams = len(exams_list)

    def fetch_one_exam(exam: dict) -> None:
        nonlocal done_exams
        eid = exam["examId"]
        begin_t = exam["beginTime"]
        end_t = exam["endTime"]

        main_resp = client.get_json("/zhixuebao/report/exam/getReportMain", params={"examId": eid})
        main_res = main_resp.get("result") if main_resp.get("errorCode") == 0 else None
        exam["reportMain"] = main_res if isinstance(main_res, dict) else {}
        paper_list = exam["reportMain"].get("paperList") or []

        if len(paper_list) > 1:
            trend_resp = client.get_json(
                "/zhixuebao/report/exam/getLevelTrend",
                params={
                    "examId": eid,
                    "pageIndex": 1,
                    "pageSize": 5,
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                },
            )
            if trend_resp.get("errorCode") == 0 and isinstance(trend_resp.get("result"), dict):
                bmap, parsed = extract_trend_entries(trend_resp["result"])
                with lock:
                    global_level_bounds.update(bmap)
                    for k, dmap in parsed.items():
                        slot = exam_trend_cache.setdefault(k, {})
                        for dc, ent in dmap.items():
                            slot[dc] = merge_trend_entry(slot.get(dc), ent)

            diag_resp = client.get_json(
                "/zhixuebao/report/exam/getSubjectDiagnosis",
                params={"examId": eid},
            )
            exam["subjectDiagnosis"] = (
                diag_resp.get("result")
                if diag_resp.get("errorCode") == 0 and isinstance(diag_resp.get("result"), dict)
                else {}
            )
        else:
            exam["subjectDiagnosis"] = {}

        paper_details: dict[str, dict] = {}
        for paper in paper_list:
            pid = paper.get("paperId")
            scode = paper.get("subjectCode")
            if not pid:
                continue

            pt_resp = client.get_json(
                "/zhixuebao/report/paper/getLevelTrend",
                params={
                    "examId": eid,
                    "pageIndex": 1,
                    "pageSize": 5,
                    "startSchoolYear": begin_t,
                    "endSchoolYear": end_t,
                    "paperId": pid,
                    "subjectCode": scode,
                },
            )
            if pt_resp.get("errorCode") == 0 and isinstance(pt_resp.get("result"), dict):
                bmap, parsed = extract_trend_entries(pt_resp["result"])
                with lock:
                    global_level_bounds.update(bmap)
                    for k, dmap in parsed.items():
                        slot = paper_trend_cache.setdefault(k, {})
                        for dc, ent in dmap.items():
                            slot[dc] = merge_trend_entry(slot.get(dc), ent)

            ep_res = {}
            anchor_res = {}
            if include_diagnostics:
                ep_resp = client.get_json(
                    "/zhixuebao/report/paper/getExamPointsAndScoringAbility",
                    params={"paperId": pid},
                )
                if ep_resp.get("errorCode") == 0 and isinstance(ep_resp.get("result"), dict):
                    ep_res = ep_resp["result"]

                an_resp = client.get_json(
                    "/zhixuebao/report/paper/getAnchorReport",
                    params={"examId": eid, "paperId": pid, "subjectCode": scode},
                )
                if an_resp.get("errorCode") == 0 and isinstance(an_resp.get("result"), dict):
                    anchor_res = an_resp["result"]

            paper_details[pid] = {
                "levelTrend": {},
                "examPoints": ep_res,
                "anchorReport": anchor_res,
            }

        exam["paperDetails"] = paper_details

        with lock:
            done_exams += 1
            if done_exams % 15 == 0 or done_exams == total_exams:
                print(
                    f"  已完成 {done_exams}/{total_exams} 场考试 ({done_exams/total_exams*100:.0f}%) | "
                    f"耗时 {time.time()-t0:.1f}s",
                    flush=True,
                )

    with ThreadPoolExecutor(max_workers=workers) as pool:
        list(pool.map(fetch_one_exam, exams_list))

    # Attach best merged trend data
    for exam in exams_list:
        exam["examLevelTrend"] = exam_trend_cache.get(exam["examId"], {})
        for pid, pdet in (exam.get("paperDetails") or {}).items():
            pdet["levelTrend"] = paper_trend_cache.get(pid, {})

    payload = {
        "exportedAt": datetime.now().isoformat(timespec="seconds"),
        "requestCount": client.request_count,
        "userInfo": user_info.get("result") if isinstance(user_info, dict) else {},
        "academicYears": academic_years,
        "levelBounds": global_level_bounds,
        "exams": exams_list,
    }
    RAW_CACHE_FILE.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(
        f"\n原始数据已缓存到: {RAW_CACHE_FILE.name}（总耗时 {time.time()-t0:.1f}s，请求 {client.request_count} 次）",
        flush=True,
    )
    return payload


def display_width(text: object) -> int:
    s = "" if text is None else str(text)
    width = 0
    for ch in s:
        width += 2 if ord(ch) > 127 else 1
    return width


def style_sheet(
    ws,
    headers: list[str],
    freeze_cell: str = "A2",
    level_col_indices: set[int] | None = None,
    pct_col_indices: set[int] | None = None,
    num_col_indices: set[int] | None = None,
) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10, color="1F2937")
    zebra_fill = PatternFill("solid", fgColor="F7FAFC")
    top_level_fill = PatternFill("solid", fgColor="E6F4EA")
    top_level_font = Font(name="Microsoft YaHei", size=10, bold=True, color="137333")
    thin_side = Side(border_style="thin", color="D9E1F2")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.freeze_panes = freeze_cell
    ws.row_dimensions[1].height = 28

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    level_col_indices = level_col_indices or set()
    pct_col_indices = pct_col_indices or set()
    num_col_indices = num_col_indices or set()

    max_row = ws.max_row
    max_col = len(headers)

    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 21
        is_zebra = row_idx % 2 == 1
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            val = cell.value
            if col_idx in pct_col_indices and isinstance(val, (int, float)):
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in num_col_indices and isinstance(val, (int, float)):
                cell.number_format = "0.0" if isinstance(val, float) and not val.is_integer() else "0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in level_col_indices:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if isinstance(val, str) and val in ("A1", "A2", "A3", "A等"):
                    cell.fill = top_level_fill
                    cell.font = top_level_font
            else:
                cell.alignment = Alignment(
                    horizontal="left" if isinstance(val, str) and len(val) > 10 else "center",
                    vertical="center",
                )

    if max_row >= 1 and max_col >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"

    for col_idx in range(1, max_col + 1):
        max_w = display_width(headers[col_idx - 1])
        for row_idx in range(2, min(max_row + 1, 500)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                w = display_width(val)
                if w > max_w:
                    max_w = w
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_w + 4, 10), 42)


def sort_subjects(subjects: set[str]) -> list[str]:
    order_map = {name: i for i, name in enumerate(PREFERRED_SUBJECT_ORDER)}
    return sorted(subjects, key=lambda s: (order_map.get(s, 999), s))


def build_excel(payload: dict, output_path: Path) -> None:
    print("\n步骤 4/4: 正在生成精美的多工作表 Excel 文件...", flush=True)
    exams = payload.get("exams") or []
    bounds_map = normalize_bounds_dict(payload.get("levelBounds"))

    all_subjects: set[str] = set()
    assigned_subjects: set[str] = set()
    has_any_union = False
    precise_rank_count = 0

    for exam in exams:
        papers = (exam.get("reportMain") or {}).get("paperList") or []
        if "union" in (exam.get("examLevelTrend") or {}):
            has_any_union = True
        for p in papers:
            sname = p.get("subjectName") or p.get("title") or "未知学科"
            all_subjects.add(sname)
            if p.get("hasAssignScore") and p.get("preAssignScore") is not None and p.get("userScore") != p.get("preAssignScore"):
                assigned_subjects.add(sname)
        for pd in (exam.get("paperDetails") or {}).values():
            if "union" in (pd.get("levelTrend") or {}):
                has_any_union = True
    ordered_subjects = sort_subjects(all_subjects)

    wb = Workbook()

    # ==========================================================
    # Sheet 1: 历次考试总览 (Wide Table)
    # ==========================================================
    ws_overview = wb.active
    ws_overview.title = "历次考试总览"

    overview_headers = [
        "序号",
        "学年",
        "考试日期",
        "考试名称",
        "考试类型",
        "参考科目数",
        "总分(最终/赋分)",
        "总分(原始卷面)",
        "总分满分",
        "总分得分率",
        "年段等级",
        "年段精确百分位",
        "年段估算排名",
        "年段参考人数",
        "年段官方区间",
        "年段趋势",
        "班级等级",
        "班级精确百分位",
        "班级估算排名",
        "班级参考人数",
        "班级官方区间",
        "班级趋势",
    ]
    if has_any_union:
        overview_headers.extend(["联考等级", "联考精确百分位", "联考估算排名", "联考参考人数"])

    subj_start_col_idx = len(overview_headers)
    for subj in ordered_subjects:
        if subj in assigned_subjects:
            overview_headers.append(f"{subj}(赋分)")
            overview_headers.append(f"{subj}(原始)")
        else:
            overview_headers.append(subj)
        overview_headers.append(f"{subj}_年段等级")
        overview_headers.append(f"{subj}_年段排名")
    subj_end_col_idx = len(overview_headers)
    overview_headers.extend(["学科诊断简评", "学科诊断建议", "examId"])

    ws_overview.append(overview_headers)

    detail_rows: list[list] = []
    diag_rows: list[list] = []
    summary_by_year_subj: dict[tuple[str, str], list[dict]] = defaultdict(list)
    summary_by_subj: dict[str, list[dict]] = defaultdict(list)

    for idx, exam in enumerate(exams, start=1):
        y_name = exam.get("academicYearName") or ""
        edate = exam.get("examDate") or ""
        ename = exam.get("examName") or ""
        etype = exam.get("examType") or ""
        eid = exam.get("examId") or ""

        main = exam.get("reportMain") or {}
        papers = main.get("paperList") or []
        total_obj = main.get("totalScore") or {}

        total_final = total_obj.get("userScore")
        total_raw = total_obj.get("preAssignScore")
        total_std = total_obj.get("assignStandardScore") or total_obj.get("standardScore")

        if total_final is None and papers:
            total_final = round(sum(float(p.get("userScore") or 0) for p in papers), 2)
        if total_raw is None and papers:
            raw_vals = [p.get("preAssignScore") for p in papers if p.get("preAssignScore") is not None]
            if len(raw_vals) == len(papers):
                total_raw = round(sum(float(v) for v in raw_vals), 2)
        if not total_std and papers:
            total_std = round(sum(float(p.get("standardScore") or 0) for p in papers), 2)

        total_rate = (
            float(total_final) / float(total_std)
            if (total_final is not None and total_std and float(total_std) > 0)
            else None
        )

        # Exam-level trend; FALL BACK to single paper's trend when it's a 1-subject exam!
        paper_details = exam.get("paperDetails") or {}
        etrend = exam.get("examLevelTrend") or {}
        if not etrend and len(papers) == 1:
            only_pid = str(papers[0].get("paperId") or "")
            etrend = (paper_details.get(only_pid) or {}).get("levelTrend") or {}

        g_lv, g_pct_ratio, g_pct_range, g_rank, g_num, g_tag = compute_rank_fields(
            etrend.get("grade"), bounds_map
        )
        c_lv, c_pct_ratio, c_pct_range, c_rank, c_num, c_tag = compute_rank_fields(
            etrend.get("clazz"), bounds_map
        )
        u_lv, u_pct_ratio, _, u_rank, u_num, _ = compute_rank_fields(
            etrend.get("union"), bounds_map
        )
        if (etrend.get("grade") or {}).get("exact_top_pct") is not None:
            precise_rank_count += 1

        sdiag = exam.get("subjectDiagnosis") or {}
        sdiag_tips = sdiag.get("tips") or ""
        sdiag_subtips = sdiag.get("subTips") or ""
        sdiag_by_code = {
            str(item.get("subjectCode")): item
            for item in (sdiag.get("list") or [])
            if isinstance(item, dict) and item.get("subjectCode")
        }

        subj_lookup: dict[str, dict] = {}

        for p in papers:
            sname = p.get("subjectName") or p.get("title") or "未知学科"
            scode = str(p.get("subjectCode") or "")
            pid = str(p.get("paperId") or "")
            pname = p.get("paperName") or ""

            u_score = p.get("userScore")
            pre_score = p.get("preAssignScore")
            has_assign = bool(p.get("hasAssignScore"))
            std_score = p.get("assignStandardScore") if has_assign and p.get("assignStandardScore") else p.get("standardScore")
            score_rate = (
                float(u_score) / float(std_score)
                if (u_score is not None and std_score and float(std_score) > 0)
                else None
            )
            u_level = p.get("userLevel") or ""
            p_tag = (p.get("tag") or {}).get("name") or ""

            pdet = paper_details.get(pid) or {}
            ptrend = pdet.get("levelTrend") or {}

            pg_lv, pg_pct_ratio, pg_pct_range, pg_rank, pg_num, pg_tag = compute_rank_fields(
                ptrend.get("grade"), bounds_map
            )
            pc_lv, pc_pct_ratio, pc_pct_range, pc_rank, pc_num, pc_tag = compute_rank_fields(
                ptrend.get("clazz"), bounds_map
            )
            pu_lv, pu_pct_ratio, _, pu_rank, pu_num, _ = compute_rank_fields(
                ptrend.get("union"), bounds_map
            )
            if (ptrend.get("grade") or {}).get("exact_top_pct") is not None:
                precise_rank_count += 1

            d_item = sdiag_by_code.get(scode) or {}
            my_diag_rank = d_item.get("myRank")
            ep = pdet.get("examPoints") or {}
            ep_tip = ep.get("tip") or ""

            subj_lookup[sname] = {
                "userScore": u_score,
                "preAssignScore": pre_score,
                "gradeLevel": pg_lv,
                "gradeRank": pg_rank,
            }

            d_row = [
                y_name,
                edate,
                ename,
                sname,
                pname,
                u_score,
                pre_score,
                "是" if has_assign else "否",
                std_score,
                score_rate,
                u_level,
                p_tag,
                pg_lv,
                pg_pct_ratio,
                pg_rank,
                pg_num,
                pg_pct_range,
                pg_tag,
                pc_lv,
                pc_pct_ratio,
                pc_rank,
                pc_num,
                pc_pct_range,
                pc_tag,
            ]
            if has_any_union:
                d_row.extend([pu_lv, pu_pct_ratio, pu_rank, pu_num])
            d_row.extend([my_diag_rank, ep_tip, eid, pid])
            detail_rows.append(d_row)

            stat_rec = {
                "examName": ename,
                "examDate": edate,
                "score": float(u_score) if u_score is not None else None,
                "rate": score_rate,
                "gradeLevel": pg_lv,
                "gradeRank": pg_rank,
                "gradePct": pg_pct_ratio,
            }
            summary_by_year_subj[(y_name, sname)].append(stat_rec)
            summary_by_subj[sname].append(stat_rec)

            for kp in ep.get("dataList") or []:
                if not isinstance(kp, dict):
                    continue
                diag_rows.append(
                    [
                        y_name,
                        edate,
                        ename,
                        sname,
                        "知识点掌握",
                        kp.get("name") or kp.get("topicName") or "",
                        kp.get("score") or kp.get("weight") or "",
                        kp.get("myScoreAbility") or "",
                        "",
                        "",
                    ]
                )
            anchor = pdet.get("anchorReport") or {}
            for an in anchor.get("list") or []:
                if not isinstance(an, dict):
                    continue
                topics = an.get("errTopics") or []
                topic_nums = ", ".join(str(t.get("disTitleNumber", "")) for t in topics if t.get("disTitleNumber"))
                clazz_ratios = ", ".join(
                    f"{t.get('clazzAvgRatio')}%" for t in topics if t.get("clazzAvgRatio") is not None
                )
                diag_rows.append(
                    [
                        y_name,
                        edate,
                        ename,
                        sname,
                        "丢分诊断",
                        an.get("name") or "",
                        "",
                        "",
                        topic_nums,
                        clazz_ratios,
                    ]
                )

        if total_final is not None and len(papers) > 1:
            tot_rec = {
                "examName": ename,
                "examDate": edate,
                "score": float(total_final),
                "rate": total_rate,
                "gradeLevel": g_lv,
                "gradeRank": g_rank,
                "gradePct": g_pct_ratio,
            }
            summary_by_year_subj[(y_name, "【多科总分】")].append(tot_rec)
            summary_by_subj["【多科总分】"].append(tot_rec)

        row = [
            idx,
            y_name,
            edate,
            ename,
            etype,
            len(papers),
            total_final,
            total_raw,
            total_std,
            total_rate,
            g_lv,
            g_pct_ratio,
            g_rank,
            g_num,
            g_pct_range,
            g_tag,
            c_lv,
            c_pct_ratio,
            c_rank,
            c_num,
            c_pct_range,
            c_tag,
        ]
        if has_any_union:
            row.extend([u_lv, u_pct_ratio, u_rank, u_num])
        for subj in ordered_subjects:
            sdata = subj_lookup.get(subj)
            if subj in assigned_subjects:
                row.append(sdata["userScore"] if sdata else None)
                row.append(sdata["preAssignScore"] if sdata else None)
            else:
                row.append(sdata["userScore"] if sdata else None)
            row.append(sdata["gradeLevel"] if sdata else "")
            row.append(sdata["gradeRank"] if sdata else None)
        row.extend([sdiag_tips, sdiag_subtips, eid])
        ws_overview.append(row)

    overview_level_cols = {
        i + 1
        for i, h in enumerate(overview_headers)
        if h in ("年段等级", "班级等级", "联考等级") or h.endswith("_年段等级")
    }
    overview_pct_cols = {
        i + 1
        for i, h in enumerate(overview_headers)
        if h in ("总分得分率", "年段精确百分位", "班级精确百分位", "联考精确百分位")
    }
    overview_num_cols = {
        i + 1
        for i, h in enumerate(overview_headers)
        if h in (
            "序号",
            "参考科目数",
            "总分(最终/赋分)",
            "总分(原始卷面)",
            "总分满分",
            "年段估算排名",
            "年段参考人数",
            "班级估算排名",
            "班级参考人数",
            "联考估算排名",
            "联考参考人数",
        )
        or (subj_start_col_idx <= i < subj_end_col_idx and not h.endswith("_年段等级"))
    }
    style_sheet(
        ws_overview,
        overview_headers,
        freeze_cell="E2",
        level_col_indices=overview_level_cols,
        pct_col_indices=overview_pct_cols,
        num_col_indices=overview_num_cols,
    )

    # ==========================================================
    # Sheet 2: 单科成绩与年段排名明细 (Long Table)
    # ==========================================================
    ws_detail = wb.create_sheet("单科成绩与年段排名明细")
    detail_headers = [
        "学年",
        "考试日期",
        "考试名称",
        "学科",
        "试卷名称",
        "最终得分(赋分)",
        "原始卷面分",
        "是否赋分",
        "满分",
        "得分率",
        "试卷等级",
        "学科标签",
        "单科年段等级",
        "单科年段精确百分位",
        "单科年段估算排名",
        "单科年段人数",
        "单科年段官方区间",
        "单科年段趋势",
        "单科班级等级",
        "单科班级精确百分位",
        "单科班级估算排名",
        "单科班级人数",
        "单科班级官方区间",
        "单科班级趋势",
    ]
    if has_any_union:
        detail_headers.extend(["单科联考等级", "单科联考精确百分位", "单科联考估算排名", "单科联考人数"])
    detail_headers.extend(["学科诊断位次(myRank)", "知识点掌握提示", "examId", "paperId"])
    ws_detail.append(detail_headers)
    for r in detail_rows:
        ws_detail.append(r)

    detail_level_cols = {
        i + 1
        for i, h in enumerate(detail_headers)
        if h in ("试卷等级", "单科年段等级", "单科班级等级", "单科联考等级")
    }
    detail_pct_cols = {
        i + 1
        for i, h in enumerate(detail_headers)
        if h in ("得分率", "单科年段精确百分位", "单科班级精确百分位", "单科联考精确百分位")
    }
    detail_num_cols = {
        i + 1
        for i, h in enumerate(detail_headers)
        if h in (
            "最终得分(赋分)",
            "原始卷面分",
            "满分",
            "单科年段估算排名",
            "单科年段人数",
            "单科班级估算排名",
            "单科班级人数",
            "单科联考估算排名",
            "单科联考人数",
            "学科诊断位次(myRank)",
        )
    }
    style_sheet(
        ws_detail,
        detail_headers,
        freeze_cell="E2",
        level_col_indices=detail_level_cols,
        pct_col_indices=detail_pct_cols,
        num_col_indices=detail_num_cols,
    )

    # ==========================================================
    # Sheet 3: 学年与学科统计汇总
    # ==========================================================
    ws_summary = wb.create_sheet("学年与学科统计汇总")
    summary_headers = [
        "统计范围",
        "学科",
        "考试次数",
        "平均分",
        "平均得分率",
        "最高分",
        "最高分考试",
        "最低分",
        "最低分考试",
        "最佳年段等级",
        "最佳年段估算排名",
        "平均年段百分位",
        "最常见年段等级",
    ]
    ws_summary.append(summary_headers)

    def build_stat_row(scope: str, subj: str, recs: list[dict]) -> list:
        scored = [r for r in recs if r["score"] is not None]
        rates = [r["rate"] for r in recs if r["rate"] is not None]
        levels = [r["gradeLevel"] for r in recs if r["gradeLevel"]]
        ranks = [r["gradeRank"] for r in recs if isinstance(r.get("gradeRank"), int)]
        pcts = [r["gradePct"] for r in recs if isinstance(r.get("gradePct"), (int, float))]
        avg_score = round(sum(r["score"] for r in scored) / len(scored), 2) if scored else None
        avg_rate = sum(rates) / len(rates) if rates else None
        best_rec = max(scored, key=lambda r: r["score"]) if scored else None
        worst_rec = min(scored, key=lambda r: r["score"]) if scored else None
        best_lv = min(levels, key=lambda lv: level_sort_key(lv, bounds_map)) if levels else ""
        best_rank = min(ranks) if ranks else None
        avg_pct = (sum(pcts) / len(pcts)) if pcts else None
        common_lv = Counter(levels).most_common(1)[0][0] if levels else ""
        return [
            scope,
            subj,
            len(recs),
            avg_score,
            avg_rate,
            best_rec["score"] if best_rec else None,
            f"{best_rec['examDate']} {best_rec['examName']}" if best_rec else "",
            worst_rec["score"] if worst_rec else None,
            f"{worst_rec['examDate']} {worst_rec['examName']}" if worst_rec else "",
            best_lv,
            best_rank,
            avg_pct,
            common_lv,
        ]

    for subj in ["【多科总分】"] + ordered_subjects:
        if subj in summary_by_subj:
            ws_summary.append(build_stat_row("全部学年汇总", subj, summary_by_subj[subj]))

    years_seen = sorted({k[0] for k in summary_by_year_subj.keys()})
    for y_name in years_seen:
        for subj in ["【多科总分】"] + ordered_subjects:
            if (y_name, subj) in summary_by_year_subj:
                ws_summary.append(build_stat_row(y_name, subj, summary_by_year_subj[(y_name, subj)]))

    style_sheet(
        ws_summary,
        summary_headers,
        freeze_cell="C2",
        level_col_indices={10, 13},
        pct_col_indices={5, 12},
        num_col_indices={3, 4, 6, 8, 11},
    )

    # ==========================================================
    # Sheet 4: 薄弱知识点与丢分诊断
    # ==========================================================
    ws_diag = wb.create_sheet("薄弱知识点与丢分诊断")
    diag_headers = [
        "学年",
        "考试日期",
        "考试名称",
        "学科",
        "诊断类型",
        "知识点名称",
        "权重/分值",
        "我的掌握率",
        "错题题号",
        "班级平均得分率",
    ]
    ws_diag.append(diag_headers)
    for r in diag_rows:
        ws_diag.append(r)

    style_sheet(
        ws_diag,
        diag_headers,
        freeze_cell="E2",
        num_col_indices={8},
    )

    # ==========================================================
    # Sheet 5: 等级与排名换算说明
    # ==========================================================
    ws_ref = wb.create_sheet("等级与排名换算说明")
    ref_headers = ["体系", "等级", "前百分比下界(%)", "前百分比上界(%)", "说明"]
    ws_ref.append(ref_headers)
    for lv in ["A等", "B等", "C等", "D等", "E等"]:
        if lv in bounds_map:
            low, high = bounds_map[lv]
            ws_ref.append(["五等制(A等~E等)", lv, low, high, f"处于全体参考人数的 前 {low:g}% ~ {high:g}% 区间（A等最高，E等最低）"])
    for lv, (low, high) in sorted(bounds_map.items(), key=lambda kv: (kv[1][0], kv[1][1])):
        if lv not in ("A等", "B等", "C等", "D等", "E等"):
            ws_ref.append(["细分等级(A1~E)", lv, low, high, f"处于全体参考人数的 前 {low:g}% ~ {high:g}% 区间"])
    ws_ref.append([])
    ws_ref.append(
        [
            "精准排名原理",
            "",
            "",
            "",
            "智学网接口的 JSON 只返回等级名称，但同接口返回的 2400×810 趋势图(trendImage)中，顶部彩条小旗子 X 坐标与折线圆点 Y 坐标是按真实百分比排名精确绘制的。本工具通过像素级测量还原出精确百分位（误差约 ±0.1%），再乘以参考人数得出“估算排名”。",
        ]
    )
    style_sheet(ws_ref, ref_headers, freeze_cell="A2", level_col_indices={2}, num_col_indices={3, 4})

    wb.save(output_path)
    print(f"Excel 已生成: {output_path}", flush=True)
    print(
        f"  - 历次考试总览: {len(exams)} 场考试\n"
        f"  - 单科成绩明细: {len(detail_rows)} 条记录\n"
        f"  - 薄弱知识点诊断: {len(diag_rows)} 条记录\n"
        f"  - 已含像素级精准排名记录: {precise_rank_count} 条",
        flush=True,
    )


def main() -> None:
    configure_console_encoding()
    parser = argparse.ArgumentParser(description="智学网全部历史成绩与精准年段排名导出工具")
    parser.add_argument(
        "--from-cache",
        action="store_true",
        help="直接从 raw_export_data.json 重新生成 Excel，不重新请求网络",
    )
    parser.add_argument(
        "--refresh-ranks",
        action="store_true",
        help="复用已抓到的成绩缓存，仅并发拉取趋势图并像素级解析精准排名（约 15~30 秒）",
    )
    parser.add_argument(
        "--fast",
        action="store_true",
        help="全量抓取时跳过单科知识点与丢分诊断请求（更快）",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=8,
        help="并发线程数（默认 8）",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.02,
        help="每次 HTTP 请求间隔秒数（默认 0.02 秒）",
    )
    args = parser.parse_args()

    if args.from_cache:
        if not RAW_CACHE_FILE.exists():
            raise FileNotFoundError(f"未找到缓存文件: {RAW_CACHE_FILE}")
        payload = json.loads(RAW_CACHE_FILE.read_text(encoding="utf-8"))
    elif args.refresh_ranks:
        if not RAW_CACHE_FILE.exists():
            raise FileNotFoundError(f"未找到缓存文件: {RAW_CACHE_FILE}，请先全量运行一次")
        payload = json.loads(RAW_CACHE_FILE.read_text(encoding="utf-8"))
        client = ZhixueClient(AUTH_FILE, delay=args.delay)
        payload = refresh_precise_ranks_on_cache(client, payload, workers=args.workers)
    else:
        client = ZhixueClient(AUTH_FILE, delay=args.delay)
        payload = fetch_all_data(
            client,
            include_diagnostics=not args.fast,
            workers=args.workers,
        )

    build_excel(payload, EXCEL_FILE)


if __name__ == "__main__":
    main()
