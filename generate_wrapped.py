#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
智学网高中三年（或多学年）活力年度报告生成器 · Replay / Wrapped 简洁版
========================================================================
通用、零硬编码、单文件自包含、纯数据驱动。读取任意同学导出的《智学网全部历史成绩总表.xlsx》，
自动完成四级清洗去重与趣味亮点挖掘，生成 Apple Music Replay × Spotify Wrapped 风格的
12 屏沉浸式故事流 + 全景极简卡片墙 + 9:16 离线分享图单文件 HTML 报告。

用法：
  python generate_wrapped.py
  python generate_wrapped.py -i 智学网全部历史成绩总表.xlsx -o 智学网三年活力年度报告_Wrapped版.html
  python generate_wrapped.py --name "自定义昵称" --hide-school
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import statistics
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import openpyxl
except ImportError:
    print("错误：缺少 openpyxl 库，请先运行 `pip install openpyxl` 后重试。", file=sys.stderr)
    sys.exit(1)

# ---------------------------------------------------------------------------
# 常量配置（纯规则字典，零个人数据硬编码）
# ---------------------------------------------------------------------------

STANDARD_SUBJECTS = [
    "语文", "数学", "英语", "物理", "化学", "生物学", "历史", "政治", "地理", "信息技术", "文综", "理综"
]

CORE_NON_ASSIGNED = {"语文", "数学", "英语", "物理", "历史"}
ASSIGNABLE_SUBJECTS = {"化学", "生物学", "政治", "地理"}

SUBJECT_SHORT = {
    "语文": "语文",
    "数学": "数学",
    "英语": "英语",
    "物理": "物理",
    "化学": "化学",
    "生物学": "生物",
    "历史": "历史",
    "政治": "政治",
    "地理": "地理",
    "信息技术": "信息",
    "文综": "文综",
    "理综": "理综",
}

SUBJECT_COLORS = {
    "语文": "#F472B6",
    "数学": "#38BDF8",
    "英语": "#A78BFA",
    "物理": "#60A5FA",
    "化学": "#34D399",
    "生物学": "#2DD4BF",
    "历史": "#FBBF24",
    "政治": "#FB923C",
    "地理": "#FACC15",
    "信息技术": "#94A3B8",
    "文综": "#F59E0B",
    "理综": "#22D3EE",
}

NON_EXAM_RE = re.compile(r"(问卷|调查|投票|报名|征集|统计表|满意度|选课意向)")
MINI_PRACTICE_RE = re.compile(r"(小题练|小题|听力|默写|单词|背诵|限时练|早读|微测|小测|选填)")
MAJOR_KEYWORD_RE = re.compile(r"(期中|期末|联考|一模|二模|三模|模拟|质检|质量检测|阶段检测|阶段性检测|素质检测|月考|调研|大联考)")

FINE_LEVEL_RE = re.compile(r"^[A-D][1-5]$|^E$")

# 单科完整卷最低满分阈值
FULL_MARK_MIN = {
    "语文": 100.0,
    "数学": 100.0,
    "英语": 100.0,
    "物理": 90.0,
    "化学": 90.0,
    "生物学": 90.0,
    "历史": 90.0,
    "政治": 90.0,
    "地理": 90.0,
}

# 标准完整卷满分（用于折算总分与异常分母修正）
STANDARD_FULL_MARK = {
    "语文": 150.0,
    "数学": 150.0,
    "英语": 150.0,
    "物理": 100.0,
    "化学": 100.0,
    "生物学": 100.0,
    "历史": 100.0,
    "政治": 100.0,
    "地理": 100.0,
}


def to_float(v: Any) -> Optional[float]:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        if math.isnan(v) or math.isinf(v):
            return None
        return float(v)
    try:
        s = str(v).strip().replace("%", "")
        if not s:
            return None
        return float(s)
    except ValueError:
        return None


def to_int(v: Any) -> Optional[int]:
    f = to_float(v)
    return int(round(f)) if f is not None else None


def parse_date(v: Any) -> Optional[str]:
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m = re.search(r"(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})", s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return None


def days_between(d1: Optional[str], d2: Optional[str]) -> int:
    if not d1 or not d2:
        return 9999
    try:
        dt1 = datetime.strptime(d1, "%Y-%m-%d")
        dt2 = datetime.strptime(d2, "%Y-%m-%d")
        return abs((dt2 - dt1).days)
    except ValueError:
        return 9999


def is_fine_rank_level(level: Optional[str]) -> bool:
    if not level:
        return False
    s = str(level).strip()
    if s.endswith("等"):
        return False
    return bool(FINE_LEVEL_RE.match(s))


def clean_exam_title(title: str) -> str:
    """清理冗余括号后缀以生成更易读的展示名称。"""
    t = re.sub(r"\s+", " ", str(title or "").strip())
    return t


def normalize_subject(sub: Any) -> str:
    s = str(sub or "").strip()
    if s == "生物":
        return "生物学"
    if s == "思想政治":
        return "政治"
    return s


def fmt_num(v: Optional[float], digits: int = 1) -> str:
    if v is None:
        return "-"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.{digits}f}"


def safe_mean(vals: List[float]) -> Optional[float]:
    return sum(vals) / len(vals) if vals else None


def safe_stdev(vals: List[float]) -> float:
    if len(vals) < 2:
        return 0.0
    return statistics.pstdev(vals)


# ---------------------------------------------------------------------------
# 1. 工作簿解析
# ---------------------------------------------------------------------------

def load_workbook_data(xlsx_path: Path) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    sheet_names = wb.sheetnames

    def read_sheet(name: str) -> Tuple[Dict[str, int], List[Tuple[Any, ...]]]:
        if name not in wb.sheetnames:
            return {}, []
        ws = wb[name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return {}, []
        header = {str(col).strip(): i for i, col in enumerate(rows[0]) if col is not None}
        return header, [r for r in rows[1:] if any(x is not None for x in r)]

    h_overview, r_overview = read_sheet("历次考试总览")
    h_detail, r_detail = read_sheet("单科成绩与年段排名明细")
    h_kp, r_kp = read_sheet("薄弱知识点与丢分诊断")

    if not r_overview and not r_detail:
        raise ValueError("工作簿中未找到有效的《历次考试总览》或《单科成绩与年段排名明细》数据。")

    def get(row: Tuple[Any, ...], h: Dict[str, int], key: str) -> Any:
        i = h.get(key)
        if i is None or i >= len(row):
            return None
        return row[i]

    # 解析单科明细并按 examId / (date, exam_name) 索引
    papers_raw: List[Dict[str, Any]] = []
    papers_by_exam_key: Dict[str, List[Dict[str, Any]]] = defaultdict(list)

    for row in r_detail:
        yr = str(get(row, h_detail, "学年") or "").strip()
        dt = parse_date(get(row, h_detail, "考试日期"))
        ename = clean_exam_title(get(row, h_detail, "考试名称") or "")
        sub = normalize_subject(get(row, h_detail, "学科"))
        if not sub or not ename:
            continue
        final_score = to_float(get(row, h_detail, "最终得分(赋分)"))
        raw_score = to_float(get(row, h_detail, "原始卷面分"))
        is_assigned = str(get(row, h_detail, "是否赋分") or "").strip() == "是"
        full_mark = to_float(get(row, h_detail, "满分"))
        rate = to_float(get(row, h_detail, "得分率"))
        if rate is None and final_score is not None and full_mark and full_mark > 0:
            rate = final_score / full_mark
        if raw_score is None and not is_assigned:
            raw_score = final_score

        g_lvl = get(row, h_detail, "单科年段等级")
        g_pct = to_float(get(row, h_detail, "单科年段精确百分位"))
        g_rank = to_int(get(row, h_detail, "单科年段估算排名"))
        g_total = to_int(get(row, h_detail, "单科年段人数"))
        c_lvl = get(row, h_detail, "单科班级等级")
        c_pct = to_float(get(row, h_detail, "单科班级精确百分位"))
        c_rank = to_int(get(row, h_detail, "单科班级估算排名"))
        c_total = to_int(get(row, h_detail, "单科班级人数"))
        my_rank = to_float(get(row, h_detail, "学科诊断位次(myRank)"))
        sub_tag = str(get(row, h_detail, "学科标签") or "").strip() or None
        paper_lvl = str(get(row, h_detail, "试卷等级") or "").strip() or None
        kp_hint = str(get(row, h_detail, "知识点掌握提示") or "").strip() or None
        exam_id = str(get(row, h_detail, "examId") or "").strip() or f"{dt}|{ename}"

        # 判断单科是否拥有真实细分排名
        has_true_rank = is_fine_rank_level(g_lvl) and g_pct is not None

        item = {
            "year": yr,
            "date": dt,
            "exam_name": ename,
            "exam_id": exam_id,
            "subject": sub,
            "final_score": final_score,
            "raw_score": raw_score,
            "is_assigned": is_assigned,
            "full_mark": full_mark,
            "rate": rate,
            "grade_level": str(g_lvl).strip() if g_lvl else None,
            "grade_pct": g_pct,
            "grade_rank": g_rank,
            "grade_total": g_total,
            "class_level": str(c_lvl).strip() if c_lvl else None,
            "class_pct": c_pct,
            "class_rank": c_rank,
            "class_total": c_total,
            "has_true_rank": has_true_rank,
            "my_rank": my_rank,
            "tag": sub_tag,
            "paper_level": paper_lvl,
            "kp_hint": kp_hint,
        }
        papers_raw.append(item)
        papers_by_exam_key[exam_id].append(item)

    # 解析考试总览
    exams_raw: List[Dict[str, Any]] = []
    for row in r_overview:
        yr = str(get(row, h_overview, "学年") or "").strip()
        dt = parse_date(get(row, h_overview, "考试日期"))
        ename = clean_exam_title(get(row, h_overview, "考试名称") or "")
        if not ename:
            continue
        exam_id = str(get(row, h_overview, "examId") or "").strip() or f"{dt}|{ename}"
        etype = str(get(row, h_overview, "考试类型") or "").strip()
        sub_cnt = to_int(get(row, h_overview, "参考科目数")) or 0
        total_final = to_float(get(row, h_overview, "总分(最终/赋分)"))
        total_raw = to_float(get(row, h_overview, "总分(原始卷面)"))
        total_full = to_float(get(row, h_overview, "总分满分"))

        g_lvl = get(row, h_overview, "年段等级")
        g_pct = to_float(get(row, h_overview, "年段精确百分位"))
        g_rank = to_int(get(row, h_overview, "年段估算排名"))
        g_total = to_int(get(row, h_overview, "年段参考人数"))
        c_lvl = get(row, h_overview, "班级等级")
        c_pct = to_float(get(row, h_overview, "班级精确百分位"))
        c_rank = to_int(get(row, h_overview, "班级估算排名"))
        c_total = to_int(get(row, h_overview, "班级参考人数"))
        diag_comment = str(get(row, h_overview, "学科诊断简评") or "").strip() or None
        diag_advice = str(get(row, h_overview, "学科诊断建议") or "").strip() or None

        # 关联子单科
        sub_papers = papers_by_exam_key.get(exam_id, [])
        if not sub_papers:
            # 兜底：从总览表各科列提取
            for s in STANDARD_SUBJECTS:
                cand_cols = [s, f"{s}(赋分)"]
                v = None
                for col in cand_cols:
                    if col in h_overview:
                        v = to_float(get(row, h_overview, col))
                        if v is not None:
                            break
                if v is not None:
                    raw_v = to_float(get(row, h_overview, f"{s}(原始)")) if f"{s}(原始)" in h_overview else v
                    fm = STANDARD_FULL_MARK.get(s, 100.0)
                    sub_papers.append({
                        "year": yr,
                        "date": dt,
                        "exam_name": ename,
                        "exam_id": exam_id,
                        "subject": s,
                        "final_score": v,
                        "raw_score": raw_v if raw_v is not None else v,
                        "is_assigned": raw_v is not None and raw_v != v,
                        "full_mark": fm,
                        "rate": v / fm if fm > 0 else None,
                        "grade_level": None,
                        "grade_pct": None,
                        "grade_rank": None,
                        "grade_total": None,
                        "class_level": None,
                        "class_pct": None,
                        "class_rank": None,
                        "class_total": None,
                        "has_true_rank": False,
                        "my_rank": None,
                        "tag": None,
                        "paper_level": None,
                        "kp_hint": None,
                    })

        has_true_rank = is_fine_rank_level(g_lvl) and g_pct is not None

        exams_raw.append({
            "year": yr,
            "date": dt,
            "exam_name": ename,
            "exam_id": exam_id,
            "exam_type": etype,
            "subject_count": max(sub_cnt, len(sub_papers)),
            "total_final": total_final,
            "total_raw": total_raw,
            "total_full": total_full,
            "grade_level": str(g_lvl).strip() if g_lvl else None,
            "grade_pct": g_pct,
            "grade_rank": g_rank,
            "grade_total": g_total,
            "class_level": str(c_lvl).strip() if c_lvl else None,
            "class_pct": c_pct,
            "class_rank": c_rank,
            "class_total": c_total,
            "has_true_rank": has_true_rank,
            "diag_comment": diag_comment,
            "diag_advice": diag_advice,
            "papers": sub_papers,
        })

    # 解析知识点表
    kp_rows: List[Dict[str, Any]] = []
    for row in r_kp:
        yr = str(get(row, h_kp, "学年") or "").strip()
        dt = parse_date(get(row, h_kp, "考试日期"))
        ename = clean_exam_title(get(row, h_kp, "考试名称") or "")
        sub = normalize_subject(get(row, h_kp, "学科"))
        dtype = str(get(row, h_kp, "诊断类型") or "").strip()
        kp_name = str(get(row, h_kp, "知识点名称") or "").strip()
        weight = to_float(get(row, h_kp, "权重/分值"))
        mastery = to_float(get(row, h_kp, "我的掌握率"))
        qno = str(get(row, h_kp, "错题题号") or "").strip() or None
        cls_rate_raw = str(get(row, h_kp, "班级平均得分率") or "").strip() or None
        cls_rate = None
        if cls_rate_raw:
            nums = [float(x) for x in re.findall(r"[\d.]+", cls_rate_raw)]
            if nums:
                cls_rate = sum(nums) / len(nums)
        kp_rows.append({
            "year": yr,
            "date": dt,
            "exam_name": ename,
            "subject": sub,
            "diag_type": dtype,
            "kp_name": kp_name,
            "weight": weight,
            "mastery": mastery,
            "qno": qno,
            "class_rate": cls_rate,
        })

    return {
        "sheet_names": sheet_names,
        "exams_raw": exams_raw,
        "papers_raw": papers_raw,
        "kp_rows": kp_rows,
    }


# ---------------------------------------------------------------------------
# 2. 元信息推断与四级清洗/去重引擎
# ---------------------------------------------------------------------------

def detect_school_name(exams: List[Dict[str, Any]]) -> Optional[str]:
    """从考试名称中自动探测学校名称（无硬编码）。"""
    patterns = [
        r"([\u4e00-\u9fa5]{2,8}(?:中学|高中|一中|二中|三中|四中|五中|六中|七中|八中|九中|十中|附中|实验学校|外国语学校))",
    ]
    counter: Counter = Counter()
    for ex in exams:
        name = ex["exam_name"]
        for pat in patterns:
            for m in re.finditer(pat, name):
                cand = m.group(1)
                # 排除“联考/十校/六校/市高”等干扰
                if any(bad in cand for bad in ["联考", "十校", "六校", "学年", "学期", "年级", "全市"]):
                    continue
                # 清理前导连字符/品牌词
                cand = re.sub(r"^(?:智学大联考|皖智|天一|安徽|省|市)", "", cand)
                if len(cand) >= 3:
                    counter[cand] += 1
    if not counter:
        return None
    top_name, top_cnt = counter.most_common(1)[0]
    return top_name if top_cnt >= 2 else None


def detect_cohort_label(exams: List[Dict[str, Any]], years: List[str]) -> str:
    """推断届别/年级标签（如 2023级），纯中性表述，不涉及考试结局。"""
    m_counts: Counter = Counter()
    for ex in exams:
        for m in re.finditer(r"(20\d{2})级", ex["exam_name"]):
            m_counts[m.group(1)] += 1
    if m_counts:
        return f"{m_counts.most_common(1)[0][0]}级"
    if years:
        m0 = re.match(r"(\d{4})-\d{4}", years[0])
        if m0:
            return f"{m0.group(1)}级"
    return "高中三年"


def infer_grade_labels(years: List[str]) -> Dict[str, str]:
    """将学年映射为高一/高二/高三（若不足或超过 3 学年则自适应命名）。"""
    n = len(years)
    mapping = {}
    if n == 3:
        labels = ["高一", "高二", "高三"]
    elif n == 2:
        labels = ["第一学年", "第二学年"]
    elif n == 1:
        labels = ["当前学年"]
    else:
        labels = [f"第{i+1}学年" for i in range(n)]
    for y, lbl in zip(years, labels):
        mapping[y] = lbl
    return mapping


def is_full_paper(paper: Dict[str, Any]) -> bool:
    """判断单科试卷是否为完整卷（而非小题练/单项练/听力）。"""
    name = paper["exam_name"]
    sub = paper["subject"]
    fm = paper["full_mark"]
    if NON_EXAM_RE.search(name):
        return False
    if MINI_PRACTICE_RE.search(name):
        return False
    min_fm = FULL_MARK_MIN.get(sub, 80.0)
    if fm is None or fm < min_fm:
        return False
    return True


def exam_core_fingerprint(ex: Dict[str, Any]) -> Dict[str, float]:
    """提取非赋分核心科目的原始得分指纹，用于识别同一场大考的原始/赋分/补录版本。"""
    fp: Dict[str, float] = {}
    for p in ex["papers"]:
        sub = p["subject"]
        sc = p["raw_score"] if p["raw_score"] is not None else p["final_score"]
        if sc is not None and sub in CORE_NON_ASSIGNED:
            fp[sub] = round(sc, 1)
    return fp


def same_major_exam(a: Dict[str, Any], b: Dict[str, Any]) -> bool:
    """判断两场多科大考是否为同一场考试的不同录入版本（如原始分 vs 赋分、总补录 vs 一组）。"""
    if a["year"] != b["year"]:
        return False
    fp_a = exam_core_fingerprint(a)
    fp_b = exam_core_fingerprint(b)
    common = set(fp_a.keys()) & set(fp_b.keys())
    if len(common) < 3:
        return False
    exact_matches = sum(1 for k in common if abs(fp_a[k] - fp_b[k]) <= 0.5)
    # 至少 3 科核心非赋分科目完全一致（允许最多 1 科存在 0.5 分四舍五入差异）
    if exact_matches == len(common) and exact_matches >= 3:
        # 进一步确认科目数大致相当，且若日期相差较大(>14天)则要求至少 4 科完全一致或分数极高吻合
        day_diff = days_between(a["date"], b["date"])
        if day_diff <= 14:
            return True
        if exact_matches >= 4:
            return True
    return False


def is_partial_split_of_major(combo_ex: Dict[str, Any], major_ex: Dict[str, Any]) -> bool:
    """判断一场 2~3 科联考是否为某场多科大考的拆卷原始分版本（如天一联考拆卷）。"""
    if combo_ex["year"] != major_ex["year"]:
        return False
    if days_between(combo_ex["date"], major_ex["date"]) > 15:
        return False
    # 至少有 2 门非赋分核心科目得分完全吻合
    major_map = {p["subject"]: (p["raw_score"] if p["raw_score"] is not None else p["final_score"]) for p in major_ex["papers"]}
    matched_core = 0
    total_core = 0
    for p in combo_ex["papers"]:
        sub = p["subject"]
        sc = p["raw_score"] if p["raw_score"] is not None else p["final_score"]
        if sub in CORE_NON_ASSIGNED and sc is not None and sub in major_map and major_map[sub] is not None:
            total_core += 1
            if abs(sc - major_map[sub]) <= 0.5:
                matched_core += 1
    if total_core >= 2 and matched_core == total_core:
        # 并且名称不能是“统一作业/合格考/小题练”
        if not re.search(r"(统一作业|合格考|小题|周测)", combo_ex["exam_name"]):
            return True
    return False


def recompute_exam_totals(ex: Dict[str, Any]) -> None:
    """基于实际参考单科重算真实总分满分、真实最终总分、原始总分与真实得分率。"""
    papers = ex["papers"]
    if not papers:
        return
    sum_final = 0.0
    sum_raw = 0.0
    sum_full = 0.0
    has_any_raw_diff = False
    valid_cnt = 0
    for p in papers:
        fs = p["final_score"]
        rs = p["raw_score"] if p["raw_score"] is not None else fs
        fm = p["full_mark"] or STANDARD_FULL_MARK.get(p["subject"], 100.0)
        if fs is not None and fm > 0:
            sum_final += fs
            sum_raw += (rs if rs is not None else fs)
            sum_full += fm
            valid_cnt += 1
            if rs is not None and abs(fs - rs) > 1e-6:
                has_any_raw_diff = True

    if valid_cnt > 0 and sum_full > 0:
        ex["computed_final"] = round(sum_final, 1)
        ex["computed_raw"] = round(sum_raw, 1)
        ex["computed_full"] = round(sum_full, 1)
        ex["computed_rate"] = round(sum_final / sum_full, 4)
        ex["assigned_bonus"] = round(sum_final - sum_raw, 1) if has_any_raw_diff else 0.0
    else:
        ex["computed_final"] = ex["total_final"]
        ex["computed_raw"] = ex["total_raw"] or ex["total_final"]
        ex["computed_full"] = ex["total_full"]
        ex["computed_rate"] = (
            round(ex["total_final"] / ex["total_full"], 4)
            if (ex["total_final"] is not None and ex["total_full"])
            else None
        )
        ex["assigned_bonus"] = 0.0


def pick_best_display_name(cluster: List[Dict[str, Any]]) -> str:
    """从合并后的同场考试集群中选择最自然、信息完整的名称。"""
    def score_name(e: Dict[str, Any]) -> Tuple[int, int]:
        n = e["exam_name"]
        pen = 0
        if "原始" in n:
            pen -= 2
        if "补录" in n or "一组" in n:
            pen -= 1
        if "赋分" in n:
            pen += 1
        return (pen, len(n))

    best = max(cluster, key=score_name)["exam_name"]
    # 去掉过于技术化的后缀括号与末尾“赋分/原始分”字样，使标题更干净
    cleaned = re.sub(r"[（(](?:原始分|赋分后版本|赋分成绩|赋分|全科赋分|总补录|全)[）)]", "", best).strip()
    cleaned = re.sub(r"^[（(]一组[）)]", "", cleaned).strip()
    cleaned = re.sub(r"(?:赋分后版本|赋分成绩|赋分|原始分)$", "", cleaned).strip()
    return cleaned or best


def merge_major_cluster(cluster: List[Dict[str, Any]], split_children: List[Dict[str, Any]]) -> Dict[str, Any]:
    """将同一场大考的原始分/赋分/补录/拆卷版本合并为唯一规范记录。"""
    # 最早实际考试日期（如 1 月期末与 5 月补录合并后保留 1 月日期）
    valid_dates = [e["date"] for e in cluster if e["date"]]
    canonical_date = min(valid_dates) if valid_dates else None

    # 选出最完整的主行（优先赋分后总分最高且参考科目最全）
    for e in cluster:
        recompute_exam_totals(e)

    def primary_rank(e: Dict[str, Any]) -> Tuple[int, float, int]:
        has_assigned_kw = 1 if ("赋分" in e["exam_name"] or (e.get("assigned_bonus") or 0) != 0) else 0
        return (len(e["papers"]), e.get("computed_final") or 0.0, has_assigned_kw)

    primary = max(cluster, key=primary_rank)

    # 合并每一科目的最终分（赋分）、原始分、真实细分排名(A1~E)、学科标签
    merged_papers_by_sub: Dict[str, Dict[str, Any]] = {}
    all_sources = list(cluster) + list(split_children)

    # 先按是否非赋分/原始分收集各科原始分与赋分
    sub_candidates: Dict[str, List[Tuple[Dict[str, Any], Dict[str, Any]]]] = defaultdict(list)
    for src in all_sources:
        for p in src["papers"]:
            sub_candidates[p["subject"]].append((src, p))

    for sub, pairs in sub_candidates.items():
        # 选择最终得分：优先标明 is_assigned 或名称含“赋分”的记录，其次取主行记录
        def pick_final(item: Tuple[Dict[str, Any], Dict[str, Any]]) -> Tuple[int, int, float]:
            src, p = item
            is_primary_src = 1 if src["exam_id"] == primary["exam_id"] else 0
            is_asg = 1 if (p["is_assigned"] or "赋分" in src["exam_name"]) else 0
            return (is_asg, is_primary_src, p["final_score"] or -1.0)

        best_src, best_p = max(pairs, key=pick_final)
        final_score = best_p["final_score"]

        # 寻找原始分：优先明确有 raw_score 且与赋分不同，或来自“原始分”/拆卷记录
        raw_score = None
        for src, p in pairs:
            if p["raw_score"] is not None and p["is_assigned"] and p["raw_score"] != p["final_score"]:
                raw_score = p["raw_score"]
                break
        if raw_score is None:
            for src, p in pairs:
                if "原始" in src["exam_name"] or src in split_children or (not p["is_assigned"] and "赋分" not in src["exam_name"]):
                    if p["final_score"] is not None:
                        raw_score = p["final_score"]
                        break
        if raw_score is None:
            raw_score = best_p["raw_score"] if best_p["raw_score"] is not None else final_score

        # 寻找真实细分排名 (A1~E)
        true_rank_p = next((p for _, p in pairs if p["has_true_rank"]), None)
        tag_p = next((p for _, p in pairs if p["tag"]), None)
        my_rank_p = next((p for _, p in pairs if p["my_rank"] is not None), None)
        hint_p = next((p for _, p in pairs if p["kp_hint"]), None)

        fm = best_p["full_mark"] or STANDARD_FULL_MARK.get(sub, 100.0)
        mp = dict(best_p)
        mp["date"] = canonical_date
        mp["exam_name"] = pick_best_display_name(cluster)
        mp["final_score"] = final_score
        mp["raw_score"] = raw_score
        mp["is_assigned"] = raw_score is not None and final_score is not None and abs(final_score - raw_score) > 1e-6
        mp["full_mark"] = fm
        mp["rate"] = round(final_score / fm, 4) if (final_score is not None and fm > 0) else None
        if true_rank_p:
            mp["has_true_rank"] = True
            mp["grade_level"] = true_rank_p["grade_level"]
            mp["grade_pct"] = true_rank_p["grade_pct"]
            mp["grade_rank"] = true_rank_p["grade_rank"]
            mp["grade_total"] = true_rank_p["grade_total"]
            mp["class_level"] = true_rank_p["class_level"]
            mp["class_pct"] = true_rank_p["class_pct"]
            mp["class_rank"] = true_rank_p["class_rank"]
            mp["class_total"] = true_rank_p["class_total"]
        if tag_p:
            mp["tag"] = tag_p["tag"]
        if my_rank_p:
            mp["my_rank"] = my_rank_p["my_rank"]
        if hint_p:
            mp["kp_hint"] = hint_p["kp_hint"]
        merged_papers_by_sub[sub] = mp

    # 保持标准学科顺序
    ordered_papers = sorted(
        merged_papers_by_sub.values(),
        key=lambda p: STANDARD_SUBJECTS.index(p["subject"]) if p["subject"] in STANDARD_SUBJECTS else 99,
    )

    # 挂载真实细分总排名（若合并集群中任一版本拥有 A1~E 真实位次）
    true_rank_ex = next((e for e in cluster if e["has_true_rank"]), None)
    diag_ex = next((e for e in cluster if e["diag_comment"]), None)

    merged = {
        "year": primary["year"],
        "date": canonical_date,
        "exam_name": pick_best_display_name(cluster),
        "raw_names": [e["exam_name"] for e in all_sources],
        "merged_count": len(all_sources),
        "exam_id": primary["exam_id"],
        "category": "multi_major",
        "subject_count": len(ordered_papers),
        "papers": ordered_papers,
        "has_true_rank": true_rank_ex is not None,
        "grade_level": true_rank_ex["grade_level"] if true_rank_ex else primary["grade_level"],
        "grade_pct": true_rank_ex["grade_pct"] if true_rank_ex else None,
        "grade_rank": true_rank_ex["grade_rank"] if true_rank_ex else None,
        "grade_total": true_rank_ex["grade_total"] if true_rank_ex else primary["grade_total"],
        "class_level": true_rank_ex["class_level"] if true_rank_ex else primary["class_level"],
        "class_pct": true_rank_ex["class_pct"] if true_rank_ex else None,
        "class_rank": true_rank_ex["class_rank"] if true_rank_ex else None,
        "class_total": true_rank_ex["class_total"] if true_rank_ex else primary["class_total"],
        "diag_comment": diag_ex["diag_comment"] if diag_ex else None,
        "diag_advice": diag_ex["diag_advice"] if diag_ex else None,
    }
    recompute_exam_totals(merged)
    return merged


def clean_and_classify(raw_data: Dict[str, Any]) -> Dict[str, Any]:
    exams_raw = raw_data["exams_raw"]
    non_exam_records: List[Dict[str, Any]] = []
    major_candidates: List[Dict[str, Any]] = []
    combo_candidates: List[Dict[str, Any]] = []
    single_candidates: List[Dict[str, Any]] = []

    for ex in exams_raw:
        if NON_EXAM_RE.search(ex["exam_name"]):
            recompute_exam_totals(ex)
            non_exam_records.append(ex)
            continue
        sc = ex["subject_count"]
        if sc >= 4:
            major_candidates.append(ex)
        elif 2 <= sc <= 3:
            combo_candidates.append(ex)
        else:
            single_candidates.append(ex)

    # 1. 多科大考聚类去重
    major_candidates.sort(key=lambda e: (e["date"] or "", e["exam_name"]))
    clusters: List[List[Dict[str, Any]]] = []
    for ex in major_candidates:
        placed = False
        for cl in clusters:
            if any(same_major_exam(ex, member) for member in cl):
                cl.append(ex)
                placed = True
                break
        if not placed:
            clusters.append([ex])

    # 2. 检查 2~3 科联考是否为某场多科大考的拆卷原始分（如天一10月联考）
    absorbed_combo_ids = set()
    cluster_splits: List[List[Dict[str, Any]]] = [[] for _ in clusters]
    for ci, cl in enumerate(clusters):
        for cex in combo_candidates:
            if cex["exam_id"] in absorbed_combo_ids:
                continue
            if any(is_partial_split_of_major(cex, member) for member in cl):
                cluster_splits[ci].append(cex)
                absorbed_combo_ids.add(cex["exam_id"])

    major_exams = [
        merge_major_cluster(cl, sp) for cl, sp in zip(clusters, cluster_splits)
    ]
    major_exams.sort(key=lambda e: (e["date"] or "", e["exam_name"]))

    # 3. 处理剩余组合联练与单科考试
    other_exams: List[Dict[str, Any]] = []
    for ex in combo_candidates:
        if ex["exam_id"] in absorbed_combo_ids:
            continue
        recompute_exam_totals(ex)
        is_mini = bool(MINI_PRACTICE_RE.search(ex["exam_name"])) or (
            ex.get("computed_full") is not None and ex["computed_full"] < 150
        )
        ex["category"] = "single_mini" if is_mini else "combo_practice"
        ex["merged_count"] = 1
        if not ex["has_true_rank"]:
            ex["grade_pct"] = None
            ex["grade_rank"] = None
            ex["class_pct"] = None
            ex["class_rank"] = None
        other_exams.append(ex)

    for ex in single_candidates:
        recompute_exam_totals(ex)
        p0 = ex["papers"][0] if ex["papers"] else None
        full_ok = is_full_paper(p0) if p0 else False
        ex["category"] = "single_full" if full_ok else "single_mini"
        ex["merged_count"] = 1
        if not ex["has_true_rank"]:
            ex["grade_pct"] = None
            ex["grade_rank"] = None
            ex["class_pct"] = None
            ex["class_rank"] = None
        other_exams.append(ex)

    all_clean_exams = sorted(
        major_exams + other_exams,
        key=lambda e: (e["date"] or "", e["exam_name"]),
    )

    # 4. 汇总去重后的全部单科试卷
    all_clean_papers: List[Dict[str, Any]] = []
    for ex in all_clean_exams:
        for p in ex["papers"]:
            p_copy = dict(p)
            p_copy["exam_category"] = ex["category"]
            p_copy["is_full_paper"] = True if ex["category"] == "multi_major" else is_full_paper(p_copy)
            all_clean_papers.append(p_copy)

    # 5. 清洗知识点表（剔除非考试记录）
    non_exam_names = {e["exam_name"] for e in non_exam_records}
    clean_kps = [k for k in raw_data["kp_rows"] if k["exam_name"] not in non_exam_names]

    return {
        "raw_exam_count": len(exams_raw),
        "raw_paper_count": len(raw_data["papers_raw"]),
        "merged_duplicate_count": len(exams_raw) - len(non_exam_records) - len(all_clean_exams),
        "non_exam_records": non_exam_records,
        "major_exams": major_exams,
        "all_exams": all_clean_exams,
        "all_papers": all_clean_papers,
        "clean_kps": clean_kps,
    }


# ---------------------------------------------------------------------------
# 3. 多维指标计算、知识点演进与动态叙事引擎
# ---------------------------------------------------------------------------

def detect_primary_subjects(cleaned: Dict[str, Any], years: List[str]) -> List[str]:
    """动态识别学生最终选科组合（默认取后两学年或最近一学年大考中高频出现的 6 科）。"""
    majors = cleaned["major_exams"]
    target_years = years[1:] if len(years) >= 2 else years
    counter: Counter = Counter()
    for ex in majors:
        if ex["year"] in target_years:
            for p in ex["papers"]:
                if p["subject"] in STANDARD_FULL_MARK:
                    counter[p["subject"]] += 1
    if not counter:
        for p in cleaned["all_papers"]:
            if p["subject"] in STANDARD_FULL_MARK:
                counter[p["subject"]] += 1
    # 至少出现过或取前 6 科
    top_subs = [s for s, _ in counter.most_common(6)]
    top_subs.sort(key=lambda s: STANDARD_SUBJECTS.index(s) if s in STANDARD_SUBJECTS else 99)
    return top_subs


def combo_short_name(primary_subs: List[str]) -> str:
    """根据主修选科动态生成组合简称（如 物化生、物化地、史政地 等）。"""
    electives = [s for s in primary_subs if s not in ("语文", "数学", "英语")]
    short_map = {
        "物理": "物", "历史": "史", "化学": "化", "生物学": "生", "政治": "政", "地理": "地"
    }
    chars = "".join(short_map.get(s, s[0]) for s in electives[:3])
    return chars if chars else "综合"


def compute_weekly_streak(dates: List[str]) -> int:
    """计算最长连续有考试记录的周数。"""
    weeks = set()
    for d in dates:
        if not d:
            continue
        dt = datetime.strptime(d, "%Y-%m-%d")
        iso = dt.isocalendar()
        weeks.add(iso[0] * 53 + iso[1])
    if not weeks:
        return 0
    sorted_w = sorted(weeks)
    best = cur = 1
    for i in range(1, len(sorted_w)):
        if sorted_w[i] - sorted_w[i - 1] <= 1:
            cur += 1
            best = max(best, cur)
        else:
            cur = 1
    return best


def compute_kp_analytics(clean_kps: List[Dict[str, Any]], primary_subs: List[str]) -> Dict[str, Any]:
    """深度挖掘知识点掌握轨迹、攻克进化史、宿敌榜与失分难度分层。"""
    kp_timeline: Dict[Tuple[str, str], List[Tuple[str, float]]] = defaultdict(list)
    loss_counter: Counter = Counter()
    easy_loss_list: List[Dict[str, Any]] = []
    mid_loss_cnt = 0
    hard_loss_cnt = 0
    loss_by_sub: Dict[str, Counter] = defaultdict(Counter)
    easy_kp_counter: Counter = Counter()

    for k in clean_kps:
        sub = k["subject"]
        kp = k["kp_name"]
        if not kp or kp in ("其他", "默认", f"高中{sub}(默认)"):
            continue
        if k["diag_type"] == "知识点掌握" and k["mastery"] is not None:
            kp_timeline[(sub, kp)].append((k["date"] or "", k["mastery"]))
        elif k["diag_type"] == "丢分诊断":
            loss_counter[(sub, kp)] += 1
            loss_by_sub[sub][kp] += 1
            cr = k["class_rate"]
            if cr is not None:
                if cr >= 75.0:
                    easy_loss_list.append({
                        "date": k["date"],
                        "exam": k["exam_name"],
                        "subject": sub,
                        "kp": kp,
                        "class_rate": round(cr, 1),
                    })
                    easy_kp_counter[(sub, kp)] += 1
                elif cr <= 35.0:
                    hard_loss_cnt += 1
                else:
                    mid_loss_cnt += 1

    # 1. 攻克进化史：出现 >= 4 次，前半程 < 78%，后半程提升 >= 12%
    conquered = []
    for (sub, kp), pts in kp_timeline.items():
        if len(pts) < 4:
            continue
        pts_sorted = sorted(pts, key=lambda x: x[0])
        mid = len(pts_sorted) // 2
        early = sum(p[1] for p in pts_sorted[:mid]) / mid
        late = sum(p[1] for p in pts_sorted[mid:]) / (len(pts_sorted) - mid)
        delta = late - early
        if early < 78.0 and delta >= 12.0:
            conquered.append({
                "subject": sub,
                "kp": kp,
                "early": round(early, 1),
                "late": round(late, 1),
                "delta": round(delta, 1),
                "count": len(pts_sorted),
                "color": SUBJECT_COLORS.get(sub, "#38BDF8"),
            })
    conquered.sort(key=lambda x: (x["delta"], x["late"], x["count"]), reverse=True)

    # 2. 宿敌知识点：出现 >= 4 次且平均掌握率偏低（或低掌握次数多），支持按学科筛选
    nemesis_all = []
    for (sub, kp), pts in kp_timeline.items():
        if len(pts) < 4:
            continue
        avg_m = sum(p[1] for p in pts) / len(pts)
        low_cnt = sum(1 for p in pts if p[1] < 70.0)
        if low_cnt >= 2 and avg_m < 80.0:
            nemesis_all.append({
                "subject": sub,
                "kp": kp,
                "avg_mastery": round(avg_m, 1),
                "count": len(pts),
                "low_count": low_cnt,
                "color": SUBJECT_COLORS.get(sub, "#FB7185"),
            })
    nemesis_all.sort(key=lambda x: (x["avg_mastery"], -x["low_count"], -x["count"]))

    # 3. 高频丢分诊断 Top 榜（按学科）
    top_loss_overall = [
        {"subject": sub, "kp": kp, "count": cnt, "color": SUBJECT_COLORS.get(sub, "#F59E0B")}
        for (sub, kp), cnt in loss_counter.most_common(15)
    ]

    # 4. 按主修学科统计平均掌握率
    sub_mastery_summary = []
    for sub in primary_subs:
        vals = [m for (s, _), pts in kp_timeline.items() if s == sub for _, m in pts]
        unique_kps = sum(1 for (s, _) in kp_timeline.keys() if s == sub)
        if vals:
            sub_mastery_summary.append({
                "subject": sub,
                "short": SUBJECT_SHORT.get(sub, sub),
                "avg_mastery": round(sum(vals) / len(vals), 1),
                "records": len(vals),
                "unique_kps": unique_kps,
                "color": SUBJECT_COLORS.get(sub, "#38BDF8"),
            })

    easy_top = [
        {"subject": sub, "kp": kp, "count": cnt, "color": SUBJECT_COLORS.get(sub, "#38BDF8")}
        for (sub, kp), cnt in easy_kp_counter.most_common(8)
    ]

    return {
        "total_records": len(clean_kps),
        "unique_kp_count": len(kp_timeline),
        "conquered": conquered[:12],
        "nemesis": nemesis_all[:24],
        "top_loss": top_loss_overall,
        "sub_mastery": sub_mastery_summary,
        "loss_tiers": {
            "easy": len(easy_loss_list),
            "mid": mid_loss_cnt,
            "hard": hard_loss_cnt,
            "total": len(easy_loss_list) + mid_loss_cnt + hard_loss_cnt,
            "easy_top": easy_top,
        },
    }


def compute_analytics(cleaned: Dict[str, Any], args: argparse.Namespace) -> Dict[str, Any]:
    all_exams = cleaned["all_exams"]
    major_exams = cleaned["major_exams"]
    all_papers = cleaned["all_papers"]
    full_papers = [p for p in all_papers if p["is_full_paper"] and p["rate"] is not None]
    mini_papers = [p for p in all_papers if not p["is_full_paper"]]

    years = sorted({e["year"] for e in all_exams if e["year"]})
    grade_map = infer_grade_labels(years)
    primary_subs = detect_primary_subjects(cleaned, years)
    combo_name = combo_short_name(primary_subs)

    detected_school = detect_school_name(all_exams)
    school_display = None if args.hide_school else (args.school or detected_school)
    cohort_label = detect_cohort_label(all_exams, years)
    student_display = args.name or f"{cohort_label} · {combo_name}行者"

    valid_dates = sorted([e["date"] for e in all_exams if e["date"]])
    start_date = valid_dates[0] if valid_dates else ""
    end_date = valid_dates[-1] if valid_dates else ""
    span_days = days_between(start_date, end_date) + 1 if (start_date and end_date) else 0

    # --- 月度密度 & 984 天日历热力图 ---
    day_exams: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    month_counts: Counter = Counter()
    for ex in all_exams:
        d = ex["date"]
        if not d:
            continue
        month_counts[d[:7]] += 1
        day_exams[d].append({
            "name": ex["exam_name"],
            "cat": ex["category"],
            "score": fmt_num(ex.get("computed_final")),
            "full": fmt_num(ex.get("computed_full")),
            "rate": round(ex["computed_rate"] * 100, 1) if ex.get("computed_rate") is not None else None,
        })

    busiest_month, busiest_month_cnt = month_counts.most_common(1)[0] if month_counts else ("-", 0)
    longest_week_streak = compute_weekly_streak(valid_dates)

    # 连续高强度月段（>=10 场/月）
    intense_months = sorted([m for m, c in month_counts.items() if c >= 10])

    # --- 三年主修学科统计（基于完整卷） ---
    sub_stats_overall: List[Dict[str, Any]] = []
    sub_series_by_subject: Dict[str, List[Dict[str, Any]]] = {}
    for sub in primary_subs:
        sp = [p for p in full_papers if p["subject"] == sub]
        sp.sort(key=lambda p: (p["date"] or "", p["exam_name"]))
        rates = [p["rate"] * 100.0 for p in sp if p["rate"] is not None]
        if not rates:
            continue
        avg_rate = sum(rates) / len(rates)
        std_rate = safe_stdev(rates)
        # 仅在常规标准满分（150 或 100）中找最高分，若无则取全部完整卷最高分
        std_fm = STANDARD_FULL_MARK.get(sub, 100.0)
        std_sp = [p for p in sp if p["full_mark"] and abs(p["full_mark"] - std_fm) < 1.0]
        peak_pool = std_sp if std_sp else sp
        best_p = max(peak_pool, key=lambda p: (p["final_score"] or 0.0, p["rate"] or 0.0))
        best_rate_p = max(sp, key=lambda p: (p["rate"] or 0.0, p["final_score"] or 0.0))

        # 计算前期 vs 后期趋势斜率
        if len(rates) >= 4:
            k = max(2, len(rates) // 3)
            trend_delta = (sum(rates[-k:]) / k) - (sum(rates[:k]) / k)
        else:
            trend_delta = 0.0

        # 每年平均得分率
        yearly_rates = {}
        for y in years:
            yr_r = [p["rate"] * 100.0 for p in sp if p["year"] == y]
            yearly_rates[y] = round(sum(yr_r) / len(yr_r), 1) if yr_r else None

        # 完整卷满分次数（>=99.9%）
        full_score_cnt = sum(1 for p in sp if p["rate"] is not None and p["rate"] >= 0.999)
        sub_stats_overall.append({
            "subject": sub,
            "short": SUBJECT_SHORT.get(sub, sub),
            "color": SUBJECT_COLORS.get(sub, "#38BDF8"),
            "count": len(sp),
            "avg_rate": round(avg_rate, 1),
            "std_rate": round(std_rate, 1),
            "peak_score": best_p["final_score"],
            "peak_full": best_p["full_mark"],
            "peak_exam": best_p["exam_name"],
            "peak_date": best_p["date"],
            "peak_rate": round((best_rate_p["rate"] or 0.0) * 100.0, 1),
            "full_score_count": full_score_cnt,
            "trend_delta": round(trend_delta, 1),
            "yearly_rates": yearly_rates,
        })

        sub_series_by_subject[sub] = [
            {
                "date": p["date"],
                "year": p["year"],
                "grade": grade_map.get(p["year"], p["year"]),
                "exam": p["exam_name"],
                "score": p["final_score"],
                "raw": p["raw_score"],
                "full": p["full_mark"],
                "rate": round(p["rate"] * 100.0, 1),
                "is_major": p["exam_category"] == "multi_major",
                "true_rank": p["grade_rank"] if p["has_true_rank"] else None,
                "true_level": p["grade_level"] if p["has_true_rank"] else None,
            }
            for p in sp
        ]

    # --- 历次多科大考序列（用于三年主星轨曲线） ---
    major_series: List[Dict[str, Any]] = []
    for ex in major_exams:
        sub_breakdown = [
            {
                "subject": p["subject"],
                "short": SUBJECT_SHORT.get(p["subject"], p["subject"]),
                "score": p["final_score"],
                "raw": p["raw_score"],
                "full": p["full_mark"],
                "rate": round((p["rate"] or 0.0) * 100.0, 1),
                "color": SUBJECT_COLORS.get(p["subject"], "#38BDF8"),
                "true_rank": p["grade_rank"] if p["has_true_rank"] else None,
                "true_level": p["grade_level"] if p["has_true_rank"] else None,
            }
            for p in ex["papers"]
        ]
        # 仅计算主修 6 科得分率（便于高一 9 科与高二高三 6 科同口径比较！）
        p6 = [p for p in ex["papers"] if p["subject"] in primary_subs and p["final_score"] is not None and p["full_mark"]]
        p6_score = round(sum(p["final_score"] for p in p6), 1) if len(p6) == len(primary_subs) else None
        p6_full = round(sum(p["full_mark"] for p in p6), 1) if len(p6) == len(primary_subs) else None
        p6_rate = round((p6_score / p6_full) * 100.0, 1) if (p6_score is not None and p6_full) else None

        major_series.append({
            "date": ex["date"],
            "year": ex["year"],
            "grade": grade_map.get(ex["year"], ex["year"]),
            "name": ex["exam_name"],
            "subject_count": ex["subject_count"],
            "total_final": ex["computed_final"],
            "total_raw": ex["computed_raw"],
            "total_full": ex["computed_full"],
            "rate": round((ex["computed_rate"] or 0.0) * 100.0, 1),
            "p6_score": p6_score,
            "p6_full": p6_full,
            "p6_rate": p6_rate,
            "bonus": ex.get("assigned_bonus") or 0.0,
            "has_true_rank": ex["has_true_rank"],
            "grade_level": ex["grade_level"] if ex["has_true_rank"] else None,
            "grade_pct": round(ex["grade_pct"] * 100.0, 2) if (ex["has_true_rank"] and ex["grade_pct"] is not None) else None,
            "grade_rank": ex["grade_rank"] if ex["has_true_rank"] else None,
            "grade_total": ex["grade_total"] if ex["has_true_rank"] else None,
            "class_level": ex["class_level"] if ex["has_true_rank"] else None,
            "class_pct": round(ex["class_pct"] * 100.0, 2) if (ex["has_true_rank"] and ex["class_pct"] is not None) else None,
            "class_rank": ex["class_rank"] if ex["has_true_rank"] else None,
            "class_total": ex["class_total"] if ex["has_true_rank"] else None,
            "diag_comment": ex["diag_comment"],
            "subjects": sub_breakdown,
        })

    # --- 真实位次战报（A1~E 细分等级） ---
    true_rank_majors = [m for m in major_series if m["has_true_rank"] and m["grade_pct"] is not None]
    true_rank_singles = [
        {
            "date": p["date"],
            "exam": p["exam_name"],
            "subject": p["subject"],
            "score": p["final_score"],
            "full": p["full_mark"],
            "grade_level": p["grade_level"],
            "grade_pct": round(p["grade_pct"] * 100.0, 2),
            "grade_rank": p["grade_rank"],
            "grade_total": p["grade_total"],
            "class_rank": p["class_rank"],
            "class_total": p["class_total"],
            "color": SUBJECT_COLORS.get(p["subject"], "#38BDF8"),
        }
        for p in all_papers
        if p["has_true_rank"] and p["grade_pct"] is not None
    ]
    true_rank_singles.sort(key=lambda x: (x["grade_pct"], x["grade_rank"] or 9999))

    # --- 赋分红利统计 ---
    bonus_exams = [
        {
            "date": m["date"],
            "year": m["year"],
            "grade": m["grade"],
            "name": m["name"],
            "raw": m["total_raw"],
            "final": m["total_final"],
            "bonus": m["bonus"],
            "details": [
                {
                    "subject": s["short"],
                    "raw": s["raw"],
                    "final": s["score"],
                    "diff": round((s["score"] or 0) - (s["raw"] or 0), 1),
                }
                for s in m["subjects"]
                if s["raw"] is not None and s["score"] is not None and abs(s["score"] - s["raw"]) > 0.1
            ],
        }
        for m in major_series
        if m["bonus"] > 0
    ]
    bonus_exams.sort(key=lambda x: x["bonus"], reverse=True)

    # --- 系统学科标签统计（“很赞” vs “偏科”与反转洞察） ---
    tag_praise: Counter = Counter()
    tag_weak: Counter = Counter()
    for p in all_papers:
        if p["tag"] == "很赞":
            tag_praise[p["subject"]] += 1
        elif p["tag"] == "偏科":
            tag_weak[p["subject"]] += 1

    # 寻找最有故事感的反差科目：被标“偏科”次数最多的主修科，在后期创下的高光
    contrast_story = None
    for sub, wcnt in tag_weak.most_common():
        if sub in primary_subs and wcnt >= 3:
            sp_sub = [p for p in full_papers if p["subject"] == sub]
            if sp_sub:
                std_fm = STANDARD_FULL_MARK.get(sub, 100.0)
                pool = [p for p in sp_sub if p["full_mark"] and abs(p["full_mark"] - std_fm) < 1.0] or sp_sub
                best = max(pool, key=lambda p: p["final_score"] or 0.0)
                contrast_story = {
                    "subject": sub,
                    "weak_count": wcnt,
                    "peak_score": best["final_score"],
                    "peak_full": best["full_mark"],
                    "peak_date": best["date"],
                    "peak_exam": best["exam_name"],
                    "peak_rate": round((best["rate"] or 0.0) * 100.0, 1),
                }
                break

    # --- 满分与巅峰殿堂 ---
    full_score_hall = [
        {
            "date": p["date"],
            "year": p["year"],
            "grade": grade_map.get(p["year"], p["year"]),
            "exam": p["exam_name"],
            "subject": p["subject"],
            "score": p["final_score"],
            "full": p["full_mark"],
            "is_full_paper": p["is_full_paper"],
            "color": SUBJECT_COLORS.get(p["subject"], "#38BDF8"),
        }
        for p in all_papers
        if p["rate"] is not None and p["rate"] >= 0.999 and p["full_mark"] and p["full_mark"] >= 30
    ]
    full_score_hall.sort(key=lambda x: (x["date"] or "", x["full"] or 0), reverse=True)

    # --- 每年独立深度总结（高一 / 高二 / 高三） ---
    yearly_reports: List[Dict[str, Any]] = []
    for yi, y in enumerate(years):
        g_lbl = grade_map[y]
        y_exams = [e for e in all_exams if e["year"] == y]
        y_majors = [m for m in major_series if m["year"] == y]
        y_full_papers = [p for p in full_papers if p["year"] == y]
        y_mini_papers = [p for p in mini_papers if p["year"] == y]

        # 当年所有出现过的学科（完整卷）
        y_sub_list = []
        y_seen_subs = sorted(
            {p["subject"] for p in y_full_papers},
            key=lambda s: STANDARD_SUBJECTS.index(s) if s in STANDARD_SUBJECTS else 99,
        )
        for s in y_seen_subs:
            sp = [p for p in y_full_papers if p["subject"] == s]
            rates = [p["rate"] * 100.0 for p in sp]
            std_fm = STANDARD_FULL_MARK.get(s, 100.0)
            pool = [p for p in sp if p["full_mark"] and abs(p["full_mark"] - std_fm) < 1.0] or sp
            best = max(pool, key=lambda p: (p["final_score"] or 0.0, p["rate"] or 0.0))
            y_sub_list.append({
                "subject": s,
                "short": SUBJECT_SHORT.get(s, s),
                "color": SUBJECT_COLORS.get(s, "#38BDF8"),
                "is_primary": s in primary_subs,
                "count": len(sp),
                "avg_rate": round(sum(rates) / len(rates), 1),
                "std_rate": round(safe_stdev(rates), 1),
                "peak_score": best["final_score"],
                "peak_full": best["full_mark"],
                "peak_date": best["date"],
                "peak_exam": best["exam_name"],
            })

        y_sub_primary = [s for s in y_sub_list if s["is_primary"]]
        best_sub = max(y_sub_primary or y_sub_list, key=lambda s: s["avg_rate"]) if (y_sub_primary or y_sub_list) else None
        steadiest_sub = (
            min([s for s in (y_sub_primary or y_sub_list) if s["count"] >= 3] or (y_sub_primary or y_sub_list), key=lambda s: s["std_rate"])
            if (y_sub_primary or y_sub_list)
            else None
        )
        best_major = max(y_majors, key=lambda m: (m["rate"], m["total_final"] or 0)) if y_majors else None
        y_full_marks = [f for f in full_score_hall if f["year"] == y]
        y_months = Counter(e["date"][:7] for e in y_exams if e["date"])
        y_busiest_m, y_busiest_c = y_months.most_common(1)[0] if y_months else ("-", 0)

        # 当年大考主修 6 科均分率
        p6_rates = [m["p6_rate"] for m in y_majors if m["p6_rate"] is not None]
        avg_major_rate = round(sum(p6_rates) / len(p6_rates), 1) if p6_rates else (
            round(sum(m["rate"] for m in y_majors) / len(y_majors), 1) if y_majors else None
        )

        # 年度里程碑时间轴（精挑 4~6 个关键节点）
        milestones: List[Dict[str, Any]] = []
        if y_exams:
            first_e = y_exams[0]
            milestones.append({
                "date": first_e["date"],
                "tag": "学年启程",
                "title": first_e["exam_name"],
                "desc": f"新学年首次亮相，得分 {fmt_num(first_e.get('computed_final'))}/{fmt_num(first_e.get('computed_full'))}。",
                "tone": "cyan",
            })
        if best_major:
            extra_rank = f"（年段 {best_major['grade_level']} · #{best_major['grade_rank']}）" if best_major["has_true_rank"] else ""
            milestones.append({
                "date": best_major["date"],
                "tag": "年度大考峰值",
                "title": best_major["name"],
                "desc": f"斩获 {fmt_num(best_major['total_final'])}/{fmt_num(best_major['total_full'])} 分（综合得分率 {best_major['rate']}%）{extra_rank}。",
                "tone": "gold",
            })
        if y_full_marks:
            top_fm = max(y_full_marks, key=lambda f: f["full"] or 0)
            milestones.append({
                "date": top_fm["date"],
                "tag": "满分高光",
                "title": f"{top_fm['subject']} {fmt_num(top_fm['score'])}/{fmt_num(top_fm['full'])} 满分",
                "desc": f"在「{top_fm['exam']}」交出满分答卷，本学年累计收获 {len(y_full_marks)} 次满分记录。",
                "tone": "emerald",
            })
        if y_busiest_c >= 9:
            milestones.append({
                "date": f"{y_busiest_m}-15",
                "tag": "高能拉练月",
                "title": f"{y_busiest_m} 单月 {y_busiest_c} 场实战",
                "desc": "高频检测密集打磨节奏，每一次提笔都在夯实底盘。",
                "tone": "violet",
            })
        # 若年度末大考成绩较年度初有明显抬升
        if len(y_majors) >= 2:
            last_m = y_majors[-1]
            if not best_major or last_m["name"] != best_major["name"]:
                milestones.append({
                    "date": last_m["date"],
                    "tag": "学年句点",
                    "title": last_m["name"],
                    "desc": f"学年收尾大考拿下 {fmt_num(last_m['total_final'])}/{fmt_num(last_m['total_full'])} 分（得分率 {last_m['rate']}%）。",
                    "tone": "cyan",
                })
        milestones.sort(key=lambda m: m["date"] or "")

        # 动态生成年度关键词与年度寄语（零硬编码、完全适配不同成绩形态）
        if yi == 0 and len(years) >= 3:
            yr_keyword = "全科拓荒 · 锋芒初露" if (avg_major_rate or 0) >= 75 else "初探星海 · 蓄力筑基"
        elif yi == 1 and len(years) >= 3:
            yr_keyword = f"选科定型 · {combo_name}深耕" if len(y_seen_subs) <= 9 else "承前启后 · 稳步进阶"
        elif yi == len(years) - 1 and len(years) >= 2:
            if y_majors and len(y_majors) >= 3 and (y_majors[-1]["p6_rate"] or y_majors[-1]["rate"]) >= max((m["p6_rate"] or m["rate"]) for m in y_majors[:-1]) - 1.0:
                yr_keyword = "厚积薄发 · 破茧登峰"
            else:
                yr_keyword = "高密淬炼 · 笃行致远"
        else:
            yr_keyword = "步履不停 · 向光而行"

        summary_parts = [f"本学年共完成 {len(y_exams)} 场有效考试与 {len(y_full_papers)} 份完整答卷"]
        if best_sub:
            summary_parts.append(f"{best_sub['subject']}以 {best_sub['avg_rate']}% 的完整卷均分率领跑全科")
        if best_major:
            summary_parts.append(f"多科大考高光出现在「{best_major['name']}」（{fmt_num(best_major['total_final'])}/{fmt_num(best_major['total_full'])}）")
        if y_full_marks:
            summary_parts.append(f"共摘得 {len(y_full_marks)} 次满分瞬间")
        yr_summary = "，".join(summary_parts) + "。"

        yearly_reports.append({
            "year": y,
            "grade": g_lbl,
            "keyword": yr_keyword,
            "summary": yr_summary,
            "exam_count": len(y_exams),
            "major_count": len(y_majors),
            "full_paper_count": len(y_full_papers),
            "mini_paper_count": len(y_mini_papers),
            "full_score_count": len(y_full_marks),
            "avg_major_rate": avg_major_rate,
            "busiest_month": y_busiest_m,
            "busiest_month_count": y_busiest_c,
            "best_subject": best_sub,
            "steadiest_subject": steadiest_sub,
            "best_major": best_major,
            "subjects": y_sub_list,
            "majors": y_majors,
            "milestones": milestones,
            "monthly_counts": [{"month": m, "count": y_months[m]} for m in sorted(y_months)],
        })

    # --- 知识点深度分析 ---
    kp_analytics = compute_kp_analytics(cleaned["clean_kps"], primary_subs)

    # --- 动态计算年度人格称号与荣誉勋章（零硬编码，体面温和） ---
    overall_avg_rate = safe_mean([s["avg_rate"] for s in sub_stats_overall]) or 75.0
    sub_rates_spread = (
        (max(s["avg_rate"] for s in sub_stats_overall) - min(s["avg_rate"] for s in sub_stats_overall))
        if len(sub_stats_overall) >= 2
        else 0.0
    )
    sci_rates = [s["avg_rate"] for s in sub_stats_overall if s["subject"] in ("数学", "物理", "化学", "生物学")]
    hum_rates = [s["avg_rate"] for s in sub_stats_overall if s["subject"] in ("语文", "英语", "历史", "政治", "地理")]
    sci_avg = safe_mean(sci_rates) or 0.0
    hum_avg = safe_mean(hum_rates) or 0.0

    # 末期是否创出高点
    late_surge = False
    if len(major_series) >= 4:
        last3 = [m["p6_rate"] or m["rate"] for m in major_series[-3:]]
        prev = [m["p6_rate"] or m["rate"] for m in major_series[:-3]]
        if safe_mean(last3) and safe_mean(prev) and (safe_mean(last3) - safe_mean(prev)) >= 2.0:
            late_surge = True
    if true_rank_majors and len(true_rank_majors) >= 3:
        if true_rank_majors[-1]["grade_pct"] <= min(m["grade_pct"] for m in true_rank_majors) + 0.5:
            late_surge = True

    if late_surge and sci_avg - hum_avg >= 6.0:
        persona = {
            "title": "星轨破局者",
            "subtitle": f"{combo_name}硬核引擎 · 越到后期越滚烫的爆发型选手",
            "desc": f"数理底盘极其扎实（理科均分率 {sci_avg:.1f}%），更难得的是在漫长节奏里不断调校状态，后期连连刷新个人高点，把沉淀化作了最耀眼的上升弧线。",
            "tags": [f"{combo_name}优势引擎", "后期强势跃升", f"{len(all_exams)} 场实战老兵"],
        }
    elif sub_rates_spread <= 8.0 and overall_avg_rate >= 78.0:
        persona = {
            "title": "六边形领航员",
            "subtitle": "全科均衡无死角 · 稳如磐石的节奏掌控者",
            "desc": f"各主修科目得分率高度均衡（极差仅 {sub_rates_spread:.1f}%），既无明显短板，又能在大考中持续输出稳定表现。",
            "tags": ["全科均衡", "超稳发挥", f"{len(all_exams)} 场稳健前行"],
        }
    elif sci_avg - hum_avg >= 6.0:
        persona = {
            "title": "理性星图建筑师",
            "subtitle": "逻辑驱动 · 用严谨推演照亮考场",
            "desc": f"在理科思维的赛道上如鱼得水（理科均分率 {sci_avg:.1f}%），善于拆解复杂问题，用清晰的逻辑和硬核计算筑起自己的核心壁垒。",
            "tags": ["理科硬核底盘", "逻辑拆解高手", f"{combo_name}专精"],
        }
    elif hum_avg - sci_avg >= 6.0:
        persona = {
            "title": "人文微光行者",
            "subtitle": "细腻洞察 · 以文字与思辨沉淀厚度",
            "desc": f"在语言与人文学科展现出色敏锐度（均分率 {hum_avg:.1f}%），兼顾细腻表达与长期积累，走出独具韵味的成长曲线。",
            "tags": ["人文底蕴深厚", "表达与思辨", "温和而坚定"],
        }
    elif late_surge:
        persona = {
            "title": "长跑逆袭者",
            "subtitle": "厚积薄发 · 走过起伏终见星河",
            "desc": "不惧中段震荡，在一次次复盘与打磨中把曲线稳稳拉向高处，后程表现证明了坚持的复利价值。",
            "tags": ["后程发力", "超强韧性", "成长型思维"],
        }
    else:
        persona = {
            "title": "星夜长跑家",
            "subtitle": "日拱一卒 · 在每一次提笔中积蓄光芒",
            "desc": f"跨越 {span_days} 天、经历 {len(all_exams)} 场大小检测，每一次作答、每一条错题记录，都是认真走过青春的真实注脚。",
            "tags": ["笃行不怠", "全周期深耕", f"{len(all_exams)} 场成长印记"],
        }

    # 动态解锁荣誉勋章（每枚勋章都有真实数据依据）
    badges: List[Dict[str, Any]] = []
    if full_score_hall:
        subs_with_full = sorted({f["subject"] for f in full_score_hall})
        badges.append({
            "icon": "✦",
            "title": "满分殿堂收藏家",
            "metric": f"{len(full_score_hall)} 次满分",
            "desc": f"在 {'、'.join(subs_with_full[:4])} 等科目中交出 100% 完美答卷",
            "tone": "gold",
        })
    if true_rank_majors:
        best_tr = min(true_rank_majors, key=lambda x: x["grade_pct"])
        badges.append({
            "icon": "◈",
            "title": "星海前列勋章",
            "metric": f"{best_tr['grade_level']} · 前 {best_tr['grade_pct']}%",
            "desc": f"在「{best_tr['name']}」冲至年段估算 #{best_tr['grade_rank']}/{best_tr['grade_total']}",
            "tone": "cyan",
        })
    if busiest_month_cnt >= 10:
        badges.append({
            "icon": "⚡",
            "title": "高能刷题铁人",
            "metric": f"单月 {busiest_month_cnt} 场",
            "desc": f"{busiest_month} 创下单月最高实战频次，累计连续 {longest_week_streak} 周保持考试节奏",
            "tone": "violet",
        })
    if bonus_exams:
        top_b = bonus_exams[0]
        badges.append({
            "icon": "↗",
            "title": "赋分红利锦鲤",
            "metric": f"单场 +{fmt_num(top_b['bonus'])} 分",
            "desc": f"在「{top_b['name']}」收获最高赋分增益，累计 {len(bonus_exams)} 场大考获得正向拉升",
            "tone": "emerald",
        })
    if kp_analytics["conquered"]:
        top_c = kp_analytics["conquered"][0]
        badges.append({
            "icon": "★",
            "title": "难点攻坚先锋",
            "metric": f"攻克 {len(kp_analytics['conquered'])} 项",
            "desc": f"「{top_c['subject']}·{top_c['kp']}」掌握率从 {top_c['early']}% 跃升至 {top_c['late']}%",
            "tone": "rose",
        })
    if sub_stats_overall:
        top_s = max(sub_stats_overall, key=lambda s: s["avg_rate"])
        badges.append({
            "icon": "❖",
            "title": f"{top_s['subject']}定海神针",
            "metric": f"均分率 {top_s['avg_rate']}%",
            "desc": f"累计完成 {top_s['count']} 份{top_s['subject']}完整答卷，最高斩获 {fmt_num(top_s['peak_score'])}/{fmt_num(top_s['peak_full'])}",
            "tone": "cyan",
        })

    # 最大单次跃迁（大考得分率或真实位次最大回升）
    biggest_jump = None
    for i in range(1, len(major_series)):
        prev_r = major_series[i - 1]["p6_rate"] or major_series[i - 1]["rate"]
        curr_r = major_series[i]["p6_rate"] or major_series[i]["rate"]
        diff = round(curr_r - prev_r, 1)
        if biggest_jump is None or diff > biggest_jump["diff"]:
            biggest_jump = {
                "from_name": major_series[i - 1]["name"],
                "from_date": major_series[i - 1]["date"],
                "from_rate": prev_r,
                "to_name": major_series[i]["name"],
                "to_date": major_series[i]["date"],
                "to_rate": curr_r,
                "to_score": major_series[i]["total_final"],
                "to_full": major_series[i]["total_full"],
                "diff": diff,
            }

    # --- 非考试彩蛋 ---
    non_exam_eggs = [
        {
            "date": e["date"],
            "name": e["exam_name"],
            "score": fmt_num(e.get("computed_final")),
            "full": fmt_num(e.get("computed_full")),
            "level": e.get("grade_level"),
            "rank": e.get("grade_rank"),
        }
        for e in cleaned["non_exam_records"]
    ]

    # --- 全量可检索成绩档案馆 ---
    archive_rows = []
    for ex in reversed(all_exams):
        archive_rows.append({
            "date": ex["date"] or "-",
            "year": ex["year"],
            "grade": grade_map.get(ex["year"], ex["year"]),
            "name": ex["exam_name"],
            "category": ex["category"],
            "subject_count": ex["subject_count"],
            "subjects_text": " / ".join(SUBJECT_SHORT.get(p["subject"], p["subject"]) for p in ex["papers"]),
            "subjects_list": [p["subject"] for p in ex["papers"]],
            "score": ex.get("computed_final"),
            "raw": ex.get("computed_raw"),
            "full": ex.get("computed_full"),
            "rate": round((ex["computed_rate"] or 0.0) * 100.0, 1) if ex.get("computed_rate") is not None else None,
            "has_true_rank": ex["has_true_rank"],
            "grade_level": ex["grade_level"] if ex["has_true_rank"] else None,
            "grade_rank": ex["grade_rank"] if ex["has_true_rank"] else None,
            "grade_total": ex["grade_total"] if ex["has_true_rank"] else None,
            "class_rank": ex["class_rank"] if ex["has_true_rank"] else None,
            "class_total": ex["class_total"] if ex["has_true_rank"] else None,
            "detail": [
                {
                    "s": SUBJECT_SHORT.get(p["subject"], p["subject"]),
                    "v": p["final_score"],
                    "r": p["raw_score"],
                    "f": p["full_mark"],
                    "tr": p["grade_rank"] if p["has_true_rank"] else None,
                    "tl": p["grade_level"] if p["has_true_rank"] else None,
                }
                for p in ex["papers"]
            ],
        })

    # 最佳大考峰值（全三年主修6科或综合）
    peak_major_overall = (
        max(major_series, key=lambda m: (m["p6_score"] or 0.0, m["p6_rate"] or m["rate"]))
        if major_series
        else None
    )

    return {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "school": school_display,
            "cohort": cohort_label,
            "student_name": student_display,
            "combo_name": combo_name,
            "primary_subjects": primary_subs,
            "years": years,
            "grade_map": grade_map,
            "start_date": start_date,
            "end_date": end_date,
            "span_days": span_days,
            "year_span_text": f"{start_date[:4]}–{end_date[:4]}" if (start_date and end_date) else "",
        },
        "cleaning": {
            "raw_exam_count": cleaned["raw_exam_count"],
            "clean_exam_count": len(all_exams),
            "major_exam_count": len(major_exams),
            "full_paper_count": len(full_papers),
            "mini_paper_count": len(mini_papers),
            "clean_paper_count": len(all_papers),
            "merged_duplicates": cleaned["merged_duplicate_count"],
            "non_exam_filtered": len(cleaned["non_exam_records"]),
            "true_rank_major_count": len(true_rank_majors),
            "true_rank_paper_count": len(true_rank_singles),
        },
        "hero": {
            "span_days": span_days,
            "exam_count": len(all_exams),
            "paper_count": len(all_papers),
            "kp_count": kp_analytics["total_records"],
            "major_count": len(major_exams),
            "full_score_count": len(full_score_hall),
            "busiest_month": busiest_month,
            "busiest_month_count": busiest_month_cnt,
            "longest_week_streak": longest_week_streak,
            "intense_months": intense_months,
            "peak_major": peak_major_overall,
        },
        "persona": persona,
        "badges": badges,
        "major_series": major_series,
        "subject_stats": sub_stats_overall,
        "subject_series": sub_series_by_subject,
        "yearly_reports": yearly_reports,
        "true_rank": {
            "majors": true_rank_majors,
            "top_singles": true_rank_singles[:15],
        },
        "calendar": {
            "day_exams": dict(day_exams),
            "monthly_counts": [{"month": m, "count": month_counts[m]} for m in sorted(month_counts)],
        },
        "kp": kp_analytics,
        "highlights": {
            "full_score_hall": full_score_hall,
            "bonus_exams": bonus_exams[:10],
            "total_bonus_count": len(bonus_exams),
            "max_bonus": bonus_exams[0]["bonus"] if bonus_exams else 0.0,
            "contrast_story": contrast_story,
            "biggest_jump": biggest_jump,
            "tag_praise": [{"subject": s, "count": c} for s, c in tag_praise.most_common(6)],
            "tag_weak": [{"subject": s, "count": c} for s, c in tag_weak.most_common(6)],
            "non_exam_eggs": non_exam_eggs,
        },
        "archive": archive_rows,
    }



# ---------------------------------------------------------------------------
# 3.5 Wrapped 活力版专属趣味数据与 12 屏故事流编排引擎（零硬编码）
# ---------------------------------------------------------------------------

WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
WEEKDAY_SHORT = ["一", "二", "三", "四", "五", "六", "日"]

YEAR_PALETTES = [
    {"id": "rose", "c1": "#FF2D55", "c2": "#FF7A59", "c3": "#4A0E2E", "accent": "#FF5E7E"},
    {"id": "violet", "c1": "#8B5CF6", "c2": "#3B82F6", "c3": "#1E1148", "accent": "#A78BFA"},
    {"id": "lime", "c1": "#84CC16", "c2": "#10B981", "c3": "#063729", "accent": "#B8FF2C"},
    {"id": "amber", "c1": "#F59E0B", "c2": "#EC4899", "c3": "#3B1328", "accent": "#FBBF24"},
]


def _fmt_score_clean(v: Optional[float]) -> str:
    if v is None:
        return "-"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.1f}"


def _fmt_comma(v: float) -> str:
    if abs(v - round(v)) < 1e-6:
        return f"{int(round(v)):,}"
    return f"{v:,.1f}"


def compute_rich_persona(
    cleaned: Dict[str, Any],
    base: Dict[str, Any],
    fun_metrics: Dict[str, Any],
) -> Dict[str, Any]:
    """
    20 种多维加权动态人格引擎（零硬编码、零敏感词、全分段体面有活力）。
    即使同一个班、同一选科组合的同学，也会根据各自最突出的个人特质
    （王牌学科、大考发挥差、稳定度、后程跃升、满分/擦肩、赋分、知识点逆袭、连考毅力等）
    获得差异化的专属称号与定制标签。
    """
    all_exams = cleaned["all_exams"]
    all_papers = cleaned["all_papers"]
    full_papers = [p for p in all_papers if p["is_full_paper"] and p["rate"] is not None]
    meta = base["meta"]
    hero = base["hero"]
    sub_stats = base["subject_stats"]
    major_series = base["major_series"]
    true_rank = base["true_rank"]
    kp = base["kp"]
    highlights = base["highlights"]
    combo_name = meta.get("combo_name", "综合")

    overall_avg = safe_mean([s["avg_rate"] for s in sub_stats]) or 75.0
    sub_spread = (
        max(s["avg_rate"] for s in sub_stats) - min(s["avg_rate"] for s in sub_stats)
        if len(sub_stats) >= 2 else 0.0
    )
    avg_std = safe_mean([s["std_rate"] for s in sub_stats if s["count"] >= 3]) or 8.0

    sci_rates = [s["avg_rate"] for s in sub_stats if s["subject"] in ("数学", "物理", "化学", "生物学")]
    hum_rates = [s["avg_rate"] for s in sub_stats if s["subject"] in ("语文", "英语", "历史", "政治", "地理")]
    sci_avg = safe_mean(sci_rates) or 0.0
    hum_avg = safe_mean(hum_rates) or 0.0

    # 大考 vs 平时完整卷发挥差（大考型选手指标）
    major_rates = [m["p6_rate"] or m["rate"] for m in major_series if (m.get("p6_rate") or m.get("rate")) is not None]
    daily_rates = [p["rate"] * 100.0 for p in full_papers if p["exam_category"] != "multi_major"]
    clutch_diff = ((safe_mean(major_rates) or 0.0) - (safe_mean(daily_rates) or 0.0)) if (major_rates and daily_rates) else 0.0

    # 后程跃升幅度
    late_delta = 0.0
    if len(major_rates) >= 4:
        k = max(2, len(major_rates) // 3)
        late_delta = (sum(major_rates[-k:]) / k) - (sum(major_rates[:k]) / k)
    tr_majors = true_rank.get("majors", [])
    tr_peak_late = bool(
        len(tr_majors) >= 3
        and tr_majors[-1]["grade_pct"] <= min(m["grade_pct"] for m in tr_majors) + 0.5
    )

    # 王牌学科相对个人均线的突出度
    ranked_subs = sorted(sub_stats, key=lambda s: (s["avg_rate"], s["count"]), reverse=True)
    top_sub = ranked_subs[0] if ranked_subs else None
    second_sub = ranked_subs[1] if len(ranked_subs) >= 2 else None
    top_lead_over_avg = (top_sub["avg_rate"] - overall_avg) if top_sub else 0.0
    top_lead_over_2nd = (top_sub["avg_rate"] - second_sub["avg_rate"]) if (top_sub and second_sub) else 0.0

    full_cnt = fun_metrics["full_score_count"]
    full_paper_full_cnt = sum(1 for f in highlights.get("full_score_hall", []) if f.get("is_full_paper"))
    near_cnt = fun_metrics["near_perfect_count"]
    max_bonus = highlights.get("max_bonus", 0.0)
    bonus_cnt = highlights.get("total_bonus_count", 0)
    conquered = kp.get("conquered", [])
    top_kp_delta = conquered[0]["delta"] if conquered else 0.0
    contrast = highlights.get("contrast_story")
    week_streak = hero.get("longest_week_streak", 0)
    exam_cnt = len(all_exams)

    candidates: List[Tuple[float, Dict[str, Any]]] = []

    def add(score: float, title: str, subtitle: str, desc: str, tags: List[str]) -> None:
        if score > 0:
            candidates.append((score, {"title": title, "subtitle": subtitle, "desc": desc, "tags": tags[:3]}))

    # 1. 星轨破局者（后程爆发 + 末期冲峰）
    s_break = 0.0
    if tr_peak_late:
        s_break += 58.0
    if late_delta >= 2.0:
        s_break += 34.0 + min(26.0, late_delta * 3.5)
    if sci_avg - hum_avg >= 5.0 and (tr_peak_late or late_delta >= 1.5):
        s_break += 24.0
    add(
        s_break,
        "星轨破局者",
        f"{combo_name}硬核引擎 · 越到后期越滚烫的爆发型选手",
        f"后期状态持续攀升并刷新个人高点，把一路沉淀化作最耀眼的上升弧线。",
        [f"{combo_name}优势引擎", "后期强势跃升", f"{exam_cnt} 场实战老兵"],
    )

    # 2. 大考型大心脏（大战超常发挥）
    if clutch_diff >= 3.0 and len(major_rates) >= 3:
        add(
            48.0 + min(38.0, clutch_diff * 5.2),
            "大考大心脏",
            f"越到大型联考越亢奋 · 大考均率比平时高出 +{clutch_diff:.1f}%",
            f"平时低调蓄力，一上大考舞台立刻开启专注模式，关键节点从不掉链子。",
            [f"大考加成 +{clutch_diff:.1f}%", "关键战稳健", f"{len(major_rates)} 场大考历练"],
        )

    # 3. 六边形全能王（全科高度均衡）
    if len(sub_stats) >= 5 and sub_spread <= 9.5 and overall_avg >= 74.0:
        add(
            52.0 + (9.5 - sub_spread) * 4.5 + max(0.0, overall_avg - 75.0) * 0.8,
            "六边形全能王",
            f"全科均衡无死角 · 主修极差仅 {sub_spread:.1f}%",
            f"各门学科齐头并进、几乎找不到明显短板，是考场上最让人安心的全能选手。",
            ["全科高度均衡", f"综合均率 {overall_avg:.1f}%", "无明显短板"],
        )

    # 4. 稳如定海针（极低波动率）
    if avg_std <= 6.2 and len(full_papers) >= 15:
        add(
            50.0 + (6.2 - avg_std) * 9.0,
            "稳如定海针",
            f"超低波动掌控者 · 学科平均波动仅 ±{avg_std:.1f}%",
            f"不因试卷起伏而乱了阵脚，用惊人的稳定度把每一次发挥都稳稳托在高位。",
            [f"超低波动 ±{avg_std:.1f}%", "节奏掌控大师", f"{exam_cnt} 场稳步前行"],
        )

    # 5~11. 学科单核王牌（同班理科/文科不同强科自然分流！）
    sub_archetypes = {
        "数学": ("数海破浪手", "逻辑推演与计算的绝对王牌", "在函数与几何的星海里游刃有余，数学是你最硬核的得分引擎。"),
        "物理": ("引力场主理人", "用物理直觉拆解万物规律", "面对复杂模型总能一眼看穿本质，硬核物理思维自带光环。"),
        "化学": ("元素炼金师", "方程式与推断里的精准玩家", "微观机理与实验推断拿捏自如，化学卷就是你的高能实验室。"),
        "生物学": ("生命密码官", "细腻洞察与逻辑推理双在线", "既记得住繁复细节又算得清遗传逻辑，生物屡屡贡献高光分。"),
        "语文": ("墨韵拾光者", "以文字厚度与思辨照亮考场", "在字里行间沉淀温度与洞察，语文是你极具辨识度的精神底色。"),
        "英语": ("双语漫游者", "语感与节奏感拉满的外语达人", "词汇与语篇流畅丝滑，英语始终是你稳稳拿分的强力王牌。"),
        "历史": ("史海策论家", "纵览古今脉络的思辨行者", "善于在纵横时空里抽丝剥茧，用清晰史观交出漂亮答卷。"),
        "政治": ("时代思辨官", "逻辑清晰、视角敏锐的析理高手", "把抽象理论与现实议题融会贯通，答题条理分明直击要点。"),
        "地理": ("山河绘卷师", "兼具空间格局与自然洞察", "上察天文气候、下观山川人文，地图在手便自有乾坤。"),
    }
    if top_sub and top_sub["subject"] in sub_archetypes:
        s_name = top_sub["subject"]
        a_title, a_sub, a_desc = sub_archetypes[s_name]
        # 只有当该王牌学科真正突出于个人均线或大幅领先第二名时，才给高分
        sub_score = 32.0 + max(0.0, top_lead_over_avg) * 3.8 + max(0.0, top_lead_over_2nd) * 3.2
        if top_sub["avg_rate"] >= 86.0:
            sub_score += 10.0
        if top_sub["full_score_count"] >= 2:
            sub_score += 8.0
        add(
            sub_score,
            a_title,
            f"{s_name}均率 {top_sub['avg_rate']}% 领跑 · {a_sub}",
            a_desc,
            [f"{s_name}头号王牌", f"最高 {_fmt_score_clean(top_sub['peak_score'])}/{_fmt_score_clean(top_sub['peak_full'])}", f"{combo_name}专精"],
        )

    # 12. 满分收割机（满分次数特别多）
    if full_paper_full_cnt >= 6 or full_cnt >= 16:
        add(
            46.0 + full_paper_full_cnt * 4.0 + min(20.0, full_cnt * 1.2),
            "满分收割机",
            f"累计斩获 {full_cnt} 次满分 · 追求极致的考场收藏家",
            f"一次次把试卷写到 100% 满格，用实力证明什么叫「扣分根本不存在」。",
            [f"{full_cnt} 张满分答卷", "极致精准度", f"{exam_cnt} 场高能实战"],
        )

    # 13. 擦肩完美主义者（差 1~2 分满分远超真正满分，幽默有梗）
    if near_cnt >= 6 and near_cnt > full_paper_full_cnt:
        add(
            52.0 + near_cnt * 3.2,
            "细节差一分星人",
            f"{near_cnt} 次只差 1–2 分满分 · 离完美永远只剩半步",
            f"实力早已拉满，偏偏总和满分玩「惊险擦肩」，每一次都让人又爱又笑。",
            [f"{near_cnt} 次擦肩满分", "实力隐形王者", "自带戏剧张力"],
        )

    # 14. 赋分锦鲤体质（高赋分红利）
    if max_bonus >= 45.0 and bonus_cnt >= 6:
        add(
            42.0 + min(34.0, (max_bonus - 30.0) * 0.9) + min(14.0, bonus_cnt * 0.8),
            "赋分锦鲤体质",
            f"单场赋分狂涨 +{_fmt_score_clean(max_bonus)} 分 · {bonus_cnt} 场正向加持",
            f"选科排名优势在赋分规则下频频放大，硬实力叠满锦鲤运。",
            [f"最高赋分 +{_fmt_score_clean(max_bonus)}", f"{bonus_cnt} 场正向红利", f"{combo_name}优势"],
        )

    # 15. 难点粉碎机（知识点大逆袭）
    if len(conquered) >= 8 and top_kp_delta >= 35.0:
        add(
            44.0 + min(26.0, top_kp_delta * 0.45) + min(18.0, len(conquered) * 0.6),
            "难点粉碎机",
            f"满血攻克 {len(conquered)} 项难点 · 单点最高逆袭 +{top_kp_delta:.0f}%",
            f"最不怕遇上不会的题，越难啃的知识点越能被你一点点拆解通关。",
            [f"攻克 {len(conquered)} 项难点", f"最高跃升 +{top_kp_delta:.0f}%", "越错越强复盘派"],
        )

    # 16. 反差逆袭黑马（偏科科逆袭）
    if contrast and contrast.get("weak_count", 0) >= 6 and contrast.get("peak_rate", 0) >= 80.0:
        add(
            46.0 + min(24.0, contrast["weak_count"] * 2.2) + (contrast["peak_rate"] - 78.0) * 1.5,
            "反差逆袭黑马",
            f"被标 {contrast['weak_count']} 次「偏科」的{contrast['subject']}照样飙出高光",
            f"谁说标签能定义上限？硬是把曾经的痛点打成了全篇最燃的反差名场面。",
            [f"{contrast['subject']}惊艳反杀", "拒绝被标签定义", "自带反转剧本"],
        )

    # 17. 长跑逆袭者（全周期显著进步）
    if late_delta >= 3.5:
        add(
            50.0 + min(36.0, late_delta * 4.5),
            "长跑逆袭者",
            f"后程均分率较前期大涨 +{late_delta:.1f}% · 越跑越快的耐力派",
            f"不惧中段起伏，在一次次复盘中把曲线稳稳拉向高处，写下成长的复利曲线。",
            [f"后程大涨 +{late_delta:.1f}%", "超强韧性", "成长型选手"],
        )

    # 18. 高燃连考铁人（高密度实战与长连考）
    if week_streak >= 16 or exam_cnt >= 220:
        add(
            40.0 + min(24.0, week_streak * 1.0) + min(18.0, exam_cnt * 0.06),
            "高燃连考铁人",
            f"最长连续 {week_streak} 周不断档 · {exam_cnt} 场实战全勤打卡",
            f"从第一场考到最后一场，高密度节奏下始终在线，把坚持刻进了每一张试卷。",
            [f"连考 {week_streak} 周不断档", f"{exam_cnt} 场全勤老兵", "超强续航力"],
        )

    # 19. 理性星图师 / 人文微光行者（文理大类稳健画像）
    if sci_avg - hum_avg >= 6.0:
        add(
            44.0 + min(22.0, (sci_avg - hum_avg) * 1.8),
            "理性星图师",
            f"理科均率 {sci_avg:.1f}% · 用严谨逻辑照亮考场",
            f"在数理化的逻辑赛道上如鱼得水，擅长拆解复杂问题并稳步拿分。",
            ["理科硬核底盘", "逻辑拆解高手", f"{combo_name}专精"],
        )
    elif hum_avg - sci_avg >= 5.0:
        add(
            44.0 + min(22.0, (hum_avg - sci_avg) * 2.0),
            "人文微光行者",
            f"人文均率 {hum_avg:.1f}% · 细腻洞察与思辨沉淀厚度",
            f"在语言与人文学科展现敏锐领悟力，走出独具韵味的成长曲线。",
            ["人文底蕴深厚", "表达与思辨", "温和而坚定"],
        )

    # 20. 逐光成长家（温和兜底）
    add(
        30.0,
        "逐光成长家",
        f"跨越 {hero['span_days']} 天 · 在每一次提笔中积蓄光芒",
        f"经历 {exam_cnt} 场大小检测，每一次作答与复盘，都是认真走过青春的真实注脚。",
        ["笃行不怠", "全周期深耕", f"{exam_cnt} 场成长印记"],
    )

    candidates.sort(key=lambda item: item[0], reverse=True)
    return candidates[0][1]


def compute_wrapped_payload(cleaned: Dict[str, Any], base: Dict[str, Any]) -> Dict[str, Any]:
    """
    基于清洗后的全量数据和基础分析结果，生成 Apple Music Replay × Spotify Wrapped
    简洁活力版专用的 10~12 屏故事流数据与趣味彩蛋（全程零硬编码、零敏感词）。
    """
    all_exams = cleaned["all_exams"]
    all_papers = cleaned["all_papers"]
    full_papers = [p for p in all_papers if p["is_full_paper"] and p["rate"] is not None]

    meta = base["meta"]
    hero = base["hero"]
    persona = base["persona"]
    sub_stats = base["subject_stats"]
    yearly_reports = base["yearly_reports"]
    true_rank = base["true_rank"]
    kp = base["kp"]
    highlights = base["highlights"]

    # ---- A. 累计总分暴击 ----
    total_points_earned = round(sum((p.get("final_score") or 0.0) for p in all_papers), 1)
    total_points_full = round(sum((p.get("full_mark") or 0.0) for p in all_papers), 1)
    overall_paper_rate = round((total_points_earned / total_points_full) * 100.0, 1) if total_points_full > 0 else 0.0
    equiv_750_exams = round(total_points_earned / 750.0, 1)

    # ---- B. 考场生物钟 & 魔鬼节奏 ----
    valid_exam_dates = sorted([e["date"] for e in all_exams if e.get("date")])
    unique_days = sorted(set(valid_exam_dates))
    unique_dts = [datetime.strptime(d, "%Y-%m-%d") for d in unique_days]

    wd_counter = Counter(dt.weekday() for dt in unique_dts)
    weekday_bars = [
        {
            "idx": i,
            "label": WEEKDAY_CN[i],
            "short": WEEKDAY_SHORT[i],
            "count": wd_counter.get(i, 0),
        }
        for i in range(7)
    ]
    sorted_wd = sorted(weekday_bars, key=lambda x: x["count"], reverse=True)
    top2_wd = sorted_wd[:2]
    top2_wd_sum = sum(x["count"] for x in top2_wd)
    top2_wd_share = round((top2_wd_sum / len(unique_days)) * 100.0, 1) if unique_days else 0.0
    # 展示顺序按星期顺序排，读起来更顺口（如“周三 & 周五”）
    top2_wd_ordered = sorted(top2_wd, key=lambda x: x["idx"])
    top2_wd_label = (
        f"{top2_wd_ordered[0]['label']} & {top2_wd_ordered[1]['label']}"
        if len(top2_wd_ordered) >= 2 and top2_wd_ordered[1]["count"] > 0
        else (top2_wd_ordered[0]["label"] if top2_wd_ordered else "日常")
    )
    top2_wd_idxs = {x["idx"] for x in top2_wd if x["count"] > 0}
    for b in weekday_bars:
        b["is_peak"] = b["idx"] in top2_wd_idxs

    gaps = [(unique_dts[i] - unique_dts[i - 1]).days for i in range(1, len(unique_dts))]
    avg_gap_days = round(sum(gaps) / len(gaps), 1) if gaps else 0.0
    longest_gap_days = max(gaps) if gaps else 0

    # 最魔鬼 30 天窗口 & 单日最多连考
    all_dts = [datetime.strptime(d, "%Y-%m-%d") for d in valid_exam_dates]
    best_30d_cnt, best_30d_start, best_30d_end = 0, "", ""
    for i in range(len(all_dts)):
        j = i
        while j < len(all_dts) and (all_dts[j] - all_dts[i]).days <= 29:
            j += 1
        if j - i > best_30d_cnt:
            best_30d_cnt = j - i
            best_30d_start = valid_exam_dates[i]
            best_30d_end = valid_exam_dates[j - 1]

    day_cnt = Counter(valid_exam_dates)
    window_30d_dots: List[int] = []
    if best_30d_start:
        dt0 = datetime.strptime(best_30d_start, "%Y-%m-%d")
        for off in range(30):
            ds = (dt0 + timedelta(days=off)).strftime("%Y-%m-%d")
            window_30d_dots.append(day_cnt.get(ds, 0))

    busiest_day_max = max(day_cnt.values()) if day_cnt else 0
    busiest_day_times = sum(1 for c in day_cnt.values() if c == busiest_day_max) if busiest_day_max >= 2 else 0
    busiest_day_examples = [d for d, c in sorted(day_cnt.items(), reverse=True) if c == busiest_day_max][:2]

    # ---- C. 差 1~2 分「擦肩满分」 & 玄学数字 ----
    near_perfect_raw = [
        p for p in full_papers
        if (p.get("full_mark") or 0) >= 50
        and p.get("final_score") is not None
        and 0.05 < (p["full_mark"] - p["final_score"]) <= 2.05
    ]
    near_perfect_raw.sort(key=lambda p: (round(p["full_mark"] - p["final_score"], 2), -(p["full_mark"] or 0), p["date"] or ""))

    # 聚合展示（比如数学 129/130 ×3）
    near_grouped: List[Dict[str, Any]] = []
    near_bucket: Dict[Tuple[str, float, float], int] = Counter()
    for p in near_perfect_raw:
        key = (SUBJECT_SHORT.get(p["subject"], p["subject"]), float(p["final_score"]), float(p["full_mark"]))
        near_bucket[key] += 1
    for (sub_s, sc, fm), cnt in sorted(near_bucket.items(), key=lambda kv: (kv[0][2] - kv[0][1], -kv[1], -kv[0][2])):
        diff = round(fm - sc, 1)
        near_grouped.append({
            "subject": sub_s,
            "score": _fmt_score_clean(sc),
            "full": _fmt_score_clean(fm),
            "diff": _fmt_score_clean(diff),
            "count": cnt,
        })

    # 满分聚合（如 数学 130/130 ×4）
    full_hall = highlights.get("full_score_hall", [])
    full_bucket: Dict[Tuple[str, float, bool], int] = Counter()
    for f in full_hall:
        sub_s = SUBJECT_SHORT.get(f["subject"], f["subject"])
        full_bucket[(sub_s, float(f["full"]), bool(f["is_full_paper"]))] += 1
    full_grouped = []
    for (sub_s, fm, is_fp), cnt in sorted(full_bucket.items(), key=lambda kv: (not kv[0][2], -kv[0][1], -kv[1])):
        full_grouped.append({
            "subject": sub_s,
            "full": _fmt_score_clean(fm),
            "is_full_paper": is_fp,
            "count": cnt,
        })

    # 玄学常驻分 & .5 分统计
    c100 = Counter(p["final_score"] for p in full_papers if abs((p.get("full_mark") or 0) - 100.0) < 0.5 and p.get("final_score") is not None)
    c150 = Counter(p["final_score"] for p in full_papers if abs((p.get("full_mark") or 0) - 150.0) < 0.5 and p.get("final_score") is not None)
    lucky_100 = c100.most_common(1)[0] if c100 else None
    lucky_150 = c150.most_common(1)[0] if c150 else None
    half_point_count = sum(
        1 for p in all_papers
        if p.get("final_score") is not None and abs((p["final_score"] % 1.0) - 0.5) < 0.02
    )

    # 最常相见的学科（总试卷数）
    sub_paper_counts = Counter(p["subject"] for p in all_papers)
    most_seen_sub, most_seen_cnt = sub_paper_counts.most_common(1)[0] if sub_paper_counts else ("", 0)

    # 单科最好真实位次映射（给 Top 3 学科榜增色）
    best_single_rank_by_sub: Dict[str, Dict[str, Any]] = {}
    for item in true_rank.get("top_singles", []):
        s = item["subject"]
        if s not in best_single_rank_by_sub:
            best_single_rank_by_sub[s] = item

    # ---- C2. 计算 20 种多维加权专属人格（大幅降低同班撞车率） ----
    persona = compute_rich_persona(
        cleaned,
        base,
        {
            "full_score_count": len(full_hall),
            "near_perfect_count": len(near_perfect_raw),
            "half_point_count": half_point_count,
        },
    )

    # ---- D. 组装 10~12 屏极简故事流 ----
    slides: List[Dict[str, Any]] = []
    years_count = len(meta.get("years", []))
    cn_num = {1: "一", 2: "两", 3: "三", 4: "四"}.get(years_count, str(years_count))
    span_label = f"{cn_num}年" if years_count >= 2 else "本学年"
    date_range_short = (
        f"{meta['start_date'][:7].replace('-', '.')} — {meta['end_date'][:7].replace('-', '.')}"
        if meta.get("start_date") and meta.get("end_date")
        else meta.get("year_span_text", "")
    )

    # Slide 1: 燃向开场 Cover
    slides.append({
        "id": "cover",
        "type": "cover",
        "palette": {"c1": "#FA243C", "c2": "#FF4DC3", "c3": "#591962", "accent": "#FF4D79"},
        "eyebrow": f"ZHIXUE REPLAY · {meta.get('year_span_text', '')}",
        "title": f"你的高中{span_label}学习 Replay",
        "hero_num": hero["span_days"],
        "hero_unit": "天",
        "hero_decimals": 0,
        "punchline": f"从 {date_range_short}，每一场提笔都化作发亮的节拍。",
        "wall_title": "时光启程",
        "wall_stat": f"{hero['span_days']} 天",
        "wall_sub": f"{date_range_short} · {meta.get('combo_name', '')}",
        "data": {
            "school": meta.get("school"),
            "cohort": meta.get("cohort"),
            "student_name": meta.get("student_name"),
            "combo": meta.get("combo_name"),
            "date_range": date_range_short,
            "exam_count": hero["exam_count"],
        },
    })

    # Slide 2: 三年总览 · 分数暴击
    slides.append({
        "id": "total_impact",
        "type": "total_impact",
        "palette": {"c1": "#FF4D29", "c2": "#FF9F0A", "c3": "#4A1205", "accent": "#FF8A3D"},
        "eyebrow": f"{span_label}总览 · 累计实得总分",
        "title": "你一共攒下了",
        "hero_num": total_points_earned,
        "hero_unit": "分",
        "hero_decimals": 1 if abs(total_points_earned - round(total_points_earned)) > 0.05 else 0,
        "punchline": f"相当于整整攒下 {equiv_750_exams} 场 750 分满分大考！",
        "wall_title": "分数暴击",
        "wall_stat": f"{_fmt_comma(total_points_earned)} 分",
        "wall_sub": f"≈ {equiv_750_exams} 场满分大考 · 均率 {overall_paper_rate}%",
        "data": {
            "total_earned": total_points_earned,
            "total_full": total_points_full,
            "overall_rate": overall_paper_rate,
            "equiv_750": equiv_750_exams,
            "exam_count": hero["exam_count"],
            "paper_count": hero["paper_count"],
            "major_count": hero["major_count"],
        },
    })

    # Slide 3: 考场生物钟
    slides.append({
        "id": "rhythm",
        "type": "rhythm",
        "palette": {"c1": "#00D2FF", "c2": "#2563EB", "c3": "#081C44", "accent": "#38E8FF"},
        "eyebrow": "EXAM CLOCK · 你的考场生物钟",
        "title": top2_wd_label,
        "hero_num": top2_wd_share,
        "hero_unit": "%",
        "hero_decimals": 1,
        "punchline": f"{top2_wd_label}承包了你 {top2_wd_share}% 的考试日，平均每 {avg_gap_days} 天进一次考场。",
        "wall_title": "考场生物钟",
        "wall_stat": top2_wd_label,
        "wall_sub": f"占 {top2_wd_share}% · 连考 {hero['longest_week_streak']} 周",
        "data": {
            "bars": weekday_bars,
            "top2_label": top2_wd_label,
            "top2_share": top2_wd_share,
            "avg_gap_days": avg_gap_days,
            "week_streak": hero["longest_week_streak"],
            "busiest_month": hero["busiest_month"],
            "busiest_month_count": hero["busiest_month_count"],
            "unique_days": len(unique_days),
        },
    })

    # Slide 4..6: 动态分学年卡（高一 / 高二 / 高三各 1 屏）
    tr_majors = true_rank.get("majors", [])
    best_tr_major = min(tr_majors, key=lambda x: x["grade_pct"]) if tr_majors else None

    for yi, yr in enumerate(yearly_reports):
        pal = YEAR_PALETTES[yi % len(YEAR_PALETTES)]
        y_grade = yr["grade"]
        y_majors = yr.get("majors", [])
        bm = yr.get("best_major")
        bs = yr.get("best_subject")

        # 检查这一学年是否包含真实位次（A1~E）大考
        yr_tr_majors = [m for m in y_majors if m.get("has_true_rank") and m.get("grade_pct") is not None]
        yr_best_tr = min(yr_tr_majors, key=lambda m: m["grade_pct"]) if yr_tr_majors else None

        # 构建简洁折线点
        if len(yr_tr_majors) >= 3:
            chart_mode = "true_rank"
            chart_points = [
                {
                    "label": (m["date"][5:10].replace("-", ".")) if m.get("date") else "",
                    "val": m["grade_pct"],
                    "rank": m["grade_rank"],
                    "total": m["grade_total"],
                    "level": m["grade_level"],
                    "score": _fmt_score_clean(m["total_final"]),
                    "name": m["name"],
                }
                for m in yr_tr_majors
            ]
        else:
            chart_mode = "rate"
            chart_points = [
                {
                    "label": (m["date"][5:10].replace("-", ".")) if m.get("date") else "",
                    "val": m.get("p6_rate") or m["rate"],
                    "score": _fmt_score_clean(m["total_final"]),
                    "full": _fmt_score_clean(m["total_full"]),
                    "name": m["name"],
                }
                for m in y_majors
            ]

        # 本学年核心大数字
        if yr_best_tr:
            hero_num = yr_best_tr["total_final"]
            hero_unit = f"/{_fmt_score_clean(yr_best_tr['total_full'])}"
            hero_dec = 1 if abs(hero_num - round(hero_num)) > 0.05 else 0
            rank_badge = f"{yr_best_tr['grade_level']} · 年段前 {yr_best_tr['grade_pct']}% (#{yr_best_tr['grade_rank']}/{yr_best_tr['grade_total']} · 班 #{yr_best_tr['class_rank']})"
            punchline = f"全年 {yr['exam_count']} 场实战淬炼，在「{yr_best_tr['name']}」冲出真实位次巅峰！"
            wall_stat = f"{_fmt_score_clean(hero_num)} 分"
            wall_sub = f"{yr_best_tr['grade_level']} 前 {yr_best_tr['grade_pct']}% · {yr['exam_count']} 场"
        elif bm:
            hero_num = bm["total_final"]
            hero_unit = f"/{_fmt_score_clean(bm['total_full'])}"
            hero_dec = 1 if abs(hero_num - round(hero_num)) > 0.05 else 0
            p6_note = f"（主修 {bm['p6_rate']}%）" if bm.get("p6_rate") and bm["subject_count"] > len(meta.get("primary_subjects", [])) else f"（得分率 {bm['rate']}%）"
            rank_badge = f"年度大考峰值 · {bm['name']} {p6_note}"
            top_sub_txt = f"，{bs['subject']}以 {bs['avg_rate']}% 均率领跑" if bs else ""
            punchline = f"这一年拿下 {yr['exam_count']} 场考试{top_sub_txt}，稳步拉起成长曲线。"
            wall_stat = f"{_fmt_score_clean(hero_num)} 分"
            wall_sub = f"{yr['keyword']} · {yr['exam_count']} 场"
        else:
            hero_num = float(yr["exam_count"])
            hero_unit = "场"
            hero_dec = 0
            rank_badge = f"{yr['year']} · {yr['keyword']}"
            punchline = f"本学年累计完成 {yr['exam_count']} 场检测，每一步都在夯实底盘。"
            wall_stat = f"{yr['exam_count']} 场"
            wall_sub = yr["keyword"]

        # 当年最亮眼 2 科胶囊
        top2_yr_subs = sorted(
            [s for s in yr.get("subjects", []) if s.get("is_primary")] or yr.get("subjects", []),
            key=lambda s: s["avg_rate"],
            reverse=True,
        )[:2]

        slides.append({
            "id": f"year_{yi + 1}",
            "type": "year_card",
            "palette": pal,
            "eyebrow": f"CHAPTER 0{yi + 1} · {yr['year']}",
            "title": f"{y_grade} · {yr['keyword']}",
            "hero_num": hero_num,
            "hero_unit": hero_unit,
            "hero_decimals": hero_dec,
            "punchline": punchline,
            "wall_title": f"{y_grade}年度卡",
            "wall_stat": wall_stat,
            "wall_sub": wall_sub,
            "data": {
                "grade": y_grade,
                "year": yr["year"],
                "year_short": f"{yr['year'][:4]}–{yr['year'][7:9]}" if len(yr["year"]) >= 9 else yr["year"],
                "keyword": yr["keyword"],
                "rank_badge": rank_badge,
                "exam_count": yr["exam_count"],
                "major_count": yr["major_count"],
                "avg_major_rate": yr["avg_major_rate"],
                "full_score_count": yr["full_score_count"],
                "chart_mode": chart_mode,
                "chart_points": chart_points,
                "top_subs": [
                    {
                        "short": s["short"],
                        "avg_rate": s["avg_rate"],
                        "peak": f"{_fmt_score_clean(s['peak_score'])}/{_fmt_score_clean(s['peak_full'])}",
                        "color": s["color"],
                    }
                    for s in top2_yr_subs
                ],
                "has_true_rank": bool(yr_best_tr),
                "true_rank_peak": yr_best_tr,
            },
        })

    # Slide 7: 王牌学科 Top 3 唱片榜
    ranked_subs = sorted(sub_stats, key=lambda s: (s["avg_rate"], s["count"]), reverse=True)
    top3_subs = []
    for idx, s in enumerate(ranked_subs[:3]):
        tr_s = best_single_rank_by_sub.get(s["subject"])
        paper_total_cnt = sub_paper_counts.get(s["subject"], s["count"])
        tag_bits = [f"巅峰 {_fmt_score_clean(s['peak_score'])}/{_fmt_score_clean(s['peak_full'])}"]
        if tr_s:
            tag_bits.append(f"最佳 {tr_s['grade_level']} #{tr_s['grade_rank']}")
        elif s["full_score_count"] > 0:
            tag_bits.append(f"{s['full_score_count']} 次完整卷满分")
        if s["subject"] == most_seen_sub:
            tag_bits.append(f"{paper_total_cnt} 卷陪跑王")
        top3_subs.append({
            "rank": idx + 1,
            "subject": s["subject"],
            "short": s["short"],
            "avg_rate": s["avg_rate"],
            "color": s["color"],
            "count": paper_total_cnt,
            "meta_text": " · ".join(tag_bits),
        })

    ace = top3_subs[0] if top3_subs else {"subject": "综合", "avg_rate": overall_paper_rate, "count": hero["paper_count"]}
    slides.append({
        "id": "top_subjects",
        "type": "top_subjects",
        "palette": {"c1": "#0EA5E9", "c2": "#6366F1", "c3": "#1E1042", "accent": "#38BDF8"},
        "eyebrow": "TOP SUBJECTS · 王牌学科榜",
        "title": f"#1 {ace['subject']}",
        "hero_num": ace["avg_rate"],
        "hero_unit": "%",
        "hero_decimals": 1,
        "punchline": f"{ace['subject']}稳居三年王牌榜首，{most_seen_sub}以 {most_seen_cnt} 张试卷成为最常相见的科目。",
        "wall_title": "王牌学科榜",
        "wall_stat": f"#1 {ace['subject']}",
        "wall_sub": f"均率 {ace['avg_rate']}% · {most_seen_sub} {most_seen_cnt} 卷",
        "data": {
            "top3": top3_subs,
            "most_seen_sub": most_seen_sub,
            "most_seen_cnt": most_seen_cnt,
        },
    })

    # Slide 8: 神反转名场面
    twist_cards = []
    cs = highlights.get("contrast_story")
    if cs:
        twist_cards.append({
            "badge": "最大反差逆袭",
            "metric": f"{_fmt_score_clean(cs['peak_score'])}",
            "unit": f"/{_fmt_score_clean(cs['peak_full'])}",
            "headline": f"被点 {cs['weak_count']} 次「偏科」的{cs['subject']}，直接飙出三年新高",
            "sub": f"{cs['peak_date']} · {cs['peak_exam']}",
            "color": "#FF4DC3",
        })
    bj = highlights.get("biggest_jump")
    if bj and bj.get("diff", 0) > 0:
        twist_cards.append({
            "badge": "最强单次拉升",
            "metric": f"+{bj['diff']}",
            "unit": "%",
            "headline": f"从 {bj['from_rate']}% 一跃拉至 {bj['to_rate']}%（{_fmt_score_clean(bj['to_score'])}/{_fmt_score_clean(bj['to_full'])}）",
            "sub": f"{bj['from_date'][5:]} → {bj['to_date'][5:]} · {bj['to_name']}",
            "color": "#FBBF24",
        })
    bonus_list = highlights.get("bonus_exams", [])
    if bonus_list:
        top_b = bonus_list[0]
        twist_cards.append({
            "badge": "赋分红利锦鲤",
            "metric": f"+{_fmt_score_clean(top_b['bonus'])}",
            "unit": "分",
            "headline": f"单场赋分狂涨 {_fmt_score_clean(top_b['bonus'])} 分，累计 {highlights.get('total_bonus_count', len(bonus_list))} 场获得正向加持",
            "sub": f"{top_b['date']} · {top_b['name']}",
            "color": "#34D399",
        })
    # 若同学数据较简短，补足一条最高单科或最稳学科作为亮点
    if len(twist_cards) < 2 and sub_stats:
        steadiest = min(sub_stats, key=lambda s: s["std_rate"])
        twist_cards.append({
            "badge": "定海神针学科",
            "metric": f"±{steadiest['std_rate']}",
            "unit": "%",
            "headline": f"{steadiest['subject']}发挥最稳，平均得分率保持 {steadiest['avg_rate']}%",
            "sub": f"累计 {steadiest['count']} 份完整卷稳如磐石",
            "color": "#38BDF8",
        })

    lead_twist = twist_cards[0] if twist_cards else {"metric": "+0", "unit": "", "headline": "每一步都在积蓄能量"}
    slides.append({
        "id": "twists",
        "type": "twists",
        "palette": {"c1": "#EC4899", "c2": "#F59E0B", "c3": "#450A2A", "accent": "#FF6B9D"},
        "eyebrow": "PLOT TWISTS · 神反转名场面",
        "title": "越到关键越上头",
        "hero_num": None,
        "hero_text": f"{lead_twist['metric']}{lead_twist['unit']}",
        "punchline": lead_twist["headline"],
        "wall_title": "神反转名场面",
        "wall_stat": f"{lead_twist['metric']}{lead_twist['unit']}",
        "wall_sub": f"{len(twist_cards)} 个高燃名场面",
        "data": {
            "cards": twist_cards[:3],
        },
    })

    # Slide 9: 满分殿堂 vs 擦肩意难平 + 玄学数字
    lucky_bits = []
    if lucky_100 and lucky_100[1] >= 2:
        lucky_bits.append(f"100 分卷本命分：{_fmt_score_clean(lucky_100[0])} 分（考了 {lucky_100[1]} 次）")
    if lucky_150 and lucky_150[1] >= 2:
        lucky_bits.append(f"150 分卷常驻分：{_fmt_score_clean(lucky_150[0])} 分（{lucky_150[1]} 次）")
    if half_point_count > 0:
        lucky_bits.append(f"带 .5 尾巴的试卷：{half_point_count} 张")

    if full_hall or near_perfect_raw:
        p_title = "满分殿堂 × 擦肩意难平" if (full_hall and near_perfect_raw) else ("满分荣耀时刻" if full_hall else "只差一步的巅峰")
        p_punch = (
            f"收割 {len(full_hall)} 张满分答卷，也留下 {len(near_perfect_raw)} 次只差 1–2 分的惊险擦肩。"
            if (full_hall and near_perfect_raw)
            else (f"一共交出 {len(full_hall)} 张 100% 满分答卷，高光拉满！" if full_hall else f"有 {len(near_perfect_raw)} 次离满分只差 1–2 分，实力早已在线。")
        )
        p_wall_stat = f"{len(full_hall)} 满分 · {len(near_perfect_raw)} 擦肩"
    else:
        p_title = "你的玄学幸运数字"
        p_punch = "每一张试卷的尾数和常驻分，都在悄悄记录你的专属考试密码。"
        p_wall_stat = f"{half_point_count} 张 .5 卷"

    slides.append({
        "id": "perfect_vs_close",
        "type": "perfect_vs_close",
        "palette": {"c1": "#F59E0B", "c2": "#FB7185", "c3": "#3B1706", "accent": "#FCD34D"},
        "eyebrow": "PERFECTION & QUIRKS · 满分与趣味数字",
        "title": p_title,
        "hero_num": len(full_hall) if full_hall else (lucky_100[0] if lucky_100 else half_point_count),
        "hero_unit": "次满分" if full_hall else ("分" if lucky_100 else "张"),
        "hero_decimals": 0,
        "punchline": p_punch,
        "wall_title": "满分与意难平",
        "wall_stat": p_wall_stat,
        "wall_sub": lucky_bits[0] if lucky_bits else "独家数字档案",
        "data": {
            "full_count": len(full_hall),
            "near_count": len(near_perfect_raw),
            "full_items": full_grouped[:4],
            "near_items": near_grouped[:4],
            "lucky_100": {"score": _fmt_score_clean(lucky_100[0]), "count": lucky_100[1]} if lucky_100 else None,
            "lucky_150": {"score": _fmt_score_clean(lucky_150[0]), "count": lucky_150[1]} if lucky_150 else None,
            "half_point_count": half_point_count,
            "lucky_bits": lucky_bits,
            "top_peaks": [
                {"subject": s["short"], "score": _fmt_score_clean(s["peak_score"]), "full": _fmt_score_clean(s["peak_full"]), "rate": s["peak_rate"]}
                for s in ranked_subs[:4]
            ],
        },
    })

    # Slide 10: 知识点绝地反击（无知识点数据时优雅降级为各科均率全景条）
    conquered = kp.get("conquered", [])
    nemesis = kp.get("nemesis", [])
    if conquered:
        top_c = conquered[0]
        slides.append({
            "id": "kp_breakthrough",
            "type": "kp_breakthrough",
            "palette": {"c1": "#14B8A6", "c2": "#06B6D4", "c3": "#042C2E", "accent": "#2DD4BF"},
            "eyebrow": f"LEVEL UP · 知识点绝地反击（{kp.get('total_records', 0):,} 条记录）",
            "title": f"+{_fmt_score_clean(top_c['delta'])}%",
            "hero_num": top_c["delta"],
            "hero_unit": "%",
            "hero_decimals": 1 if abs(top_c["delta"] - round(top_c["delta"])) > 0.05 else 0,
            "punchline": f"「{top_c['subject']} · {top_c['kp']}」从 {top_c['early']}% 一路打到 {top_c['late']}% 满血通关！",
            "wall_title": "难点通关榜",
            "wall_stat": f"+{_fmt_score_clean(top_c['delta'])}%",
            "wall_sub": f"{top_c['subject']}·{top_c['kp'][:12]}",
            "data": {
                "mode": "kp",
                "total_records": kp.get("total_records", 0),
                "conquered": conquered[:3],
                "nemesis": nemesis[0] if nemesis else None,
            },
        })
    else:
        # 优雅降级：展示全部主修科目的精简水平光柱
        slides.append({
            "id": "kp_breakthrough",
            "type": "kp_breakthrough",
            "palette": {"c1": "#14B8A6", "c2": "#06B6D4", "c3": "#042C2E", "accent": "#2DD4BF"},
            "eyebrow": "SUBJECT BALANCE · 各科实力光谱",
            "title": f"{len(sub_stats)} 科全图景",
            "hero_num": overall_paper_rate,
            "hero_unit": "%",
            "hero_decimals": 1,
            "punchline": "每一门主修学科都有自己的节奏，拼在一起就是独一无二的实力底盘。",
            "wall_title": "各科实力光谱",
            "wall_stat": f"{overall_paper_rate}%",
            "wall_sub": f"{len(sub_stats)} 门主修学科",
            "data": {
                "mode": "subjects_fallback",
                "subjects": [
                    {"short": s["short"], "avg_rate": s["avg_rate"], "color": s["color"], "count": s["count"]}
                    for s in ranked_subs[:6]
                ],
            },
        })

    # Slide 11: 极限考场纪录（全员通用三大巨幕主角；校服等非考试记录仅作底部轻量可选彩蛋）
    eggs = highlights.get("non_exam_eggs", [])
    bonus_egg = None
    if eggs:
        egg0 = eggs[0]
        egg_badge = f"{egg0['level'] or '特评'} · #{egg0['rank']}" if egg0.get("rank") else f"{egg0['score']}/{egg0['full']}"
        bonus_egg = {
            "name": egg0["name"],
            "date": egg0["date"],
            "score": egg0["score"],
            "full": egg0["full"],
            "badge": egg_badge,
        }

    span_30d_txt = (
        f"{best_30d_start[5:].replace('-', '.')} — {best_30d_end[5:].replace('-', '.')}"
        if best_30d_start and best_30d_end
        else "最高密 30 天"
    )
    slides.append({
        "id": "extreme_records",
        "type": "extreme_records",
        "palette": {"c1": "#A855F7", "c2": "#2DD4BF", "c3": "#1E0B3B", "accent": "#E879F9"},
        "eyebrow": "EXTREME RECORDS · 你的考场极限纪录",
        "title": "最密集的 30 天里",
        "hero_num": best_30d_cnt,
        "hero_unit": "场",
        "hero_decimals": 0,
        "punchline": f"从 {span_30d_txt} 密集作战，也有长达 {longest_gap_days} 天的惬意喘息——张弛有度才跑得远。",
        "wall_title": "极限考场纪录",
        "wall_stat": f"30 天 {best_30d_cnt} 场",
        "wall_sub": f"单日最多 {busiest_day_max} 场 · 最长休整 {longest_gap_days} 天",
        "data": {
            "best_30d_cnt": best_30d_cnt,
            "best_30d_span": span_30d_txt,
            "best_30d_year": best_30d_start[:4] if best_30d_start else "",
            "window_30d_dots": window_30d_dots,
            "busiest_day_max": busiest_day_max,
            "busiest_day_times": busiest_day_times,
            "busiest_day_examples": [d[5:].replace("-", ".") for d in busiest_day_examples],
            "longest_gap_days": longest_gap_days,
            "busiest_month": hero["busiest_month"],
            "busiest_month_count": hero["busiest_month_count"],
            "bonus_egg": bonus_egg,
        },
    })

    # Slide 12: 年度人格 & 终极收官卡
    peak_m = hero.get("peak_major")
    peak_card_val = (
        f"{_fmt_score_clean(peak_m['total_final'])} · {peak_m['grade_level']} 前{peak_m['grade_pct']}%"
        if (peak_m and peak_m.get("has_true_rank") and peak_m.get("grade_pct") is not None)
        else (f"{_fmt_score_clean(peak_m['total_final'])}/{_fmt_score_clean(peak_m['total_full'])}" if peak_m else f"{overall_paper_rate}%")
    )
    finale_stats = [
        {"label": "跨度与实战", "val": f"{hero['span_days']} 天 · {hero['exam_count']} 场"},
        {"label": "累计实得总分", "val": f"{_fmt_comma(total_points_earned)} 分"},
        {"label": "大考最高光", "val": peak_card_val},
        {"label": "王牌头号学科", "val": f"{ace['subject']} {ace['avg_rate']}%"},
    ]
    slides.append({
        "id": "finale",
        "type": "finale",
        "palette": {"c1": "#FA243C", "c2": "#8B5CF6", "c3": "#0A1B3D", "accent": "#FF5E94"},
        "eyebrow": f"YOUR REPLAY PERSONA · {meta.get('year_span_text', '')}",
        "title": persona["title"],
        "hero_num": None,
        "hero_text": persona["title"],
        "punchline": persona["subtitle"],
        "wall_title": "年度人格收官",
        "wall_stat": persona["title"],
        "wall_sub": "点击保存 9:16 终极明信片",
        "data": {
            "persona": persona,
            "stats": finale_stats,
            "school": meta.get("school"),
            "cohort": meta.get("cohort"),
            "student_name": meta.get("student_name"),
            "combo": meta.get("combo_name"),
            "year_span": meta.get("year_span_text", ""),
            "badges": [b["title"] for b in base.get("badges", [])[:4]],
        },
    })

    return {
        "meta": meta,
        "persona": persona,
        "slides": slides,
        "fun_summary": {
            "total_points_earned": total_points_earned,
            "total_points_full": total_points_full,
            "overall_paper_rate": overall_paper_rate,
            "equiv_750_exams": equiv_750_exams,
            "top2_wd_label": top2_wd_label,
            "top2_wd_share": top2_wd_share,
            "avg_gap_days": avg_gap_days,
            "longest_gap_days": longest_gap_days,
            "best_30d_cnt": best_30d_cnt,
            "busiest_day_max": busiest_day_max,
            "full_score_count": len(full_hall),
            "near_perfect_count": len(near_perfect_raw),
            "half_point_count": half_point_count,
            "lucky_100": list(lucky_100) if lucky_100 else None,
            "lucky_150": list(lucky_150) if lucky_150 else None,
        },
    }


# ---------------------------------------------------------------------------
# 4. 内嵌离线 Apple Music Replay × 霓虹多巴胺单文件模板
# ---------------------------------------------------------------------------

WRAPPED_HTML_TEMPLATE = '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="UTF-8">\n<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">\n<title>__PAGE_TITLE__</title>\n<style>\n:root {\n  --c1: #FA243C;\n  --c2: #FF4DC3;\n  --c3: #591962;\n  --accent: #FF4D79;\n  --bg: #06060A;\n  --text: #FFFFFF;\n  --text-2: rgba(255, 255, 255, 0.82);\n  --text-3: rgba(255, 255, 255, 0.56);\n  --glass-bg: rgba(255, 255, 255, 0.08);\n  --glass-border: rgba(255, 255, 255, 0.16);\n  --glass-top: rgba(255, 255, 255, 0.30);\n  --ease-out: cubic-bezier(0.22, 1, 0.36, 1);\n  --ease-spring: cubic-bezier(0.18, 0.89, 0.32, 1.14);\n  --font-sans: -apple-system, BlinkMacSystemFont, "SF Pro Display", "SF Pro Text", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei UI", "Microsoft YaHei", system-ui, sans-serif;\n}\n\n*, *::before, *::after { box-sizing: border-box; }\n\nhtml, body {\n  margin: 0;\n  padding: 0;\n  width: 100%;\n  height: 100%;\n  background: var(--bg);\n  color: var(--text);\n  font-family: var(--font-sans);\n  -webkit-font-smoothing: antialiased;\n  -moz-osx-font-smoothing: grayscale;\n  overflow: hidden;\n  user-select: none;\n  -webkit-tap-highlight-color: transparent;\n}\n\nbody.mode-wall {\n  overflow-y: auto;\n  overflow-x: hidden;\n}\n\n/* ===== Dynamic Ambient Fluid Gradient Mesh ===== */\n.ambient-bg {\n  position: fixed;\n  inset: 0;\n  z-index: 0;\n  overflow: hidden;\n  pointer-events: none;\n  background: #06060A;\n}\n\n.ambient-orb {\n  position: absolute;\n  border-radius: 50%;\n  filter: blur(88px);\n  opacity: 0.74;\n  transition: background-color 720ms var(--ease-out), transform 900ms var(--ease-out), opacity 500ms ease;\n  will-change: transform;\n}\n\n.orb-1 {\n  width: 68vmax;\n  height: 68vmax;\n  top: -22vmax;\n  left: -16vmax;\n  background: var(--c1);\n  animation: orbDriftA 16s ease-in-out infinite alternate;\n}\n\n.orb-2 {\n  width: 62vmax;\n  height: 62vmax;\n  bottom: -24vmax;\n  right: -14vmax;\n  background: var(--c2);\n  opacity: 0.64;\n  animation: orbDriftB 20s ease-in-out infinite alternate;\n}\n\n.orb-3 {\n  width: 54vmax;\n  height: 54vmax;\n  top: 28%;\n  left: 34%;\n  background: var(--c3);\n  opacity: 0.86;\n  animation: orbDriftC 24s ease-in-out infinite alternate;\n}\n\n.ambient-vignette {\n  position: absolute;\n  inset: 0;\n  background:\n    radial-gradient(ellipse 86% 76% at 50% 45%, rgba(6, 6, 10, 0.12) 0%, rgba(6, 6, 10, 0.68) 100%),\n    linear-gradient(180deg, rgba(6, 6, 10, 0.44) 0%, rgba(6, 6, 10, 0.06) 32%, rgba(6, 6, 10, 0.14) 72%, rgba(6, 6, 10, 0.64) 100%);\n}\n\n.ambient-grain {\n  position: absolute;\n  inset: 0;\n  opacity: 0.036;\n  background-image: url("data:image/svg+xml,%3Csvg viewBox=\'0 0 180 180\' xmlns=\'http://www.w3.org/2000/svg\'%3E%3Cfilter id=\'n\'%3E%3CfeTurbulence type=\'fractalNoise\' baseFrequency=\'0.85\' numOctaves=\'2\' stitchTiles=\'stitch\'/%3E%3C/filter%3E%3Crect width=\'100%25\' height=\'100%25\' filter=\'url(%23n)\'/%3E%3C/svg%3E");\n}\n\n@keyframes orbDriftA {\n  0% { transform: translate3d(0, 0, 0) scale(1); }\n  100% { transform: translate3d(6vmax, 4vmax, 0) scale(1.1); }\n}\n@keyframes orbDriftB {\n  0% { transform: translate3d(0, 0, 0) scale(1); }\n  100% { transform: translate3d(-6vmax, -4vmax, 0) scale(1.12); }\n}\n@keyframes orbDriftC {\n  0% { transform: translate3d(0, 0, 0) scale(1); }\n  100% { transform: translate3d(-3vmax, 5vmax, 0) scale(0.94); }\n}\n\n/* ===== Floating Top Chrome & FIXED Luminous Progress Segments ===== */\n.top-chrome {\n  position: fixed;\n  top: 0;\n  left: 0;\n  right: 0;\n  z-index: 40;\n  padding: max(12px, env(safe-area-inset-top)) clamp(14px, 3vw, 28px) 10px;\n  display: flex;\n  flex-direction: column;\n  gap: 10px;\n  pointer-events: none;\n}\n\n.top-chrome > * { pointer-events: auto; }\n\n.progress-track {\n  display: flex;\n  gap: 6px;\n  width: 100%;\n  max-width: 860px;\n  margin: 0 auto;\n  transition: opacity 220ms ease;\n}\n\nbody.mode-wall .progress-track {\n  opacity: 0;\n  pointer-events: none;\n  height: 0;\n  overflow: hidden;\n}\n\nbody.mode-wall #btnAuto,\nbody.mode-wall .slide-counter {\n  display: none;\n}\n\n.seg-btn {\n  flex: 1;\n  height: 18px;\n  padding: 6px 0;\n  background: transparent;\n  border: none;\n  cursor: pointer;\n  display: flex;\n  align-items: center;\n}\n\n.seg-rail {\n  display: block;\n  width: 100%;\n  height: 4px;\n  border-radius: 99px;\n  background: rgba(255, 255, 255, 0.20);\n  overflow: hidden;\n  position: relative;\n}\n\n/* FIX: display: block so width & height actually render! */\n.seg-fill {\n  display: block;\n  height: 100%;\n  width: 0%;\n  border-radius: 99px;\n  background: rgba(255, 255, 255, 0.92);\n  box-shadow: 0 0 10px rgba(255, 255, 255, 0.65);\n  transition: width 320ms var(--ease-out), background 420ms ease, box-shadow 420ms ease;\n}\n\n.seg-btn.done .seg-fill {\n  width: 100%;\n  background: rgba(255, 255, 255, 0.88);\n  box-shadow: 0 0 8px rgba(255, 255, 255, 0.45);\n}\n\n.seg-btn.active .seg-fill {\n  width: var(--seg-progress, 100%);\n  background: linear-gradient(90deg, var(--accent) 0%, #FFFFFF 100%);\n  box-shadow: 0 0 14px var(--accent), 0 0 8px rgba(255, 255, 255, 0.9);\n}\n\nbody.auto-playing .seg-btn.active .seg-fill {\n  transition: none;\n}\n\n.chrome-bar {\n  width: 100%;\n  max-width: 860px;\n  margin: 0 auto;\n  display: flex;\n  align-items: center;\n  justify-content: space-between;\n  gap: 8px;\n}\n\n.brand-pill {\n  display: inline-flex;\n  align-items: center;\n  gap: 8px;\n  padding: 6px 12px;\n  border-radius: 999px;\n  background: rgba(12, 12, 18, 0.46);\n  backdrop-filter: blur(18px) saturate(180%);\n  -webkit-backdrop-filter: blur(18px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.14);\n  font-size: 12px;\n  font-weight: 700;\n  letter-spacing: 0.04em;\n  white-space: nowrap;\n}\n\n.brand-dot {\n  width: 8px;\n  height: 8px;\n  border-radius: 50%;\n  background: var(--accent);\n  box-shadow: 0 0 12px var(--accent);\n  transition: background-color 500ms ease, box-shadow 500ms ease;\n}\n\n.slide-counter {\n  color: var(--text-3);\n  font-variant-numeric: tabular-nums;\n  font-weight: 700;\n}\n\n.ctrl-group {\n  display: inline-flex;\n  align-items: center;\n  gap: 6px;\n}\n\n.glass-btn {\n  appearance: none;\n  display: inline-flex;\n  align-items: center;\n  justify-content: center;\n  gap: 5px;\n  height: 34px;\n  padding: 0 12px;\n  border-radius: 999px;\n  background: rgba(16, 16, 24, 0.48);\n  backdrop-filter: blur(20px) saturate(180%);\n  -webkit-backdrop-filter: blur(20px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.16);\n  border-top-color: rgba(255, 255, 255, 0.28);\n  color: #FFFFFF;\n  font-family: inherit;\n  font-size: 12px;\n  font-weight: 600;\n  cursor: pointer;\n  white-space: nowrap;\n  transition: transform 110ms var(--ease-out), background-color 180ms ease, border-color 180ms ease;\n}\n\n.glass-btn:hover { background: rgba(255, 255, 255, 0.16); border-color: rgba(255, 255, 255, 0.34); }\n.glass-btn:active { transform: scale(0.95); }\n.glass-btn.active { background: rgba(255, 255, 255, 0.94); color: #09090F; border-color: #FFFFFF; }\n.glass-btn.icon-only { width: 34px; padding: 0; }\n\n.btn-primary {\n  appearance: none;\n  display: inline-flex;\n  align-items: center;\n  justify-content: center;\n  gap: 8px;\n  height: 46px;\n  padding: 0 26px;\n  border-radius: 999px;\n  border: none;\n  background: #FFFFFF;\n  color: #09090F;\n  font-family: inherit;\n  font-size: 15px;\n  font-weight: 800;\n  letter-spacing: -0.01em;\n  cursor: pointer;\n  box-shadow: 0 12px 32px rgba(0, 0, 0, 0.34), 0 0 28px rgba(255, 255, 255, 0.24);\n  transition: transform 110ms var(--ease-out), box-shadow 200ms ease;\n}\n.btn-primary:hover { transform: translateY(-2px); box-shadow: 0 16px 38px rgba(0, 0, 0, 0.42), 0 0 36px rgba(255, 255, 255, 0.32); }\n.btn-primary:active { transform: scale(0.96); }\n\n.btn-secondary {\n  appearance: none;\n  display: inline-flex;\n  align-items: center;\n  justify-content: center;\n  gap: 6px;\n  height: 46px;\n  padding: 0 18px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.11);\n  backdrop-filter: blur(20px) saturate(180%);\n  -webkit-backdrop-filter: blur(20px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.22);\n  color: #FFFFFF;\n  font-family: inherit;\n  font-size: 14px;\n  font-weight: 700;\n  cursor: pointer;\n  transition: transform 110ms var(--ease-out), background-color 180ms ease;\n}\n.btn-secondary:hover { background: rgba(255, 255, 255, 0.19); }\n.btn-secondary:active { transform: scale(0.96); }\n\n/* ===== Story Stage ===== */\n.story-shell {\n  position: relative;\n  z-index: 10;\n  width: 100%;\n  height: 100dvh;\n  height: 100vh;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  justify-content: center;\n  padding: 76px clamp(16px, 4vw, 32px) 66px;\n  touch-action: pan-y;\n}\n\nbody.mode-wall .story-shell { display: none; }\n\n.stage-viewport {\n  position: relative;\n  width: 100%;\n  max-width: 820px;\n  height: 100%;\n  max-height: 760px;\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  perspective: 1200px;\n}\n\n.tap-zone {\n  position: fixed;\n  top: 72px;\n  bottom: 66px;\n  width: 15vw;\n  max-width: 200px;\n  z-index: 15;\n  cursor: pointer;\n}\n.tap-zone.left { left: 0; }\n.tap-zone.right { right: 0; }\n\n.slide-layer {\n  position: relative;\n  width: 100%;\n  max-height: 100%;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  justify-content: center;\n  text-align: center;\n  gap: clamp(12px, 2.2vh, 22px);\n  will-change: transform, opacity;\n  z-index: 20;\n}\n\n.slide-layer.align-left {\n  align-items: flex-start;\n  text-align: left;\n}\n\n.slide-layer.exiting {\n  position: absolute;\n  inset: 0;\n  pointer-events: none;\n  z-index: 18;\n}\n\n/* ===== Rich Varied Apple-Grade Signature Animations ===== */\n.slide-enter-next { animation: slideInNext 340ms var(--ease-out) both; }\n.slide-enter-prev { animation: slideInPrev 340ms var(--ease-out) both; }\n.slide-exit-next { animation: slideOutNext 210ms var(--ease-out) both; }\n.slide-exit-prev { animation: slideOutPrev 210ms var(--ease-out) both; }\n\n@keyframes slideInNext {\n  from { opacity: 0; transform: translate3d(34px, 0, 0); }\n  to { opacity: 1; transform: translate3d(0, 0, 0); }\n}\n@keyframes slideInPrev {\n  from { opacity: 0; transform: translate3d(-34px, 0, 0); }\n  to { opacity: 1; transform: translate3d(0, 0, 0); }\n}\n@keyframes slideOutNext {\n  from { opacity: 1; transform: translate3d(0, 0, 0); }\n  to { opacity: 0; transform: translate3d(-26px, 0, 0); }\n}\n@keyframes slideOutPrev {\n  from { opacity: 1; transform: translate3d(0, 0, 0); }\n  to { opacity: 0; transform: translate3d(26px, 0, 0); }\n}\n\n/* 1. Cover Pop Burst + Counter-Rotating Rings */\n.an-fade { opacity: 0; animation: kfFade 320ms var(--ease-out) var(--d, 0ms) both; }\n.an-burst { opacity: 0; animation: kfBurst 640ms var(--ease-spring) var(--d, 0ms) both; }\n.an-curtain { opacity: 0; animation: kfCurtain 560ms var(--ease-out) var(--d, 40ms) both; }\n.an-stamp { opacity: 0; animation: kfStamp 540ms var(--ease-spring) var(--d, 170ms) both; }\n.an-from-left { opacity: 0; animation: kfFromLeft 540ms var(--ease-out) var(--d, 60ms) both; }\n.an-from-right { opacity: 0; animation: kfFromRight 540ms var(--ease-out) var(--d, 80ms) both; }\n.an-from-top { opacity: 0; animation: kfFromTop 500ms var(--ease-out) var(--d, 50ms) both; }\n.an-from-bottom { opacity: 0; animation: kfFromBottom 500ms var(--ease-out) var(--d, 90ms) both; }\n.an-depth3d { opacity: 0; animation: kfDepth3D 680ms var(--ease-out) var(--d, 80ms) both; }\n.an-card-deal { opacity: 0; animation: kfCardDeal 520ms var(--ease-spring) var(--d, 90ms) both; }\n.an-sticker { opacity: 0; animation: kfSticker 540ms var(--ease-spring) var(--d, 90ms) both; }\n.an-chip-pop { opacity: 0; animation: kfChipPop 420ms var(--ease-spring) var(--d, 180ms) both; }\n.an-flip3d { opacity: 0; animation: kfFlip3D 720ms var(--ease-out) var(--d, 50ms) both; }\n\n@keyframes kfFade { from { opacity: 0; } to { opacity: 1; } }\n@keyframes kfBurst {\n  0% { opacity: 0; transform: scale(0.76) translate3d(0, 18px, 0); }\n  100% { opacity: 1; transform: scale(1) translate3d(0, 0, 0); }\n}\n@keyframes kfCurtain {\n  0% { opacity: 0; clip-path: inset(100% 0 0 0); transform: translate3d(0, 26px, 0); }\n  100% { opacity: 1; clip-path: inset(0 0 0 0); transform: translate3d(0, 0, 0); }\n}\n@keyframes kfStamp {\n  0% { opacity: 0; transform: scale(1.22) rotate(5deg) translate3d(0, -14px, 0); }\n  100% { opacity: 1; transform: scale(1) rotate(-2.2deg) translate3d(0, 0, 0); }\n}\n@keyframes kfFromLeft {\n  0% { opacity: 0; transform: translate3d(-44px, 0, 0); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0); }\n}\n@keyframes kfFromRight {\n  0% { opacity: 0; transform: translate3d(44px, 0, 0); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0); }\n}\n@keyframes kfFromTop {\n  0% { opacity: 0; transform: translate3d(0, -28px, 0) scale(0.97); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0) scale(1); }\n}\n@keyframes kfFromBottom {\n  0% { opacity: 0; transform: translate3d(0, 22px, 0); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0); }\n}\n@keyframes kfDepth3D {\n  0% { opacity: 0; transform: perspective(1000px) rotateX(14deg) translate3d(0, 26px, 0) scale(0.93); }\n  100% { opacity: 1; transform: perspective(1000px) rotateX(0deg) translate3d(0, 0, 0) scale(1); }\n}\n@keyframes kfCardDeal {\n  0% { opacity: 0; transform: translate3d(56px, 14px, 0) rotate(2.4deg) scale(0.95); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0) rotate(0deg) scale(1); }\n}\n@keyframes kfSticker {\n  0% { opacity: 0; transform: translate3d(0, -28px, 0) scale(1.08) rotate(calc(var(--tilt, 0deg) * 2.5)); }\n  100% { opacity: 1; transform: translate3d(0, 0, 0) scale(1) rotate(var(--tilt, 0deg)); }\n}\n@keyframes kfChipPop {\n  0% { opacity: 0; transform: scale(0.72) translate3d(0, 10px, 0); }\n  100% { opacity: 1; transform: scale(1) translate3d(0, 0, 0); }\n}\n@keyframes kfFlip3D {\n  0% { opacity: 0; transform: perspective(1200px) rotateY(-18deg) rotateX(7deg) scale(0.88); }\n  100% { opacity: 1; transform: perspective(1200px) rotateY(0deg) rotateX(0deg) scale(1); }\n}\n\n/* ===== Typography Hierarchy ===== */\n.eyebrow {\n  display: inline-flex;\n  align-items: center;\n  gap: 6px;\n  padding: 6px 14px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.11);\n  border: 1px solid rgba(255, 255, 255, 0.19);\n  font-size: 11.5px;\n  font-weight: 800;\n  letter-spacing: 0.09em;\n  text-transform: uppercase;\n  color: rgba(255, 255, 255, 0.93);\n}\n\n.slide-kicker {\n  margin: 0;\n  font-size: clamp(1.1rem, 2.5vw, 1.52rem);\n  font-weight: 800;\n  letter-spacing: -0.02em;\n  color: rgba(255, 255, 255, 0.94);\n  line-height: 1.24;\n  text-wrap: balance;\n}\n\n.hero-stat {\n  display: inline-flex;\n  align-items: baseline;\n  justify-content: center;\n  gap: 6px;\n  margin: 0;\n  font-size: clamp(3.3rem, 11vw, 6.8rem);\n  font-weight: 900;\n  line-height: 0.94;\n  letter-spacing: -0.045em;\n  font-variant-numeric: tabular-nums;\n  background: linear-gradient(180deg, #FFFFFF 22%, rgba(255, 255, 255, 0.80) 100%);\n  -webkit-background-clip: text;\n  background-clip: text;\n  color: transparent;\n  filter: drop-shadow(0 12px 30px rgba(0, 0, 0, 0.34));\n}\n\n.hero-stat.xl { font-size: clamp(3.8rem, 12.5vw, 7.6rem); }\n.hero-stat.compact { font-size: clamp(2.5rem, 7.6vw, 4.7rem); }\n.hero-stat.shimmer {\n  background: linear-gradient(108deg, #FFFFFF 20%, rgba(255, 255, 255, 0.96) 44%, var(--accent) 50%, #FFFFFF 56%, rgba(255, 255, 255, 0.80) 100%);\n  background-size: 230% 100%;\n  -webkit-background-clip: text;\n  background-clip: text;\n  animation: textShimmer 3.2s ease-in-out 260ms infinite alternate;\n}\n@keyframes textShimmer {\n  0% { background-position: 100% 50%; }\n  100% { background-position: 0% 50%; }\n}\n\n.hero-unit {\n  font-size: clamp(1.25rem, 3.3vw, 2.2rem);\n  font-weight: 800;\n  letter-spacing: -0.02em;\n  color: rgba(255, 255, 255, 0.82);\n  -webkit-text-fill-color: rgba(255, 255, 255, 0.82);\n}\n\n.punchline {\n  margin: 0;\n  max-width: 580px;\n  font-size: clamp(0.95rem, 2vw, 1.15rem);\n  font-weight: 500;\n  line-height: 1.54;\n  color: var(--text-2);\n  text-wrap: balance;\n}\n\n/* ===== Shared Glass Materials ===== */\n.glass-card {\n  width: 100%;\n  background: var(--glass-bg);\n  backdrop-filter: blur(26px) saturate(180%);\n  -webkit-backdrop-filter: blur(26px) saturate(180%);\n  border: 1px solid var(--glass-border);\n  border-top-color: var(--glass-top);\n  border-radius: 26px;\n  padding: clamp(16px, 2.5vw, 24px);\n  box-shadow: 0 22px 54px rgba(0, 0, 0, 0.36), inset 0 1px 0 rgba(255, 255, 255, 0.14);\n}\n\n.pill-row {\n  display: flex;\n  flex-wrap: wrap;\n  justify-content: center;\n  gap: 10px;\n  width: 100%;\n}\n\n.stat-pill {\n  flex: 1 1 130px;\n  min-width: 105px;\n  background: rgba(255, 255, 255, 0.08);\n  border: 1px solid rgba(255, 255, 255, 0.14);\n  border-top-color: rgba(255, 255, 255, 0.24);\n  border-radius: 18px;\n  padding: 12px 14px;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  gap: 3px;\n}\n\n.stat-pill .sp-val {\n  font-size: clamp(1.1rem, 2.5vw, 1.42rem);\n  font-weight: 900;\n  font-variant-numeric: tabular-nums;\n  letter-spacing: -0.02em;\n  color: #FFFFFF;\n}\n\n.stat-pill .sp-lbl {\n  font-size: 11.5px;\n  font-weight: 600;\n  color: var(--text-3);\n}\n\n/* ===== Slide 01: Dual Orbital Sonic Cover ===== */\n.cover-stage {\n  position: relative;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  justify-content: center;\n  padding: 18px 0;\n}\n\n.cover-ring-outer {\n  position: absolute;\n  width: clamp(240px, 48vw, 370px);\n  height: clamp(240px, 48vw, 370px);\n  border-radius: 50%;\n  border: 1.5px solid rgba(255, 255, 255, 0.22);\n  box-shadow: 0 0 68px rgba(250, 36, 60, 0.32), inset 0 0 46px rgba(255, 77, 195, 0.18);\n  pointer-events: none;\n  animation: orbitCW 24s linear infinite;\n}\n.cover-ring-outer::before {\n  content: "";\n  position: absolute;\n  top: -5px;\n  left: 50%;\n  width: 10px;\n  height: 10px;\n  border-radius: 50%;\n  background: #FFFFFF;\n  box-shadow: 0 0 18px #FFFFFF, 0 0 28px #FF4DC3;\n}\n\n.cover-ring-inner {\n  position: absolute;\n  width: clamp(190px, 38vw, 294px);\n  height: clamp(190px, 38vw, 294px);\n  border-radius: 50%;\n  border: 1px dashed rgba(255, 255, 255, 0.22);\n  pointer-events: none;\n  animation: orbitCCW 32s linear infinite;\n}\n\n@keyframes orbitCW { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }\n@keyframes orbitCCW { from { transform: rotate(360deg); } to { transform: rotate(0deg); } }\n\n.identity-chip {\n  display: inline-flex;\n  align-items: center;\n  gap: 8px;\n  padding: 8px 18px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.10);\n  border: 1px solid rgba(255, 255, 255, 0.20);\n  font-size: 13px;\n  font-weight: 700;\n  color: rgba(255, 255, 255, 0.94);\n}\n\n/* ===== Slide 02: Editorial Left Magazine Layout ===== */\n.editorial-head-row {\n  width: 100%;\n  display: flex;\n  flex-wrap: wrap;\n  align-items: flex-end;\n  justify-content: space-between;\n  gap: 14px;\n}\n\n.stamp-sticker {\n  display: inline-flex;\n  align-items: center;\n  gap: 8px;\n  padding: 11px 18px;\n  border-radius: 16px;\n  background: linear-gradient(135deg, rgba(255, 159, 10, 0.28), rgba(255, 77, 41, 0.22));\n  border: 1.5px solid rgba(255, 214, 102, 0.48);\n  box-shadow: 0 12px 28px rgba(255, 81, 47, 0.24);\n  font-size: 14px;\n  font-weight: 800;\n  color: #FFF4D4;\n}\n\n.beam-wrap {\n  width: 100%;\n  display: flex;\n  flex-direction: column;\n  gap: 9px;\n}\n.beam-head {\n  display: flex;\n  justify-content: space-between;\n  font-size: 13px;\n  font-weight: 700;\n  color: var(--text-2);\n}\n.beam-rail {\n  width: 100%;\n  height: 14px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.12);\n  overflow: hidden;\n  padding: 2px;\n}\n.beam-fill {\n  height: 100%;\n  border-radius: 999px;\n  background: linear-gradient(90deg, #FF512F, #FF9F0A, #FFE066);\n  box-shadow: 0 0 22px rgba(255, 159, 10, 0.72);\n  width: var(--target-w, 80%);\n  transform-origin: left center;\n  animation: barGrowX 820ms var(--ease-out) 180ms both;\n}\n\n@keyframes barGrowX { from { transform: scaleX(0); } to { transform: scaleX(1); } }\n\n/* ===== Slide 03: Split Header + Bouncing Music Equalizer ===== */\n.split-banner {\n  width: 100%;\n  display: flex;\n  align-items: flex-end;\n  justify-content: space-between;\n  gap: 16px;\n  text-align: left;\n}\n\n.wd-chart {\n  display: grid;\n  grid-template-columns: repeat(7, 1fr);\n  align-items: end;\n  gap: clamp(8px, 2vw, 18px);\n  height: clamp(134px, 22vh, 188px);\n  padding: 12px 6px 4px;\n}\n\n.wd-col {\n  height: 100%;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  justify-content: flex-end;\n  gap: 6px;\n}\n\n.wd-num {\n  font-size: 12.5px;\n  font-weight: 800;\n  font-variant-numeric: tabular-nums;\n  color: var(--text-3);\n}\n.wd-col.peak .wd-num {\n  color: #FFFFFF;\n  text-shadow: 0 0 12px rgba(56, 232, 255, 0.9);\n}\n\n.wd-bar-wrap {\n  width: 100%;\n  max-width: 48px;\n  flex: 1;\n  display: flex;\n  align-items: flex-end;\n}\n\n.wd-bar {\n  width: 100%;\n  border-radius: 14px 14px 6px 6px;\n  background: rgba(255, 255, 255, 0.18);\n  transform-origin: bottom center;\n  animation: eqBounce 760ms var(--ease-spring) var(--bd, 100ms) both;\n}\n\n.wd-col.peak .wd-bar {\n  background: linear-gradient(180deg, #FFFFFF 0%, #38E8FF 42%, #2563EB 100%);\n  box-shadow: 0 0 26px rgba(0, 210, 255, 0.6);\n  animation: eqBounce 760ms var(--ease-spring) var(--bd, 100ms) both, peakPulse 2.4s ease-in-out 900ms infinite alternate;\n}\n\n.wd-day { font-size: 12.5px; font-weight: 700; color: var(--text-3); }\n.wd-col.peak .wd-day { color: #FFFFFF; }\n\n@keyframes eqBounce {\n  0% { transform: scaleY(0); opacity: 0.2; }\n  72% { transform: scaleY(1.06); opacity: 1; }\n  100% { transform: scaleY(1); opacity: 1; }\n}\n@keyframes peakPulse {\n  from { filter: brightness(1); box-shadow: 0 0 18px rgba(0, 210, 255, 0.45); }\n  to { filter: brightness(1.16); box-shadow: 0 0 32px rgba(56, 232, 255, 0.85); }\n}\n\n/* ===== Slides 04 / 05 / 06: 3 Distinct Yearly Editorial Layouts + Live SVG Stroke Draw ===== */\n.year-split-grid {\n  width: 100%;\n  display: grid;\n  grid-template-columns: 0.92fr 1.18fr;\n  gap: 18px;\n  align-items: center;\n  text-align: left;\n}\n\n.year-asym-grid {\n  width: 100%;\n  display: grid;\n  grid-template-columns: 1.24fr 0.86fr;\n  gap: 14px;\n  align-items: stretch;\n  text-align: left;\n}\n\n.year-watermark {\n  position: absolute;\n  top: -10px;\n  right: 12px;\n  font-size: clamp(3.4rem, 10vw, 5.8rem);\n  font-weight: 900;\n  letter-spacing: -0.05em;\n  color: rgba(255, 255, 255, 0.06);\n  pointer-events: none;\n  line-height: 1;\n}\n\n.rank-pill-highlight {\n  display: inline-flex;\n  align-items: center;\n  gap: 6px;\n  padding: 7px 14px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.14);\n  border: 1px solid rgba(255, 255, 255, 0.26);\n  font-size: 12.5px;\n  font-weight: 800;\n  color: #FFFFFF;\n}\n\n.rank-super-badge {\n  display: inline-flex;\n  align-items: center;\n  gap: 8px;\n  padding: 9px 16px;\n  border-radius: 16px;\n  background: rgba(184, 255, 44, 0.16);\n  border: 1.5px solid rgba(184, 255, 44, 0.52);\n  color: #E2FF9E;\n  font-size: 13.5px;\n  font-weight: 900;\n  box-shadow: 0 0 26px rgba(184, 255, 44, 0.22);\n}\n\n.spark-box { width: 100%; position: relative; }\n.spark-svg {\n  width: 100%;\n  height: clamp(98px, 17vh, 144px);\n  display: block;\n  overflow: visible;\n}\n\n/* Real-time SVG stroke hand-drawing */\n.spark-line-draw {\n  stroke-dasharray: 1200;\n  stroke-dashoffset: 1200;\n  animation: drawLine 950ms var(--ease-out) 180ms forwards;\n}\n.spark-area-fade {\n  opacity: 0;\n  animation: kfFade 650ms ease 460ms forwards;\n}\n.spark-beacon {\n  transform-box: fill-box;\n  transform-origin: center;\n  animation: beaconRipple 2s ease-out 800ms infinite;\n}\n@keyframes drawLine { to { stroke-dashoffset: 0; } }\n@keyframes beaconRipple {\n  0% { transform: scale(0.7); opacity: 0.65; }\n  100% { transform: scale(1.9); opacity: 0; }\n}\n\n.sub-tower {\n  display: flex;\n  flex-direction: column;\n  justify-content: center;\n  gap: 10px;\n}\n\n.sub-tower-card {\n  padding: 13px 15px;\n  border-radius: 18px;\n  background: rgba(255, 255, 255, 0.08);\n  border: 1px solid rgba(255, 255, 255, 0.15);\n  display: flex;\n  flex-direction: column;\n  gap: 6px;\n}\n\n.sub-chip-row {\n  display: flex;\n  flex-wrap: wrap;\n  justify-content: flex-start;\n  gap: 8px;\n  margin-top: 6px;\n}\n\n.sub-mini-chip {\n  display: inline-flex;\n  align-items: center;\n  gap: 6px;\n  padding: 5px 12px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.09);\n  border: 1px solid rgba(255, 255, 255, 0.15);\n  font-size: 12px;\n  font-weight: 700;\n  color: var(--text-2);\n}\n.sub-dot { width: 8px; height: 8px; border-radius: 50%; }\n\n/* ===== Slide 07: Apple Music Stepped Album Deck + Spinning Vinyl ===== */\n.vinyl-disc {\n  width: 82px;\n  height: 82px;\n  border-radius: 50%;\n  flex-shrink: 0;\n  background:\n    radial-gradient(circle at center, #09090F 0 13px, rgba(255,255,255,0.85) 14px 16px, transparent 17px),\n    repeating-radial-gradient(circle at center, rgba(255,255,255,0.10) 0 1px, transparent 2px 6px),\n    conic-gradient(from 0deg, #38BDF8, #6366F1, #EC4899, #38BDF8);\n  box-shadow: 0 12px 32px rgba(56, 189, 248, 0.36);\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  animation: orbitCW 11s linear infinite;\n}\n\n.top-track-list {\n  display: flex;\n  flex-direction: column;\n  gap: 11px;\n  width: 100%;\n  text-align: left;\n}\n\n.track-row {\n  display: flex;\n  align-items: center;\n  gap: 14px;\n  padding: 13px 16px;\n  border-radius: 20px;\n  background: rgba(255, 255, 255, 0.085);\n  border: 1px solid rgba(255, 255, 255, 0.14);\n  border-top-color: rgba(255, 255, 255, 0.26);\n  margin-left: var(--step-indent, 0px);\n}\n\n.track-row.first {\n  background: linear-gradient(135deg, rgba(56, 189, 248, 0.22), rgba(255, 255, 255, 0.10));\n  border-color: rgba(255, 255, 255, 0.32);\n}\n\n.track-cover {\n  width: 50px;\n  height: 50px;\n  border-radius: 15px;\n  flex-shrink: 0;\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  font-size: 19px;\n  font-weight: 900;\n  color: #FFFFFF;\n  box-shadow: 0 8px 20px rgba(0, 0, 0, 0.36);\n}\n\n.track-info { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 5px; }\n.track-top { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; }\n.track-name { font-size: 16px; font-weight: 800; color: #FFFFFF; }\n.track-rate { font-size: 19px; font-weight: 900; font-variant-numeric: tabular-nums; color: #FFFFFF; }\n.track-meta { font-size: 12px; color: var(--text-3); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }\n.track-bar { width: 100%; height: 5px; border-radius: 99px; background: rgba(255, 255, 255, 0.12); overflow: hidden; }\n.track-bar-fill { height: 100%; border-radius: 99px; transform-origin: left center; animation: barGrowX 740ms var(--ease-out) var(--bd, 200ms) both; }\n\n/* ===== Slide 08: Spotify Tilted Sticker Collage ===== */\n.underline-sweep {\n  position: relative;\n  display: inline-block;\n}\n.underline-sweep::after {\n  content: "";\n  position: absolute;\n  left: -3%;\n  right: -3%;\n  bottom: -4px;\n  height: 7px;\n  border-radius: 99px;\n  background: linear-gradient(90deg, #EC4899, #F59E0B);\n  opacity: 0.58;\n  z-index: -1;\n  transform-origin: left center;\n  animation: barGrowX 640ms var(--ease-out) 140ms both;\n}\n\n.twist-collage {\n  display: flex;\n  flex-direction: column;\n  gap: 12px;\n  width: 100%;\n  max-width: 680px;\n  text-align: left;\n}\n\n.twist-sticker {\n  display: flex;\n  align-items: center;\n  gap: 15px;\n  padding: 15px 18px;\n  border-radius: 22px;\n  background: rgba(18, 16, 26, 0.62);\n  backdrop-filter: blur(24px) saturate(180%);\n  -webkit-backdrop-filter: blur(24px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.18);\n  border-top-color: rgba(255, 255, 255, 0.32);\n  box-shadow: 0 18px 42px rgba(0, 0, 0, 0.36);\n  transition: transform 220ms var(--ease-out), border-color 180ms ease;\n}\n\n.twist-sticker:hover {\n  transform: rotate(0deg) scale(1.015) !important;\n  border-color: rgba(255, 255, 255, 0.38);\n}\n\n.twist-metric-box {\n  min-width: 98px;\n  padding: 10px 12px;\n  border-radius: 16px;\n  text-align: center;\n  background: rgba(0, 0, 0, 0.32);\n  border: 1px solid rgba(255, 255, 255, 0.14);\n  flex-shrink: 0;\n}\n.twist-num { font-size: 23px; font-weight: 900; font-variant-numeric: tabular-nums; letter-spacing: -0.03em; line-height: 1.05; }\n.twist-unit { font-size: 11px; font-weight: 700; color: var(--text-3); }\n.twist-body { flex: 1; min-width: 0; }\n.twist-badge { display: inline-block; font-size: 11px; font-weight: 800; letter-spacing: 0.05em; margin-bottom: 3px; }\n.twist-headline { font-size: 14.5px; font-weight: 700; color: #FFFFFF; line-height: 1.38; }\n.twist-sub { font-size: 11.5px; color: var(--text-3); margin-top: 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }\n\n/* ===== Slide 09: Dramatic Gold vs Rose Duel ===== */\n.versus-head {\n  display: inline-flex;\n  align-items: baseline;\n  justify-content: center;\n  gap: 14px;\n  flex-wrap: wrap;\n}\n.versus-x {\n  font-size: clamp(1.4rem, 4vw, 2.2rem);\n  font-weight: 900;\n  color: rgba(255, 255, 255, 0.45);\n}\n\n.dual-grid {\n  display: grid;\n  grid-template-columns: 1fr 1fr;\n  gap: 14px;\n  width: 100%;\n  text-align: left;\n}\n\n.dual-col {\n  padding: 17px;\n  border-radius: 24px;\n  background: rgba(255, 255, 255, 0.08);\n  backdrop-filter: blur(24px) saturate(180%);\n  -webkit-backdrop-filter: blur(24px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.16);\n  border-top-color: rgba(255, 255, 255, 0.30);\n  display: flex;\n  flex-direction: column;\n  gap: 9px;\n}\n\n.dual-col.gold { background: linear-gradient(155deg, rgba(245, 158, 11, 0.22), rgba(20, 18, 28, 0.55)); }\n.dual-col.rose { background: linear-gradient(155deg, rgba(251, 113, 133, 0.22), rgba(20, 18, 28, 0.55)); }\n\n.dual-head { display: flex; align-items: baseline; justify-content: space-between; gap: 6px; }\n.dual-title { font-size: 13.5px; font-weight: 800; color: #FFFFFF; }\n.dual-big { font-size: 24px; font-weight: 900; font-variant-numeric: tabular-nums; }\n.mini-list { display: flex; flex-direction: column; gap: 6px; }\n.mini-row {\n  display: flex;\n  align-items: center;\n  justify-content: space-between;\n  gap: 6px;\n  font-size: 12.5px;\n  color: var(--text-2);\n  padding: 6px 10px;\n  border-radius: 11px;\n  background: rgba(0, 0, 0, 0.24);\n}\n.mini-row strong { color: #FFFFFF; font-variant-numeric: tabular-nums; }\n\n.lucky-ticker {\n  width: 100%;\n  display: flex;\n  flex-wrap: wrap;\n  justify-content: center;\n  gap: 8px;\n}\n.lucky-chip {\n  padding: 6px 13px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.10);\n  border: 1px solid rgba(255, 255, 255, 0.18);\n  font-size: 12px;\n  font-weight: 700;\n  color: #FEF3C7;\n}\n\n/* ===== Slide 10: Level-Up Charging Tracks ===== */\n.kp-list { display: flex; flex-direction: column; gap: 11px; width: 100%; text-align: left; }\n.kp-row {\n  padding: 13px 16px;\n  border-radius: 18px;\n  background: rgba(255, 255, 255, 0.085);\n  border: 1px solid rgba(255, 255, 255, 0.14);\n}\n.kp-row-top { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 8px; }\n.kp-name { font-size: 14px; font-weight: 700; color: #FFFFFF; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }\n.kp-delta { font-size: 13.5px; font-weight: 900; color: #5EEAD4; font-variant-numeric: tabular-nums; white-space: nowrap; }\n.kp-rail { width: 100%; height: 9px; border-radius: 99px; background: rgba(255, 255, 255, 0.12); position: relative; overflow: hidden; }\n.kp-early-mark { position: absolute; top: 0; bottom: 0; left: 0; background: rgba(255, 255, 255, 0.28); border-radius: 99px; z-index: 2; }\n.kp-late-fill {\n  position: absolute;\n  top: 0;\n  bottom: 0;\n  left: 0;\n  border-radius: 99px;\n  background: linear-gradient(90deg, #14B8A6, #38BDF8, #A5F3FC);\n  box-shadow: 0 0 16px rgba(45, 212, 191, 0.55);\n  transform-origin: left center;\n  animation: barGrowX 880ms var(--ease-out) var(--bd, 180ms) both;\n}\n\n.boss-pill {\n  display: inline-flex;\n  align-items: center;\n  gap: 8px;\n  padding: 10px 16px;\n  border-radius: 999px;\n  background: linear-gradient(135deg, rgba(244, 114, 182, 0.18), rgba(244, 63, 94, 0.14));\n  border: 1px solid rgba(244, 114, 182, 0.36);\n  font-size: 12.5px;\n  font-weight: 700;\n  color: #FBCFE8;\n  max-width: 100%;\n}\n\n/* ===== Slide 11: NEW Giant Extreme Records Bento Triptych ===== */\n.extreme-grid {\n  width: 100%;\n  display: grid;\n  grid-template-columns: 1fr 1fr;\n  gap: 14px;\n  text-align: left;\n}\n\n.extreme-hero-tile {\n  grid-column: 1 / -1;\n  padding: clamp(18px, 2.8vw, 26px);\n  border-radius: 26px;\n  background: linear-gradient(135deg, rgba(168, 85, 247, 0.28), rgba(45, 212, 191, 0.14), rgba(16, 14, 28, 0.62));\n  backdrop-filter: blur(26px) saturate(180%);\n  -webkit-backdrop-filter: blur(26px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.22);\n  border-top-color: rgba(255, 255, 255, 0.36);\n  box-shadow: 0 22px 52px rgba(0, 0, 0, 0.38);\n  display: flex;\n  flex-direction: column;\n  gap: 14px;\n}\n\n.extreme-hero-top {\n  display: flex;\n  align-items: baseline;\n  justify-content: space-between;\n  flex-wrap: wrap;\n  gap: 10px;\n}\n\n.extreme-kicker {\n  font-size: 12.5px;\n  font-weight: 800;\n  letter-spacing: 0.06em;\n  color: #E9D5FF;\n  text-transform: uppercase;\n}\n\n.extreme-big-num {\n  font-size: clamp(2.8rem, 8.2vw, 4.8rem);\n  font-weight: 900;\n  line-height: 0.96;\n  letter-spacing: -0.04em;\n  font-variant-numeric: tabular-nums;\n  color: #FFFFFF;\n}\n\n.extreme-sub-tile {\n  padding: clamp(16px, 2.5vw, 24px);\n  border-radius: 24px;\n  backdrop-filter: blur(24px) saturate(180%);\n  -webkit-backdrop-filter: blur(24px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.18);\n  border-top-color: rgba(255, 255, 255, 0.32);\n  display: flex;\n  flex-direction: column;\n  justify-content: space-between;\n  gap: 8px;\n}\n\n.extreme-sub-tile.sprint {\n  background: linear-gradient(145deg, rgba(236, 72, 153, 0.24), rgba(18, 16, 28, 0.58));\n}\n.extreme-sub-tile.rest {\n  background: linear-gradient(145deg, rgba(45, 212, 191, 0.24), rgba(18, 16, 28, 0.58));\n}\n\n.extreme-sub-val {\n  font-size: clamp(2.1rem, 5.8vw, 3.3rem);\n  font-weight: 900;\n  line-height: 1.02;\n  letter-spacing: -0.035em;\n  font-variant-numeric: tabular-nums;\n  color: #FFFFFF;\n}\n\n.extreme-sub-desc {\n  font-size: 13px;\n  font-weight: 600;\n  color: var(--text-2);\n}\n\n/* 30-day live neon pulse dot strip */\n.pulse-30-strip {\n  display: grid;\n  grid-template-columns: repeat(15, 1fr);\n  gap: 6px;\n  width: 100%;\n}\n\n.p-dot {\n  height: 10px;\n  border-radius: 99px;\n  background: rgba(255, 255, 255, 0.12);\n  opacity: 0;\n  animation: dotIgnite 360ms var(--ease-spring) var(--dd, 120ms) forwards;\n}\n.p-dot.lvl1 {\n  background: linear-gradient(90deg, #C084FC, #E879F9);\n  box-shadow: 0 0 10px rgba(232, 121, 249, 0.65);\n}\n.p-dot.lvl2 {\n  background: linear-gradient(90deg, #FFFFFF, #2DD4BF);\n  box-shadow: 0 0 14px rgba(45, 212, 191, 0.9);\n}\n\n@keyframes dotIgnite {\n  0% { opacity: 0; transform: scale(0.4); }\n  100% { opacity: 1; transform: scale(1); }\n}\n\n.bonus-egg-pill {\n  display: inline-flex;\n  align-items: center;\n  gap: 7px;\n  padding: 7px 14px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.08);\n  border: 1px dashed rgba(255, 255, 255, 0.24);\n  font-size: 12px;\n  font-weight: 600;\n  color: var(--text-2);\n  max-width: 100%;\n}\n\n/* ===== Slide 12: 3D Interactive Holographic Persona Finale ===== */\n.finale-confetti {\n  position: absolute;\n  inset: -40px;\n  pointer-events: none;\n  overflow: hidden;\n  z-index: 0;\n}\n.spark-pt {\n  position: absolute;\n  width: var(--sz, 7px);\n  height: var(--sz, 7px);\n  border-radius: 50%;\n  left: var(--x, 50%);\n  top: var(--y, 50%);\n  background: var(--col, #FFFFFF);\n  box-shadow: 0 0 14px var(--col, #FFFFFF);\n  opacity: 0.72;\n  animation: floatSpark var(--dur, 5s) ease-in-out var(--del, 0s) infinite alternate;\n}\n@keyframes floatSpark {\n  from { transform: translate3d(0, 10px, 0) scale(0.8); opacity: 0.35; }\n  to { transform: translate3d(8px, -16px, 0) scale(1.25); opacity: 0.92; }\n}\n\n.finale-card {\n  position: relative;\n  z-index: 2;\n  width: 100%;\n  max-width: 580px;\n  padding: clamp(20px, 3vw, 28px);\n  border-radius: 30px;\n  background: linear-gradient(145deg, rgba(255, 255, 255, 0.16), rgba(255, 255, 255, 0.05));\n  backdrop-filter: blur(28px) saturate(190%);\n  -webkit-backdrop-filter: blur(28px) saturate(190%);\n  border: 1px solid rgba(255, 255, 255, 0.26);\n  border-top-color: rgba(255, 255, 255, 0.46);\n  box-shadow: 0 28px 68px rgba(0, 0, 0, 0.48), inset 0 1px 0 rgba(255, 255, 255, 0.26);\n  display: flex;\n  flex-direction: column;\n  gap: 15px;\n  overflow: hidden;\n  transform-style: preserve-3d;\n  transition: transform 180ms var(--ease-out);\n}\n\n.finale-sheen {\n  position: absolute;\n  inset: 0;\n  pointer-events: none;\n  background: radial-gradient(circle 280px at var(--mx, 50%) var(--my, 30%), rgba(255, 255, 255, 0.22), transparent 68%);\n  opacity: 0.65;\n  transition: opacity 260ms ease;\n}\n\n.finale-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; text-align: left; }\n.finale-cell {\n  padding: 12px 14px;\n  border-radius: 16px;\n  background: rgba(0, 0, 0, 0.26);\n  border: 1px solid rgba(255, 255, 255, 0.12);\n}\n.finale-cell .fc-lbl { font-size: 11px; font-weight: 700; color: var(--text-3); margin-bottom: 3px; }\n.finale-cell .fc-val { font-size: clamp(0.95rem, 2.2vw, 1.16rem); font-weight: 900; color: #FFFFFF; font-variant-numeric: tabular-nums; }\n.tag-row { display: flex; flex-wrap: wrap; justify-content: center; gap: 7px; }\n.mini-tag {\n  padding: 5px 12px;\n  border-radius: 999px;\n  background: rgba(255, 255, 255, 0.12);\n  border: 1px solid rgba(255, 255, 255, 0.18);\n  font-size: 11.5px;\n  font-weight: 700;\n  color: rgba(255, 255, 255, 0.92);\n}\n.finale-actions { position: relative; z-index: 2; display: flex; flex-wrap: wrap; justify-content: center; gap: 10px; }\n\n/* ===== Bottom Story Navigation Chrome ===== */\n.bottom-chrome {\n  position: fixed;\n  bottom: 0;\n  left: 0;\n  right: 0;\n  z-index: 40;\n  padding: 10px clamp(16px, 4vw, 28px) max(14px, env(safe-area-inset-bottom));\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  pointer-events: none;\n}\nbody.mode-wall .bottom-chrome { display: none; }\n\n.bottom-inner {\n  width: 100%;\n  max-width: 820px;\n  display: flex;\n  align-items: center;\n  justify-content: space-between;\n  gap: 12px;\n  pointer-events: auto;\n}\n\n.nav-circle {\n  appearance: none;\n  width: 42px;\n  height: 42px;\n  border-radius: 50%;\n  background: rgba(16, 16, 24, 0.56);\n  backdrop-filter: blur(20px) saturate(180%);\n  -webkit-backdrop-filter: blur(20px) saturate(180%);\n  border: 1px solid rgba(255, 255, 255, 0.18);\n  color: #FFFFFF;\n  font-size: 18px;\n  font-weight: 700;\n  display: inline-flex;\n  align-items: center;\n  justify-content: center;\n  cursor: pointer;\n  transition: transform 110ms var(--ease-out), background-color 180ms ease, opacity 180ms ease;\n}\n.nav-circle:hover:not(:disabled) { background: rgba(255, 255, 255, 0.22); }\n.nav-circle:active:not(:disabled) { transform: scale(0.92); }\n.nav-circle:disabled { opacity: 0.28; cursor: default; }\n.nav-hint { font-size: 12px; font-weight: 600; color: var(--text-3); letter-spacing: 0.02em; text-align: center; }\n\n/* ===== Overview Bento Card Wall Mode ===== */\n.wall-shell {\n  display: none;\n  position: relative;\n  z-index: 15;\n  width: 100%;\n  max-width: 1120px;\n  margin: 0 auto;\n  padding: 78px clamp(16px, 4vw, 32px) 56px;\n}\nbody.mode-wall .wall-shell { display: block; animation: kfFade 260ms var(--ease-out) both; }\n\n.wall-header { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 12px; margin-bottom: 22px; }\n.wall-title { margin: 0; font-size: clamp(1.6rem, 4vw, 2.4rem); font-weight: 900; letter-spacing: -0.03em; }\n.wall-sub { margin: 4px 0 0; font-size: 13.5px; color: var(--text-2); }\n\n.bento-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 14px; }\n\n.bento-card {\n  position: relative;\n  border-radius: 24px;\n  padding: 20px;\n  min-height: 162px;\n  display: flex;\n  flex-direction: column;\n  justify-content: space-between;\n  text-align: left;\n  cursor: pointer;\n  overflow: hidden;\n  border: 1px solid rgba(255, 255, 255, 0.16);\n  border-top-color: rgba(255, 255, 255, 0.30);\n  background:\n    radial-gradient(circle at 88% 14%, var(--card-c1), transparent 62%),\n    radial-gradient(circle at 12% 92%, var(--card-c2), transparent 58%),\n    rgba(16, 16, 24, 0.78);\n  transition: transform 180ms var(--ease-out), border-color 180ms ease;\n}\n.bento-card:hover { transform: translateY(-3px); border-color: rgba(255, 255, 255, 0.36); }\n.bento-card:active { transform: scale(0.97); }\n.bento-top { display: flex; align-items: center; justify-content: space-between; gap: 8px; }\n.bento-idx { font-size: 11px; font-weight: 800; letter-spacing: 0.08em; color: rgba(255, 255, 255, 0.78); padding: 4px 10px; border-radius: 999px; background: rgba(0, 0, 0, 0.32); }\n.bento-save {\n  appearance: none; width: 32px; height: 32px; border-radius: 50%; border: 1px solid rgba(255, 255, 255, 0.22);\n  background: rgba(0, 0, 0, 0.36); color: #FFFFFF; font-size: 14px; font-weight: 800; cursor: pointer;\n  display: inline-flex; align-items: center; justify-content: center; transition: transform 110ms var(--ease-out), background-color 150ms ease;\n}\n.bento-save:hover { background: rgba(255, 255, 255, 0.24); }\n.bento-save:active { transform: scale(0.92); }\n.bento-stat { font-size: 27px; font-weight: 900; letter-spacing: -0.03em; font-variant-numeric: tabular-nums; margin: 14px 0 4px; color: #FFFFFF; line-height: 1.1; }\n.bento-desc { font-size: 12.5px; color: rgba(255, 255, 255, 0.76); margin-top: 2px; }\n\n/* ===== 9:16 Share Card Export Modal ===== */\n.modal-scrim {\n  position: fixed; inset: 0; z-index: 90; background: rgba(4, 4, 8, 0.78);\n  backdrop-filter: blur(16px); -webkit-backdrop-filter: blur(16px);\n  display: none; align-items: center; justify-content: center; padding: 20px;\n}\n.modal-scrim.open { display: flex; animation: kfFade 200ms ease both; }\n.modal-sheet {\n  width: 100%; max-width: 410px; max-height: 92dvh; background: rgba(20, 20, 30, 0.92);\n  border: 1px solid rgba(255, 255, 255, 0.18); border-top-color: rgba(255, 255, 255, 0.30);\n  border-radius: 28px; padding: 18px; display: flex; flex-direction: column; align-items: center; gap: 14px;\n  box-shadow: 0 32px 72px rgba(0, 0, 0, 0.64);\n}\n.modal-head { width: 100%; display: flex; align-items: center; justify-content: space-between; }\n.modal-title { font-size: 15px; font-weight: 800; }\n.modal-preview { width: auto; max-width: 100%; max-height: 62dvh; aspect-ratio: 9 / 16; border-radius: 18px; border: 1px solid rgba(255, 255, 255, 0.18); box-shadow: 0 18px 40px rgba(0, 0, 0, 0.5); display: block; }\n.modal-actions { width: 100%; display: flex; gap: 8px; }\n.modal-actions .btn-primary { flex: 1; height: 42px; font-size: 14px; padding: 0 16px; }\n.modal-actions .btn-secondary { height: 42px; font-size: 13px; padding: 0 14px; }\n.modal-tip { font-size: 11.5px; color: var(--text-3); margin: -6px 0 0; }\n\n/* ===== Mobile Responsive (<= 640px) ===== */\n@media (max-width: 640px) {\n  .year-split-grid, .year-asym-grid { grid-template-columns: 1fr; gap: 10px; text-align: center; }\n  .year-split-grid .sub-chip-row { justify-content: center; }\n  .year-asym-grid .glass-card { padding: 12px 14px; gap: 8px; }\n  .year-asym-grid .sub-tower { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; text-align: left; }\n  .year-asym-grid .sub-tower > span { grid-column: 1 / -1; text-align: center; }\n  .sub-tower-card { padding: 9px 11px; gap: 4px; }\n  .spark-svg { height: 92px; }\n  .stat-pill { padding: 9px 10px; }\n  .split-banner { flex-direction: column; align-items: center; text-align: center; gap: 4px; }\n  .slide-layer.align-left { align-items: center; text-align: center; }\n  .editorial-head-row { justify-content: center; text-align: center; }\n  .track-row { margin-left: 0 !important; }\n  .vinyl-disc { width: 58px; height: 58px; }\n  .extreme-hero-top { justify-content: space-between; }\n  .pulse-30-strip { grid-template-columns: repeat(10, 1fr); gap: 5px; }\n  .underline-sweep::after { bottom: -3px; height: 5px; }\n}\n\n@media (max-width: 540px) {\n  .top-chrome { padding: max(10px, env(safe-area-inset-top)) 12px 8px; gap: 8px; }\n  .chrome-bar { gap: 6px; }\n  .brand-pill { padding: 5px 9px; font-size: 11px; gap: 5px; }\n  .brand-years { display: none; }\n  .ctrl-group { gap: 5px; }\n  .glass-btn { height: 32px; padding: 0 9px; font-size: 11.5px; gap: 4px; }\n  .glass-btn.icon-only { width: 32px; padding: 0; }\n  .btn-label-full { display: none; }\n  .story-shell { padding: 68px 14px 60px; }\n  .dual-grid { grid-template-columns: 1fr; gap: 9px; }\n  .dual-col { padding: 12px 14px; }\n  .twist-metric-box { min-width: 78px; padding: 8px; }\n  .twist-num { font-size: 18px; }\n  .twist-sticker { padding: 11px 13px; gap: 10px; }\n  .track-row { padding: 10px 12px; gap: 10px; }\n  .track-cover { width: 42px; height: 42px; font-size: 16px; }\n  .extreme-grid { gap: 10px; }\n  .extreme-hero-tile { padding: 15px 16px; gap: 10px; }\n  .extreme-sub-tile { padding: 14px; }\n  .extreme-sub-val { font-size: 1.85rem; }\n  .finale-card { padding: 16px; gap: 11px; }\n  .finale-cell { padding: 10px 11px; }\n  .btn-primary, .btn-secondary { height: 42px; font-size: 13.5px; padding: 0 18px; }\n  .tap-zone { width: 12vw; }\n}\n\n@media (max-height: 700px) {\n  .story-shell { padding: 64px 14px 56px; }\n  .slide-layer { gap: 9px; }\n  .glass-card { padding: 13px 16px; }\n  .wd-chart { height: 110px; }\n}\n\n/* ===== Accessibility: Reduced Motion & Transparency ===== */\n@media (prefers-reduced-motion: reduce) {\n  .ambient-orb, .cover-ring-outer, .cover-ring-inner, .vinyl-disc, .spark-pt, .spark-beacon, .hero-stat.shimmer {\n    animation: none !important;\n  }\n  .an-fade, .an-burst, .an-curtain, .an-stamp, .an-from-left, .an-from-right, .an-from-top, .an-from-bottom,\n  .an-depth3d, .an-card-deal, .an-sticker, .an-chip-pop, .an-flip3d,\n  .slide-enter-next, .slide-enter-prev, .slide-exit-next, .slide-exit-prev,\n  .beam-fill, .wd-bar, .track-bar-fill, .kp-late-fill, .p-dot {\n    animation: kfFade 180ms ease both !important;\n    transform: none !important;\n    clip-path: none !important;\n  }\n  .spark-line-draw { stroke-dashoffset: 0 !important; animation: none !important; }\n  .spark-area-fade { opacity: 1 !important; animation: none !important; }\n}\n\n@media (prefers-reduced-transparency: reduce) {\n  .glass-card, .glass-btn, .brand-pill, .nav-circle, .finale-card, .modal-sheet, .twist-sticker, .dual-col, .extreme-hero-tile, .extreme-sub-tile {\n    background: #161622 !important;\n    backdrop-filter: none !important;\n    -webkit-backdrop-filter: none !important;\n  }\n}\n</style>\n</head>\n<body>\n\n<div class="ambient-bg" aria-hidden="true">\n  <div class="ambient-orb orb-1"></div>\n  <div class="ambient-orb orb-2"></div>\n  <div class="ambient-orb orb-3"></div>\n  <div class="ambient-vignette"></div>\n  <div class="ambient-grain"></div>\n</div>\n\n<header class="top-chrome">\n  <div class="progress-track" id="progressTrack" role="tablist" aria-label="故事进度"></div>\n  <div class="chrome-bar">\n    <div class="brand-pill">\n      <span class="brand-dot"></span>\n      <span id="brandTitle">REPLAY</span>\n      <span class="slide-counter" id="slideCounter">01/12</span>\n    </div>\n    <div class="ctrl-group">\n      <button type="button" class="glass-btn" id="btnAuto" title="自动播放故事">\n        <span id="autoIcon">▶</span><span class="btn-label-full" id="autoLabel">自动</span>\n      </button>\n      <button type="button" class="glass-btn icon-only" id="btnSound" title="切换柔和氛围音效" aria-label="音效开关">🔇</button>\n      <button type="button" class="glass-btn" id="btnWall" title="切换全景极简卡片墙">\n        <span>⊞</span><span id="wallBtnLabel">卡片墙</span>\n      </button>\n      <button type="button" class="glass-btn" id="btnShare" title="保存当前屏 9:16 分享图">\n        <span>↓</span><span>存图</span>\n      </button>\n    </div>\n  </div>\n</header>\n\n<main class="story-shell" id="storyShell">\n  <div class="tap-zone left" id="tapPrev" aria-label="上一屏"></div>\n  <div class="tap-zone right" id="tapNext" aria-label="下一屏"></div>\n  <div class="stage-viewport" id="stageViewport"></div>\n</main>\n\n<footer class="bottom-chrome">\n  <div class="bottom-inner">\n    <button type="button" class="nav-circle" id="btnPrev" aria-label="上一屏">‹</button>\n    <div class="nav-hint" id="navHint">点击左右 / 滑动 / 键盘翻页</div>\n    <button type="button" class="nav-circle" id="btnNext" aria-label="下一屏">›</button>\n  </div>\n</footer>\n\n<section class="wall-shell" id="wallShell" aria-label="全景极简卡片墙">\n  <div class="wall-header">\n    <div>\n      <h1 class="wall-title" id="wallHeading">全景极简卡片墙</h1>\n      <p class="wall-sub" id="wallSub">点任意卡片直接回到那一屏，点右上角 ↓ 一键存 9:16 高清分享图</p>\n    </div>\n    <div class="ctrl-group">\n      <button type="button" class="btn-secondary" id="btnWallSaveFinale" style="height:38px;padding:0 15px;font-size:13px;">↓ 保存终极收官卡</button>\n      <button type="button" class="btn-primary" id="btnBackStory" style="height:38px;padding:0 16px;font-size:13px;">▶ 返回故事流</button>\n    </div>\n  </div>\n  <div class="bento-grid" id="bentoGrid"></div>\n</section>\n\n<div class="modal-scrim" id="shareModal" role="dialog" aria-modal="true" aria-label="分享图预览">\n  <div class="modal-sheet">\n    <div class="modal-head">\n      <div class="modal-title" id="shareModalTitle">9:16 高清分享图（1080×1920）</div>\n      <button type="button" class="glass-btn icon-only" id="btnCloseModal" aria-label="关闭">✕</button>\n    </div>\n    <img id="sharePreviewImg" class="modal-preview" alt="9:16 分享图预览" />\n    <div class="modal-actions">\n      <button type="button" class="btn-secondary" id="btnSwitchFinale">收官卡</button>\n      <button type="button" class="btn-primary" id="btnDownloadPng">↓ 保存高清 PNG</button>\n    </div>\n    <p class="modal-tip">手机浏览器亦可直接长按图片保存到相册</p>\n  </div>\n</div>\n\n<script>\nwindow.__WRAPPED_DATA__ = __WRAPPED_DATA_JSON__;\n</script>\n<script>\n__WRAPPED_APP_JS__\n</script>\n</body>\n</html>\n'

WRAPPED_APP_JS = '(function () {\n  "use strict";\n\n  const DATA = window.__WRAPPED_DATA__;\n  const SLIDES = DATA.slides || [];\n  const META = DATA.meta || {};\n  const REDUCED_MOTION = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;\n\n  const AUTO_MS = 6000;\n  let currentIdx = 0;\n  let isWallMode = false;\n  let autoPlaying = false;\n  let autoStartTs = 0;\n  let autoRaf = 0;\n  let activeCountRaf = 0;\n  let wheelLockUntil = 0;\n  let modalSlideIdx = 0;\n  let lastDataUrl = "";\n\n  const progressTrack = document.getElementById("progressTrack");\n  const brandTitle = document.getElementById("brandTitle");\n  const slideCounter = document.getElementById("slideCounter");\n  const stageViewport = document.getElementById("stageViewport");\n  const btnPrev = document.getElementById("btnPrev");\n  const btnNext = document.getElementById("btnNext");\n  const navHint = document.getElementById("navHint");\n  const btnAuto = document.getElementById("btnAuto");\n  const autoIcon = document.getElementById("autoIcon");\n  const autoLabel = document.getElementById("autoLabel");\n  const btnSound = document.getElementById("btnSound");\n  const btnWall = document.getElementById("btnWall");\n  const wallBtnLabel = document.getElementById("wallBtnLabel");\n  const btnShare = document.getElementById("btnShare");\n  const bentoGrid = document.getElementById("bentoGrid");\n  const wallHeading = document.getElementById("wallHeading");\n  const shareModal = document.getElementById("shareModal");\n  const sharePreviewImg = document.getElementById("sharePreviewImg");\n  const shareModalTitle = document.getElementById("shareModalTitle");\n  const btnDownloadPng = document.getElementById("btnDownloadPng");\n  const btnSwitchFinale = document.getElementById("btnSwitchFinale");\n\n  function esc(str) {\n    return String(str == null ? "" : str)\n      .replace(/&/g, "&amp;")\n      .replace(/</g, "&lt;")\n      .replace(/>/g, "&gt;")\n      .replace(/"/g, "&quot;");\n  }\n\n  function pad2(n) { return String(n).padStart(2, "0"); }\n\n  function fmtNum(val, dec) {\n    if (val == null || isNaN(val)) return "-";\n    const d = dec || 0;\n    return Number(val).toLocaleString("en-US", {\n      minimumFractionDigits: d,\n      maximumFractionDigits: d,\n    });\n  }\n\n  brandTitle.innerHTML = META.year_span_text\n    ? `REPLAY<span class="brand-years"> · ${esc(META.year_span_text)}</span>`\n    : "REPLAY";\n  wallHeading.textContent = `${META.student_name || "你的"} · 全景极简卡片墙`;\n\n  // ===== Web Audio Gentle Pentatonic Synth (Default OFF) =====\n  let soundOn = false;\n  let audioCtx = null;\n  const PENTA_HZ = [523.25, 587.33, 659.25, 783.99, 880.0, 1046.5, 1174.66, 1318.51];\n\n  function ensureAudio() {\n    if (!audioCtx) {\n      const AC = window.AudioContext || window.webkitAudioContext;\n      if (AC) audioCtx = new AC();\n    }\n    if (audioCtx && audioCtx.state === "suspended") audioCtx.resume().catch(() => {});\n  }\n\n  function playTone(freq, dur, gainPeak, delaySec) {\n    if (!soundOn || !audioCtx) return;\n    try {\n      const now = audioCtx.currentTime + (delaySec || 0);\n      const osc = audioCtx.createOscillator();\n      const gain = audioCtx.createGain();\n      osc.type = "sine";\n      osc.frequency.setValueAtTime(freq, now);\n      gain.gain.setValueAtTime(0.0001, now);\n      gain.gain.exponentialRampToValueAtTime(gainPeak || 0.055, now + 0.018);\n      gain.gain.exponentialRampToValueAtTime(0.0001, now + (dur || 0.24));\n      osc.connect(gain);\n      gain.connect(audioCtx.destination);\n      osc.start(now);\n      osc.stop(now + (dur || 0.24) + 0.02);\n    } catch (_) {}\n  }\n\n  function playSlideChime(idx) {\n    if (!soundOn) return;\n    ensureAudio();\n    playTone(PENTA_HZ[idx % PENTA_HZ.length], 0.26, 0.05, 0);\n    if (idx === SLIDES.length - 1) {\n      playTone(659.25, 0.45, 0.04, 0.07);\n      playTone(783.99, 0.55, 0.04, 0.14);\n      playTone(1046.5, 0.65, 0.045, 0.21);\n    }\n  }\n\n  // ===== Ambient Palette Transition =====\n  function applyPalette(pal) {\n    if (!pal) return;\n    const r = document.documentElement.style;\n    r.setProperty("--c1", pal.c1);\n    r.setProperty("--c2", pal.c2);\n    r.setProperty("--c3", pal.c3);\n    r.setProperty("--accent", pal.accent || pal.c1);\n  }\n\n  // ===== Luminous Top Progress Segments =====\n  function buildProgressSegments() {\n    progressTrack.innerHTML = SLIDES.map((s, i) => `\n      <button type="button" class="seg-btn" data-idx="${i}" role="tab" aria-label="第 ${i + 1} 屏：${esc(s.wall_title || s.title)}">\n        <span class="seg-rail"><span class="seg-fill"></span></span>\n      </button>\n    `).join("");\n\n    progressTrack.querySelectorAll(".seg-btn").forEach((btn) => {\n      btn.addEventListener("click", () => {\n        const target = Number(btn.dataset.idx);\n        stopAuto();\n        goToSlide(target, target >= currentIdx ? 1 : -1);\n      });\n    });\n  }\n\n  function updateProgressUI(activePct) {\n    const segs = progressTrack.querySelectorAll(".seg-btn");\n    segs.forEach((btn, i) => {\n      const isDone = i < currentIdx;\n      const isActive = i === currentIdx;\n      btn.classList.toggle("done", isDone);\n      btn.classList.toggle("active", isActive);\n      btn.setAttribute("aria-selected", isActive ? "true" : "false");\n      if (isActive) {\n        btn.style.setProperty("--seg-progress", `${activePct != null ? activePct : 100}%`);\n      } else {\n        btn.style.removeProperty("--seg-progress");\n      }\n    });\n    slideCounter.textContent = `${pad2(currentIdx + 1)}/${pad2(SLIDES.length)}`;\n    btnPrev.disabled = currentIdx === 0;\n    btnNext.disabled = currentIdx === SLIDES.length - 1;\n    const s = SLIDES[currentIdx];\n    navHint.textContent = currentIdx === 0\n      ? "点击左右 / 滑动 / 方向键翻页"\n      : (currentIdx === SLIDES.length - 1 ? "已到达终极收官卡 · 可存图或切换卡片墙" : `${s.wall_title || ""} · ← / → 切屏`);\n  }\n\n  // ===== Tabular Rolling Counter =====\n  function animateCounter(el, target, decimals) {\n    if (!el || target == null || isNaN(target)) return;\n    if (REDUCED_MOTION) {\n      el.textContent = fmtNum(target, decimals);\n      return;\n    }\n    if (activeCountRaf) cancelAnimationFrame(activeCountRaf);\n    const startTs = performance.now();\n    const dur = 640;\n    const tick = (now) => {\n      const p = Math.min(1, (now - startTs) / dur);\n      const eased = 1 - Math.pow(1 - p, 3);\n      el.textContent = fmtNum(target * eased, decimals);\n      if (p < 1) {\n        activeCountRaf = requestAnimationFrame(tick);\n      } else {\n        el.textContent = fmtNum(target, decimals);\n        activeCountRaf = 0;\n      }\n    };\n    activeCountRaf = requestAnimationFrame(tick);\n  }\n\n  // ===== Animated Live-Draw Sparkline SVG =====\n  function buildSparklineSVG(points, mode, accent) {\n    if (!points || points.length < 2) return "";\n    const W = 540, H = 128, padX = 38, padY = 28;\n    const vals = points.map((p) => Number(p.val));\n    const minV = Math.min(...vals);\n    const maxV = Math.max(...vals);\n    const span = Math.max(maxV - minV, 1);\n    const isRank = mode === "true_rank";\n\n    const coords = points.map((p, i) => {\n      const x = padX + (i / (points.length - 1)) * (W - padX * 2);\n      const norm = isRank ? (maxV - p.val) / span : (p.val - minV) / span;\n      const y = (H - padY) - norm * (H - padY * 2);\n      return { x, y, p };\n    });\n\n    const bestIdx = isRank ? vals.indexOf(minV) : vals.indexOf(maxV);\n    const lineD = coords.map((c, i) => `${i === 0 ? "M" : "L"}${c.x.toFixed(1)},${c.y.toFixed(1)}`).join(" ");\n    const areaD = `${lineD} L${coords[coords.length - 1].x.toFixed(1)},${H - 8} L${coords[0].x.toFixed(1)},${H - 8} Z`;\n    const gid = `spg_${Math.random().toString(36).slice(2, 7)}`;\n\n    const dots = coords.map((c, i) => {\n      const isKey = i === 0 || i === coords.length - 1 || i === bestIdx;\n      const r = i === bestIdx ? 6.5 : (isKey ? 4.2 : 2.8);\n      const fill = i === bestIdx ? "#FFFFFF" : accent;\n      let lbl = "";\n      if (isKey) {\n        const text = isRank ? `#${c.p.rank}` : `${c.p.val}%`;\n        const dy = c.y < 40 ? 20 : -12;\n        lbl = `<text x="${c.x.toFixed(1)}" y="${(c.y + dy).toFixed(1)}" text-anchor="middle" fill="${i === bestIdx ? "#FFFFFF" : "rgba(255,255,255,0.82)"}" font-size="${i === bestIdx ? 13 : 11.5}" font-weight="800">${esc(text)}</text>`;\n      }\n      return `\n        ${i === bestIdx ? `<circle class="spark-beacon" cx="${c.x.toFixed(1)}" cy="${c.y.toFixed(1)}" r="15" fill="${accent}" opacity="0.45"/>` : ""}\n        <circle cx="${c.x.toFixed(1)}" cy="${c.y.toFixed(1)}" r="${r}" fill="${fill}" stroke="#080810" stroke-width="2"/>\n        ${lbl}\n      `;\n    }).join("");\n\n    return `\n      <div class="spark-box">\n        <svg class="spark-svg" viewBox="0 0 ${W} ${H}" aria-hidden="true">\n          <defs>\n            <linearGradient id="${gid}" x1="0" y1="0" x2="0" y2="1">\n              <stop offset="0%" stop-color="${accent}" stop-opacity="0.40"/>\n              <stop offset="100%" stop-color="${accent}" stop-opacity="0.0"/>\n            </linearGradient>\n          </defs>\n          <path class="spark-area-fade" d="${areaD}" fill="url(#${gid})"/>\n          <path class="spark-line-draw" d="${lineD}" fill="none" stroke="${accent}" stroke-width="3.6" stroke-linecap="round" stroke-linejoin="round"/>\n          ${dots}\n        </svg>\n      </div>\n    `;\n  }\n\n  // ===== Render 12 Diverse Editorial Slide Compositions =====\n  function renderSlideContent(s, slideIndex) {\n    const d = s.data || {};\n    const accent = (s.palette && s.palette.accent) || "#FF4D79";\n\n    // 01: Dual Orbital Sonic Cover\n    if (s.type === "cover") {\n      const idLine = [d.school, d.cohort, d.combo].filter(Boolean).join(" · ") || d.student_name || "高中成长档案";\n      return {\n        alignLeft: false,\n        html: `\n          <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n          <div class="cover-stage an-burst" style="--d:40ms;">\n            <div class="cover-ring-outer" aria-hidden="true"></div>\n            <div class="cover-ring-inner" aria-hidden="true"></div>\n            <p class="slide-kicker" style="margin-bottom:8px;">${esc(s.title)}</p>\n            <h1 class="hero-stat xl shimmer"><span class="count-up" data-val="${s.hero_num}" data-dec="0">${fmtNum(s.hero_num, 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h1>\n          </div>\n          <p class="punchline an-from-bottom" style="--d:110ms;">${esc(s.punchline)}</p>\n          <div class="identity-chip an-chip-pop" style="--d:170ms;">${esc(idLine)}</div>\n          <div class="an-from-bottom" style="--d:220ms;margin-top:4px;">\n            <button type="button" class="btn-primary" data-action="start">开启我的 Replay →</button>\n          </div>\n        `,\n      };\n    }\n\n    // 02: Left-Aligned Magazine Editorial Poster + Curtain Reveal + Tilted Stamp\n    if (s.type === "total_impact") {\n      return {\n        alignLeft: true,\n        html: `\n          <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n          <div class="editorial-head-row">\n            <div class="an-curtain" style="--d:30ms;">\n              <p class="slide-kicker" style="margin-bottom:6px;color:rgba(255,255,255,0.78);">${esc(s.title)}</p>\n              <h2 class="hero-stat xl"><span class="count-up" data-val="${s.hero_num}" data-dec="${s.hero_decimals || 0}">${fmtNum(s.hero_num, s.hero_decimals || 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h2>\n            </div>\n            <div class="stamp-sticker an-stamp" style="--d:180ms;">✦ ≈ 攒下 ${d.equiv_750} 场 750 分满分大考</div>\n          </div>\n          <div class="glass-card an-from-bottom" style="--d:120ms;display:flex;flex-direction:column;gap:18px;">\n            <div class="beam-wrap">\n              <div class="beam-head">\n                <span>全周期累计实得 / 满分</span>\n                <span>${d.overall_rate}%（${fmtNum(d.total_earned, 1)} / ${fmtNum(d.total_full, 0)}）</span>\n              </div>\n              <div class="beam-rail"><div class="beam-fill" style="--target-w:${Math.min(100, Math.max(8, d.overall_rate))}%;"></div></div>\n            </div>\n            <div class="pill-row">\n              <div class="stat-pill"><span class="sp-val">${d.exam_count}</span><span class="sp-lbl">有效考试场次</span></div>\n              <div class="stat-pill"><span class="sp-val">${d.paper_count}</span><span class="sp-lbl">完整+小测答卷</span></div>\n              <div class="stat-pill"><span class="sp-val">${d.major_count}</span><span class="sp-lbl">多科大型联考</span></div>\n            </div>\n          </div>\n        `,\n      };\n    }\n\n    // 03: Split Header + Musical Wave Bouncing Equalizer\n    if (s.type === "rhythm") {\n      const bars = d.bars || [];\n      const maxC = Math.max(1, ...bars.map((b) => b.count));\n      const barsHtml = bars.map((b, i) => {\n        const pct = Math.max(11, Math.round((b.count / maxC) * 100));\n        return `\n          <div class="wd-col ${b.is_peak ? "peak" : ""}">\n            <span class="wd-num">${b.count}</span>\n            <div class="wd-bar-wrap"><div class="wd-bar" style="height:${pct}%;--bd:${80 + i * 52}ms;"></div></div>\n            <span class="wd-day">${esc(b.short)}</span>\n          </div>\n        `;\n      }).join("");\n\n      return {\n        alignLeft: false,\n        html: `\n          <div class="split-banner">\n            <div class="an-from-left" style="--d:20ms;">\n              <div class="eyebrow" style="margin-bottom:10px;">${esc(s.eyebrow)}</div>\n              <p class="slide-kicker" style="font-size:clamp(1.45rem,4vw,2.2rem);">${esc(d.top2_label)}</p>\n              <p class="punchline" style="margin-top:6px;">${esc(s.punchline)}</p>\n            </div>\n            <div class="an-from-right" style="--d:40ms;flex-shrink:0;">\n              <h2 class="hero-stat"><span class="count-up" data-val="${s.hero_num}" data-dec="1">${fmtNum(s.hero_num, 1)}</span><span class="hero-unit">%</span></h2>\n            </div>\n          </div>\n          <div class="glass-card an-from-bottom" style="--d:90ms;display:flex;flex-direction:column;gap:14px;">\n            <div class="wd-chart">${barsHtml}</div>\n            <div class="pill-row">\n              <div class="stat-pill"><span class="sp-val">${d.avg_gap_days} 天</span><span class="sp-lbl">平均考试间隔</span></div>\n              <div class="stat-pill"><span class="sp-val">${d.week_streak} 周</span><span class="sp-lbl">最长连续不断档</span></div>\n              <div class="stat-pill"><span class="sp-val">${d.busiest_month_count} 场</span><span class="sp-lbl">最忙月 ${esc(d.busiest_month)}</span></div>\n            </div>\n          </div>\n        `,\n      };\n    }\n\n    // 04 / 05 / 06: 3 Distinct Yearly Layouts (Split / Reversed Converge / 3D Climax)\n    if (s.type === "year_card") {\n      const sparkHtml = buildSparklineSVG(d.chart_points, d.chart_mode, accent);\n      const subChips = (d.top_subs || []).map((sb) => `\n        <span class="sub-mini-chip">\n          <span class="sub-dot" style="background:${esc(sb.color)};"></span>\n          ${esc(sb.short)} ${sb.avg_rate}% · 最高 ${esc(sb.peak)}\n        </span>\n      `).join("");\n\n      // Style C: Final Year with True Rank (3D Perspective Climax Stage)\n      if (d.has_true_rank || s.id === "year_3") {\n        return {\n          alignLeft: false,\n          html: `\n            <div class="split-banner">\n              <div class="an-from-left" style="--d:10ms;">\n                <div class="eyebrow" style="margin-bottom:8px;">${esc(s.eyebrow)}</div>\n                <p class="slide-kicker" style="font-size:clamp(1.25rem,3.1vw,1.75rem);">${esc(s.title)}</p>\n              </div>\n              <div class="rank-super-badge an-chip-pop" style="--d:140ms;">★ ${esc(d.rank_badge)}</div>\n            </div>\n            <div class="glass-card an-depth3d" style="--d:60ms;position:relative;overflow:hidden;display:flex;flex-direction:column;gap:12px;">\n              <div class="year-watermark" aria-hidden="true">${esc(d.year_short || "")}</div>\n              <div style="display:flex;align-items:baseline;justify-content:center;gap:10px;flex-wrap:wrap;">\n                <span style="font-size:13px;font-weight:700;color:var(--text-3);">巅峰总分</span>\n                <h2 class="hero-stat compact"><span class="count-up" data-val="${s.hero_num}" data-dec="${s.hero_decimals || 0}">${fmtNum(s.hero_num, s.hero_decimals || 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h2>\n              </div>\n              ${sparkHtml}\n              <div class="pill-row">\n                <div class="stat-pill"><span class="sp-val">${d.exam_count} 场</span><span class="sp-lbl">全年实战</span></div>\n                <div class="stat-pill"><span class="sp-val">${d.avg_major_rate != null ? d.avg_major_rate + "%" : d.major_count + " 场"}</span><span class="sp-lbl">大考均分率</span></div>\n                <div class="stat-pill"><span class="sp-val">${d.full_score_count} 次</span><span class="sp-lbl">满分高光</span></div>\n              </div>\n            </div>\n          `,\n        };\n      }\n\n      // Style B: Year 2 (Reversed Asymmetric Split + Dual-Side Converge)\n      if (s.id === "year_2") {\n        const subTower = (d.top_subs || []).map((sb, i) => `\n          <div class="sub-tower-card">\n            <div style="display:flex;justify-content:space-between;align-items:baseline;">\n              <span style="font-weight:800;font-size:15px;">${esc(sb.short)}</span>\n              <span style="font-weight:900;font-size:18px;color:${esc(sb.color)};">${sb.avg_rate}%</span>\n            </div>\n            <div class="track-bar"><div class="track-bar-fill" style="width:${Math.min(100, sb.avg_rate)}%;background:${esc(sb.color)};--bd:${200 + i * 90}ms;"></div></div>\n            <span style="font-size:11.5px;color:var(--text-3);">最高 ${esc(sb.peak)}</span>\n          </div>\n        `).join("");\n\n        return {\n          alignLeft: false,\n          html: `\n            <div class="split-banner">\n              <div class="an-from-left" style="--d:10ms;">\n                <div class="eyebrow" style="margin-bottom:8px;">${esc(s.eyebrow)}</div>\n                <p class="slide-kicker" style="font-size:clamp(1.25rem,3.1vw,1.72rem);">${esc(s.title)}</p>\n              </div>\n              <div class="an-from-right" style="--d:30ms;flex-shrink:0;">\n                <h2 class="hero-stat compact"><span class="count-up" data-val="${s.hero_num}" data-dec="${s.hero_decimals || 0}">${fmtNum(s.hero_num, s.hero_decimals || 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h2>\n              </div>\n            </div>\n            <div class="year-asym-grid">\n              <div class="glass-card an-from-left" style="--d:90ms;position:relative;overflow:hidden;display:flex;flex-direction:column;justify-content:space-between;gap:12px;">\n                <div class="year-watermark" aria-hidden="true">${esc(d.year_short || "")}</div>\n                <div class="rank-pill-highlight" style="align-self:flex-start;">${esc(d.rank_badge)}</div>\n                ${sparkHtml || `<p class="punchline">${esc(s.punchline)}</p>`}\n                <div class="pill-row">\n                  <div class="stat-pill"><span class="sp-val">${d.exam_count} 场</span><span class="sp-lbl">实战</span></div>\n                  <div class="stat-pill"><span class="sp-val">${d.avg_major_rate != null ? d.avg_major_rate + "%" : "-"}</span><span class="sp-lbl">均分率</span></div>\n                  <div class="stat-pill"><span class="sp-val">${d.full_score_count} 次</span><span class="sp-lbl">满分</span></div>\n                </div>\n              </div>\n              <div class="glass-card sub-tower an-from-right" style="--d:110ms;">\n                <span style="font-size:11.5px;font-weight:800;letter-spacing:0.08em;color:var(--text-3);text-transform:uppercase;">学年领跑王牌</span>\n                ${subTower || `<p class="punchline">${esc(s.punchline)}</p>`}\n              </div>\n            </div>\n          `,\n        };\n      }\n\n      // Style A: Year 1 (Magazine Left-Text / Right-Chart Split)\n      return {\n        alignLeft: false,\n        html: `\n          <div class="year-split-grid">\n            <div class="an-from-left" style="--d:20ms;display:flex;flex-direction:column;gap:12px;">\n              <div><span class="eyebrow">${esc(s.eyebrow)}</span></div>\n              <p class="slide-kicker" style="font-size:clamp(1.3rem,3.3vw,1.8rem);">${esc(s.title)}</p>\n              <h2 class="hero-stat compact" style="justify-content:flex-start;"><span class="count-up" data-val="${s.hero_num}" data-dec="${s.hero_decimals || 0}">${fmtNum(s.hero_num, s.hero_decimals || 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h2>\n              <p class="punchline" style="font-size:0.95rem;">${esc(s.punchline)}</p>\n              ${subChips ? `<div class="sub-chip-row">${subChips}</div>` : ""}\n            </div>\n            <div class="glass-card an-from-right" style="--d:80ms;position:relative;overflow:hidden;display:flex;flex-direction:column;gap:14px;">\n              <div class="year-watermark" aria-hidden="true">${esc(d.year_short || "")}</div>\n              <div class="rank-pill-highlight" style="align-self:flex-start;">${esc(d.rank_badge)}</div>\n              ${sparkHtml}\n              <div class="pill-row">\n                <div class="stat-pill"><span class="sp-val">${d.exam_count} 场</span><span class="sp-lbl">学年实战</span></div>\n                <div class="stat-pill"><span class="sp-val">${d.avg_major_rate != null ? d.avg_major_rate + "%" : d.major_count + " 场"}</span><span class="sp-lbl">大考均率</span></div>\n                <div class="stat-pill"><span class="sp-val">${d.full_score_count} 次</span><span class="sp-lbl">满分高光</span></div>\n              </div>\n            </div>\n          </div>\n        `,\n      };\n    }\n\n    // 07: Apple Music Stepped Album Deck + Spinning Vinyl Disc\n    if (s.type === "top_subjects") {\n      const indents = [0, 14, 28];\n      const delays = [90, 155, 210];\n      const rows = (d.top3 || []).map((t, i) => `\n        <div class="track-row ${i === 0 ? "first" : ""} an-card-deal" style="--step-indent:${indents[i] || 0}px;--d:${delays[i] || 220}ms;">\n          <div class="track-cover" style="background:linear-gradient(135deg, ${esc(t.color)}, rgba(10,10,18,0.85));">#${t.rank}</div>\n          <div class="track-info">\n            <div class="track-top">\n              <span class="track-name">${esc(t.subject)}</span>\n              <span class="track-rate">${t.avg_rate}%</span>\n            </div>\n            <div class="track-meta">${esc(t.meta_text)}</div>\n            <div class="track-bar"><div class="track-bar-fill" style="width:${Math.min(100, t.avg_rate)}%;background:${esc(t.color)};--bd:${200 + i * 70}ms;"></div></div>\n          </div>\n        </div>\n      `).join("");\n\n      return {\n        alignLeft: false,\n        html: `\n          <div class="split-banner" style="align-items:center;">\n            <div class="an-from-left" style="--d:10ms;">\n              <div class="eyebrow" style="margin-bottom:10px;">${esc(s.eyebrow)}</div>\n              <div style="display:flex;align-items:baseline;gap:12px;flex-wrap:wrap;">\n                <p class="slide-kicker" style="font-size:clamp(1.4rem,3.8vw,2.1rem);">${esc(s.title)}</p>\n                <h2 class="hero-stat compact"><span class="count-up" data-val="${s.hero_num}" data-dec="1">${fmtNum(s.hero_num, 1)}</span><span class="hero-unit">%</span></h2>\n              </div>\n              <p class="punchline" style="margin-top:4px;">${esc(s.punchline)}</p>\n            </div>\n            <div class="vinyl-disc an-burst" style="--d:70ms;" aria-hidden="true"></div>\n          </div>\n          <div class="top-track-list">${rows}</div>\n        `,\n      };\n    }\n\n    // 08: Spotify Wrapped Tilted Sticker Collage (Slap-Drop!)\n    if (s.type === "twists") {\n      const tilts = ["-1.5deg", "1.3deg", "-0.9deg"];\n      const delays = [90, 175, 250];\n      const cardsHtml = (d.cards || []).map((c, i) => `\n        <div class="twist-sticker an-sticker" style="--tilt:${tilts[i] || "0deg"};--d:${delays[i] || 220}ms;">\n          <div class="twist-metric-box">\n            <div class="twist-num" style="color:${esc(c.color)};">${esc(c.metric)}</div>\n            <div class="twist-unit">${esc(c.unit)}</div>\n          </div>\n          <div class="twist-body">\n            <span class="twist-badge" style="color:${esc(c.color)};">${esc(c.badge)}</span>\n            <div class="twist-headline">${esc(c.headline)}</div>\n            <div class="twist-sub">${esc(c.sub)}</div>\n          </div>\n        </div>\n      `).join("");\n\n      return {\n        alignLeft: false,\n        html: `\n          <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n          <div class="an-burst" style="--d:20ms;">\n            <h2 class="hero-stat compact underline-sweep">${esc(s.title)}</h2>\n          </div>\n          <p class="punchline an-fade" style="--d:70ms;">每一条向上的曲线背后，都藏着让人起鸡皮疙瘩的反杀瞬间。</p>\n          <div class="twist-collage">${cardsHtml}</div>\n        `,\n      };\n    }\n\n    // 09: Gold vs Rose Duel Clash + Bubbly Lucky Chips\n    if (s.type === "perfect_vs_close") {\n      const hasFull = d.full_count > 0;\n      const hasNear = d.near_count > 0;\n      let bodyHtml = "";\n      if (hasFull || hasNear) {\n        const leftRows = (d.full_items || []).map((it) => `\n          <div class="mini-row"><span>${esc(it.subject)} ${esc(it.full)}/${esc(it.full)}</span><strong>×${it.count}</strong></div>\n        `).join("") || `<div class="mini-row"><span>暂未解锁满分</span><strong>蓄力中</strong></div>`;\n\n        const rightRows = (d.near_items || []).map((it) => `\n          <div class="mini-row"><span>${esc(it.subject)} ${esc(it.score)}/${esc(it.full)}</span><strong>差${esc(it.diff)}分${it.count > 1 ? ` ×${it.count}` : ""}</strong></div>\n        `).join("") || `<div class="mini-row"><span>稳稳落地</span><strong>少留遗憾</strong></div>`;\n\n        bodyHtml = `\n          <div class="dual-grid">\n            <div class="dual-col gold an-from-left" style="--d:90ms;">\n              <div class="dual-head"><span class="dual-title">✦ 满分殿堂</span><span class="dual-big" style="color:#FCD34D;">${d.full_count}</span></div>\n              <div class="mini-list">${leftRows}</div>\n            </div>\n            <div class="dual-col rose an-from-right" style="--d:110ms;">\n              <div class="dual-head"><span class="dual-title">⚡ 差 1–2 分擦肩</span><span class="dual-big" style="color:#FDA4AF;">${d.near_count}</span></div>\n              <div class="mini-list">${rightRows}</div>\n            </div>\n          </div>\n        `;\n      } else {\n        const peakRows = (d.top_peaks || []).map((p) => `\n          <div class="mini-row"><span>${esc(p.subject)} 最高分</span><strong>${esc(p.score)}/${esc(p.full)}（${p.rate}%）</strong></div>\n        `).join("");\n        bodyHtml = `<div class="glass-card an-from-bottom" style="--d:100ms;"><div class="mini-list">${peakRows}</div></div>`;\n      }\n\n      const ticker = (d.lucky_bits || []).length\n        ? `<div class="lucky-ticker">${d.lucky_bits.map((b, i) => `<span class="lucky-chip an-chip-pop" style="--d:${210 + i * 65}ms;">${i === 0 ? "🎲 " : ""}${esc(b)}</span>`).join("")}</div>`\n        : "";\n\n      const headHero = (hasFull && hasNear)\n        ? `<div class="versus-head an-burst" style="--d:20ms;">\n             <span class="hero-stat compact" style="background:linear-gradient(180deg,#FEF08A,#F59E0B);-webkit-background-clip:text;background-clip:text;">${d.full_count}<span class="hero-unit"> 满分</span></span>\n             <span class="versus-x">×</span>\n             <span class="hero-stat compact" style="background:linear-gradient(180deg,#FFE4E6,#FB7185);-webkit-background-clip:text;background-clip:text;">${d.near_count}<span class="hero-unit"> 擦肩</span></span>\n           </div>`\n        : `<h2 class="hero-stat compact an-burst" style="--d:20ms;"><span class="count-up" data-val="${s.hero_num}" data-dec="0">${fmtNum(s.hero_num, 0)}</span><span class="hero-unit">${esc(s.hero_unit)}</span></h2>`;\n\n      return {\n        alignLeft: false,\n        html: `\n          <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n          ${headHero}\n          <p class="punchline an-fade" style="--d:70ms;">${esc(s.punchline)}</p>\n          ${bodyHtml}\n          ${ticker}\n        `,\n      };\n    }\n\n    // 10: Arcade Level-Up Charging Tracks + Boss Tag\n    if (s.type === "kp_breakthrough") {\n      if (d.mode === "kp") {\n        const rows = (d.conquered || []).map((k, i) => `\n          <div class="kp-row">\n            <div class="kp-row-top">\n              <span class="kp-name">${esc(k.subject)} · ${esc(k.kp)}</span>\n              <span class="kp-delta">${k.early}% → ${k.late}% (+${k.delta}%)</span>\n            </div>\n            <div class="kp-rail">\n              <div class="kp-late-fill" style="width:${Math.min(100, k.late)}%;--bd:${170 + i * 80}ms;"></div>\n              <div class="kp-early-mark" style="width:${Math.min(100, k.early)}%;"></div>\n            </div>\n          </div>\n        `).join("");\n        const boss = d.nemesis\n          ? `<div class="boss-pill an-chip-pop" style="--d:260ms;">👾 头号老对手：${esc(d.nemesis.subject)} · ${esc(d.nemesis.kp)}（均掌握 ${d.nemesis.avg_mastery}%）</div>`\n          : "";\n        return {\n          alignLeft: false,\n          html: `\n            <div class="split-banner" style="align-items:center;">\n              <div class="an-curtain" style="--d:20ms;flex-shrink:0;">\n                <h2 class="hero-stat">+<span class="count-up" data-val="${s.hero_num}" data-dec="${s.hero_decimals || 0}">${fmtNum(s.hero_num, s.hero_decimals || 0)}</span><span class="hero-unit">%</span></h2>\n              </div>\n              <div class="an-from-right" style="--d:40ms;">\n                <div class="eyebrow" style="margin-bottom:8px;">${esc(s.eyebrow)}</div>\n                <p class="punchline">${esc(s.punchline)}</p>\n              </div>\n            </div>\n            <div class="glass-card an-from-bottom" style="--d:100ms;"><div class="kp-list">${rows}</div></div>\n            ${boss}\n          `,\n        };\n      } else {\n        const rows = (d.subjects || []).map((sb, i) => `\n          <div class="kp-row">\n            <div class="kp-row-top">\n              <span class="kp-name">${esc(sb.short)}（${sb.count} 份完整卷）</span>\n              <span class="kp-delta" style="color:${esc(sb.color)};">${sb.avg_rate}%</span>\n            </div>\n            <div class="kp-rail"><div class="kp-late-fill" style="width:${Math.min(100, sb.avg_rate)}%;background:${esc(sb.color)};--bd:${160 + i * 60}ms;"></div></div>\n          </div>\n        `).join("");\n        return {\n          alignLeft: false,\n          html: `\n            <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n            <h2 class="hero-stat an-burst" style="--d:30ms;"><span class="count-up" data-val="${s.hero_num}" data-dec="1">${fmtNum(s.hero_num, 1)}</span><span class="hero-unit">%</span></h2>\n            <p class="punchline an-fade" style="--d:70ms;">${esc(s.punchline)}</p>\n            <div class="glass-card an-from-bottom" style="--d:100ms;"><div class="kp-list">${rows}</div></div>\n          `,\n        };\n      }\n    }\n\n    // 11: NEW Universal Giant Extreme Records Bento Triptych (No uniform-only hero!)\n    if (s.type === "extreme_records") {\n      const dots = (d.window_30d_dots || []).map((cnt, i) => {\n        const cls = cnt >= 2 ? "lvl2" : (cnt === 1 ? "lvl1" : "");\n        return `<span class="p-dot ${cls}" style="--dd:${130 + i * 24}ms;" title="第 ${i + 1} 天：${cnt} 场"></span>`;\n      }).join("");\n\n      const exNote = (d.busiest_day_examples || []).length\n        ? `（如 ${d.busiest_day_examples.join("、")}）`\n        : "";\n      const dayTitle = d.busiest_day_max >= 2\n        ? `1 天 ${d.busiest_day_max} 场`\n        : `${d.busiest_month_count} 场 / 月`;\n      const dayDesc = d.busiest_day_max >= 2\n        ? `单日极限连考 · 共出现 ${d.busiest_day_times} 次${exNote}`\n        : `最高强度单月 ${d.busiest_month}`;\n\n      const eggPill = d.bonus_egg\n        ? `<div class="bonus-egg-pill an-chip-pop" style="--d:260ms;">🎁 隐藏校园彩蛋：${esc(d.bonus_egg.name)}（${esc(d.bonus_egg.score)}/${esc(d.bonus_egg.full)} · ${esc(d.bonus_egg.badge)}）</div>`\n        : "";\n\n      return {\n        alignLeft: false,\n        html: `\n          <div class="eyebrow an-fade" style="--d:0ms;">${esc(s.eyebrow)}</div>\n          <div class="extreme-grid">\n            <div class="extreme-hero-tile an-from-top" style="--d:35ms;">\n              <div class="extreme-hero-top">\n                <div>\n                  <div class="extreme-kicker">🔥 魔鬼 30 天高能冲刺 · ${esc(d.best_30d_year)}（${esc(d.best_30d_span)}）</div>\n                  <div style="font-size:13.5px;color:var(--text-2);margin-top:4px;">30 天脉冲点阵（亮紫 = 当日有考，亮青 = 一日多考）</div>\n                </div>\n                <div class="extreme-big-num"><span class="count-up" data-val="${d.best_30d_cnt}" data-dec="0">${d.best_30d_cnt}</span><span class="hero-unit"> 场</span></div>\n              </div>\n              ${dots ? `<div class="pulse-30-strip" aria-hidden="true">${dots}</div>` : ""}\n            </div>\n            <div class="extreme-sub-tile sprint an-from-left" style="--d:120ms;">\n              <span class="extreme-kicker" style="color:#FBCFE8;">⚡ 单日最高密度</span>\n              <div class="extreme-sub-val">${esc(dayTitle)}</div>\n              <div class="extreme-sub-desc">${esc(dayDesc)}</div>\n            </div>\n            <div class="extreme-sub-tile rest an-from-right" style="--d:140ms;">\n              <span class="extreme-kicker" style="color:#99F6E4;">🌿 最长惬意休整</span>\n              <div class="extreme-sub-val">${d.longest_gap_days} 天</div>\n              <div class="extreme-sub-desc">连续两次考试间的最长假期喘息，张弛有度</div>\n            </div>\n          </div>\n          ${eggPill}\n        `,\n      };\n    }\n\n    // 12: 3D Interactive Holographic Collectible Finale Card\n    const p = d.persona || {};\n    const statsHtml = (d.stats || []).map((st) => `\n      <div class="finale-cell">\n        <div class="fc-lbl">${esc(st.label)}</div>\n        <div class="fc-val">${esc(st.val)}</div>\n      </div>\n    `).join("");\n    const tagsHtml = (p.tags || []).map((t) => `<span class="mini-tag">✦ ${esc(t)}</span>`).join("");\n\n    const sparks = [\n      { x: "8%", y: "18%", sz: "7px", col: "#FA243C", dur: "4.6s", del: "0s" },\n      { x: "90%", y: "16%", sz: "8px", col: "#38BDF8", dur: "5.2s", del: "0.4s" },\n      { x: "14%", y: "78%", sz: "6px", col: "#FBBF24", dur: "4.8s", del: "0.9s" },\n      { x: "88%", y: "74%", sz: "7px", col: "#A78BFA", dur: "5.5s", del: "0.2s" },\n      { x: "50%", y: "8%", sz: "5px", col: "#FFFFFF", dur: "4.2s", del: "0.7s" },\n      { x: "78%", y: "42%", sz: "6px", col: "#2DD4BF", dur: "5.0s", del: "1.1s" },\n      { x: "18%", y: "46%", sz: "5px", col: "#FF4DC3", dur: "4.4s", del: "0.5s" },\n    ].map((sp) => `<span class="spark-pt" style="--x:${sp.x};--y:${sp.y};--sz:${sp.sz};--col:${sp.col};--dur:${sp.dur};--del:${sp.del};"></span>`).join("");\n\n    return {\n      alignLeft: false,\n      html: `\n        <div class="finale-confetti" aria-hidden="true">${sparks}</div>\n        <div class="eyebrow an-fade" style="--d:0ms;position:relative;z-index:2;">${esc(s.eyebrow)}</div>\n        <div class="finale-card an-flip3d" id="holoCard" style="--d:40ms;">\n          <div class="finale-sheen" aria-hidden="true"></div>\n          <div style="position:relative;z-index:1;">\n            <h2 class="hero-stat compact shimmer" style="margin-bottom:6px;">${esc(p.title || s.title)}</h2>\n            <p class="punchline" style="margin:0 auto;font-size:13.5px;">${esc(p.subtitle || s.punchline)}</p>\n          </div>\n          <div class="finale-grid" style="position:relative;z-index:1;">${statsHtml}</div>\n          <div class="tag-row" style="position:relative;z-index:1;">${tagsHtml}</div>\n        </div>\n        <div class="finale-actions an-from-bottom" style="--d:180ms;">\n          <button type="button" class="btn-primary" data-action="save-finale">↓ 保存 9:16 收官卡</button>\n          <button type="button" class="btn-secondary" data-action="open-wall">⊞ 全景卡片墙</button>\n          <button type="button" class="btn-secondary" data-action="replay">↺ 重播</button>\n        </div>\n      `,\n    };\n  }\n\n  // ===== Bind 3D Interactive Holographic Tilt on Slide 12 Card =====\n  function bindHoloTilt(card) {\n    if (!card || REDUCED_MOTION) return;\n    card.addEventListener("pointermove", (e) => {\n      if (e.pointerType === "touch") return;\n      const r = card.getBoundingClientRect();\n      const px = (e.clientX - r.left) / r.width;\n      const py = (e.clientY - r.top) / r.height;\n      const rx = (0.5 - py) * 10;\n      const ry = (px - 0.5) * 12;\n      card.style.setProperty("--mx", `${(px * 100).toFixed(1)}%`);\n      card.style.setProperty("--my", `${(py * 100).toFixed(1)}%`);\n      card.style.transform = `perspective(1100px) rotateX(${rx.toFixed(2)}deg) rotateY(${ry.toFixed(2)}deg) scale(1.012)`;\n    });\n    card.addEventListener("pointerleave", () => {\n      card.style.transform = "";\n    });\n  }\n\n  // ===== Slide Navigation & Interruption-Safe Transitions =====\n  function goToSlide(targetIdx, dir) {\n    if (!SLIDES.length) return;\n    const clamped = Math.max(0, Math.min(SLIDES.length - 1, targetIdx));\n    const slide = SLIDES[clamped];\n    const prevLayer = stageViewport.querySelector(".slide-layer:not(.exiting)");\n\n    if (prevLayer && clamped === currentIdx && prevLayer.dataset.idx === String(clamped)) return;\n\n    currentIdx = clamped;\n    applyPalette(slide.palette);\n    updateProgressUI(autoPlaying ? 0 : 100);\n    playSlideChime(clamped);\n\n    stageViewport.querySelectorAll(".slide-layer.exiting").forEach((el) => el.remove());\n\n    if (prevLayer) {\n      prevLayer.classList.add("exiting");\n      prevLayer.classList.remove("slide-enter-next", "slide-enter-prev");\n      prevLayer.style.transform = "";\n      prevLayer.classList.add(dir >= 0 ? "slide-exit-next" : "slide-exit-prev");\n      setTimeout(() => prevLayer.remove(), 230);\n    }\n\n    const built = renderSlideContent(slide, clamped);\n    const layer = document.createElement("div");\n    layer.className = `slide-layer ${built.alignLeft ? "align-left" : ""} ${dir === 0 ? "" : (dir > 0 ? "slide-enter-next" : "slide-enter-prev")}`;\n    layer.dataset.idx = String(clamped);\n    layer.innerHTML = built.html;\n    stageViewport.appendChild(layer);\n\n    const startBtn = layer.querySelector(\'[data-action="start"]\');\n    if (startBtn) startBtn.addEventListener("click", () => goToSlide(1, 1));\n    const saveFinaleBtn = layer.querySelector(\'[data-action="save-finale"]\');\n    if (saveFinaleBtn) saveFinaleBtn.addEventListener("click", () => openShareModal(SLIDES.length - 1));\n    const openWallBtn = layer.querySelector(\'[data-action="open-wall"]\');\n    if (openWallBtn) openWallBtn.addEventListener("click", () => setWallMode(true));\n    const replayBtn = layer.querySelector(\'[data-action="replay"]\');\n    if (replayBtn) replayBtn.addEventListener("click", () => goToSlide(0, -1));\n\n    const holoCard = layer.querySelector("#holoCard");\n    if (holoCard) bindHoloTilt(holoCard);\n\n    const counterEl = layer.querySelector(".count-up");\n    if (counterEl) {\n      animateCounter(counterEl, Number(counterEl.dataset.val), Number(counterEl.dataset.dec || 0));\n    }\n\n    if (autoPlaying) autoStartTs = performance.now();\n  }\n\n  // ===== Autoplay Controller =====\n  function startAuto() {\n    if (isWallMode) setWallMode(false);\n    if (currentIdx === SLIDES.length - 1) goToSlide(0, -1);\n    autoPlaying = true;\n    document.body.classList.add("auto-playing");\n    autoStartTs = performance.now();\n    btnAuto.classList.add("active");\n    autoIcon.textContent = "⏸";\n    autoLabel.textContent = "暂停";\n    tickAuto();\n  }\n\n  function stopAuto() {\n    if (!autoPlaying) return;\n    autoPlaying = false;\n    document.body.classList.remove("auto-playing");\n    if (autoRaf) cancelAnimationFrame(autoRaf);\n    autoRaf = 0;\n    btnAuto.classList.remove("active");\n    autoIcon.textContent = "▶";\n    autoLabel.textContent = "自动";\n    updateProgressUI(100);\n  }\n\n  function tickAuto() {\n    if (!autoPlaying) return;\n    const elapsed = performance.now() - autoStartTs;\n    const pct = Math.min(100, (elapsed / AUTO_MS) * 100);\n    updateProgressUI(pct);\n    if (elapsed >= AUTO_MS) {\n      if (currentIdx < SLIDES.length - 1) {\n        goToSlide(currentIdx + 1, 1);\n      } else {\n        stopAuto();\n        return;\n      }\n    }\n    autoRaf = requestAnimationFrame(tickAuto);\n  }\n\n  // ===== Overview Bento Wall Mode =====\n  function buildWall() {\n    bentoGrid.innerHTML = SLIDES.map((s, i) => `\n      <article class="bento-card" data-idx="${i}" style="--card-c1:${esc(s.palette.c1)};--card-c2:${esc(s.palette.c2)};">\n        <div class="bento-top">\n          <span class="bento-idx">${pad2(i + 1)} · ${esc(s.wall_title || s.title)}</span>\n          <button type="button" class="bento-save" data-save-idx="${i}" title="保存此卡片 9:16 分享图" aria-label="保存分享图">↓</button>\n        </div>\n        <div>\n          <div class="bento-stat">${esc(s.wall_stat || "")}</div>\n          <div class="bento-desc">${esc(s.wall_sub || "")}</div>\n        </div>\n      </article>\n    `).join("");\n\n    bentoGrid.querySelectorAll(".bento-card").forEach((card) => {\n      card.addEventListener("click", (e) => {\n        const saveBtn = e.target.closest(".bento-save");\n        if (saveBtn) {\n          e.stopPropagation();\n          openShareModal(Number(saveBtn.dataset.saveIdx));\n          return;\n        }\n        const idx = Number(card.dataset.idx);\n        setWallMode(false);\n        goToSlide(idx, 0);\n      });\n    });\n  }\n\n  function setWallMode(on) {\n    isWallMode = on;\n    if (on) stopAuto();\n    document.body.classList.toggle("mode-wall", on);\n    btnWall.classList.toggle("active", on);\n    wallBtnLabel.textContent = on ? "返回故事" : "卡片墙";\n    if (on) {\n      window.scrollTo({ top: 0, behavior: "auto" });\n      if (soundOn) { ensureAudio(); playTone(659.25, 0.18, 0.04, 0); }\n    }\n  }\n\n  // ===== Apple 1:1 Pointer Drag + Momentum Projection + Rubber-Banding =====\n  function rubberband(overshoot, dim, c) {\n    return (overshoot * dim * c) / (dim + c * Math.abs(overshoot));\n  }\n  function projectVelocity(vPxPerSec, decel) {\n    const d = decel || 0.992;\n    return (vPxPerSec / 1000) * d / (1 - d);\n  }\n\n  let drag = null;\n  const storyShell = document.getElementById("storyShell");\n\n  storyShell.addEventListener("pointerdown", (e) => {\n    if (isWallMode || e.button > 0) return;\n    if (e.target.closest("button, a, .modal-scrim")) return;\n    const layer = stageViewport.querySelector(".slide-layer:not(.exiting)");\n    if (!layer) return;\n    drag = {\n      id: e.pointerId,\n      startX: e.clientX,\n      startY: e.clientY,\n      locked: false,\n      aborted: false,\n      samples: [{ x: e.clientX, t: performance.now() }],\n      layer,\n    };\n  });\n\n  storyShell.addEventListener("pointermove", (e) => {\n    if (!drag || e.pointerId !== drag.id || drag.aborted) return;\n    const dx = e.clientX - drag.startX;\n    const dy = e.clientY - drag.startY;\n    if (!drag.locked) {\n      if (Math.hypot(dx, dy) < 10) return;\n      if (Math.abs(dy) > Math.abs(dx) * 1.15) { drag.aborted = true; return; }\n      drag.locked = true;\n      stopAuto();\n      try { storyShell.setPointerCapture(e.pointerId); } catch (_) {}\n      drag.layer.style.transition = "none";\n    }\n    const now = performance.now();\n    drag.samples.push({ x: e.clientX, t: now });\n    if (drag.samples.length > 6) drag.samples.shift();\n\n    let offset = dx;\n    if ((currentIdx === 0 && dx > 0) || (currentIdx === SLIDES.length - 1 && dx < 0)) {\n      offset = Math.sign(dx) * rubberband(Math.abs(dx), window.innerWidth * 0.7, 0.55);\n    }\n    const rot = Math.max(-5, Math.min(5, offset * 0.012));\n    drag.layer.style.transform = `translate3d(${offset.toFixed(1)}px, 0, 0) rotate(${rot.toFixed(2)}deg)`;\n  });\n\n  function endDrag(e) {\n    if (!drag || e.pointerId !== drag.id) return;\n    const state = drag;\n    drag = null;\n    if (!state.locked) return;\n\n    const dx = e.clientX - state.startX;\n    const first = state.samples[0];\n    const last = state.samples[state.samples.length - 1];\n    const dt = Math.max(16, last.t - first.t);\n    const vx = ((last.x - first.x) / dt) * 1000;\n    const projected = dx + projectVelocity(vx, 0.992);\n    const thresh = Math.min(140, window.innerWidth * 0.22);\n\n    if (projected < -thresh && currentIdx < SLIDES.length - 1) {\n      goToSlide(currentIdx + 1, 1);\n    } else if (projected > thresh && currentIdx > 0) {\n      goToSlide(currentIdx - 1, -1);\n    } else {\n      state.layer.style.transition = "transform 340ms cubic-bezier(0.22, 1, 0.36, 1)";\n      state.layer.style.transform = "translate3d(0, 0, 0)";\n      setTimeout(() => { if (state.layer) state.layer.style.transition = ""; }, 360);\n    }\n  }\n\n  storyShell.addEventListener("pointerup", endDrag);\n  storyShell.addEventListener("pointercancel", endDrag);\n\n  // ===== Controls, Keyboard & Wheel =====\n  btnPrev.addEventListener("click", () => { stopAuto(); goToSlide(currentIdx - 1, -1); });\n  btnNext.addEventListener("click", () => { stopAuto(); goToSlide(currentIdx + 1, 1); });\n  document.getElementById("tapPrev").addEventListener("click", () => { stopAuto(); goToSlide(currentIdx - 1, -1); });\n  document.getElementById("tapNext").addEventListener("click", () => { stopAuto(); goToSlide(currentIdx + 1, 1); });\n\n  btnAuto.addEventListener("click", () => { if (autoPlaying) stopAuto(); else startAuto(); });\n  btnSound.addEventListener("click", () => {\n    soundOn = !soundOn;\n    btnSound.textContent = soundOn ? "🔊" : "🔇";\n    btnSound.classList.toggle("active", soundOn);\n    if (soundOn) { ensureAudio(); playTone(659.25, 0.22, 0.05, 0); playTone(880.0, 0.28, 0.045, 0.08); }\n  });\n\n  btnWall.addEventListener("click", () => setWallMode(!isWallMode));\n  document.getElementById("btnBackStory").addEventListener("click", () => setWallMode(false));\n  document.getElementById("btnWallSaveFinale").addEventListener("click", () => openShareModal(SLIDES.length - 1));\n  btnShare.addEventListener("click", () => openShareModal(currentIdx));\n\n  document.addEventListener("keydown", (e) => {\n    if (shareModal.classList.contains("open")) { if (e.key === "Escape") closeShareModal(); return; }\n    if (isWallMode) { if (e.key === "Escape") setWallMode(false); return; }\n    if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") { e.preventDefault(); stopAuto(); goToSlide(currentIdx + 1, 1); }\n    else if (e.key === "ArrowLeft" || e.key === "PageUp") { e.preventDefault(); stopAuto(); goToSlide(currentIdx - 1, -1); }\n    else if (e.key === "Home") { stopAuto(); goToSlide(0, -1); }\n    else if (e.key === "End") { stopAuto(); goToSlide(SLIDES.length - 1, 1); }\n  });\n\n  window.addEventListener("wheel", (e) => {\n    if (isWallMode || shareModal.classList.contains("open")) return;\n    const now = performance.now();\n    if (now < wheelLockUntil) return;\n    const delta = Math.abs(e.deltaY) >= Math.abs(e.deltaX) ? e.deltaY : e.deltaX;\n    if (Math.abs(delta) < 28) return;\n    wheelLockUntil = now + 420;\n    stopAuto();\n    if (delta > 0 && currentIdx < SLIDES.length - 1) goToSlide(currentIdx + 1, 1);\n    else if (delta < 0 && currentIdx > 0) goToSlide(currentIdx - 1, -1);\n  }, { passive: true });\n\n  // ===== Offline 1080×1920 Canvas 2D Share Card Exporter =====\n  function roundRectPath(ctx, x, y, w, h, r) {\n    const rad = Math.min(r, w / 2, h / 2);\n    ctx.beginPath();\n    ctx.moveTo(x + rad, y);\n    ctx.arcTo(x + w, y, x + w, y + h, rad);\n    ctx.arcTo(x + w, y + h, x, y + h, rad);\n    ctx.arcTo(x, y + h, x, y, rad);\n    ctx.arcTo(x, y, x + w, y, rad);\n    ctx.closePath();\n  }\n\n  function drawWrappedText(ctx, text, cx, y, maxW, lineH, maxLines) {\n    const chars = Array.from(String(text || ""));\n    const lines = [];\n    let cur = "";\n    for (const ch of chars) {\n      const test = cur + ch;\n      if (ctx.measureText(test).width > maxW && cur) {\n        lines.push(cur);\n        cur = ch;\n        if (maxLines && lines.length >= maxLines) break;\n      } else {\n        cur = test;\n      }\n    }\n    if (cur && (!maxLines || lines.length < maxLines)) lines.push(cur);\n    lines.forEach((ln, i) => ctx.fillText(ln, cx, y + i * lineH));\n    return y + lines.length * lineH;\n  }\n\n  function renderSlideToCanvas(idx) {\n    const s = SLIDES[idx] || SLIDES[0];\n    const d = s.data || {};\n    const pal = s.palette || { c1: "#FA243C", c2: "#FF4DC3", c3: "#591962", accent: "#FF4D79" };\n    const W = 1080, H = 1920;\n    const cv = document.createElement("canvas");\n    cv.width = W;\n    cv.height = H;\n    const ctx = cv.getContext("2d");\n    const font = \'"SF Pro Display","PingFang SC","Microsoft YaHei UI","Microsoft YaHei",sans-serif\';\n\n    ctx.fillStyle = "#06060A";\n    ctx.fillRect(0, 0, W, H);\n\n    const drawOrb = (x, y, r, col, alpha) => {\n      const g = ctx.createRadialGradient(x, y, 0, x, y, r);\n      g.addColorStop(0, col);\n      g.addColorStop(1, "rgba(6,6,10,0)");\n      ctx.save();\n      ctx.globalAlpha = alpha;\n      ctx.fillStyle = g;\n      ctx.fillRect(0, 0, W, H);\n      ctx.restore();\n    };\n    drawOrb(220, 340, 760, pal.c1, 0.72);\n    drawOrb(900, 1540, 780, pal.c2, 0.66);\n    drawOrb(560, 960, 680, pal.c3, 0.85);\n\n    const vig = ctx.createLinearGradient(0, 0, 0, H);\n    vig.addColorStop(0, "rgba(6,6,10,0.42)");\n    vig.addColorStop(0.5, "rgba(6,6,10,0.14)");\n    vig.addColorStop(1, "rgba(6,6,10,0.68)");\n    ctx.fillStyle = vig;\n    ctx.fillRect(0, 0, W, H);\n\n    ctx.save();\n    ctx.strokeStyle = "rgba(255,255,255,0.08)";\n    ctx.lineWidth = 2;\n    ctx.beginPath();\n    ctx.arc(540, 560, 390, 0, Math.PI * 2);\n    ctx.stroke();\n    ctx.restore();\n\n    ctx.textAlign = "left";\n    ctx.fillStyle = "rgba(255,255,255,0.88)";\n    ctx.font = `800 30px ${font}`;\n    ctx.fillText(`●  ZHIXUE REPLAY · ${META.year_span_text || ""}`, 76, 118);\n\n    ctx.textAlign = "right";\n    ctx.fillStyle = "rgba(255,255,255,0.58)";\n    ctx.font = `700 28px ${font}`;\n    ctx.fillText(`${pad2(idx + 1)} / ${pad2(SLIDES.length)}`, W - 76, 118);\n\n    ctx.textAlign = "center";\n    ctx.font = `800 25px ${font}`;\n    const eyText = String(s.eyebrow || "").toUpperCase();\n    const eyW = Math.min(900, ctx.measureText(eyText).width + 64);\n    roundRectPath(ctx, (W - eyW) / 2, 204, eyW, 56, 28);\n    ctx.fillStyle = "rgba(255,255,255,0.12)";\n    ctx.fill();\n    ctx.strokeStyle = "rgba(255,255,255,0.24)";\n    ctx.lineWidth = 2;\n    ctx.stroke();\n    ctx.fillStyle = "rgba(255,255,255,0.92)";\n    ctx.fillText(eyText, W / 2, 242);\n\n    const heroDisplay = s.hero_num != null\n      ? `${s.type === "kp_breakthrough" && d.mode === "kp" ? "+" : ""}${fmtNum(s.hero_num, s.hero_decimals || 0)}${s.hero_unit || ""}`\n      : (s.hero_text || s.title || "");\n\n    const topKicker = s.type === "finale"\n      ? "你的年度学习人格"\n      : (s.title === heroDisplay ? (s.wall_title || "") : (s.title || ""));\n\n    ctx.fillStyle = "rgba(255,255,255,0.94)";\n    ctx.font = `800 46px ${font}`;\n    ctx.fillText(topKicker, W / 2, 360);\n\n    const heroSize = heroDisplay.length > 9 ? 104 : (heroDisplay.length > 6 ? 132 : 162);\n    ctx.font = `900 ${heroSize}px ${font}`;\n    ctx.fillStyle = "#FFFFFF";\n    ctx.fillText(heroDisplay, W / 2, 540);\n\n    ctx.font = `600 34px ${font}`;\n    ctx.fillStyle = "rgba(255,255,255,0.82)";\n    drawWrappedText(ctx, s.punchline || "", W / 2, 628, 880, 50, 3);\n\n    const bx = 76, by = 785, bw = W - 152, bh = 885;\n    roundRectPath(ctx, bx, by, bw, bh, 46);\n    ctx.fillStyle = "rgba(18, 18, 28, 0.56)";\n    ctx.fill();\n    ctx.strokeStyle = "rgba(255,255,255,0.22)";\n    ctx.lineWidth = 2.5;\n    ctx.stroke();\n\n    const drawGlassStatRow = (items, ry, rh) => {\n      const gap = 22;\n      const cw = (bw - 96 - gap * (items.length - 1)) / items.length;\n      items.forEach((it, i) => {\n        const cx = bx + 48 + i * (cw + gap);\n        roundRectPath(ctx, cx, ry, cw, rh, 26);\n        ctx.fillStyle = "rgba(255,255,255,0.08)";\n        ctx.fill();\n        ctx.strokeStyle = "rgba(255,255,255,0.14)";\n        ctx.lineWidth = 2;\n        ctx.stroke();\n        ctx.textAlign = "center";\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `900 44px ${font}`;\n        ctx.fillText(it.val, cx + cw / 2, ry + rh * 0.48);\n        ctx.fillStyle = "rgba(255,255,255,0.62)";\n        ctx.font = `700 24px ${font}`;\n        ctx.fillText(it.lbl, cx + cw / 2, ry + rh * 0.80);\n      });\n    };\n\n    if (s.type === "cover") {\n      const idText = [d.school, d.cohort, d.combo].filter(Boolean).join(" · ") || d.student_name || "";\n      ctx.textAlign = "center";\n      ctx.fillStyle = pal.accent;\n      ctx.font = `800 38px ${font}`;\n      ctx.fillText(d.date_range || "", W / 2, by + 160);\n      ctx.fillStyle = "#FFFFFF";\n      ctx.font = `800 46px ${font}`;\n      ctx.fillText(idText, W / 2, by + 260);\n      drawGlassStatRow([\n        { val: `${s.hero_num} 天`, lbl: "跨越时光" },\n        { val: `${d.exam_count} 场`, lbl: "有效考试" },\n      ], by + 420, 210);\n      ctx.fillStyle = "rgba(255,255,255,0.68)";\n      ctx.font = `600 30px ${font}`;\n      ctx.fillText("每一份答卷，都是认真走过的青春回声", W / 2, by + 760);\n    } else if (s.type === "total_impact") {\n      ctx.textAlign = "left";\n      ctx.fillStyle = "rgba(255,255,255,0.84)";\n      ctx.font = `700 32px ${font}`;\n      ctx.fillText(`全周期累计得分率  ${d.overall_rate}%`, bx + 56, by + 145);\n      roundRectPath(ctx, bx + 56, by + 185, bw - 112, 34, 17);\n      ctx.fillStyle = "rgba(255,255,255,0.12)";\n      ctx.fill();\n      const fw = ((bw - 112) * Math.min(100, d.overall_rate)) / 100;\n      const bg = ctx.createLinearGradient(bx + 56, 0, bx + 56 + fw, 0);\n      bg.addColorStop(0, "#FF512F");\n      bg.addColorStop(1, "#FFE066");\n      roundRectPath(ctx, bx + 56, by + 185, fw, 34, 17);\n      ctx.fillStyle = bg;\n      ctx.fill();\n\n      drawGlassStatRow([\n        { val: `${d.exam_count}`, lbl: "有效考试场次" },\n        { val: `${d.paper_count}`, lbl: "累计答卷数" },\n        { val: `${d.major_count}`, lbl: "大型联考" },\n      ], by + 320, 210);\n\n      roundRectPath(ctx, bx + 56, by + 610, bw - 112, 160, 28);\n      ctx.fillStyle = "rgba(255,159,10,0.16)";\n      ctx.fill();\n      ctx.textAlign = "center";\n      ctx.fillStyle = "#FFF3D1";\n      ctx.font = `800 38px ${font}`;\n      ctx.fillText(`≈ 攒下 ${d.equiv_750} 场 750 分满分大考`, W / 2, by + 706);\n    } else if (s.type === "rhythm") {\n      const bars = d.bars || [];\n      const maxC = Math.max(1, ...bars.map((b) => b.count));\n      const baseY = by + 480, maxH = 320, step = (bw - 120) / 7;\n      bars.forEach((b, i) => {\n        const cx = bx + 60 + step * i + step / 2;\n        const barW = 68;\n        const h = Math.max(24, (b.count / maxC) * maxH);\n        roundRectPath(ctx, cx - barW / 2, baseY - h, barW, h, 18);\n        if (b.is_peak) {\n          const g = ctx.createLinearGradient(0, baseY - h, 0, baseY);\n          g.addColorStop(0, "#FFFFFF");\n          g.addColorStop(0.5, "#38E8FF");\n          g.addColorStop(1, "#2563EB");\n          ctx.fillStyle = g;\n        } else {\n          ctx.fillStyle = "rgba(255,255,255,0.20)";\n        }\n        ctx.fill();\n        ctx.textAlign = "center";\n        ctx.fillStyle = b.is_peak ? "#FFFFFF" : "rgba(255,255,255,0.58)";\n        ctx.font = `800 28px ${font}`;\n        ctx.fillText(String(b.count), cx, baseY - h - 18);\n        ctx.fillText(b.short, cx, baseY + 46);\n      });\n      drawGlassStatRow([\n        { val: `${d.avg_gap_days} 天`, lbl: "平均间隔" },\n        { val: `${d.week_streak} 周`, lbl: "连续不断档" },\n        { val: `${d.busiest_month_count} 场`, lbl: `峰值 ${d.busiest_month}` },\n      ], by + 600, 200);\n    } else if (s.type === "year_card") {\n      ctx.textAlign = "center";\n      ctx.fillStyle = pal.accent;\n      ctx.font = `800 32px ${font}`;\n      drawWrappedText(ctx, d.rank_badge || "", W / 2, by + 100, bw - 100, 44, 2);\n\n      const pts = d.chart_points || [];\n      if (pts.length >= 2) {\n        const vals = pts.map((p) => Number(p.val));\n        const mn = Math.min(...vals), mx = Math.max(...vals), sp = Math.max(mx - mn, 1);\n        const isRank = d.chart_mode === "true_rank";\n        const gx0 = bx + 90, gx1 = bx + bw - 90, gy0 = by + 230, gy1 = by + 480;\n        ctx.beginPath();\n        const cs = pts.map((p, i) => {\n          const x = gx0 + (i / (pts.length - 1)) * (gx1 - gx0);\n          const norm = isRank ? (mx - p.val) / sp : (p.val - mn) / sp;\n          const y = gy1 - norm * (gy1 - gy0);\n          return { x, y, p };\n        });\n        cs.forEach((c, i) => i === 0 ? ctx.moveTo(c.x, c.y) : ctx.lineTo(c.x, c.y));\n        ctx.strokeStyle = pal.accent;\n        ctx.lineWidth = 7;\n        ctx.lineJoin = "round";\n        ctx.lineCap = "round";\n        ctx.stroke();\n\n        const bestI = isRank ? vals.indexOf(mn) : vals.indexOf(mx);\n        cs.forEach((c, i) => {\n          const key = i === 0 || i === cs.length - 1 || i === bestI;\n          ctx.beginPath();\n          ctx.arc(c.x, c.y, i === bestI ? 14 : 9, 0, Math.PI * 2);\n          ctx.fillStyle = i === bestI ? "#FFFFFF" : pal.accent;\n          ctx.fill();\n          if (key) {\n            ctx.textAlign = "center";\n            ctx.fillStyle = "#FFFFFF";\n            ctx.font = `800 28px ${font}`;\n            ctx.fillText(isRank ? `#${c.p.rank}` : `${c.p.val}%`, c.x, c.y - 24);\n          }\n        });\n      }\n\n      drawGlassStatRow([\n        { val: `${d.exam_count} 场`, lbl: "学年实战" },\n        { val: d.avg_major_rate != null ? `${d.avg_major_rate}%` : `${d.major_count} 场`, lbl: "大考均分率" },\n        { val: `${d.full_score_count} 次`, lbl: "满分高光" },\n      ], by + 585, 210);\n    } else if (s.type === "top_subjects") {\n      (d.top3 || []).forEach((t, i) => {\n        const ry = by + 76 + i * 246;\n        roundRectPath(ctx, bx + 48, ry, bw - 96, 212, 32);\n        ctx.fillStyle = i === 0 ? "rgba(255,255,255,0.14)" : "rgba(255,255,255,0.08)";\n        ctx.fill();\n        roundRectPath(ctx, bx + 80, ry + 46, 118, 118, 28);\n        ctx.fillStyle = t.color;\n        ctx.fill();\n        ctx.textAlign = "center";\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `900 48px ${font}`;\n        ctx.fillText(`#${t.rank}`, bx + 139, ry + 122);\n\n        ctx.textAlign = "left";\n        ctx.font = `900 44px ${font}`;\n        ctx.fillText(t.subject, bx + 228, ry + 92);\n        ctx.fillStyle = "rgba(255,255,255,0.66)";\n        ctx.font = `600 26px ${font}`;\n        ctx.fillText(t.meta_text, bx + 228, ry + 138);\n\n        ctx.textAlign = "right";\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `900 48px ${font}`;\n        ctx.fillText(`${t.avg_rate}%`, bx + bw - 82, ry + 94);\n\n        const barW = bw - 350;\n        roundRectPath(ctx, bx + 228, ry + 162, barW, 14, 7);\n        ctx.fillStyle = "rgba(255,255,255,0.14)";\n        ctx.fill();\n        roundRectPath(ctx, bx + 228, ry + 162, (barW * Math.min(100, t.avg_rate)) / 100, 14, 7);\n        ctx.fillStyle = t.color;\n        ctx.fill();\n      });\n    } else if (s.type === "twists") {\n      (d.cards || []).forEach((c, i) => {\n        const ry = by + 76 + i * 246;\n        roundRectPath(ctx, bx + 48, ry, bw - 96, 212, 32);\n        ctx.fillStyle = "rgba(255,255,255,0.08)";\n        ctx.fill();\n        roundRectPath(ctx, bx + 78, ry + 38, 198, 136, 24);\n        ctx.fillStyle = "rgba(0,0,0,0.34)";\n        ctx.fill();\n        ctx.textAlign = "center";\n        ctx.fillStyle = c.color;\n        ctx.font = `900 50px ${font}`;\n        ctx.fillText(c.metric, bx + 177, ry + 108);\n        ctx.fillStyle = "rgba(255,255,255,0.62)";\n        ctx.font = `700 24px ${font}`;\n        ctx.fillText(c.unit, bx + 177, ry + 148);\n\n        ctx.textAlign = "left";\n        ctx.fillStyle = c.color;\n        ctx.font = `800 24px ${font}`;\n        ctx.fillText(c.badge, bx + 306, ry + 68);\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `800 30px ${font}`;\n        drawWrappedText(ctx, c.headline, bx + 306, ry + 114, bw - 400, 42, 2);\n      });\n    } else if (s.type === "perfect_vs_close") {\n      drawGlassStatRow([\n        { val: `${d.full_count} 张`, lbl: "✦ 满分殿堂" },\n        { val: `${d.near_count} 次`, lbl: "⚡ 差 1–2 分擦肩" },\n      ], by + 64, 180);\n\n      const leftList = (d.full_items || []).slice(0, 3).map((x) => `${x.subject} ${x.full}/${x.full} ×${x.count}`);\n      const rightList = (d.near_items || []).slice(0, 3).map((x) => `${x.subject} ${x.score}/${x.full} (差${x.diff})`);\n      const colW = (bw - 120) / 2;\n      [leftList, rightList].forEach((lst, ci) => {\n        const cx = bx + 48 + ci * (colW + 24);\n        lst.forEach((line, ri) => {\n          const ry = by + 292 + ri * 102;\n          roundRectPath(ctx, cx, ry, colW, 82, 20);\n          ctx.fillStyle = "rgba(0,0,0,0.26)";\n          ctx.fill();\n          ctx.textAlign = "center";\n          ctx.fillStyle = "#FFFFFF";\n          ctx.font = `700 28px ${font}`;\n          ctx.fillText(line, cx + colW / 2, ry + 51);\n        });\n      });\n\n      const luckyText = (d.lucky_bits || []).join("   ·   ") || "独家考试数字密码";\n      roundRectPath(ctx, bx + 48, by + 648, bw - 96, 152, 28);\n      ctx.fillStyle = "rgba(255,255,255,0.10)";\n      ctx.fill();\n      ctx.textAlign = "center";\n      ctx.fillStyle = "#FEF3C7";\n      ctx.font = `800 30px ${font}`;\n      drawWrappedText(ctx, `🎲  ${luckyText}`, W / 2, by + 716, bw - 160, 44, 2);\n    } else if (s.type === "kp_breakthrough") {\n      const items = d.mode === "kp"\n        ? (d.conquered || []).map((k) => ({ title: `${k.subject} · ${k.kp}`, right: `${k.early}% → ${k.late}%`, pct: k.late, col: "#2DD4BF" }))\n        : (d.subjects || []).slice(0, 4).map((sb) => ({ title: sb.short, right: `${sb.avg_rate}%`, pct: sb.avg_rate, col: sb.color }));\n      items.slice(0, 3).forEach((it, i) => {\n        const ry = by + 84 + i * 206;\n        roundRectPath(ctx, bx + 48, ry, bw - 96, 174, 28);\n        ctx.fillStyle = "rgba(255,255,255,0.08)";\n        ctx.fill();\n        ctx.textAlign = "left";\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `800 32px ${font}`;\n        ctx.fillText(it.title.slice(0, 18), bx + 84, ry + 72);\n        ctx.textAlign = "right";\n        ctx.fillStyle = "#5EEAD4";\n        ctx.font = `900 32px ${font}`;\n        ctx.fillText(it.right, bx + bw - 84, ry + 72);\n        roundRectPath(ctx, bx + 84, ry + 114, bw - 168, 22, 11);\n        ctx.fillStyle = "rgba(255,255,255,0.14)";\n        ctx.fill();\n        roundRectPath(ctx, bx + 84, ry + 114, ((bw - 168) * Math.min(100, it.pct)) / 100, 22, 11);\n        ctx.fillStyle = it.col;\n        ctx.fill();\n      });\n      if (d.nemesis) {\n        ctx.textAlign = "center";\n        ctx.fillStyle = "#FBCFE8";\n        ctx.font = `700 28px ${font}`;\n        ctx.fillText(`👾 头号老对手：${d.nemesis.subject} · ${d.nemesis.kp.slice(0, 16)}`, W / 2, by + 790);\n      }\n    } else if (s.type === "extreme_records") {\n      // 30-day neon pulse grid card on top\n      roundRectPath(ctx, bx + 48, by + 64, bw - 96, 300, 34);\n      ctx.fillStyle = "rgba(168,85,247,0.20)";\n      ctx.fill();\n      ctx.textAlign = "left";\n      ctx.fillStyle = "#E9D5FF";\n      ctx.font = `800 28px ${font}`;\n      ctx.fillText(`🔥 魔鬼 30 天高能冲刺 · ${d.best_30d_span || ""}`, bx + 84, by + 132);\n\n      const dots = d.window_30d_dots || [];\n      const cols = 15, dw = (bw - 196) / cols;\n      dots.forEach((cnt, i) => {\n        const col = i % cols, row = Math.floor(i / cols);\n        const dx = bx + 84 + col * dw;\n        const dy = by + 186 + row * 56;\n        roundRectPath(ctx, dx, dy, dw - 12, 26, 13);\n        ctx.fillStyle = cnt >= 2 ? "#2DD4BF" : (cnt === 1 ? "#E879F9" : "rgba(255,255,255,0.14)");\n        ctx.fill();\n      });\n\n      const dayVal = d.busiest_day_max >= 2 ? `1 天 ${d.busiest_day_max} 场` : `${d.busiest_month_count} 场`;\n      const dayLbl = d.busiest_day_max >= 2 ? `极限单日（出现 ${d.busiest_day_times} 次）` : `最忙月 ${d.busiest_month}`;\n      drawGlassStatRow([\n        { val: dayVal, lbl: dayLbl },\n        { val: `${d.longest_gap_days} 天`, lbl: "最长惬意休整假期" },\n      ], by + 420, 260);\n\n      if (d.bonus_egg) {\n        ctx.textAlign = "center";\n        ctx.fillStyle = "rgba(255,255,255,0.72)";\n        ctx.font = `700 25px ${font}`;\n        ctx.fillText(`🎁 校园彩蛋：${d.bonus_egg.name}（${d.bonus_egg.badge}）`, W / 2, by + 790);\n      }\n    } else {\n      const stats = d.stats || [];\n      const cw = (bw - 120) / 2, ch = 220;\n      stats.forEach((st, i) => {\n        const col = i % 2, row = Math.floor(i / 2);\n        const cx = bx + 48 + col * (cw + 24);\n        const cy = by + 84 + row * (ch + 24);\n        roundRectPath(ctx, cx, cy, cw, ch, 28);\n        ctx.fillStyle = "rgba(0,0,0,0.28)";\n        ctx.fill();\n        ctx.strokeStyle = "rgba(255,255,255,0.14)";\n        ctx.lineWidth = 2;\n        ctx.stroke();\n        ctx.textAlign = "left";\n        ctx.fillStyle = "rgba(255,255,255,0.58)";\n        ctx.font = `700 26px ${font}`;\n        ctx.fillText(st.label, cx + 32, cy + 72);\n        ctx.fillStyle = "#FFFFFF";\n        ctx.font = `900 38px ${font}`;\n        ctx.fillText(st.val, cx + 32, cy + 148);\n      });\n      const tags = (d.persona && d.persona.tags) || [];\n      ctx.textAlign = "center";\n      ctx.fillStyle = "rgba(255,255,255,0.88)";\n      ctx.font = `800 32px ${font}`;\n      ctx.fillText(tags.map((t) => `✦ ${t}`).join("    "), W / 2, by + 690);\n      const footId = [d.school, d.cohort, d.combo].filter(Boolean).join(" · ");\n      ctx.fillStyle = "rgba(255,255,255,0.62)";\n      ctx.font = `700 28px ${font}`;\n      ctx.fillText(footId, W / 2, by + 785);\n    }\n\n    ctx.textAlign = "center";\n    ctx.fillStyle = "rgba(255,255,255,0.50)";\n    ctx.font = `700 26px ${font}`;\n    const footerBrand = [META.school, META.student_name, "ZHIXUE REPLAY"].filter(Boolean).join("  ·  ");\n    ctx.fillText(footerBrand, W / 2, H - 102);\n\n    return cv.toDataURL("image/png");\n  }\n\n  function openShareModal(idx) {\n    stopAuto();\n    modalSlideIdx = idx;\n    const s = SLIDES[idx] || SLIDES[0];\n    lastDataUrl = renderSlideToCanvas(idx);\n    sharePreviewImg.src = lastDataUrl;\n    shareModalTitle.textContent = `分享图预览 · ${pad2(idx + 1)} ${s.wall_title || s.title}`;\n    btnSwitchFinale.style.display = idx === SLIDES.length - 1 ? "none" : "inline-flex";\n    shareModal.classList.add("open");\n    if (soundOn) { ensureAudio(); playTone(783.99, 0.2, 0.04, 0); }\n  }\n\n  function closeShareModal() { shareModal.classList.remove("open"); }\n\n  document.getElementById("btnCloseModal").addEventListener("click", closeShareModal);\n  shareModal.addEventListener("click", (e) => { if (e.target === shareModal) closeShareModal(); });\n  btnSwitchFinale.addEventListener("click", () => openShareModal(SLIDES.length - 1));\n  btnDownloadPng.addEventListener("click", () => {\n    if (!lastDataUrl) return;\n    const s = SLIDES[modalSlideIdx] || SLIDES[0];\n    const a = document.createElement("a");\n    a.href = lastDataUrl;\n    a.download = `智学网Replay_${pad2(modalSlideIdx + 1)}_${s.wall_title || "分享卡"}.png`;\n    document.body.appendChild(a);\n    a.click();\n    a.remove();\n  });\n\n  // ===== Boot =====\n  buildProgressSegments();\n  buildWall();\n  goToSlide(0, 0);\n})();\n'


def render_wrapped_html(payload: Dict[str, Any]) -> str:
    meta = payload['meta']
    title_parts = []
    if meta.get('school'):
        title_parts.append(meta['school'])
    title_parts.append(f"智学网活力年度报告 Replay ({meta.get('year_span_text', '')})")
    page_title = ' · '.join(title_parts)

    safe_json = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
    html = WRAPPED_HTML_TEMPLATE
    html = html.replace('__PAGE_TITLE__', page_title)
    html = html.replace('__WRAPPED_DATA_JSON__', safe_json)
    html = html.replace('__WRAPPED_APP_JS__', WRAPPED_APP_JS)
    return html


def main() -> None:
    parser = argparse.ArgumentParser(
        description='智学网高中三年活力年度报告生成器（Apple Music Replay × Spotify Wrapped 简洁版）'
    )
    parser.add_argument(
        '-i', '--input',
        default='智学网全部历史成绩总表.xlsx',
        help='输入 Excel 文件路径（默认：当前目录下的 智学网全部历史成绩总表.xlsx）',
    )
    parser.add_argument(
        '-o', '--output',
        default='智学网三年活力年度报告_Wrapped版.html',
        help='输出 HTML 文件路径（默认：智学网三年活力年度报告_Wrapped版.html）',
    )
    parser.add_argument('--name', default=None, help='自定义展示称呼（可选）')
    parser.add_argument('--school', default=None, help='自定义学校名称（默认自动识别）')
    parser.add_argument('--hide-school', action='store_true', help='隐藏学校名称（隐私脱敏模式）')
    parser.add_argument('--dump-json', default=None, help='可选：额外导出分析 JSON 文件路径')
    args = parser.parse_args()

    in_path = Path(args.input).expanduser().resolve()
    if not in_path.exists():
        print(f'错误：找不到输入文件：{in_path}', file=sys.stderr)
        sys.exit(1)

    print(f'[1/4] 正在读取成绩总表：{in_path.name} ...')
    raw = load_workbook_data(in_path)
    print(f"      原始考试 {len(raw['exams_raw'])} 条，原始单科试卷 {len(raw['papers_raw'])} 条，知识点诊断 {len(raw['kp_rows'])} 条")

    print('[2/4] 正在执行四级清洗去重与真实位次识别 ...')
    cleaned = clean_and_classify(raw)
    print(
        f"      清洗后有效考试 {len(cleaned['all_exams'])} 场（合并重复 {cleaned['merged_duplicate_count']} 条，"
        f"滤出非考试彩蛋 {len(cleaned['non_exam_records'])} 条），大型多科考试 {len(cleaned['major_exams'])} 场"
    )

    print('[3/4] 正在挖掘 Wrapped 趣味数据与编排故事章节 ...')
    base_payload = compute_analytics(cleaned, args)
    wrapped_payload = compute_wrapped_payload(cleaned, base_payload)
    print(
        f"      动态编排 {len(wrapped_payload['slides'])} 屏故事流 | 年度人格：{wrapped_payload['persona']['title']} | "
        f"累计总分：{wrapped_payload['fun_summary']['total_points_earned']} 分"
    )

    if args.dump_json:
        jp = Path(args.dump_json).expanduser().resolve()
        jp.parent.mkdir(parents=True, exist_ok=True)
        jp.write_text(json.dumps(wrapped_payload, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'      已导出 JSON：{jp}')

    print('[4/4] 正在渲染离线单文件 Replay HTML 报告 ...')
    html = render_wrapped_html(wrapped_payload)
    out_path = Path(args.output).expanduser().resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(html, encoding='utf-8')
    print(f'完成！已生成：{out_path}（{out_path.stat().st_size / 1024:.1f} KB）')


if __name__ == '__main__':
    main()
