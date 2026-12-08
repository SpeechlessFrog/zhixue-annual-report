#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
智学网高中三年（或多学年）成绩年度总结报告生成器
==============================================
通用、零硬编码、纯数据驱动。读取任意同学导出的《智学网全部历史成绩总表.xlsx》，
自动完成数据体检、四级清洗去重、多维学业分析与知识点演进挖掘，
输出单文件离线可打开的暗夜星轨交互式 HTML 年度总结报告。

用法：
  python generate_report.py
  python generate_report.py -i 智学网全部历史成绩总表.xlsx -o 智学网高中三年年度总结报告.html
  python generate_report.py --name "自定义昵称" --hide-school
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

    # --- 动态计算年度人格称号（23 种多维加权人格池，零硬编码，体面温和且同班不撞车） ---
    overall_avg_rate = safe_mean([s["avg_rate"] for s in sub_stats_overall]) or 75.0
    sub_rates_spread = (
        (max(s["avg_rate"] for s in sub_stats_overall) - min(s["avg_rate"] for s in sub_stats_overall))
        if len(sub_stats_overall) >= 2
        else 0.0
    )
    avg_std = safe_mean([s["std_rate"] for s in sub_stats_overall if s["count"] >= 3]) or 8.0
    sci_rates = [s["avg_rate"] for s in sub_stats_overall if s["subject"] in ("数学", "物理", "化学", "生物学")]
    hum_rates = [s["avg_rate"] for s in sub_stats_overall if s["subject"] in ("语文", "英语", "历史", "政治", "地理")]
    sci_avg = safe_mean(sci_rates) or 0.0
    hum_avg = safe_mean(hum_rates) or 0.0

    # 大考 vs 平时完整卷发挥差
    major_rates = [m["p6_rate"] or m["rate"] for m in major_series if (m.get("p6_rate") or m.get("rate")) is not None]
    daily_rates = [p["rate"] * 100.0 for p in full_papers if p["exam_category"] != "multi_major"]
    clutch_diff = ((safe_mean(major_rates) or 0.0) - (safe_mean(daily_rates) or 0.0)) if (major_rates and daily_rates) else 0.0

    # 后程跃升幅度 & 末期真实位次创高点
    late_delta = 0.0
    if len(major_rates) >= 4:
        k = max(2, len(major_rates) // 3)
        late_delta = (sum(major_rates[-k:]) / k) - (sum(major_rates[:k]) / k)
    tr_peak_late = bool(
        len(true_rank_majors) >= 3
        and true_rank_majors[-1]["grade_pct"] <= min(m["grade_pct"] for m in true_rank_majors) + 0.5
    )

    # 王牌学科相对个人均线的突出度
    ranked_subs = sorted(sub_stats_overall, key=lambda s: (s["avg_rate"], s["count"]), reverse=True)
    top_sub = ranked_subs[0] if ranked_subs else None
    second_sub = ranked_subs[1] if len(ranked_subs) >= 2 else None
    top_lead_over_avg = (top_sub["avg_rate"] - overall_avg_rate) if top_sub else 0.0
    top_lead_over_2nd = (top_sub["avg_rate"] - second_sub["avg_rate"]) if (top_sub and second_sub) else 0.0

    full_cnt = len(full_score_hall)
    full_paper_full_cnt = sum(1 for f in full_score_hall if f.get("is_full_paper"))
    near_cnt = sum(
        1 for p in full_papers
        if (p.get("full_mark") or 0) >= 50
        and p.get("final_score") is not None
        and 0.05 < (p["full_mark"] - p["final_score"]) <= 2.05
    )
    max_bonus = bonus_exams[0]["bonus"] if bonus_exams else 0.0
    bonus_cnt = len(bonus_exams)
    conquered = kp_analytics.get("conquered", [])
    top_kp_delta = conquered[0]["delta"] if conquered else 0.0
    exam_cnt = len(all_exams)

    persona_candidates: List[Tuple[float, Dict[str, Any]]] = []

    def _add_persona(score: float, title: str, subtitle: str, desc: str, tags: List[str]) -> None:
        if score > 0:
            persona_candidates.append((score, {"title": title, "subtitle": subtitle, "desc": desc, "tags": tags[:3]}))

    # 1. 星轨破局者（后程爆发 + 末期冲峰）
    s_break = 0.0
    if tr_peak_late:
        s_break += 58.0
    if late_delta >= 2.0:
        s_break += 34.0 + min(26.0, late_delta * 3.5)
    if sci_avg - hum_avg >= 5.0 and (tr_peak_late or late_delta >= 1.5):
        s_break += 24.0
    _add_persona(
        s_break,
        "星轨破局者",
        f"{combo_name}硬核引擎 · 越到后期越滚烫的爆发型选手",
        "后期状态持续攀升并刷新个人高点，把一路沉淀化作最耀眼的上升弧线。",
        [f"{combo_name}优势引擎", "后期强势跃升", f"{exam_cnt} 场实战老兵"],
    )

    # 2. 大考大心脏
    if clutch_diff >= 3.0 and len(major_rates) >= 3:
        _add_persona(
            48.0 + min(38.0, clutch_diff * 5.2),
            "大考大心脏",
            f"越到大型联考越亢奋 · 大考均率比平时高出 +{clutch_diff:.1f}%",
            "平时低调蓄力，一上大考舞台立刻开启专注模式，关键节点从不掉链子。",
            [f"大考加成 +{clutch_diff:.1f}%", "关键战稳健", f"{len(major_rates)} 场大考历练"],
        )

    # 3. 六边形全能王
    if len(sub_stats_overall) >= 5 and sub_rates_spread <= 9.5 and overall_avg_rate >= 74.0:
        _add_persona(
            52.0 + (9.5 - sub_rates_spread) * 4.5 + max(0.0, overall_avg_rate - 75.0) * 0.8,
            "六边形全能王",
            f"全科均衡无死角 · 主修极差仅 {sub_rates_spread:.1f}%",
            "各门学科齐头并进、几乎找不到明显短板，是考场上最让人安心的全能选手。",
            ["全科高度均衡", f"综合均率 {overall_avg_rate:.1f}%", "无明显短板"],
        )

    # 4. 稳如定海针
    if avg_std <= 6.2 and len(full_papers) >= 15:
        _add_persona(
            50.0 + (6.2 - avg_std) * 9.0,
            "稳如定海针",
            f"超低波动掌控者 · 学科平均波动仅 ±{avg_std:.1f}%",
            "不因试卷起伏而乱了阵脚，用惊人的稳定度把每一次发挥都稳稳托在高位。",
            [f"超低波动 ±{avg_std:.1f}%", "节奏掌控大师", f"{exam_cnt} 场稳步前行"],
        )

    # 5~13. 九大学科单核王牌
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
        sub_score = 32.0 + max(0.0, top_lead_over_avg) * 3.8 + max(0.0, top_lead_over_2nd) * 3.2
        if top_sub["avg_rate"] >= 86.0:
            sub_score += 10.0
        if top_sub["full_score_count"] >= 2:
            sub_score += 8.0
        _add_persona(
            sub_score,
            a_title,
            f"{s_name}均率 {top_sub['avg_rate']}% 领跑 · {a_sub}",
            a_desc,
            [f"{s_name}头号王牌", f"最高 {fmt_num(top_sub['peak_score'])}/{fmt_num(top_sub['peak_full'])}", f"{combo_name}专精"],
        )

    # 14. 满分收割机
    if full_paper_full_cnt >= 6 or full_cnt >= 16:
        _add_persona(
            46.0 + full_paper_full_cnt * 4.0 + min(20.0, full_cnt * 1.2),
            "满分收割机",
            f"累计斩获 {full_cnt} 次满分 · 追求极致的考场收藏家",
            "一次次把试卷写到 100% 满格，用实力证明什么叫「扣分根本不存在」。",
            [f"{full_cnt} 张满分答卷", "极致精准度", f"{exam_cnt} 场高能实战"],
        )

    # 15. 细节差一分星人
    if near_cnt >= 6 and near_cnt > full_paper_full_cnt:
        _add_persona(
            52.0 + near_cnt * 3.2,
            "细节差一分星人",
            f"{near_cnt} 次只差 1–2 分满分 · 离完美永远只剩半步",
            "实力早已拉满，偏偏总和满分玩「惊险擦肩」，每一次都让人又爱又笑。",
            [f"{near_cnt} 次擦肩满分", "实力隐形王者", "自带戏剧张力"],
        )

    # 16. 赋分锦鲤体质
    if max_bonus >= 45.0 and bonus_cnt >= 6:
        _add_persona(
            42.0 + min(34.0, (max_bonus - 30.0) * 0.9) + min(14.0, bonus_cnt * 0.8),
            "赋分锦鲤体质",
            f"单场赋分狂涨 +{fmt_num(max_bonus)} 分 · {bonus_cnt} 场正向加持",
            "选科排名优势在赋分规则下频频放大，硬实力叠满锦鲤运。",
            [f"最高赋分 +{fmt_num(max_bonus)}", f"{bonus_cnt} 场正向红利", f"{combo_name}优势"],
        )

    # 17. 难点粉碎机
    if len(conquered) >= 8 and top_kp_delta >= 35.0:
        _add_persona(
            44.0 + min(26.0, top_kp_delta * 0.45) + min(18.0, len(conquered) * 0.6),
            "难点粉碎机",
            f"满血攻克 {len(conquered)} 项难点 · 单点最高逆袭 +{top_kp_delta:.0f}%",
            "最不怕遇上不会的题，越难啃的知识点越能被你一点点拆解通关。",
            [f"攻克 {len(conquered)} 项难点", f"最高跃升 +{top_kp_delta:.0f}%", "越错越强复盘派"],
        )

    # 18. 反差逆袭黑马
    if contrast_story and contrast_story.get("weak_count", 0) >= 6 and contrast_story.get("peak_rate", 0) >= 80.0:
        _add_persona(
            46.0 + min(24.0, contrast_story["weak_count"] * 2.2) + (contrast_story["peak_rate"] - 78.0) * 1.5,
            "反差逆袭黑马",
            f"被标 {contrast_story['weak_count']} 次「偏科」的{contrast_story['subject']}照样飙出高光",
            "谁说标签能定义上限？硬是把曾经的痛点打成了全篇最燃的反差名场面。",
            [f"{contrast_story['subject']}惊艳反杀", "拒绝被标签定义", "自带反转剧本"],
        )

    # 19. 长跑逆袭者
    if late_delta >= 3.5:
        _add_persona(
            50.0 + min(36.0, late_delta * 4.5),
            "长跑逆袭者",
            f"后程均分率较前期大涨 +{late_delta:.1f}% · 越跑越快的耐力派",
            "不惧中段起伏，在一次次复盘中把曲线稳稳拉向高处，写下成长的复利曲线。",
            [f"后程大涨 +{late_delta:.1f}%", "超强韧性", "成长型选手"],
        )

    # 20. 高燃连考铁人
    if longest_week_streak >= 16 or exam_cnt >= 220:
        _add_persona(
            40.0 + min(24.0, longest_week_streak * 1.0) + min(18.0, exam_cnt * 0.06),
            "高燃连考铁人",
            f"最长连续 {longest_week_streak} 周不断档 · {exam_cnt} 场实战全勤打卡",
            "从第一场考到最后一场，高密度节奏下始终在线，把坚持刻进了每一张试卷。",
            [f"连考 {longest_week_streak} 周不断档", f"{exam_cnt} 场全勤老兵", "超强续航力"],
        )

    # 21~22. 理性星图师 / 人文微光行者
    if sci_avg - hum_avg >= 6.0:
        _add_persona(
            44.0 + min(22.0, (sci_avg - hum_avg) * 1.8),
            "理性星图师",
            f"理科均率 {sci_avg:.1f}% · 用严谨逻辑照亮考场",
            "在数理化的逻辑赛道上如鱼得水，擅长拆解复杂问题并稳步拿分。",
            ["理科硬核底盘", "逻辑拆解高手", f"{combo_name}专精"],
        )
    elif hum_avg - sci_avg >= 5.0:
        _add_persona(
            44.0 + min(22.0, (hum_avg - sci_avg) * 2.0),
            "人文微光行者",
            f"人文均率 {hum_avg:.1f}% · 细腻洞察与思辨沉淀厚度",
            "在语言与人文学科展现敏锐领悟力，走出独具韵味的成长曲线。",
            ["人文底蕴深厚", "表达与思辨", "温和而坚定"],
        )

    # 23. 逐光成长家（温和兜底）
    _add_persona(
        30.0,
        "逐光成长家",
        f"跨越 {span_days} 天 · 在每一次提笔中积蓄光芒",
        f"经历 {exam_cnt} 场大小检测，每一次作答与复盘，都是认真走过青春的真实注脚。",
        ["笃行不怠", "全周期深耕", f"{exam_cnt} 场成长印记"],
    )

    persona_candidates.sort(key=lambda item: item[0], reverse=True)
    persona = persona_candidates[0][1]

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
# 4. HTML 模板占位（将在下一步注入完整的暗夜星轨单文件模板）
# ---------------------------------------------------------------------------

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>__PAGE_TITLE__</title>
<style>
:root {
  --bg-void: #050814;
  --bg-deep: #090f22;
  --bg-card: rgba(13, 21, 42, 0.68);
  --bg-card-strong: rgba(16, 25, 50, 0.86);
  --bg-card-hover: rgba(21, 33, 64, 0.82);
  --border-subtle: rgba(148, 163, 184, 0.14);
  --border-glow: rgba(56, 189, 248, 0.34);
  --text-primary: #F1F5F9;
  --text-secondary: #94A3B8;
  --text-muted: #64748B;
  --cyan: #38BDF8;
  --indigo: #818CF8;
  --violet: #A78BFA;
  --gold: #F59E0B;
  --gold-soft: #FBBF24;
  --emerald: #34D399;
  --rose: #FB7185;
  --radius-xl: 24px;
  --radius-lg: 18px;
  --radius-md: 12px;
  --radius-sm: 8px;
  --ease-out: cubic-bezier(0.23, 1, 0.32, 1);
  --ease-in-out: cubic-bezier(0.77, 0, 0.175, 1);
  --font-sans: "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans SC", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  --font-serif: "Songti SC", "STSong", "Noto Serif SC", Georgia, serif;
}

*, *::before, *::after { box-sizing: border-box; }

html {
  scroll-behavior: smooth;
  background-color: var(--bg-void);
  color: var(--text-primary);
  font-family: var(--font-sans);
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
}

body {
  margin: 0;
  min-height: 100vh;
  background:
    radial-gradient(ellipse 80% 55% at 15% -5%, rgba(56, 189, 248, 0.14), transparent 62%),
    radial-gradient(ellipse 70% 50% at 88% 8%, rgba(129, 140, 248, 0.14), transparent 58%),
    radial-gradient(ellipse 65% 45% at 50% 45%, rgba(245, 158, 11, 0.05), transparent 64%),
    radial-gradient(ellipse 75% 55% at 80% 88%, rgba(52, 211, 153, 0.08), transparent 60%),
    linear-gradient(180deg, #050814 0%, #080E20 45%, #060B1A 100%);
  background-attachment: fixed;
  overflow-x: hidden;
  line-height: 1.65;
}

.tabular { font-variant-numeric: tabular-nums; }

/* Custom scrollbar */
::-webkit-scrollbar { width: 8px; height: 8px; }
::-webkit-scrollbar-track { background: #050814; }
::-webkit-scrollbar-thumb { background: rgba(148, 163, 184, 0.25); border-radius: 99px; }
::-webkit-scrollbar-thumb:hover { background: rgba(148, 163, 184, 0.42); }

/* Top Navigation */
.top-nav {
  position: sticky;
  top: 0;
  z-index: 60;
  backdrop-filter: blur(14px);
  -webkit-backdrop-filter: blur(14px);
  background: rgba(5, 8, 20, 0.78);
  border-bottom: 1px solid var(--border-subtle);
}

.top-nav-inner {
  max-width: 1240px;
  margin: 0 auto;
  padding: 12px 24px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
}

.brand {
  display: flex;
  align-items: center;
  gap: 10px;
  font-weight: 600;
  font-size: 14px;
  letter-spacing: 0.02em;
  color: var(--text-primary);
  text-decoration: none;
  white-space: nowrap;
}

.brand-orb {
  width: 26px;
  height: 26px;
  border-radius: 50%;
  background: radial-gradient(circle at 30% 30%, #7DD3FC, #6366F1 65%, #1E1B4B);
  box-shadow: 0 0 18px rgba(56, 189, 248, 0.45);
  display: grid;
  place-items: center;
  font-size: 12px;
  color: #fff;
}

.nav-links {
  display: flex;
  align-items: center;
  gap: 4px;
  overflow-x: auto;
  scrollbar-width: none;
}
.nav-links::-webkit-scrollbar { display: none; }

.nav-link {
  padding: 6px 12px;
  border-radius: 999px;
  font-size: 13px;
  color: var(--text-secondary);
  text-decoration: none;
  white-space: nowrap;
  transition: color 180ms var(--ease-out), background-color 180ms var(--ease-out);
}
.nav-link:hover { color: var(--text-primary); background: rgba(148, 163, 184, 0.1); }
.nav-link.active {
  color: #fff;
  background: rgba(56, 189, 248, 0.16);
  box-shadow: inset 0 0 0 1px rgba(56, 189, 248, 0.32);
}

.nav-actions {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  padding: 8px 14px;
  border-radius: 999px;
  font-family: inherit;
  font-size: 13px;
  font-weight: 500;
  cursor: pointer;
  border: 1px solid var(--border-subtle);
  background: rgba(15, 23, 42, 0.72);
  color: var(--text-primary);
  transition: transform 160ms var(--ease-out), border-color 180ms var(--ease-out), background-color 180ms var(--ease-out);
  white-space: nowrap;
}
.btn:hover {
  border-color: rgba(148, 163, 184, 0.36);
  background: rgba(30, 41, 59, 0.85);
}
.btn:active { transform: scale(0.97); }

.btn-primary {
  background: linear-gradient(135deg, rgba(56, 189, 248, 0.92), rgba(129, 140, 248, 0.92));
  border-color: rgba(125, 211, 252, 0.45);
  color: #040814;
  font-weight: 600;
}
.btn-primary:hover {
  background: linear-gradient(135deg, #7DD3FC, #A5B4FC);
  border-color: rgba(186, 230, 253, 0.7);
}

.btn-gold {
  background: linear-gradient(135deg, rgba(245, 158, 11, 0.92), rgba(251, 191, 36, 0.92));
  border-color: rgba(253, 224, 71, 0.5);
  color: #090D1A;
  font-weight: 600;
}
.btn-gold:hover {
  background: linear-gradient(135deg, #FBBF24, #FDE047);
}

/* Main Container */
.container {
  max-width: 1200px;
  margin: 0 auto;
  padding: 0 24px 96px;
}

/* Section Rhythm */
.section {
  position: relative;
  padding: 56px 0 20px;
  scroll-margin-top: 68px;
}

.section-head {
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  flex-wrap: wrap;
  gap: 16px;
  margin-bottom: 24px;
}

.section-eyebrow {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-size: 12px;
  font-weight: 600;
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: var(--cyan);
  margin-bottom: 8px;
}
.section-eyebrow::before {
  content: "";
  width: 18px;
  height: 1.5px;
  background: linear-gradient(90deg, var(--cyan), var(--indigo));
  border-radius: 2px;
}

.section-title {
  margin: 0;
  font-size: clamp(24px, 3vw, 32px);
  font-weight: 700;
  letter-spacing: -0.02em;
  line-height: 1.25;
}

.section-sub {
  margin: 6px 0 0;
  font-size: 14px;
  color: var(--text-secondary);
  max-width: 680px;
}

/* Glass Card */
.card {
  background: var(--bg-card);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-xl);
  padding: 24px;
  backdrop-filter: blur(12px);
  -webkit-backdrop-filter: blur(12px);
  position: relative;
  overflow: hidden;
  transition: border-color 220ms var(--ease-out), transform 220ms var(--ease-out);
}
.card::before {
  content: "";
  position: absolute;
  inset: 0 0 auto 0;
  height: 1px;
  background: linear-gradient(90deg, transparent, rgba(255, 255, 255, 0.14), transparent);
  pointer-events: none;
}

.card-title {
  margin: 0 0 4px;
  font-size: 17px;
  font-weight: 600;
  color: var(--text-primary);
  display: flex;
  align-items: center;
  gap: 8px;
}
.card-desc {
  margin: 0 0 18px;
  font-size: 13px;
  color: var(--text-secondary);
}

/* Scroll Reveal */
.reveal {
  opacity: 0;
  transform: translateY(18px) scale(0.985);
  transition: opacity 520ms var(--ease-out), transform 520ms var(--ease-out);
}
.reveal.in-view {
  opacity: 1;
  transform: translateY(0) scale(1);
}

/* Hero Section */
.hero {
  position: relative;
  padding: 64px 0 32px;
  overflow: visible;
}

.hero-orbit-bg {
  position: absolute;
  top: -40px;
  left: 50%;
  transform: translateX(-50%);
  width: min(1160px, 100vw);
  height: 520px;
  pointer-events: none;
  z-index: 0;
  opacity: 0.85;
}

@keyframes starPulse {
  0%, 100% { opacity: 0.25; }
  50% { opacity: 0.95; }
}
.twinkle { animation: starPulse 4s ease-in-out infinite; }
.twinkle-2 { animation: starPulse 5.5s ease-in-out 1.2s infinite; }
.twinkle-3 { animation: starPulse 3.4s ease-in-out 2.1s infinite; }

.hero-content {
  position: relative;
  z-index: 2;
  text-align: center;
  max-width: 860px;
  margin: 0 auto 38px;
}

.hero-pill {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 6px 16px;
  border-radius: 999px;
  background: rgba(56, 189, 248, 0.1);
  border: 1px solid rgba(56, 189, 248, 0.28);
  color: #BAE6FD;
  font-size: 13px;
  font-weight: 500;
  margin-bottom: 20px;
}
.hero-pill-dot {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: var(--cyan);
  box-shadow: 0 0 10px var(--cyan);
}

.hero-title {
  margin: 0 0 16px;
  font-size: clamp(34px, 5.4vw, 58px);
  font-weight: 800;
  letter-spacing: -0.03em;
  line-height: 1.15;
}

.grad-text {
  background: linear-gradient(125deg, #F8FAFC 10%, #7DD3FC 48%, #C4B5FD 76%, #FCD34D 100%);
  -webkit-background-clip: text;
  background-clip: text;
  color: transparent;
}

.hero-lead {
  margin: 0 auto;
  font-size: clamp(15px, 1.8vw, 17px);
  color: var(--text-secondary);
  max-width: 660px;
  line-height: 1.8;
}

/* KPI Grid */
.kpi-grid {
  position: relative;
  z-index: 2;
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 16px;
  margin-bottom: 24px;
}

.kpi-card {
  background: var(--bg-card);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-lg);
  padding: 20px 22px;
  backdrop-filter: blur(12px);
  -webkit-backdrop-filter: blur(12px);
  position: relative;
  overflow: hidden;
  transition: transform 200ms var(--ease-out), border-color 200ms var(--ease-out);
}
.kpi-card:hover {
  transform: translateY(-3px);
  border-color: rgba(125, 211, 252, 0.32);
}
.kpi-label {
  font-size: 12px;
  color: var(--text-secondary);
  letter-spacing: 0.04em;
  margin-bottom: 8px;
  display: flex;
  align-items: center;
  justify-content: space-between;
}
.kpi-val {
  font-size: clamp(28px, 3vw, 38px);
  font-weight: 800;
  letter-spacing: -0.03em;
  line-height: 1.1;
  margin-bottom: 6px;
}
.kpi-val .unit {
  font-size: 14px;
  font-weight: 500;
  color: var(--text-secondary);
  margin-left: 4px;
}
.kpi-foot {
  font-size: 12px;
  color: var(--text-muted);
}

/* Persona Banner */
.persona-card {
  position: relative;
  z-index: 2;
  background:
    radial-gradient(circle at 88% 18%, rgba(245, 158, 11, 0.16), transparent 44%),
    radial-gradient(circle at 12% 85%, rgba(56, 189, 248, 0.14), transparent 46%),
    rgba(13, 22, 46, 0.78);
  border: 1px solid rgba(125, 211, 252, 0.24);
  border-radius: var(--radius-xl);
  padding: 28px 32px;
  display: grid;
  grid-template-columns: auto 1fr auto;
  align-items: center;
  gap: 28px;
}

.persona-emblem {
  width: 84px;
  height: 84px;
  border-radius: 22px;
  background: linear-gradient(145deg, rgba(56, 189, 248, 0.2), rgba(129, 140, 248, 0.22));
  border: 1px solid rgba(125, 211, 252, 0.35);
  display: grid;
  place-items: center;
  flex-shrink: 0;
}

.persona-kicker {
  font-size: 12px;
  letter-spacing: 0.12em;
  text-transform: uppercase;
  color: var(--gold-soft);
  font-weight: 600;
  margin-bottom: 4px;
}
.persona-name {
  margin: 0 0 6px;
  font-size: clamp(24px, 3vw, 32px);
  font-weight: 800;
  letter-spacing: -0.02em;
}
.persona-sub {
  margin: 0 0 10px;
  font-size: 14px;
  color: #CBD5E1;
  font-weight: 500;
}
.persona-desc {
  margin: 0 0 14px;
  font-size: 14px;
  color: var(--text-secondary);
  line-height: 1.7;
}

.chip-row {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
}
.chip {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 4px 12px;
  border-radius: 999px;
  font-size: 12px;
  font-weight: 500;
  background: rgba(148, 163, 184, 0.12);
  border: 1px solid rgba(148, 163, 184, 0.2);
  color: #E2E8F0;
}
.chip-cyan { background: rgba(56, 189, 248, 0.13); border-color: rgba(56, 189, 248, 0.32); color: #BAE6FD; }
.chip-gold { background: rgba(245, 158, 11, 0.14); border-color: rgba(245, 158, 11, 0.35); color: #FDE68A; }
.chip-emerald { background: rgba(52, 211, 153, 0.13); border-color: rgba(52, 211, 153, 0.32); color: #A7F3D0; }
.chip-violet { background: rgba(167, 139, 250, 0.14); border-color: rgba(167, 139, 250, 0.32); color: #DDD6FE; }
.chip-rose { background: rgba(251, 113, 133, 0.14); border-color: rgba(251, 113, 133, 0.32); color: #FECDD3; }

.persona-peak {
  background: rgba(5, 10, 24, 0.65);
  border: 1px solid rgba(251, 191, 36, 0.28);
  border-radius: var(--radius-lg);
  padding: 16px 20px;
  min-width: 210px;
  text-align: right;
}
.persona-peak-lbl { font-size: 12px; color: var(--gold-soft); margin-bottom: 4px; }
.persona-peak-score { font-size: 28px; font-weight: 800; color: #fff; line-height: 1.15; }
.persona-peak-meta { font-size: 12px; color: var(--text-secondary); margin-top: 4px; }

/* Segmented Controls & Filter Pills */
.seg-bar {
  display: inline-flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 6px;
  padding: 4px;
  border-radius: 14px;
  background: rgba(5, 10, 24, 0.62);
  border: 1px solid var(--border-subtle);
}

.seg-btn {
  padding: 7px 14px;
  border-radius: 10px;
  border: none;
  background: transparent;
  color: var(--text-secondary);
  font-family: inherit;
  font-size: 13px;
  font-weight: 500;
  cursor: pointer;
  transition: color 160ms var(--ease-out), background-color 160ms var(--ease-out), transform 140ms var(--ease-out);
  white-space: nowrap;
}
.seg-btn:hover { color: var(--text-primary); }
.seg-btn:active { transform: scale(0.97); }
.seg-btn.active {
  background: rgba(56, 189, 248, 0.18);
  color: #fff;
  box-shadow: inset 0 0 0 1px rgba(56, 189, 248, 0.38);
}

/* Grids */
.grid-2 {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 20px;
}
.grid-3 {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 18px;
}
.grid-asymmetric {
  display: grid;
  grid-template-columns: 1.25fr 1fr;
  gap: 20px;
}

/* Chart Wrap & Tooltip */
.chart-box {
  width: 100%;
  position: relative;
}
.chart-box svg {
  width: 100%;
  height: auto;
  display: block;
  overflow: visible;
}

.floating-tooltip {
  position: fixed;
  z-index: 100;
  pointer-events: none;
  background: rgba(7, 12, 27, 0.95);
  border: 1px solid rgba(125, 211, 252, 0.34);
  border-radius: 14px;
  padding: 12px 15px;
  min-width: 210px;
  max-width: 320px;
  box-shadow: 0 16px 40px rgba(0, 0, 0, 0.55);
  backdrop-filter: blur(12px);
  font-size: 12.5px;
  color: var(--text-primary);
  opacity: 0;
  transform: translateY(4px) scale(0.97);
  transition: opacity 130ms var(--ease-out), transform 130ms var(--ease-out);
}
.floating-tooltip.show {
  opacity: 1;
  transform: translateY(0) scale(1);
}
.tt-date { font-size: 11px; color: var(--cyan); font-weight: 600; margin-bottom: 2px; }
.tt-title { font-size: 13.5px; font-weight: 600; color: #fff; margin-bottom: 8px; line-height: 1.35; }
.tt-row { display: flex; justify-content: space-between; align-items: center; gap: 12px; padding: 2px 0; color: var(--text-secondary); }
.tt-row strong { color: var(--text-primary); font-weight: 600; }
.tt-subs {
  margin-top: 8px;
  padding-top: 8px;
  border-top: 1px solid rgba(148, 163, 184, 0.16);
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 6px;
}
.tt-sub-pill {
  background: rgba(30, 41, 59, 0.7);
  border-radius: 6px;
  padding: 3px 6px;
  font-size: 11.5px;
  display: flex;
  justify-content: space-between;
  gap: 4px;
}

/* Yearly Tabs & Panels */
.year-tabs {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
  gap: 12px;
  margin-bottom: 20px;
}

.year-tab {
  text-align: left;
  padding: 16px 18px;
  border-radius: var(--radius-lg);
  border: 1px solid var(--border-subtle);
  background: rgba(12, 19, 38, 0.62);
  color: var(--text-secondary);
  cursor: pointer;
  font-family: inherit;
  transition: transform 160ms var(--ease-out), border-color 200ms var(--ease-out), background-color 200ms var(--ease-out);
}
.year-tab:hover { border-color: rgba(148, 163, 184, 0.32); color: var(--text-primary); }
.year-tab:active { transform: scale(0.985); }
.year-tab.active {
  background: linear-gradient(135deg, rgba(56, 189, 248, 0.16), rgba(129, 140, 248, 0.14));
  border-color: rgba(56, 189, 248, 0.48);
  color: var(--text-primary);
}
.yt-top { display: flex; align-items: center; justify-content: space-between; margin-bottom: 4px; }
.yt-grade { font-size: 18px; font-weight: 700; color: #fff; }
.yt-year { font-size: 12px; color: var(--cyan); }
.yt-kw { font-size: 12.5px; color: var(--text-secondary); }

/* Progress Bars for Subject Matrix */
.sub-bar-list { display: flex; flex-direction: column; gap: 13px; }
.sub-bar-item { display: flex; flex-direction: column; gap: 6px; }
.sub-bar-top {
  display: flex;
  align-items: baseline;
  justify-content: space-between;
  gap: 8px;
  font-size: 13.5px;
}
.sub-bar-name { display: flex; align-items: center; gap: 8px; font-weight: 600; color: var(--text-primary); }
.sub-dot { width: 9px; height: 9px; border-radius: 50%; flex-shrink: 0; }
.sub-bar-meta { font-size: 12px; color: var(--text-secondary); }
.sub-track {
  height: 8px;
  border-radius: 99px;
  background: rgba(148, 163, 184, 0.12);
  overflow: hidden;
}
.sub-fill {
  height: 100%;
  border-radius: 99px;
  transition: transform 600ms var(--ease-out);
  transform-origin: left center;
}

/* Timeline */
.timeline {
  position: relative;
  padding-left: 22px;
  display: flex;
  flex-direction: column;
  gap: 16px;
}
.timeline::before {
  content: "";
  position: absolute;
  left: 6px;
  top: 6px;
  bottom: 6px;
  width: 1.5px;
  background: linear-gradient(180deg, var(--cyan), var(--indigo), rgba(148, 163, 184, 0.15));
}
.tl-item { position: relative; }
.tl-dot {
  position: absolute;
  left: -21px;
  top: 5px;
  width: 11px;
  height: 11px;
  border-radius: 50%;
  background: var(--cyan);
  box-shadow: 0 0 10px var(--cyan);
  border: 2px solid var(--bg-deep);
}
.tl-dot.gold { background: var(--gold-soft); box-shadow: 0 0 10px var(--gold-soft); }
.tl-dot.emerald { background: var(--emerald); box-shadow: 0 0 10px var(--emerald); }
.tl-dot.violet { background: var(--violet); box-shadow: 0 0 10px var(--violet); }
.tl-meta { display: flex; align-items: center; gap: 8px; font-size: 12px; color: var(--text-muted); margin-bottom: 2px; }
.tl-title { font-size: 14px; font-weight: 600; color: var(--text-primary); }
.tl-desc { font-size: 12.5px; color: var(--text-secondary); margin-top: 2px; }

/* True Rank Strip & Single Rank Cards */
.stat-strip {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 12px;
  margin-bottom: 20px;
}
.mini-stat {
  background: rgba(8, 14, 32, 0.65);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-md);
  padding: 14px 16px;
}
.mini-stat-lbl { font-size: 12px; color: var(--text-secondary); }
.mini-stat-val { font-size: 22px; font-weight: 700; margin-top: 4px; color: #fff; }
.mini-stat-sub { font-size: 11.5px; color: var(--text-muted); margin-top: 2px; }

.rank-pill-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
  gap: 10px;
  margin-top: 16px;
}
.rank-pill-card {
  background: rgba(8, 14, 32, 0.65);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-md);
  padding: 12px 14px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.rpc-top { display: flex; align-items: center; justify-content: space-between; }
.rpc-sub { font-weight: 600; font-size: 13.5px; display: flex; align-items: center; gap: 6px; }
.rpc-badge {
  font-size: 11.5px;
  font-weight: 700;
  padding: 2px 8px;
  border-radius: 99px;
  background: rgba(245, 158, 11, 0.16);
  color: var(--gold-soft);
  border: 1px solid rgba(245, 158, 11, 0.34);
}
.rpc-main { font-size: 13px; color: var(--text-primary); }
.rpc-exam { font-size: 11.5px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }

/* Calendar Heatmap */
.cal-year-block { margin-bottom: 18px; }
.cal-year-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 8px;
  font-size: 13px;
  color: var(--text-secondary);
}
.cal-scroll { overflow-x: auto; padding-bottom: 6px; }
.cal-legend {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  color: var(--text-muted);
}
.cal-swatch { width: 11px; height: 11px; border-radius: 3px; display: inline-block; }

/* KP Lists */
.kp-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 10px 12px;
  border-radius: var(--radius-md);
  background: rgba(8, 14, 32, 0.56);
  border: 1px solid rgba(148, 163, 184, 0.1);
}
.kp-list { display: flex; flex-direction: column; gap: 9px; max-height: 410px; overflow-y: auto; padding-right: 4px; }
.kp-left { min-width: 0; flex: 1; }
.kp-name { font-size: 13.5px; font-weight: 500; color: var(--text-primary); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.kp-meta { font-size: 11.5px; color: var(--text-muted); margin-top: 2px; display: flex; align-items: center; gap: 8px; }
.kp-bar-wrap { width: 110px; flex-shrink: 0; text-align: right; }

/* Honors & Badges */
.badge-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 14px;
  margin-bottom: 22px;
}
.badge-card {
  background: rgba(11, 18, 38, 0.72);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-lg);
  padding: 18px 20px;
  display: flex;
  gap: 14px;
  align-items: flex-start;
  transition: transform 200ms var(--ease-out), border-color 200ms var(--ease-out);
}
.badge-card:hover { transform: translateY(-2px); border-color: rgba(125, 211, 252, 0.32); }
.badge-icon {
  width: 42px;
  height: 42px;
  border-radius: 12px;
  display: grid;
  place-items: center;
  font-size: 18px;
  flex-shrink: 0;
}
.badge-icon.gold { background: rgba(245, 158, 11, 0.16); color: var(--gold-soft); border: 1px solid rgba(245, 158, 11, 0.34); }
.badge-icon.cyan { background: rgba(56, 189, 248, 0.16); color: var(--cyan); border: 1px solid rgba(56, 189, 248, 0.34); }
.badge-icon.violet { background: rgba(167, 139, 250, 0.16); color: var(--violet); border: 1px solid rgba(167, 139, 250, 0.34); }
.badge-icon.emerald { background: rgba(52, 211, 153, 0.16); color: var(--emerald); border: 1px solid rgba(52, 211, 153, 0.34); }
.badge-icon.rose { background: rgba(251, 113, 133, 0.16); color: var(--rose); border: 1px solid rgba(251, 113, 133, 0.34); }
.badge-title { font-size: 14px; font-weight: 600; color: var(--text-primary); }
.badge-metric { font-size: 18px; font-weight: 800; color: #fff; margin: 2px 0 4px; }
.badge-desc { font-size: 12px; color: var(--text-secondary); line-height: 1.5; }

.hall-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(235px, 1fr));
  gap: 10px;
}
.hall-card {
  background: rgba(8, 14, 32, 0.68);
  border: 1px solid rgba(251, 191, 36, 0.22);
  border-radius: var(--radius-md);
  padding: 13px 15px;
}
.hall-top { display: flex; align-items: center; justify-content: space-between; margin-bottom: 4px; }
.hall-score { font-size: 18px; font-weight: 800; color: var(--gold-soft); }
.hall-exam { font-size: 12.5px; color: var(--text-primary); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.hall-date { font-size: 11.5px; color: var(--text-muted); margin-top: 3px; }

/* Archive Table */
.filter-toolbar {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  align-items: center;
  margin-bottom: 16px;
}
.search-input, .select-input {
  background: rgba(6, 11, 26, 0.8);
  border: 1px solid var(--border-subtle);
  border-radius: 10px;
  color: var(--text-primary);
  font-family: inherit;
  font-size: 13px;
  padding: 8px 12px;
  outline: none;
  transition: border-color 160ms var(--ease-out);
}
.search-input { flex: 1; min-width: 200px; }
.search-input:focus, .select-input:focus { border-color: rgba(56, 189, 248, 0.55); }

.table-wrap {
  overflow-x: auto;
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-lg);
  background: rgba(6, 10, 24, 0.55);
}
.archive-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
}
.archive-table th {
  text-align: left;
  padding: 12px 14px;
  font-size: 12px;
  font-weight: 600;
  color: var(--text-secondary);
  border-bottom: 1px solid var(--border-subtle);
  background: rgba(15, 23, 42, 0.72);
  white-space: nowrap;
}
.archive-table td {
  padding: 11px 14px;
  border-bottom: 1px solid rgba(148, 163, 184, 0.08);
  vertical-align: middle;
}
.archive-table .chip { white-space: nowrap; }
.mobile-scroll-hint {
  display: none;
  font-size: 11.5px;
  color: var(--text-muted);
  margin: 0 0 8px;
}
.archive-row { cursor: pointer; transition: background-color 140ms var(--ease-out); }
.archive-row:hover { background: rgba(56, 189, 248, 0.06); }
.archive-detail-row { display: none; background: rgba(8, 15, 34, 0.85); }
.archive-detail-row.open { display: table-row; }
.detail-pills { display: flex; flex-wrap: wrap; gap: 8px; padding: 6px 0; }
.detail-pill {
  padding: 5px 10px;
  border-radius: 8px;
  background: rgba(30, 41, 59, 0.75);
  border: 1px solid rgba(148, 163, 184, 0.16);
  font-size: 12px;
  color: #E2E8F0;
}

/* Poster Studio */
.poster-studio {
  display: grid;
  grid-template-columns: 1fr 1.1fr;
  gap: 28px;
  align-items: center;
}
.poster-preview-wrap {
  display: flex;
  justify-content: center;
  align-items: center;
  background: rgba(4, 7, 18, 0.75);
  border: 1px solid var(--border-subtle);
  border-radius: var(--radius-lg);
  padding: 18px;
  min-height: 360px;
}
#posterCanvas {
  max-width: 100%;
  max-height: 520px;
  border-radius: 14px;
  box-shadow: 0 20px 50px rgba(0, 0, 0, 0.65);
}

/* Modal */
.modal-backdrop {
  position: fixed;
  inset: 0;
  z-index: 120;
  background: rgba(3, 6, 16, 0.76);
  backdrop-filter: blur(8px);
  display: grid;
  place-items: center;
  padding: 20px;
  opacity: 0;
  visibility: hidden;
  transition: opacity 200ms var(--ease-out), visibility 200ms var(--ease-out);
}
.modal-backdrop.open { opacity: 1; visibility: visible; }
.modal-panel {
  width: min(620px, 100%);
  max-height: 85vh;
  overflow-y: auto;
  background: #0C142B;
  border: 1px solid rgba(125, 211, 252, 0.3);
  border-radius: var(--radius-xl);
  padding: 26px 28px;
  transform: scale(0.95);
  transition: transform 220ms var(--ease-out);
}
.modal-backdrop.open .modal-panel { transform: scale(1); }

/* Footer */
.footer {
  margin-top: 56px;
  padding-top: 28px;
  border-top: 1px solid var(--border-subtle);
  text-align: center;
  color: var(--text-muted);
  font-size: 13px;
}

/* Responsive */
@media (max-width: 980px) {
  .kpi-grid, .stat-strip { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .persona-card { grid-template-columns: 1fr; text-align: left; }
  .persona-peak { text-align: left; }
  .grid-2, .grid-3, .grid-asymmetric, .badge-grid, .poster-studio { grid-template-columns: 1fr; }
  .nav-links { display: none; }
}
@media (max-width: 560px) {
  .container { padding: 0 14px 64px; }
  .top-nav-inner { padding: 10px 12px; gap: 6px; }
  .brand { font-size: 12.5px; gap: 6px; max-width: 158px; overflow: hidden; text-overflow: ellipsis; }
  .brand-orb { width: 20px; height: 20px; font-size: 10px; flex-shrink: 0; }
  .nav-actions { gap: 4px; }
  .nav-actions .btn { padding: 5px 8px; font-size: 11px; }
  .card { padding: 18px 14px; border-radius: 18px; }
  .kpi-grid { gap: 10px; }
  .kpi-card { padding: 14px 14px; }
  .btn { padding: 7px 11px; font-size: 12px; }
  .archive-table { min-width: 680px; }
  .mobile-scroll-hint { display: block; }
}

/* Reduced Motion */
@media (prefers-reduced-motion: reduce) {
  html { scroll-behavior: auto; }
  .reveal { opacity: 1 !important; transform: none !important; transition: none !important; }
  .twinkle, .twinkle-2, .twinkle-3 { animation: none !important; }
}

/* Print / PDF Export */
@media print {
  * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
  body { background: #060B1A !important; background-attachment: scroll !important; }
  .top-nav, .nav-actions, .filter-toolbar, .poster-actions, #archiveLoadMore, .floating-tooltip, .modal-backdrop { display: none !important; }
  .reveal { opacity: 1 !important; transform: none !important; }
  .card, .kpi-card, .persona-card, .badge-card { break-inside: avoid; page-break-inside: avoid; }
  .section { padding: 24px 0 12px; }
}
</style>
</head>
<body>

<nav class="top-nav" aria-label="主导航">
  <div class="top-nav-inner">
    <a class="brand" href="#sec-hero">
      <span class="brand-orb">✦</span>
      <span id="navBrandText">高中成绩星轨年鉴</span>
    </a>
    <div class="nav-links" id="navLinks">
      <a class="nav-link active" href="#sec-hero">序幕</a>
      <a class="nav-link" href="#sec-overview">三年全景</a>
      <a class="nav-link" href="#sec-yearly">分年春秋</a>
      <a class="nav-link" href="#sec-truerank">位次战报</a>
      <a class="nav-link" href="#sec-calendar">考试日历</a>
      <a class="nav-link" href="#sec-kp">知识点解剖</a>
      <a class="nav-link" href="#sec-highlights">高光彩蛋</a>
      <a class="nav-link" href="#sec-archive">成绩档案馆</a>
    </div>
    <div class="nav-actions">
      <button class="btn" id="btnMethodology" type="button">口径</button>
      <a class="btn btn-gold" href="#sec-poster" style="text-decoration:none;">海报</a>
      <button class="btn btn-primary" id="btnPrint" type="button">导出 PDF</button>
    </div>
  </div>
</nav>

<main class="container">

  <!-- SECTION 1: HERO & PERSONA -->
  <section class="hero" id="sec-hero">
    <svg class="hero-orbit-bg" viewBox="0 0 1160 520" fill="none" aria-hidden="true">
      <ellipse cx="580" cy="260" rx="510" ry="185" stroke="rgba(148,163,184,0.08)" stroke-dasharray="4 6" />
      <ellipse cx="580" cy="260" rx="370" ry="130" stroke="rgba(56,189,248,0.11)" />
      <ellipse cx="580" cy="260" rx="230" ry="82" stroke="rgba(129,140,248,0.12)" stroke-dasharray="2 8" />
      <circle cx="155" cy="145" r="2.2" fill="#7DD3FC" class="twinkle" />
      <circle cx="290" cy="78" r="1.6" fill="#FDE68A" class="twinkle-2" />
      <circle cx="965" cy="118" r="2.4" fill="#C4B5FD" class="twinkle-3" />
      <circle cx="1020" cy="275" r="1.8" fill="#34D399" class="twinkle" />
      <circle cx="210" cy="365" r="1.8" fill="#F472B6" class="twinkle-2" />
      <circle cx="880" cy="390" r="2.1" fill="#7DD3FC" class="twinkle-3" />
      <circle cx="580" cy="75" r="2.5" fill="#FBBF24" class="twinkle" />
    </svg>

    <div class="hero-content reveal">
      <div class="hero-pill"><span class="hero-pill-dot"></span><span id="heroEyebrow"></span></div>
      <h1 class="hero-title"><span class="grad-text" id="heroTitle"></span></h1>
      <p class="hero-lead" id="heroLead"></p>
    </div>

    <div class="kpi-grid reveal" id="heroKpis"></div>

    <div class="persona-card reveal" id="personaCard"></div>
  </section>

  <!-- SECTION 2: 3-YEAR OVERVIEW -->
  <section class="section" id="sec-overview">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 01 · THREE-YEAR PANORAMA</div>
        <h2 class="section-title">三年全景 · 轨迹与格局</h2>
        <p class="section-sub">经同场大考去重合并与真实满分重算后的完整大考轨迹，并从六科雷达与稳定度象限透视你的学科底盘。</p>
      </div>
      <div class="seg-bar" id="majorModeBar">
        <button class="seg-btn active" data-mode="p6_score" type="button">主修6科折算分</button>
        <button class="seg-btn" data-mode="p6_rate" type="button">主修6科得分率</button>
        <button class="seg-btn" data-mode="all_rate" type="button">全科综合得分率</button>
      </div>
    </div>

    <div class="card reveal" style="margin-bottom:20px;">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;margin-bottom:12px;">
        <div>
          <h3 class="card-title" id="majorChartTitle">历次多科大考成长星轨</h3>
          <p class="card-desc" style="margin-bottom:0;" id="majorChartDesc">悬停任意星点查看当次各科明细、原始分与赋分红利。</p>
        </div>
        <label style="display:inline-flex;align-items:center;gap:8px;font-size:12.5px;color:var(--text-secondary);cursor:pointer;">
          <input type="checkbox" id="toggleRawLine" checked style="accent-color:var(--cyan);" />
          显示原始卷面对比线
        </label>
      </div>
      <div class="chart-box" id="majorLineChart"></div>
    </div>

    <div class="grid-2" style="margin-bottom:20px;">
      <div class="card reveal">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:8px;">
          <div>
            <h3 class="card-title">主修学科六边形雷达</h3>
            <p class="card-desc" style="margin-bottom:0;">完整卷平均得分率对比，观察每年学科张力变化。</p>
          </div>
          <div class="seg-bar" id="radarYearBar"></div>
        </div>
        <div class="chart-box" id="radarChart"></div>
      </div>

      <div class="card reveal">
        <h3 class="card-title">学科稳定性四象限矩阵</h3>
        <p class="card-desc">横轴为三年完整卷平均得分率，纵轴越靠上代表标准差越小、发挥越稳健。</p>
        <div class="chart-box" id="quadrantChart"></div>
      </div>
    </div>

    <div class="card reveal">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;margin-bottom:14px;">
        <div>
          <h3 class="card-title">单科历次完整卷长河图</h3>
          <p class="card-desc" style="margin-bottom:0;">过滤小题练后的全部完整卷轨迹；实心光点为多科大考，金色星标为满分记录。</p>
        </div>
        <div class="seg-bar" id="subRiverBar"></div>
      </div>
      <div id="subRiverMeta" class="chip-row" style="margin-bottom:14px;"></div>
      <div class="chart-box" id="subRiverChart"></div>
    </div>
  </section>

  <!-- SECTION 3: YEAR-BY-YEAR DEEP DIVES -->
  <section class="section" id="sec-yearly">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 02 · ANNUAL CHRONICLES</div>
        <h2 class="section-title">分年春秋 · 每一年的专属注脚</h2>
        <p class="section-sub">切换不同学年，回顾每一年的年度关键词、各科均值与峰值、大考脉络以及关键里程碑。</p>
      </div>
      <button class="btn" id="btnToggleAllYears" type="button">展开全部学年对比</button>
    </div>

    <div class="year-tabs reveal" id="yearTabs"></div>
    <div id="yearlyContent" class="reveal"></div>
  </section>

  <!-- SECTION 4: TRUE RANK REPORT (A1~E) -->
  <section class="section" id="sec-truerank">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 03 · PRECISION RANKING</div>
        <h2 class="section-title" id="trueRankTitle">真实位次战报 · 年段与班级双视角</h2>
        <p class="section-sub" id="trueRankSub"></p>
      </div>
    </div>

    <div class="card reveal" id="trueRankCard">
      <div class="stat-strip" id="trueRankStrip"></div>
      <div class="chart-box" id="trueRankChart"></div>
      <div id="trueRankSinglesWrap" style="margin-top:22px;"></div>
    </div>
  </section>

  <!-- SECTION 5: CALENDAR HEATMAP -->
  <section class="section" id="sec-calendar">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 04 · TIME &amp; CADENCE</div>
        <h2 class="section-title" id="calSectionTitle">考试日历热力图 · 步履不停的时间印记</h2>
        <p class="section-sub">每一个亮起的方格，都是一次落笔与沉淀；悬停任意日期可回看当天考过的每一场试卷。</p>
      </div>
    </div>

    <div class="card reveal" style="margin-bottom:20px;">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:16px;">
        <h3 class="card-title" style="margin:0;">全周期考试热力星图</h3>
        <div class="cal-legend">
          <span>休整</span>
          <span class="cal-swatch" style="background:rgba(148,163,184,0.1);"></span>
          <span class="cal-swatch" style="background:rgba(56,189,248,0.38);"></span>
          <span class="cal-swatch" style="background:rgba(56,189,248,0.78);"></span>
          <span class="cal-swatch" style="background:#F59E0B;"></span>
          <span>多科大考</span>
        </div>
      </div>
      <div id="calendarHeatmapWrap"></div>
    </div>

    <div class="card reveal">
      <h3 class="card-title">月度实战频次脉冲</h3>
      <p class="card-desc">金色柱体标注单月 ≥ 10 场的高强度拉练月份。</p>
      <div class="chart-box" id="monthlyBarChart"></div>
    </div>
  </section>

  <!-- SECTION 6: KNOWLEDGE POINTS -->
  <section class="section" id="sec-kp">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 05 · KNOWLEDGE ANATOMY</div>
        <h2 class="section-title">知识点深度解剖 · 宿敌与攻克进化史</h2>
        <p class="section-sub" id="kpSectionSub"></p>
      </div>
    </div>

    <div class="card reveal" style="margin-bottom:20px;">
      <h3 class="card-title">各主修学科知识点掌握度总览</h3>
      <p class="card-desc">基于全部「知识点掌握」追踪记录的真实加权平均掌握率。</p>
      <div id="kpSubMasteryGrid" class="stat-strip" style="margin-bottom:0;"></div>
    </div>

    <div class="grid-2" style="margin-bottom:20px;">
      <div class="card reveal">
        <h3 class="card-title">攻克进化史 · 从薄弱到掌控</h3>
        <p class="card-desc">追踪出现 ≥ 4 次的知识点，对比前半程（粉点）与后半程（绿点）掌握率跃升幅度。</p>
        <div class="chart-box" id="conqueredChart"></div>
      </div>

      <div class="card reveal">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
          <div>
            <h3 class="card-title">三年宿敌知识点榜</h3>
            <p class="card-desc" style="margin-bottom:0;">高频出现且多次掌握率偏低的硬骨头清单。</p>
          </div>
          <div class="seg-bar" id="nemesisFilterBar"></div>
        </div>
        <div class="kp-list" id="nemesisList"></div>
      </div>
    </div>

    <div class="card reveal" id="lossTierCard">
      <div class="grid-asymmetric" style="align-items:center;">
        <div>
          <h3 class="card-title">失分难度分层 · 细心盲区 vs 压轴挑战</h3>
          <p class="card-desc">结合每道错题对应的「班级平均得分率」，区分哪些是本可稳拿的细节分，哪些是真正高难度的压轴攻坚题。</p>
          <div id="lossTierStats" class="chip-row" style="margin-bottom:16px;"></div>
          <div id="easyLossList" class="kp-list" style="max-height:220px;"></div>
        </div>
        <div class="chart-box" id="lossDonutChart"></div>
      </div>
    </div>
  </section>

  <!-- SECTION 7: HIGHLIGHTS & EASTER EGGS -->
  <section class="section" id="sec-highlights">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 06 · HALL OF FAME &amp; QUIRKS</div>
        <h2 class="section-title">高光荣誉殿堂 &amp; 趣味反差彩蛋</h2>
        <p class="section-sub">不止有高分与勋章，还有藏在数据缝隙里的惊喜反转与青春彩蛋。</p>
      </div>
    </div>

    <div class="badge-grid reveal" id="badgesGrid"></div>

    <div class="card reveal" style="margin-bottom:20px;">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;margin-bottom:14px;">
        <div>
          <h3 class="card-title" id="hallTitle">满分殿堂 · 100% 精准命中时刻</h3>
          <p class="card-desc" style="margin-bottom:0;">记录每一次交出满分的闪耀答卷（若无满分则自动展示各科历史最高分名人堂）。</p>
        </div>
        <div class="seg-bar" id="hallFilterBar">
          <button class="seg-btn active" data-hall="all" type="button">全部记录</button>
          <button class="seg-btn" data-hall="full" type="button">仅完整卷</button>
        </div>
      </div>
      <div class="hall-grid" id="hallGrid"></div>
    </div>

    <div class="grid-3 reveal" id="easterEggCards"></div>
  </section>

  <!-- SECTION 8: FULL ARCHIVE -->
  <section class="section" id="sec-archive">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">CHAPTER 07 · COMPLETE ARCHIVE</div>
        <h2 class="section-title">全量成绩档案馆</h2>
        <p class="section-sub">点击任意一行即可展开该场考试的单科细目与赋分对比，支持关键词、学年、类别与学科即时检索。</p>
      </div>
      <div class="chip chip-cyan tabular" id="archiveCountBadge"></div>
    </div>

    <div class="card reveal">
      <div class="filter-toolbar">
        <input class="search-input" id="archiveSearch" type="search" placeholder="搜索考试名称、日期（如 期中 / 联考 / 2025-11）..." />
        <select class="select-input" id="archiveYearFilter"><option value="">全部学年</option></select>
        <select class="select-input" id="archiveCatFilter">
          <option value="">全部类别</option>
          <option value="multi_major">多科大考</option>
          <option value="combo_practice">组合联练</option>
          <option value="single_full">单科完整卷</option>
          <option value="single_mini">小题与专项</option>
        </select>
        <select class="select-input" id="archiveSubFilter"><option value="">全部学科</option></select>
      </div>
      <p class="mobile-scroll-hint">← 左右滑动表格可查看完整得分率与真实位次列 →</p>
      <div class="table-wrap">
        <table class="archive-table">
          <thead>
            <tr>
              <th>日期</th>
              <th>学年</th>
              <th>考试名称</th>
              <th>类别</th>
              <th>总分 / 满分</th>
              <th>得分率</th>
              <th>真实位次 (A1~E)</th>
            </tr>
          </thead>
          <tbody id="archiveTbody"></tbody>
        </table>
      </div>
      <div style="text-align:center;margin-top:16px;">
        <button class="btn" id="archiveLoadMore" type="button">展开更多记录</button>
      </div>
    </div>
  </section>

  <!-- SECTION 9: POSTER STUDIO -->
  <section class="section" id="sec-poster">
    <div class="section-head reveal">
      <div>
        <div class="section-eyebrow">EPILOGUE · KEEPSAKE STUDIO</div>
        <h2 class="section-title">专属纪念海报工坊</h2>
        <p class="section-sub">纯浏览器本地 Canvas 高清渲染，零网络依赖，一键保存你的专属三年星轨总结卡片。</p>
      </div>
    </div>

    <div class="card reveal">
      <div class="poster-studio">
        <div class="poster-preview-wrap">
          <canvas id="posterCanvas" width="1080" height="1920"></canvas>
        </div>
        <div>
          <div class="chip chip-gold" style="margin-bottom:12px;">✦ 离线高清 PNG · 随时珍藏分享</div>
          <h3 style="margin:0 0 10px;font-size:24px;font-weight:700;" id="posterHeading">把这段旅程装进一张星轨卡片</h3>
          <p style="margin:0 0 20px;font-size:14px;color:var(--text-secondary);line-height:1.75;" id="posterIntro">
            浓缩了你的跨度天数、实战场次、人格称号、主修学科六边形雷达与个人峰值瞬间。支持一键切换竖版或横版构图，并可直接在下方微调署名昵称或隐藏校名后实时重绘。
          </p>

          <div style="display:flex;flex-direction:column;gap:14px;margin-bottom:22px;">
            <div>
              <label style="display:block;font-size:12px;color:var(--text-secondary);margin-bottom:6px;">海报版式</label>
              <div class="seg-bar" id="posterLayoutBar">
                <button class="seg-btn active" data-layout="portrait" type="button">9:16 竖版（1080×1920）</button>
                <button class="seg-btn" data-layout="landscape" type="button">16:9 横版（1600×900）</button>
              </div>
            </div>
            <div style="display:flex;flex-wrap:wrap;gap:10px;align-items:center;">
              <input class="search-input" id="posterNameInput" type="text" placeholder="自定义海报署名..." style="max-width:260px;" />
              <label style="display:inline-flex;align-items:center;gap:6px;font-size:13px;color:var(--text-secondary);cursor:pointer;">
                <input type="checkbox" id="posterHideSchool" style="accent-color:var(--cyan);" />
                隐藏学校名
              </label>
            </div>
          </div>

          <div class="poster-actions" style="display:flex;flex-wrap:wrap;gap:12px;">
            <button class="btn btn-gold" id="btnDownloadPoster" type="button">下载高清 PNG 海报</button>
            <button class="btn btn-primary" id="btnPrintBottom" type="button">保存 / 打印完整 PDF</button>
          </div>
        </div>
      </div>
    </div>
  </section>

  <footer class="footer">
    <p id="footerMeta" style="margin:0 0 6px;"></p>
    <p style="margin:0;">愿每一次提笔与沉淀，都化作走向远方的底气。</p>
  </footer>
</main>

<!-- Floating Tooltip -->
<div class="floating-tooltip" id="tooltip" role="tooltip"></div>

<!-- Methodology Modal -->
<div class="modal-backdrop" id="methodModal" aria-hidden="true">
  <div class="modal-panel">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;">
      <h3 style="margin:0;font-size:19px;">数据清洗与统计口径透明说明</h3>
      <button class="btn" id="btnCloseModal" type="button" style="padding:5px 12px;">关闭</button>
    </div>
    <div id="methodModalBody" style="font-size:13.5px;color:var(--text-secondary);line-height:1.8;"></div>
  </div>
</div>

<script>
window.__REPORT_DATA__ = __REPORT_JSON__;
</script>
<script>
__APP_SCRIPT__
</script>
</body>
</html>
"""


APP_SCRIPT = r"""
(function () {
  "use strict";
  const D = window.__REPORT_DATA__;
  if (!D) return;

  const REDUCED_MOTION = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  /* ---------- Utilities ---------- */
  function esc(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function fmtNum(v, digits = 1) {
    if (v == null || Number.isNaN(Number(v))) return "-";
    const n = Number(v);
    return Math.abs(n - Math.round(n)) < 1e-6 ? String(Math.round(n)) : n.toFixed(digits);
  }

  function fmtSigned(v, suffix = "") {
    if (v == null || Number.isNaN(Number(v))) return "-";
    const n = Number(v);
    const sign = n > 0 ? "+" : "";
    return sign + fmtNum(n) + suffix;
  }

  function shortDate(d) {
    if (!d) return "";
    return d.length >= 10 ? d.slice(2, 10).replace(/-/g, ".") : d;
  }

  function catLabel(cat) {
    const map = {
      multi_major: { text: "多科大考", cls: "chip-gold" },
      combo_practice: { text: "组合联练", cls: "chip-violet" },
      single_full: { text: "完整单科", cls: "chip-cyan" },
      single_mini: { text: "小题专项", cls: "" },
    };
    return map[cat] || { text: cat || "检测", cls: "" };
  }

  /* Smooth cubic bezier path through points */
  function smoothPath(pts) {
    if (!pts.length) return "";
    if (pts.length === 1) return `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
    let d = `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
    for (let i = 0; i < pts.length - 1; i++) {
      const p0 = pts[Math.max(0, i - 1)];
      const p1 = pts[i];
      const p2 = pts[i + 1];
      const p3 = pts[Math.min(pts.length - 1, i + 2)];
      const cp1x = p1.x + (p2.x - p0.x) / 6;
      const cp1y = p1.y + (p2.y - p0.y) / 6;
      const cp2x = p2.x - (p3.x - p1.x) / 6;
      const cp2y = p2.y - (p3.y - p1.y) / 6;
      d += ` C ${cp1x.toFixed(1)} ${cp1y.toFixed(1)}, ${cp2x.toFixed(1)} ${cp2y.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
    }
    return d;
  }

  /* ---------- Floating Tooltip ---------- */
  const tipEl = document.getElementById("tooltip");
  let tipVisible = false;

  function showTip(evt, html) {
    tipEl.innerHTML = html;
    tipEl.classList.add("show");
    tipVisible = true;
    positionTip(evt);
  }

  function positionTip(evt) {
    if (!tipVisible) return;
    const pad = 16;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const rect = tipEl.getBoundingClientRect();
    let x = evt.clientX + 16;
    let y = evt.clientY - rect.height / 2;
    if (x + rect.width + pad > vw) x = evt.clientX - rect.width - 16;
    if (x < pad) x = pad;
    if (y + rect.height + pad > vh) y = vh - rect.height - pad;
    if (y < pad) y = pad;
    tipEl.style.left = x + "px";
    tipEl.style.top = y + "px";
  }

  function hideTip() {
    tipVisible = false;
    tipEl.classList.remove("show");
  }

  function bindTooltip(el, htmlFn) {
    el.addEventListener("mouseenter", (e) => showTip(e, htmlFn()));
    el.addEventListener("mousemove", positionTip);
    el.addEventListener("mouseleave", hideTip);
  }

  /* ---------- 1. Hero & Persona ---------- */
  function renderHero() {
    const m = D.meta;
    const h = D.hero;
    const p = D.persona;

    const schoolPrefix = m.school ? `${m.school} · ` : "";
    document.getElementById("navBrandText").textContent = `${schoolPrefix}星轨年鉴`;
    document.getElementById("heroEyebrow").textContent =
      `${schoolPrefix}${m.cohort} · ${m.combo_name}方向 · ${m.year_span_text}`;
    document.getElementById("heroTitle").textContent = `跨越 ${h.span_days} 天的成绩星轨`;
    document.getElementById("heroLead").textContent =
      `从 ${m.start_date} 到 ${m.end_date}，${h.exam_count} 场有效考试、${h.paper_count} 科次落笔答卷与 ${h.kp_count.toLocaleString()} 条知识点诊断记录——每一道弧线，都是你认真走过高中岁月的真实刻度。`;

    const kpis = [
      {
        label: "时间跨度",
        badge: m.year_span_text,
        value: h.span_days,
        unit: "天",
        foot: `${m.start_date} → ${m.end_date}`,
        color: "var(--cyan)",
      },
      {
        label: "有效考试",
        badge: `多科大考 ${h.major_count} 场`,
        value: h.exam_count,
        unit: "场",
        foot: `峰值单月 ${h.busiest_month}（${h.busiest_month_count} 场）`,
        color: "var(--indigo)",
      },
      {
        label: "完整答卷",
        badge: `含满分 ${h.full_score_count} 次`,
        value: D.cleaning.full_paper_count,
        unit: "份",
        foot: `总计 ${h.paper_count} 科次（含 ${D.cleaning.mini_paper_count} 次专项练）`,
        color: "var(--gold-soft)",
      },
      {
        label: "知识点印记",
        badge: `攻克 ${D.kp.conquered.length} 项`,
        value: h.kp_count,
        unit: "条",
        foot: `覆盖 ${D.kp.unique_kp_count} 个独立知识点`,
        color: "var(--emerald)",
      },
    ];

    const kpiWrap = document.getElementById("heroKpis");
    kpiWrap.innerHTML = kpis
      .map(
        (k, i) => `
      <div class="kpi-card">
        <div class="kpi-label">
          <span>${esc(k.label)}</span>
          <span style="color:${k.color};font-weight:600;">${esc(k.badge)}</span>
        </div>
        <div class="kpi-val tabular" style="color:${k.color};">
          <span class="count-up" data-target="${k.value}">${REDUCED_MOTION ? k.value.toLocaleString() : "0"}</span><span class="unit">${esc(k.unit)}</span>
        </div>
        <div class="kpi-foot">${esc(k.foot)}</div>
      </div>`
      )
      .join("");

    // Smooth count-up
    if (!REDUCED_MOTION) {
      document.querySelectorAll(".count-up").forEach((el) => {
        const target = Number(el.dataset.target || 0);
        const start = performance.now();
        const dur = 900;
        function tick(now) {
          const t = Math.min(1, (now - start) / dur);
          const eased = 1 - Math.pow(1 - t, 3);
          el.textContent = Math.round(target * eased).toLocaleString();
          if (t < 1) requestAnimationFrame(tick);
        }
        requestAnimationFrame(tick);
      });
    }

    const peak = h.peak_major;
    const peakHtml = peak
      ? `<div class="persona-peak">
          <div class="persona-peak-lbl">✦ 大考个人巅峰记录</div>
          <div class="persona-peak-score tabular">${fmtNum(peak.p6_score || peak.total_final)}<span style="font-size:14px;font-weight:500;color:var(--text-secondary);"> / ${fmtNum(peak.p6_full || peak.total_full)}</span></div>
          <div class="persona-peak-meta">${esc(peak.name)}</div>
          <div class="persona-peak-meta">${esc(peak.date)} · 得分率 ${peak.p6_rate || peak.rate}%${peak.has_true_rank ? ` · ${peak.grade_level} 前${peak.grade_pct}%` : ""}</div>
        </div>`
      : "";

    document.getElementById("personaCard").innerHTML = `
      <div class="persona-emblem" aria-hidden="true">
        <svg width="46" height="46" viewBox="0 0 48 48" fill="none">
          <circle cx="24" cy="24" r="19" stroke="url(#peG)" stroke-width="1.6" stroke-dasharray="4 3" />
          <path d="M24 7L27.5 19.5L40 24L27.5 28.5L24 41L20.5 28.5L8 24L20.5 19.5L24 7Z" fill="url(#peG)" opacity="0.92" />
          <defs><linearGradient id="peG" x1="6" y1="6" x2="42" y2="42"><stop stop-color="#7DD3FC"/><stop offset="0.55" stop-color="#A78BFA"/><stop offset="1" stop-color="#FBBF24"/></linearGradient></defs>
        </svg>
      </div>
      <div>
        <div class="persona-kicker">ANNUAL ARCHETYPE · 专属星轨人格</div>
        <h2 class="persona-name grad-text">${esc(p.title)}</h2>
        <div class="persona-sub">${esc(p.subtitle)}</div>
        <p class="persona-desc">${esc(p.desc)}</p>
        <div class="chip-row">
          ${p.tags.map((t, idx) => `<span class="chip ${idx === 0 ? "chip-cyan" : idx === 1 ? "chip-gold" : "chip-violet"}">${esc(t)}</span>`).join("")}
        </div>
      </div>
      ${peakHtml}
    `;
  }

  /* ---------- 2A. Major Exam 3-Year Line Chart ---------- */
  let majorMode = "p6_score";
  let showRawLine = true;

  function renderMajorLineChart() {
    const wrap = document.getElementById("majorLineChart");
    const list = D.major_series || [];
    if (!list.length) {
      wrap.innerHTML = `<p style="color:var(--text-muted);text-align:center;padding:36px 0;">暂无多科大考数据</p>`;
      return;
    }

    const titleEl = document.getElementById("majorChartTitle");
    const descEl = document.getElementById("majorChartDesc");
    if (majorMode === "p6_score") {
      titleEl.textContent = "历次多科大考成长星轨（主修6科同口径折算分）";
      descEl.textContent = "自动按主修选科同口径汇总，使高一全科与高二高三可在同一 750 分标尺下直观对比。";
    } else if (majorMode === "p6_rate") {
      titleEl.textContent = "历次多科大考成长星轨（主修6科得分率 %）";
      descEl.textContent = "以主修选科实际满分计算真实得分率，彻底消除不同满分体系干扰。";
    } else {
      titleEl.textContent = "历次多科大考成长星轨（全科综合得分率 %）";
      descEl.textContent = "按每次考试实际参考全部科目的总分与真实总满分计算。";
    }

    const W = 1080, H = 340;
    const pad = { l: 58, r: 28, t: 34, b: 56 };
    const cw = W - pad.l - pad.r;
    const ch = H - pad.t - pad.b;

    const getVal = (m) => {
      if (majorMode === "p6_score") return m.p6_score != null ? m.p6_score : m.total_final;
      if (majorMode === "p6_rate") return m.p6_rate != null ? m.p6_rate : m.rate;
      return m.rate;
    };
    const getRawVal = (m) => {
      if (majorMode === "p6_score") {
        if (m.p6_score != null && m.total_full === m.p6_full && m.total_raw != null) return m.total_raw;
        if (m.p6_score != null && m.subjects) {
          const pSubs = new Set(D.meta.primary_subjects);
          const sumR = m.subjects.filter((s) => pSubs.has(s.subject)).reduce((a, s) => a + (s.raw != null ? s.raw : s.score || 0), 0);
          return sumR > 0 ? sumR : null;
        }
        return m.total_raw;
      }
      if (majorMode === "p6_rate" && m.p6_full) {
        const pSubs = new Set(D.meta.primary_subjects);
        const sumR = (m.subjects || []).filter((s) => pSubs.has(s.subject)).reduce((a, s) => a + (s.raw != null ? s.raw : s.score || 0), 0);
        return sumR > 0 ? (sumR / m.p6_full) * 100 : null;
      }
      if (m.total_raw != null && m.total_full) return (m.total_raw / m.total_full) * 100;
      return null;
    };

    const vals = list.map(getVal).filter((v) => v != null);
    const rawVals = showRawLine ? list.map(getRawVal).filter((v) => v != null) : [];
    const allV = vals.concat(rawVals);
    let minV = Math.min(...allV);
    let maxV = Math.max(...allV);
    const span = Math.max(maxV - minV, majorMode === "p6_score" ? 40 : 8);
    minV = Math.floor((minV - span * 0.16) / (majorMode === "p6_score" ? 10 : 2)) * (majorMode === "p6_score" ? 10 : 2);
    maxV = Math.ceil((maxV + span * 0.16) / (majorMode === "p6_score" ? 10 : 2)) * (majorMode === "p6_score" ? 10 : 2);
    if (majorMode !== "p6_score") {
      minV = Math.max(0, minV);
      maxV = Math.min(100, maxV);
    }

    const xOf = (i) => (list.length === 1 ? pad.l + cw / 2 : pad.l + (i / (list.length - 1)) * cw);
    const yOf = (v) => pad.t + ch - ((v - minV) / Math.max(1e-6, maxV - minV)) * ch;

    // Academic year background bands
    const gradeBands = [];
    list.forEach((m, i) => {
      const last = gradeBands[gradeBands.length - 1];
      if (!last || last.grade !== m.grade) gradeBands.push({ grade: m.grade, start: i, end: i });
      else last.end = i;
    });
    const bandColors = ["rgba(56,189,248,0.045)", "rgba(167,139,250,0.045)", "rgba(245,158,11,0.045)"];
    const bandTextColors = ["#7DD3FC", "#C4B5FD", "#FCD34D"];
    let bandsSvg = "";
    gradeBands.forEach((b, bi) => {
      const x1 = b.start === 0 ? pad.l : (xOf(b.start - 1) + xOf(b.start)) / 2;
      const x2 = b.end === list.length - 1 ? W - pad.r : (xOf(b.end) + xOf(b.end + 1)) / 2;
      bandsSvg += `<rect x="${x1.toFixed(1)}" y="${pad.t}" width="${Math.max(0, x2 - x1).toFixed(1)}" height="${ch}" fill="${bandColors[bi % 3]}" rx="6" />`;
      bandsSvg += `<text x="${((x1 + x2) / 2).toFixed(1)}" y="${pad.t + 16}" text-anchor="middle" fill="${bandTextColors[bi % 3]}" font-size="11.5" font-weight="600" opacity="0.85">${esc(b.grade)}</text>`;
    });

    // Horizontal grid lines
    const ticks = 5;
    let gridSvg = "";
    for (let t = 0; t <= ticks; t++) {
      const v = minV + ((maxV - minV) * t) / ticks;
      const y = yOf(v);
      gridSvg += `<line x1="${pad.l}" y1="${y.toFixed(1)}" x2="${W - pad.r}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.11)" stroke-dasharray="${t === 0 ? "" : "3 5"}" />`;
      gridSvg += `<text x="${pad.l - 10}" y="${(y + 4).toFixed(1)}" text-anchor="end" fill="#64748B" font-size="11.5" class="tabular">${majorMode === "p6_score" ? Math.round(v) : v.toFixed(0) + "%"}</text>`;
    }

    const pts = list.map((m, i) => ({ x: xOf(i), y: yOf(getVal(m)), m, v: getVal(m) }));
    const rawPts = list.map((m, i) => ({ x: xOf(i), y: yOf(getRawVal(m) ?? getVal(m)), rv: getRawVal(m) }));
    const lineD = smoothPath(pts);
    const areaD = `${lineD} L ${pts[pts.length - 1].x.toFixed(1)} ${(pad.t + ch).toFixed(1)} L ${pts[0].x.toFixed(1)} ${(pad.t + ch).toFixed(1)} Z`;
    const rawLineD = showRawLine ? smoothPath(rawPts) : "";

    // Find peak point
    const peakPt = pts.reduce((best, p) => (p.v > best.v ? p : best), pts[0]);

    // X-axis date labels (pixel-distance guarded so labels never collide)
    const minLabelGap = 72;
    const pickedIdx = [];
    let lastLx = -Infinity;
    pts.forEach((p, i) => {
      if (i === 0 || p.x - lastLx >= minLabelGap) {
        pickedIdx.push(i);
        lastLx = p.x;
      }
    });
    const lastIdx = pts.length - 1;
    if (lastIdx > 0 && pickedIdx[pickedIdx.length - 1] !== lastIdx) {
      if (pts[lastIdx].x - pts[pickedIdx[pickedIdx.length - 1]].x < 64) {
        pickedIdx.pop();
      }
      pickedIdx.push(lastIdx);
    }
    let xLabels = "";
    pickedIdx.forEach((i) => {
      const p = pts[i];
      const anchor = i === 0 ? "start" : i === lastIdx ? "end" : "middle";
      xLabels += `<text x="${p.x.toFixed(1)}" y="${H - 22}" text-anchor="${anchor}" fill="#64748B" font-size="11" class="tabular">${esc(shortDate(p.m.date))}</text>`;
    });

    let nodesSvg = "";
    pts.forEach((p, i) => {
      const isPeak = p === peakPt;
      const fill = isPeak ? "#FBBF24" : p.m.has_true_rank ? "#34D399" : "#38BDF8";
      const r = isPeak ? 6 : 4.2;
      if (isPeak) {
        nodesSvg += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="12" fill="rgba(251,191,36,0.18)" />`;
        nodesSvg += `<text x="${p.x.toFixed(1)}" y="${(p.y - 14).toFixed(1)}" text-anchor="middle" fill="#FDE68A" font-size="11.5" font-weight="700" class="tabular">${majorMode === "p6_score" ? fmtNum(p.v) : p.v.toFixed(1) + "%"}</text>`;
      }
      nodesSvg += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="${r}" fill="${fill}" stroke="#060B1A" stroke-width="2" />`;
      nodesSvg += `<circle class="major-hit" data-idx="${i}" cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="16" fill="transparent" style="cursor:pointer;" />`;
    });

    wrap.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="历次多科大考成长曲线">
        <defs>
          <linearGradient id="majorAreaG" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stop-color="#38BDF8" stop-opacity="0.28" />
            <stop offset="100%" stop-color="#38BDF8" stop-opacity="0.0" />
          </linearGradient>
          <linearGradient id="majorStrokeG" x1="0" y1="0" x2="1" y2="0">
            <stop offset="0%" stop-color="#38BDF8" />
            <stop offset="55%" stop-color="#818CF8" />
            <stop offset="100%" stop-color="#FBBF24" />
          </linearGradient>
        </defs>
        ${bandsSvg}
        ${gridSvg}
        <path d="${areaD}" fill="url(#majorAreaG)" />
        ${showRawLine ? `<path d="${rawLineD}" fill="none" stroke="rgba(148,163,184,0.45)" stroke-width="1.6" stroke-dasharray="4 4" />` : ""}
        <path d="${lineD}" fill="none" stroke="url(#majorStrokeG)" stroke-width="2.8" stroke-linecap="round" />
        ${xLabels}
        ${nodesSvg}
      </svg>
    `;

    wrap.querySelectorAll(".major-hit").forEach((el) => {
      const idx = Number(el.dataset.idx);
      const m = list[idx];
      bindTooltip(el, () => {
        const subsHtml = (m.subjects || [])
          .map(
            (s) =>
              `<div class="tt-sub-pill"><span style="color:${s.color};">${esc(s.short)}</span><strong class="tabular">${fmtNum(s.score)}</strong></div>`
          )
          .join("");
        const bonusTxt = m.bonus > 0 ? `<span style="color:#34D399;">+${fmtNum(m.bonus)}</span>` : fmtNum(m.bonus);
        const rankRow = m.has_true_rank
          ? `<div class="tt-row"><span>真实年段位次</span><strong style="color:#FDE68A;">${esc(m.grade_level)} · 前${m.grade_pct}% (#${m.grade_rank}/${m.grade_total})</strong></div>`
          : "";
        return `
          <div class="tt-date">${esc(m.date)} · ${esc(m.grade)} · ${m.subject_count}科</div>
          <div class="tt-title">${esc(m.name)}</div>
          <div class="tt-row"><span>最终总分</span><strong class="tabular">${fmtNum(m.total_final)} / ${fmtNum(m.total_full)} (${m.rate}%)</strong></div>
          ${m.p6_score != null && m.subject_count > D.meta.primary_subjects.length ? `<div class="tt-row"><span>主修6科折算</span><strong class="tabular">${fmtNum(m.p6_score)} / ${fmtNum(m.p6_full)} (${m.p6_rate}%)</strong></div>` : ""}
          ${m.total_raw != null && Math.abs(m.bonus) > 0.1 ? `<div class="tt-row"><span>原始分 / 赋分增益</span><strong class="tabular">${fmtNum(m.total_raw)} / ${bonusTxt}</strong></div>` : ""}
          ${rankRow}
          <div class="tt-subs">${subsHtml}</div>
        `;
      });
    });
  }

  /* ---------- 2B. Subject Radar Chart ---------- */
  let radarSelection = "all";

  function renderRadarChart() {
    const subs = D.subject_stats || [];
    const wrap = document.getElementById("radarChart");
    if (subs.length < 3) {
      wrap.innerHTML = `<p style="color:var(--text-muted);text-align:center;padding:30px 0;">主修学科不足 3 科，无法绘制雷达图</p>`;
      return;
    }

    const W = 440, H = 340, cx = 220, cy = 172, R = 118;
    const years = D.meta.years;
    const gMap = D.meta.grade_map;
    const yrColors = ["#38BDF8", "#A78BFA", "#FBBF24", "#34D399"];

    // Dynamic radial floor so differences are expressive
    let minVal = 100;
    subs.forEach((s) => {
      Object.values(s.yearly_rates || {}).forEach((v) => {
        if (v != null && v < minVal) minVal = v;
      });
      if (s.avg_rate < minVal) minVal = s.avg_rate;
    });
    const floor = Math.max(0, Math.floor((minVal - 12) / 10) * 10);
    const ceil = 100;
    const n = subs.length;
    const angle = (i) => -Math.PI / 2 + (i * 2 * Math.PI) / n;
    const pt = (i, val) => {
      const ratio = Math.max(0.05, Math.min(1, (val - floor) / Math.max(1, ceil - floor)));
      const a = angle(i);
      return { x: cx + Math.cos(a) * R * ratio, y: cy + Math.sin(a) * R * ratio };
    };

    // Grid rings
    let ringsSvg = "";
    const levels = 4;
    for (let l = 1; l <= levels; l++) {
      const val = floor + ((ceil - floor) * l) / levels;
      const polyPts = subs.map((_, i) => {
        const p = pt(i, val);
        return `${p.x.toFixed(1)},${p.y.toFixed(1)}`;
      }).join(" ");
      ringsSvg += `<polygon points="${polyPts}" fill="none" stroke="rgba(148,163,184,0.14)" stroke-dasharray="${l === levels ? "" : "3 4"}" />`;
      ringsSvg += `<text x="${cx + 4}" y="${(cy - (R * l) / levels + 4).toFixed(1)}" fill="#64748B" font-size="10" class="tabular">${Math.round(val)}%</text>`;
    }

    // Spokes & Labels
    let spokesSvg = "";
    subs.forEach((s, i) => {
      const outer = pt(i, ceil);
      const a = angle(i);
      const lx = cx + Math.cos(a) * (R + 24);
      const ly = cy + Math.sin(a) * (R + 20);
      spokesSvg += `<line x1="${cx}" y1="${cy}" x2="${outer.x.toFixed(1)}" y2="${outer.y.toFixed(1)}" stroke="rgba(148,163,184,0.14)" />`;
      spokesSvg += `<text x="${lx.toFixed(1)}" y="${(ly + 4).toFixed(1)}" text-anchor="middle" fill="#E2E8F0" font-size="12.5" font-weight="600">${esc(s.short)}</text>`;
    });

    // Polygons per selected year(s)
    const activeYears = radarSelection === "all" ? years : [radarSelection];
    let polysSvg = "";
    let legendSvg = "";
    activeYears.forEach((yr) => {
      const yi = years.indexOf(yr);
      const col = yrColors[yi % yrColors.length];
      const polyPts = subs.map((s, i) => {
        const v = (s.yearly_rates && s.yearly_rates[yr] != null) ? s.yearly_rates[yr] : s.avg_rate;
        return pt(i, v);
      });
      const ptStr = polyPts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
      polysSvg += `<polygon points="${ptStr}" fill="${col}" fill-opacity="${radarSelection === "all" ? "0.14" : "0.24"}" stroke="${col}" stroke-width="2.2" />`;
      polyPts.forEach((p, i) => {
        const v = (subs[i].yearly_rates && subs[i].yearly_rates[yr] != null) ? subs[i].yearly_rates[yr] : subs[i].avg_rate;
        polysSvg += `<circle class="radar-hit" data-sub="${i}" data-yr="${esc(yr)}" data-val="${v}" cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4.2" fill="${col}" stroke="#060B1A" stroke-width="1.5" style="cursor:pointer;" />`;
      });
    });

    const legStartX = W / 2 - (activeYears.length * 64) / 2;
    activeYears.forEach((yr, idx) => {
      const yi = years.indexOf(yr);
      const col = yrColors[yi % yrColors.length];
      const x = legStartX + idx * 68;
      legendSvg += `<circle cx="${x}" cy="${H - 12}" r="4" fill="${col}" />`;
      legendSvg += `<text x="${x + 9}" y="${H - 8}" fill="#94A3B8" font-size="11.5">${esc(gMap[yr] || yr)}</text>`;
    });

    wrap.innerHTML = `<svg viewBox="0 0 ${W} ${H}">${ringsSvg}${spokesSvg}${polysSvg}${legendSvg}</svg>`;

    wrap.querySelectorAll(".radar-hit").forEach((el) => {
      const s = subs[Number(el.dataset.sub)];
      bindTooltip(el, () => {
        const rows = years
          .map((yr) => {
            const v = s.yearly_rates ? s.yearly_rates[yr] : null;
            return `<div class="tt-row"><span>${esc(gMap[yr] || yr)} 均分率</span><strong class="tabular">${v != null ? v + "%" : "-"}</strong></div>`;
          })
          .join("");
        return `
          <div class="tt-date">主修学科画像</div>
          <div class="tt-title">${esc(s.subject)}（三年均分率 ${s.avg_rate}%）</div>
          ${rows}
          <div class="tt-row"><span>三年峰值</span><strong class="tabular" style="color:#FDE68A;">${fmtNum(s.peak_score)}/${fmtNum(s.peak_full)}</strong></div>
        `;
      });
    });
  }

  /* ---------- 2C. Stability Quadrant Chart ---------- */
  function renderQuadrantChart() {
    const subs = D.subject_stats || [];
    const wrap = document.getElementById("quadrantChart");
    if (!subs.length) return;

    const W = 460, H = 340;
    const pad = { l: 50, r: 28, t: 28, b: 44 };
    const cw = W - pad.l - pad.r;
    const ch = H - pad.t - pad.b;

    const avgRates = subs.map((s) => s.avg_rate);
    const stdRates = subs.map((s) => s.std_rate);
    const minX = Math.max(0, Math.floor((Math.min(...avgRates) - 6) / 5) * 5);
    const maxX = Math.min(100, Math.ceil((Math.max(...avgRates) + 5) / 5) * 5);
    const minY = Math.max(0, Math.floor(Math.min(...stdRates) - 2));
    const maxY = Math.ceil(Math.max(...stdRates) + 2.5);

    const medX = avgRates.reduce((a, b) => a + b, 0) / avgRates.length;
    const medY = stdRates.reduce((a, b) => a + b, 0) / stdRates.length;

    const xOf = (v) => pad.l + ((v - minX) / Math.max(1, maxX - minX)) * cw;
    // Lower std = higher up (steadier)
    const yOf = (v) => pad.t + ((v - minY) / Math.max(1, maxY - minY)) * ch;

    const mx = xOf(medX), my = yOf(medY);

    let bg = `
      <rect x="${mx.toFixed(1)}" y="${pad.t}" width="${Math.max(0, W - pad.r - mx).toFixed(1)}" height="${Math.max(0, my - pad.t).toFixed(1)}" fill="rgba(52,211,153,0.06)" rx="6" />
      <rect x="${pad.l}" y="${pad.t}" width="${Math.max(0, mx - pad.l).toFixed(1)}" height="${Math.max(0, my - pad.t).toFixed(1)}" fill="rgba(56,189,248,0.04)" rx="6" />
      <rect x="${mx.toFixed(1)}" y="${my.toFixed(1)}" width="${Math.max(0, W - pad.r - mx).toFixed(1)}" height="${Math.max(0, pad.t + ch - my).toFixed(1)}" fill="rgba(245,158,11,0.05)" rx="6" />
      <line x1="${mx.toFixed(1)}" y1="${pad.t}" x2="${mx.toFixed(1)}" y2="${pad.t + ch}" stroke="rgba(148,163,184,0.28)" stroke-dasharray="4 4" />
      <line x1="${pad.l}" y1="${my.toFixed(1)}" x2="${W - pad.r}" y2="${my.toFixed(1)}" stroke="rgba(148,163,184,0.28)" stroke-dasharray="4 4" />
      <text x="${W - pad.r - 8}" y="${pad.t + 16}" text-anchor="end" fill="#34D399" font-size="11" font-weight="600" opacity="0.85">定海神针区（高分且稳）</text>
      <text x="${pad.l + 8}" y="${pad.t + 16}" text-anchor="start" fill="#7DD3FC" font-size="11" opacity="0.75">稳健底盘区</text>
      <text x="${W - pad.r - 8}" y="${pad.t + ch - 8}" text-anchor="end" fill="#FBBF24" font-size="11" opacity="0.85">高能爆发区（上限极高）</text>
      <text x="${pad.l + 8}" y="${pad.t + ch - 8}" text-anchor="start" fill="#94A3B8" font-size="11" opacity="0.7">潜力成长区</text>
    `;

    // Axes
    bg += `
      <line x1="${pad.l}" y1="${pad.t + ch}" x2="${W - pad.r}" y2="${pad.t + ch}" stroke="rgba(148,163,184,0.22)" />
      <line x1="${pad.l}" y1="${pad.t}" x2="${pad.l}" y2="${pad.t + ch}" stroke="rgba(148,163,184,0.22)" />
      <text x="${pad.l + cw / 2}" y="${H - 10}" text-anchor="middle" fill="#64748B" font-size="11">完整卷平均得分率 (%) →</text>
      <text x="15" y="${pad.t + ch / 2}" text-anchor="middle" fill="#64748B" font-size="11" transform="rotate(-90 15 ${pad.t + ch / 2})">↑ 越稳健（波动标准差更小）</text>
      <text x="${pad.l}" y="${H - 26}" text-anchor="middle" fill="#64748B" font-size="10.5" class="tabular">${minX}%</text>
      <text x="${W - pad.r}" y="${H - 26}" text-anchor="end" fill="#64748B" font-size="10.5" class="tabular">${maxX}%</text>
      <text x="${pad.l - 8}" y="${pad.t + 8}" text-anchor="end" fill="#64748B" font-size="10.5" class="tabular">±${minY}%</text>
      <text x="${pad.l - 8}" y="${pad.t + ch}" text-anchor="end" fill="#64748B" font-size="10.5" class="tabular">±${maxY}%</text>
    `;

    // Precompute bubble geometry + collision-avoidant label placement across 8 candidate offsets
    const bubbles = subs.map((s, i) => ({
      s,
      i,
      x: xOf(s.avg_rate),
      y: yOf(s.std_rate),
      r: Math.max(9, Math.min(13.5, 7.5 + Math.sqrt(s.count) * 0.65)),
    }));
    const placedBoxes = [];
    const labelPlacements = bubbles.map((b) => {
      const bw = 36, bh = 16;
      const dist = b.r + 14;
      const cands = [
        { dx: 0, dy: -dist, anchor: "middle" },
        { dx: dist + 8, dy: 4, anchor: "start" },
        { dx: -dist - 8, dy: 4, anchor: "end" },
        { dx: 0, dy: dist + 6, anchor: "middle" },
        { dx: dist + 4, dy: -dist + 4, anchor: "start" },
        { dx: -dist - 4, dy: -dist + 4, anchor: "end" },
        { dx: dist + 4, dy: dist + 4, anchor: "start" },
        { dx: -dist - 4, dy: dist + 4, anchor: "end" },
      ];
      let best = cands[0], bestScore = -1e9;
      cands.forEach((c) => {
        const tx = b.x + c.dx;
        const ty = b.y + c.dy;
        const bx1 = c.anchor === "middle" ? tx - bw / 2 : c.anchor === "start" ? tx : tx - bw;
        const bx2 = bx1 + bw;
        const by1 = ty - bh + 3;
        const by2 = ty + 3;
        let score = 0;
        // Stay inside chart bounds & away from quadrant corner titles
        if (bx1 < pad.l + 4 || bx2 > W - pad.r - 4) score -= 500;
        if (by1 < pad.t + 22 || by2 > pad.t + ch - 20) score -= 500;
        // Penalize overlap with ANY bubble
        bubbles.forEach((ob) => {
          const cx = Math.max(bx1, Math.min(ob.x, bx2));
          const cy = Math.max(by1, Math.min(ob.y, by2));
          const d = Math.hypot(ob.x - cx, ob.y - cy);
          if (d < ob.r + 5) score -= 400 + (ob.r + 5 - d) * 20;
          else score += Math.min(d, 40) * 0.4;
        });
        // Penalize overlap with already-placed label boxes
        placedBoxes.forEach((pb) => {
          const ox = Math.max(0, Math.min(bx2, pb.x2) - Math.max(bx1, pb.x1) + 4);
          const oy = Math.max(0, Math.min(by2, pb.y2) - Math.max(by1, pb.y1) + 4);
          if (ox > 0 && oy > 0) score -= 600 + ox * oy;
        });
        if (score > bestScore) {
          bestScore = score;
          best = { tx, ty, anchor: c.anchor, x1: bx1, y1: by1, x2: bx2, y2: by2 };
        }
      });
      placedBoxes.push(best);
      return best;
    });

    let nodes = "";
    bubbles.forEach((b, idx) => {
      const lp = labelPlacements[idx];
      nodes += `<circle cx="${b.x.toFixed(1)}" cy="${b.y.toFixed(1)}" r="${(b.r + 4.5).toFixed(1)}" fill="${b.s.color}" opacity="0.14" />`;
      nodes += `<circle class="quad-hit" data-idx="${b.i}" cx="${b.x.toFixed(1)}" cy="${b.y.toFixed(1)}" r="${b.r.toFixed(1)}" fill="${b.s.color}" fill-opacity="0.86" stroke="#060B1A" stroke-width="2" style="cursor:pointer;" />`;
      nodes += `<text x="${lp.tx.toFixed(1)}" y="${lp.ty.toFixed(1)}" text-anchor="${lp.anchor}" fill="#F8FAFC" font-size="11.5" font-weight="700" pointer-events="none">${esc(b.s.short)}</text>`;
    });

    wrap.innerHTML = `<svg viewBox="0 0 ${W} ${H}">${bg}${nodes}</svg>`;

    wrap.querySelectorAll(".quad-hit").forEach((el) => {
      const s = subs[Number(el.dataset.idx)];
      bindTooltip(el, () => `
        <div class="tt-date">${s.count} 份完整答卷统计</div>
        <div class="tt-title">${esc(s.subject)} 稳定性画像</div>
        <div class="tt-row"><span>三年平均得分率</span><strong class="tabular">${s.avg_rate}%</strong></div>
        <div class="tt-row"><span>波动标准差</span><strong class="tabular">±${s.std_rate}%</strong></div>
        <div class="tt-row"><span>历史最高分</span><strong class="tabular" style="color:#FDE68A;">${fmtNum(s.peak_score)} / ${fmtNum(s.peak_full)}</strong></div>
        <div class="tt-row"><span>满分次数</span><strong class="tabular">${s.full_score_count} 次</strong></div>
        <div class="tt-row"><span>后程较初期趋势</span><strong class="tabular">${fmtSigned(s.trend_delta, "%")}</strong></div>
      `);
    });
  }

  /* ---------- 2D. Single-Subject Full Paper River ---------- */
  let activeSubRiver = (D.meta.primary_subjects && D.meta.primary_subjects[0]) || "";

  function renderSubRiver() {
    const subs = D.subject_stats || [];
    const bar = document.getElementById("subRiverBar");
    if (!subs.length) return;
    if (!D.subject_series[activeSubRiver]) activeSubRiver = subs[0].subject;

    bar.innerHTML = subs
      .map(
        (s) =>
          `<button class="seg-btn ${s.subject === activeSubRiver ? "active" : ""}" data-sub="${esc(s.subject)}" type="button">${esc(s.short)}</button>`
      )
      .join("");
    bar.querySelectorAll(".seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        activeSubRiver = b.dataset.sub;
        renderSubRiver();
      });
    });

    const stat = subs.find((s) => s.subject === activeSubRiver);
    const ptsRaw = D.subject_series[activeSubRiver] || [];
    const metaWrap = document.getElementById("subRiverMeta");
    if (stat) {
      metaWrap.innerHTML = `
        <span class="chip chip-cyan tabular">完整卷 ${stat.count} 份</span>
        <span class="chip tabular">三年均分率 ${stat.avg_rate}%</span>
        <span class="chip chip-gold tabular">最高 ${fmtNum(stat.peak_score)}/${fmtNum(stat.peak_full)}（${esc(stat.peak_date)}）</span>
        <span class="chip tabular">波动 ±${stat.std_rate}%</span>
        ${stat.full_score_count > 0 ? `<span class="chip chip-emerald tabular">✦ 满分 ${stat.full_score_count} 次</span>` : ""}
      `;
    }

    const wrap = document.getElementById("subRiverChart");
    if (!ptsRaw.length) {
      wrap.innerHTML = `<p style="color:var(--text-muted);text-align:center;padding:24px;">暂无完整卷记录</p>`;
      return;
    }

    const W = 1080, H = 260;
    const pad = { l: 52, r: 24, t: 24, b: 42 };
    const cw = W - pad.l - pad.r;
    const ch = H - pad.t - pad.b;

    const rates = ptsRaw.map((p) => p.rate);
    const minY = Math.max(0, Math.floor((Math.min(...rates) - 6) / 10) * 10);
    const maxY = 100;
    const col = stat ? stat.color : "#38BDF8";

    const xOf = (i) => (ptsRaw.length === 1 ? pad.l + cw / 2 : pad.l + (i / (ptsRaw.length - 1)) * cw);
    const yOf = (v) => pad.t + ch - ((v - minY) / Math.max(1, maxY - minY)) * ch;

    // 5-point moving average
    const maPts = ptsRaw.map((_, i) => {
      const a = Math.max(0, i - 2);
      const b = Math.min(ptsRaw.length - 1, i + 2);
      let s = 0;
      for (let j = a; j <= b; j++) s += ptsRaw[j].rate;
      return { x: xOf(i), y: yOf(s / (b - a + 1)) };
    });

    let gridSvg = "";
    for (let t = 0; t <= 4; t++) {
      const v = minY + ((maxY - minY) * t) / 4;
      const y = yOf(v);
      gridSvg += `<line x1="${pad.l}" y1="${y.toFixed(1)}" x2="${W - pad.r}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.1)" stroke-dasharray="${t === 0 ? "" : "3 5"}" />`;
      gridSvg += `<text x="${pad.l - 10}" y="${(y + 4).toFixed(1)}" text-anchor="end" fill="#64748B" font-size="11" class="tabular">${Math.round(v)}%</text>`;
    }

    const rawPts = ptsRaw.map((p, i) => ({ x: xOf(i), y: yOf(p.rate), p }));
    const rawPath = rawPts.map((pt, i) => `${i === 0 ? "M" : "L"} ${pt.x.toFixed(1)} ${pt.y.toFixed(1)}`).join(" ");
    const maPath = smoothPath(maPts);

    const rPicked = [];
    let rLastX = -Infinity;
    rawPts.forEach((pt, i) => {
      if (i === 0 || pt.x - rLastX >= 74) {
        rPicked.push(i);
        rLastX = pt.x;
      }
    });
    const rLi = rawPts.length - 1;
    if (rLi > 0 && rPicked[rPicked.length - 1] !== rLi) {
      if (rawPts[rLi].x - rawPts[rPicked[rPicked.length - 1]].x < 64) rPicked.pop();
      rPicked.push(rLi);
    }
    const rPickSet = new Set(rPicked);
    let xTicks = "";
    let dots = "";
    rawPts.forEach((pt, i) => {
      if (rPickSet.has(i)) {
        const anc = i === 0 ? "start" : i === rLi ? "end" : "middle";
        xTicks += `<text x="${pt.x.toFixed(1)}" y="${H - 14}" text-anchor="${anc}" fill="#64748B" font-size="10.5" class="tabular">${esc(shortDate(pt.p.date))}</text>`;
      }
      const isFull = pt.p.rate >= 99.9;
      if (isFull) {
        dots += `<polygon points="${pt.x},${pt.y - 7} ${pt.x + 6},${pt.y} ${pt.x},${pt.y + 7} ${pt.x - 6},${pt.y}" fill="#FBBF24" stroke="#060B1A" stroke-width="1.5" />`;
      } else if (pt.p.is_major) {
        dots += `<circle cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="4.5" fill="${col}" stroke="#fff" stroke-width="1.6" />`;
      } else {
        dots += `<circle cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="2.7" fill="${col}" opacity="0.6" />`;
      }
      dots += `<circle class="river-hit" data-idx="${i}" cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="12" fill="transparent" style="cursor:pointer;" />`;
    });

    wrap.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}">
        ${gridSvg}
        <path d="${rawPath}" fill="none" stroke="${col}" stroke-width="1.2" opacity="0.32" />
        <path d="${maPath}" fill="none" stroke="${col}" stroke-width="2.6" stroke-linecap="round" />
        ${xTicks}
        ${dots}
      </svg>
    `;

    wrap.querySelectorAll(".river-hit").forEach((el) => {
      const p = ptsRaw[Number(el.dataset.idx)];
      bindTooltip(el, () => `
        <div class="tt-date">${esc(p.date)} · ${esc(p.grade)}${p.is_major ? " · 多科大考" : ""}</div>
        <div class="tt-title">${esc(p.exam)}</div>
        <div class="tt-row"><span>${esc(activeSubRiver)} 得分</span><strong class="tabular">${fmtNum(p.score)} / ${fmtNum(p.full)} (${p.rate}%)</strong></div>
        ${p.raw != null && Math.abs(p.score - p.raw) > 0.1 ? `<div class="tt-row"><span>原始卷面分</span><strong class="tabular">${fmtNum(p.raw)}</strong></div>` : ""}
        ${p.true_level ? `<div class="tt-row"><span>单科真实位次</span><strong style="color:#FDE68A;">${esc(p.true_level)} · 段#${p.true_rank}</strong></div>` : ""}
      `);
    });
  }

  /* ---------- 3. Year-by-Year Chronicles ---------- */
  let activeYearIdx = 0;
  let expandAllYears = false;

  function renderOneYearBlock(yr) {
    const bestSubTxt = yr.best_subject ? `${yr.best_subject.subject} ${yr.best_subject.avg_rate}%` : "-";
    const steadyTxt = yr.steadiest_subject ? `${yr.steadiest_subject.subject} (±${yr.steadiest_subject.std_rate}%)` : "-";

    const subBars = yr.subjects
      .slice()
      .sort((a, b) => (b.is_primary - a.is_primary) || (b.avg_rate - a.avg_rate))
      .map((s) => {
        const extraTag = !s.is_primary ? `<span class="chip" style="padding:1px 7px;font-size:10.5px;">全科阶段</span>` : "";
        return `
          <div class="sub-bar-item">
            <div class="sub-bar-top">
              <div class="sub-bar-name">
                <span class="sub-dot" style="background:${s.color};"></span>
                <span>${esc(s.subject)}</span>
                ${extraTag}
              </div>
              <div class="sub-bar-meta tabular">
                <strong style="color:#fff;">${s.avg_rate}%</strong> · ${s.count}卷 · 峰值 ${fmtNum(s.peak_score)}/${fmtNum(s.peak_full)}
              </div>
            </div>
            <div class="sub-track">
              <div class="sub-fill" style="width:${Math.min(100, s.avg_rate)}%;background:linear-gradient(90deg,${s.color},rgba(255,255,255,0.75));"></div>
            </div>
          </div>`;
      })
      .join("");

    // Mini major trend SVG for this year (clean sparse value labels + hoverable points)
    let miniMajorSvg = `<p style="color:var(--text-muted);font-size:13px;margin:8px 0;">本学年暂无多科大考序列</p>`;
    if (yr.majors && yr.majors.length) {
      const mW = 460, mH = 156, pL = 28, pR = 28, pT = 24, pB = 34;
      const mCw = mW - pL - pR, mCh = mH - pT - pB;
      const rs = yr.majors.map((m) => m.rate);
      const minR = Math.max(0, Math.floor((Math.min(...rs) - 5) / 5) * 5);
      const maxR = Math.min(100, Math.ceil((Math.max(...rs) + 4) / 5) * 5);
      const mx = (i) => (yr.majors.length === 1 ? pL + mCw / 2 : pL + (i / (yr.majors.length - 1)) * mCw);
      const my = (v) => pT + mCh - ((v - minR) / Math.max(1, maxR - minR)) * mCh;
      const pts = yr.majors.map((m, i) => ({ x: mx(i), y: my(m.rate), m }));
      const pathD = smoothPath(pts);

      // Select non-crowding X-axis labels
      const xPicked = [];
      let lastX = -Infinity;
      pts.forEach((pt, i) => {
        if (i === 0 || pt.x - lastX >= 68) {
          xPicked.push(i);
          lastX = pt.x;
        }
      });
      const li = pts.length - 1;
      if (li > 0 && xPicked[xPicked.length - 1] !== li) {
        if (pts[li].x - pts[xPicked[xPicked.length - 1]].x < 56) xPicked.pop();
        xPicked.push(li);
      }
      const xPickSet = new Set(xPicked);

      // Select clean percentage labels (all if <=5 exams, else only key extrema + endpoints with >=46px gap)
      const peakIdx = pts.reduce((bi, pt, i) => (pt.m.rate > pts[bi].m.rate ? i : bi), 0);
      const lowIdx = pts.reduce((bi, pt, i) => (pt.m.rate < pts[bi].m.rate ? i : bi), 0);
      const valLabelSet = new Set();
      if (pts.length <= 5) {
        pts.forEach((_, i) => valLabelSet.add(i));
      } else {
        const priority = [peakIdx, 0, li, lowIdx];
        const placedXs = [];
        priority.forEach((idx) => {
          if (valLabelSet.has(idx)) return;
          if (placedXs.every((px) => Math.abs(pts[idx].x - px) >= 48)) {
            valLabelSet.add(idx);
            placedXs.push(pts[idx].x);
          }
        });
      }

      miniMajorSvg = `
        <svg viewBox="0 0 ${mW} ${mH}">
          <line x1="${pL}" y1="${pT + mCh}" x2="${mW - pR}" y2="${pT + mCh}" stroke="rgba(148,163,184,0.16)" />
          <path d="${pathD}" fill="none" stroke="#38BDF8" stroke-width="2.4" stroke-linecap="round" />
          ${pts.map((pt, i) => {
            const isPeak = i === peakIdx;
            const anchor = i === 0 ? "start" : i === li ? "end" : "middle";
            const placeBelow = !isPeak && i === 0 && pts.length > 1 && pts[1].y < pt.y - 4 && pt.y < pT + mCh - 18;
            const lblY = placeBelow ? pt.y + 16 : pt.y - 10;
            return `
            <circle cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="${isPeak ? 5 : 3.8}" fill="${isPeak ? "#FBBF24" : "#38BDF8"}" stroke="#060B1A" stroke-width="1.5" />
            ${xPickSet.has(i) ? `<text x="${pt.x.toFixed(1)}" y="${mH - 12}" text-anchor="${anchor}" fill="#64748B" font-size="10" class="tabular">${esc(pt.m.date ? pt.m.date.slice(5) : "")}</text>` : ""}
            ${valLabelSet.has(i) ? `<text x="${pt.x.toFixed(1)}" y="${lblY.toFixed(1)}" text-anchor="${anchor}" fill="${isPeak ? "#FDE68A" : "#CBD5E1"}" font-size="10.5" font-weight="${isPeak ? "700" : "500"}" class="tabular">${pt.m.rate}%</text>` : ""}
            <circle class="yr-mini-hit" data-ykey="${esc(yr.year)}" data-midx="${i}" cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="13" fill="transparent" style="cursor:pointer;" />`;
          }).join("")}
        </svg>`;
    }

    const timelineHtml = (yr.milestones || [])
      .map(
        (ms) => `
      <div class="tl-item">
        <span class="tl-dot ${esc(ms.tone || "")}"></span>
        <div class="tl-meta">
          <span class="tabular">${esc(ms.date || "")}</span>
          <span class="chip" style="padding:1px 8px;font-size:11px;">${esc(ms.tag)}</span>
        </div>
        <div class="tl-title">${esc(ms.title)}</div>
        <div class="tl-desc">${esc(ms.desc)}</div>
      </div>`
      )
      .join("");

    return `
      <div class="card" style="margin-bottom:20px;">
        <div style="display:flex;justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:14px;margin-bottom:18px;">
          <div>
            <div style="display:flex;align-items:center;gap:10px;margin-bottom:6px;">
              <span class="chip chip-cyan">${esc(yr.year)}</span>
              <span class="chip chip-gold">${esc(yr.keyword)}</span>
            </div>
            <h3 style="margin:0 0 6px;font-size:24px;font-weight:800;">${esc(yr.grade)}年度总结</h3>
            <p style="margin:0;font-size:14px;color:var(--text-secondary);max-width:780px;">${esc(yr.summary)}</p>
          </div>
          ${yr.best_major ? `<div style="text-align:right;background:rgba(5,10,24,0.62);border:1px solid rgba(251,191,36,0.28);padding:12px 16px;border-radius:14px;">
            <div style="font-size:11.5px;color:var(--gold-soft);">本学年大考峰值</div>
            <div style="font-size:22px;font-weight:800;color:#fff;" class="tabular">${fmtNum(yr.best_major.total_final)} / ${fmtNum(yr.best_major.total_full)}</div>
            <div style="font-size:11.5px;color:var(--text-secondary);">${esc(yr.best_major.name)}</div>
          </div>` : ""}
        </div>

        <div class="stat-strip">
          <div class="mini-stat"><div class="mini-stat-lbl">有效考试 / 多科大考</div><div class="mini-stat-val tabular">${yr.exam_count} <span style="font-size:13px;color:var(--text-secondary);">场 / ${yr.major_count} 大考</span></div><div class="mini-stat-sub">完整答卷 ${yr.full_paper_count} 份</div></div>
          <div class="mini-stat"><div class="mini-stat-lbl">大考平均得分率</div><div class="mini-stat-val tabular" style="color:var(--cyan);">${yr.avg_major_rate != null ? yr.avg_major_rate + "%" : "-"}</div><div class="mini-stat-sub">最忙月份 ${esc(yr.busiest_month)}（${yr.busiest_month_count} 场）</div></div>
          <div class="mini-stat"><div class="mini-stat-lbl">领跑学科</div><div class="mini-stat-val" style="font-size:18px;color:var(--emerald);">${esc(bestSubTxt)}</div><div class="mini-stat-sub">最稳发挥：${esc(steadyTxt)}</div></div>
          <div class="mini-stat"><div class="mini-stat-lbl">年度满分时刻</div><div class="mini-stat-val tabular" style="color:var(--gold-soft);">${yr.full_score_count} <span style="font-size:13px;color:var(--text-secondary);">次</span></div><div class="mini-stat-sub">含专项练 ${yr.mini_paper_count} 份</div></div>
        </div>

        <div class="grid-2" style="margin-top:8px;">
          <div>
            <h4 style="margin:0 0 12px;font-size:15px;color:#E2E8F0;">本学年各科完整卷表现</h4>
            <div class="sub-bar-list">${subBars}</div>
          </div>
          <div>
            <h4 style="margin:0 0 8px;font-size:15px;color:#E2E8F0;">本学年大考得分率走势</h4>
            <div class="chart-box" style="margin-bottom:16px;">${miniMajorSvg}</div>
            <h4 style="margin:0 0 12px;font-size:15px;color:#E2E8F0;">年度里程碑时间轴</h4>
            <div class="timeline">${timelineHtml}</div>
          </div>
        </div>
      </div>`;
  }

  function renderYearlySection() {
    const yrs = D.yearly_reports || [];
    const tabsEl = document.getElementById("yearTabs");
    const contentEl = document.getElementById("yearlyContent");
    const toggleBtn = document.getElementById("btnToggleAllYears");

    tabsEl.style.display = expandAllYears ? "none" : "grid";
    toggleBtn.textContent = expandAllYears ? "切换回单年标签浏览" : "展开全部学年对比";

    tabsEl.innerHTML = yrs
      .map(
        (y, i) => `
      <button class="year-tab ${i === activeYearIdx ? "active" : ""}" data-yidx="${i}" type="button">
        <div class="yt-top">
          <span class="yt-grade">${esc(y.grade)}</span>
          <span class="yt-year tabular">${esc(y.year.replace("学年", ""))}</span>
        </div>
        <div class="yt-kw">${esc(y.keyword)}</div>
        <div style="font-size:11.5px;color:var(--text-muted);margin-top:6px;" class="tabular">${y.exam_count} 场考试 · ${y.major_count} 场大考 · ${y.full_score_count} 次满分</div>
      </button>`
      )
      .join("");

    tabsEl.querySelectorAll(".year-tab").forEach((btn) => {
      btn.addEventListener("click", () => {
        activeYearIdx = Number(btn.dataset.yidx);
        renderYearlySection();
      });
    });

    if (expandAllYears) {
      contentEl.innerHTML = yrs.map(renderOneYearBlock).join("");
    } else if (yrs[activeYearIdx]) {
      contentEl.innerHTML = renderOneYearBlock(yrs[activeYearIdx]);
    }

    contentEl.querySelectorAll(".yr-mini-hit").forEach((el) => {
      const yrObj = yrs.find((y) => y.year === el.dataset.ykey);
      const m = yrObj && yrObj.majors[Number(el.dataset.midx)];
      if (!m) return;
      bindTooltip(el, () => `
        <div class="tt-date">${esc(m.date)} · ${esc(m.grade)}</div>
        <div class="tt-title">${esc(m.name)}</div>
        <div class="tt-row"><span>总分 / 得分率</span><strong class="tabular">${fmtNum(m.total_final)}/${fmtNum(m.total_full)} (${m.rate}%)</strong></div>
        ${m.has_true_rank ? `<div class="tt-row"><span>真实年段位次</span><strong style="color:#FDE68A;">${esc(m.grade_level)} · 前${m.grade_pct}% (#${m.grade_rank})</strong></div>` : ""}
      `);
    });
  }

  /* ---------- 4. True Rank Report (A1~E) with Fallback ---------- */
  function renderTrueRankSection() {
    const majors = (D.true_rank && D.true_rank.majors) || [];
    const singles = (D.true_rank && D.true_rank.top_singles) || [];
    const stripEl = document.getElementById("trueRankStrip");
    const chartEl = document.getElementById("trueRankChart");
    const singlesEl = document.getElementById("trueRankSinglesWrap");
    const subEl = document.getElementById("trueRankSub");

    if (majors.length >= 2) {
      subEl.textContent = `仅采用智学网 A1~E 细分等级体系下的 ${majors.length} 场真实独立排位数据（已彻底剔除五等制伪百分位），清晰呈现年段与班级双轨跃迁。`;

      const bestM = majors.reduce((a, b) => (b.grade_pct < a.grade_pct ? b : a), majors[0]);
      const bestClass = majors.filter((m) => m.class_rank != null).reduce((a, b) => (!a || b.class_rank < a.class_rank ? b : a), null);
      const a1Count = singles.filter((s) => s.grade_level === "A1").length;
      const firstM = majors[0], lastM = majors[majors.length - 1];
      const rankGain = firstM.grade_rank && lastM.grade_rank ? firstM.grade_rank - lastM.grade_rank : null;

      stripEl.innerHTML = `
        <div class="mini-stat"><div class="mini-stat-lbl">最佳年段真实百分位</div><div class="mini-stat-val tabular" style="color:var(--gold-soft);">前 ${bestM.grade_pct}%</div><div class="mini-stat-sub">${esc(bestM.grade_level)} · ${esc(bestM.name)}</div></div>
        <div class="mini-stat"><div class="mini-stat-lbl">最佳年段估算排名</div><div class="mini-stat-val tabular" style="color:var(--cyan);">#${bestM.grade_rank} <span style="font-size:13px;color:var(--text-secondary);">/ ${bestM.grade_total}</span></div><div class="mini-stat-sub">${rankGain != null && rankGain > 0 ? `较首场细分大考前进 ${rankGain} 名` : `共 ${majors.length} 场细分大考`}</div></div>
        <div class="mini-stat"><div class="mini-stat-lbl">最佳班级位次</div><div class="mini-stat-val tabular" style="color:var(--violet);">${bestClass ? "#" + bestClass.class_rank : "-"} <span style="font-size:13px;color:var(--text-secondary);">${bestClass ? "/ " + bestClass.class_total : ""}</span></div><div class="mini-stat-sub">年段与班级双轨独立校准</div></div>
        <div class="mini-stat"><div class="mini-stat-lbl">单科 A1 顶尖时刻</div><div class="mini-stat-val tabular" style="color:var(--emerald);">${a1Count} <span style="font-size:13px;color:var(--text-secondary);">次</span></div><div class="mini-stat-sub">年段前 1% 单科高光</div></div>
      `;

      // Inverted Y chart (smaller pct = higher up!) with clean inner margins so edge labels never crowd Y-axis
      const W = 1040, H = 304;
      const pad = { l: 68, r: 44, t: 36, b: 50 };
      const innerPadX = 36;
      const cw = W - pad.l - pad.r - innerPadX * 2, ch = H - pad.t - pad.b;

      const allPcts = majors.map((m) => m.grade_pct).concat(majors.map((m) => m.class_pct).filter((v) => v != null));
      const maxPct = Math.ceil((Math.max(...allPcts) + 3) / 5) * 5;
      const xOf = (i) => pad.l + innerPadX + (i / (majors.length - 1)) * cw;
      const yOf = (pct) => pad.t + (pct / Math.max(5, maxPct)) * ch;

      let grid = "";
      for (let t = 0; t <= 4; t++) {
        const p = (maxPct * t) / 4;
        const y = yOf(p);
        grid += `<line x1="${pad.l}" y1="${y.toFixed(1)}" x2="${W - pad.r}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.11)" stroke-dasharray="${t === 0 ? "" : "3 5"}" />`;
        grid += `<text x="${pad.l - 10}" y="${(y + 4).toFixed(1)}" text-anchor="end" fill="#64748B" font-size="11" class="tabular">前${Math.round(p)}%</text>`;
      }

      const gPts = majors.map((m, i) => ({ x: xOf(i), y: yOf(m.grade_pct), m }));
      const cPts = majors.filter((m) => m.class_pct != null).map((m) => ({ x: xOf(majors.indexOf(m)), y: yOf(m.class_pct), m }));

      const gPath = smoothPath(gPts);
      const cPath = cPts.length >= 2 ? smoothPath(cPts) : "";

      let nodes = "";
      gPts.forEach((p, i) => {
        const isBest = p.m === bestM;
        const col = isBest ? "#FBBF24" : "#38BDF8";
        if (isBest) nodes += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="13" fill="rgba(251,191,36,0.2)" />`;
        nodes += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="${isBest ? 6 : 4.6}" fill="${col}" stroke="#060B1A" stroke-width="2" />`;
        nodes += `<text x="${p.x.toFixed(1)}" y="${(p.y - 12).toFixed(1)}" text-anchor="middle" fill="${isBest ? "#FDE68A" : "#BAE6FD"}" font-size="11.5" font-weight="700" class="tabular">#${p.m.grade_rank} (${p.m.grade_pct}%)</text>`;
        nodes += `<text x="${p.x.toFixed(1)}" y="${H - 18}" text-anchor="middle" fill="#94A3B8" font-size="11" class="tabular">${esc(shortDate(p.m.date))}</text>`;
        nodes += `<circle class="tr-hit" data-idx="${i}" cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="18" fill="transparent" style="cursor:pointer;" />`;
      });
      cPts.forEach((p) => {
        nodes += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.5" fill="#A78BFA" stroke="#060B1A" stroke-width="1.4" />`;
      });

      chartEl.innerHTML = `
        <svg viewBox="0 0 ${W} ${H}">
          <circle cx="${W / 2 - 190}" cy="13" r="4" fill="#38BDF8" /><text x="${W / 2 - 180}" y="17" fill="#CBD5E1" font-size="11.5">年段真实百分位（越靠上越高）</text>
          <circle cx="${W / 2 + 24}" cy="13" r="4" fill="#A78BFA" /><text x="${W / 2 + 34}" y="17" fill="#94A3B8" font-size="11.5">班级真实百分位（虚线）</text>
          ${grid}
          ${cPath ? `<path d="${cPath}" fill="none" stroke="#A78BFA" stroke-width="2" stroke-dasharray="5 5" opacity="0.82" />` : ""}
          <path d="${gPath}" fill="none" stroke="#38BDF8" stroke-width="2.8" stroke-linecap="round" />
          ${nodes}
        </svg>`;

      chartEl.querySelectorAll(".tr-hit").forEach((el) => {
        const m = majors[Number(el.dataset.idx)];
        bindTooltip(el, () => `
          <div class="tt-date">${esc(m.date)} · 细分等级真实位次</div>
          <div class="tt-title">${esc(m.name)}</div>
          <div class="tt-row"><span>总分</span><strong class="tabular">${fmtNum(m.total_final)} / ${fmtNum(m.total_full)}</strong></div>
          <div class="tt-row"><span>年段排位</span><strong style="color:#38BDF8;" class="tabular">${esc(m.grade_level)} · 前 ${m.grade_pct}% (#${m.grade_rank}/${m.grade_total})</strong></div>
          ${m.class_rank != null ? `<div class="tt-row"><span>班级排位</span><strong style="color:#C4B5FD;" class="tabular">${esc(m.class_level || "")} · 前 ${m.class_pct}% (#${m.class_rank}/${m.class_total})</strong></div>` : ""}
        `);
      });

      if (singles.length) {
        singlesEl.innerHTML = `
          <h4 style="margin:0 0 4px;font-size:15.5px;color:#E2E8F0;">单科真实位次巅峰榜（A1 / A2 闪耀时刻）</h4>
          <p style="margin:0 0 12px;font-size:12.5px;color:var(--text-secondary);">基于全部细分等级单科试卷按真实百分位排序展示前 ${Math.min(12, singles.length)} 条。</p>
          <div class="rank-pill-grid">
            ${singles
              .slice(0, 12)
              .map(
                (s) => `
              <div class="rank-pill-card">
                <div class="rpc-top">
                  <div class="rpc-sub"><span class="sub-dot" style="background:${s.color};"></span>${esc(s.subject)} <span class="tabular" style="color:var(--text-secondary);font-weight:500;">${fmtNum(s.score)}/${fmtNum(s.full)}</span></div>
                  <span class="rpc-badge tabular">${esc(s.grade_level)} · #${s.grade_rank}</span>
                </div>
                <div class="rpc-main tabular">年段前 ${s.grade_pct}%（${s.grade_total}人）${s.class_rank != null ? ` · 班 #${s.class_rank}` : ""}</div>
                <div class="rpc-exam" title="${esc(s.exam)}">${esc(s.date)} · ${esc(s.exam)}</div>
              </div>`
              )
              .join("")}
          </div>`;
      }
    } else {
      // Graceful fallback for classmates without A1~E fine-rank data
      document.getElementById("trueRankTitle").textContent = "学科峰值殿堂 · 各科历史最高分档案";
      subEl.textContent = "当前表格未包含 A1~E 细分排位列，已自动切换为「各科历史个人最佳战绩」全景档案，客观呈现每一科的高光上限。";
      stripEl.innerHTML = "";
      chartEl.innerHTML = `
        <div class="rank-pill-grid">
          ${(D.subject_stats || [])
            .map(
              (s) => `
            <div class="rank-pill-card">
              <div class="rpc-top">
                <div class="rpc-sub"><span class="sub-dot" style="background:${s.color};"></span>${esc(s.subject)}</div>
                <span class="rpc-badge tabular">峰值 ${fmtNum(s.peak_score)}/${fmtNum(s.peak_full)}</span>
              </div>
              <div class="rpc-main tabular">三年均分率 ${s.avg_rate}% · 共 ${s.count} 份完整卷</div>
              <div class="rpc-exam">${esc(s.peak_date)} · ${esc(s.peak_exam)}</div>
            </div>`
            )
            .join("")}
        </div>`;
      singlesEl.innerHTML = "";
    }
  }

  /* ---------- 5. Calendar Heatmap & Monthly Cadence ---------- */
  function renderCalendarAndMonthly() {
    document.getElementById("calSectionTitle").textContent = `考试日历热力图 · ${D.hero.span_days} 天的时间印记`;
    const dayMap = (D.calendar && D.calendar.day_exams) || {};
    const calWrap = document.getElementById("calendarHeatmapWrap");

    // Build one clean heatmap per academic year spanning its active date range
    const yrs = D.yearly_reports || [];
    let allHtml = "";

    yrs.forEach((yr, yi) => {
      const yDates = Object.keys(dayMap)
        .filter((d) => {
          const items = dayMap[d];
          // Check academic year bounds via year label YYYY-YYYY
          const m = yr.year.match(/(\d{4})-(\d{4})/);
          if (m) return d >= `${m[1]}-08-01` && d <= `${m[2]}-07-31`;
          return true;
        })
        .sort();
      if (!yDates.length) return;

      const startDt = new Date(yDates[0] + "T00:00:00");
      // Align start to Monday
      const dow = (startDt.getDay() + 6) % 7;
      startDt.setDate(startDt.getDate() - dow);

      const endDt = new Date(yDates[yDates.length - 1] + "T00:00:00");
      const endDow = (endDt.getDay() + 6) % 7;
      endDt.setDate(endDt.getDate() + (6 - endDow));

      const cells = [];
      const monthMarks = [];
      let lastMonth = "";
      let weekIdx = 0;
      const cur = new Date(startDt);
      while (cur <= endDt) {
        for (let dIdx = 0; dIdx < 7; dIdx++) {
          const iso = `${cur.getFullYear()}-${String(cur.getMonth() + 1).padStart(2, "0")}-${String(cur.getDate()).padStart(2, "0")}`;
          const mStr = iso.slice(0, 7);
          if (dIdx === 0 && mStr !== lastMonth) {
            const lbl = `${cur.getMonth() + 1}月`;
            if (monthMarks.length && weekIdx - monthMarks[monthMarks.length - 1].week < 2) {
              // Replace a 1-week partial opening month header so adjacent labels never overlap
              monthMarks[monthMarks.length - 1] = { week: weekIdx, label: lbl };
            } else {
              monthMarks.push({ week: weekIdx, label: lbl });
            }
            lastMonth = mStr;
          }
          const list = dayMap[iso] || [];
          const hasMajor = list.some((x) => x.cat === "multi_major");
          let fill = "rgba(148,163,184,0.085)";
          if (hasMajor) fill = "#F59E0B";
          else if (list.length >= 2) fill = "rgba(56,189,248,0.85)";
          else if (list.length === 1) fill = "rgba(56,189,248,0.42)";
          cells.push({ week: weekIdx, dow: dIdx, iso, fill, list });
          cur.setDate(cur.getDate() + 1);
        }
        weekIdx++;
      }

      const cellSz = 14, gap = 4, step = cellSz + gap;
      const svgW = 32 + weekIdx * step + 10;
      const svgH = 24 + 7 * step + 6;
      const dayLbls = ["一", "", "三", "", "五", "", "日"];

      allHtml += `
        <div class="cal-year-block">
          <div class="cal-year-header">
            <strong style="color:#E2E8F0;">${esc(yr.grade)} · ${esc(yr.year)}</strong>
            <span class="tabular">${yr.exam_count} 场考试 · ${yr.major_count} 场多科大考</span>
          </div>
          <div class="cal-scroll">
            <svg width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" style="max-width:none;">
              ${monthMarks.map((mm) => `<text x="${32 + mm.week * step}" y="14" fill="#64748B" font-size="10.5">${esc(mm.label)}</text>`).join("")}
              ${dayLbls.map((dl, di) => dl ? `<text x="12" y="${24 + di * step + 11}" fill="#64748B" font-size="10">${dl}</text>` : "").join("")}
              ${cells
                .map(
                  (c) =>
                    `<rect class="${c.list.length ? "cal-hit" : ""}" data-iso="${c.iso}" x="${32 + c.week * step}" y="${24 + c.dow * step}" width="${cellSz}" height="${cellSz}" rx="3.2" fill="${c.fill}" ${c.list.length ? 'style="cursor:pointer;"' : ""} />`
                )
                .join("")}
            </svg>
          </div>
        </div>`;
    });

    calWrap.innerHTML = allHtml || `<p style="color:var(--text-muted);">暂无日期分布数据</p>`;

    calWrap.querySelectorAll(".cal-hit").forEach((el) => {
      const iso = el.dataset.iso;
      const list = dayMap[iso] || [];
      bindTooltip(el, () => `
        <div class="tt-date">${esc(iso)} · 共 ${list.length} 场考试</div>
        ${list
          .map(
            (x) =>
              `<div class="tt-row" style="align-items:flex-start;"><span style="color:#E2E8F0;">${esc(x.name)}</span><strong class="tabular" style="white-space:nowrap;color:${x.cat === "multi_major" ? "#FBBF24" : "#7DD3FC"};">${esc(x.score)}/${esc(x.full)}</strong></div>`
          )
          .join("")}
      `);
    });

    // Monthly cadence bar chart
    const months = (D.calendar && D.calendar.monthly_counts) || [];
    const mWrap = document.getElementById("monthlyBarChart");
    if (!months.length) return;
    const W = 1040, H = 200;
    const pad = { l: 40, r: 18, t: 24, b: 44 };
    const cw = W - pad.l - pad.r, ch = H - pad.t - pad.b;
    const maxC = Math.max(...months.map((m) => m.count), 5);
    const barGap = 4;
    const barW = Math.max(8, (cw - barGap * (months.length - 1)) / months.length);
    const stepLbl = Math.max(1, Math.ceil(months.length / 12));

    mWrap.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}">
        <line x1="${pad.l}" y1="${pad.t + ch}" x2="${W - pad.r}" y2="${pad.t + ch}" stroke="rgba(148,163,184,0.18)" />
        ${months
          .map((m, i) => {
            const bh = (m.count / maxC) * ch;
            const x = pad.l + i * (barW + barGap);
            const y = pad.t + ch - bh;
            const hot = m.count >= 10;
            const fill = hot ? "#F59E0B" : "#38BDF8";
            return `
              <rect class="mbar-hit" data-idx="${i}" x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="4" fill="${fill}" opacity="${hot ? "0.9" : "0.62"}" style="cursor:pointer;" />
              ${hot ? `<text x="${(x + barW / 2).toFixed(1)}" y="${(y - 6).toFixed(1)}" text-anchor="middle" fill="#FDE68A" font-size="10.5" font-weight="700" class="tabular">${m.count}</text>` : ""}
              ${i % stepLbl === 0 || i === months.length - 1 ? `<text x="${(x + barW / 2).toFixed(1)}" y="${H - 16}" text-anchor="middle" fill="#64748B" font-size="10" class="tabular">${esc(m.month.slice(2))}</text>` : ""}
            `;
          })
          .join("")}
      </svg>`;

    mWrap.querySelectorAll(".mbar-hit").forEach((el) => {
      const m = months[Number(el.dataset.idx)];
      bindTooltip(el, () => `
        <div class="tt-date">${esc(m.month)}</div>
        <div class="tt-title">单月实战 ${m.count} 场考试</div>
        <div class="tt-row"><span>节奏评估</span><strong>${m.count >= 10 ? "高能密集拉练月" : m.count >= 6 ? "稳定推进月" : "休整与调整月"}</strong></div>
      `);
    });
  }

  /* ---------- 6. Knowledge Points Anatomy ---------- */
  let nemesisSubFilter = "全部";

  function renderKpSection() {
    const kp = D.kp || {};
    const subEl = document.getElementById("kpSectionSub");
    if (!kp.total_records) {
      subEl.textContent = "当前 Excel 中未包含知识点诊断记录。";
      document.getElementById("sec-kp").style.display = "none";
      return;
    }

    subEl.textContent = `深度挖掘 ${kp.total_records.toLocaleString()} 条诊断明细（覆盖 ${kp.unique_kp_count} 个知识点），既看见你亲手攻克的难点，也锁定值得持续留意的顽固盲区。`;

    // Subject mastery cards
    document.getElementById("kpSubMasteryGrid").innerHTML = (kp.sub_mastery || [])
      .map(
        (s) => `
      <div class="mini-stat">
        <div class="mini-stat-lbl" style="display:flex;align-items:center;gap:6px;"><span class="sub-dot" style="background:${s.color};"></span>${esc(s.subject)}</div>
        <div class="mini-stat-val tabular" style="color:${s.color};">${s.avg_mastery}%</div>
        <div class="mini-stat-sub">${s.unique_kps} 个知识点 · ${s.records} 条记录</div>
      </div>`
      )
      .join("");

    // Conquered Dumbbell Chart
    const conq = (kp.conquered || []).slice(0, 10);
    const cWrap = document.getElementById("conqueredChart");
    if (!conq.length) {
      cWrap.innerHTML = `<p style="color:var(--text-muted);padding:24px 0;text-align:center;">暂无显著前后跃升的重复追踪知识点</p>`;
    } else {
      const rowH = 38, W = 520, H = 36 + conq.length * rowH;
      const lblW = 195, pR = 54;
      const barW = W - lblW - pR;
      const xOf = (pct) => lblW + (pct / 100) * barW;

      cWrap.innerHTML = `
        <svg viewBox="0 0 ${W} ${H}">
          ${[0, 50, 100].map((v) => `
            <line x1="${xOf(v)}" y1="20" x2="${xOf(v)}" y2="${H - 8}" stroke="rgba(148,163,184,0.12)" stroke-dasharray="3 4" />
            <text x="${xOf(v)}" y="14" text-anchor="middle" fill="#64748B" font-size="10" class="tabular">${v}%</text>
          `).join("")}
          ${conq
            .map((c, i) => {
              const y = 38 + i * rowH;
              const x1 = xOf(c.early), x2 = xOf(c.late);
              const shortKp = c.kp.length > 13 ? c.kp.slice(0, 12) + "…" : c.kp;
              return `
                <g class="conq-hit" data-idx="${i}" style="cursor:pointer;">
                  <rect x="0" y="${y - 16}" width="${W}" height="${rowH - 4}" rx="8" fill="rgba(148,163,184,0.03)" />
                  <circle cx="10" cy="${y}" r="4" fill="${c.color}" />
                  <text x="20" y="${y + 4}" fill="#E2E8F0" font-size="11.5">${esc(c.subject.slice(0, 1))} · ${esc(shortKp)}</text>
                  <line x1="${x1.toFixed(1)}" y1="${y}" x2="${x2.toFixed(1)}" y2="${y}" stroke="url(#conqGrad)" stroke-width="3" stroke-linecap="round" />
                  <circle cx="${x1.toFixed(1)}" cy="${y}" r="4.5" fill="#FB7185" stroke="#060B1A" stroke-width="1.5" />
                  <circle cx="${x2.toFixed(1)}" cy="${y}" r="5" fill="#34D399" stroke="#060B1A" stroke-width="1.5" />
                  <text x="${W - 6}" y="${y + 4}" text-anchor="end" fill="#34D399" font-size="11.5" font-weight="700" class="tabular">+${c.delta}%</text>
                </g>`;
            })
            .join("")}
          <defs><linearGradient id="conqGrad" x1="0" y1="0" x2="1" y2="0"><stop stop-color="#FB7185"/><stop offset="1" stop-color="#34D399"/></linearGradient></defs>
        </svg>`;

      cWrap.querySelectorAll(".conq-hit").forEach((el) => {
        const c = conq[Number(el.dataset.idx)];
        bindTooltip(el, () => `
          <div class="tt-date">${esc(c.subject)} · 共追踪 ${c.count} 次</div>
          <div class="tt-title">${esc(c.kp)}</div>
          <div class="tt-row"><span>前半程均掌握率</span><strong class="tabular" style="color:#FB7185;">${c.early}%</strong></div>
          <div class="tt-row"><span>后半程均掌握率</span><strong class="tabular" style="color:#34D399;">${c.late}%</strong></div>
          <div class="tt-row"><span>净跃升幅度</span><strong class="tabular" style="color:#FDE68A;">+${c.delta}%</strong></div>
        `);
      });
    }

    // Nemesis KP List + Filter
    const nemesisAll = kp.nemesis || [];
    const nemSubs = ["全部"].concat(Array.from(new Set(nemesisAll.map((n) => n.subject))));
    const fBar = document.getElementById("nemesisFilterBar");
    fBar.innerHTML = nemSubs
      .map(
        (s) =>
          `<button class="seg-btn ${s === nemesisSubFilter ? "active" : ""}" data-ns="${esc(s)}" type="button" style="padding:5px 10px;font-size:12px;">${esc(s === "生物学" ? "生物" : s)}</button>`
      )
      .join("");
    fBar.querySelectorAll(".seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        nemesisSubFilter = b.dataset.ns;
        renderNemesisList();
      });
    });
    renderNemesisList();

    // Loss Tiers Donut
    const lt = kp.loss_tiers || {};
    const ltCard = document.getElementById("lossTierCard");
    if (!lt.total) {
      ltCard.style.display = "none";
      return;
    }
    const easyPct = ((lt.easy / lt.total) * 100).toFixed(1);
    const midPct = ((lt.mid / lt.total) * 100).toFixed(1);
    const hardPct = ((lt.hard / lt.total) * 100).toFixed(1);

    document.getElementById("lossTierStats").innerHTML = `
      <span class="chip chip-rose tabular">细心盲区（班均≥75%）：${lt.easy} 题 (${easyPct}%)</span>
      <span class="chip chip-cyan tabular">中档拉分区（35%~75%）：${lt.mid} 题 (${midPct}%)</span>
      <span class="chip chip-violet tabular">压轴攻坚题（班均≤35%）：${lt.hard} 题 (${hardPct}%)</span>
    `;

    document.getElementById("easyLossList").innerHTML = (lt.easy_top || []).length
      ? lt.easy_top
          .map(
            (e) => `
          <div class="kp-row">
            <div class="kp-left">
              <div class="kp-name"><span class="sub-dot" style="display:inline-block;background:${e.color};margin-right:7px;"></span>${esc(e.subject)} · ${esc(e.kp)}</div>
              <div class="kp-meta">班级多数人拿分但曾在此失守的高性价比复盘点</div>
            </div>
            <span class="chip chip-rose tabular">${e.count} 次</span>
          </div>`
          )
          .join("")
      : `<p style="color:var(--text-muted);font-size:13px;">高班均细节失误极少，基础非常扎实。</p>`;

    // SVG Donut
    const dW = 300, dH = 260, dcx = 150, dcy = 128, dr = 84, circ = 2 * Math.PI * dr;
    const slices = [
      { label: "细心可挽回", val: lt.easy, color: "#FB7185" },
      { label: "中档拉分区", val: lt.mid, color: "#38BDF8" },
      { label: "压轴攻坚题", val: lt.hard, color: "#A78BFA" },
    ];
    let offset = 0;
    const segs = slices
      .map((sl) => {
        const len = (sl.val / lt.total) * circ;
        const el = `<circle cx="${dcx}" cy="${dcy}" r="${dr}" fill="none" stroke="${sl.color}" stroke-width="24" stroke-dasharray="${len.toFixed(1)} ${(circ - len).toFixed(1)}" stroke-dashoffset="${(-offset).toFixed(1)}" transform="rotate(-90 ${dcx} ${dcy})" />`;
        offset += len;
        return el;
      })
      .join("");

    document.getElementById("lossDonutChart").innerHTML = `
      <svg viewBox="0 0 ${dW} ${dH}">
        ${segs}
        <text x="${dcx}" y="${dcy - 4}" text-anchor="middle" fill="#fff" font-size="26" font-weight="800" class="tabular">${lt.total}</text>
        <text x="${dcx}" y="${dcy + 18}" text-anchor="middle" fill="#94A3B8" font-size="12">条带班均丢分诊断</text>
      </svg>`;
  }

  function renderNemesisList() {
    const nemesisAll = (D.kp && D.kp.nemesis) || [];
    const filtered = nemesisSubFilter === "全部" ? nemesisAll : nemesisAll.filter((n) => n.subject === nemesisSubFilter);
    document.querySelectorAll("#nemesisFilterBar .seg-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.ns === nemesisSubFilter);
    });
    const listEl = document.getElementById("nemesisList");
    if (!filtered.length) {
      listEl.innerHTML = `<p style="color:var(--text-muted);text-align:center;padding:24px 0;">该科目暂无高频低掌握宿敌知识点</p>`;
      return;
    }
    listEl.innerHTML = filtered
      .slice(0, 14)
      .map(
        (n) => `
      <div class="kp-row">
        <div class="kp-left">
          <div class="kp-name" title="${esc(n.kp)}"><span class="sub-dot" style="display:inline-block;background:${n.color};margin-right:7px;"></span>${esc(n.kp)}</div>
          <div class="kp-meta"><span>${esc(n.subject)}</span><span>追踪 ${n.count} 次</span><span>偏弱 ${n.low_count} 次</span></div>
        </div>
        <div class="kp-bar-wrap">
          <div class="tabular" style="font-size:13px;font-weight:700;color:${n.avg_mastery < 60 ? "#FB7185" : "#FBBF24"};">${n.avg_mastery}%</div>
          <div class="sub-track" style="height:6px;margin-top:4px;"><div class="sub-fill" style="width:${n.avg_mastery}%;background:${n.avg_mastery < 60 ? "#FB7185" : "#FBBF24"};"></div></div>
        </div>
      </div>`
      )
      .join("");
  }

  /* ---------- 7. Honors, Full-Score Hall & Easter Eggs ---------- */
  let hallFilter = "all";

  function renderHighlights() {
    document.getElementById("badgesGrid").innerHTML = (D.badges || [])
      .map(
        (b) => `
      <div class="badge-card">
        <div class="badge-icon ${esc(b.tone || "cyan")}">${esc(b.icon)}</div>
        <div>
          <div class="badge-title">${esc(b.title)}</div>
          <div class="badge-metric tabular">${esc(b.metric)}</div>
          <div class="badge-desc">${esc(b.desc)}</div>
        </div>
      </div>`
      )
      .join("");

    renderHallGrid();

    const hl = D.highlights || {};
    const cards = [];

    // Card 1: Contrast Story or Strongest Improver
    if (hl.contrast_story) {
      const cs = hl.contrast_story;
      cards.push(`
        <div class="card">
          <div class="chip chip-rose" style="margin-bottom:10px;">⚡ 最燃反差档案</div>
          <h3 class="card-title">系统曾 ${cs.weak_count} 次提示「${esc(cs.subject)}偏科」</h3>
          <p class="card-desc" style="margin-bottom:12px;">但你用实际分数给出了最漂亮的回应：</p>
          <div style="background:rgba(5,10,24,0.65);border:1px solid rgba(251,113,133,0.28);border-radius:14px;padding:14px 16px;">
            <div style="font-size:26px;font-weight:800;color:#fff;" class="tabular">${fmtNum(cs.peak_score)} <span style="font-size:14px;color:var(--text-secondary);">/ ${fmtNum(cs.peak_full)}（${cs.peak_rate}%）</span></div>
            <div style="font-size:12.5px;color:#FECDD3;margin-top:4px;">${esc(cs.peak_date)} · ${esc(cs.peak_exam)}</div>
          </div>
          <p style="font-size:12.5px;color:var(--text-secondary);margin:12px 0 0;">每一次被标注“偏科”，都成了后来蓄力突破的伏笔。</p>
        </div>`);
    } else if (D.subject_stats && D.subject_stats.length) {
      const grower = D.subject_stats.slice().sort((a, b) => b.trend_delta - a.trend_delta)[0];
      cards.push(`
        <div class="card">
          <div class="chip chip-emerald" style="margin-bottom:10px;">↗ 最强进阶科目</div>
          <h3 class="card-title">${esc(grower.subject)} 后程势能领跑</h3>
          <p class="card-desc">对比初期与后期完整卷平均得分率，展现最稳健的成长曲线：</p>
          <div style="font-size:28px;font-weight:800;color:var(--emerald);" class="tabular">${fmtSigned(grower.trend_delta, "%")}</div>
          <div style="font-size:12.5px;color:var(--text-secondary);margin-top:6px;">历史巅峰 ${fmtNum(grower.peak_score)}/${fmtNum(grower.peak_full)}（${esc(grower.peak_exam)}）</div>
        </div>`);
    }

    // Card 2: Assigned Bonus Leaderboard
    const bList = (hl.bonus_exams || []).slice(0, 5);
    cards.push(`
      <div class="card">
        <div class="chip chip-emerald" style="margin-bottom:10px;">✦ 赋分红利排行榜</div>
        <h3 class="card-title">累计 ${hl.total_bonus_count || 0} 场大考收获正向赋分</h3>
        <p class="card-desc" style="margin-bottom:10px;">对比原始卷面与最终赋分，看选考科目带来的拉升红利：</p>
        ${bList.length
          ? `<div style="display:flex;flex-direction:column;gap:8px;">
              ${bList
                .map(
                  (b) => `
                <div class="kp-row" style="padding:8px 10px;">
                  <div class="kp-left">
                    <div class="kp-name" style="font-size:12.5px;" title="${esc(b.name)}">${esc(b.name)}</div>
                    <div class="kp-meta">${esc(b.date)} · ${b.details.map((d) => `${esc(d.subject)}${fmtSigned(d.diff)}`).join(" / ")}</div>
                  </div>
                  <span class="chip chip-emerald tabular" style="font-weight:700;">+${fmtNum(b.bonus)}</span>
                </div>`
                )
                .join("")}
            </div>`
          : `<p style="color:var(--text-muted);font-size:13px;">当前数据无原始分与赋分双轨差值记录。</p>`
        }
      </div>`);

    // Card 3: Biggest Jump + Fun Non-Exam Easter Egg
    const bj = hl.biggest_jump;
    const eggs = hl.non_exam_eggs || [];
    cards.push(`
      <div class="card">
        <div class="chip chip-violet" style="margin-bottom:10px;">★ 强力反弹 &amp; 奇妙彩蛋</div>
        ${bj && bj.diff > 0
          ? `<h3 class="card-title">单次大考最大反弹 +${bj.diff}%</h3>
             <p style="font-size:12.5px;color:var(--text-secondary);margin:4px 0 12px;">
               从「${esc(bj.from_name)}」（${bj.from_rate}%）跃升至「${esc(bj.to_name)}」（<strong style="color:#fff;">${fmtNum(bj.to_score)}/${fmtNum(bj.to_full)} · ${bj.to_rate}%</strong>），展现了出色的调整力。
             </p>`
          : `<h3 class="card-title">平稳前行的长跑节奏</h3><p style="font-size:12.5px;color:var(--text-secondary);margin:4px 0 12px;">历次大考发挥紧凑平稳，没有剧烈起落。</p>`
        }
        ${eggs.length
          ? `<div style="margin-top:12px;padding:12px 14px;border-radius:12px;background:rgba(167,139,250,0.1);border:1px dashed rgba(167,139,250,0.38);">
              <div style="font-size:12px;font-weight:700;color:#DDD6FE;margin-bottom:4px;">🎈 表格里的奇妙“卧底”记录</div>
              ${eggs
                .map(
                  (e) =>
                    `<div style="font-size:12.5px;color:#E2E8F0;line-height:1.6;">
                      ${esc(e.date)} 「<strong>${esc(e.name)}</strong>」（${esc(e.score)}/${esc(e.full)}，${esc(e.level || "")}）——已被智能清洗移出全部考试统计，特留在这里作为青春纪念彩蛋！
                    </div>`
                )
                .join("")}
            </div>`
          : `<div style="margin-top:12px;padding:12px 14px;border-radius:12px;background:rgba(56,189,248,0.08);border:1px solid rgba(56,189,248,0.22);font-size:12.5px;color:#BAE6FD;">
              最长连续保持考试记录达到 <strong class="tabular">${D.hero.longest_week_streak} 周</strong>，这份日复一日的专注本身就足够发光。
            </div>`
        }
      </div>`);

    document.getElementById("easterEggCards").innerHTML = cards.join("");
  }

  function renderHallGrid() {
    const allFulls = (D.highlights && D.highlights.full_score_hall) || [];
    const grid = document.getElementById("hallGrid");
    const filterBar = document.getElementById("hallFilterBar");

    if (!allFulls.length) {
      document.getElementById("hallTitle").textContent = "各科历史巅峰名人堂";
      filterBar.style.display = "none";
      grid.innerHTML = (D.subject_stats || [])
        .map(
          (s) => `
        <div class="hall-card">
          <div class="hall-top">
            <span class="chip" style="border-color:${s.color};color:${s.color};">${esc(s.subject)}</span>
            <span class="hall-score tabular">${fmtNum(s.peak_score)}/${fmtNum(s.peak_full)}</span>
          </div>
          <div class="hall-exam" title="${esc(s.peak_exam)}">${esc(s.peak_exam)}</div>
          <div class="hall-date">${esc(s.peak_date)} · 得分率 ${s.peak_rate}%</div>
        </div>`
        )
        .join("");
      return;
    }

    const list = hallFilter === "full" ? allFulls.filter((f) => f.is_full_paper) : allFulls;
    grid.innerHTML = list.length
      ? list
          .map(
            (f) => `
          <div class="hall-card">
            <div class="hall-top">
              <span style="display:inline-flex;align-items:center;gap:6px;font-weight:600;font-size:13px;"><span class="sub-dot" style="background:${f.color};"></span>${esc(f.subject)}${f.is_full_paper ? "" : " · 专项"}</span>
              <span class="hall-score tabular">${fmtNum(f.score)}/${fmtNum(f.full)}</span>
            </div>
            <div class="hall-exam" title="${esc(f.exam)}">${esc(f.exam)}</div>
            <div class="hall-date">${esc(f.date)} · ${esc(f.grade)}</div>
          </div>`
          )
          .join("")
      : `<p style="color:var(--text-muted);font-size:13px;">当前筛选下暂无满分记录</p>`;
  }

  /* ---------- 8. Interactive Searchable Archive ---------- */
  let archiveLimit = 25;

  function initArchiveControls() {
    const ySel = document.getElementById("archiveYearFilter");
    (D.meta.years || []).forEach((y) => {
      const opt = document.createElement("option");
      opt.value = y;
      opt.textContent = `${D.meta.grade_map[y] || y}（${y}）`;
      ySel.appendChild(opt);
    });
    const sSel = document.getElementById("archiveSubFilter");
    const subs = Array.from(new Set((D.archive || []).flatMap((r) => r.subjects_list || [])));
    subs.forEach((s) => {
      const opt = document.createElement("option");
      opt.value = s;
      opt.textContent = s;
      sSel.appendChild(opt);
    });

    ["archiveSearch", "archiveYearFilter", "archiveCatFilter", "archiveSubFilter"].forEach((id) => {
      document.getElementById(id).addEventListener("input", () => {
        archiveLimit = 25;
        renderArchiveTable();
      });
    });

    document.getElementById("archiveLoadMore").addEventListener("click", () => {
      archiveLimit += 40;
      renderArchiveTable();
    });
  }

  function renderArchiveTable() {
    const q = document.getElementById("archiveSearch").value.trim().toLowerCase();
    const yv = document.getElementById("archiveYearFilter").value;
    const cv = document.getElementById("archiveCatFilter").value;
    const sv = document.getElementById("archiveSubFilter").value;

    const filtered = (D.archive || []).filter((r) => {
      if (yv && r.year !== yv) return false;
      if (cv && r.category !== cv) return false;
      if (sv && !(r.subjects_list || []).includes(sv)) return false;
      if (q && !(r.name.toLowerCase().includes(q) || r.date.includes(q) || r.subjects_text.toLowerCase().includes(q))) return false;
      return true;
    });

    document.getElementById("archiveCountBadge").textContent = `匹配 ${filtered.length} / ${D.archive.length} 场`;

    const shown = filtered.slice(0, archiveLimit);
    const tbody = document.getElementById("archiveTbody");
    tbody.innerHTML = shown
      .map((r, idx) => {
        const cl = catLabel(r.category);
        const rankTxt = r.has_true_rank
          ? `<span class="chip chip-gold tabular" style="padding:2px 8px;font-size:11.5px;">${esc(r.grade_level)} · #${r.grade_rank}${r.class_rank != null ? ` / 班#${r.class_rank}` : ""}</span>`
          : `<span style="color:var(--text-muted);font-size:12px;">-</span>`;
        const pills = (r.detail || [])
          .map(
            (d) =>
              `<span class="detail-pill tabular"><strong>${esc(d.s)}</strong> ${fmtNum(d.v)}/${fmtNum(d.f)}${d.r != null && Math.abs(d.v - d.r) > 0.1 ? ` (原${fmtNum(d.r)})` : ""}${d.tl ? ` · ${esc(d.tl)}#${d.tr}` : ""}</span>`
          )
          .join("");
        return `
          <tr class="archive-row" data-ridx="${idx}">
            <td class="tabular" style="white-space:nowrap;color:var(--text-secondary);">${esc(r.date)}</td>
            <td style="white-space:nowrap;">${esc(r.grade)}</td>
            <td style="font-weight:500;color:#F8FAFC;">${esc(r.name)}</td>
            <td><span class="chip ${cl.cls}" style="padding:2px 9px;font-size:11.5px;">${cl.text}</span></td>
            <td class="tabular" style="white-space:nowrap;"><strong>${fmtNum(r.score)}</strong> <span style="color:var(--text-muted);">/ ${fmtNum(r.full)}</span></td>
            <td class="tabular" style="color:${(r.rate || 0) >= 85 ? "var(--emerald)" : (r.rate || 0) >= 75 ? "var(--cyan)" : "var(--text-primary)"};font-weight:600;">${r.rate != null ? r.rate + "%" : "-"}</td>
            <td>${rankTxt}</td>
          </tr>
          <tr class="archive-detail-row" id="arch-det-${idx}">
            <td colspan="7"><div class="detail-pills">${pills}</div></td>
          </tr>`;
      })
      .join("");

    tbody.querySelectorAll(".archive-row").forEach((tr) => {
      tr.addEventListener("click", () => {
        const det = document.getElementById("arch-det-" + tr.dataset.ridx);
        if (det) det.classList.toggle("open");
      });
    });

    const moreBtn = document.getElementById("archiveLoadMore");
    moreBtn.style.display = filtered.length > archiveLimit ? "inline-flex" : "none";
    moreBtn.textContent = `展开更多（还剩 ${filtered.length - archiveLimit} 场）`;
  }

  /* ---------- 9. HTML5 Canvas Poster Generator ---------- */
  let posterLayout = "portrait";

  function drawRoundedRect(ctx, x, y, w, h, r) {
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.arcTo(x + w, y, x + w, y + h, r);
    ctx.arcTo(x + w, y + h, x, y + h, r);
    ctx.arcTo(x, y + h, x, y, r);
    ctx.arcTo(x, y, x + w, y, r);
    ctx.closePath();
  }

  function renderPosterCanvas() {
    const canvas = document.getElementById("posterCanvas");
    const ctx = canvas.getContext("2d");
    const isPort = posterLayout === "portrait";
    const W = isPort ? 1080 : 1600;
    const H = isPort ? 1920 : 900;
    canvas.width = W;
    canvas.height = H;

    const customName = document.getElementById("posterNameInput").value.trim() || D.meta.student_name;
    const hideSchool = document.getElementById("posterHideSchool").checked;
    const schoolStr = hideSchool ? "" : (D.meta.school || "");

    // Deep cosmic background
    const bg = ctx.createLinearGradient(0, 0, W, H);
    bg.addColorStop(0, "#050916");
    bg.addColorStop(0.5, "#0B132B");
    bg.addColorStop(1, "#060B1A");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, W, H);

    // Aurora radial glows
    const g1 = ctx.createRadialGradient(W * 0.18, H * 0.14, 10, W * 0.18, H * 0.14, W * 0.6);
    g1.addColorStop(0, "rgba(56,189,248,0.22)");
    g1.addColorStop(1, "rgba(56,189,248,0)");
    ctx.fillStyle = g1;
    ctx.fillRect(0, 0, W, H);

    const g2 = ctx.createRadialGradient(W * 0.86, H * 0.28, 10, W * 0.86, H * 0.28, W * 0.55);
    g2.addColorStop(0, "rgba(129,140,248,0.2)");
    g2.addColorStop(1, "rgba(129,140,248,0)");
    ctx.fillStyle = g2;
    ctx.fillRect(0, 0, W, H);

    const g3 = ctx.createRadialGradient(W * 0.5, H * 0.85, 10, W * 0.5, H * 0.85, W * 0.5);
    g3.addColorStop(0, "rgba(245,158,11,0.14)");
    g3.addColorStop(1, "rgba(245,158,11,0)");
    ctx.fillStyle = g3;
    ctx.fillRect(0, 0, W, H);

    // Orbital hairline arcs & stars
    ctx.save();
    ctx.strokeStyle = "rgba(148,163,184,0.12)";
    ctx.lineWidth = 1.5;
    ctx.setLineDash([6, 8]);
    ctx.beginPath();
    ctx.ellipse(W * 0.5, H * 0.28, W * 0.44, H * 0.14, -0.1, 0, Math.PI * 2);
    ctx.stroke();
    ctx.setLineDash([]);
    ctx.beginPath();
    ctx.ellipse(W * 0.5, H * 0.28, W * 0.31, H * 0.09, 0.08, 0, Math.PI * 2);
    ctx.stroke();
    const starCoords = [[0.12,0.09],[0.86,0.07],[0.91,0.42],[0.08,0.56],[0.78,0.72],[0.19,0.88],[0.88,0.91],[0.45,0.05]];
    starCoords.forEach(([sx, sy], idx) => {
      ctx.fillStyle = idx % 2 === 0 ? "#7DD3FC" : "#FDE68A";
      ctx.beginPath();
      ctx.arc(W * sx, H * sy, idx % 3 === 0 ? 3.2 : 2.1, 0, Math.PI * 2);
      ctx.fill();
    });
    ctx.restore();

    const sans = '"PingFang SC","Microsoft YaHei","Noto Sans SC",sans-serif';

    // Helper: draw 6-subject radar on canvas
    function drawCanvasRadar(rcx, rcy, rR) {
      const subs = D.subject_stats || [];
      if (subs.length < 3) return;
      const n = subs.length;
      const floor = 50;
      const ang = (i) => -Math.PI / 2 + (i * 2 * Math.PI) / n;
      const getPt = (i, val) => {
        const rat = Math.max(0.08, Math.min(1, (val - floor) / (100 - floor)));
        return [rcx + Math.cos(ang(i)) * rR * rat, rcy + Math.sin(ang(i)) * rR * rat];
      };
      // Grid
      for (let l = 1; l <= 3; l++) {
        const v = floor + ((100 - floor) * l) / 3;
        ctx.beginPath();
        subs.forEach((_, i) => {
          const [x, y] = getPt(i, v);
          if (i === 0) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
        });
        ctx.closePath();
        ctx.strokeStyle = "rgba(148,163,184,0.22)";
        ctx.lineWidth = 1.4;
        ctx.stroke();
      }
      // Data polygon
      ctx.beginPath();
      subs.forEach((s, i) => {
        const [x, y] = getPt(i, s.avg_rate);
        if (i === 0) ctx.moveTo(x, y);
        else ctx.lineTo(x, y);
      });
      ctx.closePath();
      ctx.fillStyle = "rgba(56,189,248,0.26)";
      ctx.fill();
      ctx.strokeStyle = "#38BDF8";
      ctx.lineWidth = 3;
      ctx.stroke();

      // Vertices & Labels
      subs.forEach((s, i) => {
        const [vx, vy] = getPt(i, s.avg_rate);
        ctx.fillStyle = "#FBBF24";
        ctx.beginPath();
        ctx.arc(vx, vy, 5.5, 0, Math.PI * 2);
        ctx.fill();

        const lx = rcx + Math.cos(ang(i)) * (rR + 34);
        const ly = rcy + Math.sin(ang(i)) * (rR + 28);
        ctx.fillStyle = "#E2E8F0";
        ctx.font = `600 22px ${sans}`;
        ctx.textAlign = "center";
        ctx.fillText(`${s.short} ${s.avg_rate}%`, lx, ly + 7);
      });
    }

    const kpiData = [
      { l: "时间跨度", v: `${D.hero.span_days} 天`, c: "#38BDF8" },
      { l: "有效考试", v: `${D.hero.exam_count} 场`, c: "#A78BFA" },
      { l: "完整答卷", v: `${D.cleaning.full_paper_count} 份`, c: "#FBBF24" },
      { l: "满分高光", v: `${D.hero.full_score_count} 次`, c: "#34D399" },
    ];
    const peak = D.hero.peak_major;

    if (isPort) {
      // Portrait 1080x1920
      ctx.textAlign = "center";
      const headerPill = `${schoolStr ? schoolStr + " · " : ""}${D.meta.cohort} · ${D.meta.combo_name} · ${D.meta.year_span_text}`;
      ctx.fillStyle = "#7DD3FC";
      ctx.font = `600 26px ${sans}`;
      ctx.fillText(`✦  ${headerPill}  ✦`, W / 2, 118);

      ctx.fillStyle = "#F8FAFC";
      ctx.font = `800 66px ${sans}`;
      ctx.fillText("高中三年成绩星轨年鉴", W / 2, 212);

      ctx.fillStyle = "#94A3B8";
      ctx.font = `500 30px ${sans}`;
      ctx.fillText(customName, W / 2, 274);

      // Persona Glass Card
      drawRoundedRect(ctx, 76, 332, W - 152, 260, 28);
      ctx.fillStyle = "rgba(15,23,42,0.78)";
      ctx.fill();
      ctx.strokeStyle = "rgba(125,211,252,0.34)";
      ctx.lineWidth = 2;
      ctx.stroke();

      ctx.fillStyle = "#FBBF24";
      ctx.font = `600 22px ${sans}`;
      ctx.fillText("ANNUAL ARCHETYPE · 专属星轨人格", W / 2, 392);

      const tg = ctx.createLinearGradient(280, 0, 800, 0);
      tg.addColorStop(0, "#7DD3FC");
      tg.addColorStop(0.55, "#C4B5FD");
      tg.addColorStop(1, "#FCD34D");
      ctx.fillStyle = tg;
      ctx.font = `800 62px ${sans}`;
      ctx.fillText(D.persona.title, W / 2, 474);

      ctx.fillStyle = "#CBD5E1";
      ctx.font = `500 26px ${sans}`;
      ctx.fillText(D.persona.subtitle, W / 2, 538);

      // 4 KPI Cards (2x2)
      kpiData.forEach((k, i) => {
        const col = i % 2, row = Math.floor(i / 2);
        const kx = 76 + col * 476, ky = 636 + row * 184;
        drawRoundedRect(ctx, kx, ky, 452, 160, 22);
        ctx.fillStyle = "rgba(15,23,42,0.72)";
        ctx.fill();
        ctx.strokeStyle = "rgba(148,163,184,0.2)";
        ctx.lineWidth = 1.5;
        ctx.stroke();
        ctx.textAlign = "left";
        ctx.fillStyle = "#94A3B8";
        ctx.font = `500 24px ${sans}`;
        ctx.fillText(k.l, kx + 32, ky + 56);
        ctx.fillStyle = k.c;
        ctx.font = `800 56px ${sans}`;
        ctx.fillText(k.v, kx + 32, ky + 126);
      });

      // Radar Box
      drawRoundedRect(ctx, 76, 1030, W - 152, 490, 28);
      ctx.fillStyle = "rgba(15,23,42,0.68)";
      ctx.fill();
      ctx.strokeStyle = "rgba(148,163,184,0.18)";
      ctx.stroke();
      ctx.textAlign = "center";
      ctx.fillStyle = "#E2E8F0";
      ctx.font = `700 28px ${sans}`;
      ctx.fillText("主修学科三年均分率星图", W / 2, 1088);
      drawCanvasRadar(W / 2, 1308, 152);

      // Peak Highlight Strip
      if (peak) {
        drawRoundedRect(ctx, 76, 1554, W - 152, 164, 24);
        ctx.fillStyle = "rgba(245,158,11,0.12)";
        ctx.fill();
        ctx.strokeStyle = "rgba(251,191,36,0.38)";
        ctx.stroke();
        ctx.textAlign = "left";
        ctx.fillStyle = "#FDE68A";
        ctx.font = `600 22px ${sans}`;
        ctx.fillText("✦ 大考个人峰值时刻", 112, 1608);
        ctx.fillStyle = "#FFFFFF";
        ctx.font = `700 28px ${sans}`;
        ctx.fillText(`${peak.name}（${peak.date}）`, 112, 1656);
        ctx.fillStyle = "#CBD5E1";
        ctx.font = `500 22px ${sans}`;
        ctx.fillText(`得分率 ${peak.p6_rate || peak.rate}%${peak.has_true_rank ? ` · 年段 ${peak.grade_level} 前 ${peak.grade_pct}% (#${peak.grade_rank})` : ""}`, 112, 1696);
        ctx.textAlign = "right";
        ctx.fillStyle = "#FBBF24";
        ctx.font = `800 54px ${sans}`;
        ctx.fillText(`${fmtNum(peak.p6_score || peak.total_final)}/${fmtNum(peak.p6_full || peak.total_full)}`, W - 112, 1666);
      }

      // Footer
      ctx.textAlign = "center";
      ctx.fillStyle = "#94A3B8";
      ctx.font = `500 24px ${sans}`;
      ctx.fillText("愿每一次提笔与沉淀，都化作走向远方的底气。", W / 2, 1812);
      ctx.fillStyle = "#64748B";
      ctx.font = `500 20px ${sans}`;
      ctx.fillText(`${D.meta.start_date} ~ ${D.meta.end_date} · 累计追踪 ${D.hero.kp_count.toLocaleString()} 条知识点印记`, W / 2, 1858);
    } else {
      // Landscape 1600x900
      ctx.textAlign = "left";
      const headerPill = `${schoolStr ? schoolStr + " · " : ""}${D.meta.cohort} · ${D.meta.combo_name} · ${D.meta.year_span_text}`;
      ctx.fillStyle = "#7DD3FC";
      ctx.font = `600 22px ${sans}`;
      ctx.fillText(`✦  ${headerPill}`, 76, 94);

      ctx.fillStyle = "#F8FAFC";
      ctx.font = `800 54px ${sans}`;
      ctx.fillText("高中三年成绩星轨年鉴", 76, 166);

      ctx.fillStyle = "#94A3B8";
      ctx.font = `500 24px ${sans}`;
      ctx.fillText(customName, 76, 212);

      // Persona Box (Left)
      drawRoundedRect(ctx, 76, 250, 820, 210, 24);
      ctx.fillStyle = "rgba(15,23,42,0.78)";
      ctx.fill();
      ctx.strokeStyle = "rgba(125,211,252,0.34)";
      ctx.lineWidth = 2;
      ctx.stroke();

      ctx.fillStyle = "#FBBF24";
      ctx.font = `600 18px ${sans}`;
      ctx.fillText("ANNUAL ARCHETYPE · 专属星轨人格", 110, 298);
      ctx.fillStyle = "#E0F2FE";
      ctx.font = `800 48px ${sans}`;
      ctx.fillText(D.persona.title, 110, 362);
      ctx.fillStyle = "#CBD5E1";
      ctx.font = `500 22px ${sans}`;
      ctx.fillText(D.persona.subtitle, 110, 416);

      // 4 KPIs Row
      kpiData.forEach((k, i) => {
        const kx = 76 + i * 210;
        drawRoundedRect(ctx, kx, 490, 192, 140, 18);
        ctx.fillStyle = "rgba(15,23,42,0.72)";
        ctx.fill();
        ctx.strokeStyle = "rgba(148,163,184,0.2)";
        ctx.stroke();
        ctx.fillStyle = "#94A3B8";
        ctx.font = `500 20px ${sans}`;
        ctx.fillText(k.l, kx + 22, 536);
        ctx.fillStyle = k.c;
        ctx.font = `800 38px ${sans}`;
        ctx.fillText(k.v, kx + 22, 598);
      });

      // Peak Box
      if (peak) {
        drawRoundedRect(ctx, 76, 660, 820, 126, 20);
        ctx.fillStyle = "rgba(245,158,11,0.12)";
        ctx.fill();
        ctx.strokeStyle = "rgba(251,191,36,0.38)";
        ctx.stroke();
        ctx.fillStyle = "#FDE68A";
        ctx.font = `600 18px ${sans}`;
        ctx.fillText("✦ 大考个人峰值时刻", 108, 704);
        ctx.fillStyle = "#fff";
        ctx.font = `700 24px ${sans}`;
        ctx.fillText(`${peak.name} · ${peak.date}`, 108, 746);
        ctx.textAlign = "right";
        ctx.fillStyle = "#FBBF24";
        ctx.font = `800 44px ${sans}`;
        ctx.fillText(`${fmtNum(peak.p6_score || peak.total_final)}/${fmtNum(peak.p6_full || peak.total_full)}`, 864, 744);
      }

      // Radar Panel (Right)
      drawRoundedRect(ctx, 940, 86, 584, 700, 28);
      ctx.fillStyle = "rgba(15,23,42,0.68)";
      ctx.fill();
      ctx.strokeStyle = "rgba(148,163,184,0.2)";
      ctx.stroke();
      ctx.textAlign = "center";
      ctx.fillStyle = "#E2E8F0";
      ctx.font = `700 26px ${sans}`;
      ctx.fillText("主修学科三年均分率星图", 1232, 152);
      drawCanvasRadar(1232, 438, 180);
      ctx.fillStyle = "#94A3B8";
      ctx.font = `500 20px ${sans}`;
      ctx.fillText(`累计追踪 ${D.hero.kp_count.toLocaleString()} 条知识点印记`, 1232, 742);

      // Footer
      ctx.textAlign = "left";
      ctx.fillStyle = "#64748B";
      ctx.font = `500 20px ${sans}`;
      ctx.fillText(`愿每一次提笔与沉淀，都化作走向远方的底气。 · ${D.meta.start_date} ~ ${D.meta.end_date}`, 76, 846);
    }
  }

  /* ---------- 10. Methodology Modal & Wiring ---------- */
  function initControls() {
    // Major Chart Controls
    document.querySelectorAll("#majorModeBar .seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        majorMode = b.dataset.mode;
        document.querySelectorAll("#majorModeBar .seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        renderMajorLineChart();
      });
    });
    document.getElementById("toggleRawLine").addEventListener("change", (e) => {
      showRawLine = e.target.checked;
      renderMajorLineChart();
    });

    // Radar Year Bar
    const rBar = document.getElementById("radarYearBar");
    const yrs = D.meta.years || [];
    rBar.innerHTML =
      `<button class="seg-btn active" data-ry="all" type="button" style="padding:5px 10px;font-size:12px;">全部叠加</button>` +
      yrs
        .map(
          (y) =>
            `<button class="seg-btn" data-ry="${esc(y)}" type="button" style="padding:5px 10px;font-size:12px;">${esc(D.meta.grade_map[y] || y)}</button>`
        )
        .join("");
    rBar.querySelectorAll(".seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        radarSelection = b.dataset.ry;
        rBar.querySelectorAll(".seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        renderRadarChart();
      });
    });

    // Expand All Years toggle
    document.getElementById("btnToggleAllYears").addEventListener("click", () => {
      expandAllYears = !expandAllYears;
      renderYearlySection();
    });

    // Hall filter
    document.querySelectorAll("#hallFilterBar .seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        hallFilter = b.dataset.hall;
        document.querySelectorAll("#hallFilterBar .seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        renderHallGrid();
      });
    });

    // Poster Studio
    document.getElementById("posterNameInput").value = D.meta.student_name || "";
    document.getElementById("posterHideSchool").checked = !D.meta.school;
    document.querySelectorAll("#posterLayoutBar .seg-btn").forEach((b) => {
      b.addEventListener("click", () => {
        posterLayout = b.dataset.layout;
        document.querySelectorAll("#posterLayoutBar .seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        renderPosterCanvas();
      });
    });
    document.getElementById("posterNameInput").addEventListener("input", renderPosterCanvas);
    document.getElementById("posterHideSchool").addEventListener("change", renderPosterCanvas);
    document.getElementById("btnDownloadPoster").addEventListener("click", () => {
      const canvas = document.getElementById("posterCanvas");
      const link = document.createElement("a");
      link.download = `高中三年星轨纪念海报_${posterLayout === "portrait" ? "竖版" : "横版"}.png`;
      link.href = canvas.toDataURL("image/png");
      link.click();
    });

    // Print PDF
    const doPrint = () => {
      const prevExpand = expandAllYears;
      if (!expandAllYears) {
        expandAllYears = true;
        renderYearlySection();
      }
      setTimeout(() => {
        window.print();
        if (!prevExpand) {
          expandAllYears = false;
          renderYearlySection();
        }
      }, 150);
    };
    document.getElementById("btnPrint").addEventListener("click", doPrint);
    document.getElementById("btnPrintBottom").addEventListener("click", doPrint);

    // Methodology Modal
    const modal = document.getElementById("methodModal");
    const c = D.cleaning;
    document.getElementById("methodModalBody").innerHTML = `
      <p>为确保每一张图表真实可信、不产生误导，生成器在分析前执行了四级自动清洗：</p>
      <ul style="padding-left:18px;margin:8px 0;">
        <li><strong>同场大考智能去重合并</strong>：原始记录共 <strong>${c.raw_exam_count}</strong> 场，自动识别并合并原始分/赋分/补录/拆卷重复记录 <strong>${c.merged_duplicates}</strong> 场，最终得到 <strong>${c.clean_exam_count}</strong> 场独立有效考试（含 <strong>${c.major_exam_count}</strong> 场多科大考）。</li>
        <li><strong>真实满分重算</strong>：逐场按实际参考单科满分累加，修正系统将 6 科总分按 1050 满分折算导致得分率偏低的异常。</li>
        <li><strong>五等制与细分位次严格分轨</strong>：表格中五等制（A等~E等）的估算排名本质上是得分率映射而非真实年级排位；仅 <strong>A1~E 细分等级</strong>（本表共 ${c.true_rank_major_count} 场大考、${c.true_rank_paper_count} 科次单科）才作为真实独立位次展示。</li>
        <li><strong>完整卷与小题专项分离 &amp; 非考试项过滤</strong>：独立区分 ${c.full_paper_count} 份完整答卷与 ${c.mini_paper_count} 份小题/听力专项练，避免拉低单科均值；自动过滤 ${c.non_exam_filtered} 条非考试类问卷记录。</li>
      </ul>
    `;
    document.getElementById("btnMethodology").addEventListener("click", () => {
      modal.classList.add("open");
      modal.setAttribute("aria-hidden", "false");
    });
    const closeModal = () => {
      modal.classList.remove("open");
      modal.setAttribute("aria-hidden", "true");
    };
    document.getElementById("btnCloseModal").addEventListener("click", closeModal);
    modal.addEventListener("click", (e) => { if (e.target === modal) closeModal(); });
    document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeModal(); });

    // Footer
    document.getElementById("footerMeta").textContent =
      `数据范围 ${D.meta.start_date} 至 ${D.meta.end_date} · 有效考试 ${c.clean_exam_count} 场 · 生成于 ${D.meta.generated_at}`;

    // Scroll Reveal & Nav Scrollspy
    const revEls = document.querySelectorAll(".reveal");
    if (REDUCED_MOTION || !("IntersectionObserver" in window)) {
      revEls.forEach((el) => el.classList.add("in-view"));
    } else {
      const io = new IntersectionObserver(
        (entries) => {
          entries.forEach((en) => {
            if (en.isIntersecting) {
              en.target.classList.add("in-view");
              io.unobserve(en.target);
            }
          });
        },
        { threshold: 0.06, rootMargin: "0px 0px -30px 0px" }
      );
      revEls.forEach((el) => io.observe(el));
    }

    const navLinks = Array.from(document.querySelectorAll("#navLinks .nav-link"));
    const sections = navLinks.map((a) => document.querySelector(a.getAttribute("href"))).filter(Boolean);
    if ("IntersectionObserver" in window && sections.length) {
      const spy = new IntersectionObserver(
        (entries) => {
          entries.forEach((en) => {
            if (en.isIntersecting) {
              const id = "#" + en.target.id;
              navLinks.forEach((a) => a.classList.toggle("active", a.getAttribute("href") === id));
            }
          });
        },
        { rootMargin: "-30% 0px -55% 0px" }
      );
      sections.forEach((s) => spy.observe(s));
    }
  }

  /* ---------- Bootstrap ---------- */
  renderHero();
  initControls();
  renderMajorLineChart();
  renderRadarChart();
  renderQuadrantChart();
  renderSubRiver();
  renderYearlySection();
  renderTrueRankSection();
  renderCalendarAndMonthly();
  renderKpSection();
  renderHighlights();
  initArchiveControls();
  renderArchiveTable();
  renderPosterCanvas();
})();
"""


def render_html(payload: Dict[str, Any]) -> str:
    meta = payload["meta"]
    title_prefix = f"{meta['school']} · " if meta["school"] else ""
    page_title = f"{title_prefix}高中三年成绩星轨年鉴（{meta['year_span_text']}）"
    json_str = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    # 防止内嵌脚本提前闭合
    json_str = json_str.replace("</", "<\\/")
    html = HTML_TEMPLATE.replace("__PAGE_TITLE__", page_title)
    html = html.replace("__REPORT_JSON__", json_str)
    html = html.replace("__APP_SCRIPT__", APP_SCRIPT)
    return html


def main() -> None:
    parser = argparse.ArgumentParser(description="智学网高中成绩年度总结报告生成器（暗夜星轨单文件 HTML）")
    parser.add_argument("-i", "--input", default="智学网全部历史成绩总表.xlsx", help="输入 Excel 路径")
    parser.add_argument("-o", "--output", default="智学网高中三年年度总结报告.html", help="输出 HTML 路径")
    parser.add_argument("--name", default=None, help="封面与海报自定义昵称/署名")
    parser.add_argument("--school", default=None, help="手动指定学校名（默认从表格自动探测）")
    parser.add_argument("--hide-school", action="store_true", help="隐藏学校名（脱敏模式）")
    parser.add_argument("--dump-json", default=None, help="可选：导出清洗分析后的 JSON 以便调试")
    args = parser.parse_args()

    in_path = Path(args.input)
    if not in_path.exists():
        print(f"错误：找不到输入文件 {in_path}", file=sys.stderr)
        sys.exit(1)

    raw_data = load_workbook_data(in_path)
    cleaned = clean_and_classify(raw_data)
    payload = compute_analytics(cleaned, args)

    if args.dump_json:
        Path(args.dump_json).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    html = render_html(payload)
    out_path = Path(args.output)
    out_path.write_text(html, encoding="utf-8")

    c = payload["cleaning"]
    m = payload["meta"]
    print(f"[OK] 报告已生成: {out_path.resolve()}")
    print(
        f"     跨度 {m['start_date']} ~ {m['end_date']}（{m['span_days']} 天）| "
        f"有效考试 {c['clean_exam_count']} 场（合并重复 {c['merged_duplicates']} 场，过滤非考试 {c['non_exam_filtered']} 条）| "
        f"多科大考 {c['major_exam_count']} 场 | 真实细分位次大考 {c['true_rank_major_count']} 场"
    )


if __name__ == "__main__":
    main()
