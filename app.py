import io
import json
import re
from collections import Counter
from copy import copy
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

# ---------------------------------------------------------
# 0. 페이지 기본 설정 & 코카콜라 브랜드 테마 CSS
# ---------------------------------------------------------
st.set_page_config(
    page_title="Coca-Cola CLT Table Converter",
    page_icon="🥤",
    layout="wide",
)

COCA_COLA_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700;900&display=swap');

html, body, [class*="css"] {
    font-family: 'Noto Sans KR', sans-serif;
}

/* 상단 코카콜라 히어로 배너 */
.coke-hero {
    background: linear-gradient(125deg, #F40009 0%, #D40008 60%, #9E0006 100%);
    padding: 28px 34px;
    border-radius: 16px;
    color: #FFFFFF;
    position: relative;
    overflow: hidden;
    box-shadow: 0 10px 28px rgba(244, 0, 9, 0.22);
    margin-bottom: 24px;
}
.coke-hero::after {
    content: "";
    position: absolute;
    bottom: -24px;
    right: -40px;
    width: 340px;
    height: 110px;
    border: 6px solid rgba(255, 255, 255, 0.22);
    border-radius: 50%;
    transform: rotate(-10deg);
    pointer-events: none;
}
.coke-hero::before {
    content: "";
    position: absolute;
    top: -35px;
    right: 60px;
    width: 240px;
    height: 90px;
    border: 4px solid rgba(255, 255, 255, 0.14);
    border-radius: 50%;
    transform: rotate(-14deg);
    pointer-events: none;
}
.coke-badge-top {
    display: inline-block;
    background: rgba(255, 255, 255, 0.18);
    border: 1px solid rgba(255, 255, 255, 0.35);
    padding: 4px 12px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 0.8px;
    margin-bottom: 10px;
}
.coke-hero h1 {
    margin: 0;
    font-size: 28px;
    font-weight: 900;
    letter-spacing: -0.5px;
    color: #FFFFFF !important;
}
.coke-hero p {
    margin: 8px 0 0 0;
    font-size: 14px;
    color: rgba(255, 255, 255, 0.92);
}

/* 섹션 헤더 카드 스타일 */
.step-header {
    display: flex;
    align-items: center;
    gap: 10px;
    margin: 18px 0 10px 0;
    padding-bottom: 8px;
    border-bottom: 2px solid #F1E4E5;
}
.step-num {
    background: #F40009;
    color: #FFFFFF;
    font-weight: 900;
    font-size: 13px;
    width: 26px;
    height: 26px;
    border-radius: 50%;
    display: inline-flex;
    align-items: center;
    justify-content: center;
}
.step-title {
    font-size: 18px;
    font-weight: 800;
    color: #1A1A1A;
}

/* 파일 타입 배지 */
.pill {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    margin-right: 6px;
}
.pill-pct { background: #FFE5E7; color: #C80007; border: 1px solid #FFB8BC; }
.pill-n   { background: #EEF2F6; color: #2D3748; border: 1px solid #CBD5E0; }
.pill-sig { background: #1A1A1A; color: #FFFFFF; border: 1px solid #1A1A1A; }

/* 메트릭 카드 강조 */
div[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid #EFEFEF;
    border-left: 4px solid #F40009;
    border-radius: 12px;
    padding: 14px 18px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.03);
}

/* Primary 버튼 커스터마이징 */
div.stButton > button[kind="primary"], div.stDownloadButton > button[kind="primary"] {
    background: linear-gradient(90deg, #F40009 0%, #D40008 100%) !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
    padding: 0.65rem 1.2rem !important;
    box-shadow: 0 4px 14px rgba(244, 0, 9, 0.25) !important;
}
div.stButton > button[kind="primary"]:hover, div.stDownloadButton > button[kind="primary"]:hover {
    background: linear-gradient(90deg, #D40008 0%, #A80006 100%) !important;
    transform: translateY(-1px);
}

/* 사이드바 상단 포인트 */
section[data-testid="stSidebar"] {
    border-right: 1px solid #EFEFEF;
}
</style>
"""
st.markdown(COCA_COLA_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------
# 1. 텍스트 정규화 & 파일 타입 / 시트명 추론 유틸리티
# ---------------------------------------------------------
KOREAN_RE = re.compile(r"[가-힣]")


def has_korean(text: str) -> bool:
    return bool(KOREAN_RE.search(text or ""))


def clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).replace("\xa0", " ").replace("‐", "-").replace("–", "-")
    return re.sub(r"\s+", " ", s).strip()


def norm_key(text: str) -> str:
    s = clean_str(text).lower()
    s = re.sub(r"\(\s*[+-]?\d+\s*\)$", "", s).strip()
    s = re.sub(r"[^a-z0-9가-힣/]+", " ", s).strip()
    return s


def is_stat_row(label: str) -> bool:
    low = clean_str(label).lower()
    if not low:
        return False
    if low.startswith("◐"):
        return True
    if low in ("sub total", "subtotal", "total", "mean", "sd"):
        return True
    return any(
        low.startswith(k)
        for k in ("total positive", "total negative", "too strong", "too weak", "top2", "bottom2")
    )


def is_sig_footnote(label: str) -> bool:
    low = clean_str(label).lower()
    return (
        low.startswith("columnproportions")
        or low.startswith("columnmeans")
        or "minimum base:" in low
    )


def detect_table_type(filename: str, ws) -> str:
    """파일명과 시트 내부 서식을 이중 검사해 SIG / % / N 자동 판별"""
    if re.search(r"sig\b|sig\(", filename, re.IGNORECASE):
        return "SIG"
    for r in range(1, min(30, ws.max_row + 1)):
        if is_sig_footnote(str(ws.cell(r, 1).value or "")):
            return "SIG"

    if re.search(r"_%_|_pct_|_percent_", filename, re.IGNORECASE):
        return "%"
    if re.search(r"_N_|_count_|_freq_|_cnt_", filename, re.IGNORECASE):
        return "N"

    # 파일명만으로 불확실하면 시트 내부 sub total 값·서식으로 판별
    for r in range(1, min(60, ws.max_row + 1)):
        lbl = clean_str(ws.cell(r, 1).value).lower()
        if lbl in ("sub total", "subtotal", "total"):
            cell = ws.cell(r, 2)
            if cell.number_format and "." in cell.number_format:
                return "%"
            if isinstance(cell.value, (int, float)) and abs(cell.value - 100) < 0.01:
                return "%"
            return "N"
    return "%"


def extract_banner_order(filename: str) -> Tuple[int, int, str]:
    """파일명에서 배너 번호(1, 2, ..., 18_1, 18_2)를 추출해 자연 정렬 키 생성"""
    base = filename.rsplit(".", 1)[0]
    m_two = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_(\d+)_(\d+)_", base, re.IGNORECASE)
    if m_two:
        return (int(m_two.group(1)), int(m_two.group(2)), base)
    m_one = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_(\d+)_", base, re.IGNORECASE)
    if m_one:
        return (int(m_one.group(1)), 0, base)
    return (999, 0, base)


def suggest_sheet_name(filename: str, tbl_type: str) -> str:
    """% -> (%), N -> (N), SIG -> (%) 규칙으로 시트명 자동 생성 (최대 31자)"""
    suffix = "(N)" if tbl_type == "N" else "(%)"
    base = filename.rsplit(".", 1)[0]

    # Tag Face 패턴 (예: 18_1_Tag Face -> Tag Face SC(1)(%))
    m_tf = re.search(r"\d+_(\d+)_Tag\s*Face", base, re.IGNORECASE)
    if m_tf:
        return f"Tag Face SC({m_tf.group(1)}){suffix}"[:31]

    # 일반 패턴 (예: _%_1_Total_, _N_2_Gender_, _SIG(90_95)_1_Total_)
    m_std = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_\d+_([^_]+)_", base, re.IGNORECASE)
    if m_std:
        return f"{m_std.group(1).strip()}{suffix}"[:31]

    clean_base = re.sub(r"^\d+-\d+-\d+\s*\([^)]*\)\s*_?", "", base)
    return f"{(clean_base or base)[:27]}{suffix}"


def copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


# ---------------------------------------------------------
# 2. 설문지(Qnr) 영문-국문 병렬 파서
# ---------------------------------------------------------
def detect_sheet_delta(ws) -> Optional[int]:
    deltas = []
    max_r = min(ws.max_row, 150)
    max_c = min(ws.max_column, 100)

    for r in range(1, max_r + 1):
        row_vals = {}
        kr_cols = []
        for c in range(1, max_c + 1):
            v = clean_str(ws.cell(r, c).value)
            if v:
                row_vals[c] = v
                if has_korean(v):
                    kr_cols.append(c)
        if not kr_cols:
            continue
        first_kr = min(kr_cols)
        for c1, v1 in row_vals.items():
            if c1 >= first_kr:
                continue
            if len(v1) <= 12:
                for c2, v2 in row_vals.items():
                    if c2 > c1 + 5 and v1 == v2:
                        deltas.append(c2 - c1)
    if not deltas:
        return None
    return Counter(deltas).most_common(1)[0][0]


def parse_code_val(val) -> Optional[int]:
    s = clean_str(val)
    s = re.sub(r"[\.\)）]+$", "", s)
    if re.fullmatch(r"\d+", s):
        return int(s)
    if s.lower() in ("a", "b", "c", "d", "e"):
        return ord(s.lower()) - ord("a") + 1
    return None


def parse_qnr_workbook(file_bytes: bytes) -> Dict[str, dict]:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    mapping: Dict[str, dict] = {}

    def register(en_text: str, kr_text: str, code: Optional[int] = None):
        en_c = clean_str(en_text)
        kr_c = clean_str(kr_text)
        m_en = re.match(r"^(\d+)\s*[\.\)）]\s*(.+)$", en_c)
        m_kr = re.match(r"^(\d+)\s*[\.\)）]\s*(.+)$", kr_c)
        if m_en and m_kr and m_en.group(1) == m_kr.group(1):
            if code is None:
                code = int(m_en.group(1))
            en_c = m_en.group(2).strip()
            kr_c = m_kr.group(2).strip()

        if not en_c or not kr_c or len(en_c) > 160 or not has_korean(kr_c):
            return
        if en_c.startswith("*") or kr_c.startswith("*"):
            return

        key = norm_key(en_c)
        if not key:
            return
        prev = mapping.get(key)
        if prev is None or (prev.get("code") is None and code is not None):
            mapping[key] = {"en": en_c, "kr": kr_c, "code": code}

    for sname in wb.sheetnames:
        ws = wb[sname]
        delta = detect_sheet_delta(ws)
        if not delta:
            continue

        max_r, max_c = ws.max_row, ws.max_column
        for r in range(1, max_r + 1):
            for c in range(1, min(delta, max_c) + 1):
                raw_en = ws.cell(r, c).value
                if raw_en is None:
                    continue
                s_en = str(raw_en).strip()
                if not s_en or has_korean(s_en):
                    continue

                raw_kr = None
                for offset in (0, 1, -1, 2, -2):
                    tc = c + delta + offset
                    if delta < tc <= max_c:
                        cand = ws.cell(r, tc).value
                        if cand is not None and has_korean(str(cand)):
                            raw_kr = str(cand).strip()
                            break
                if not raw_kr:
                    continue

                if "\n" in s_en and "\n" in raw_kr:
                    en_parts = [p.strip() for p in s_en.splitlines() if p.strip()]
                    kr_parts = [p.strip() for p in raw_kr.splitlines() if p.strip()]
                    if len(en_parts) == 2 and len(kr_parts) == 2:
                        c_in = parse_code_val(en_parts[1])
                        if c_in is not None:
                            register(en_parts[0], kr_parts[0], c_in)
                            continue

                code = None
                if c > 1:
                    code = parse_code_val(ws.cell(r, c - 1).value)
                if code is None and r < max_r:
                    code = parse_code_val(ws.cell(r + 1, c).value)
                if code is None and r > 1:
                    code = parse_code_val(ws.cell(r - 1, c).value)

                register(s_en, raw_kr, code)

    fallback_defaults = {
        "somewhat too strong": ("약간 강하다", 4),
        "somewhat strong": ("약간 강하다", 4),
        "too strong": ("너무 강하다", 5),
        "just right": ("적당하다", 3),
        "somewhat too weak": ("약간 약하다", 2),
        "somewhat weak": ("약간 약하다", 2),
        "too weak": ("너무 약하다", 1),
        "strongly disagree": ("매우 동의하지 않는다", 1),
        "completely disagree": ("매우 동의하지 않는다", 1),
        "others": ("기타", None),
        "other": ("기타", None),
    }
    for k, (kr, cd) in fallback_defaults.items():
        if k not in mapping:
            mapping[k] = {"en": k, "kr": kr, "code": cd}

    return mapping


def lookup_mapping(en_label: str, qnr_map: Dict[str, dict]) -> Tuple[Optional[int], str, str]:
    s = clean_str(en_label)
    if not s:
        return None, "", "skip"

    if re.fullmatch(r"\d+", s):
        return int(s), s, "exact"

    m_num_prefix = re.match(r"^(\d+)\s+(.+)$", s)
    if m_num_prefix:
        num = int(m_num_prefix.group(1))
        _, kr_rest, status = lookup_mapping(m_num_prefix.group(2), qnr_map)
        if kr_rest:
            return num, f"{num} {kr_rest}", status

    m_q_prefix = re.match(r"^(Q\d+|T\d+|SC\d+)_(\d+)\s+(.+)$", s)
    if m_q_prefix:
        attr = m_q_prefix.group(3).strip()
        _, kr_attr, status = lookup_mapping(attr, qnr_map)
        return None, kr_attr if kr_attr else attr, status

    m_dot_prefix = re.match(r"^(\d+)\.\s*(.+)$", s)
    if m_dot_prefix:
        idx, attr = m_dot_prefix.group(1), m_dot_prefix.group(2).strip()
        _, kr_attr, status = lookup_mapping(attr, qnr_map)
        if kr_attr:
            return None, f"{idx}.{kr_attr}", status

    key = norm_key(s)
    if key in qnr_map:
        item = qnr_map[key]
        return item.get("code"), item.get("kr", ""), "exact"

    best_score, best_item = 0.0, None
    for k, item in qnr_map.items():
        score = SequenceMatcher(None, key, k).ratio()
        if score > best_score:
            best_score, best_item = score, item

    if best_item and best_score >= 0.78:
        return best_item.get("code"), best_item.get("kr", ""), f"fuzzy({best_score:.2f})"

    return None, "", "unmatched"


# ---------------------------------------------------------
# 3. DP 테이블 파싱 & 고유 라벨 추출
# ---------------------------------------------------------
def split_dp_tables(ws) -> List[List[int]]:
    tables, current = [], []
    for r in range(1, ws.max_row + 1):
        val = clean_str(ws.cell(r, 1).value)
        if val == "Home":
            if current:
                tables.append(current)
            current = [r]
        else:
            if current or val != "":
                current.append(r)
    if current:
        tables.append(current)
    return tables


def parse_question_header(title_raw: str) -> Tuple[Optional[str], str, Optional[str], Optional[str]]:
    s = clean_str(title_raw)
    m = re.match(r"^([A-Za-z]+\d+(?:_\d+)?)\s+(.+)$", s)
    if not m:
        return None, s, None, None

    raw_q, rest = m.group(1), m.group(2).strip()
    q_code = raw_q.split("_")[0] if re.match(r"^(Q|T)\d+_\d+$", raw_q) else raw_q

    m_attr = re.match(r"^(.+?-\s*\d+\s+)(.+?)(\s*\((?:SA|MA)\))?$", rest, re.IGNORECASE)
    if m_attr:
        prefix, attr_en, suffix = m_attr.group(1), m_attr.group(2).strip(), m_attr.group(3) or ""
        return q_code, rest, attr_en, f"{prefix}{{kr}}{suffix}"

    m_t1 = re.match(r"^(Frequency of Drinking)\s+(.+?)(\s*\((?:SA|MA)\))?$", rest, re.IGNORECASE)
    if m_t1 and "_" in raw_q:
        sub_n = raw_q.split("_")[1]
        attr_en = m_t1.group(2).strip()
        suffix = m_t1.group(3) or ""
        en_fixed = f"{m_t1.group(1)} - {sub_n} {attr_en}{suffix}"
        return q_code, en_fixed, attr_en, f"{m_t1.group(1)} - {sub_n} {{kr}}{suffix}"

    return q_code, rest, None, None


def extract_all_unique_labels(dp_meta_list: List[dict], qnr_map: Dict[str, dict]) -> pd.DataFrame:
    seen = {}
    for item in dp_meta_list:
        wb = openpyxl.load_workbook(io.BytesIO(item["bytes"]), data_only=True)
        ws = wb["Tables"] if "Tables" in wb.sheetnames else wb.active
        for rows in split_dp_tables(ws):
            title_row, base_row = None, None
            for r in rows:
                v = clean_str(ws.cell(r, 1).value)
                if v == "Home" or is_sig_footnote(v):
                    continue
                if title_row is None and v != "":
                    title_row = r
                    _, _, attr_en, _ = parse_question_header(v)
                    if attr_en:
                        k = norm_key(attr_en)
                        if k not in seen:
                            cd, kr, st_txt = lookup_mapping(attr_en, qnr_map)
                            seen[k] = {
                                "원본 영문 (DP)": attr_en,
                                "코드 (A열)": cd if cd is not None else "",
                                "국문 라벨 (C열)": kr,
                                "매칭 상태": st_txt,
                                "구분": "문항 속성",
                            }
                elif v.lower() == "all":
                    base_row = r
                    break

            if base_row is None:
                continue

            for r in rows:
                if r <= base_row:
                    continue
                v = clean_str(ws.cell(r, 1).value)
                if not v or is_stat_row(v) or re.fullmatch(r"\d{3}-\d{3}-\d{3}", v):
                    continue
                m_qp = re.match(r"^(?:Q\d+|T\d+|SC\d+)_\d+\s+(.+)$", v)
                target_en = m_qp.group(1).strip() if m_qp else v
                m_dp = re.match(r"^\d+\.\s*(.+)$", target_en)
                target_en = m_dp.group(1).strip() if m_dp else target_en

                k = norm_key(target_en)
                if k and k not in seen:
                    cd, kr, st_txt = lookup_mapping(target_en, qnr_map)
                    seen[k] = {
                        "원본 영문 (DP)": target_en,
                        "코드 (A열)": cd if cd is not None else "",
                        "국문 라벨 (C열)": kr,
                        "매칭 상태": st_txt,
                        "구분": "보기 항목",
                    }

    df = pd.DataFrame(list(seen.values()))
    if not df.empty:
        df["_ord"] = df["매칭 상태"].apply(
            lambda x: 0 if x == "unmatched" else (1 if str(x).startswith("fuzzy") else 2)
        )
        df = df.sort_values(["_ord", "구분", "원본 영문 (DP)"]).drop(columns=["_ord"]).reset_index(drop=True)
    return df


# ---------------------------------------------------------
# 4. 클라이언트 포맷 변환 엔진 (%, N, SIG 완벽 대응)
# ---------------------------------------------------------
INTENSITY_SCORE_MAP = {
    "too strong": ("Too strong (+2)", "너무 강하다 (+2)", 5),
    "somewhat too strong": ("Somewhat too strong (+1)", "약간 강하다 (+1)", 4),
    "somewhat strong": ("Somewhat too strong (+1)", "약간 강하다 (+1)", 4),
    "just right": ("Just right (0)", "적당하다 (0)", 3),
    "somewhat too weak": ("Somewhat too weak (-1)", "약간 약하다 (-1)", 2),
    "somewhat weak": ("Somewhat too weak (-1)", "약간 약하다 (-1)", 2),
    "too weak": ("Too weak (-2)", "너무 약하다 (-2)", 1),
}


def build_client_workbook(
    dp_items: List[dict],
    custom_map: Dict[str, dict],
    remove_ma_subtotal: bool = True,
    add_intensity_scores: bool = True,
) -> bytes:
    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)

    used_sheet_names = set()

    for item in dp_items:
        # 시트명 중복 방지 (최대 31자)
        raw_name = item["sheet_name"].strip()[:31]
        sheet_name = raw_name
        dup_i = 2
        while sheet_name in used_sheet_names:
            suffix = f"_{dup_i}"
            sheet_name = raw_name[: 31 - len(suffix)] + suffix
            dup_i += 1
        used_sheet_names.add(sheet_name)

        src_wb = openpyxl.load_workbook(io.BytesIO(item["bytes"]), data_only=False)
        src_ws = src_wb["Tables"] if "Tables" in src_wb.sheetnames else src_wb.active
        is_sig_sheet = item.get("type") == "SIG"

        dst_ws = out_wb.create_sheet(title=sheet_name)
        dst_ws.views.sheetView[0].showGridLines = False

        src_merges = list(src_ws.merged_cells.ranges)
        tables = split_dp_tables(src_ws)
        row_map: Dict[int, int] = {}
        out_r = 1

        for t_rows in tables:
            title_row, base_row, title_raw = None, None, ""
            for r in t_rows:
                v = clean_str(src_ws.cell(r, 1).value)
                if v == "Home" or is_sig_footnote(v):
                    continue
                if title_row is None and v != "":
                    title_row = r
                    title_raw = v
                elif v.lower() == "all":
                    base_row = r
                    break

            is_ma = "(ma)" in title_raw.lower()
            is_intensity = "intensity" in title_raw.lower()
            q_code, title_en, attr_en, kr_template = parse_question_header(title_raw)
            is_summary_table = any(
                kw in title_raw.lower()
                for kw in (
                    "mean",
                    "total strong",
                    "just right",
                    "total weak",
                    "total posit",
                    "total negat",
                    "- w+",
                    "- m+",
                )
            )

            summary_prefix = ""
            if is_summary_table:
                m_sp = re.match(r"^(?:Q\d+|T\d+|SC\d+)\s+(.+?)\s*[-–]", title_raw)
                if m_sp:
                    summary_prefix = m_sp.group(1).strip()

            for r in t_rows:
                src_a_cell = src_ws.cell(r, 1)
                src_a = clean_str(src_a_cell.value)

                # MA 문항 sub Total 제거 옵션
                if remove_ma_subtotal and is_ma and src_a.lower() in ("sub total", "subtotal"):
                    continue

                row_map[r] = out_r
                if src_ws.row_dimensions[r].height:
                    dst_ws.row_dimensions[out_r].height = src_ws.row_dimensions[r].height

                # 1) Home 행: 빈 행 유지
                if src_a == "Home":
                    out_r += 1
                    continue

                # 2) 데이터 영역 복사 (원본 B열~ -> 출력 D열~, SIG 빨간 알파벳 열 포함 전부 보존)
                for c in range(2, src_ws.max_column + 1):
                    src_cell = src_ws.cell(r, c)
                    dst_cell = dst_ws.cell(out_r, c + 2)
                    dst_cell.value = src_cell.value
                    copy_cell_style(src_cell, dst_cell)

                cell_a = dst_ws.cell(out_r, 1)
                cell_b = dst_ws.cell(out_r, 2)
                cell_c = dst_ws.cell(out_r, 3)

                # 3) 문항 타이틀 행
                if r == title_row:
                    cell_a.value = q_code
                    cell_b.value = title_en
                    if attr_en and kr_template:
                        _, kr_attr, _ = lookup_mapping(attr_en, custom_map)
                        cell_c.value = kr_template.format(kr=kr_attr if kr_attr else attr_en)
                    else:
                        cell_c.value = title_en
                    for target in (cell_a, cell_b, cell_c):
                        copy_cell_style(src_a_cell, target)

                # 4) SIG 주석행 (ColumnProportions / ColumnMeans -> B열에만 단독 배치!)
                elif is_sig_footnote(src_a):
                    cell_b.value = src_a_cell.value
                    copy_cell_style(src_a_cell, cell_b)

                # 5) Base 행 ("All" -> "Base: All")
                elif r == base_row:
                    cell_b.value = "Base: All"
                    cell_c.value = None
                    copy_cell_style(src_a_cell, cell_b)
                    copy_cell_style(src_a_cell, cell_c)

                # 6) 배너 헤더 행 (Total / CTL / (A) 등의 좌측 테두리 박스)
                elif base_row is not None and r < base_row:
                    has_border = bool(
                        src_a_cell.border
                        and any(
                            side and side.style
                            for side in (
                                src_a_cell.border.top,
                                src_a_cell.border.bottom,
                                src_a_cell.border.left,
                                src_a_cell.border.right,
                            )
                        )
                    )
                    if src_a_cell.value is not None or has_border:
                        cell_b.value = src_a_cell.value
                        cell_c.value = src_a_cell.value
                        copy_cell_style(src_a_cell, cell_b)
                        copy_cell_style(src_a_cell, cell_c)

                # 7) 본문 보기 / Summary / 통계 행
                elif base_row is not None and r > base_row and src_a != "":
                    copy_cell_style(src_a_cell, cell_b)
                    copy_cell_style(src_a_cell, cell_c)

                    if is_stat_row(src_a):
                        lbl = "sub total" if (not is_sig_sheet and src_a.lower() == "total") else src_a
                        cell_b.value = lbl
                        cell_c.value = lbl
                    elif re.fullmatch(r"\d{3}-\d{3}-\d{3}", src_a):
                        cell_b.value = src_a
                        cell_c.value = src_a
                    elif is_summary_table:
                        m_qp = re.match(r"^(?:Q\d+|T\d+|SC\d+)_(\d+)\s+(.+)$", src_a)
                        m_dp = re.match(r"^(\d+)\.\s*(.+)$", src_a)
                        if m_qp:
                            sub_i, attr = m_qp.group(1), m_qp.group(2).strip()
                            _, kr_attr, _ = lookup_mapping(attr, custom_map)
                            pfx = f"{summary_prefix}-{sub_i} " if summary_prefix else f"{sub_i} "
                            cell_b.value = f"{pfx}{attr}"
                            cell_c.value = f"{pfx}{kr_attr if kr_attr else attr}"
                        elif m_dp:
                            sub_i, attr = m_dp.group(1), m_dp.group(2).strip()
                            _, kr_attr, _ = lookup_mapping(attr, custom_map)
                            cell_b.value = f"{sub_i}.{attr}"
                            cell_c.value = f"{sub_i}.{kr_attr if kr_attr else attr}"
                        else:
                            _, kr_val, _ = lookup_mapping(src_a, custom_map)
                            cell_b.value = src_a
                            cell_c.value = kr_val if kr_val else src_a
                    else:
                        nk = norm_key(src_a)
                        if add_intensity_scores and is_intensity and nk in INTENSITY_SCORE_MAP:
                            en_out, kr_out, code_out = INTENSITY_SCORE_MAP[nk]
                            cell_a.value = code_out
                            cell_b.value = en_out
                            cell_c.value = kr_out
                        else:
                            code_out, kr_out, _ = lookup_mapping(src_a, custom_map)
                            cell_a.value = code_out
                            cell_b.value = src_a
                            cell_c.value = kr_out if kr_out else src_a

                        if cell_a.value is not None:
                            cell_a.font = Font(name="Calibri", size=10)
                            cell_a.alignment = Alignment(horizontal="left", vertical="top")

                out_r += 1

        # 병합 셀 복원 (+2열 쉬프트)
        for mrange in src_merges:
            if mrange.min_row in row_map and mrange.max_row in row_map:
                new_r1 = row_map[mrange.min_row]
                new_r2 = row_map[mrange.max_row]
                new_c1 = mrange.min_col + 2 if mrange.min_col >= 2 else mrange.min_col + 1
                new_c2 = mrange.max_col + 2 if mrange.max_col >= 2 else mrange.max_col + 1
                dst_ws.merge_cells(
                    start_row=new_r1, start_column=new_c1, end_row=new_r2, end_column=new_c2
                )

        # 열 너비 최적화 (SIG 알파벳 열 너비 5.0 등 원본 너비 그대로 유지!)
        dst_ws.column_dimensions["A"].width = 9
        dst_ws.column_dimensions["B"].width = 48
        dst_ws.column_dimensions["C"].width = 42
        for c in range(4, src_ws.max_column + 3):
            col_letter = get_column_letter(c)
            orig_letter = get_column_letter(c - 2)
            orig_w = src_ws.column_dimensions[orig_letter].width
            if is_sig_sheet:
                dst_ws.column_dimensions[col_letter].width = orig_w if orig_w else 8
            else:
                dst_ws.column_dimensions[col_letter].width = orig_w if orig_w else 13

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ---------------------------------------------------------
# 5. Streamlit UI (코카콜라 테마)
# ---------------------------------------------------------
st.markdown(
    """
    <div class="coke-hero">
        <div class="coke-badge-top">COCA-COLA CLIENT DELIVERABLE AUTOMATION</div>
        <h1>🥤 DP → Client Table 자동 변환기</h1>
        <p>1차 납품(<b>% + N</b>)과 2차 유의차 납품(<b>SIG %</b>)을 자동 감지하고, 설문지(Qnr) 기반 코드·국문 라벨을 일괄 매핑합니다.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# 사이드바 설정
with st.sidebar:
    st.markdown("### 🥤 변환 옵션")
    opt_remove_ma_sub = st.checkbox("MA 문항의 'sub Total' 행 삭제", value=True)
    opt_intensity_score = st.checkbox("Intensity 척도 (+2)~(-2) 표기", value=True)

    st.divider()
    st.markdown("### 📦 1차 (% + N) 출력 방식")
    merge_mode = st.radio(
        "파일 구성 선택",
        options=[
            "통합 1개 파일 (%와 N 배너별 나란히 배치)",
            "통합 1개 파일 (% 시트 전체 → N 시트 전체)",
            "분리 2개 파일 (% 전용 + N 전용 각각 생성)",
        ],
        index=0,
    )

    st.divider()
    st.markdown("### 💾 매핑 사전 재사용 (1차 → 2차 SIG)")
    st.caption("1차 납품 때 검수 후 저장한 JSON을 올리면, 2차 SIG 납품 시 라벨 검수 없이 즉시 변환됩니다.")
    uploaded_dict_json = st.file_uploader("저장된 매핑 사전 (.json)", type=["json"])

# Step 1: 업로드 영역
st.markdown('<div class="step-header"><span class="step-num">1</span><span class="step-title">설문지(Qnr) 및 DP 테이블 파일 업로드</span></div>', unsafe_allow_html=True)

u_col1, u_col2 = st.columns([1, 1.6])
with u_col1:
    qnr_file = st.file_uploader("📄 영문/국문 병렬 설문지 (.xlsx)", type=["xlsx"])
with u_col2:
    dp_files = st.file_uploader(
        "📊 DP 원본 엑셀 파일 — % / N / SIG 파일 모두 지원 (다중 선택)",
        type=["xlsx"],
        accept_multiple_files=True,
    )

if qnr_file and dp_files:
    qnr_bytes = qnr_file.getvalue()

    @st.cache_data(show_spinner="설문지(Qnr)에서 영/한 라벨과 보기 코드를 추출하는 중...")
    def cached_parse_qnr(b: bytes):
        return parse_qnr_workbook(b)

    qnr_map = cached_parse_qnr(qnr_bytes)

    # 세션 내 이전 검수 사전 또는 업로드된 JSON 병합
    if "saved_custom_map" in st.session_state:
        qnr_map = {**qnr_map, **st.session_state["saved_custom_map"]}
    if uploaded_dict_json is not None:
        try:
            loaded = json.loads(uploaded_dict_json.getvalue().decode("utf-8"))
            qnr_map = {**qnr_map, **loaded}
            st.sidebar.success(f"✅ JSON 사전 {len(loaded)}개 항목 적용됨")
        except Exception as e:
            st.sidebar.error(f"JSON 로드 오류: {e}")

    # 업로드된 DP 파일 자동 분류 & 배너 번호 기준 자연 정렬
    dp_meta_list = []
    for f in dp_files:
        fbytes = f.getvalue()
        wb_tmp = openpyxl.load_workbook(io.BytesIO(fbytes), read_only=True, data_only=True)
        ws_tmp = wb_tmp["Tables"] if "Tables" in wb_tmp.sheetnames else wb_tmp.active
        tbl_type = detect_table_type(f.name, ws_tmp)
        wb_tmp.close()

        dp_meta_list.append(
            {
                "filename": f.name,
                "bytes": fbytes,
                "type": tbl_type,
                "banner_key": extract_banner_order(f.name),
                "sheet_name": suggest_sheet_name(f.name, tbl_type),
            }
        )

    # 자연 정렬 적용
    type_rank = {"%": 0, "N": 1, "SIG": 2}
    if merge_mode.startswith("통합 1개 파일 (%와 N 배너별"):
        dp_meta_list.sort(key=lambda x: (x["banner_key"], type_rank[x["type"]]))
    else:
        dp_meta_list.sort(key=lambda x: (type_rank[x["type"]], x["banner_key"]))

    # 감지된 파일 타입 요약 배지
    cnt_pct = sum(1 for x in dp_meta_list if x["type"] == "%")
    cnt_n = sum(1 for x in dp_meta_list if x["type"] == "N")
    cnt_sig = sum(1 for x in dp_meta_list if x["type"] == "SIG")

    st.markdown(
        f"""
        <div style="margin: 8px 0 4px 0;">
            감지된 파일 유형:
            <span class="pill pill-pct">% 테이블 {cnt_pct}개</span>
            <span class="pill pill-n">N수 테이블 {cnt_n}개</span>
            <span class="pill pill-sig">SIG 유의차 테이블 {cnt_sig}개</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Step 2: 시트명 및 순서 확인
    st.markdown('<div class="step-header"><span class="step-num">2</span><span class="step-title">자동 매칭된 시트명 & 순서 확인</span></div>', unsafe_allow_html=True)

    sheet_cfg_df = pd.DataFrame(
        [
            {
                "순서": i + 1,
                "유형": x["type"],
                "원본 DP 파일명": x["filename"],
                "출력 시트명 (최대 31자)": x["sheet_name"],
                "포함": True,
            }
            for i, x in enumerate(dp_meta_list)
        ]
    )
    edited_sheets = st.data_editor(
        sheet_cfg_df,
        use_container_width=True,
        hide_index=True,
        disabled=["원본 DP 파일명"],
        column_config={
            "유형": st.column_config.SelectboxColumn("유형", options=["%", "N", "SIG"], width="small"),
            "순서": st.column_config.NumberColumn("순서", width="small"),
            "포함": st.column_config.CheckboxColumn("포함", width="small"),
        },
    )

    # Step 3: 영문 ↔ 국문·코드 매핑 검수
    st.markdown('<div class="step-header"><span class="step-num">3</span><span class="step-title">영문 ↔ 국문·코드 매핑 검수</span></div>', unsafe_allow_html=True)

    labels_df = extract_all_unique_labels(dp_meta_list, qnr_map)
    total_cnt = len(labels_df)
    unmatched_cnt = int((labels_df["매칭 상태"] == "unmatched").sum()) if total_cnt else 0
    fuzzy_cnt = int(labels_df["매칭 상태"].astype(str).str.startswith("fuzzy").sum()) if total_cnt else 0

    m1, m2, m3 = st.columns(3)
    m1.metric("추출된 고유 라벨", f"{total_cnt}개")
    m2.metric("자동 매칭 완료", f"{total_cnt - unmatched_cnt}개", delta=f"유사매칭 {fuzzy_cnt}개" if fuzzy_cnt else "완벽 매칭")
    m3.metric("검수 필요 (미매칭)", f"{unmatched_cnt}개")

    show_only_check = st.checkbox("미매칭 / 유사매칭 항목만 필터링해서 보기", value=(unmatched_cnt > 0))
    display_df = (
        labels_df[labels_df["매칭 상태"] != "exact"].copy()
        if show_only_check and not labels_df.empty
        else labels_df.copy()
    )

    edited_labels = st.data_editor(
        display_df,
        use_container_width=True,
        hide_index=True,
        disabled=["원본 영문 (DP)", "매칭 상태", "구분"],
        height=350,
    )

    # 최종 매핑 사전 결합 & 세션 캐싱 (2차 SIG 전환 시 재사용)
    final_map = dict(qnr_map)
    for df_part in (labels_df, edited_labels):
        for _, row in df_part.iterrows():
            k = norm_key(row["원본 영문 (DP)"])
            final_map[k] = {
                "en": row["원본 영문 (DP)"],
                "kr": str(row["국문 라벨 (C열)"]),
                "code": parse_code_val(row["코드 (A열)"]),
            }
    st.session_state["saved_custom_map"] = final_map

    st.download_button(
        label="💾 검수 완료 매핑 사전 JSON 저장 (2차 SIG 납품 시 그대로 재사용)",
        data=json.dumps(final_map, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="CocaCola_Qnr_Mapping.json",
        mime="application/json",
    )

    # Step 4: 최종 파일 생성 및 다운로드
    st.markdown('<div class="step-header"><span class="step-num">4</span><span class="step-title">클라이언트 포맷 엑셀 생성</span></div>', unsafe_allow_html=True)

    default_out = "CocaCola_Client_Tables_SIG.xlsx" if (cnt_sig > 0 and cnt_pct == 0 and cnt_n == 0) else "CocaCola_Client_Tables.xlsx"
    out_name_base = st.text_input("기본 출력 파일명 (.xlsx)", value=default_out)

    if st.button("🚀 코카콜라 클라이언트 포맷으로 변환 실행", type="primary", use_container_width=True):
        selected_rows = edited_sheets[edited_sheets["포함"]].sort_values("순서")
        bytes_lookup = {x["filename"]: x["bytes"] for x in dp_meta_list}

        ordered_items = [
            {
                "sheet_name": str(r["출력 시트명 (최대 31자)"]).strip(),
                "type": r["유형"],
                "bytes": bytes_lookup[r["원본 DP 파일명"]],
            }
            for _, r in selected_rows.iterrows()
        ]

        pct_items = [x for x in ordered_items if x["type"] == "%"]
        n_items = [x for x in ordered_items if x["type"] == "N"]
        sig_items = [x for x in ordered_items if x["type"] == "SIG"]

        clean_stem = out_name_base[:-5] if out_name_base.lower().endswith(".xlsx") else out_name_base

        with st.spinner("클라이언트 양식·병합 셀·SIG 서식을 적용해 엑셀을 생성하는 중..."):
            downloads = []

            # 1차 (% + N) 처리
            if pct_items or n_items:
                if merge_mode.startswith("분리 2개 파일"):
                    if pct_items:
                        downloads.append((f"📥 {clean_stem}_PCT(%).xlsx 다운로드 ({len(pct_items)}개 시트)", f"{clean_stem}_PCT.xlsx", build_client_workbook(pct_items, final_map, opt_remove_ma_sub, opt_intensity_score)))
                    if n_items:
                        downloads.append((f"📥 {clean_stem}_N.xlsx 다운로드 ({len(n_items)}개 시트)", f"{clean_stem}_N.xlsx", build_client_workbook(n_items, final_map, opt_remove_ma_sub, opt_intensity_score)))
                else:
                    combined_1st = [x for x in ordered_items if x["type"] in ("%", "N")]
                    downloads.append((f"📥 {clean_stem}.xlsx 다운로드 (1차 %/N 통합 · {len(combined_1st)}개 시트)", f"{clean_stem}.xlsx", build_client_workbook(combined_1st, final_map, opt_remove_ma_sub, opt_intensity_score)))

            # 2차 SIG 처리 (1차와 섞여 올라와도 SIG는 별도 2차 파일로 깔끔하게 분리 생성)
            if sig_items:
                sig_fname = f"{clean_stem}.xlsx" if not (pct_items or n_items) else f"{clean_stem}_SIG.xlsx"
                downloads.append((f"📥 {sig_fname} 다운로드 (2차 SIG % 전용 · {len(sig_items)}개 시트)", sig_fname, build_client_workbook(sig_items, final_map, opt_remove_ma_sub, opt_intensity_score)))

        st.success(f"변환 완료! 총 {len(downloads)}개 결과 파일이 준비되었습니다.")
        for label, fname, data_bytes in downloads:
            st.download_button(
                label=label,
                data=data_bytes,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )
else:
    st.info("👆 위에서 설문지(Qnr)와 DP 테이블 파일(`%`, `N`, 또는 `SIG`)을 업로드하면 자동으로 유형을 감지해 변환을 시작합니다.")
