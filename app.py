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

div[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid #EFEFEF;
    border-left: 4px solid #F40009;
    border-radius: 12px;
    padding: 14px 18px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.03);
}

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
    """통계/요약 행 판별 ('Too strong', 'Too weak' 실제 보기 오탐 방지)"""
    low = clean_str(label).lower()
    if not low:
        return False
    if low.startswith("◐"):
        return True
    if low in ("sub total", "subtotal", "total", "mean", "sd", "median"):
        return True
    return any(
        low.startswith(k)
        for k in (
            "total positive",
            "total negative",
            "too strong total",
            "too weak total",
            "top2",
            "bottom2",
        )
    )


def is_sig_footnote(label: str) -> bool:
    low = clean_str(label).lower()
    return (
        low.startswith("columnproportions")
        or low.startswith("columnmeans")
        or "minimum base:" in low
    )


def cell_has_box_border(cell) -> bool:
    """테이블 내부 빈 구분행(예: Base: All 밑 행)처럼 좌/우 테두리가 있는 박스 셀인지 판별"""
    b = cell.border
    if b and ((b.left and b.left.style) or (b.right and b.right.style)):
        return True
    if cell.fill and cell.fill.fill_type:
        return True
    return False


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
    base = filename.rsplit(".", 1)[0]
    m_two = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_(\d+)_(\d+)_", base, re.IGNORECASE)
    if m_two:
        return (int(m_two.group(1)), int(m_two.group(2)), base)
    m_one = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_(\d+)_", base, re.IGNORECASE)
    if m_one:
        return (int(m_one.group(1)), 0, base)
    return (999, 0, base)


def suggest_sheet_name(filename: str, tbl_type: str) -> str:
    """31자 제한 내에서도 끝의 (%) / (N) 접미사가 절대 잘리지 않도록 생성"""
    suffix = "(N)" if tbl_type == "N" else "(%)"
    max_body = 31 - len(suffix)
    base = filename.rsplit(".", 1)[0]

    m_tf = re.search(r"\d+_(\d+)_Tag\s*Face", base, re.IGNORECASE)
    if m_tf:
        body = f"Tag Face SC({m_tf.group(1)})"
        return f"{body[:max_body]}{suffix}"

    m_std = re.search(r"_(?:%|N|SIG(?:\([^)]*\))?)_\d+_([^_]+)_", base, re.IGNORECASE)
    if m_std:
        body = m_std.group(1).strip()
        return f"{body[:max_body]}{suffix}"

    clean_base = re.sub(r"^\d+-\d+-\d+\s*\([^)]*\)\s*_?", "", base)
    body = (clean_base or base).strip()
    return f"{body[:max_body]}{suffix}"


def copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


# ---------------------------------------------------------
# 2. 설문지(Qnr) 문항별 스코프 + 병합 범위 인식 파서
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


def get_merge_span(ws, r: int, c: int) -> Tuple[int, int]:
    for m in ws.merged_cells.ranges:
        if m.min_row <= r <= m.max_row and m.min_col <= c <= m.max_col:
            return m.min_col, m.max_col
    return c, c


def detect_q_id_in_row(ws, r: int, sname: str) -> Optional[str]:
    v1 = clean_str(ws.cell(r, 1).value)
    v2 = clean_str(ws.cell(r, 2).value)
    for cand in (v1, v2):
        if re.fullmatch(r"(?:Q|T|F|SC)\d+(?:_\d+)?", cand, re.IGNORECASE):
            return cand.upper()
    if sname.upper().startswith("SC") and re.fullmatch(r"\d{1,2}", v1):
        return f"SC{v1}"
    return None


def parse_qnr_workbook(file_bytes: bytes) -> Tuple[Dict[str, dict], Dict[str, Dict[str, dict]]]:
    """
    설문지에서 글로벌 사전(global_map)과 문항별 스코프 사전(scoped_map)을 함께 추출
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    global_map: Dict[str, dict] = {}
    scoped_map: Dict[str, Dict[str, dict]] = {}

    def register(en_text: str, kr_text: str, code: Optional[int], q_ids: List[str]):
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
        if re.fullmatch(r"[\d\.\)）]+", en_c):
            return
        if en_c.startswith("*") or kr_c.startswith("*"):
            return

        key = norm_key(en_c)
        if not key:
            return

        entry = {"en": en_c, "kr": kr_c, "code": code}
        prev = global_map.get(key)
        if prev is None or (prev.get("code") is None and code is not None):
            global_map[key] = entry

        for qid in q_ids:
            if not qid:
                continue
            qdict = scoped_map.setdefault(qid, {})
            qprev = qdict.get(key)
            if qprev is None or (qprev.get("code") is None and code is not None):
                qdict[key] = entry
            if re.match(r"^others?\s*\(", en_c, re.IGNORECASE) and "others" not in qdict:
                kr_short = re.sub(r"\s*\(.*$", "", kr_c).strip() or "기타"
                qdict["others"] = {"en": "Others", "kr": kr_short, "code": code}

    for sname in wb.sheetnames:
        ws = wb[sname]
        delta = detect_sheet_delta(ws)
        if not delta:
            continue

        max_r, max_c = ws.max_row, ws.max_column
        active_q_ids: List[str] = []

        for r in range(1, max_r + 1):
            new_q = detect_q_id_in_row(ws, r, sname)
            if new_q:
                if len(active_q_ids) >= 1 and any(
                    q in scoped_map and len(scoped_map[q]) > 2 for q in active_q_ids
                ):
                    active_q_ids = [new_q]
                elif new_q not in active_q_ids:
                    active_q_ids.append(new_q)

            for c in range(1, min(delta, max_c) + 1):
                cv = clean_str(ws.cell(r, c).value)
                if re.fullmatch(r"(?:SC|F|T|Q)\d+", cv):
                    if cv not in active_q_ids:
                        active_q_ids.append(cv)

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

                # Case A: 셀 내부 줄바꿈 코드 ("Too Strong\n5")
                if "\n" in s_en and "\n" in raw_kr:
                    en_parts = [p.strip() for p in s_en.splitlines() if p.strip()]
                    kr_parts = [p.strip() for p in raw_kr.splitlines() if p.strip()]
                    if len(en_parts) == 2 and len(kr_parts) == 2:
                        c_in = parse_code_val(en_parts[1])
                        if c_in is not None:
                            register(en_parts[0], kr_parts[0], c_in, active_q_ids)
                            continue

                # Case B: 병합 범위를 고려한 코드 탐색 (왼쪽 -> 아래 행 병합범위 -> 위 행 병합범위)
                code = None
                c_min, c_max = get_merge_span(ws, r, c)
                if c_min > 1:
                    code = parse_code_val(ws.cell(r, c_min - 1).value)
                if code is None and r < max_r:
                    for tc in range(c_min, min(c_max + 2, delta)):
                        code = parse_code_val(ws.cell(r + 1, tc).value)
                        if code is not None:
                            break
                if code is None and r > 1:
                    for tc in range(c_min, min(c_max + 2, delta)):
                        code = parse_code_val(ws.cell(r - 1, tc).value)
                        if code is not None:
                            break

                register(s_en, raw_kr, code, active_q_ids)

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
        if k not in global_map:
            global_map[k] = {"en": k, "kr": kr, "code": cd}

    return global_map, scoped_map


def lookup_mapping(
    en_label: str,
    global_map: Dict[str, dict],
    scoped_map: Optional[Dict[str, Dict[str, dict]]] = None,
    q_code: Optional[str] = None,
    user_overrides: Optional[Dict[str, dict]] = None,
) -> Tuple[Optional[int], str, str]:
    """우선순위: 사용자 수동 수정 -> 문항별 정확 매칭 -> 글로벌 정확 매칭 -> 숫자접두사 -> 유사도 매칭"""
    s = clean_str(en_label)
    if not s:
        return None, "", "skip"

    if re.fullmatch(r"\d+", s):
        return int(s), s, "exact"

    key = norm_key(s)

    # 0) 사용자가 3단계 검수 테이블에서 직접 수정한 항목 최우선
    if user_overrides and key in user_overrides:
        ov = user_overrides[key]
        return ov.get("code"), ov.get("kr", ""), "manual"

    # 1) 문항별 스코프 정확 매칭
    q_candidates = []
    if q_code:
        q_u = q_code.upper()
        q_candidates.append(q_u)
        if "_" in q_u:
            q_candidates.append(q_u.split("_")[0])

    if scoped_map:
        for qc in q_candidates:
            qdict = scoped_map.get(qc, {})
            if key in qdict:
                item = qdict[key]
                return item.get("code"), item.get("kr", ""), "exact(q)"

    # 2) 글로벌 정확 매칭 ("3 times or more a day"가 숫자 분리되지 않도록 여기서 선 매칭)
    if key in global_map:
        item = global_map[key]
        return item.get("code"), item.get("kr", ""), "exact"

    # 3) "0 Not satisfied at all", "10 Very satisfied" 형태 (나머지가 사전에 있을 때만)
    m_num_prefix = re.match(r"^(\d+)\s+(.+)$", s)
    if m_num_prefix:
        num = int(m_num_prefix.group(1))
        rest = m_num_prefix.group(2)
        rk = norm_key(rest)
        if rk in global_map:
            return num, f"{num} {global_map[rk]['kr']}", "exact"

    # 4) Summary 패턴 ("Q4_1 Aroma", "1.Powerade")
    m_q_prefix = re.match(r"^(Q\d+|T\d+|SC\d+)_(\d+)\s+(.+)$", s)
    if m_q_prefix:
        attr = m_q_prefix.group(3).strip()
        _, kr_attr, status = lookup_mapping(attr, global_map, scoped_map, q_code, user_overrides)
        return None, kr_attr if kr_attr else attr, status

    m_dot_prefix = re.match(r"^(\d+)\.\s*(.+)$", s)
    if m_dot_prefix:
        idx, attr = m_dot_prefix.group(1), m_dot_prefix.group(2).strip()
        _, kr_attr, status = lookup_mapping(attr, global_map, scoped_map, q_code, user_overrides)
        if kr_attr:
            return None, f"{idx}.{kr_attr}", status

    # 5) 문항별 유사도 매칭 -> 글로벌 유사도 매칭
    if scoped_map:
        for qc in q_candidates:
            qdict = scoped_map.get(qc, {})
            best_sc, best_it = 0.0, None
            for k, item in qdict.items():
                sc = SequenceMatcher(None, key, k).ratio()
                if sc > best_sc:
                    best_sc, best_it = sc, item
            if best_it and best_sc >= 0.78:
                return best_it.get("code"), best_it.get("kr", ""), f"fuzzy-q({best_sc:.2f})"

    best_score, best_item = 0.0, None
    for k, item in global_map.items():
        score = SequenceMatcher(None, key, k).ratio()
        if score > best_score:
            best_score, best_item = score, item

    if best_item and best_score >= 0.78:
        return best_item.get("code"), best_item.get("kr", ""), f"fuzzy({best_score:.2f})"

    return None, "", "unmatched"


def resolve_table_codes(codes: List[Optional[int]]) -> List[Optional[int]]:
    """
    한 테이블의 보기 코드 시퀀스를 검증·자동 보완:
    - 전부 누락(예: T1 Always~Never, SC3_2) -> 1..N 자동 부여
    - 일부 누락/충돌(예: [None, 4, 3, 2, 1], [1, None], [1..8, 12]) -> 등차 방향(+1/-1)으로 자동 복원
    """
    n = len(codes)
    if n == 0:
        return codes
    non_null = [(i, c) for i, c in enumerate(codes) if c is not None]

    if len(non_null) == 0:
        return list(range(1, n + 1))

    if len(non_null) == n:
        diffs = [codes[i + 1] - codes[i] for i in range(n - 1)]
        if all(d == 1 for d in diffs) or all(d == -1 for d in diffs):
            return codes

    if len(non_null) >= 2:
        step_votes = []
        for idx in range(len(non_null) - 1):
            i1, c1 = non_null[idx]
            i2, c2 = non_null[idx + 1]
            if i2 > i1 and (c2 - c1) % (i2 - i1) == 0:
                step_val = (c2 - c1) // (i2 - i1)
                if step_val in (1, -1):
                    step_votes.append(step_val)
        if step_votes:
            step = Counter(step_votes).most_common(1)[0][0]
            starts = [c - i * step for i, c in non_null]
            best_start, best_cnt = Counter(starts).most_common(1)[0]
            if best_cnt >= max(2, len(non_null) // 2):
                candidate = [best_start + i * step for i in range(n)]
                if all(x >= 0 for x in candidate):
                    return candidate

    if len(non_null) == 1:
        i0, c0 = non_null[0]
        if i0 == 0 and c0 in (0, 1):
            return [c0 + i for i in range(n)]
        if i0 == 0 and c0 == n:
            return [c0 - i for i in range(n)]

    return codes


# ---------------------------------------------------------
# 3. DP 테이블 파싱 & 고유 라벨 추출 (검수 UI용)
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


def extract_all_unique_labels(
    dp_meta_list: List[dict],
    global_map: Dict[str, dict],
    scoped_map: Dict[str, Dict[str, dict]],
    user_overrides: Dict[str, dict],
    fix_q6_typo: bool = True,
) -> pd.DataFrame:
    seen = {}
    for item in dp_meta_list:
        wb = openpyxl.load_workbook(io.BytesIO(item["bytes"]), data_only=True)
        ws = wb["Tables"] if "Tables" in wb.sheetnames else wb.active
        for rows in split_dp_tables(ws):
            title_row, base_row, title_raw = None, None, ""
            for r in rows:
                v = clean_str(ws.cell(r, 1).value)
                if v == "Home" or is_sig_footnote(v):
                    continue
                if title_row is None and v != "":
                    title_row = r
                    title_raw = v
                elif v.lower() == "all":
                    base_row = r
                    break

            q_code, _, attr_en, _ = parse_question_header(title_raw)
            is_intensity = "intensity" in title_raw.lower()

            if attr_en:
                k = norm_key(attr_en)
                if k not in seen:
                    cd, kr, st_txt = lookup_mapping(attr_en, global_map, scoped_map, q_code, user_overrides)
                    seen[k] = {
                        "원본 영문 (DP)": attr_en,
                        "국문 라벨 (C열)": kr,
                        "매칭 상태": st_txt,
                        "구분": "문항 속성",
                    }

            if base_row is None:
                continue

            opt_labels = []
            for r in rows:
                if r <= base_row:
                    continue
                v = clean_str(ws.cell(r, 1).value)
                if not v or is_stat_row(v) or re.fullmatch(r"\d{3}-\d{3}-\d{3}", v):
                    continue
                opt_labels.append(v)

            is_agree_scale = any("agree" in lbl.lower() for lbl in opt_labels)

            for v in opt_labels:
                if fix_q6_typo and is_agree_scale and not is_intensity and norm_key(v) == "too strong":
                    v = "Strongly agree"
                m_qp = re.match(r"^(?:Q\d+|T\d+|SC\d+)_\d+\s+(.+)$", v)
                target_en = m_qp.group(1).strip() if m_qp else v
                m_dp = re.match(r"^\d+\.\s*(.+)$", target_en)
                target_en = m_dp.group(1).strip() if m_dp else target_en

                k = norm_key(target_en)
                if k and k not in seen:
                    _, kr, st_txt = lookup_mapping(target_en, global_map, scoped_map, q_code, user_overrides)
                    seen[k] = {
                        "원본 영문 (DP)": target_en,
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
    global_map: Dict[str, dict],
    scoped_map: Dict[str, Dict[str, dict]],
    user_overrides: Dict[str, dict],
    remove_ma_subtotal: bool = True,
    add_intensity_scores: bool = True,
    fix_q6_typo: bool = True,
) -> bytes:
    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)

    used_sheet_names = set()

    for item in dp_items:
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
            is_sa_or_ma = ("(sa)" in title_raw.lower()) or is_ma
            is_intensity = "intensity" in title_raw.lower()
            q_code, title_en, attr_en, kr_template = parse_question_header(title_raw)
            is_summary_table = (not is_sa_or_ma) and any(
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

            # Pre-pass: 일반 문항의 모든 보기 행을 모아 문항별 코드 + 시퀀스 보정 일괄 계산
            option_rows, option_raw_labels = [], []
            if base_row is not None and not is_summary_table:
                for r in t_rows:
                    if r <= base_row:
                        continue
                    v = clean_str(src_ws.cell(r, 1).value)
                    if not v or is_stat_row(v) or re.fullmatch(r"\d{3}-\d{3}-\d{3}", v):
                        continue
                    option_rows.append(r)
                    option_raw_labels.append(v)

            is_agree_scale = any("agree" in lbl.lower() for lbl in option_raw_labels)
            resolved_opt_info: Dict[int, Tuple[Optional[int], str, str]] = {}
            if option_rows:
                prelim_codes, prelim_en, prelim_kr = [], [], []
                for lbl in option_raw_labels:
                    eff_lbl = lbl
                    if fix_q6_typo and is_agree_scale and not is_intensity and norm_key(lbl) == "too strong":
                        eff_lbl = "Strongly agree"
                    nk = norm_key(eff_lbl)
                    if add_intensity_scores and is_intensity and nk in INTENSITY_SCORE_MAP:
                        en_out, kr_out, cd_out = INTENSITY_SCORE_MAP[nk]
                    else:
                        cd_out, kr_out, _ = lookup_mapping(
                            eff_lbl, global_map, scoped_map, q_code, user_overrides
                        )
                        en_out = eff_lbl
                        if not kr_out:
                            kr_out = eff_lbl
                    prelim_codes.append(cd_out)
                    prelim_en.append(en_out)
                    prelim_kr.append(kr_out)

                fixed_codes = resolve_table_codes(prelim_codes)
                for r, cd, en_o, kr_o in zip(option_rows, fixed_codes, prelim_en, prelim_kr):
                    resolved_opt_info[r] = (cd, en_o, kr_o)

            for r in t_rows:
                src_a_cell = src_ws.cell(r, 1)
                src_a = clean_str(src_a_cell.value)

                if remove_ma_subtotal and is_ma and src_a.lower() in ("sub total", "subtotal"):
                    continue

                row_map[r] = out_r
                if src_ws.row_dimensions[r].height:
                    dst_ws.row_dimensions[out_r].height = src_ws.row_dimensions[r].height

                if src_a == "Home":
                    out_r += 1
                    continue

                # 데이터 열 복사 (원본 B열~ -> 출력 D열~)
                for c in range(2, src_ws.max_column + 1):
                    src_cell = src_ws.cell(r, c)
                    dst_cell = dst_ws.cell(out_r, c + 2)
                    dst_cell.value = src_cell.value
                    copy_cell_style(src_cell, dst_cell)

                cell_a = dst_ws.cell(out_r, 1)
                cell_b = dst_ws.cell(out_r, 2)
                cell_c = dst_ws.cell(out_r, 3)

                # 1) 문항 타이틀 행
                if r == title_row:
                    cell_a.value = q_code
                    cell_b.value = title_en
                    if attr_en and kr_template:
                        _, kr_attr, _ = lookup_mapping(
                            attr_en, global_map, scoped_map, q_code, user_overrides
                        )
                        cell_c.value = kr_template.format(kr=kr_attr if kr_attr else attr_en)
                    else:
                        cell_c.value = title_en
                    for target in (cell_a, cell_b, cell_c):
                        copy_cell_style(src_a_cell, target)

                # 2) SIG 주석행 (B열 단독 배치)
                elif is_sig_footnote(src_a):
                    cell_b.value = src_a_cell.value
                    copy_cell_style(src_a_cell, cell_b)

                # 3) Base 행
                elif r == base_row:
                    cell_b.value = "Base: All"
                    cell_c.value = None
                    copy_cell_style(src_a_cell, cell_b)
                    copy_cell_style(src_a_cell, cell_c)

                # 4) 배너 헤더 행
                elif base_row is not None and r < base_row:
                    if src_a_cell.value is not None or cell_has_box_border(src_a_cell):
                        cell_b.value = src_a_cell.value
                        cell_c.value = src_a_cell.value
                        copy_cell_style(src_a_cell, cell_b)
                        copy_cell_style(src_a_cell, cell_c)

                # 5) 본문 영역 (Base: All 아래 빈 구분행 테두리 포함!)
                elif base_row is not None and r > base_row:
                    if src_a == "":
                        if cell_has_box_border(src_a_cell):
                            copy_cell_style(src_a_cell, cell_b)
                            copy_cell_style(src_a_cell, cell_c)
                    else:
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
                                _, kr_attr, _ = lookup_mapping(
                                    attr, global_map, scoped_map, q_code, user_overrides
                                )
                                pfx = f"{summary_prefix}-{sub_i} " if summary_prefix else f"{sub_i} "
                                cell_b.value = f"{pfx}{attr}"
                                cell_c.value = f"{pfx}{kr_attr if kr_attr else attr}"
                            elif m_dp:
                                sub_i, attr = m_dp.group(1), m_dp.group(2).strip()
                                _, kr_attr, _ = lookup_mapping(
                                    attr, global_map, scoped_map, q_code, user_overrides
                                )
                                cell_b.value = f"{sub_i}.{attr}"
                                cell_c.value = f"{sub_i}.{kr_attr if kr_attr else attr}"
                            else:
                                _, kr_val, _ = lookup_mapping(
                                    src_a, global_map, scoped_map, q_code, user_overrides
                                )
                                cell_b.value = src_a
                                cell_c.value = kr_val if kr_val else src_a
                        elif r in resolved_opt_info:
                            cd_out, en_out, kr_out = resolved_opt_info[r]
                            cell_a.value = cd_out
                            cell_b.value = en_out
                            cell_c.value = kr_out
                            if cell_a.value is not None:
                                cell_a.font = Font(name="Calibri", size=10)
                                cell_a.alignment = Alignment(horizontal="left", vertical="top")

                out_r += 1

        # 병합 셀 복원 (+2열 쉬프트, 1x1 유령 병합 제외)
        for mrange in src_merges:
            if mrange.min_row in row_map and mrange.max_row in row_map:
                new_r1 = row_map[mrange.min_row]
                new_r2 = row_map[mrange.max_row]
                new_c1 = mrange.min_col + 2 if mrange.min_col >= 2 else mrange.min_col + 1
                new_c2 = mrange.max_col + 2 if mrange.max_col >= 2 else mrange.max_col + 1
                if new_r1 != new_r2 or new_c1 != new_c2:
                    dst_ws.merge_cells(
                        start_row=new_r1, start_column=new_c1, end_row=new_r2, end_column=new_c2
                    )

        # 열 너비 최적화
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
        <p>1차 납품(<b>% + N</b>)과 2차 유의차 납품(<b>SIG %</b>)을 자동 감지하고, 설문지(Qnr) 문항별 코드·국문 라벨과 표 서식을 100% 보존해 변환합니다.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### 🥤 변환 옵션")
    opt_remove_ma_sub = st.checkbox("MA 문항의 'sub Total' 행 삭제", value=True)
    opt_intensity_score = st.checkbox("Intensity 척도 (+2)~(-2) 표기", value=True)
    opt_fix_q6_typo = st.checkbox(
        "DP 오타 자동 보정 (동의 척도 'Too strong' → 'Strongly agree')",
        value=True,
    )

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
    st.markdown("### 💾 수동 수정 사전 재사용 (1차 → 2차 SIG)")
    st.caption("1차 납품 때 수동 보정한 JSON을 올리면, 2차 SIG 납품 시 그대로 적용됩니다.")
    uploaded_dict_json = st.file_uploader("저장된 수동 수정 사전 (.json)", type=["json"])

st.markdown(
    '<div class="step-header"><span class="step-num">1</span><span class="step-title">설문지(Qnr) 및 DP 테이블 파일 업로드</span></div>',
    unsafe_allow_html=True,
)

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

    @st.cache_data(show_spinner="설문지(Qnr)에서 문항별 영/한 라벨과 보기 코드를 추출하는 중...")
    def cached_parse_qnr(b: bytes):
        return parse_qnr_workbook(b)

    global_map, scoped_map = cached_parse_qnr(qnr_bytes)

    user_overrides: Dict[str, dict] = dict(st.session_state.get("user_overrides", {}))
    if uploaded_dict_json is not None:
        try:
            loaded = json.loads(uploaded_dict_json.getvalue().decode("utf-8"))
            user_overrides.update(loaded)
            st.sidebar.success(f"✅ JSON 오버라이드 {len(loaded)}개 반영됨")
        except Exception as e:
            st.sidebar.error(f"JSON 로드 오류: {e}")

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

    type_rank = {"%": 0, "N": 1, "SIG": 2}
    if merge_mode.startswith("통합 1개 파일 (%와 N 배너별"):
        dp_meta_list.sort(key=lambda x: (x["banner_key"], type_rank[x["type"]]))
    else:
        dp_meta_list.sort(key=lambda x: (type_rank[x["type"]], x["banner_key"]))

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
    st.markdown(
        '<div class="step-header"><span class="step-num">2</span><span class="step-title">자동 매칭된 시트명 & 순서 확인</span></div>',
        unsafe_allow_html=True,
    )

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

    # Step 3: 영문 ↔ 국문 라벨 검수 (코드는 문항별 스코프 사전 + 시퀀스 보정이 자동 처리)
    st.markdown(
        '<div class="step-header"><span class="step-num">3</span><span class="step-title">영문 ↔ 국문 라벨 검수 (보기 코드는 문항별로 자동 매칭됩니다)</span></div>',
        unsafe_allow_html=True,
    )

    labels_df = extract_all_unique_labels(
        dp_meta_list, global_map, scoped_map, user_overrides, fix_q6_typo=opt_fix_q6_typo
    )
    total_cnt = len(labels_df)
    unmatched_cnt = int((labels_df["매칭 상태"] == "unmatched").sum()) if total_cnt else 0
    fuzzy_cnt = int(labels_df["매칭 상태"].astype(str).str.startswith("fuzzy").sum()) if total_cnt else 0

    m1, m2, m3 = st.columns(3)
    m1.metric("추출된 고유 라벨", f"{total_cnt}개")
    m2.metric("자동 매칭 완료", f"{total_cnt - unmatched_cnt}개", delta=f"유사매칭 {fuzzy_cnt}개" if fuzzy_cnt else "완벽 매칭")
    m3.metric("검수 필요 (미매칭)", f"{unmatched_cnt}개")

    show_only_check = st.checkbox("미매칭 / 유사매칭 항목만 필터링해서 보기", value=(unmatched_cnt > 0))
    display_df = (
        labels_df[~labels_df["매칭 상태"].isin(["exact", "exact(q)", "manual"])].copy()
        if show_only_check and not labels_df.empty
        else labels_df.copy()
    )

    edited_labels = st.data_editor(
        display_df,
        use_container_width=True,
        hide_index=True,
        disabled=["원본 영문 (DP)", "매칭 상태", "구분"],
        height=340,
    )

    # 사용자가 실제로 수정한 행만 user_overrides에 반영 (문항별 스코프 코드 보존!)
    merged_overrides = dict(user_overrides)
    for idx in display_df.index:
        orig_kr = str(display_df.loc[idx, "국문 라벨 (C열)"])
        new_kr = str(edited_labels.loc[idx, "국문 라벨 (C열)"])
        if new_kr != orig_kr:
            en_val = str(display_df.loc[idx, "원본 영문 (DP)"])
            k = norm_key(en_val)
            prev_cd = global_map.get(k, {}).get("code")
            merged_overrides[k] = {"en": en_val, "kr": new_kr, "code": prev_cd}
    st.session_state["user_overrides"] = merged_overrides

    if merged_overrides:
        st.download_button(
            label=f"💾 수동 수정 사전 JSON 저장 ({len(merged_overrides)}건 · 2차 SIG 재사용)",
            data=json.dumps(merged_overrides, ensure_ascii=False, indent=2).encode("utf-8"),
            file_name="CocaCola_Manual_Overrides.json",
            mime="application/json",
        )

    # Step 4: 최종 파일 생성 및 다운로드
    st.markdown(
        '<div class="step-header"><span class="step-num">4</span><span class="step-title">클라이언트 포맷 엑셀 생성</span></div>',
        unsafe_allow_html=True,
    )

    default_out = (
        "CocaCola_Client_Tables_SIG.xlsx"
        if (cnt_sig > 0 and cnt_pct == 0 and cnt_n == 0)
        else "CocaCola_Client_Tables.xlsx"
    )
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

        with st.spinner("문항별 코드·국문 번역·표 테두리·SIG 서식을 적용하는 중..."):
            downloads = []

            if pct_items or n_items:
                if merge_mode.startswith("분리 2개 파일"):
                    if pct_items:
                        downloads.append(
                            (
                                f"📥 {clean_stem}_PCT(%).xlsx 다운로드 ({len(pct_items)}개 시트)",
                                f"{clean_stem}_PCT.xlsx",
                                build_client_workbook(
                                    pct_items, global_map, scoped_map, merged_overrides,
                                    opt_remove_ma_sub, opt_intensity_score, opt_fix_q6_typo,
                                ),
                            )
                        )
                    if n_items:
                        downloads.append(
                            (
                                f"📥 {clean_stem}_N.xlsx 다운로드 ({len(n_items)}개 시트)",
                                f"{clean_stem}_N.xlsx",
                                build_client_workbook(
                                    n_items, global_map, scoped_map, merged_overrides,
                                    opt_remove_ma_sub, opt_intensity_score, opt_fix_q6_typo,
                                ),
                            )
                        )
                else:
                    combined_1st = [x for x in ordered_items if x["type"] in ("%", "N")]
                    downloads.append(
                        (
                            f"📥 {clean_stem}.xlsx 다운로드 (1차 %/N 통합 · {len(combined_1st)}개 시트)",
                            f"{clean_stem}.xlsx",
                            build_client_workbook(
                                combined_1st, global_map, scoped_map, merged_overrides,
                                opt_remove_ma_sub, opt_intensity_score, opt_fix_q6_typo,
                            ),
                        )
                    )

            if sig_items:
                sig_fname = f"{clean_stem}.xlsx" if not (pct_items or n_items) else f"{clean_stem}_SIG.xlsx"
                downloads.append(
                    (
                        f"📥 {sig_fname} 다운로드 (2차 SIG % 전용 · {len(sig_items)}개 시트)",
                        sig_fname,
                        build_client_workbook(
                            sig_items, global_map, scoped_map, merged_overrides,
                            opt_remove_ma_sub, opt_intensity_score, opt_fix_q6_typo,
                        ),
                    )
                )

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
