import io
import json
import re
from collections import Counter
from copy import copy
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

# ---------------------------------------------------------
# 1. 텍스트 정규화 및 유틸리티
# ---------------------------------------------------------
KOREAN_RE = re.compile(r"[가-힣]")
STAT_KEYWORDS = (
    "sub total",
    "subtotal",
    "total",
    "mean",
    "sd",
    "std",
    "median",
    "◐",
    "top2",
    "bottom2",
)


def has_korean(text: str) -> bool:
    return bool(KOREAN_RE.search(text or ""))


def clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).replace("\xa0", " ").replace("‐", "-").replace("–", "-")
    return re.sub(r"\s+", " ", s).strip()


def norm_key(text: str) -> str:
    s = clean_str(text).lower()
    s = re.sub(r"\(\s*[+-]?\d+\s*\)$", "", s).strip()  # (+2), (0) 등 제거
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
    return any(low.startswith(k) for k in ("total positive", "total negative", "too strong", "too weak", "top2", "bottom2"))


def suggest_sheet_name(filename: str) -> str:
    """DP 파일명에서 클라이언트 시트명 자동 추론"""
    base = filename.rsplit(".", 1)[0]
    m_tf = re.search(r"18_(\d+)_Tag\s*Face", base, re.IGNORECASE)
    if m_tf:
        return f"Tag Face SC({m_tf.group(1)})(%)"
    m_std = re.search(r"_%_\d+_([^_]+)_", base)
    if m_std:
        return f"{m_std.group(1).strip()}(%)"
    # 일반 폴백: 최대 31자 (엑셀 시트명 제한)
    return base[:28] + "(%)"


def copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


# ---------------------------------------------------------
# 2. 설문지(Qnr) 영문-국문 병렬 자동 파서
# ---------------------------------------------------------
def detect_sheet_delta(ws) -> Optional[int]:
    """좌측 영문 블록과 우측 국문 블록 간의 열 간격(delta)을 자동 감지"""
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
        # 동일 앵커(문항번호, 보기코드 등)가 좌측/우측에 반복되는 간격 수집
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
    """
    설문지 엑셀에서 {norm_en: {"en": 원문EN, "kr": 원문KR, "code": 코드}} 사전 추출
    - 세로형 목록(SC1, SC2, A1 Q1, A2/A3/A4 속성, Face, Tag)
    - 가로형 척도(A1 Q3, A2 Q4, A3 Q5, A4 Q6, SC2 SC12, Tag T1) 모두 대응
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    mapping: Dict[str, dict] = {}

    def register(en_text: str, kr_text: str, code: Optional[int] = None):
        en_c = clean_str(en_text)
        kr_c = clean_str(kr_text)
        # 앞쪽 번호 접두사 정리 (예: "1. Full Sugar products" -> code=1, text="Full Sugar products")
        m_en = re.match(r"^(\d+)\s*[\.\)）]\s*(.+)$", en_c)
        m_kr = re.match(r"^(\d+)\s*[\.\)）]\s*(.+)$", kr_c)
        if m_en and m_kr and m_en.group(1) == m_kr.group(1):
            if code is None:
                code = int(m_en.group(1))
            en_c = m_en.group(2).strip()
            kr_c = m_kr.group(2).strip()

        # 문장 끝 괄호 지시문이나 너무 긴 문항 지문 제외
        if not en_c or not kr_c or len(en_c) > 160 or not has_korean(kr_c):
            return
        if en_c.startswith("*") or kr_c.startswith("*"):
            return

        key = norm_key(en_c)
        if not key:
            return
        prev = mapping.get(key)
        # 코드가 있는 항목 우선 유지
        if prev is None or (prev.get("code") is None and code is not None):
            mapping[key] = {"en": en_c, "kr": kr_c, "code": code}

    for sname in wb.sheetnames:
        ws = wb[sname]
        delta = detect_sheet_delta(ws)
        if not delta:
            continue

        max_r = ws.max_row
        max_c = ws.max_column

        for r in range(1, max_r + 1):
            for c in range(1, min(delta, max_c) + 1):
                raw_en = ws.cell(r, c).value
                if raw_en is None:
                    continue
                s_en = str(raw_en).strip()
                if not s_en or has_korean(s_en):
                    continue

                # 우측 대응 셀 탐색 (delta 기준 ±2열 보정 허용)
                raw_kr = None
                kr_col = None
                for offset in (0, 1, -1, 2, -2):
                    tc = c + delta + offset
                    if delta < tc <= max_c:
                        cand = ws.cell(r, tc).value
                        if cand is not None and has_korean(str(cand)):
                            raw_kr = str(cand).strip()
                            kr_col = tc
                            break
                if not raw_kr:
                    continue

                # Case A: 셀 내부에 줄바꿈으로 코드가 포함된 경우 (예: "Too Strong\n5")
                if "\n" in s_en and "\n" in raw_kr:
                    en_parts = [p.strip() for p in s_en.splitlines() if p.strip()]
                    kr_parts = [p.strip() for p in raw_kr.splitlines() if p.strip()]
                    if len(en_parts) == 2 and len(kr_parts) == 2:
                        c_in = parse_code_val(en_parts[1])
                        if c_in is not None:
                            register(en_parts[0], kr_parts[0], c_in)
                            continue

                # Case B: 주변 셀에서 코드 탐색 (왼쪽 셀 -> 아래 셀 -> 위 셀)
                code = None
                if c > 1:
                    code = parse_code_val(ws.cell(r, c - 1).value)
                if code is None and r < max_r:
                    code = parse_code_val(ws.cell(r + 1, c).value)
                if code is None and r > 1:
                    code = parse_code_val(ws.cell(r - 1, c).value)

                register(s_en, raw_kr, code)

    # 기본 척도/공통 폴백 사전 (설문지 표현과 DP 라벨이 미세하게 다를 때 보완)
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
    """
    영문 라벨 -> (code, kr_label, match_status) 반환
    """
    s = clean_str(en_label)
    if not s:
        return None, "", "skip"

    # 0~10 숫자 단독 척도 (예: Q8)
    if re.fullmatch(r"\d+", s):
        return int(s), s, "exact"

    # "0 Not satisfied at all", "10 Very satisfied" 형태
    m_num_prefix = re.match(r"^(\d+)\s+(.+)$", s)
    if m_num_prefix:
        num = int(m_num_prefix.group(1))
        rest = m_num_prefix.group(2)
        _, kr_rest, status = lookup_mapping(rest, qnr_map)
        if kr_rest:
            return num, f"{num} {kr_rest}", status

    # "Q4_1 Aroma", "Q6_1 Tasty", "1.Powerade" 등 Summary 테이블 행
    m_q_prefix = re.match(r"^(Q\d+|T\d+|SC\d+)_(\d+)\s+(.+)$", s)
    if m_q_prefix:
        sub_idx = m_q_prefix.group(2)
        attr = m_q_prefix.group(3).strip()
        _, kr_attr, status = lookup_mapping(attr, qnr_map)
        return None, kr_attr if kr_attr else attr, status

    m_dot_prefix = re.match(r"^(\d+)\.\s*(.+)$", s)
    if m_dot_prefix:
        idx = m_dot_prefix.group(1)
        attr = m_dot_prefix.group(2).strip()
        _, kr_attr, status = lookup_mapping(attr, qnr_map)
        if kr_attr:
            return None, f"{idx}.{kr_attr}", status

    # 정확 매칭
    key = norm_key(s)
    if key in qnr_map:
        item = qnr_map[key]
        return item.get("code"), item.get("kr", ""), "exact"

    # 유사도 매칭 (오타/공백/단어 미세 차이 대응)
    best_score = 0.0
    best_item = None
    for k, item in qnr_map.items():
        score = SequenceMatcher(None, key, k).ratio()
        if score > best_score:
            best_score = score
            best_item = item

    if best_item and best_score >= 0.78:
        return best_item.get("code"), best_item.get("kr", ""), f"fuzzy({best_score:.2f})"

    return None, "", "unmatched"


# ---------------------------------------------------------
# 3. DP 테이블 파싱 & 고유 라벨 추출 (검수 UI용)
# ---------------------------------------------------------
def split_dp_tables(ws) -> List[List[int]]:
    """DP 'Tables' 시트를 테이블별 행 인덱스 리스트로 분할"""
    tables = []
    current = []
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
    """
    DP 문항 타이틀 분해:
    예) 'Q4_1 Taste Intensity - 1 Aroma (SA)' -> ('Q4', 'Taste Intensity - 1 Aroma (SA)', 'Aroma', 'Taste Intensity - 1 {kr} (SA)')
    """
    s = clean_str(title_raw)
    # 패턴 1: SC12_1 처럼 하위번호 유지해야 하는 경우 vs Q4_1 -> Q4로 통합하는 경우
    m = re.match(r"^([A-Za-z]+\d+(?:_\d+)?)\s+(.+)$", s)
    if not m:
        return None, s, None, None

    raw_q = m.group(1)
    rest = m.group(2).strip()

    # Q4_1, Q5_1, Q6_1, T1_1 등은 상위 코드(Q4, Q5, Q6, T1)로, SC3_2 / SC12_1 등은 그대로 유지
    if re.match(r"^(Q|T)\d+_\d+$", raw_q):
        q_code = raw_q.split("_")[0]
    else:
        q_code = raw_q

    # 속성/브랜드명이 포함된 타이틀인지 감지 (예: "Taste Intensity - 1 Aroma (SA)")
    m_attr = re.match(r"^(.+?-\s*\d+\s+)(.+?)(\s*\((?:SA|MA)\))?$", rest, re.IGNORECASE)
    if m_attr:
        prefix, attr_en, suffix = m_attr.group(1), m_attr.group(2).strip(), m_attr.group(3) or ""
        return q_code, rest, attr_en, f"{prefix}{{kr}}{suffix}"

    # T1_1 Frequency of Drinking Full Sugar Products (SA) 형태
    m_t1 = re.match(r"^(Frequency of Drinking)\s+(.+?)(\s*\((?:SA|MA)\))?$", rest, re.IGNORECASE)
    if m_t1 and "_" in raw_q:
        sub_n = raw_q.split("_")[1]
        attr_en = m_t1.group(2).strip()
        suffix = m_t1.group(3) or ""
        en_fixed = f"{m_t1.group(1)} - {sub_n} {attr_en}{suffix}"
        return q_code, en_fixed, attr_en, f"{m_t1.group(1)} - {sub_n} {{kr}}{suffix}"

    return q_code, rest, None, None


def extract_all_unique_labels(dp_files: List[Tuple[str, bytes]], qnr_map: Dict[str, dict]) -> pd.DataFrame:
    """업로드된 모든 DP 파일에서 매핑 대상 고유 라벨을 추출해 검수 테이블 생성"""
    seen = {}

    for fname, fbytes in dp_files:
        wb = openpyxl.load_workbook(io.BytesIO(fbytes), data_only=True)
        ws = wb["Tables"] if "Tables" in wb.sheetnames else wb.active
        tables = split_dp_tables(ws)

        for rows in tables:
            title_row = None
            base_row = None
            for r in rows:
                v = clean_str(ws.cell(r, 1).value)
                if v == "Home":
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
                if not v or is_stat_row(v):
                    continue
                # Rotation 코드 패턴 (예: 625-198-307) 제외
                if re.fullmatch(r"\d{3}-\d{3}-\d{3}", v):
                    continue
                # Q4_1 Aroma 등 Summary 행의 순수 속성명 추출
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
        # 미매칭 항목을 상단으로 정렬해 검수 편의성 극대화
        order_map = {"unmatched": 0}
        df["_ord"] = df["매칭 상태"].apply(lambda x: 0 if x == "unmatched" else (1 if str(x).startswith("fuzzy") else 2))
        df = df.sort_values(["_ord", "구분", "원본 영문 (DP)"]).drop(columns=["_ord"]).reset_index(drop=True)
    return df


# ---------------------------------------------------------
# 4. 클라이언트 포맷 통합 엑셀 변환 엔진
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
    out_wb.remove(out_wb.active)  # 기본 빈 시트 제거

    for item in dp_items:
        sheet_name = item["sheet_name"][:31]
        src_wb = openpyxl.load_workbook(io.BytesIO(item["bytes"]), data_only=False)
        src_ws = src_wb["Tables"] if "Tables" in src_wb.sheetnames else src_wb.active

        dst_ws = out_wb.create_sheet(title=sheet_name)
        dst_ws.views.sheetView[0].showGridLines = False

        # 병합 셀 맵 (원본 행 -> [(min_col, max_col, min_row_span, max_row_span)])
        src_merges = list(src_ws.merged_cells.ranges)
        tables = split_dp_tables(src_ws)

        row_map: Dict[int, int] = {}  # 원본 행 번호 -> 출력 행 번호 (행 삭제 시 병합 보정용)
        out_r = 1

        # 테이블에 속하지 않는 상단 빈 행 처리
        covered_rows = set()
        for t in tables:
            covered_rows.update(t)

        # 각 테이블 순회 변환
        for t_rows in tables:
            # 테이블 메타 파악
            title_row = None
            base_row = None
            title_raw = ""
            for r in t_rows:
                v = clean_str(src_ws.cell(r, 1).value)
                if v == "Home":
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
                for kw in ("mean", "total strong", "just right", "total weak", "total posit", "total negat", "- w+", "- m+")
            )

            # Summary 테이블 접두사 추출 (예: "Taste Intensity", "Taste Image", "Taste Liking")
            summary_prefix = ""
            if is_summary_table:
                m_sp = re.match(r"^(?:Q\d+|T\d+|SC\d+)\s+(.+?)\s*[-–]", title_raw)
                if m_sp:
                    summary_prefix = m_sp.group(1).strip()

            for r in t_rows:
                src_a_raw = src_ws.cell(r, 1).value
                src_a = clean_str(src_a_raw)

                # MA 문항의 sub Total 행 삭제 옵션
                if remove_ma_subtotal and is_ma and src_a.lower() in ("sub total", "subtotal"):
                    continue

                row_map[r] = out_r
                if src_ws.row_dimensions[r].height:
                    dst_ws.row_dimensions[out_r].height = src_ws.row_dimensions[r].height

                # 1) Home 행: 빈 행으로 유지
                if src_a == "Home":
                    out_r += 1
                    continue

                # 2) 데이터 열 복사 (원본 B열~ -> 출력 D열~)
                for c in range(2, src_ws.max_column + 1):
                    src_cell = src_ws.cell(r, c)
                    dst_cell = dst_ws.cell(out_r, c + 2)
                    dst_cell.value = src_cell.value
                    copy_cell_style(src_cell, dst_cell)

                src_a_cell = src_ws.cell(r, 1)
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

                # 4) Base 행 ("All" -> "Base: All")
                elif r == base_row:
                    cell_b.value = "Base: All"
                    cell_c.value = None
                    copy_cell_style(src_a_cell, cell_b)
                    copy_cell_style(src_a_cell, cell_c)

                # 5) 배너 헤더 행 (base_row 이전 빈 A열 행들)
                elif base_row is not None and r < base_row:
                    if src_a_cell.value is not None or (src_a_cell.border and src_a_cell.border.left.style):
                        cell_b.value = src_a_cell.value
                        cell_c.value = src_a_cell.value
                        copy_cell_style(src_a_cell, cell_b)
                        copy_cell_style(src_a_cell, cell_c)

                # 6) 본문 행 (보기 / Summary 항목 / 통계 행)
                elif base_row is not None and r > base_row and src_a != "":
                    copy_cell_style(src_a_cell, cell_b)
                    copy_cell_style(src_a_cell, cell_c)

                    if is_stat_row(src_a):
                        lbl = "sub total" if src_a.lower() == "total" else src_a
                        cell_b.value = lbl
                        cell_c.value = lbl
                    elif re.fullmatch(r"\d{3}-\d{3}-\d{3}", src_a):
                        # Rotation 코드
                        cell_b.value = src_a
                        cell_c.value = src_a
                    elif is_summary_table:
                        # Summary 행 (예: Q4_1 Aroma -> Taste Intensity-1 Aroma / Taste Intensity-1 향)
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
                        # 일반 보기 행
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

                        # A열 코드는 테두리 없이 깔끔한 기본 폰트 적용
                        if cell_a.value is not None:
                            cell_a.font = Font(name="Calibri", size=10)
                            cell_a.alignment = Alignment(horizontal="left", vertical="top")

                out_r += 1

        # 병합 셀 복원 (+2열 쉬프트, 삭제된 행 보정 반영)
        for mrange in src_merges:
            if mrange.min_row in row_map and mrange.max_row in row_map:
                new_r1 = row_map[mrange.min_row]
                new_r2 = row_map[mrange.max_row]
                new_c1 = mrange.min_col + 2 if mrange.min_col >= 2 else mrange.min_col + 1
                new_c2 = mrange.max_col + 2 if mrange.max_col >= 2 else mrange.max_col + 1
                dst_ws.merge_cells(
                    start_row=new_r1, start_column=new_c1, end_row=new_r2, end_column=new_c2
                )

        # 열 너비 최적화
        dst_ws.column_dimensions["A"].width = 9
        dst_ws.column_dimensions["B"].width = 58
        dst_ws.column_dimensions["C"].width = 48
        for c in range(4, src_ws.max_column + 3):
            col_letter = get_column_letter(c)
            orig_letter = get_column_letter(c - 2)
            orig_w = src_ws.column_dimensions[orig_letter].width
            dst_ws.column_dimensions[col_letter].width = max(orig_w or 13, 12)

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ---------------------------------------------------------
# 5. Streamlit 웹 인터페이스
# ---------------------------------------------------------
st.set_page_config(page_title="DP → Client 테이블 자동 변환기", page_icon="📊", layout="wide")

st.title("📊 DP 테이블 → 클라이언트 포맷 자동 변환기")
st.caption("DP 원본 엑셀(다중 업로드)과 영/한 병렬 설문지(Qnr)를 업로드하면 코드·국문 라벨을 자동 매핑해 통합 엑셀로 변환합니다.")

with st.sidebar:
    st.header("⚙️ 변환 옵션")
    opt_remove_ma_sub = st.checkbox("MA(복수응답) 문항의 'sub Total' 행 자동 삭제", value=True)
    opt_intensity_score = st.checkbox("Taste Intensity 척도에 (+2)~(-2) 점수 표기 추가", value=True)
    output_filename = st.text_input("출력 파일명", value="Client_Tables_Converted.xlsx")

    st.divider()
    st.subheader("💾 커스텀 사전 (선택)")
    st.caption("이전에 검수해 둔 매핑 JSON이 있다면 업로드해 재사용할 수 있습니다.")
    uploaded_dict_json = st.file_uploader("매핑 사전 JSON 불러오기", type=["json"])

# Step 1: 파일 업로드
col1, col2 = st.columns([1, 1.5])
with col1:
    st.subheader("1️⃣ 설문지 (Qnr) 업로드")
    qnr_file = st.file_uploader("영문/국문 병렬 설문지 (.xlsx)", type=["xlsx"])

with col2:
    st.subheader("2️⃣ DP 테이블 파일 업로드 (다중 선택)")
    dp_files = st.file_uploader(
        "DP 팀에서 받은 엑셀 파일들을 한 번에 올려주세요 (.xlsx)",
        type=["xlsx"],
        accept_multiple_files=True,
    )

if qnr_file and dp_files:
    qnr_bytes = qnr_file.getvalue()
    dp_raw_list = [(f.name, f.getvalue()) for f in dp_files]

    # 설문지 파싱 (캐싱)
    @st.cache_data(show_spinner="설문지(Qnr)에서 영/한 라벨과 코드를 추출하는 중...")
    def cached_parse_qnr(b: bytes):
        return parse_qnr_workbook(b)

    qnr_map = cached_parse_qnr(qnr_bytes)

    # 커스텀 JSON 사전 병합
    if uploaded_dict_json is not None:
        try:
            loaded = json.loads(uploaded_dict_json.getvalue().decode("utf-8"))
            qnr_map = {**qnr_map, **loaded}
            st.sidebar.success(f"커스텀 사전 {len(loaded)}개 항목 반영됨")
        except Exception as e:
            st.sidebar.error(f"JSON 로드 실패: {e}")

    st.divider()

    # Step 2: 시트 순서 및 시트명 설정
    st.subheader("3️⃣ 출력 시트명 및 순서 설정")
    sheet_cfg_df = pd.DataFrame(
        [
            {
                "순서": i + 1,
                "원본 DP 파일명": fname,
                "출력 시트명 (최대 31자)": suggest_sheet_name(fname),
                "포함": True,
            }
            for i, (fname, _) in enumerate(dp_raw_list)
        ]
    )
    edited_sheets = st.data_editor(
        sheet_cfg_df,
        use_container_width=True,
        hide_index=True,
        disabled=["원본 DP 파일명"],
    )

    st.divider()

    # Step 3: 자동 매핑 검수 & 수정 테이블
    st.subheader("4️⃣ 영문 ↔ 국문·코드 매핑 검수 (미매칭 항목만 확인하세요)")
    labels_df = extract_all_unique_labels(dp_raw_list, qnr_map)

    total_cnt = len(labels_df)
    unmatched_cnt = int((labels_df["매칭 상태"] == "unmatched").sum()) if total_cnt else 0
    fuzzy_cnt = int(labels_df["매칭 상태"].astype(str).str.startswith("fuzzy").sum()) if total_cnt else 0

    m1, m2, m3 = st.columns(3)
    m1.metric("추출된 고유 라벨", f"{total_cnt}개")
    m2.metric("자동 매칭 완료", f"{total_cnt - unmatched_cnt}개 (유사매칭 {fuzzy_cnt}개)")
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
        height=380,
    )

    # 수정된 매핑을 전체 사전에 반영
    final_map = dict(qnr_map)
    for _, row in labels_df.iterrows():
        k = norm_key(row["원본 영문 (DP)"])
        cd_val = parse_code_val(row["코드 (A열)"])
        final_map[k] = {"en": row["원본 영문 (DP)"], "kr": str(row["국문 라벨 (C열)"]), "code": cd_val}
    for _, row in edited_labels.iterrows():
        k = norm_key(row["원본 영문 (DP)"])
        cd_val = parse_code_val(row["코드 (A열)"])
        final_map[k] = {"en": row["원본 영문 (DP)"], "kr": str(row["국문 라벨 (C열)"]), "code": cd_val}

    # 검수 완료 사전 JSON 다운로드 버튼 (팀 내 재사용)
    st.download_button(
        label="💾 현재 매핑 사전 JSON으로 저장 (다음 프로젝트 재사용)",
        data=json.dumps(final_map, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="qnr_label_mapping.json",
        mime="application/json",
    )

    st.divider()

    # Step 4: 최종 통합 엑셀 생성 및 다운로드
    st.subheader("5️⃣ 클라이언트 포맷 엑셀 생성")
    if st.button("🚀 클라이언트 포맷으로 통합 변환 실행", type="primary", use_container_width=True):
        selected_rows = edited_sheets[edited_sheets["포함"]].sort_values("순서")
        file_lookup = {fname: fbytes for fname, fbytes in dp_raw_list}

        dp_items_ordered = [
            {
                "sheet_name": str(r["출력 시트명 (최대 31자)"]).strip(),
                "bytes": file_lookup[r["원본 DP 파일명"]],
            }
            for _, r in selected_rows.iterrows()
        ]

        with st.spinner("클라이언트 포맷 엑셀을 생성하고 서식을 적용하는 중..."):
            result_bytes = build_client_workbook(
                dp_items=dp_items_ordered,
                custom_map=final_map,
                remove_ma_subtotal=opt_remove_ma_sub,
                add_intensity_scores=opt_intensity_score,
            )

        st.success(f"변환 완료! 총 {len(dp_items_ordered)}개 시트가 통합되었습니다.")
        st.download_button(
            label=f"📥 {output_filename} 다운로드",
            data=result_bytes,
            file_name=output_filename if output_filename.endswith(".xlsx") else f"{output_filename}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
else:
    st.info("좌측에 설문지(Qnr) 파일, 우측에 DP 테이블 파일(1개 이상)을 업로드하면 자동 매핑과 변환이 시작됩니다.")
