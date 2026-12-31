"""
3단계 모비스 검증 서비스
엑셀 업로드 → 컨테이너번호+C/INV번호 중복제거 → 구분별 AE:AI 합계 비교 → 오류 판정
"""
import pandas as pd
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter


# ─── 열제목 매핑 ────────────────────────────────────────────────────────
_REQUIRED_HEADERS = ["컨테이너 번호", "C/INV\n번호", "구분"]
_COST_HEADERS = ["내륙운임", "보관료", "상하차료", "셔틀료", "대기료"]
# 엑셀 원본에 오타가 있을 수 있으므로 별칭 매핑 (예: "상하자료" → "상하차료")
_HEADER_ALIASES = {
    "상하자료": "상하차료",
}
_EXTRA_HEADERS = ["적요", "출발지", "작업지", "경유지"]

# 날짜 컬럼 (MOBIS 엑셀에서 그대로 가져와 맨우측 "MOBIS 일자" 섹션으로 표시)
# 엑셀 헤더가 줄바꿈/병합으로 줄건너뜀이 있어도 _norm(공백제거) 매칭으로 잡힘
# 표시 라벨(헤더) → 내부 키(공백 제거형) 매핑
_DATE_HEADER_TO_KEY = {
    "출하일": "출하일",
    "ODCY 입고일": "ODCY입고일",
    "ODCY 반출일": "ODCY반출일",
}
_DATE_HEADERS = list(_DATE_HEADER_TO_KEY.keys())   # 표시 라벨
_DATE_KEYS = list(_DATE_HEADER_TO_KEY.values())    # 내부 키

# 구분 카테고리
CAT_GROVE_ODCY = "GROVE ODCY 전송"
CAT_GROVE = "GROVE 전송"
CAT_MOBIS = "MOBIS 산출"
_CATEGORIES = [CAT_GROVE_ODCY, CAT_GROVE, CAT_MOBIS]


def _safe_float(value) -> float:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def _safe_str(value) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    return "" if s in ("nan", "None", "NaT") else s


def _safe_date(value) -> str:
    """날짜 셀 → 'YYYY-MM-DD' 문자열. 시간 부분(' 00:00:00')은 제거."""
    s = _safe_str(value)
    if not s:
        return ""
    # pandas dtype=str 로 읽은 datetime 은 '2025-01-15 00:00:00' 형태 → 날짜만
    return s.split(" ")[0]


import re as _re

# 보이지 않는 문자(zero-width 등) — 헤더 매칭 전 제거
_INVISIBLE = ("​", "‌", "‍", "﻿", " ")


def _norm(text) -> str:
    """헤더 비교용 정규화 — 모든 공백(\\n \\r \\t 스페이스)·줄넘김·보이지 않는 문자 제거."""
    s = str(text)
    for ch in _INVISIBLE:
        s = s.replace(ch, "")
    return _re.sub(r"\s+", "", s)


def _expand_merged_cells(file_bytes: bytes, df: "pd.DataFrame") -> "pd.DataFrame":
    """엑셀의 병합셀을 모두 해제한 효과 — 각 병합 범위를 좌상단(anchor) 값으로 채운다.
    pandas 는 병합셀을 좌상단에만 값으로 읽고 나머지는 NaN 으로 두기 때문에,
    헤더가 병합되어 있으면 인식이 어긋난다. 이를 보정한다.
    실패 시(예: .xls) 원본 df 를 그대로 반환.
    """
    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file_bytes), read_only=False, data_only=True)
        ws = wb.active
        nrows, ncols = df.shape
        for mr in list(ws.merged_cells.ranges):
            r0, c0 = mr.min_row - 1, mr.min_col - 1          # 0-based
            r1, c1 = mr.max_row - 1, mr.max_col - 1
            if r0 < 0 or c0 < 0 or r0 >= nrows or c0 >= ncols:
                continue
            anchor = df.iat[r0, c0]
            for rr in range(r0, min(r1, nrows - 1) + 1):
                for cc in range(c0, min(c1, ncols - 1) + 1):
                    df.iat[rr, cc] = anchor
        wb.close()
    except Exception:
        pass
    return df


def _match_headers_in_rows(df, rows: list, alias_to_header: dict):
    """주어진 행들에서 헤더 컬럼을 매칭하여 (col_map, cost_exact) 반환."""
    ALL_HEADERS = _REQUIRED_HEADERS + _COST_HEADERS + _EXTRA_HEADERS + _DATE_HEADERS
    ncols = len(df.columns)
    nrows_total = len(df)
    dest_cols = []

    col_candidates = []
    for ci in range(ncols):
        candidates = []
        for ri in rows:
            if ri < 0 or ri >= nrows_total:
                continue
            val = str(df.iloc[ri, ci]).strip()
            if val and val != "nan":
                candidates.append(val)
        col_candidates.append(candidates)
        for val in candidates:
            if _norm(val) == "도착지":
                dest_cols.append(ci)
                break

    # Pass 1: 정확 매칭(+별칭) — 모든 발견 위치
    exact_matches: dict[str, list[int]] = {}
    for ci, candidates in enumerate(col_candidates):
        for header in ALL_HEADERS:
            norm_header = _norm(header)
            for val in candidates:
                nv = _norm(val)
                if nv == norm_header:
                    exact_matches.setdefault(header, []).append(ci)
                    break
                if alias_to_header.get(nv) == header:
                    exact_matches.setdefault(header, []).append(ci)
                    break

    col_map = {}

    # 비용 항목: 클러스터 기반 (인접 컬럼 그룹 중 고유 헤더 최다, 동률 시 우측)
    cost_col_info = []
    for h in _COST_HEADERS:
        for ci in exact_matches.get(h, []):
            cost_col_info.append((ci, h))
    cost_col_info.sort()
    if cost_col_info:
        clusters = [[cost_col_info[0]]]
        for ci, h in cost_col_info[1:]:
            if ci - clusters[-1][-1][0] <= 10:
                clusters[-1].append((ci, h))
            else:
                clusters.append([(ci, h)])
        best = max(clusters, key=lambda c: (
            len(set(h for _, h in c)),
            max(ci for ci, _ in c),
        ))
        for ci, h in best:
            col_map[h] = ci

    # 나머지 헤더(비-비용): 좌측 첫 매칭
    for header in ALL_HEADERS:
        if header in col_map:
            continue
        if header in exact_matches:
            col_map[header] = exact_matches[header][0]

    # Pass 2: combined 부분 매칭 (미발견 헤더만)
    for ci, candidates in enumerate(col_candidates):
        norm_combined = _norm("".join(candidates))
        for header in ALL_HEADERS:
            if header in col_map:
                continue
            if _norm(header) in norm_combined:
                col_map[header] = ci

    # "도착지" 중복 처리: 첫번째=구간 도착지, 두번째=ODCY 도착지
    if len(dest_cols) >= 2:
        col_map["도착지"] = dest_cols[0]
        col_map["ODCY도착지"] = dest_cols[1]
    elif len(dest_cols) == 1:
        col_map["도착지"] = dest_cols[0]

    cost_exact = {h: exact_matches.get(h, []) for h in _COST_HEADERS}
    return col_map, cost_exact


def _find_header_columns(df: pd.DataFrame):
    """
    병합·줄넘김이 섞인 1~2행 헤더에서 필요 컬럼 위치를 찾는다.
    헤더 위에 제목/메타 행이 있어도 대응하도록 헤더 밴드를 자동 탐지하고,
    실패 시 점점 넓은 행 범위로 재시도한다.
    반환: (col_map, cost_exact, header_start)
    """
    ncols = len(df.columns)
    nrows_total = len(df)
    alias_to_header = {_norm(k): v for k, v in _HEADER_ALIASES.items()}

    # ── 헤더 밴드 자동 탐지 ──
    SIGNATURE = {_norm(h) for h in (_REQUIRED_HEADERS + _COST_HEADERS +
                                    ["출발지", "도착지", "적요", "출하일"])}
    SIGNATURE |= set(alias_to_header.keys())
    scan_limit = min(30, nrows_total)
    best_start, best_score = 0, -1
    for r in range(scan_limit):
        seen = 0
        for ci in range(ncols):
            for rr in (r, r + 1):
                if rr >= nrows_total:
                    continue
                v = str(df.iloc[rr, ci]).strip()
                if v and v != "nan" and _norm(v) in SIGNATURE:
                    seen += 1
                    break
        if seen > best_score:
            best_score, best_start = seen, r
    if best_score < 2:
        best_start = 0

    band = [best_start]
    if best_start + 1 < nrows_total:
        band.append(best_start + 1)

    # 후보 행 범위: 밴드 → 밴드 주변 → 첫 30행 전체 순으로 넓혀가며,
    # 필수 헤더를 모두 찾으면 즉시 채택 (넓은 범위의 데이터 오염 최소화)
    attempts = [
        band,
        list(range(max(0, best_start - 1), min(best_start + 3, nrows_total))),
        list(range(0, min(30, nrows_total))),
    ]
    last = ({}, {})
    for rows in attempts:
        col_map, cost_exact = _match_headers_in_rows(df, rows, alias_to_header)
        last = (col_map, cost_exact)
        if all(h in col_map for h in _REQUIRED_HEADERS):
            break

    col_map, cost_exact = last
    return col_map, cost_exact, best_start


def _find_data_start(df: pd.DataFrame, col_map: dict, scan_from: int = 0, fallback: int = 2) -> int:
    """헤더 행 이후 실제 데이터 시작 행 인덱스 반환.
    scan_from: 헤더 밴드 다음 행(이 행부터 탐색해 헤더/선행행을 데이터로 오인하지 않음).
    fallback : 카테고리/컨테이너 패턴을 못 찾을 때 반환할 기본 데이터 시작행.
    """
    gubun_col = col_map.get("구분")
    container_col = col_map.get("컨테이너 번호")

    if gubun_col is None:
        return fallback

    for ri in range(max(0, scan_from), len(df)):
        val = str(df.iloc[ri, gubun_col]).strip()
        if val in _CATEGORIES:
            return ri
        if container_col is not None:
            cont_val = str(df.iloc[ri, container_col]).strip()
            if len(cont_val) >= 10 and cont_val[:4].isalpha():
                return ri

    return fallback


def _find_fwo_column(df: pd.DataFrame, data_start: int):
    """헤더 영역에서 'FWO Doc.' / 'FWO No.' 계열 열제목을 찾는다 (열 위치 무관)."""
    for ri in range(min(data_start, len(df))):
        for ci in range(len(df.columns)):
            title = _norm(df.iloc[ri, ci]).upper()
            if "FWODOC" in title or "FWONO" in title:
                return ci
    return None


def parse_mobis_excel(file_bytes: bytes) -> dict:
    """모비스 검증 엑셀 파싱."""
    from app.services.excel_service import read_excel_bytes
    df = read_excel_bytes(file_bytes)
    # 병합셀 해제(anchor 값으로 채움) — 병합된 헤더 인식 보정
    df = _expand_merged_cells(file_bytes, df)
    col_map, cost_exact, header_start = _find_header_columns(df)

    # 필수 컬럼 확인
    missing = [h for h in _REQUIRED_HEADERS if h not in col_map]
    if missing:
        raise ValueError(f"필수 컬럼을 찾을 수 없습니다: {', '.join(missing)}")

    found_costs = [h for h in _COST_HEADERS if h in col_map]
    if not found_costs:
        raise ValueError("비용 컬럼(내륙운임, 보관료, 상하차료, 셔틀료, 대기료)을 찾을 수 없습니다.")

    # 헤더 시작행부터 스캔 → 헤더행(구분="구분" 등)은 자동 스킵, 첫 데이터행을 찾음.
    # 카테고리/컨테이너 패턴을 못 찾으면 헤더 2행 다음(header_start+2)을 기본값으로.
    data_start = _find_data_start(df, col_map, scan_from=header_start, fallback=header_start + 2)

    fwo_col = _find_fwo_column(df, data_start)

    # 구간 컬럼 키 목록
    route_keys = ["출발지", "작업지", "경유지", "도착지", "ODCY도착지"]

    rows = []
    for ri in range(data_start, len(df)):
        container_no = _safe_str(df.iloc[ri, col_map["컨테이너 번호"]])
        c_inv = _safe_str(df.iloc[ri, col_map["C/INV\n번호"]])
        gubun = _safe_str(df.iloc[ri, col_map["구분"]])

        if not container_no and not c_inv:
            continue

        # 비용 항목별 값
        costs = {}
        for h in _COST_HEADERS:
            costs[h] = _safe_float(df.iloc[ri, col_map[h]]) if h in col_map else 0.0

        # 적요
        jukyo = ""
        if "적요" in col_map:
            jukyo = _safe_str(df.iloc[ri, col_map["적요"]])

        # 구간 정보
        route = {}
        for rk in route_keys:
            if rk in col_map:
                route[rk] = _safe_str(df.iloc[ri, col_map[rk]])
            else:
                route[rk] = ""

        # 날짜 정보 (출하일 / ODCY입고일 / ODCY반출일)
        dates = {}
        for hdr, key in _DATE_HEADER_TO_KEY.items():
            dates[key] = _safe_date(df.iloc[ri, col_map[hdr]]) if hdr in col_map else ""

        rows.append({
            "container_no": container_no,
            "c_inv_no": c_inv,
            "gubun": gubun,
            "costs": costs,
            "cost_sum": sum(costs.values()),
            "jukyo": jukyo,
            "fwo_doc": _safe_str(df.iloc[ri, fwo_col]) if fwo_col is not None else "",
            "route": route,
            "dates": dates,
            "row_number": ri + 1,
        })

    return {
        "rows": rows,
        "cost_headers": found_costs,
    }


_REF_FIELDS = ["pickup_name", "departure_name", "odcy_code", "dest_port_type", "odcy_destination_name"]
_REF_EMPTY = {f: "존재X" for f in _REF_FIELDS}

_EXPECTED_FIELDS = ["trkv_expected", "storage_expected", "handling_expected", "shuttle_expected"]
_EXPECTED_EMPTY = {f: "존재X" for f in _EXPECTED_FIELDS}
_EXPECTED_TO_MOBIS = {
    "trkv_expected": "내륙운임",
    "storage_expected": "보관료",
    "handling_expected": "상하차료",
    "shuttle_expected": "셔틀료",
}


def build_ref_lookup(session_id: int) -> dict:
    """2단계 검증결과에서 (c_invoice_no, container_no) → 참조 데이터 dict 빌드.
    반환 dict 구조: { (c_inv, container_no): { ...REF/EXPECTED 필드..., "_full_row": <2단계 결과 행 전체> } }
    _full_row 는 다운로드 시 우측 52컬럼 통째 전개에 사용.
    """
    from app import data_store
    results = data_store.load_results(session_id)
    lookup = {}
    for r in results:
        c_inv = (r.get("c_invoice_no") or "").strip()
        cont = (r.get("container_no") or "").strip()
        if not c_inv and not cont:
            continue
        key = (c_inv, cont)
        if key not in lookup:
            data = {f: (r.get(f) or "") for f in _REF_FIELDS}
            for f in _EXPECTED_FIELDS:
                data[f] = r.get(f)
            data["_full_row"] = r  # 2단계 검증결과 행 전체 (다운로드 우측 확장용)
            lookup[key] = data
    return lookup


def run_mobis_verification(filename: str, parsed: dict, ref_lookup: dict = None) -> dict:
    """
    모비스 검증 실행.
    오류 조건:
      1) GROVE 전송 합계 ≠ MOBIS 산출 합계
      2) GROVE ODCY 전송 행이 존재
    ref_lookup: build_ref_lookup()으로 생성한 2단계 검증결과 참조 dict (선택).
    """
    # 웹 화면을 엑셀 다운로드와 동일하게 렌더하기 위해 동일 헬퍼/헤더 사용 (단일 소스)
    from app.services.excel_service import (
        SECONDARY_HEADERS, SECONDARY_SECTIONS, secondary_row_to_list,
    )

    rows = parsed["rows"]
    cost_headers = parsed["cost_headers"]

    # (container_no, c_inv_no) 별로 그룹핑
    groups: dict[tuple, list] = {}
    group_order = []
    for row in rows:
        key = (row["container_no"], row["c_inv_no"])
        if key not in groups:
            groups[key] = []
            group_order.append(key)
        groups[key].append(row)

    results = []
    error_count = 0
    ok_count = 0

    for key in group_order:
        container_no, c_inv_no = key
        group_rows = groups[key]

        # 구분별 합계 + 항목별 세부값 계산
        cat_sums = {}
        cat_details = {}
        has_grove_odcy = False
        for cat in _CATEGORIES:
            matching = [r for r in group_rows if r["gubun"] == cat]
            if matching:
                if cat == CAT_GROVE_ODCY:
                    has_grove_odcy = True
                total = sum(r["cost_sum"] for r in matching)
                detail = {}
                for h in cost_headers:
                    detail[h] = sum(r["costs"].get(h, 0.0) for r in matching)
                cat_sums[cat] = total
                cat_details[cat] = detail
            else:
                cat_sums[cat] = None
                cat_details[cat] = None

        grove_odcy_sum = cat_sums.get(CAT_GROVE_ODCY) or 0.0
        grove_sum = cat_sums.get(CAT_GROVE) if cat_sums.get(CAT_GROVE) is not None else 0.0
        mobis_sum = cat_sums.get(CAT_MOBIS) if cat_sums.get(CAT_MOBIS) is not None else 0.0

        # ── 오류 판정 ──
        # 1) GROVE 전송 합계 ≠ MOBIS 산출 합계
        # 2) GROVE ODCY 전송 행이 존재
        error_reasons = []
        if abs(grove_sum - mobis_sum) >= 1:
            error_reasons.append(f"GROVE 전송({grove_sum:,.0f}) ≠ MOBIS 산출({mobis_sum:,.0f})")
        if has_grove_odcy:
            error_reasons.append("GROVE ODCY 전송 존재")
        is_error = len(error_reasons) > 0

        if is_error:
            error_count += 1
        else:
            ok_count += 1

        # 적요 수집 (GROVE ODCY 전송 행 우선, 없으면 아무 행)
        jukyo = ""
        grove_odcy_rows = [r for r in group_rows if r["gubun"] == CAT_GROVE_ODCY]
        if grove_odcy_rows:
            jukyo = grove_odcy_rows[0].get("jukyo", "")
        if not jukyo:
            for r in group_rows:
                if r.get("jukyo"):
                    jukyo = r["jukyo"]
                    break

        # 구간 정보 (MOBIS 산출 행에서 가져오기)
        route_info = {"출발지": "", "작업지": "", "경유지": "", "도착지": "", "ODCY도착지": ""}
        mobis_rows = [r for r in group_rows if r["gubun"] == CAT_MOBIS]
        if mobis_rows:
            route_info = mobis_rows[0].get("route", route_info)

        # 날짜 정보 (MOBIS 산출 행 우선, 비면 그룹 내 값 있는 행에서 보충)
        date_info = {k: "" for k in _DATE_KEYS}
        if mobis_rows:
            for k in _DATE_KEYS:
                v = (mobis_rows[0].get("dates") or {}).get(k)
                if v:
                    date_info[k] = v
        for k in _DATE_KEYS:
            if not date_info[k]:
                for gr in group_rows:
                    v = (gr.get("dates") or {}).get(k)
                    if v:
                        date_info[k] = v
                        break

        # 정산검증 참조 (2단계 검증결과에서 키 매칭)
        ref = dict(_REF_EMPTY) if ref_lookup is not None else {f: "" for f in _REF_FIELDS}
        expected = dict(_EXPECTED_EMPTY) if ref_lookup is not None else {f: "" for f in _EXPECTED_FIELDS}
        ref_full = None  # 2단계 검증결과 행 전체 (다운로드 우측 확장용)
        if ref_lookup is not None:
            ref_key = (c_inv_no, container_no)
            if ref_key in ref_lookup:
                ref_data = ref_lookup[ref_key]
                ref = {f: ref_data.get(f, "") for f in _REF_FIELDS}
                for f in _EXPECTED_FIELDS:
                    expected[f] = ref_data.get(f)
                ref_full = ref_data.get("_full_row")

        # 세부 비교: GROVE 전송 vs MOBIS 산출 항목별 차이 (오류행용)
        detail_diffs = {}
        grove_detail = cat_details.get(CAT_GROVE) or {}
        mobis_detail = cat_details.get(CAT_MOBIS) or {}
        for h in cost_headers:
            gv = grove_detail.get(h, 0.0)
            mv = mobis_detail.get(h, 0.0)
            detail_diffs[h] = abs(gv - mv) >= 1

        # 예상금액 vs MOBIS 산출 비교
        expected_diffs = {}
        for exp_key, mobis_key in _EXPECTED_TO_MOBIS.items():
            exp_val = expected.get(exp_key)
            if exp_val is None or exp_val == "" or exp_val == "존재X":
                expected_diffs[exp_key] = False
            else:
                mobis_val = mobis_detail.get(mobis_key, 0.0)
                expected_diffs[exp_key] = abs(_safe_float(exp_val) - mobis_val) >= 1

        # FWO No.: MOBIS 파일 열(MOBIS 산출 행 우선) → 2단계 검증결과
        fwo_doc = next((r["fwo_doc"] for r in mobis_rows + group_rows if r.get("fwo_doc")), "")
        if not fwo_doc and ref_full:
            fwo_doc = _safe_str(ref_full.get("fwo_doc"))

        result = {
            "fwo_doc": fwo_doc,
            "has_grove": cat_sums.get(CAT_GROVE) is not None,
            "has_mobis": cat_sums.get(CAT_MOBIS) is not None,
            "has_grove_odcy": has_grove_odcy,
            "container_no": container_no,
            "c_inv_no": c_inv_no,
            "is_error": is_error,
            "status": "오류" if is_error else "정상",
            "error_reasons": error_reasons,
            "jukyo": jukyo,
            "grove_odcy_sum": grove_odcy_sum,
            "grove_sum": grove_sum,
            "mobis_sum": mobis_sum,
            "grove_detail": grove_detail,
            "mobis_detail": mobis_detail,
            "detail_diffs": detail_diffs,
            "route": route_info,
            "ref": ref,
            "expected": expected,
            "expected_diffs": expected_diffs,
            "ref_full": ref_full,  # 2단계 검증결과 행 전체 (다운로드 우측 52컬럼용)
            "dates": date_info,    # MOBIS 일자 (출하일/ODCY입고일/ODCY반출일)
            # 웹 화면용: 엑셀과 동일한 [2단계] 셀 배열 (참조 미선택 시 None)
            "secondary_cells": (secondary_row_to_list(ref_full) if ref_lookup is not None else None),
        }
        results.append(result)

    # 참조 매칭된 행이 하나라도 있으면 [2단계] 블록 활성화 (엑셀과 동일 판정)
    has_secondary = any(r.get("ref_full") for r in results)

    out = {
        "filename": filename,
        "total_groups": len(results),
        "error_count": error_count,
        "ok_count": ok_count,
        "cost_headers": cost_headers,
        "results": results,
        # MOBIS 일자 섹션 (항상 표시)
        "date_headers": _DATE_HEADERS,   # 표시 라벨: 출하일/ODCY 입고일/ODCY 반출일
        "date_keys": _DATE_KEYS,         # 내부 키: 출하일/ODCY입고일/ODCY반출일
    }
    # [2단계] 블록 메타 (웹이 엑셀과 동일하게 동적 렌더하도록)
    if has_secondary:
        out["secondary_headers"] = SECONDARY_HEADERS
        out["secondary_sections"] = SECONDARY_SECTIONS
    return out


_COST_TO_CHARGE = {
    "내륙운임": "trkv",
    "보관료": "storage",
    "상하차료": "handling",
    "셔틀료": "shuttle",
    "대기료": "waiting",
}


def build_mobis_charge_lines(results: list) -> list[dict]:
    """오류 건의 차액(MOBIS 산출 − GROVE 전송)을 항목별 차지 라인으로 변환.
    GROVE ODCY 전송이 있거나 MOBIS 산출이 없는 건은 제외 (GROVE 전송이 없으면 MOBIS 전액).
    """
    lines = []
    for r in results:
        if not r.get("is_error") or r.get("has_grove_odcy") or not r.get("has_mobis"):
            continue
        fwo_doc = r.get("fwo_doc") or ""
        grove = r.get("grove_detail") or {}
        mobis = r.get("mobis_detail") or {}
        for cost, prefix in _COST_TO_CHARGE.items():
            diff = _safe_float(mobis.get(cost)) - _safe_float(grove.get(cost))
            if abs(diff) < 1:
                continue
            lines.append({
                "fwo_no": fwo_doc or r.get("c_inv_no", ""),  # FWO 없으면 C/INV 번호 + 노란색
                "container_no": r.get("container_no", ""),
                "prefix": prefix,
                "amount": int(diff) if diff.is_integer() else diff,
                "mark_fwo": not fwo_doc,
            })
    return lines


def generate_mobis_report(verification: dict) -> bytes:
    """모비스 검증 결과 엑셀 생성.
    ref_full(2단계 검증결과 행 전체)이 있는 행이 하나라도 있으면, 우측에
    2단계 검증결과 다운로드와 동일한 52개 컬럼 + 섹션 그룹 헤더를 함께 출력.
    """
    from app.services.excel_service import (
        SECONDARY_HEADERS, SECONDARY_SECTIONS, secondary_row_to_list,
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "모비스검증결과"

    cost_headers = _COST_HEADERS  # 항상 5개 비용 항목 사용

    FILL_ERROR = PatternFill("solid", fgColor="FFC7CE")
    FILL_OK = PatternFill("solid", fgColor="FFFFFF")
    FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
    FILL_HEADER_MAIN = PatternFill("solid", fgColor="374151")
    FILL_HEADER_GROVE = PatternFill("solid", fgColor="1A73E8")
    FILL_HEADER_MOBIS = PatternFill("solid", fgColor="0F766E")
    FILL_HEADER_ROUTE = PatternFill("solid", fgColor="6B21A8")

    FONT_HEADER = Font(bold=True, color="FFFFFF", size=10)
    FONT_ERROR = Font(color="9C0006", size=10)
    FONT_NORMAL = Font(size=10)

    nc = len(cost_headers)  # 비용 항목 수
    _REF_LABELS = ["픽업지명", "출하지명", "ODCY코드", "도착지포트구분", "ODCY도착지명"]
    _ROUTE_LABELS = ["출발지", "작업지", "경유지", "도착지", "ODCY도착지"]
    FILL_HEADER_REF = PatternFill("solid", fgColor="B45309")
    FILL_HEADER_EXPECTED = PatternFill("solid", fgColor="15803D")
    FILL_HEADER_DATE = PatternFill("solid", fgColor="475569")
    _EXPECTED_LABELS = ["TRKV예상금액", "보관료예상금액", "상하차료예상금액", "셔틀료예상금액"]
    _DATE_LABELS = _DATE_HEADERS  # 출하일 / ODCY 입고일 / ODCY 반출일
    nd = len(_DATE_LABELS)        # 날짜 컬럼 수 (3)

    # 2단계 검증결과 우측 확장 여부 (결과 중 ref_full 보유 행이 하나라도 있으면 활성화)
    results_list = verification.get("results") or []
    has_secondary = any(r.get("ref_full") for r in results_list)
    sec_count = len(SECONDARY_HEADERS) if has_secondary else 0  # 보통 57

    # ── Row 1: 그룹 헤더 (병합) ─────────────────────────────
    # 기본+GROVE+MOBIS+정산예상+정산참조+구간+2단계+MOBIS일자
    total_cols = 9 + nc * 2 + 4 + 5 + 5 + sec_count + nd
    ws.append([""] * total_cols)
    # 기본 정보 (1~9)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    c = ws.cell(row=1, column=1, value="기본 정보")
    c.fill = FILL_HEADER_MAIN; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    # GROVE 전송 세부 (10 ~ 9+nc)
    gs = 10; ge = 9 + nc
    ws.merge_cells(start_row=1, start_column=gs, end_row=1, end_column=ge)
    c = ws.cell(row=1, column=gs, value="GROVE 전송 세부")
    c.fill = FILL_HEADER_GROVE; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    # MOBIS 산출 세부 (ge+1 ~ ge+nc)
    ms = ge + 1; me = ge + nc
    ws.merge_cells(start_row=1, start_column=ms, end_row=1, end_column=me)
    c = ws.cell(row=1, column=ms, value="MOBIS 산출 세부")
    c.fill = FILL_HEADER_MOBIS; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    # 정산 예상금액 (me+1 ~ me+4)
    es = me + 1; ee = me + 4
    ws.merge_cells(start_row=1, start_column=es, end_row=1, end_column=ee)
    c = ws.cell(row=1, column=es, value="정산 예상금액")
    c.fill = FILL_HEADER_EXPECTED; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    # 정산검증 참조 (ee+1 ~ ee+5)
    refs = ee + 1; refe = ee + 5
    ws.merge_cells(start_row=1, start_column=refs, end_row=1, end_column=refe)
    c = ws.cell(row=1, column=refs, value="정산검증 참조")
    c.fill = FILL_HEADER_REF; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    # 구간 (refe+1 ~ refe+5)
    rts = refe + 1; rte = refe + 5
    ws.merge_cells(start_row=1, start_column=rts, end_row=1, end_column=rte)
    c = ws.cell(row=1, column=rts, value="구간 (MOBIS 산출)")
    c.fill = FILL_HEADER_ROUTE; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")

    # ── 2단계 검증결과 섹션 그룹 헤더 (rte+1 부터) ─────────────
    # SECONDARY_SECTIONS 는 1-based (1~52). rte 다음 컬럼이 1번 컬럼이 되도록 offset.
    sec_offset = rte  # 시작 컬럼 = sec_offset + 1
    if has_secondary:
        for s_start, s_end, s_label, s_group_bg, _s_col_bg, _s_col_font in SECONDARY_SECTIONS:
            abs_start = sec_offset + s_start
            abs_end = sec_offset + s_end
            cell = ws.cell(row=1, column=abs_start, value=f"[2단계] {s_label}")
            cell.fill = PatternFill("solid", fgColor=s_group_bg)
            cell.font = FONT_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if abs_end > abs_start:
                ws.merge_cells(start_row=1, start_column=abs_start,
                               end_row=1, end_column=abs_end)

    # ── MOBIS 일자 그룹 헤더 (맨우측) ─────────────────────────
    date_start = rte + sec_count + 1
    date_end = date_start + nd - 1
    ws.merge_cells(start_row=1, start_column=date_start, end_row=1, end_column=date_end)
    c = ws.cell(row=1, column=date_start, value="MOBIS 일자")
    c.fill = FILL_HEADER_DATE; c.font = FONT_HEADER; c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # ── Row 2: 개별 컬럼 헤더 ───────────────────────────────
    headers2 = [
        "#", "컨테이너 번호", "C/INV 번호",
        "결과", "오류사유", "오류사유_모비스",
        "GROVE ODCY\n전송 합계", "GROVE 전송\n합계", "MOBIS 산출\n합계",
    ]
    headers2 += [f"G_{h}" for h in cost_headers]
    headers2 += [f"M_{h}" for h in cost_headers]
    headers2 += _EXPECTED_LABELS
    headers2 += _REF_LABELS
    headers2 += _ROUTE_LABELS
    if has_secondary:
        # 2단계 컬럼명에 prefix "[2단계] " 부여 — 동일 명칭(예: "도착지명") 중복 회피
        headers2 += [f"[2단계] {h}" for h in SECONDARY_HEADERS]
    headers2 += _DATE_LABELS  # MOBIS 일자 (맨우측)

    ws.append(headers2)
    # 2단계 섹션별 컬럼 배경색 (excel_service._SECTIONS 의 col_bg/col_font 사용)
    secondary_col_fills = []
    secondary_col_fonts = []
    if has_secondary:
        for col_idx in range(1, len(SECONDARY_HEADERS) + 1):
            col_bg = "FFFFFF"
            col_font_color = "000000"
            for s_start, s_end, _s_label, _gbg, s_col_bg, s_col_font in SECONDARY_SECTIONS:
                if s_start <= col_idx <= s_end:
                    col_bg = s_col_bg
                    col_font_color = s_col_font
                    break
            secondary_col_fills.append(PatternFill("solid", fgColor=col_bg))
            secondary_col_fonts.append(Font(bold=True, color=col_font_color, size=9))

    header_fills = (
        [FILL_HEADER_MAIN] * 9
        + [FILL_HEADER_GROVE] * nc
        + [FILL_HEADER_MOBIS] * nc
        + [FILL_HEADER_EXPECTED] * 4
        + [FILL_HEADER_REF] * 5
        + [FILL_HEADER_ROUTE] * 5
        + secondary_col_fills
        + [FILL_HEADER_DATE] * nd
    )
    header_fonts_per_col = (
        [FONT_HEADER] * (9 + nc + nc + 4 + 5 + 5)
        + secondary_col_fonts
        + [FONT_HEADER] * nd
    )
    for ci, cell in enumerate(ws[2], 1):
        cell.fill = header_fills[ci - 1] if ci - 1 < len(header_fills) else FILL_HEADER_MAIN
        cell.font = header_fonts_per_col[ci - 1] if ci - 1 < len(header_fonts_per_col) else FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 36

    money_fmt = '#,##0'

    for idx, r in enumerate(verification["results"], 1):
        is_err = r["is_error"]
        gd = r.get("grove_detail") or {}
        md = r.get("mobis_detail") or {}
        dd = r.get("detail_diffs") or {}
        rf = r.get("ref") or {}
        rt = r.get("route") or {}

        row_data = [
            idx,
            r["container_no"], r["c_inv_no"],
            r["status"],
            " / ".join(r["error_reasons"]) if r["error_reasons"] else "",
            r.get("jukyo", ""),
            r["grove_odcy_sum"], r["grove_sum"], r["mobis_sum"],
        ]
        # GROVE 세부
        for h in cost_headers:
            row_data.append(gd.get(h, 0.0) if is_err else "")
        # MOBIS 세부
        for h in cost_headers:
            row_data.append(md.get(h, 0.0) if is_err else "")
        # 정산 예상금액 (오류행만)
        exp = r.get("expected") or {}
        for f in _EXPECTED_FIELDS:
            if not is_err:
                row_data.append("")
            else:
                val = exp.get(f)
                if val is None or val == "" or val == "존재X":
                    row_data.append(val if val == "존재X" else "")
                else:
                    row_data.append(_safe_float(val))
        # 정산검증 참조
        row_data += [rf.get(f, "") for f in _REF_FIELDS]
        # 구간
        row_data += [rt.get("출발지", ""), rt.get("작업지", ""), rt.get("경유지", ""),
                     rt.get("도착지", ""), rt.get("ODCY도착지", "")]
        # 2단계 검증결과 행 전체 (매칭 없으면 빈 셀 52개)
        if has_secondary:
            row_data += secondary_row_to_list(r.get("ref_full"))
        # MOBIS 일자 (맨우측)
        dts = r.get("dates") or {}
        row_data += [dts.get(k, "") for k in _DATE_KEYS]

        ws.append(row_data)
        excel_row = ws.max_row
        base_fill = FILL_ERROR if is_err else FILL_OK
        base_font = FONT_ERROR if is_err else FONT_NORMAL

        for ci in range(1, len(row_data) + 1):
            cell = ws.cell(row=excel_row, column=ci)
            cell.fill = base_fill
            cell.font = base_font
            cell.alignment = Alignment(vertical="center")
            if ci in (7, 8, 9):
                cell.number_format = money_fmt

        # 세부 비용 금액 포맷 + 노란 음영
        if is_err:
            for i, h in enumerate(cost_headers):
                # GROVE 세부 셀
                g_ci = 10 + i
                cell_g = ws.cell(row=excel_row, column=g_ci)
                cell_g.number_format = money_fmt
                # MOBIS 세부 셀
                m_ci = 10 + nc + i
                cell_m = ws.cell(row=excel_row, column=m_ci)
                cell_m.number_format = money_fmt
                # 차이나는 항목 → 노란 음영
                if dd.get(h, False):
                    cell_g.fill = FILL_YELLOW
                    cell_m.fill = FILL_YELLOW

        # 정산 예상금액 포맷 + 노란 음영
        ed = r.get("expected_diffs") or {}
        for i, f in enumerate(_EXPECTED_FIELDS):
            exp_ci = 10 + nc * 2 + i  # GROVE(nc) + MOBIS(nc) 이후
            cell_e = ws.cell(row=excel_row, column=exp_ci)
            val = (r.get("expected") or {}).get(f)
            if val is not None and val != "" and val != "존재X":
                cell_e.number_format = money_fmt
            if ed.get(f, False):
                cell_e.fill = FILL_YELLOW

    # ── 열 너비 ─────────────────────────────────────────────
    base_widths = [5, 18, 18, 8, 24, 24, 16, 16, 16]
    for i, w in enumerate(base_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for i in range(nc * 2):
        ws.column_dimensions[get_column_letter(10 + i)].width = 14
    # 정산 예상금액 (4열)
    exp_start = 10 + nc * 2
    for i in range(4):
        ws.column_dimensions[get_column_letter(exp_start + i)].width = 14
    ref_start = exp_start + 4
    for i in range(5):
        ws.column_dimensions[get_column_letter(ref_start + i)].width = 16
    route_start = ref_start + 5
    for i in range(5):
        ws.column_dimensions[get_column_letter(route_start + i)].width = 12

    # 2단계 컬럼 너비 + 금액 컬럼 천단위 콤마 포맷
    if has_secondary:
        sec_col_start = route_start + 5  # 1-based
        # 금액 포함 컬럼 인덱스(2단계 헤더 1-based)
        money_sec_cols = {idx + 1 for idx, h in enumerate(SECONDARY_HEADERS)
                          if "금액" in h or "단가" in h}
        for i, h in enumerate(SECONDARY_HEADERS):
            abs_col = sec_col_start + i
            # 너비: 헤더 길이 기준 + 여유
            w = max(10, min(len(h) + 4, 26))
            ws.column_dimensions[get_column_letter(abs_col)].width = w
            # 데이터 행에 number_format 적용
            if (i + 1) in money_sec_cols:
                for row_idx in range(3, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=abs_col)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = money_fmt

    # MOBIS 일자 컬럼 너비
    date_col_start = route_start + 5 + sec_count  # 1-based
    for i in range(nd):
        ws.column_dimensions[get_column_letter(date_col_start + i)].width = 13

    ws.freeze_panes = "A3"

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
