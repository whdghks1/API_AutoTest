#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel → Behave Feature 변환기 (CSV 모드)
- 각 TC 행을 개별 Scenario로 생성
- 시나리오명에 [TC-XX] 포함 → 실행 후 결과를 엑셀에 매핑 가능
- tier_names는 항상 CSV(콤마) 문자열로 정규화
- 불릿/개행/전각 콜론(:/：) 및 다국어 구분자(, ; ， 、)까지 대응
"""

import os
import argparse
import re
from openpyxl import load_workbook

PARAM_KEYS = ["sort", "tier_names", "page_size"]


def norm(s):
    return "" if s is None else str(s).strip()


def header_map(ws):
    """1행 헤더 맵 {col_index: header_string}"""
    return {c: norm(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)}


def find_col_by_keywords(hmap, keywords):
    """헤더에 특정 키워드가 포함된 컬럼 인덱스 리스트 반환"""
    res = []
    for col, name in hmap.items():
        if not name:
            continue
        low = str(name).lower()
        if any(k in low for k in keywords):
            res.append(col)
    return res


def extract_tc_id(hmap, ws, row):
    """TC ID 추출: 'tc' 포함 헤더 우선, 없으면 A열에서 TC-숫자 패턴"""
    tc_cols = find_col_by_keywords(hmap, ["tc"])
    for c in tc_cols:
        v = ws.cell(row=row, column=c).value
        if v and re.search(r"(TC-\d+)", str(v), re.I):
            return re.search(r"(TC-\d+)", str(v), re.I).group(1).upper()
    v = ws.cell(row=row, column=1).value
    if v and re.search(r"(TC-\d+)", str(v), re.I):
        return re.search(r"(TC-\d+)", str(v), re.I).group(1).upper()
    return ""


def extract_params(hmap, ws, row):
    """
    파라미터 추출(robust):
    - 헤더명 일치 → 우선 사용
    - 행 전체 텍스트를 합쳐 줄단위로 `key [: or ： or =] value` 패턴 파싱
    - tier_names는 모든 tier 관련 컬럼/텍스트에서 수집 후 CSV로 정규화
    """
    params = {}

    # 1) 동일 헤더명에서 직접
    low_name_to_col = {(hmap[c] or "").lower(): c for c in hmap}
    for k in PARAM_KEYS:
        if k in low_name_to_col:
            params[k] = norm(ws.cell(row=row, column=low_name_to_col[k]).value)

    # 2) 행 전체 텍스트를 합쳐 줄 단위 파싱 (불릿/전각 콜론 포함)
    row_text_parts = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        if v:
            row_text_parts.append(str(v))
    blob = "\n".join(row_text_parts)

    # 불릿(- • ·) 무시 + 전각 콜론(：)까지 허용 + 줄 끝까지 캡처
    # 예: " - tier_names : Red_Choice,Orange_Choice,voice"
    pat = re.compile(
        r'(?im)^\s*[-•·]?\s*(sort|tier_names|page_size)\s*[:：=]\s*(.+?)\s*$')
    for m in pat.finditer(blob):
        k = m.group(1).lower()
        v = m.group(2).strip()
        params[k] = v

    # 기본값 보강
    params.setdefault("sort", "5")
    params.setdefault("page_size", "6")

    # 3) 🔒 CSV 정규화: tier_names 수집 (멀티 컬럼/복합 구분자 지원)
    tier_candidates = []

    # 3-1) 'tier'가 들어간 모든 헤더 컬럼에서 값 수집
    for col, name in hmap.items():
        if not name:
            continue
        if "tier" in str(name).lower():  # tier / tier_name / tier_names 등
            v = ws.cell(row=row, column=col).value
            if v:
                tier_candidates += [p.strip()
                                    for p in re.split(r"[,\n;，、]+", str(v)) if p.strip()]

    # 3-2) blob에서 잡은 tier_names도 합치기
    if params.get("tier_names"):
        tier_candidates += [p.strip() for p in re.split(r"[,\n;，、]+",
                                                        str(params["tier_names"])) if p.strip()]

    # 중복 제거(순서 보존)
    seen, uniq = set(), []
    for t in tier_candidates:
        if t not in seen:
            uniq.append(t)
            seen.add(t)

    params["tier_names"] = ",".join(
        uniq) if uniq else "Red_Choice,Orange_Choice,voice"
    return params


def extract_field_path(hmap, ws, row):
    """
    필드 존재 검증 경로 추출:
    - 'field', '필드', '검증', '경로' 키워드 포함 헤더 우선
    - 없으면 셀 텍스트 중 'results[' 로 시작하는 값을 사용
    """
    cols = find_col_by_keywords(hmap, ["field", "필드", "검증", "경로"])
    for c in cols:
        v = ws.cell(row=row, column=c).value
        if isinstance(v, str) and "results[" in v:
            return v.strip()
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        if isinstance(v, str) and v.strip().startswith("results["):
            return v.strip()
    return ""


def is_number_like(s):
    try:
        float(str(s))
        return True
    except Exception:
        return False


def extract_expected_status(hmap, ws, row, params):
    """
    기대 상태코드:
    - 'status', '응답', '예상' 포함 헤더에서 숫자 찾기
    - 없으면 휴리스틱(문자 sort/page_size 있으면 400, 아니면 200)
    """
    cols = find_col_by_keywords(hmap, ["status", "응답", "예상"])
    for c in cols:
        v = ws.cell(row=row, column=c).value
        if v and str(v).strip().isdigit():
            return int(str(v).strip())
    if not is_number_like(params.get("sort", "")) or not is_number_like(params.get("page_size", "")):
        return 400
    return 200


def build_scenario(tc_id, params, expected_status, field_path):
    """항상 콜론 버전(`with params:`) 사용하여 스텝과 정확히 매칭"""
    rows = []
    for k in ["sort", "tier_names", "page_size"]:
        rows.append(f"      | {k:<10} | {params[k]} |")

    name = f"[{tc_id}]"
    if field_path:
        return f"""
  Scenario: {name} 필드 존재 확인
    When I GET "/recommend/bundle/badge" with params:
{os.linesep.join(rows)}
    Then the response status should be 200
    And the response JSON should match the recommend schema
    And the field "{field_path}" should exist in at least one result item
""".rstrip()
    else:
        return f"""
  Scenario: {name} 파라미터 동작 확인
    When I GET "/recommend/bundle/badge" with params:
{os.linesep.join(rows)}
    Then the response status should be {expected_status}
    And "results" should be an array
""".rstrip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True,
                    help="원본 엑셀 경로 (예: 스푼_TC.xlsx)")
    ap.add_argument("--sheet", default="API 테스트", help="시트명 (기본: API 테스트)")
    ap.add_argument(
        "--output", default="features/generated_from_excel.feature", help="생성할 feature 경로")
    ap.add_argument("--debug", action="store_true", help="파싱 결과를 콘솔에 출력")
    args = ap.parse_args()

    wb = load_workbook(args.input, data_only=True)
    if args.sheet not in wb.sheetnames:
        raise SystemExit(
            f"시트 '{args.sheet}'을(를) 찾을 수 없습니다. 시트 목록: {wb.sheetnames}")
    ws = wb[args.sheet]

    # 기존 파일 삭제(덮어쓰기 보장)
    if os.path.exists(args.output):
        os.remove(args.output)

    hmap = header_map(ws)
    scenarios = []
    for row in range(2, ws.max_row + 1):
        tc_id = extract_tc_id(hmap, ws, row)
        if not tc_id:
            continue
        params = extract_params(hmap, ws, row)
        field_path = extract_field_path(hmap, ws, row)
        expected_status = extract_expected_status(hmap, ws, row, params)
        scenarios.append(build_scenario(
            tc_id, params, expected_status, field_path))

        if args.debug:
            print(
                f"[DEBUG row {row}] TC={tc_id} params={params} field_path={field_path} expected={expected_status}")

    feature_text = f"""@generated
Feature: Excel 기반 자동 생성 - /recommend/bundle/badge
  Background:
    Given the API base URL is configured
    And I set header "Accept" to "application/json"
{os.linesep.join(scenarios)}

"""
    out_path = args.output
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(feature_text)
    print(f"생성 완료: {out_path} (시나리오 {len(scenarios)}건)")


if __name__ == "__main__":
    main()
