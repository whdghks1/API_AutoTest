
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Behave 결과(behave_results.xlsx)를 기존 엑셀의 L열에 반영
Usage:
  python apply_results_to_excel.py --input "/경로/스푼_TC.xlsx" --sheet "API 테스트" --result_col L --report reports/behave_results.xlsx --output "스푼_TC_자동화적용.xlsx"
"""
import argparse
from openpyxl import load_workbook
import pandas as pd

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, help="원본 엑셀 파일 경로")
    parser.add_argument("--sheet", default="API 테스트", help="시트 이름")
    parser.add_argument("--result_col", default="L", help="결과를 쓸 컬럼 (기본: L)")
    parser.add_argument("--report", default="reports/behave_results.xlsx", help="Behave 엑셀 리포트 경로")
    parser.add_argument("--output", default="스푼_TC_자동화적용.xlsx", help="저장 파일명")
    args = parser.parse_args()

    df = pd.read_excel(args.report)
    tc_to_status = dict(zip(df["TC_ID"], df["상태"]))

    wb = load_workbook(args.input)
    if args.sheet not in wb.sheetnames:
        raise SystemExit(f"시트 '{args.sheet}'을(를) 찾을 수 없습니다.")
    ws = wb[args.sheet]

    # 컬럼 문자 → 번호
    col_map = {c: i+1 for i, c in enumerate("ABCDEFGHIJKLMNOPQRSTUVWXYZ")}
    col_idx = col_map[args.result_col.upper()]

    updated = 0
    for row in range(2, ws.max_row + 1):  # 헤더 제외
        tc_id = ws.cell(row=row, column=1).value  # A열 TC-xx
        if isinstance(tc_id, str) and tc_id.strip() in tc_to_status:
            ws.cell(row=row, column=col_idx).value = tc_to_status[tc_id.strip()]
            updated += 1

    wb.save(args.output)
    print(f"적용 완료: {updated}건, 저장 파일: {args.output}")

if __name__ == "__main__":
    main()
