"""
원천세 대조작업 - '26.06' 시트 접수번호 열 자동 추가 스크립트

다른 지사/담당자로부터 구양식(접수번호 열이 없는) 원천세 현황 파일을 받았을 때,
최종본 양식(2026-07-29 확정 샘플 기준)과 동일하게 접수번호 열 4개를
정확한 위치에 자동으로 삽입해준다.

구양식 '26.06' 시트 헤더(2행):
  ... Q=신고, R=사업소득 간이지급명세서, S=근로소득 간이지급명세서,
      T=일용근로소득 지급명세서, U=근로내용확인신고, V=비고

신양식(최종본) '26.06' 시트 헤더(2행):
  ... Q=신고, R=원천세 접수번호, S=사업소득 간이지급명세서, T=사업소득 간이지급명세서 접수번호,
      U=근로소득 간이지급명세서, V=근로소득 간이지급명세서 접수번호,
      W=일용근로소득 지급명세서, X=일용근로소득 지급명세서 접수번호,
      Y=근로내용확인신고, Z=비고

사용법:
  python add_reconciliation_columns.py <입력파일.xlsx> [출력파일.xlsx]
  출력파일을 생략하면 입력파일명 뒤에 '_신양식'을 붙여 저장한다.
"""

import sys
import copy
from pathlib import Path

import openpyxl

SHEET_NAME = "26.06"

# (삽입할 old-index 위치[여기 앞에 삽입], 새 헤더 텍스트, 스타일을 복사해올 헤더열 letter)
# old-index가 큰 것부터 처리해야 왼쪽 열 번호가 흐트러지지 않는다.
INSERTIONS = [
    (21, "일용근로소득 지급명세서 접수번호", "T"),  # T(구:일용근로소득 지급명세서) 뒤
    (20, "근로소득 간이지급명세서 접수번호", "S"),   # S(구:근로소득 간이지급명세서) 뒤
    (19, "사업소득 간이지급명세서 접수번호", "R"),   # R(구:사업소득 간이지급명세서) 뒤
    (18, "원천세 접수번호", "Q"),                    # Q(신고) 뒤
]

EXPECTED_OLD_HEADERS = {
    "Q2": "신고",
    "R2": "사업소득 간이지급명세서",
    "S2": "근로소득 간이지급명세서",
    "T2": "일용근로소득 지급명세서",
    "U2": "근로내용확인신고",
    "V2": "비고",
}


def _copy_style(src_cell, dst_cell):
    dst_cell.font = copy.copy(src_cell.font)
    dst_cell.border = copy.copy(src_cell.border)
    dst_cell.fill = copy.copy(src_cell.fill)
    dst_cell.alignment = copy.copy(src_cell.alignment)
    dst_cell.number_format = src_cell.number_format


def convert(input_path: str, output_path: str) -> None:
    wb = openpyxl.load_workbook(input_path)
    if SHEET_NAME not in wb.sheetnames:
        raise SystemExit(f"'{SHEET_NAME}' 시트를 찾을 수 없습니다: {input_path}")
    ws = wb[SHEET_NAME]

    actual = {coord: ws[coord].value for coord in EXPECTED_OLD_HEADERS}
    if actual == {"Q2": "신고", "R2": "원천세 접수번호"} or ws["R2"].value == "원천세 접수번호":
        raise SystemExit("이미 신양식(접수번호 열 포함) 파일입니다. 변환을 건너뜁니다.")
    if actual != EXPECTED_OLD_HEADERS:
        raise SystemExit(
            "구양식 헤더와 일치하지 않습니다. 파일 구조를 확인해주세요.\n"
            f"예상: {EXPECTED_OLD_HEADERS}\n실제: {actual}"
        )

    for insert_before, header_text, style_col in INSERTIONS:
        ws.insert_cols(insert_before)
        header_row2_src = ws[f"{style_col}2"]
        header_row1_src = ws[f"{style_col}1"]
        new_col_letter = openpyxl.utils.get_column_letter(insert_before)

        new_row2 = ws[f"{new_col_letter}2"]
        new_row2.value = header_text
        _copy_style(header_row2_src, new_row2)

        new_row1 = ws[f"{new_col_letter}1"]
        _copy_style(header_row1_src, new_row1)

    # 1행 '6월' 병합 범위가 새로 삽입된 열까지 자동으로 늘어나지 않으므로 재설정한다.
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row == 1 and merged_range.max_row == 1 and merged_range.min_col == 9:
            ws.unmerge_cells(str(merged_range))
            ws.merge_cells(start_row=1, start_column=9, end_row=1, end_column=ws.max_column)
            break

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"변환 완료: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        raise SystemExit(1)

    in_path = sys.argv[1]
    if len(sys.argv) >= 3:
        out_path = sys.argv[2]
    else:
        p = Path(in_path)
        out_path = str(p.with_name(f"{p.stem}_신양식{p.suffix}"))

    convert(in_path, out_path)
