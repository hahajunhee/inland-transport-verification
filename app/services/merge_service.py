"""여러 정산 엑셀(1단계 체크리스트·2단계 정산검증 업로드 포맷)을 하나로 병합."""
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from app.services.excel_service import read_excel_bytes

HEADER_MARKERS = ["Cont.Category", "픽업지", "D/G여부"]


def _find_header_row(df: pd.DataFrame) -> int:
    for i, row in df.iterrows():
        row_values = [str(v) for v in row.values]
        if any(col in row_values for col in HEADER_MARKERS):
            return i
    raise ValueError(
        "헤더 행을 찾을 수 없습니다. (Cont.Category, 픽업지, D/G여부 중 하나가 포함된 행이 필요합니다.)"
    )


def _is_blank_row(values) -> bool:
    return all(str(v).strip() in ("", "nan", "None") for v in values)


def merge_settlement_files(files: list[tuple[str, bytes]]) -> dict:
    """files: [(파일명, bytes), ...] → 헤더 기준 세로 병합.

    반환: {
        "content": bytes (xlsx),
        "filename": str,
        "per_file": [{"filename": str, "rows": int}],
        "total_rows": int,
        "columns": [str, ...],
    }
    """
    if not files:
        raise ValueError("합칠 파일이 없습니다.")

    base_columns: list[str] | None = None
    merged_rows: list[tuple[str, list]] = []  # (출처파일명, 행값)
    per_file = []

    for filename, file_bytes in files:
        df = read_excel_bytes(file_bytes)
        header_idx = _find_header_row(df)
        columns = [str(c).strip() for c in df.iloc[header_idx].tolist()]
        data = df.iloc[header_idx + 1:].reset_index(drop=True)
        data.columns = columns

        if base_columns is None:
            base_columns = columns

        aligned = data.reindex(columns=base_columns, fill_value="")

        kept = 0
        for _, raw_row in aligned.iterrows():
            values = list(raw_row.values)
            if _is_blank_row(values):
                continue
            merged_rows.append((filename, values))
            kept += 1

        per_file.append({"filename": filename, "rows": kept})

    wb = Workbook()
    ws = wb.active
    ws.title = "합친정산데이터"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    header_row = list(base_columns) + ["출처파일"]
    ws.append(header_row)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    for source_filename, values in merged_rows:
        clean = ["" if (v is None or str(v) == "nan") else v for v in values]
        ws.append(clean + [source_filename])

    for col_idx in range(1, len(header_row) + 1):
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 16

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    return {
        "content": buf.read(),
        "filename": "파일합치기_결과.xlsx",
        "per_file": per_file,
        "total_rows": len(merged_rows),
        "columns": base_columns,
    }
