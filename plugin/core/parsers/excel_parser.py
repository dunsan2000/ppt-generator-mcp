"""Excel 파일 파서 - 시트별로 구조화된 데이터를 반환한다."""
from __future__ import annotations
from pathlib import Path
from typing import Any
import openpyxl


def parse(file_path: str | Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(file_path), data_only=True)
    sheets: list[dict] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows: list[list[Any]] = []
        for row in ws.iter_rows(values_only=True):
            # 빈 행 스킵
            if all(cell is None for cell in row):
                continue
            rows.append([str(c) if c is not None else "" for c in row])

        if not rows:
            continue

        # 첫 행을 헤더로 간주
        header = rows[0]
        data_rows = rows[1:]

        # 병합 셀 정보
        merged = [str(m) for m in ws.merged_cells.ranges]

        sheets.append({
            "sheet_name": sheet_name,
            "header": header,
            "rows": data_rows,
            "all_rows": rows,       # 헤더 포함 전체
            "merged_cells": merged,
            "row_count": len(data_rows),
            "col_count": len(header),
        })

    wb.close()
    return {
        "file_type": "excel",
        "file_path": str(file_path),
        "sheets": sheets,
        "sheet_count": len(sheets),
    }
