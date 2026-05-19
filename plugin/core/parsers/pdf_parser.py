"""PDF 파일 파서."""
from __future__ import annotations
from pathlib import Path
from typing import Any
import pdfplumber


def parse(file_path: str | Path) -> dict[str, Any]:
    sections: list[dict] = []
    tables: list[dict] = []

    with pdfplumber.open(str(file_path)) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            lines = [l.strip() for l in text.splitlines() if l.strip()]

            # 첫 줄을 제목으로 간주
            heading = lines[0] if lines else f"Page {page_num}"
            body = lines[1:] if len(lines) > 1 else []

            sections.append({
                "heading": heading,
                "body": body,
                "level": 1,
                "page": page_num,
            })

            # 테이블 추출
            for tbl in page.extract_tables():
                if tbl:
                    rows = [[str(c) if c else "" for c in row] for row in tbl]
                    tables.append({"rows": rows, "page": page_num})

    return {
        "file_type": "pdf",
        "file_path": str(file_path),
        "sections": sections,
        "tables": tables,
        "page_count": len(sections),
    }
