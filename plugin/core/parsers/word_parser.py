"""Word(.docx) 파일 파서."""
from __future__ import annotations
from pathlib import Path
from typing import Any
import docx


def parse(file_path: str | Path) -> dict[str, Any]:
    doc = docx.Document(str(file_path))
    sections: list[dict] = []
    current: dict | None = None

    for para in doc.paragraphs:
        style = para.style.name
        text = para.text.strip()
        if not text:
            continue

        if style.startswith("Heading 1") or style == "Title":
            if current:
                sections.append(current)
            current = {"heading": text, "body": [], "level": 1}
        elif style.startswith("Heading 2"):
            if current:
                sections.append(current)
            current = {"heading": text, "body": [], "level": 2}
        else:
            if current is None:
                current = {"heading": "", "body": [], "level": 0}
            current["body"].append(text)

    if current:
        sections.append(current)

    # 테이블 추출
    tables: list[dict] = []
    for tbl in doc.tables:
        rows = []
        for row in tbl.rows:
            rows.append([cell.text.strip() for cell in row.cells])
        tables.append({"rows": rows})

    return {
        "file_type": "word",
        "file_path": str(file_path),
        "sections": sections,
        "tables": tables,
        "full_text": "\n".join(p.text for p in doc.paragraphs if p.text.strip()),
    }
