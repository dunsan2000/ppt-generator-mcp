from pathlib import Path
from typing import Any


def parse_file(file_path: str | Path) -> dict[str, Any]:
    """확장자를 보고 적절한 파서를 선택해 실행한다."""
    path = Path(file_path)
    ext = path.suffix.lower()

    if ext in (".xlsx", ".xls", ".xlsm"):
        from . import excel_parser
        return excel_parser.parse(path)
    elif ext in (".docx", ".doc"):
        from . import word_parser
        return word_parser.parse(path)
    elif ext == ".pdf":
        from . import pdf_parser
        return pdf_parser.parse(path)
    else:
        raise ValueError(f"지원하지 않는 파일 형식: {ext}")
