"""
콘텐츠 애널리스트 에이전트.
입력 파일을 파싱해 구조화된 데이터를 반환한다.
"""
from __future__ import annotations
from pathlib import Path
from typing import Any

from core.parsers import parse_file


class ContentAnalyst:
    def parse(self, file_path: str) -> dict[str, Any]:
        return parse_file(Path(file_path))
