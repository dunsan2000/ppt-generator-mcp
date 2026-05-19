"""
PPT 빌더 에이전트.
슬라이드 플랜을 받아 템플릿을 엄격하게 따르는 PPTX 파일을 생성한다.
"""
from __future__ import annotations
import sys
from pathlib import Path
from typing import Any

# 패키지 경로 추가
sys.path.insert(0, str(Path(__file__).parent.parent))

from core.builder import PPTBuilder


class PPTBuilderAgent:
    def __init__(self):
        self.builder = PPTBuilder()

    def build(self, slide_plan: list[dict], output_path: str) -> dict[str, Any]:
        """
        slide_plan: SlideArchitect.plan() 의 'slide_plan' 키 값
        output_path: 저장 경로 (.pptx)
        """
        out = self.builder.build(slide_plan, output_path)
        return {
            "success": True,
            "output_path": str(out),
            "slide_count": len(slide_plan),
        }
