"""
오케스트레이터 에이전트.

역할: ContentAnalyst → SlideArchitect → PPTBuilderAgent 를 순서대로 호출하고
결과를 조율해 최종 PPT를 생성한다.
Claude API tool_use 패턴으로 각 전문 에이전트를 지휘한다.
"""

from __future__ import annotations
import json
import os
from pathlib import Path
from typing import Any

import anthropic

from .content_analyst import ContentAnalyst
from .slide_architect import SlideArchitect
from .ppt_builder_agent import PPTBuilderAgent

MODEL = "claude-sonnet-4-6"


class Orchestrator:
    """에이전트 팀을 지휘하는 오케스트레이터."""

    def __init__(self, api_key: str | None = None):
        self.client = anthropic.Anthropic(api_key=api_key or os.environ.get("ANTHROPIC_API_KEY"))
        self.analyst = ContentAnalyst()
        self.architect = SlideArchitect(self.client)
        self.builder = PPTBuilderAgent()

    # ──────────────────────────────────────────────────────────
    # 도구 정의 (오케스트레이터가 호출할 수 있는 에이전트 인터페이스)
    # ──────────────────────────────────────────────────────────
    _TOOLS: list[dict] = [
        {
            "name": "parse_input_file",
            "description": "입력 파일(Excel/Word/PDF)을 파싱해 구조화된 콘텐츠를 반환한다.",
            "input_schema": {
                "type": "object",
                "properties": {
                    "file_path": {"type": "string", "description": "입력 파일 절대 경로"},
                },
                "required": ["file_path"],
            },
        },
        {
            "name": "plan_slides",
            "description": "파싱된 콘텐츠와 지시사항을 받아 슬라이드 플랜(JSON 배열)을 생성한다.",
            "input_schema": {
                "type": "object",
                "properties": {
                    "parsed_content": {"type": "object", "description": "parse_input_file 결과"},
                    "instructions": {"type": "string", "description": "추가 지시사항"},
                    "title": {"type": "string", "description": "프레젠테이션 제목"},
                },
                "required": ["parsed_content"],
            },
        },
        {
            "name": "build_presentation",
            "description": "슬라이드 플랜을 받아 PPTX 파일을 생성한다.",
            "input_schema": {
                "type": "object",
                "properties": {
                    "slide_plan": {
                        "type": "array",
                        "description": "슬라이드 플랜 배열",
                        "items": {"type": "object"},
                    },
                    "output_path": {"type": "string", "description": "출력 파일 경로 (.pptx)"},
                },
                "required": ["slide_plan", "output_path"],
            },
        },
    ]

    def _call_tool(self, name: str, inputs: dict) -> Any:
        if name == "parse_input_file":
            return self.analyst.parse(inputs["file_path"])
        elif name == "plan_slides":
            return self.architect.plan(
                parsed_content=inputs["parsed_content"],
                instructions=inputs.get("instructions", ""),
                title=inputs.get("title", ""),
            )
        elif name == "build_presentation":
            return self.builder.build(
                slide_plan=inputs["slide_plan"],
                output_path=inputs["output_path"],
            )
        else:
            raise ValueError(f"알 수 없는 도구: {name}")

    def run(
        self,
        input_file: str,
        output_path: str,
        instructions: str = "",
        title: str = "",
    ) -> str:
        """
        메인 진입점.
        Returns: 생성된 파일 경로 (str)
        """
        system = (
            "당신은 PPT 생성 파이프라인을 지휘하는 오케스트레이터입니다.\n"
            "다음 순서로 도구를 호출해 PPT를 생성하세요:\n"
            "1. parse_input_file 로 입력 파일 파싱\n"
            "2. plan_slides 로 슬라이드 플랜 수립\n"
            "3. build_presentation 으로 PPTX 생성\n"
            "각 단계의 결과를 다음 단계에 반드시 전달하세요. "
            "슬라이드는 템플릿 디자인을 1픽셀도 변경하면 안 됩니다."
        )

        user_msg = (
            f"입력 파일: {input_file}\n"
            f"출력 경로: {output_path}\n"
            f"제목: {title or '(파일에서 추출)'}\n"
            f"추가 지시사항: {instructions or '없음'}\n\n"
            "위 정보로 PPT를 생성해주세요."
        )

        messages: list[dict] = [{"role": "user", "content": user_msg}]

        # agentic loop
        result_path = None
        for _ in range(10):  # 최대 10턴
            response = self.client.messages.create(
                model=MODEL,
                max_tokens=4096,
                system=system,
                tools=self._TOOLS,
                messages=messages,
            )

            # 어시스턴트 응답 추가
            messages.append({"role": "assistant", "content": response.content})

            if response.stop_reason == "end_turn":
                # 텍스트에서 결과 경로 추출
                for block in response.content:
                    if hasattr(block, "text"):
                        result_path = output_path
                break

            if response.stop_reason != "tool_use":
                break

            # 도구 호출 처리
            tool_results = []
            for block in response.content:
                if block.type != "tool_use":
                    continue
                try:
                    tool_output = self._call_tool(block.name, block.input)
                    tool_results.append({
                        "type": "tool_result",
                        "tool_use_id": block.id,
                        "content": json.dumps(tool_output, ensure_ascii=False, default=str),
                    })
                    if block.name == "build_presentation":
                        result_path = tool_output.get("output_path", output_path)
                except Exception as e:
                    tool_results.append({
                        "type": "tool_result",
                        "tool_use_id": block.id,
                        "content": f"오류: {e}",
                        "is_error": True,
                    })

            messages.append({"role": "user", "content": tool_results})

        return result_path or output_path
