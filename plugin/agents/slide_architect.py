"""
슬라이드 아키텍트 에이전트.

Claude API를 사용해 파싱된 콘텐츠를 분석하고,
어떤 슬라이드를 어떤 순서로, 어떤 레이아웃으로 배치할지 결정한다.

출력: slide_plan (list[dict])
  각 항목: {"type": str, "content": dict}
  type: cover / content / table / image / chart / closing
  content:
    - title, body, subtitle  (일반 슬라이드)
    - title, rows            (table 슬라이드)
"""

from __future__ import annotations
import json
import re
from typing import Any

import anthropic

MODEL = "claude-sonnet-4-6"

SLIDE_TYPES_DESC = """
사용 가능한 슬라이드 유형:
- cover   : 표지 (제목 + 부제목). 발표 맨 앞.
- content : 일반 텍스트 슬라이드 (제목 + 본문 bullet)
- table   : 표 슬라이드 (제목 + 데이터 행렬)
- image   : 이미지/다이어그램 위주 슬라이드 (텍스트 최소화)
- chart   : 차트/그래프 슬라이드
- closing : 마지막 슬라이드 (감사합니다 / Q&A 등)
"""

SYSTEM_PROMPT = f"""당신은 프레젠테이션 슬라이드 설계 전문가입니다.
입력된 데이터를 분석해 논리적이고 효과적인 슬라이드 플랜을 JSON으로 반환합니다.

{SLIDE_TYPES_DESC}

규칙:
1. 첫 슬라이드는 반드시 cover, 마지막 슬라이드는 closing.
2. 표 형태 데이터는 table 슬라이드로 표현.
3. body 텍스트는 글머리 기호 줄(\n으로 구분)로 작성.
4. 한 슬라이드 body는 최대 6줄.
5. rows는 2차원 배열: [["헤더1","헤더2",...], ["값1","값2",...], ...]
6. JSON만 반환하고 다른 텍스트는 없어야 한다.

출력 형식 (JSON 배열):
[
  {{"type": "cover", "content": {{"title": "...", "subtitle": "..."}}}},
  {{"type": "content", "content": {{"title": "...", "body": "• 항목1\n• 항목2"}}}},
  {{"type": "table", "content": {{"title": "...", "rows": [["col1","col2"],["val1","val2"]]}}}},
  {{"type": "closing", "content": {{"title": "감사합니다", "subtitle": "Q&A"}}}}
]
"""


class SlideArchitect:
    def __init__(self, client: anthropic.Anthropic):
        self.client = client

    def plan(
        self,
        parsed_content: dict[str, Any],
        instructions: str = "",
        title: str = "",
    ) -> dict[str, Any]:
        user_msg = (
            f"프레젠테이션 제목: {title or '(데이터에서 추출)'}\n"
            f"추가 지시사항: {instructions or '없음'}\n\n"
            f"파싱된 데이터:\n{json.dumps(parsed_content, ensure_ascii=False, indent=2, default=str)}"
        )

        response = self.client.messages.create(
            model=MODEL,
            max_tokens=8192,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_msg}],
        )

        raw = response.content[0].text.strip()

        # JSON 추출 (```json ... ``` 블록 또는 순수 배열)
        json_match = re.search(r"```(?:json)?\s*([\s\S]+?)```", raw)
        if json_match:
            raw = json_match.group(1).strip()

        # 배열 시작점 찾기
        start = raw.find("[")
        if start != -1:
            raw = raw[start:]

        slide_plan: list[dict] = json.loads(raw)

        return {
            "slide_plan": slide_plan,
            "slide_count": len(slide_plan),
        }
