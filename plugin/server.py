"""
PPT Generator MCP Server
Claude Code에서 /ppt-generator 로 접근하는 MCP 서버.

도구:
  generate_presentation  - 메인 생성 도구
  list_slide_layouts     - 사용 가능한 레이아웃 조회
  analyze_input_file     - 입력 파일 구조 미리보기
"""

from __future__ import annotations
import json
import os
import sys
from pathlib import Path

# 패키지 루트를 sys.path에 추가
ROOT = Path(__file__).parent
sys.path.insert(0, str(ROOT))

from mcp.server.fastmcp import FastMCP

mcp = FastMCP(
    "ppt-generator",
    instructions=(
        "Excel/Word/PDF 파일을 받아 회사 템플릿 디자인으로 PPT를 자동 생성합니다. "
        "템플릿의 색상·폰트·레이아웃·로고를 엄격히 유지합니다."
    ),
)


# ─────────────────────────────────────────────────────────
# 도구 1: 메인 생성
# ─────────────────────────────────────────────────────────

@mcp.tool()
def generate_presentation(
    input_file: str,
    output_path: str,
    title: str = "",
    instructions: str = "",
) -> str:
    """
    Excel/Word/PDF 입력 파일을 분석해 회사 템플릿 디자인의 PPTX를 생성합니다.

    Args:
        input_file:   입력 파일 경로 (xlsx / docx / pdf)
        output_path:  출력 파일 경로 (.pptx)
        title:        프레젠테이션 제목 (선택)
        instructions: 추가 지시사항 (선택, 예: "세로 방향으로", "표지에 날짜 포함")

    Returns:
        생성된 파일 경로
    """
    from agents.orchestrator import Orchestrator

    if not Path(input_file).exists():
        return f"오류: 입력 파일을 찾을 수 없습니다 → {input_file}"

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return "오류: ANTHROPIC_API_KEY 환경변수가 설정되지 않았습니다."

    try:
        orchestrator = Orchestrator(api_key=api_key)
        result_path = orchestrator.run(
            input_file=input_file,
            output_path=output_path,
            title=title,
            instructions=instructions,
        )
        return f"완료: {result_path}"
    except Exception as e:
        return f"오류 발생: {type(e).__name__}: {e}"


# ─────────────────────────────────────────────────────────
# 도구 2: 레이아웃 목록 조회
# ─────────────────────────────────────────────────────────

@mcp.tool()
def list_slide_layouts() -> str:
    """
    템플릿에서 사용 가능한 슬라이드 레이아웃과 유형별 대표 슬라이드를 조회합니다.

    Returns:
        레이아웃 목록 및 유형별 대표 슬라이드 인덱스 (JSON)
    """
    from core.template_analyzer import get_specs

    try:
        specs = get_specs()
        result = {
            "slide_count": specs["slide_count"],
            "type_representatives": specs["type_representatives"],
            "layouts": specs["layouts"],
        }
        return json.dumps(result, ensure_ascii=False, indent=2)
    except Exception as e:
        return f"오류: {e}"


# ─────────────────────────────────────────────────────────
# 도구 3: 입력 파일 구조 미리보기
# ─────────────────────────────────────────────────────────

@mcp.tool()
def analyze_input_file(file_path: str) -> str:
    """
    입력 파일(Excel/Word/PDF)의 구조를 미리 파악합니다.
    generate_presentation 전에 호출해 내용을 확인할 수 있습니다.

    Args:
        file_path: 분석할 파일 경로

    Returns:
        파일 구조 요약 (JSON)
    """
    from core.parsers import parse_file

    if not Path(file_path).exists():
        return f"오류: 파일을 찾을 수 없습니다 → {file_path}"

    try:
        parsed = parse_file(file_path)
        # 미리보기용 요약 (전체 데이터는 너무 클 수 있음)
        summary: dict = {"file_type": parsed.get("file_type"), "file_path": file_path}

        if parsed.get("file_type") == "excel":
            summary["sheet_count"] = parsed.get("sheet_count")
            summary["sheets"] = [
                {
                    "name": s["sheet_name"],
                    "rows": s["row_count"],
                    "cols": s["col_count"],
                    "header": s["header"][:5],   # 첫 5열만
                    "sample": s["rows"][:3],       # 3행 샘플
                }
                for s in parsed.get("sheets", [])
            ]
        elif parsed.get("file_type") == "word":
            summary["section_count"] = len(parsed.get("sections", []))
            summary["table_count"] = len(parsed.get("tables", []))
            summary["sections"] = [
                {"heading": s["heading"], "body_lines": len(s["body"])}
                for s in parsed.get("sections", [])[:10]
            ]
        elif parsed.get("file_type") == "pdf":
            summary["page_count"] = parsed.get("page_count")
            summary["table_count"] = len(parsed.get("tables", []))
            summary["pages"] = [
                {"heading": s["heading"], "lines": len(s["body"])}
                for s in parsed.get("sections", [])[:10]
            ]

        return json.dumps(summary, ensure_ascii=False, indent=2, default=str)
    except Exception as e:
        return f"오류: {type(e).__name__}: {e}"


# ─────────────────────────────────────────────────────────
# 진입점
# ─────────────────────────────────────────────────────────

if __name__ == "__main__":
    mcp.run()
