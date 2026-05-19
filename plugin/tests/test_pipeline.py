"""
파이프라인 통합 테스트.
ANTHROPIC_API_KEY 없이 빌더까지만 테스트 (오케스트레이터 제외).
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from core.parsers import parse_file
from core.builder import PPTBuilder


def test_excel_parser():
    sample = Path(__file__).parent / "sample_data.xlsx"
    parsed = parse_file(str(sample))
    assert parsed["file_type"] == "excel"
    assert parsed["sheet_count"] == 3
    print(f"[PASS] Excel 파서: {parsed['sheet_count']}개 시트")
    for sheet in parsed["sheets"]:
        print(f"       {sheet['sheet_name']}: {sheet['row_count']}행 x {sheet['col_count']}열")
    return parsed


def test_ppt_builder(slide_plan: list[dict]):
    out_path = Path(__file__).parent / "output_test.pptx"
    builder = PPTBuilder()
    result = builder.build(slide_plan, str(out_path))
    assert result.exists(), f"파일이 생성되지 않았습니다: {result}"
    size = result.stat().st_size
    print(f"[PASS] PPT 빌더: {result} ({size:,} bytes)")
    return result


def make_dummy_plan(parsed: dict) -> list[dict]:
    sheets = parsed["sheets"]

    plan = [
        {"type": "cover", "content": {"title": "ABC 테크놀로지", "subtitle": "2024 연간 보고서"}},
    ]

    for sheet in sheets:
        if sheet["row_count"] > 0:
            plan.append({
                "type": "table",
                "content": {
                    "title": sheet["sheet_name"],
                    "rows": sheet["all_rows"][:8],  # 최대 8행
                },
            })
        plan.append({
            "type": "content",
            "content": {
                "title": sheet["sheet_name"] + " 요약",
                "body": "\n".join(
                    f"• {r[0]}: {r[1]}" for r in sheet["rows"][:5] if r
                ),
            },
        })

    plan.append({"type": "closing", "content": {"title": "감사합니다", "subtitle": "Q & A"}})
    return plan


if __name__ == "__main__":
    # 1. 샘플 생성
    import subprocess, sys as _sys
    subprocess.run([_sys.executable, str(Path(__file__).parent / "create_sample.py")])

    # 2. 파서 테스트
    parsed = test_excel_parser()

    # 3. 빌더 테스트
    plan = make_dummy_plan(parsed)
    print(f"\n슬라이드 플랜: {len(plan)}장")
    for i, s in enumerate(plan, 1):
        print(f"  {i}. {s['type']:10} | {s['content'].get('title','')}")

    result = test_ppt_builder(plan)
    print(f"\n모든 테스트 통과. 출력: {result}")
