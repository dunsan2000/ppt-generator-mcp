"""
PPTX 슬라이드를 이미지로 변환하고 유형별로 분류하는 스크립트.

분류 기준:
- cover   : 첫 슬라이드 or 제목만 있는 슬라이드
- chart   : 차트/그래프 포함
- table   : 표 포함
- image   : 이미지/도형 위주 (텍스트 적음)
- closing : 마지막 슬라이드 or "감사합니다/Q&A/끝" 키워드
- content : 그 외 일반 텍스트 슬라이드
"""

import os
import shutil
import sys
import win32com.client
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE_TYPE


PPTX_PATH = r"C:\study\pptx\기본1.pptx"
OUTPUT_BASE = r"C:\study\pptx\slides"

CATEGORIES = ["cover", "chart", "table", "image", "closing", "content"]

CLOSING_KEYWORDS = [
    "감사합니다", "thank you", "q&a", "질문", "끝", "마치며",
    "the end", "fin", "questions", "contact"
]


def export_slides_via_powerpoint(pptx_path: str, output_dir: str) -> list[str]:
    """PowerPoint COM으로 각 슬라이드를 PNG로 내보낸다."""
    os.makedirs(output_dir, exist_ok=True)

    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    ppt_app.Visible = True  # 백그라운드 실행 시 일부 기능 제한 방지

    abs_path = os.path.abspath(pptx_path)
    presentation = ppt_app.Presentations.Open(abs_path, ReadOnly=True, WithWindow=False)

    exported = []
    try:
        for i, slide in enumerate(presentation.Slides, start=1):
            img_path = os.path.join(output_dir, f"slide_{i:03d}.png")
            slide.Export(img_path, "PNG", 1920, 1080)
            exported.append(img_path)
            print(f"  내보냄: slide_{i:03d}.png")
    finally:
        presentation.Close()
        ppt_app.Quit()

    return exported


def get_slide_text(slide) -> str:
    """슬라이드의 모든 텍스트를 소문자로 합쳐 반환."""
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                texts.append(para.text.strip())
    return " ".join(texts).lower()


def has_chart(slide) -> bool:
    for shape in slide.shapes:
        # shape_type 13 = CHART (MSO_SHAPE_TYPE.CHART)
        if shape.shape_type == 3:
            return True
        try:
            _ = shape.chart
            return True
        except (ValueError, AttributeError):
            pass
    return False


def has_table(slide) -> bool:
    for shape in slide.shapes:
        if shape.has_table:
            return True
    return False


def has_significant_images(slide) -> bool:
    """이미지/그림 도형이 2개 이상이거나 텍스트가 적으면 image 슬라이드로 판단."""
    img_count = 0
    for shape in slide.shapes:
        if shape.shape_type in (
            MSO_SHAPE_TYPE.PICTURE,
            MSO_SHAPE_TYPE.LINKED_PICTURE,
            MSO_SHAPE_TYPE.MEDIA,
        ):
            img_count += 1
    text = get_slide_text(slide)
    word_count = len(text.split())
    return img_count >= 2 or (img_count >= 1 and word_count < 20)


def classify_slide(slide, idx: int, total: int) -> str:
    """슬라이드 유형을 반환한다."""
    text = get_slide_text(slide)

    # 마지막 슬라이드 또는 closing 키워드
    if idx == total or any(kw in text for kw in CLOSING_KEYWORDS):
        return "closing"

    # 첫 슬라이드 (표지)
    if idx == 1:
        return "cover"

    # 차트
    if has_chart(slide):
        return "chart"

    # 표
    if has_table(slide):
        return "table"

    # 이미지 위주
    if has_significant_images(slide):
        return "image"

    # 텍스트가 거의 없으면 cover 비슷하게 처리
    word_count = len(text.split())
    if word_count < 5 and idx not in (1, total):
        return "image"

    return "content"


def classify_all_slides(pptx_path: str) -> dict[int, str]:
    """각 슬라이드 번호 → 분류 결과 딕셔너리를 반환."""
    prs = Presentation(pptx_path)
    total = len(prs.slides)
    result = {}
    for i, slide in enumerate(prs.slides, start=1):
        category = classify_slide(slide, i, total)
        result[i] = category
        print(f"  슬라이드 {i:3d}/{total} → {category}")
    return result


def organize_images(exported_paths: list[str], classification: dict[int, str], base: str):
    """이미지를 분류 폴더로 복사."""
    for category in CATEGORIES:
        os.makedirs(os.path.join(base, category), exist_ok=True)

    for i, img_path in enumerate(exported_paths, start=1):
        category = classification.get(i, "content")
        dest_dir = os.path.join(base, category)
        dest_path = os.path.join(dest_dir, os.path.basename(img_path))
        shutil.copy2(img_path, dest_path)
        print(f"  slide_{i:03d}.png  →  {category}/")


def main():
    raw_dir = os.path.join(OUTPUT_BASE, "_raw")

    if not os.path.isdir(raw_dir) or not any(
        f.endswith(".png") for f in os.listdir(raw_dir)
    ):
        print("=== STEP 1: 슬라이드 이미지 내보내기 ===")
        exported = export_slides_via_powerpoint(PPTX_PATH, raw_dir)
        print(f"  총 {len(exported)}장 내보냄\n")
    else:
        exported = sorted(
            os.path.join(raw_dir, f)
            for f in os.listdir(raw_dir)
            if f.endswith(".png")
        )
        print(f"=== STEP 1: 기존 이미지 재사용 ({len(exported)}장) ===\n")

    print("=== STEP 2: 슬라이드 유형 분류 ===")
    classification = classify_all_slides(PPTX_PATH)
    print()

    print("=== STEP 3: 분류 폴더로 정리 ===")
    organize_images(exported, classification, OUTPUT_BASE)
    print()

    print("=== 완료 ===")
    print(f"결과 위치: {OUTPUT_BASE}")
    summary: dict[str, int] = {}
    for cat in classification.values():
        summary[cat] = summary.get(cat, 0) + 1
    for cat, count in sorted(summary.items()):
        print(f"  {cat:<10}: {count}장")


if __name__ == "__main__":
    main()
