"""
템플릿(기본1.pptx)을 분석해 슬라이드 유형별 대표 인덱스와
정확한 디자인 스펙을 추출한다. 결과는 cache/template_specs.json에 저장.
"""

from __future__ import annotations
import json
import os
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt

TEMPLATE_PATH = Path(__file__).parent.parent.parent / "기본1.pptx"
CACHE_PATH = Path(__file__).parent.parent / "cache" / "template_specs.json"

CLOSING_KW = ["감사합니다", "thank you", "q&a", "질문", "끝", "마치며", "the end"]


@dataclass
class PlaceholderSpec:
    idx: int
    name: str
    ph_type: str
    left: int
    top: int
    width: int
    height: int
    font_name: str | None = None
    font_size: float | None = None
    font_bold: bool | None = None
    font_color: str | None = None   # hex
    alignment: str | None = None


@dataclass
class SlideSpec:
    slide_index: int        # 0-based index in template
    slide_type: str         # cover / content / table / image / chart / closing
    layout_name: str
    width: int
    height: int
    placeholders: list[PlaceholderSpec] = field(default_factory=list)
    has_chart: bool = False
    has_table: bool = False
    has_images: bool = False
    background_color: str | None = None


def _rgb_to_hex(rgb: RGBColor | None) -> str | None:
    if rgb is None:
        return None
    try:
        return f"#{rgb.r:02X}{rgb.g:02X}{rgb.b:02X}"
    except Exception:
        return None


def _safe_font_attr(run_or_para, attr: str, default=None):
    try:
        return getattr(run_or_para.font, attr)
    except Exception:
        return default


def _extract_placeholder_spec(ph) -> PlaceholderSpec:
    font_name = font_size = font_bold = font_color = alignment = None
    try:
        tf = ph.text_frame
        if tf.paragraphs:
            para = tf.paragraphs[0]
            alignment = str(para.alignment) if para.alignment else None
            runs = para.runs
            if runs:
                r = runs[0]
                font_name = _safe_font_attr(r, "name")
                raw_size = _safe_font_attr(r, "size")
                font_size = float(Pt(1).pt * raw_size.pt) if raw_size else None
                font_bold = _safe_font_attr(r, "bold")
                font_color = _rgb_to_hex(_safe_font_attr(r, "color").rgb
                                         if _safe_font_attr(r, "color") and
                                         _safe_font_attr(r, "color").type else None)
    except Exception:
        pass

    try:
        ph_type = str(ph.placeholder_format.type)
    except Exception:
        ph_type = "UNKNOWN"

    return PlaceholderSpec(
        idx=ph.placeholder_format.idx if ph.placeholder_format else -1,
        name=ph.name,
        ph_type=ph_type,
        left=int(ph.left or 0),
        top=int(ph.top or 0),
        width=int(ph.width or 0),
        height=int(ph.height or 0),
        font_name=font_name,
        font_size=font_size,
        font_bold=font_bold,
        font_color=font_color,
        alignment=alignment,
    )


def _classify_slide(slide, idx: int, total: int) -> str:
    text = " ".join(
        p.text.strip().lower()
        for sh in slide.shapes
        if sh.has_text_frame
        for p in sh.text_frame.paragraphs
    )

    if idx == 0:
        return "cover"
    if idx == total - 1 or any(kw in text for kw in CLOSING_KW):
        return "closing"

    has_chart = any(
        True
        for sh in slide.shapes
        for _ in [None]
        if _shape_has_chart(sh)
    )
    has_table = any(sh.has_table for sh in slide.shapes)
    img_count = sum(
        1 for sh in slide.shapes
        if sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE,
                              MSO_SHAPE_TYPE.MEDIA)
    )

    if has_chart:
        return "chart"
    if has_table:
        return "table"
    if img_count >= 2 or (img_count >= 1 and len(text.split()) < 20):
        return "image"
    return "content"


def _shape_has_chart(shape) -> bool:
    if shape.shape_type == 3:
        return True
    try:
        return shape.chart is not None
    except Exception:
        return False


def analyze(template_path: Path = TEMPLATE_PATH) -> dict[str, Any]:
    prs = Presentation(str(template_path))
    total = len(prs.slides)
    w = prs.slide_width
    h = prs.slide_height

    # 슬라이드 유형별 첫 번째 대표 인덱스 (픽셀 복제에 사용)
    type_representatives: dict[str, int] = {}
    slides_meta: list[dict] = []

    for i, slide in enumerate(prs.slides):
        stype = _classify_slide(slide, i, total)

        has_chart = any(_shape_has_chart(sh) for sh in slide.shapes)
        has_table = any(sh.has_table for sh in slide.shapes)
        img_count = sum(
            1 for sh in slide.shapes
            if sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE,
                                  MSO_SHAPE_TYPE.MEDIA)
        )

        # 배경색
        bg_color = None
        try:
            bg = slide.background.fill
            if bg.fore_color and bg.fore_color.type:
                bg_color = _rgb_to_hex(bg.fore_color.rgb)
        except Exception:
            pass

        phs = []
        for sh in slide.shapes:
            if sh.has_text_frame and sh.shape_type != MSO_SHAPE_TYPE.GROUP:
                try:
                    if sh.placeholder_format is not None:
                        phs.append(asdict(_extract_placeholder_spec(sh)))
                except Exception:
                    pass

        layout_name = "Unknown"
        try:
            layout_name = slide.slide_layout.name
        except Exception:
            pass

        spec: dict[str, Any] = {
            "slide_index": i,
            "slide_type": stype,
            "layout_name": layout_name,
            "width": int(w),
            "height": int(h),
            "has_chart": has_chart,
            "has_table": has_table,
            "has_images": img_count > 0,
            "image_count": img_count,
            "background_color": bg_color,
            "placeholders": phs,
        }
        slides_meta.append(spec)

        if stype not in type_representatives:
            type_representatives[stype] = i

    # 레이아웃 목록
    layouts = []
    for i, layout in enumerate(prs.slide_layouts):
        layouts.append({"index": i, "name": layout.name})

    result = {
        "template_path": str(template_path),
        "slide_count": total,
        "slide_width": int(w),
        "slide_height": int(h),
        "type_representatives": type_representatives,
        "layouts": layouts,
        "slides": slides_meta,
    }
    return result


def save_cache(data: dict, cache_path: Path = CACHE_PATH) -> None:
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def load_cache(cache_path: Path = CACHE_PATH) -> dict | None:
    if not cache_path.exists():
        return None
    return json.loads(cache_path.read_text(encoding="utf-8"))


def get_specs(force: bool = False) -> dict:
    """캐시가 있으면 로드, 없으면 분석 후 캐시 저장."""
    cached = load_cache()
    if cached and not force:
        return cached
    data = analyze()
    save_cache(data)
    return data


if __name__ == "__main__":
    specs = analyze()
    save_cache(specs)
    print(f"분석 완료: {specs['slide_count']}장")
    print("유형별 대표 슬라이드:", specs["type_representatives"])
    print("레이아웃 목록:")
    for l in specs["layouts"]:
        print(f"  [{l['index']}] {l['name']}")
