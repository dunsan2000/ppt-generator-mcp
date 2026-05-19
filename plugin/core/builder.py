"""
PPT 빌더: 템플릿의 슬라이드 레이아웃을 사용해 새 슬라이드를 추가한다.
마스터 슬라이드(로고·배경·색상·폰트)는 레이아웃 상속으로 자동 보존된다.
"""

from __future__ import annotations
import copy
import os
import zipfile
import shutil
import re
from io import BytesIO
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

TEMPLATE_PATH = Path(__file__).parent.parent.parent / "기본1.pptx"

# 슬라이드 유형 → 레이아웃 이름 우선순위 (template_analyzer 로 확인한 값)
TYPE_LAYOUT_PRIORITY: dict[str, list[str]] = {
    "cover":   ["TITLE", "Title Slide", "표지"],
    "content": ["TITLE_AND_BODY", "Title and Content", "제목 및 내용"],
    "table":   ["TITLE_AND_BODY", "Title and Content", "제목 및 내용"],
    "image":   ["TITLE_ONLY", "Title Only", "제목만"],
    "chart":   ["TITLE_AND_BODY", "Title and Content"],
    "closing": ["SECTION_HEADER", "TITLE", "Title Slide"],
}

# 슬라이드 유형 → 템플릿 내 대표 슬라이드 인덱스 (fallback)
TYPE_SLIDE_INDEX: dict[str, int] = {
    "cover":   0,
    "table":   1,
    "content": 2,
    "image":   25,
    "closing": 39,
    "chart":   2,
}

NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


# ───────────────────────────────────────────
# 레이아웃 선택
# ───────────────────────────────────────────

def _pick_layout(prs: Presentation, slide_type: str):
    """슬라이드 유형에 맞는 레이아웃을 반환한다."""
    names = TYPE_LAYOUT_PRIORITY.get(slide_type, ["TITLE_AND_BODY"])
    for target_name in names:
        for layout in prs.slide_layouts:
            if layout.name.upper() == target_name.upper() or target_name.upper() in layout.name.upper():
                return layout
    # fallback: 첫 번째 레이아웃
    return prs.slide_layouts[0]


# ───────────────────────────────────────────
# XML 레벨 슬라이드 복제 (이미지/차트 없는 슬라이드용)
# ───────────────────────────────────────────

def _clone_slide_xml_only(prs: Presentation, src_idx: int):
    """
    src_idx 슬라이드를 복제한다.
    외부 관계(이미지, 차트)는 제외하고 도형 XML만 복사.
    """
    src_slide = prs.slides[src_idx]
    layout = src_slide.slide_layout
    new_slide = prs.slides.add_slide(layout)

    sp_tree_new = new_slide.shapes._spTree
    sp_tree_src = src_slide.shapes._spTree

    # 기존 자동 생성 요소 제거
    for child in list(sp_tree_new):
        sp_tree_new.remove(child)

    # src의 모든 자식 복사
    for child in sp_tree_src:
        sp_tree_new.append(copy.deepcopy(child))

    return new_slide


# ───────────────────────────────────────────
# 텍스트 교체 (서식 보존)
# ───────────────────────────────────────────

def _set_para_text(para_elem, new_text: str):
    """단락 XML에서 첫 번째 run의 텍스트를 교체하고 나머지 run을 삭제한다."""
    runs = para_elem.findall(f"{{{NS}}}r")
    if not runs:
        # run이 없으면 새로 만들기
        r = etree.SubElement(para_elem, f"{{{NS}}}r")
        t = etree.SubElement(r, f"{{{NS}}}t")
        t.text = new_text
        return

    # 첫 run에 텍스트 설정
    t_elem = runs[0].find(f"{{{NS}}}t")
    if t_elem is None:
        t_elem = etree.SubElement(runs[0], f"{{{NS}}}t")
    t_elem.text = new_text

    # 나머지 run 제거
    for r in runs[1:]:
        para_elem.remove(r)


def _set_text_preserve_format(text_frame, new_text: str) -> None:
    """기존 텍스트 프레임의 폰트·색상을 유지하면서 텍스트만 교체."""
    if not text_frame.paragraphs:
        return

    txBody = text_frame._txBody
    first_para_elem = text_frame.paragraphs[0]._p

    # 기존 단락 요소들 저장 후 제거
    old_paras = txBody.findall(f"{{{NS}}}p")
    for p in old_paras:
        txBody.remove(p)

    lines = new_text.split("\n") if new_text else [""]

    for line in lines:
        new_p = copy.deepcopy(first_para_elem)
        _set_para_text(new_p, line)
        txBody.append(new_p)


def _fill_placeholders(slide, content: dict[str, str]) -> None:
    """
    placeholder idx 매핑:
      0 → title
      1 → body / content
      2 → subtitle
    """
    mapping = {
        0: content.get("title", ""),
        1: content.get("body", ""),
        2: content.get("subtitle", ""),
    }
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        ph = shape.placeholder_format
        if ph is None:
            continue
        text = mapping.get(ph.idx)
        if text is not None and text:
            try:
                _set_text_preserve_format(shape.text_frame, text)
            except Exception:
                try:
                    shape.text_frame.text = text
                except Exception:
                    pass


# ───────────────────────────────────────────
# 테이블 채우기
# ───────────────────────────────────────────

def _fill_table(slide, rows: list[list[str]]) -> None:
    """슬라이드의 첫 번째 테이블에 데이터를 채운다."""
    for shape in slide.shapes:
        if not shape.has_table:
            continue
        tbl = shape.table
        for r_idx, row_data in enumerate(rows):
            if r_idx >= len(tbl.rows):
                break
            for c_idx, cell_text in enumerate(row_data):
                if c_idx >= len(tbl.columns):
                    break
                cell = tbl.cell(r_idx, c_idx)
                try:
                    _set_text_preserve_format(cell.text_frame, str(cell_text))
                except Exception:
                    try:
                        cell.text = str(cell_text)
                    except Exception:
                        pass
        return  # 첫 번째 테이블만


def _add_table_to_slide(prs: Presentation, slide, rows: list[list[str]]) -> None:
    """슬라이드에 테이블이 없으면 새로 추가한다."""
    if not rows:
        return

    # 기존 테이블 있으면 채우고 끝
    for shape in slide.shapes:
        if shape.has_table:
            _fill_table(slide, rows)
            return

    # 새 테이블 추가
    num_rows = min(len(rows), 20)
    num_cols = max(len(r) for r in rows[:num_rows]) if rows else 1

    # 슬라이드 내 title placeholder 아래에 배치
    title_bottom = Inches(1.8)
    for shape in slide.shapes:
        ph = shape.placeholder_format
        if ph and ph.idx == 0:
            title_bottom = shape.top + shape.height + Inches(0.2)
            break

    left = Inches(0.5)
    top = title_bottom
    width = prs.slide_width - Inches(1.0)
    height = min(prs.slide_height - top - Inches(0.5), Inches(4.5))

    from pptx.util import Inches as _I
    table_shape = slide.shapes.add_table(num_rows, num_cols, left, top, width, height)
    tbl = table_shape.table

    for r_idx, row_data in enumerate(rows[:num_rows]):
        for c_idx, cell_text in enumerate(row_data[:num_cols]):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = str(cell_text) if cell_text else ""


# ───────────────────────────────────────────
# 공개 API
# ───────────────────────────────────────────

class PPTBuilder:
    def __init__(self, template_path: Path = TEMPLATE_PATH):
        self.template_path = template_path

    def _make_prs(self) -> Presentation:
        return Presentation(str(self.template_path))

    def build(self, slide_plan: list[dict], output_path: str | Path) -> Path:
        """
        slide_plan: [{"type": str, "content": dict}, ...]
        출력 경로에 저장하고 Path를 반환한다.
        """
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        prs = self._make_prs()
        template_count = len(prs.slides)

        for item in slide_plan:
            stype = item.get("type", "content")
            content = item.get("content", {})
            self._add_slide(prs, stype, content)

        # 앞쪽 원본 템플릿 슬라이드 제거
        self._remove_original_slides(prs, template_count)

        prs.save(str(output_path))
        return output_path

    def _add_slide(self, prs: Presentation, slide_type: str, content: dict) -> None:
        src_idx = TYPE_SLIDE_INDEX.get(slide_type, TYPE_SLIDE_INDEX["content"])

        # table 슬라이드: XML 복제 후 테이블 채우기
        if slide_type == "table":
            try:
                new_slide = _clone_slide_xml_only(prs, src_idx)
                _fill_placeholders(new_slide, content)
                if "rows" in content and content["rows"]:
                    _add_table_to_slide(prs, new_slide, content["rows"])
                return
            except Exception:
                pass  # fallback below

        # 기타: XML 복제 시도 → 실패 시 레이아웃 기반
        try:
            new_slide = _clone_slide_xml_only(prs, src_idx)
            _fill_placeholders(new_slide, content)
        except Exception:
            layout = _pick_layout(prs, slide_type)
            new_slide = prs.slides.add_slide(layout)
            _fill_placeholders(new_slide, content)

    def _remove_original_slides(self, prs: Presentation, count: int) -> None:
        """앞쪽 count개의 원본 슬라이드를 XML에서 제거한다."""
        sldIdLst = prs.slides._sldIdLst
        ids_to_remove = [elem.get("id") for elem in sldIdLst][:count]
        id_map = {elem.get("id"): elem for elem in sldIdLst}
        for sid in ids_to_remove:
            elem = id_map.get(sid)
            if elem is not None:
                sldIdLst.remove(elem)
