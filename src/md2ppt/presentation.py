from __future__ import annotations

import io
import re
from dataclasses import dataclass
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

from .errors import RenderError
from .models import Block, SlideSpec


TITLE_COLOR = RGBColor(20, 24, 34)
BODY_COLOR = RGBColor(48, 54, 68)
ACCENT_COLOR = RGBColor(0, 91, 187)
MUTED_COLOR = RGBColor(110, 118, 140)
SLIDE_BORDER_COLOR = RGBColor(224, 228, 235)
FEATURED_BANNER_COLOR = RGBColor(230, 66, 59)
FEATURED_PANEL_FILL = RGBColor(250, 250, 252)
FEATURED_CARD_FILL = RGBColor(255, 247, 247)
FEATURED_CARD_BORDER = RGBColor(236, 206, 206)
TITLE_FONT_NAME = "Aptos"
BODY_FONT_NAME = "Aptos"
TABLE_HEADER_FILL = RGBColor(233, 238, 246)
CARD_FILL = RGBColor(247, 249, 252)
CARD_BORDER = RGBColor(217, 224, 235)
CONTENT_BG_COLOR = RGBColor(255, 255, 255)
COVER_BG_COLOR = RGBColor(255, 255, 255)
DIVIDER_BG_COLOR = RGBColor(248, 250, 252)
TEXT_ON_DARK = RGBColor(255, 255, 255)
GRID_COLUMNS = 12
GRID_GUTTER = Inches(0.12)
PAGE_MARGIN_X = Inches(0.65)
PAGE_MARGIN_TOP = Inches(0.45)
PAGE_MARGIN_BOTTOM = Inches(0.45)
CONTENT_TITLE_HEIGHT = Inches(0.75)
CONTENT_BODY_TOP = Inches(1.35)
CONTENT_BODY_GAP = Inches(0.18)
CONTENT_BODY_HEIGHT = Inches(5.65)
CURRENT_THEME_NAME = "app"


THEME_PRESETS = {
    "app": {
        "title_color": RGBColor(20, 24, 34),
        "body_color": RGBColor(48, 54, 68),
        "accent_color": RGBColor(0, 91, 187),
        "muted_color": RGBColor(110, 118, 140),
        "title_font_name": "Aptos",
        "body_font_name": "Aptos",
        "table_header_fill": RGBColor(233, 238, 246),
        "card_fill": RGBColor(247, 249, 252),
        "card_border": RGBColor(217, 224, 235),
        "content_bg_color": RGBColor(255, 255, 255),
        "cover_bg_color": RGBColor(255, 255, 255),
        "divider_bg_color": RGBColor(248, 250, 252),
        "text_on_dark": RGBColor(20, 24, 34),
        "grid_columns": 12,
        "grid_gutter": Inches(0.12),
        "page_margin_x": Inches(0.65),
        "page_margin_top": Inches(0.45),
        "page_margin_bottom": Inches(0.45),
        "content_title_height": Inches(0.75),
        "content_body_gap": Inches(0.18),
    },
    "custom": {
        "title_color": RGBColor(0x1A, 0x1A, 0x2E),
        "body_color": RGBColor(0x44, 0x44, 0x55),
        "accent_color": RGBColor(0xE6, 0x42, 0x3B),
        "muted_color": RGBColor(0x8A, 0x8A, 0x9A),
        "title_font_name": "Calibri",
        "body_font_name": "Calibri Light",
        "table_header_fill": RGBColor(0xF4, 0xD7, 0xD6),
        "card_fill": RGBColor(0xFF, 0xFB, 0xFB),
        "card_border": RGBColor(0xE9, 0xD1, 0xD0),
        "content_bg_color": RGBColor(0xFF, 0xFF, 0xFF),
        "cover_bg_color": RGBColor(0xFF, 0xFF, 0xFF),
        "divider_bg_color": RGBColor(0xFF, 0xFF, 0xFF),
        "text_on_dark": RGBColor(0x1A, 0x1A, 0x2E),
        "grid_columns": 12,
        "grid_gutter": Inches(0.20),
        "page_margin_x": Inches(0.52),
        "page_margin_top": Inches(0.70),
        "page_margin_bottom": Inches(0.40),
        "content_title_height": Inches(0.78),
        "content_body_gap": Inches(0.16),
    },
}


def apply_theme(theme_name: str) -> None:
    global CURRENT_THEME_NAME
    global TITLE_COLOR, BODY_COLOR, ACCENT_COLOR, MUTED_COLOR
    global TITLE_FONT_NAME, BODY_FONT_NAME
    global TABLE_HEADER_FILL, CARD_FILL, CARD_BORDER
    global CONTENT_BG_COLOR, COVER_BG_COLOR, DIVIDER_BG_COLOR, TEXT_ON_DARK
    global GRID_COLUMNS, GRID_GUTTER, PAGE_MARGIN_X, PAGE_MARGIN_TOP, PAGE_MARGIN_BOTTOM
    global CONTENT_TITLE_HEIGHT, CONTENT_BODY_GAP

    CURRENT_THEME_NAME = theme_name
    preset = THEME_PRESETS.get(theme_name, THEME_PRESETS["app"])
    TITLE_COLOR = preset["title_color"]
    BODY_COLOR = preset["body_color"]
    ACCENT_COLOR = preset["accent_color"]
    MUTED_COLOR = preset["muted_color"]
    TITLE_FONT_NAME = preset["title_font_name"]
    BODY_FONT_NAME = preset["body_font_name"]
    TABLE_HEADER_FILL = preset["table_header_fill"]
    CARD_FILL = preset["card_fill"]
    CARD_BORDER = preset["card_border"]
    CONTENT_BG_COLOR = preset["content_bg_color"]
    COVER_BG_COLOR = preset["cover_bg_color"]
    DIVIDER_BG_COLOR = preset["divider_bg_color"]
    TEXT_ON_DARK = preset["text_on_dark"]
    GRID_COLUMNS = preset["grid_columns"]
    GRID_GUTTER = preset["grid_gutter"]
    PAGE_MARGIN_X = preset["page_margin_x"]
    PAGE_MARGIN_TOP = preset["page_margin_top"]
    PAGE_MARGIN_BOTTOM = preset["page_margin_bottom"]
    CONTENT_TITLE_HEIGHT = preset["content_title_height"]
    CONTENT_BODY_GAP = preset["content_body_gap"]


@dataclass(frozen=True)
class LayoutMetrics:
    slide_width: int
    slide_height: int
    margin_x: int = PAGE_MARGIN_X
    margin_top: int = PAGE_MARGIN_TOP
    margin_bottom: int = PAGE_MARGIN_BOTTOM
    gutter: int = GRID_GUTTER
    columns: int = GRID_COLUMNS

    @property
    def content_width(self) -> int:
        return self.slide_width - (self.margin_x * 2)

    @property
    def column_width(self) -> int:
        usable_width = self.content_width - (self.gutter * (self.columns - 1))
        return int(round(usable_width / self.columns))

    def column_left(self, start: int) -> int:
        step = self.column_width + self.gutter
        return self.margin_x + int(round(step * start))

    def span_width(self, span: int) -> int:
        if span <= 0:
            return 0
        return int(round((self.column_width * span) + (self.gutter * (span - 1))))

    def box(self, start: int, span: int, top: int, height: int) -> tuple[int, int, int, int]:
        return self.column_left(start), top, self.span_width(span), height


def build_layout_metrics(presentation: Presentation) -> LayoutMetrics:
    return LayoutMetrics(
        slide_width=int(presentation.slide_width),
        slide_height=int(presentation.slide_height),
        margin_x=PAGE_MARGIN_X,
        margin_top=PAGE_MARGIN_TOP,
        margin_bottom=PAGE_MARGIN_BOTTOM,
        gutter=GRID_GUTTER,
        columns=GRID_COLUMNS,
    )


def render_presentation(slides: list[SlideSpec], output_path: Path, template_path: Path | None = None, theme: str = "app") -> None:
    apply_theme(theme)
    try:
        presentation = Presentation(str(template_path)) if template_path else Presentation()
    except Exception as exc:
        if template_path:
            presentation = Presentation()
        else:
            raise RenderError(f"Could not create a PowerPoint presentation: {exc}") from exc

    if not template_path:
        presentation.slide_width = Inches(13.333)
        presentation.slide_height = Inches(7.5)
    else:
        try:
            remove_all_slides(presentation)
        except Exception as exc:
            raise RenderError(f"Could not prepare the template deck: {exc}") from exc

    metrics = build_layout_metrics(presentation)
    cover_layout = find_layout(presentation, ["cover", "title company", "0_title company", "1_cover", "2_cover"])
    divider_layout = find_layout(presentation, ["blank", "divider", "section divider"])
    content_layout = find_layout(presentation, ["title only", "1_e_title subtitle and body", "blank"])

    for slide_spec in slides:
        try:
            if slide_spec.kind == "cover" and cover_layout is not None:
                layout = cover_layout
            elif slide_spec.kind == "divider" and divider_layout is not None:
                layout = divider_layout
            else:
                layout = content_layout
            if layout is None:
                layout = presentation.slide_layouts[0]

            slide = presentation.slides.add_slide(layout)
            if slide_spec.kind == "cover":
                render_cover_slide(slide, slide_spec, metrics)
            elif slide_spec.kind == "divider":
                render_divider_slide(slide, slide_spec, metrics)
            else:
                render_content_slide(slide, slide_spec, metrics)
        except Exception as exc:
            raise RenderError(f"Could not render slide '{slide_spec.title}': {exc}") from exc

    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        presentation.save(str(output_path))
    except OSError as exc:
        raise RenderError(f"Could not save presentation to {output_path}: {exc}") from exc


def remove_all_slides(presentation: Presentation) -> None:
    slide_ids = list(presentation.slides._sldIdLst)
    for slide_id in slide_ids:
        r_id = slide_id.rId
        presentation.part.drop_rel(r_id)
        presentation.slides._sldIdLst.remove(slide_id)


def find_layout(presentation: Presentation, keywords: list[str]):
    normalized_keywords = [keyword.lower().replace(" ", "") for keyword in keywords]
    for layout in presentation.slide_layouts:
        normalized_name = layout.name.lower().replace(" ", "")
        if any(keyword in normalized_name for keyword in normalized_keywords):
            return layout
    return presentation.slide_layouts[0] if len(presentation.slide_layouts) else None


def render_cover_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics) -> None:
    set_slide_background(slide, COVER_BG_COLOR)
    add_slide_border(slide)
    if slide.shapes.title is not None:
        try:
            slide.shapes.title.text = slide_spec.title
            style_title_shape(slide.shapes.title, 30)
        except Exception:
            pass

    left, top, width, _ = metrics.box(1, 10, Inches(1.3), Inches(1.2))
    title_box = slide.shapes.add_textbox(left, Inches(1.3), width, Inches(1.2))
    title_frame = title_box.text_frame
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = slide_spec.title
    title_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(title_paragraph, 30, bold=True, color=TEXT_ON_DARK)

    if slide_spec.subtitle:
        subtitle_box = slide.shapes.add_textbox(left, Inches(2.4), width, Inches(1.0))
        subtitle_frame = subtitle_box.text_frame
        subtitle_frame.clear()
        subtitle_paragraph = subtitle_frame.paragraphs[0]
        subtitle_paragraph.text = slide_spec.subtitle
        subtitle_paragraph.alignment = PP_ALIGN.CENTER
        set_paragraph_font(subtitle_paragraph, 16, color=TEXT_ON_DARK)

    footer_left, _, footer_width, _ = metrics.box(1, 10, Inches(5.9), Inches(0.7))
    footer_box = slide.shapes.add_textbox(footer_left, Inches(5.9), footer_width, Inches(0.7))
    footer_frame = footer_box.text_frame
    footer_frame.clear()
    footer_paragraph = footer_frame.paragraphs[0]
    footer_paragraph.text = "Markdown to PPTX"
    footer_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(footer_paragraph, 11, color=TEXT_ON_DARK)


def render_content_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics) -> None:
    set_slide_background(slide, CONTENT_BG_COLOR)
    add_slide_border(slide)
    title_shape = getattr(slide.shapes, "title", None)
    if title_shape is not None:
        try:
            title_shape.text = slide_spec.title
            style_title_shape(title_shape, 28)
        except Exception:
            pass
    else:
        title_left, title_top, title_width, title_height = metrics.box(0, metrics.columns, Inches(0.35), CONTENT_TITLE_HEIGHT)
        add_title_box(slide, slide_spec.title, left=title_left, top=title_top, width=title_width, height=title_height)

    body_top = metrics.margin_top + CONTENT_TITLE_HEIGHT + CONTENT_BODY_GAP
    body_height = metrics.slide_height - body_top - metrics.margin_bottom

    text_blocks = [block for block in slide_spec.blocks if block.kind != "table"]
    table_blocks = [block for block in slide_spec.blocks if block.kind == "table"]

    if slide_spec.kind == "two_column":
        render_two_column_slide(slide, slide_spec, metrics, body_top, body_height)
        return

    if slide_spec.kind == "summary" and should_render_summary_cards(text_blocks):
        render_summary_cards(slide, text_blocks[0], metrics, body_top, body_height)
        return

    if slide_spec.kind == "summary" and len(text_blocks) == 1 and text_blocks[0].kind == "paragraph":
        render_summary_statement_slide(slide, slide_spec, text_blocks[0], metrics, body_top, body_height)
        return

    if slide_spec.kind == "stat_callout":
        render_stat_callout_slide(slide, slide_spec, metrics, body_top, body_height)
        return

    if slide_spec.kind == "icon_grid":
        render_icon_grid_slide(slide, slide_spec, metrics, body_top, body_height)
        return

    if slide_spec.kind == "numbered_steps":
        render_numbered_steps_slide(slide, slide_spec, metrics, body_top, body_height)
        return

    if text_blocks:
        if table_blocks and len(text_blocks) <= 3 and len(table_blocks[0].rows) <= 8:
            text_left, text_top, text_width, text_height = metrics.box(0, 7, body_top, body_height)
            table_left, table_top, table_width, table_height = metrics.box(7, 5, body_top, body_height)
        else:
            text_left, text_top, text_width, text_height = metrics.box(0, metrics.columns, body_top, body_height)
            table_left, table_top, table_width, table_height = metrics.box(0, metrics.columns, body_top + body_height + CONTENT_BODY_GAP, Inches(0.1))

        textbox = slide.shapes.add_textbox(text_left, text_top, text_width, text_height)
        frame = textbox.text_frame
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        frame.margin_left = Pt(2)
        frame.margin_right = Pt(2)
        frame.margin_top = Pt(2)
        frame.margin_bottom = Pt(2)
        frame.clear()
        write_blocks_to_frame(frame, text_blocks)

    if table_blocks:
        if not text_blocks:
            chart_buffer = build_chart_image(table_blocks[0])
            if chart_buffer is not None:
                render_chart_and_table(slide, table_blocks[0], chart_buffer, metrics, body_top, body_height)
                return
        elif text_blocks and len(text_blocks) <= 3 and len(table_blocks[0].rows) <= 8:
            render_table_block(slide, table_blocks[0], table_left, table_top, table_width, table_height)
        else:
            table_top = body_top if not text_blocks else body_top + Inches(3.4)
            table_height = Inches(3.4) if text_blocks else body_height
            table_left, _, table_width, _ = metrics.box(0, metrics.columns, table_top, table_height)
            render_table_block(slide, table_blocks[0], table_left, table_top, table_width, table_height)


def render_two_column_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    if CURRENT_THEME_NAME == "custom":
        render_featured_two_column_slide(slide, slide_spec, metrics, top, height)
        return

    left_blocks, right_blocks = split_two_column_blocks(slide_spec.blocks)
    column_gap = Inches(0.25)
    column_width = (metrics.content_width - column_gap) / 2
    left_x = metrics.margin_x
    right_x = metrics.margin_x + int(round(column_width + column_gap))

    render_column_text(slide, left_blocks, left_x, top, int(column_width), height)
    render_column_text(slide, right_blocks, right_x, top, int(column_width), height)


def split_two_column_blocks(blocks: list[Block]) -> tuple[list[Block], list[Block]]:
    left_blocks: list[Block] = []
    right_blocks: list[Block] = []
    target = left_blocks

    for block in blocks:
        if block.kind == "subheading" and target is right_blocks:
            continue
        if block.kind == "subheading" and target is left_blocks and left_blocks:
            target = right_blocks
        target.append(block)
        if block.kind == "bullet_list" and target is left_blocks:
            target = right_blocks

    return left_blocks, right_blocks


def render_column_text(slide, blocks: list[Block], left: int, top: int, width: int, height: int) -> None:
    textbox = slide.shapes.add_textbox(left, top, width, height)
    frame = textbox.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.margin_left = Pt(2)
    frame.margin_right = Pt(2)
    frame.margin_top = Pt(2)
    frame.margin_bottom = Pt(2)
    frame.clear()
    write_blocks_to_frame(frame, blocks)


def render_divider_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics) -> None:
    set_slide_background(slide, DIVIDER_BG_COLOR)
    add_slide_border(slide)
    left, _, width, _ = metrics.box(1, 10, Inches(1.4), Inches(0.6))

    number_box = slide.shapes.add_textbox(left, Inches(1.4), width, Inches(0.6))
    number_frame = number_box.text_frame
    number_frame.clear()
    number_paragraph = number_frame.paragraphs[0]
    number_paragraph.text = ""
    if slide_spec.subtitle:
        number_paragraph.text = slide_spec.subtitle
    number_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(number_paragraph, 12, bold=True, color=TEXT_ON_DARK)

    title_box = slide.shapes.add_textbox(left, Inches(2.1), width, Inches(1.8))
    title_frame = title_box.text_frame
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = slide_spec.title
    title_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(title_paragraph, 28, bold=True, color=TEXT_ON_DARK)

    accent_box = slide.shapes.add_textbox(left, Inches(4.2), width, Inches(0.5))
    accent_frame = accent_box.text_frame
    accent_frame.clear()
    accent_paragraph = accent_frame.paragraphs[0]
    accent_paragraph.text = ""
    set_paragraph_font(accent_paragraph, 11, color=TEXT_ON_DARK)


def add_title_box(slide, title: str, left: int = Inches(0.8), top: int = Inches(0.3), width: int = Inches(11.7), height: int = Inches(0.8)) -> None:
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.text = title
    set_paragraph_font(paragraph, 22, bold=True, color=TITLE_COLOR)


def style_title_shape(title_shape, size: int) -> None:
    frame = title_shape.text_frame
    frame.word_wrap = True
    for paragraph in frame.paragraphs:
        paragraph.alignment = PP_ALIGN.LEFT
        set_paragraph_font(paragraph, size, bold=True, color=TITLE_COLOR)


def add_slide_border(slide) -> None:
    border = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.08), Inches(0.08), Inches(13.333) - Inches(0.16), Inches(7.5) - Inches(0.16))
    border.fill.background()
    border.line.color.rgb = SLIDE_BORDER_COLOR
    border.line.width = Pt(0.75)


def render_featured_two_column_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    left_blocks, right_blocks = split_two_column_blocks(slide_spec.blocks)
    summary_text = slide_spec.subtitle.strip() if slide_spec.subtitle else slide_spec.title.strip()

    callout_diameter = Inches(2.65)
    callout_left = metrics.margin_x + int(round((metrics.content_width - callout_diameter) / 2))
    callout_top = top - Inches(0.55)
    callout = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, callout_left, callout_top, callout_diameter, callout_diameter)
    callout.fill.solid()
    callout.fill.fore_color.rgb = FEATURED_BANNER_COLOR
    callout.line.color.rgb = FEATURED_BANNER_COLOR

    dashed = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, callout_left + Inches(0.14), callout_top + Inches(0.14), callout_diameter - Inches(0.28), callout_diameter - Inches(0.28))
    dashed.fill.background()
    dashed.line.color.rgb = RGBColor(255, 255, 255)
    dashed.line.width = Pt(1)

    callout_box = slide.shapes.add_textbox(callout_left + Inches(0.20), callout_top + Inches(0.32), callout_diameter - Inches(0.40), callout_diameter - Inches(0.64))
    callout_frame = callout_box.text_frame
    callout_frame.word_wrap = True
    callout_frame.clear()
    callout_paragraph = callout_frame.paragraphs[0]
    callout_paragraph.text = shorten_featured_text(summary_text, 18)
    callout_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(callout_paragraph, 17, bold=True, color=TEXT_ON_DARK)

    center_panel_left = metrics.margin_x + int(round(metrics.content_width * 0.35))
    center_panel_top = top + Inches(0.55)
    center_panel_width = int(round(metrics.content_width * 0.30))
    center_panel_height = height - Inches(0.30)
    center_panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, center_panel_left, center_panel_top, center_panel_width, center_panel_height)
    center_panel.fill.solid()
    center_panel.fill.fore_color.rgb = FEATURED_PANEL_FILL
    center_panel.line.color.rgb = RGBColor(240, 240, 242)

    panel_circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, center_panel_left + int(round(center_panel_width * 0.18)), center_panel_top + Inches(0.85), int(round(center_panel_width * 0.64)), int(round(center_panel_width * 0.64)))
    panel_circle.fill.solid()
    panel_circle.fill.fore_color.rgb = RGBColor(255, 255, 255)
    panel_circle.line.color.rgb = RGBColor(255, 255, 255)

    placeholder = slide.shapes.add_textbox(center_panel_left + Inches(0.10), center_panel_top + Inches(2.15), center_panel_width - Inches(0.20), Inches(0.55))
    placeholder_frame = placeholder.text_frame
    placeholder_frame.clear()
    placeholder_paragraph = placeholder_frame.paragraphs[0]
    placeholder_paragraph.text = "Visual / image area"
    placeholder_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(placeholder_paragraph, 11, color=MUTED_COLOR)

    column_gap = Inches(0.28)
    side_width = int(round((metrics.content_width - center_panel_width - (column_gap * 2)) / 2))
    left_x = metrics.margin_x
    right_x = metrics.margin_x + int(round(side_width + column_gap + center_panel_width + column_gap))
    card_top = top + Inches(1.60)
    card_height = height - Inches(1.90)

    render_featured_card(slide, left_blocks, left_x, card_top, side_width, card_height)
    render_featured_card(slide, right_blocks, right_x, card_top, side_width, card_height)


def render_featured_card(slide, blocks: list[Block], left: int, top: int, width: int, height: int) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = FEATURED_CARD_FILL
    card.line.color.rgb = FEATURED_CARD_BORDER

    header_text = ""
    body_blocks = blocks
    if blocks and blocks[0].kind == "subheading":
        header_text = blocks[0].text
        body_blocks = blocks[1:]

    header_height = Inches(0.45) if header_text else Inches(0.14)
    header = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, header_height)
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(247, 215, 215)
    header.line.color.rgb = RGBColor(247, 215, 215)

    if header_text:
        header_box = slide.shapes.add_textbox(left + Inches(0.12), top + Inches(0.05), width - Inches(0.24), header_height - Inches(0.05))
        header_frame = header_box.text_frame
        header_frame.clear()
        header_paragraph = header_frame.paragraphs[0]
        header_paragraph.text = header_text
        header_paragraph.alignment = PP_ALIGN.CENTER
        set_paragraph_font(header_paragraph, 16, bold=True, color=TITLE_COLOR)

    body_top = top + header_height + Inches(0.20)
    body_height = max(Inches(0.4), height - header_height - Inches(0.30))
    body_box = slide.shapes.add_textbox(left + Inches(0.18), body_top, width - Inches(0.36), body_height)
    body_frame = body_box.text_frame
    body_frame.word_wrap = True
    body_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    body_frame.clear()
    write_centered_blocks_to_frame(body_frame, body_blocks)


def render_stat_callout_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    items = collect_block_items(slide_spec.blocks)
    if not items:
        return

    columns = 3 if len(items) >= 3 else 2 if len(items) == 2 else 1
    card_gap = Inches(0.20)
    card_width = (metrics.content_width - card_gap * (columns - 1)) / columns
    card_height = min(Inches(1.75), height * 0.72)
    start_top = top + Inches(0.20)

    for index, item_text in enumerate(items[:columns]):
        left = metrics.margin_x + int(round((card_width + card_gap) * index))
        draw_metric_card(slide, left, start_top, int(card_width), int(card_height), item_text)


def render_icon_grid_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    items = collect_block_items(slide_spec.blocks)
    if not items:
        return

    columns = 2 if len(items) > 2 else 1
    rows = (min(len(items), 4) + columns - 1) // columns
    card_gap = Inches(0.18)
    card_width = (metrics.content_width - card_gap * (columns - 1)) / columns
    card_height = min(Inches(1.85), (height - card_gap * (rows - 1)) / rows)

    for index, item_text in enumerate(items[:4]):
        column = index % columns
        row = index // columns
        left = metrics.margin_x + int(round((card_width + card_gap) * column))
        card_top = top + int(round((card_height + card_gap) * row))
        draw_feature_card(slide, left, card_top, int(card_width), int(card_height), item_text)


def render_numbered_steps_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    items = collect_block_items(slide_spec.blocks)
    if not items:
        return

    step_gap = Inches(0.16)
    step_count = min(len(items), 5)
    step_height = min(Inches(0.95), (height - step_gap * (step_count - 1)) / step_count)
    for index, item_text in enumerate(items[:step_count]):
        card_top = top + int(round((step_height + step_gap) * index))
        draw_step_card(slide, metrics.margin_x, card_top, int(metrics.content_width), int(step_height), index + 1, item_text)


def draw_feature_card(slide, left: int, top: int, width: int, height: int, item_text: str) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = FEATURED_CARD_FILL
    card.line.color.rgb = FEATURED_CARD_BORDER

    band = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, int(Inches(0.32)))
    band.fill.solid()
    band.fill.fore_color.rgb = ACCENT_COLOR
    band.line.color.rgb = ACCENT_COLOR

    label, detail = split_label_detail(item_text)
    label_box = slide.shapes.add_textbox(left + Inches(0.14), top + Inches(0.42), width - Inches(0.28), Inches(0.40))
    label_frame = label_box.text_frame
    label_frame.clear()
    label_paragraph = label_frame.paragraphs[0]
    label_paragraph.text = label or item_text
    label_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(label_paragraph, 14, bold=True, color=TITLE_COLOR)

    detail_box = slide.shapes.add_textbox(left + Inches(0.14), top + Inches(0.85), width - Inches(0.28), height - Inches(1.02))
    detail_frame = detail_box.text_frame
    detail_frame.clear()
    detail_paragraph = detail_frame.paragraphs[0]
    detail_paragraph.text = detail or ""
    detail_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(detail_paragraph, 11, color=BODY_COLOR)


def draw_metric_card(slide, left: int, top: int, width: int, height: int, item_text: str) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = CARD_FILL
    card.line.color.rgb = CARD_BORDER

    label, value = split_label_detail(item_text)
    label_box = slide.shapes.add_textbox(left + Inches(0.18), top + Inches(0.16), width - Inches(0.36), Inches(0.30))
    label_frame = label_box.text_frame
    label_frame.clear()
    label_paragraph = label_frame.paragraphs[0]
    label_paragraph.text = label or item_text
    label_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(label_paragraph, 11, bold=True, color=MUTED_COLOR)

    value_box = slide.shapes.add_textbox(left + Inches(0.10), top + Inches(0.50), width - Inches(0.20), height - Inches(0.58))
    value_frame = value_box.text_frame
    value_frame.clear()
    value_paragraph = value_frame.paragraphs[0]
    value_paragraph.text = value or label or item_text
    value_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(value_paragraph, 22, bold=True, color=FEATURED_BANNER_COLOR if CURRENT_THEME_NAME == "custom" else ACCENT_COLOR)


def draw_step_card(slide, left: int, top: int, width: int, height: int, number: int, item_text: str) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = FEATURED_PANEL_FILL
    card.line.color.rgb = CARD_BORDER

    bubble = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, left + Inches(0.20), top + Inches(0.17), Inches(0.42), Inches(0.42))
    bubble.fill.solid()
    bubble.fill.fore_color.rgb = ACCENT_COLOR
    bubble.line.color.rgb = ACCENT_COLOR

    bubble_box = slide.shapes.add_textbox(left + Inches(0.20), top + Inches(0.16), Inches(0.42), Inches(0.42))
    bubble_frame = bubble_box.text_frame
    bubble_frame.clear()
    bubble_paragraph = bubble_frame.paragraphs[0]
    bubble_paragraph.text = str(number)
    bubble_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(bubble_paragraph, 12, bold=True, color=TEXT_ON_DARK)

    text_box = slide.shapes.add_textbox(left + Inches(0.72), top + Inches(0.12), width - Inches(0.92), height - Inches(0.20))
    text_frame = text_box.text_frame
    text_frame.clear()
    paragraph = text_frame.paragraphs[0]
    paragraph.text = item_text
    paragraph.alignment = PP_ALIGN.LEFT
    set_paragraph_font(paragraph, 12.5, color=BODY_COLOR)


def shorten_featured_text(text: str, max_words: int = 18) -> str:
    words = text.split()
    if len(words) <= max_words:
        return text
    return " ".join(words[:max_words - 1]).rstrip(",;:") + "..."


def split_label_detail(text: str) -> tuple[str, str]:
    if ":" not in text:
        return text.strip(), ""
    label, detail = text.split(":", 1)
    return label.strip(), detail.strip()


def collect_block_items(blocks: list[Block]) -> list[str]:
    collected: list[str] = []
    for block in blocks:
        if block.kind in {"bullet_list", "ordered_list"}:
            collected.extend(item.text for item in block.items if item.text)
        elif block.kind == "paragraph" and block.text:
            collected.append(block.text)
    return collected


def should_render_summary_cards(text_blocks: list[Block]) -> bool:
    if len(text_blocks) != 1:
        return False
    block = text_blocks[0]
    if block.kind != "bullet_list":
        return False
    return 2 <= len(block.items) <= 6


def render_summary_cards(slide, block: Block, metrics: LayoutMetrics, top: int, height: int) -> None:
    items = block.items[:6]
    columns = 2 if len(items) > 2 else 1
    rows = (len(items) + columns - 1) // columns
    card_gap = Inches(0.18)
    card_width = (metrics.content_width - card_gap * (columns - 1)) / columns
    card_height = min(Inches(1.5), (height - card_gap * (rows - 1)) / rows)

    for index, item in enumerate(items):
        column = index % columns
        row = index // columns
        left = metrics.margin_x + int(round((card_width + card_gap) * column))
        card_top = top + int(round((card_height + card_gap) * row))
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, card_top, int(card_width), int(card_height))
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = CARD_FILL
        shape.line.color.rgb = CARD_BORDER

        frame = shape.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.margin_left = Pt(8)
        frame.margin_right = Pt(8)
        frame.margin_top = Pt(6)
        frame.margin_bottom = Pt(6)

        paragraph = frame.paragraphs[0]
        paragraph.text = item.text
        paragraph.alignment = PP_ALIGN.LEFT
        set_paragraph_font(paragraph, 13, bold=True, color=TITLE_COLOR)


def render_summary_statement_slide(slide, slide_spec: SlideSpec, block: Block, metrics: LayoutMetrics, top: int, height: int) -> None:
    panel_width = int(round(metrics.content_width * 0.82))
    panel_left = metrics.margin_x + int(round((metrics.content_width - panel_width) / 2))
    panel_top = top + Inches(0.55)
    panel_height = min(Inches(2.55), height * 0.70)

    panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, panel_left, panel_top, panel_width, int(panel_height))
    panel.fill.solid()
    panel.fill.fore_color.rgb = CARD_FILL if CURRENT_THEME_NAME == "app" else FEATURED_PANEL_FILL
    panel.line.color.rgb = CARD_BORDER

    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, panel_left, panel_top, panel_width, int(Inches(0.10)))
    accent.fill.solid()
    accent.fill.fore_color.rgb = FEATURED_BANNER_COLOR if CURRENT_THEME_NAME == "custom" else ACCENT_COLOR
    accent.line.color.rgb = accent.fill.fore_color.rgb

    text_box = slide.shapes.add_textbox(panel_left + Inches(0.36), panel_top + Inches(0.35), panel_width - Inches(0.72), int(panel_height) - Inches(0.55))
    frame = text_box.text_frame
    frame.clear()
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.text = block.text
    paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(paragraph, 17, color=BODY_COLOR)


def render_hero_summary_slide(slide, slide_spec: SlideSpec, metrics: LayoutMetrics, top: int, height: int) -> None:
    summary_text = extract_primary_summary_text(slide_spec.blocks)
    card_specs = build_summary_card_specs(summary_text)

    title_box = slide.shapes.add_textbox(metrics.margin_x, Inches(0.35), metrics.content_width * 0.55, Inches(0.45))
    title_frame = title_box.text_frame
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = slide_spec.title
    set_paragraph_font(title_paragraph, 20, bold=True, color=TITLE_COLOR)

    hero_top = Inches(0.95)
    hero_height = Inches(1.95)
    hero_bg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, hero_top, Inches(13.333), hero_height)
    hero_bg.fill.solid()
    hero_bg.fill.fore_color.rgb = RGBColor(250, 246, 242)
    hero_bg.line.color.rgb = RGBColor(250, 246, 242)

    top_strip = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, hero_top, Inches(13.333), Inches(0.12))
    top_strip.fill.solid()
    top_strip.fill.fore_color.rgb = RGBColor(234, 232, 229)
    top_strip.line.color.rgb = RGBColor(234, 232, 229)

    circle_diameter = Inches(3.1)
    circle_left = metrics.margin_x + int(round((metrics.content_width - circle_diameter) / 2))
    circle_top = Inches(0.86)
    hero_circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, circle_left, circle_top, circle_diameter, circle_diameter)
    hero_circle.fill.solid()
    hero_circle.fill.fore_color.rgb = FEATURED_BANNER_COLOR
    hero_circle.line.color.rgb = FEATURED_BANNER_COLOR

    hero_circle_box = slide.shapes.add_textbox(circle_left + Inches(0.18), circle_top + Inches(0.50), circle_diameter - Inches(0.36), circle_diameter - Inches(0.82))
    hero_circle_frame = hero_circle_box.text_frame
    hero_circle_frame.clear()
    hero_circle_frame.word_wrap = True
    hero_circle_paragraph = hero_circle_frame.paragraphs[0]
    hero_circle_paragraph.text = split_title_for_circle(slide_spec.title)
    hero_circle_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(hero_circle_paragraph, 22, bold=True, color=TEXT_ON_DARK)

    cards_top = Inches(3.02)
    cards_height = Inches(2.28)
    card_gap = Inches(0.12)
    card_width = (metrics.content_width - card_gap * 4) / 5

    for index, card in enumerate(card_specs[:5]):
        left = metrics.margin_x + int(round((card_width + card_gap) * index))
        render_summary_feature_card(slide, left, cards_top, int(card_width), cards_height, card)


def render_summary_feature_card(slide, left: int, top: int, width: int, height: int, card: dict[str, str]) -> None:
    card_shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, height)
    card_shape.fill.solid()
    card_shape.fill.fore_color.rgb = RGBColor(255, 255, 255)
    card_shape.line.color.rgb = RGBColor(238, 238, 238)

    icon = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, left + int(round(width * 0.39)), top + Inches(0.16), Inches(0.28), Inches(0.28))
    icon.fill.background()
    icon.line.color.rgb = FEATURED_BANNER_COLOR if CURRENT_THEME_NAME == "custom" else ACCENT_COLOR
    icon.line.width = Pt(1)

    icon_label_box = slide.shapes.add_textbox(left + Inches(0.12), top + Inches(0.16), width - Inches(0.24), Inches(0.30))
    icon_label_frame = icon_label_box.text_frame
    icon_label_frame.clear()
    icon_label_paragraph = icon_label_frame.paragraphs[0]
    icon_label_paragraph.text = card.get("icon", "")
    icon_label_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(icon_label_paragraph, 10, bold=True, color=FEATURED_BANNER_COLOR if CURRENT_THEME_NAME == "custom" else ACCENT_COLOR)

    title_box = slide.shapes.add_textbox(left + Inches(0.16), top + Inches(0.58), width - Inches(0.32), Inches(0.48))
    title_frame = title_box.text_frame
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = card.get("title", "")
    title_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(title_paragraph, 13, color=TITLE_COLOR)

    body_box = slide.shapes.add_textbox(left + Inches(0.18), top + Inches(1.10), width - Inches(0.36), Inches(0.92))
    body_frame = body_box.text_frame
    body_frame.clear()
    body_paragraph = body_frame.paragraphs[0]
    body_paragraph.text = card.get("detail", "")
    body_paragraph.alignment = PP_ALIGN.CENTER
    set_paragraph_font(body_paragraph, 10.5, color=BODY_COLOR)

    underline = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left + int(round(width * 0.36)), top + height - Inches(0.10), int(round(width * 0.28)), Inches(0.04))
    underline.fill.solid()
    underline.fill.fore_color.rgb = FEATURED_BANNER_COLOR if CURRENT_THEME_NAME == "custom" else ACCENT_COLOR
    underline.line.color.rgb = underline.fill.fore_color.rgb


def extract_primary_summary_text(blocks: list[Block]) -> str:
    parts: list[str] = []
    for block in blocks:
        if block.kind == "paragraph" and block.text:
            parts.append(block.text)
        elif block.kind in {"bullet_list", "ordered_list"}:
            parts.extend(item.text for item in block.items if item.text)
    return " ".join(parts).strip()


def build_summary_card_specs(summary_text: str) -> list[dict[str, str]]:
    normalized = summary_text.lower()

    cards: list[dict[str, str]] = []
    card_definitions = [
        {
            "icon": "★",
            "title": "Aggressive\nacquisition strategy",
            "keywords": ["acquisition", "acquisitions", "m&a", "deal"],
            "detail": "Accenture executed 326 acquisitions across 2020-2025, building scale quickly.",
        },
        {
            "icon": "$",
            "title": "Strong investment\n& growth",
            "keywords": ["invest", "revenue", "growth", "bookings", "billion"],
            "detail": "FY24 investment reached $6.6B, supporting AI bookings and revenue growth.",
        },
        {
            "icon": "✦",
            "title": "Capability &\ntalent expansion",
            "keywords": ["capability", "talent", "learning", "reskill", "expertise"],
            "detail": "Acquisitions and learning platforms strengthened AI expertise and talent development.",
        },
        {
            "icon": "⟲",
            "title": "Integrated\nservice model",
            "keywords": ["integrat", "reinvention services", "model", "service"],
            "detail": "Reinvention Services connects acquired capabilities into faster multi-service delivery.",
        },
        {
            "icon": "↗",
            "title": "Market\nposition",
            "keywords": ["market", "leadership", "competitive", "position", "advantage"],
            "detail": "The AI pivot and service integration strengthened long-term competitive advantage.",
        },
    ]

    for definition in card_definitions:
        if any(keyword in normalized for keyword in definition["keywords"]):
            cards.append({"icon": definition["icon"], "title": definition["title"], "detail": definition["detail"]})

    if len(cards) < 5:
        fallback_details = split_summary_sentences(summary_text)
        fallback_titles = ["Strategy", "Investment", "Capabilities", "Integration", "Position"]
        for index, title in enumerate(fallback_titles):
            if len(cards) >= 5:
                break
            detail = fallback_details[index % max(1, len(fallback_details))] if fallback_details else summary_text
            cards.append({"icon": "•", "title": title, "detail": shorten_featured_text(detail, 18)})

    return cards[:5]


def split_summary_sentences(text: str) -> list[str]:
    parts = re.split(r"(?<=[.!?])\s+", text.strip())
    return [part.strip() for part in parts if part.strip()]


def split_title_for_circle(title: str) -> str:
    words = title.upper().split()
    if len(words) <= 2:
        return "\n".join(words)
    if len(words) == 3:
        return f"{words[0]}\n{words[1]}\n{words[2]}"
    mid = len(words) // 2
    return f"{' '.join(words[:mid])}\n{' '.join(words[mid:])}"


def render_chart_and_table(slide, block: Block, chart_buffer: io.BytesIO, metrics: LayoutMetrics, top: int, height: int) -> None:
    chart_left, chart_top, chart_width, chart_height = metrics.box(0, 7, top, height)
    table_left, table_top, table_width, table_height = metrics.box(7, 5, top, height)

    slide.shapes.add_picture(chart_buffer, chart_left, chart_top, chart_width, chart_height)
    render_table_block(slide, block, table_left, table_top, table_width, table_height)


def build_chart_image(block: Block) -> io.BytesIO | None:
    frame = table_block_to_frame(block)
    if frame.empty:
        return None

    label_column = None
    numeric_columns: list[str] = []
    for column in frame.columns:
        converted = pd.to_numeric(frame[column], errors="coerce")
        if converted.notna().sum() >= max(1, len(frame) // 2):
            frame[column] = converted
            numeric_columns.append(column)
        elif label_column is None:
            label_column = column

    if not numeric_columns:
        return None

    if label_column is None:
        label_column = frame.columns[0]
    plot_frame = frame[[label_column] + numeric_columns].copy().fillna(0).set_index(label_column)

    figure, axis = plt.subplots(figsize=(7.2, 4.2), dpi=180)
    if len(numeric_columns) == 1:
        plot_frame[numeric_columns[0]].plot(kind="bar", ax=axis, color="#005bbb")
        axis.set_ylabel(numeric_columns[0])
    elif len(numeric_columns) == 2:
        plot_frame.plot(kind="bar", ax=axis, color=["#005bbb", "#6f7d95"])
    else:
        plot_frame.plot(kind="line", ax=axis, marker="o")

    axis.set_xlabel("")
    axis.set_title(block.headers[0] if block.headers else "Data")
    axis.grid(axis="y", linestyle="--", alpha=0.25)
    axis.legend(loc="upper left", fontsize=8)
    figure.tight_layout()

    buffer = io.BytesIO()
    figure.savefig(buffer, format="png", bbox_inches="tight")
    plt.close(figure)
    buffer.seek(0)
    return buffer


def table_block_to_frame(block: Block) -> pd.DataFrame:
    columns = block.headers[:] if block.headers else [f"Column {index + 1}" for index in range(len(block.rows[0]) if block.rows else 0)]
    data_rows = [row[:] for row in block.rows]
    if not columns:
        return pd.DataFrame(data_rows)
    normalized_rows = [row + [""] * max(0, len(columns) - len(row)) for row in data_rows]
    normalized_rows = [row[: len(columns)] for row in normalized_rows]
    return pd.DataFrame(normalized_rows, columns=columns)


def write_blocks_to_frame(frame, blocks: list[Block]) -> None:
    first_paragraph = True
    for block in blocks:
        if block.kind == "subheading":
            paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
            paragraph.text = block.text
            paragraph.alignment = PP_ALIGN.LEFT
            paragraph.space_before = Pt(9)
            paragraph.space_after = Pt(3)
            set_paragraph_font(paragraph, 15, bold=True, color=ACCENT_COLOR)
            first_paragraph = False
            continue

        if block.kind == "paragraph":
            paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
            paragraph.text = block.text
            paragraph.alignment = PP_ALIGN.LEFT
            paragraph.space_after = Pt(4)
            set_paragraph_font(paragraph, 12, color=BODY_COLOR)
            first_paragraph = False
            continue

        if block.kind in {"bullet_list", "ordered_list"}:
            for item in block.items:
                paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
                if ":" in item.text:
                    label, detail = item.text.split(":", 1)
                    paragraph.text = ""
                    label_run = paragraph.add_run()
                    label_run.text = f"{label.strip()}:"
                    set_run_font(label_run, 12, bold=True, color=TITLE_COLOR)
                    detail_run = paragraph.add_run()
                    detail_run.text = f" {detail.strip()}"
                    set_run_font(detail_run, 12, color=BODY_COLOR)
                else:
                    paragraph.text = item.text
                paragraph.alignment = PP_ALIGN.LEFT
                paragraph.level = min(item.level, 4)
                paragraph.space_after = Pt(2)
                if ":" not in item.text:
                    set_paragraph_font(paragraph, 12, color=BODY_COLOR)
                first_paragraph = False


def write_centered_blocks_to_frame(frame, blocks: list[Block]) -> None:
    first_paragraph = True
    for block in blocks:
        if block.kind == "subheading":
            paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
            paragraph.text = block.text
            paragraph.alignment = PP_ALIGN.CENTER
            paragraph.space_before = Pt(4)
            paragraph.space_after = Pt(6)
            set_paragraph_font(paragraph, 14, bold=True, color=TITLE_COLOR)
            first_paragraph = False
            continue

        if block.kind == "paragraph":
            paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
            paragraph.text = block.text
            paragraph.alignment = PP_ALIGN.CENTER
            paragraph.space_after = Pt(5)
            set_paragraph_font(paragraph, 11.5, color=BODY_COLOR)
            first_paragraph = False
            continue

        if block.kind in {"bullet_list", "ordered_list"}:
            for item in block.items:
                paragraph = frame.paragraphs[0] if first_paragraph and not frame.paragraphs[0].text else frame.add_paragraph()
                paragraph.text = item.text
                paragraph.alignment = PP_ALIGN.CENTER
                paragraph.level = min(item.level, 4)
                paragraph.space_after = Pt(3)
                if ":" in item.text:
                    label, detail = item.text.split(":", 1)
                    paragraph.text = ""
                    label_run = paragraph.add_run()
                    label_run.text = f"{label.strip()}:"
                    set_run_font(label_run, 11.5, bold=True, color=TITLE_COLOR)
                    detail_run = paragraph.add_run()
                    detail_run.text = f" {detail.strip()}"
                    set_run_font(detail_run, 11.5, color=BODY_COLOR)
                else:
                    set_paragraph_font(paragraph, 11.5, color=BODY_COLOR)
                first_paragraph = False


def render_table_block(slide, block: Block, left: int, top: int, width: int, height: int) -> None:
    all_row_lengths = [len(block.headers)] + [len(row) for row in block.rows]
    cols = max(max(all_row_lengths), 1)
    rows = len(block.rows) + 1

    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table

    font_size = 9 if rows > 8 else 10

    for col_index in range(cols):
        table.columns[col_index].width = int(width / cols)

    for col_index in range(cols):
        header_cell = table.cell(0, col_index)
        header_cell.text = block.headers[col_index] if col_index < len(block.headers) else ""
        fill_cell(header_cell, TABLE_HEADER_FILL)
        set_cell_text(header_cell, 10, bold=True, color=TITLE_COLOR)

    for row_index, data_row in enumerate(block.rows, start=1):
        for col_index in range(cols):
            cell = table.cell(row_index, col_index)
            cell.text = data_row[col_index] if col_index < len(data_row) else ""
            set_cell_text(cell, font_size, color=BODY_COLOR)


def fill_cell(cell, color: RGBColor) -> None:
    fill = cell.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_cell_text(cell, size: int, bold: bool = False, color: RGBColor = BODY_COLOR) -> None:
    frame = cell.text_frame
    frame.word_wrap = True
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color
            run.font.name = TITLE_FONT_NAME if bold else BODY_FONT_NAME


def set_paragraph_font(paragraph, size: int, bold: bool = False, color: RGBColor = BODY_COLOR) -> None:
    for run in paragraph.runs:
        set_run_font(run, size, bold=bold, color=color)


def set_run_font(run, size: int, bold: bool = False, color: RGBColor = BODY_COLOR) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = TITLE_FONT_NAME if bold else BODY_FONT_NAME


def set_slide_background(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color
