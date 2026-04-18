"""Low-level drawing helpers shared by builder/components/diagrams."""

from __future__ import annotations

from typing import Iterable, Optional

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

from .themes import Theme, hex_to_rgb

# Slide geometry — 16:9 at 13.333" x 7.5".
SLIDE_W = Emu(12192000)
SLIDE_H = Emu(6858000)
MARGIN_X = Emu(457200)          # 0.5"
MARGIN_TOP = Emu(457200)
CONTENT_TOP = Emu(1371600)      # 1.5" — below title
CONTENT_BOTTOM = Emu(6400800)   # leaves footer space
FOOTER_TOP = Emu(6500000)


def set_solid_fill(shape, color: RGBColor) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color


def set_no_fill(shape) -> None:
    shape.fill.background()


def set_line(shape, color: Optional[RGBColor], width_pt: float = 0.75) -> None:
    if color is None:
        shape.line.fill.background()
        return
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)


def add_rect(slide, x, y, w, h, fill=None, line=None, line_width=0.75, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, x, y, w, h)
    s.shadow.inherit = False
    if fill is None:
        set_no_fill(s)
    else:
        set_solid_fill(s, fill)
    set_line(s, line, line_width)
    return s


def add_text(
    slide,
    x,
    y,
    w,
    h,
    text: str,
    *,
    font: str = "Calibri",
    size: int = 14,
    bold: bool = False,
    italic: bool = False,
    color: Optional[RGBColor] = None,
    align: str = "left",
    anchor: str = "top",
    line_spacing: Optional[float] = None,
):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Emu(45720)
    tf.margin_top = tf.margin_bottom = Emu(45720)
    tf.word_wrap = True
    tf.vertical_anchor = {
        "top": MSO_ANCHOR.TOP,
        "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }[anchor]
    p = tf.paragraphs[0]
    p.alignment = {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
    }[align]
    if line_spacing:
        p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    return tb


def add_bullets(
    slide,
    x,
    y,
    w,
    h,
    items: Iterable[str],
    *,
    theme: Theme,
    size: int = 14,
    color: Optional[RGBColor] = None,
    bullet_char: str = "\u25AA",
    line_spacing: float = 1.25,
):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(45720)
    body_color = color or theme.rgb("dark")
    accent = theme.rgb("accent")
    items = list(items)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        p.space_after = Pt(4)
        bullet_run = p.add_run()
        bullet_run.text = f"{bullet_char}  "
        bullet_run.font.name = theme.font_body
        bullet_run.font.size = Pt(size)
        bullet_run.font.color.rgb = accent
        bullet_run.font.bold = True
        text_run = p.add_run()
        text_run.text = item
        text_run.font.name = theme.font_body
        text_run.font.size = Pt(size)
        text_run.font.color.rgb = body_color
    return tb


def add_accent_bar(slide, theme: Theme, x=None, y=None, w=None, h=None):
    x = x if x is not None else MARGIN_X
    y = y if y is not None else Emu(990600)          # ~1.08"
    w = w if w is not None else Emu(457200)          # 0.5"
    h = h if h is not None else Emu(68580)           # ~0.075"
    bar = add_rect(slide, x, y, w, h, fill=theme.rgb("accent"), line=None)
    return bar


def add_page_footer(slide, theme: Theme, text: str, page_num: Optional[int] = None, total: Optional[int] = None):
    add_rect(
        slide,
        Emu(0),
        Emu(6780000),
        SLIDE_W,
        Emu(3810),
        fill=theme.rgb("primary"),
        line=None,
    )
    add_text(
        slide,
        MARGIN_X,
        FOOTER_TOP,
        Emu(9000000),
        Emu(280000),
        text,
        font=theme.font_body,
        size=9,
        color=theme.rgb("muted"),
        align="left",
        anchor="middle",
    )
    if page_num is not None:
        label = f"{page_num}" if total is None else f"{page_num} / {total}"
        add_text(
            slide,
            Emu(10500000),
            FOOTER_TOP,
            Emu(1200000),
            Emu(280000),
            label,
            font=theme.font_body,
            size=9,
            color=theme.rgb("muted"),
            align="right",
            anchor="middle",
        )


def hex_rgb(value: str) -> RGBColor:
    return hex_to_rgb(value)
