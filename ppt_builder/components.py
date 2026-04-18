"""Reusable slide components: tables, callouts, KPI cards, columns."""

from __future__ import annotations

from typing import List, Optional, Sequence

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

from ._primitives import (
    add_rect,
    add_text,
    set_line,
    set_solid_fill,
)
from .themes import Theme


def add_table(
    slide,
    x,
    y,
    w,
    h,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    *,
    theme: Theme,
    first_col_bold: bool = True,
    zebra: bool = True,
    font_size: int = 11,
):
    cols = len(headers)
    row_count = len(rows) + 1
    table_shape = slide.shapes.add_table(row_count, cols, x, y, w, h)
    table = table_shape.table

    header_fill = theme.rgb("primary")
    header_text = theme.rgb("background")
    zebra_fill = theme.rgb("light")
    body_text = theme.rgb("dark")

    for ci, label in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_fill
        cell.margin_left = cell.margin_right = Emu(45720)
        cell.margin_top = cell.margin_bottom = Emu(27432)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        tf.paragraphs[0].alignment = PP_ALIGN.LEFT
        run = tf.paragraphs[0].add_run()
        run.text = str(label)
        run.font.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = header_text
        run.font.name = theme.font_heading

    for ri, row in enumerate(rows, start=1):
        for ci in range(cols):
            value = row[ci] if ci < len(row) else ""
            cell = table.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Emu(45720)
            cell.margin_top = cell.margin_bottom = Emu(27432)
            if zebra and ri % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = zebra_fill
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = theme.rgb("background")
            tf = cell.text_frame
            tf.word_wrap = True
            tf.paragraphs[0].alignment = PP_ALIGN.LEFT
            run = tf.paragraphs[0].add_run()
            run.text = str(value)
            run.font.size = Pt(font_size)
            run.font.color.rgb = body_text
            run.font.name = theme.font_body
            run.font.bold = first_col_bold and ci == 0
    return table_shape


def add_callout(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    title: str,
    body: str,
    tone: str = "accent",  # accent | primary | secondary | muted
):
    color_map = {
        "accent": theme.rgb("accent"),
        "primary": theme.rgb("primary"),
        "secondary": theme.rgb("secondary"),
        "muted": theme.rgb("muted"),
    }
    bar_color = color_map.get(tone, theme.rgb("accent"))
    add_rect(slide, x, y, w, h, fill=theme.rgb("light"), line=None)
    add_rect(slide, x, y, Emu(68580), h, fill=bar_color, line=None)
    pad = Emu(182880)
    inner_x = x + Emu(160020)
    inner_w = w - Emu(205740)
    add_text(
        slide,
        inner_x,
        y + pad,
        inner_w,
        Emu(320000),
        title,
        font=theme.font_heading,
        size=13,
        bold=True,
        color=theme.rgb("primary"),
    )
    add_text(
        slide,
        inner_x,
        y + pad + Emu(320000),
        inner_w,
        h - pad - Emu(320000),
        body,
        font=theme.font_body,
        size=11,
        color=theme.rgb("dark"),
        line_spacing=1.2,
    )


def add_kpi_cards(
    slide,
    x,
    y,
    w,
    h,
    kpis: Sequence[dict],
    *,
    theme: Theme,
    gap: int = 182880,
):
    n = len(kpis)
    if n == 0:
        return
    gap_emu = Emu(gap)
    card_w = Emu((w - gap_emu * (n - 1)) // n)
    for i, kpi in enumerate(kpis):
        cx = x + (card_w + gap_emu) * i
        add_rect(slide, cx, y, card_w, h, fill=theme.rgb("light"), line=None)
        add_rect(slide, cx, y, card_w, Emu(68580), fill=theme.rgb("accent"), line=None)
        label = kpi.get("label", "")
        value = str(kpi.get("value", ""))
        sub = kpi.get("sub", "")
        add_text(
            slide,
            cx,
            y + Emu(160000),
            card_w,
            Emu(320000),
            label.upper(),
            font=theme.font_body,
            size=10,
            bold=True,
            color=theme.rgb("muted"),
            align="center",
        )
        add_text(
            slide,
            cx,
            y + Emu(500000),
            card_w,
            Emu(720000),
            value,
            font=theme.font_heading,
            size=28,
            bold=True,
            color=theme.rgb("primary"),
            align="center",
        )
        if sub:
            add_text(
                slide,
                cx,
                y + h - Emu(420000),
                card_w,
                Emu(360000),
                sub,
                font=theme.font_body,
                size=10,
                color=theme.rgb("secondary"),
                align="center",
            )


def add_columns(
    slide,
    x,
    y,
    w,
    h,
    columns: Sequence[dict],
    *,
    theme: Theme,
    gap: int = 228600,
):
    n = len(columns)
    if n == 0:
        return
    gap_emu = Emu(gap)
    col_w = Emu((w - gap_emu * (n - 1)) // n)
    for i, col in enumerate(columns):
        cx = x + (col_w + gap_emu) * i
        add_rect(slide, cx, y, col_w, h, fill=theme.rgb("background"), line=theme.rgb("light"), line_width=0.75)
        add_rect(slide, cx, y, col_w, Emu(411480), fill=theme.rgb("primary"), line=None)
        add_text(
            slide,
            cx + Emu(160020),
            y,
            col_w - Emu(320040),
            Emu(411480),
            col.get("title", ""),
            font=theme.font_heading,
            size=13,
            bold=True,
            color=theme.rgb("background"),
            anchor="middle",
        )
        bullets = col.get("bullets") or []
        body = col.get("body")
        content_y = y + Emu(457200)
        content_h = h - Emu(550000)
        pad_x = Emu(160020)
        if bullets:
            from ._primitives import add_bullets
            add_bullets(
                slide,
                cx + pad_x,
                content_y,
                col_w - pad_x * 2,
                content_h,
                bullets,
                theme=theme,
                size=11,
            )
        elif body:
            add_text(
                slide,
                cx + pad_x,
                content_y,
                col_w - pad_x * 2,
                content_h,
                body,
                font=theme.font_body,
                size=11,
                color=theme.rgb("dark"),
                line_spacing=1.25,
            )


def add_quote_block(slide, x, y, w, h, *, theme: Theme, quote: str, attribution: Optional[str] = None):
    add_rect(slide, x, y, w, h, fill=theme.rgb("light"), line=None)
    add_text(
        slide,
        x + Emu(228600),
        y + Emu(160000),
        Emu(400000),
        Emu(400000),
        "\u201C",
        font=theme.font_heading,
        size=54,
        bold=True,
        color=theme.rgb("accent"),
    )
    add_text(
        slide,
        x + Emu(720000),
        y + Emu(200000),
        w - Emu(900000),
        h - Emu(400000),
        quote,
        font=theme.font_body,
        size=14,
        italic=True,
        color=theme.rgb("dark"),
        line_spacing=1.3,
    )
    if attribution:
        add_text(
            slide,
            x + Emu(720000),
            y + h - Emu(420000),
            w - Emu(900000),
            Emu(340000),
            f"\u2014 {attribution}",
            font=theme.font_body,
            size=11,
            color=theme.rgb("muted"),
        )
