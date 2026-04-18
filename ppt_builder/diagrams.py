"""Diagram primitives — process flows, 2x2 matrices, SWOT, timelines, pyramids, funnels, RACI, Venn."""

from __future__ import annotations

from typing import List, Optional, Sequence

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

from ._primitives import (
    add_rect,
    add_text,
    set_line,
    set_solid_fill,
)
from .themes import Theme


# ---------- Process flow (chevrons) -------------------------------------------------
def add_process_flow(slide, x, y, w, h, steps: Sequence[dict], *, theme: Theme):
    n = len(steps)
    if n == 0:
        return
    gap = Emu(91440)
    chev_w = Emu((w - gap * (n - 1)) // n)
    palette = [theme.rgb("primary"), theme.rgb("secondary")]
    for i, step in enumerate(steps):
        cx = x + (chev_w + gap) * i
        color = palette[i % 2] if not step.get("highlight") else theme.rgb("accent")
        shape = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, cx, y, chev_w, h)
        shape.shadow.inherit = False
        set_solid_fill(shape, color)
        set_line(shape, None)
        title = step.get("title", "")
        sub = step.get("sub", "")
        label = f"{title}\n{sub}" if sub else title
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Emu(182880)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = title
        run.font.name = theme.font_heading
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = theme.rgb("background")
        if sub:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = sub
            r2.font.size = Pt(10)
            r2.font.color.rgb = theme.rgb("background")
            r2.font.name = theme.font_body


# ---------- 2x2 matrix --------------------------------------------------------------
def add_matrix_2x2(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    x_axis: str = "Impact \u2192",
    y_axis: str = "Effort \u2191",
    quadrants: Optional[Sequence[dict]] = None,
):
    """quadrants order: TL, TR, BL, BR — each dict: {title, items: [..]}"""
    quadrants = quadrants or []
    axis_pad = Emu(457200)
    box_x = x + axis_pad
    box_y = y
    box_w = w - axis_pad
    box_h = h - axis_pad
    add_rect(slide, box_x, box_y, box_w, box_h, fill=theme.rgb("background"), line=theme.rgb("muted"), line_width=1.0)
    mid_x = box_x + box_w // 2
    mid_y = box_y + box_h // 2
    add_rect(slide, mid_x, box_y, Emu(9144), box_h, fill=theme.rgb("muted"), line=None)
    add_rect(slide, box_x, mid_y, box_w, Emu(9144), fill=theme.rgb("muted"), line=None)

    quad_fills = [theme.rgb("light")] * 4
    quad_boxes = [
        (box_x, box_y, box_w // 2, box_h // 2),                          # TL
        (mid_x, box_y, box_w // 2, box_h // 2),                          # TR
        (box_x, mid_y, box_w // 2, box_h // 2),                          # BL
        (mid_x, mid_y, box_w // 2, box_h // 2),                          # BR
    ]
    for i, (qx, qy, qw, qh) in enumerate(quad_boxes):
        if i >= len(quadrants):
            break
        q = quadrants[i]
        add_rect(slide, qx, qy, qw, qh, fill=quad_fills[i], line=None)
        pad = Emu(137160)
        add_text(
            slide,
            qx + pad,
            qy + pad,
            qw - pad * 2,
            Emu(320000),
            q.get("title", ""),
            font=theme.font_heading,
            size=12,
            bold=True,
            color=theme.rgb("primary"),
        )
        items = q.get("items") or []
        if items:
            from ._primitives import add_bullets
            add_bullets(
                slide,
                qx + pad,
                qy + Emu(430000),
                qw - pad * 2,
                qh - Emu(430000),
                items,
                theme=theme,
                size=10,
            )
        # re-draw divider lines above quadrant fills
        add_rect(slide, mid_x, box_y, Emu(9144), box_h, fill=theme.rgb("muted"), line=None)
        add_rect(slide, box_x, mid_y, box_w, Emu(9144), fill=theme.rgb("muted"), line=None)

    # Axes
    add_text(
        slide,
        x,
        box_y,
        axis_pad,
        box_h,
        y_axis,
        font=theme.font_body,
        size=10,
        bold=True,
        color=theme.rgb("muted"),
        align="center",
        anchor="middle",
    )
    add_text(
        slide,
        box_x,
        y + h - axis_pad + Emu(45720),
        box_w,
        axis_pad - Emu(45720),
        x_axis,
        font=theme.font_body,
        size=10,
        bold=True,
        color=theme.rgb("muted"),
        align="center",
        anchor="top",
    )


# ---------- SWOT --------------------------------------------------------------------
def add_swot(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    strengths: Sequence[str],
    weaknesses: Sequence[str],
    opportunities: Sequence[str],
    threats: Sequence[str],
):
    cells = [
        ("Strengths", strengths, "#2E7D32"),
        ("Weaknesses", weaknesses, "#C62828"),
        ("Opportunities", opportunities, "#1565C0"),
        ("Threats", threats, "#EF6C00"),
    ]
    gap = Emu(91440)
    cell_w = Emu((w - gap) // 2)
    cell_h = Emu((h - gap) // 2)
    positions = [
        (x, y),
        (x + cell_w + gap, y),
        (x, y + cell_h + gap),
        (x + cell_w + gap, y + cell_h + gap),
    ]
    from ._primitives import hex_rgb, add_bullets
    for (title, items, color), (cx, cy) in zip(cells, positions):
        add_rect(slide, cx, cy, cell_w, cell_h, fill=theme.rgb("light"), line=None)
        add_rect(slide, cx, cy, cell_w, Emu(68580), fill=hex_rgb(color), line=None)
        add_text(
            slide,
            cx + Emu(160020),
            cy + Emu(91440),
            cell_w - Emu(320040),
            Emu(380000),
            title,
            font=theme.font_heading,
            size=13,
            bold=True,
            color=hex_rgb(color),
        )
        add_bullets(
            slide,
            cx + Emu(160020),
            cy + Emu(480000),
            cell_w - Emu(320040),
            cell_h - Emu(550000),
            items,
            theme=theme,
            size=11,
        )


# ---------- Timeline (milestones on a baseline) -------------------------------------
def add_timeline(slide, x, y, w, h, milestones: Sequence[dict], *, theme: Theme):
    if not milestones:
        return
    line_y = y + h // 2
    add_rect(slide, x, line_y - Emu(9144), w, Emu(18288), fill=theme.rgb("secondary"), line=None)
    n = len(milestones)
    step = w // max(n - 1, 1) if n > 1 else 0
    for i, m in enumerate(milestones):
        cx = x + step * i if n > 1 else x + w // 2
        dot_r = Emu(182880)
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx - dot_r, line_y - dot_r, dot_r * 2, dot_r * 2)
        dot.shadow.inherit = False
        set_solid_fill(dot, theme.rgb("accent"))
        set_line(dot, theme.rgb("background"), 2.0)
        date_txt = m.get("date", "")
        title_txt = m.get("title", "")
        detail_txt = m.get("detail", "")
        above = i % 2 == 0
        label_h = Emu(1000000)
        label_w = Emu(2000000)
        if above:
            ly = line_y - dot_r - label_h - Emu(45720)
        else:
            ly = line_y + dot_r + Emu(45720)
        lx = cx - label_w // 2
        add_text(
            slide,
            lx,
            ly,
            label_w,
            Emu(280000),
            date_txt,
            font=theme.font_body,
            size=10,
            bold=True,
            color=theme.rgb("accent"),
            align="center",
        )
        add_text(
            slide,
            lx,
            ly + Emu(260000),
            label_w,
            Emu(320000),
            title_txt,
            font=theme.font_heading,
            size=12,
            bold=True,
            color=theme.rgb("primary"),
            align="center",
        )
        if detail_txt:
            add_text(
                slide,
                lx,
                ly + Emu(560000),
                label_w,
                Emu(400000),
                detail_txt,
                font=theme.font_body,
                size=9,
                color=theme.rgb("dark"),
                align="center",
                line_spacing=1.15,
            )


# ---------- Pyramid -----------------------------------------------------------------
def add_pyramid(slide, x, y, w, h, tiers: Sequence[dict], *, theme: Theme):
    n = len(tiers)
    if n == 0:
        return
    tier_h = Emu(h // n)
    max_w = w
    min_w = int(w * 0.35)
    palette = [theme.rgb("primary"), theme.rgb("secondary"), theme.rgb("accent"), theme.rgb("muted")]
    for i, tier in enumerate(tiers):
        scale = min_w + (max_w - min_w) * (i / max(n - 1, 1))
        tw = int(scale)
        tx = x + (w - tw) // 2
        ty = y + tier_h * i
        add_rect(slide, tx, ty, tw, tier_h - Emu(36576), fill=palette[i % len(palette)], line=None)
        add_text(
            slide,
            tx,
            ty,
            tw,
            tier_h - Emu(36576),
            tier.get("label", ""),
            font=theme.font_heading,
            size=13,
            bold=True,
            color=theme.rgb("background"),
            align="center",
            anchor="middle",
        )
        detail = tier.get("detail")
        if detail:
            add_text(
                slide,
                x + tw + (w - tw) // 2 + Emu(91440),
                ty,
                w - tw - (w - tw) // 2,
                tier_h,
                detail,
                font=theme.font_body,
                size=10,
                color=theme.rgb("dark"),
                anchor="middle",
            )


# ---------- Funnel ------------------------------------------------------------------
def add_funnel(slide, x, y, w, h, stages: Sequence[dict], *, theme: Theme):
    n = len(stages)
    if n == 0:
        return
    stage_h = Emu(h // n)
    max_w = w
    min_w = int(w * 0.35)
    palette = [theme.rgb("primary"), theme.rgb("secondary"), theme.rgb("accent"), theme.rgb("muted"), theme.rgb("dark")]
    for i, st in enumerate(stages):
        scale = max_w - (max_w - min_w) * (i / max(n - 1, 1))
        tw = int(scale)
        tx = x + (w - tw) // 2
        ty = y + stage_h * i
        add_rect(slide, tx, ty, tw, stage_h - Emu(36576), fill=palette[i % len(palette)], line=None)
        label = st.get("label", "")
        value = st.get("value", "")
        text = f"{label}  \u2014  {value}" if value else label
        add_text(
            slide,
            tx,
            ty,
            tw,
            stage_h - Emu(36576),
            text,
            font=theme.font_heading,
            size=12,
            bold=True,
            color=theme.rgb("background"),
            align="center",
            anchor="middle",
        )


# ---------- RACI --------------------------------------------------------------------
def add_raci(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    activities: Sequence[str],
    roles: Sequence[str],
    assignments: Sequence[Sequence[str]],
):
    """assignments[i][j] contains one of '', 'R', 'A', 'C', 'I' (or comma combos)."""
    headers = ["Activity", *roles]
    rows = []
    for i, act in enumerate(activities):
        row = [act]
        for j in range(len(roles)):
            val = assignments[i][j] if i < len(assignments) and j < len(assignments[i]) else ""
            row.append(val)
        rows.append(row)
    from .components import add_table
    add_table(slide, x, y, w, h, headers, rows, theme=theme, first_col_bold=True, font_size=11)


# ---------- Venn (2 or 3 circles) ---------------------------------------------------
def add_venn(slide, x, y, w, h, labels: Sequence[str], *, theme: Theme):
    n = len(labels)
    if n not in (2, 3):
        raise ValueError("Venn supports 2 or 3 labels")
    palette = [theme.rgb("primary"), theme.rgb("accent"), theme.rgb("secondary")]
    radius = int(min(w, h) * 0.32)
    cx = x + w // 2
    cy = y + h // 2
    if n == 2:
        offsets = [(-int(radius * 0.55), 0), (int(radius * 0.55), 0)]
    else:
        offsets = [
            (0, -int(radius * 0.55)),
            (-int(radius * 0.55), int(radius * 0.35)),
            (int(radius * 0.55), int(radius * 0.35)),
        ]
    for i, (dx, dy) in enumerate(offsets):
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx + dx - radius, cy + dy - radius, radius * 2, radius * 2)
        oval.shadow.inherit = False
        set_solid_fill(oval, palette[i])
        set_line(oval, None)
        oval.fill.fore_color.rgb = palette[i]
        # Transparency — python-pptx doesn't expose alpha directly; rely on visual overlap with distinct colors
    for i, (dx, dy) in enumerate(offsets):
        add_text(
            slide,
            cx + dx - radius,
            cy + dy - Emu(160020),
            radius * 2,
            Emu(340000),
            labels[i],
            font=theme.font_heading,
            size=12,
            bold=True,
            color=theme.rgb("background"),
            align="center",
            anchor="middle",
        )


# ---------- Gantt-style bar timeline -----------------------------------------------
def add_gantt(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    phases: Sequence[dict],
    weeks: int = 12,
):
    """phases: [{name, start_week, duration_weeks, owner?}]"""
    label_w = Emu(2600000)
    grid_x = x + label_w
    grid_w = w - label_w
    header_h = Emu(380000)
    rows = len(phases)
    row_h = Emu((h - header_h) // max(rows, 1))

    # Week header
    week_w = grid_w // weeks
    add_rect(slide, grid_x, y, grid_w, header_h, fill=theme.rgb("primary"), line=None)
    for wk in range(weeks):
        add_text(
            slide,
            grid_x + week_w * wk,
            y,
            week_w,
            header_h,
            f"W{wk + 1}",
            font=theme.font_body,
            size=9,
            bold=True,
            color=theme.rgb("background"),
            align="center",
            anchor="middle",
        )

    # Row labels and bars
    palette = [theme.rgb("secondary"), theme.rgb("accent"), theme.rgb("primary")]
    for i, ph in enumerate(phases):
        row_y = y + header_h + row_h * i
        add_rect(slide, x, row_y, label_w, row_h, fill=theme.rgb("light") if i % 2 == 0 else theme.rgb("background"), line=None)
        label = ph.get("name", "")
        owner = ph.get("owner")
        text = f"{label}\n{owner}" if owner else label
        add_text(
            slide,
            x + Emu(91440),
            row_y,
            label_w - Emu(182880),
            row_h,
            text,
            font=theme.font_body,
            size=10,
            bold=True,
            color=theme.rgb("dark"),
            anchor="middle",
        )
        add_rect(slide, grid_x, row_y, grid_w, row_h, fill=theme.rgb("light") if i % 2 == 0 else theme.rgb("background"), line=None)
        # grid lines
        for wk in range(weeks):
            add_rect(slide, grid_x + week_w * wk, row_y, Emu(9144), row_h, fill=theme.rgb("muted"), line=None)
        start = max(0, int(ph.get("start_week", 1)) - 1)
        dur = max(1, int(ph.get("duration_weeks", 1)))
        bar_x = grid_x + week_w * start + Emu(36576)
        bar_w = week_w * dur - Emu(73152)
        bar_y = row_y + row_h // 4
        bar_h = row_h // 2
        add_rect(slide, bar_x, bar_y, bar_w, bar_h, fill=palette[i % len(palette)], line=None)
        milestone = ph.get("milestone")
        if milestone:
            add_text(
                slide,
                bar_x,
                bar_y,
                bar_w,
                bar_h,
                milestone,
                font=theme.font_body,
                size=9,
                bold=True,
                color=theme.rgb("background"),
                align="center",
                anchor="middle",
            )


# ---------- Roadmap (swimlanes) -----------------------------------------------------
def add_roadmap(
    slide,
    x,
    y,
    w,
    h,
    *,
    theme: Theme,
    lanes: Sequence[dict],
    phases: Sequence[str],
):
    """lanes: [{title, items: [{phase_index, label}]}]"""
    label_w = Emu(2400000)
    header_h = Emu(380000)
    grid_x = x + label_w
    grid_w = w - label_w
    phase_w = grid_w // max(len(phases), 1)
    rows = len(lanes)
    row_h = Emu((h - header_h) // max(rows, 1))

    add_rect(slide, grid_x, y, grid_w, header_h, fill=theme.rgb("primary"), line=None)
    for i, ph in enumerate(phases):
        add_text(
            slide,
            grid_x + phase_w * i,
            y,
            phase_w,
            header_h,
            ph,
            font=theme.font_heading,
            size=11,
            bold=True,
            color=theme.rgb("background"),
            align="center",
            anchor="middle",
        )

    palette = [theme.rgb("secondary"), theme.rgb("accent"), theme.rgb("primary"), theme.rgb("muted")]
    for ri, lane in enumerate(lanes):
        ry = y + header_h + row_h * ri
        add_rect(slide, x, ry, label_w, row_h, fill=theme.rgb("light") if ri % 2 == 0 else theme.rgb("background"), line=None)
        add_text(
            slide,
            x + Emu(91440),
            ry,
            label_w - Emu(182880),
            row_h,
            lane.get("title", ""),
            font=theme.font_heading,
            size=11,
            bold=True,
            color=theme.rgb("primary"),
            anchor="middle",
        )
        add_rect(slide, grid_x, ry, grid_w, row_h, fill=theme.rgb("light") if ri % 2 == 0 else theme.rgb("background"), line=None)
        for i in range(len(phases)):
            add_rect(slide, grid_x + phase_w * i, ry, Emu(9144), row_h, fill=theme.rgb("muted"), line=None)
        for item in lane.get("items") or []:
            pi = int(item.get("phase_index", 0))
            bx = grid_x + phase_w * pi + Emu(91440)
            bw = phase_w - Emu(182880)
            bh = row_h - Emu(160020)
            by = ry + Emu(80000)
            add_rect(slide, bx, by, bw, bh, fill=palette[ri % len(palette)], line=None)
            add_text(
                slide,
                bx,
                by,
                bw,
                bh,
                item.get("label", ""),
                font=theme.font_body,
                size=10,
                bold=True,
                color=theme.rgb("background"),
                align="center",
                anchor="middle",
            )
