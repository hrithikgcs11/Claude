"""High-level Deck API wrapping slide layouts, components, and diagrams."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, Optional, Sequence, Union

from pptx import Presentation
from pptx.util import Emu, Pt

from . import components as C
from . import diagrams as D
from ._primitives import (
    CONTENT_BOTTOM,
    CONTENT_TOP,
    FOOTER_TOP,
    MARGIN_TOP,
    MARGIN_X,
    SLIDE_H,
    SLIDE_W,
    add_accent_bar,
    add_bullets,
    add_page_footer,
    add_rect,
    add_text,
)
from .themes import THEMES, Theme, get_theme


BLANK_LAYOUT_INDEX = 6  # Blank layout for 16:9 default template


class Deck:
    """High-level PPT builder for consulting decks.

    Every slide method returns the slide object so you can stack additional
    custom shapes if needed.
    """

    def __init__(
        self,
        title: str,
        *,
        subtitle: str = "",
        client: str = "",
        author: str = "",
        date: str = "",
        theme: Union[str, Theme] = "consulting",
        footer: Optional[str] = None,
    ):
        self.title = title
        self.subtitle = subtitle
        self.client = client
        self.author = author
        self.date = date
        self.theme: Theme = theme if isinstance(theme, Theme) else get_theme(theme)
        self.footer = footer or " / ".join(s for s in [client, title] if s)
        self.prs = Presentation()
        self.prs.slide_width = SLIDE_W
        self.prs.slide_height = SLIDE_H
        self._slides = []

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------
    def _blank_slide(self, with_footer: bool = True, with_bg: bool = True):
        layout = self.prs.slide_layouts[BLANK_LAYOUT_INDEX]
        slide = self.prs.slides.add_slide(layout)
        if with_bg:
            add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=self.theme.rgb("background"), line=None)
        self._slides.append(slide)
        page_num = len(self._slides)
        if with_footer and page_num > 1:
            add_page_footer(slide, self.theme, self.footer, page_num=page_num - 1)
        return slide

    def _title_block(self, slide, title: str, eyebrow: Optional[str] = None):
        if eyebrow:
            add_text(
                slide,
                MARGIN_X,
                Emu(457200),
                Emu(10000000),
                Emu(300000),
                eyebrow.upper(),
                font=self.theme.font_body,
                size=10,
                bold=True,
                color=self.theme.rgb("accent"),
            )
        add_text(
            slide,
            MARGIN_X,
            Emu(685800),
            Emu(11000000),
            Emu(520000),
            title,
            font=self.theme.font_heading,
            size=26,
            bold=True,
            color=self.theme.rgb("primary"),
        )
        add_accent_bar(slide, self.theme)

    # ------------------------------------------------------------------
    # Structural slides
    # ------------------------------------------------------------------
    def cover(
        self,
        *,
        title: Optional[str] = None,
        subtitle: Optional[str] = None,
        client: Optional[str] = None,
        date: Optional[str] = None,
        author: Optional[str] = None,
    ):
        slide = self._blank_slide(with_footer=False, with_bg=False)
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=self.theme.rgb("primary"), line=None)
        add_rect(slide, 0, Emu(5200000), SLIDE_W, Emu(27432), fill=self.theme.rgb("accent"), line=None)
        add_rect(slide, Emu(0), Emu(0), Emu(228600), SLIDE_H, fill=self.theme.rgb("accent"), line=None)

        client_label = client or self.client
        if client_label:
            add_text(
                slide,
                Emu(685800),
                Emu(2200000),
                Emu(10000000),
                Emu(400000),
                client_label.upper(),
                font=self.theme.font_body,
                size=12,
                bold=True,
                color=self.theme.rgb("accent"),
            )
        add_text(
            slide,
            Emu(685800),
            Emu(2600000),
            Emu(11000000),
            Emu(1200000),
            title or self.title,
            font=self.theme.font_heading,
            size=44,
            bold=True,
            color=self.theme.rgb("background"),
        )
        sub = subtitle if subtitle is not None else self.subtitle
        if sub:
            add_text(
                slide,
                Emu(685800),
                Emu(3800000),
                Emu(11000000),
                Emu(700000),
                sub,
                font=self.theme.font_body,
                size=20,
                color=self.theme.rgb("background"),
            )
        meta_parts = []
        if author or self.author:
            meta_parts.append(author or self.author)
        if date or self.date:
            meta_parts.append(date or self.date)
        if meta_parts:
            add_text(
                slide,
                Emu(685800),
                Emu(5500000),
                Emu(10000000),
                Emu(400000),
                "  \u00B7  ".join(meta_parts),
                font=self.theme.font_body,
                size=12,
                color=self.theme.rgb("background"),
            )
        return slide

    def section_divider(self, title: str, *, subtitle: str = "", number: Optional[int] = None):
        slide = self._blank_slide(with_footer=False, with_bg=False)
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=self.theme.rgb("primary"), line=None)
        add_rect(slide, MARGIN_X, Emu(2800000), Emu(457200), Emu(68580), fill=self.theme.rgb("accent"), line=None)
        if number is not None:
            add_text(
                slide,
                MARGIN_X,
                Emu(2000000),
                Emu(3000000),
                Emu(800000),
                f"{number:02d}",
                font=self.theme.font_heading,
                size=56,
                bold=True,
                color=self.theme.rgb("accent"),
            )
        add_text(
            slide,
            MARGIN_X,
            Emu(3050000),
            Emu(11000000),
            Emu(900000),
            title,
            font=self.theme.font_heading,
            size=36,
            bold=True,
            color=self.theme.rgb("background"),
        )
        if subtitle:
            add_text(
                slide,
                MARGIN_X,
                Emu(3950000),
                Emu(11000000),
                Emu(700000),
                subtitle,
                font=self.theme.font_body,
                size=16,
                color=self.theme.rgb("background"),
            )
        return slide

    def agenda(self, items: Sequence[str], *, title: str = "Agenda"):
        slide = self._blank_slide()
        self._title_block(slide, title)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        n = len(items)
        gap = Emu(91440)
        row_h = Emu((body_h - gap * (n - 1)) // max(n, 1))
        for i, item in enumerate(items):
            y = body_y + (row_h + gap) * i
            add_rect(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, row_h, fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, y, Emu(68580), row_h, fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(182880),
                y,
                Emu(1000000),
                row_h,
                f"{i + 1:02d}",
                font=self.theme.font_heading,
                size=22,
                bold=True,
                color=self.theme.rgb("accent"),
                anchor="middle",
            )
            add_text(
                slide,
                MARGIN_X + Emu(1200000),
                y,
                SLIDE_W - MARGIN_X * 2 - Emu(1400000),
                row_h,
                item,
                font=self.theme.font_heading,
                size=18,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
        return slide

    def closing(self, *, message: str = "Thank you", contact: Optional[str] = None):
        slide = self._blank_slide(with_footer=False, with_bg=False)
        add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=self.theme.rgb("primary"), line=None)
        add_rect(slide, 0, Emu(SLIDE_H - Emu(27432)), SLIDE_W, Emu(27432), fill=self.theme.rgb("accent"), line=None)
        add_text(
            slide,
            MARGIN_X,
            Emu(2800000),
            SLIDE_W - MARGIN_X * 2,
            Emu(1200000),
            message,
            font=self.theme.font_heading,
            size=60,
            bold=True,
            color=self.theme.rgb("background"),
            align="center",
        )
        if contact:
            add_text(
                slide,
                MARGIN_X,
                Emu(4400000),
                SLIDE_W - MARGIN_X * 2,
                Emu(500000),
                contact,
                font=self.theme.font_body,
                size=16,
                color=self.theme.rgb("background"),
                align="center",
            )
        return slide

    # ------------------------------------------------------------------
    # Content slides
    # ------------------------------------------------------------------
    def content(
        self,
        *,
        title: str,
        eyebrow: Optional[str] = None,
        bullets: Optional[Sequence[str]] = None,
        body: Optional[str] = None,
        key_message: Optional[str] = None,
    ):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(
                slide,
                MARGIN_X,
                body_y,
                SLIDE_W - MARGIN_X * 2,
                Emu(600000),
                fill=self.theme.rgb("light"),
                line=None,
            )
            add_rect(slide, MARGIN_X, body_y, Emu(68580), Emu(600000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                body_y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(600000),
                key_message,
                font=self.theme.font_heading,
                size=14,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            body_y += Emu(760000)
            body_h -= Emu(760000)
        if bullets:
            add_bullets(
                slide,
                MARGIN_X,
                body_y,
                SLIDE_W - MARGIN_X * 2,
                body_h,
                bullets,
                theme=self.theme,
                size=16,
            )
        elif body:
            add_text(
                slide,
                MARGIN_X,
                body_y,
                SLIDE_W - MARGIN_X * 2,
                body_h,
                body,
                font=self.theme.font_body,
                size=15,
                color=self.theme.rgb("dark"),
                line_spacing=1.35,
            )
        return slide

    def two_column(
        self,
        *,
        title: str,
        eyebrow: Optional[str] = None,
        left: dict,
        right: dict,
        key_message: Optional[str] = None,
    ):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(slide, MARGIN_X, body_y, SLIDE_W - MARGIN_X * 2, Emu(560000), fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, body_y, Emu(68580), Emu(560000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                body_y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(560000),
                key_message,
                font=self.theme.font_heading,
                size=13,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            body_y += Emu(700000)
            body_h -= Emu(700000)
        C.add_columns(
            slide,
            MARGIN_X,
            body_y,
            SLIDE_W - MARGIN_X * 2,
            body_h,
            [left, right],
            theme=self.theme,
        )
        return slide

    def three_column(
        self,
        *,
        title: str,
        eyebrow: Optional[str] = None,
        columns: Sequence[dict],
        key_message: Optional[str] = None,
    ):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(slide, MARGIN_X, body_y, SLIDE_W - MARGIN_X * 2, Emu(560000), fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, body_y, Emu(68580), Emu(560000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                body_y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(560000),
                key_message,
                font=self.theme.font_heading,
                size=13,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            body_y += Emu(700000)
            body_h -= Emu(700000)
        C.add_columns(slide, MARGIN_X, body_y, SLIDE_W - MARGIN_X * 2, body_h, columns, theme=self.theme)
        return slide

    def kpi_dashboard(
        self,
        *,
        title: str,
        kpis: Sequence[dict],
        commentary: Optional[Sequence[str]] = None,
        eyebrow: Optional[str] = None,
    ):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        kpi_h = Emu(1500000)
        C.add_kpi_cards(slide, MARGIN_X, body_y, SLIDE_W - MARGIN_X * 2, kpi_h, kpis, theme=self.theme)
        if commentary:
            cy = body_y + kpi_h + Emu(228600)
            ch = body_h - kpi_h - Emu(228600)
            add_text(
                slide,
                MARGIN_X,
                cy,
                SLIDE_W - MARGIN_X * 2,
                Emu(360000),
                "Key takeaways",
                font=self.theme.font_heading,
                size=14,
                bold=True,
                color=self.theme.rgb("primary"),
            )
            add_bullets(
                slide,
                MARGIN_X,
                cy + Emu(400000),
                SLIDE_W - MARGIN_X * 2,
                ch - Emu(400000),
                commentary,
                theme=self.theme,
                size=13,
            )
        return slide

    def table(
        self,
        *,
        title: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        eyebrow: Optional[str] = None,
        key_message: Optional[str] = None,
    ):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(slide, MARGIN_X, body_y, SLIDE_W - MARGIN_X * 2, Emu(560000), fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, body_y, Emu(68580), Emu(560000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                body_y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(560000),
                key_message,
                font=self.theme.font_heading,
                size=13,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            body_y += Emu(700000)
            body_h -= Emu(700000)
        C.add_table(
            slide,
            MARGIN_X,
            body_y,
            SLIDE_W - MARGIN_X * 2,
            body_h,
            headers,
            rows,
            theme=self.theme,
        )
        return slide

    def quote(self, *, title: str, quote: str, attribution: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title)
        body_y = CONTENT_TOP
        body_h = CONTENT_BOTTOM - CONTENT_TOP
        C.add_quote_block(
            slide,
            MARGIN_X,
            body_y + Emu(500000),
            SLIDE_W - MARGIN_X * 2,
            body_h - Emu(1000000),
            theme=self.theme,
            quote=quote,
            attribution=attribution,
        )
        return slide

    # ------------------------------------------------------------------
    # Diagram slides
    # ------------------------------------------------------------------
    def process_flow(self, *, title: str, steps: Sequence[dict], key_message: Optional[str] = None, eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, Emu(520000), fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, y, Emu(68580), Emu(520000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(520000),
                key_message,
                font=self.theme.font_heading,
                size=13,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            y += Emu(640000)
            h -= Emu(640000)
        flow_h = Emu(900000)
        flow_y = y + (h - flow_h) // 2
        D.add_process_flow(slide, MARGIN_X, flow_y, SLIDE_W - MARGIN_X * 2, flow_h, steps, theme=self.theme)
        return slide

    def matrix_2x2(self, *, title: str, x_axis: str, y_axis: str, quadrants: Sequence[dict], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_matrix_2x2(
            slide,
            MARGIN_X,
            y,
            SLIDE_W - MARGIN_X * 2,
            h,
            theme=self.theme,
            x_axis=x_axis,
            y_axis=y_axis,
            quadrants=quadrants,
        )
        return slide

    def swot(self, *, title: str, strengths, weaknesses, opportunities, threats, eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_swot(
            slide,
            MARGIN_X,
            y,
            SLIDE_W - MARGIN_X * 2,
            h,
            theme=self.theme,
            strengths=strengths,
            weaknesses=weaknesses,
            opportunities=opportunities,
            threats=threats,
        )
        return slide

    def timeline(self, *, title: str, milestones: Sequence[dict], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_timeline(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, h, milestones, theme=self.theme)
        return slide

    def pyramid(self, *, title: str, tiers: Sequence[dict], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_pyramid(slide, MARGIN_X + Emu(2000000), y, SLIDE_W - MARGIN_X * 2 - Emu(4000000), h, tiers, theme=self.theme)
        return slide

    def funnel(self, *, title: str, stages: Sequence[dict], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_funnel(slide, MARGIN_X + Emu(1800000), y, SLIDE_W - MARGIN_X * 2 - Emu(3600000), h, stages, theme=self.theme)
        return slide

    def raci(self, *, title: str, activities: Sequence[str], roles: Sequence[str], assignments, eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_raci(
            slide,
            MARGIN_X,
            y,
            SLIDE_W - MARGIN_X * 2,
            h,
            theme=self.theme,
            activities=activities,
            roles=roles,
            assignments=assignments,
        )
        return slide

    def venn(self, *, title: str, labels: Sequence[str], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_venn(slide, MARGIN_X + Emu(2000000), y, SLIDE_W - MARGIN_X * 2 - Emu(4000000), h, labels, theme=self.theme)
        return slide

    def gantt(self, *, title: str, phases: Sequence[dict], weeks: int = 12, eyebrow: Optional[str] = None, key_message: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        if key_message:
            add_rect(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, Emu(520000), fill=self.theme.rgb("light"), line=None)
            add_rect(slide, MARGIN_X, y, Emu(68580), Emu(520000), fill=self.theme.rgb("accent"), line=None)
            add_text(
                slide,
                MARGIN_X + Emu(160020),
                y,
                SLIDE_W - MARGIN_X * 2 - Emu(320040),
                Emu(520000),
                key_message,
                font=self.theme.font_heading,
                size=13,
                bold=True,
                color=self.theme.rgb("primary"),
                anchor="middle",
            )
            y += Emu(640000)
            h -= Emu(640000)
        D.add_gantt(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, h, theme=self.theme, phases=phases, weeks=weeks)
        return slide

    def roadmap(self, *, title: str, lanes: Sequence[dict], phases: Sequence[str], eyebrow: Optional[str] = None):
        slide = self._blank_slide()
        self._title_block(slide, title, eyebrow=eyebrow)
        y = CONTENT_TOP
        h = CONTENT_BOTTOM - CONTENT_TOP
        D.add_roadmap(slide, MARGIN_X, y, SLIDE_W - MARGIN_X * 2, h, theme=self.theme, lanes=lanes, phases=phases)
        return slide

    # ------------------------------------------------------------------
    # Save / generic add
    # ------------------------------------------------------------------
    def add(self, kind: str, **kwargs):
        """Dispatch by slide kind — used by the spec-driven CLI."""
        handler = _KIND_DISPATCH.get(kind)
        if handler is None:
            raise ValueError(f"Unknown slide kind '{kind}'. Known: {sorted(_KIND_DISPATCH)}")
        return handler(self, **kwargs)

    def save(self, path: Union[str, Path]):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(path))
        return path


_KIND_DISPATCH = {
    "cover": Deck.cover,
    "section": Deck.section_divider,
    "divider": Deck.section_divider,
    "agenda": Deck.agenda,
    "content": Deck.content,
    "bullets": Deck.content,
    "two_column": Deck.two_column,
    "three_column": Deck.three_column,
    "kpi": Deck.kpi_dashboard,
    "table": Deck.table,
    "quote": Deck.quote,
    "process_flow": Deck.process_flow,
    "matrix_2x2": Deck.matrix_2x2,
    "swot": Deck.swot,
    "timeline": Deck.timeline,
    "pyramid": Deck.pyramid,
    "funnel": Deck.funnel,
    "raci": Deck.raci,
    "venn": Deck.venn,
    "gantt": Deck.gantt,
    "roadmap": Deck.roadmap,
    "closing": Deck.closing,
}
