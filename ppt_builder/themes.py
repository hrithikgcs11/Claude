"""Color palettes and typography for consulting-style decks."""

from dataclasses import dataclass, field
from typing import Dict, List

from pptx.dml.color import RGBColor


def hex_to_rgb(value: str) -> RGBColor:
    value = value.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


@dataclass
class Theme:
    name: str
    primary: str          # heading / accent bar
    secondary: str        # supporting accent
    accent: str           # highlights, callouts
    dark: str             # body text
    muted: str            # subtle text, captions
    light: str            # page background panels
    background: str       # slide background
    chart_palette: List[str] = field(default_factory=list)
    font_heading: str = "Calibri"
    font_body: str = "Calibri"

    def rgb(self, key: str) -> RGBColor:
        return hex_to_rgb(getattr(self, key))

    def chart_rgb(self, index: int) -> RGBColor:
        return hex_to_rgb(self.chart_palette[index % len(self.chart_palette)])


THEMES: Dict[str, Theme] = {
    "navy": Theme(
        name="navy",
        primary="#0B2545",
        secondary="#13315C",
        accent="#EF8354",
        dark="#1F2933",
        muted="#6B7280",
        light="#EEF2F7",
        background="#FFFFFF",
        chart_palette=["#0B2545", "#13315C", "#8DA9C4", "#EF8354", "#134074", "#A4B8C4"],
    ),
    "consulting": Theme(
        name="consulting",
        primary="#1B365D",
        secondary="#2E5984",
        accent="#E87722",
        dark="#212529",
        muted="#6C757D",
        light="#F1F3F5",
        background="#FFFFFF",
        chart_palette=["#1B365D", "#2E5984", "#6497B1", "#B3CDE0", "#E87722", "#F4A261"],
    ),
    "emerald": Theme(
        name="emerald",
        primary="#0F4C3A",
        secondary="#2E7D32",
        accent="#F4A300",
        dark="#1F2933",
        muted="#6B7280",
        light="#ECF5EF",
        background="#FFFFFF",
        chart_palette=["#0F4C3A", "#2E7D32", "#74B49B", "#A7D7C5", "#F4A300", "#D68C45"],
    ),
    "mono": Theme(
        name="mono",
        primary="#111111",
        secondary="#333333",
        accent="#D64545",
        dark="#1F2933",
        muted="#6B7280",
        light="#F2F2F2",
        background="#FFFFFF",
        chart_palette=["#111111", "#333333", "#555555", "#888888", "#BBBBBB", "#D64545"],
    ),
}


def get_theme(name: str = "consulting") -> Theme:
    if name not in THEMES:
        raise ValueError(f"Unknown theme '{name}'. Available: {sorted(THEMES)}")
    return THEMES[name]
