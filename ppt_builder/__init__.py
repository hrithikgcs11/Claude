"""Consulting-style PowerPoint builder.

Typical usage:

    from ppt_builder import Deck

    deck = Deck(title="Project Atlas", client="ACME", subtitle="Kick-off")
    deck.cover()
    deck.section_divider("Objective")
    deck.content(title="Objective", bullets=["..."])
    deck.save("atlas.pptx")
"""

from .builder import Deck
from .themes import THEMES, Theme

__all__ = ["Deck", "THEMES", "Theme"]
__version__ = "0.1.0"
