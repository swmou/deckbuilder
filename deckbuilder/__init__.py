"""deckbuilder — thin python-pptx wrapper with takeaway-driven slide helpers.

Public API:
    from deckbuilder import Deck, charts, theme
"""
from .deck import Deck
from . import charts
from . import theme

__all__ = ["Deck", "charts", "theme"]
