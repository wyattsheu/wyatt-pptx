"""wyatt-pptx kit: themed, native, editable slides from a short build script."""
from .deck import Box, Deck
from .theme import THEMES, Theme

__all__ = ["Deck", "Box", "Theme", "THEMES"]
__version__ = "0.2.0"
