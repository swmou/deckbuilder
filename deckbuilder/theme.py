"""Central visual theme registry.

A Theme bundles a palette, fonts, type sizes, and geometry. Pick one by name and
everything (deck helpers + chart helpers) references it. Switch the whole look of a
deck by changing a single line:

    from deckbuilder import theme
    theme.use("state_farm")     # or "onyx", "atelier", "nordic"

Add your own by appending to THEMES.
"""
from dataclasses import dataclass
from pptx.util import Pt
from pptx.dml.color import RGBColor


def hex_to_rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h.lstrip("#"))


_INSTALLED_CACHE = None


def _installed_fonts():
    """Lowercased set of font family names available on this machine. Uses
    matplotlib's font manager (already a dependency, cross-platform). Cached."""
    global _INSTALLED_CACHE
    if _INSTALLED_CACHE is None:
        try:
            from matplotlib import font_manager
            _INSTALLED_CACHE = {
                f.name.lower() for f in font_manager.fontManager.ttflist
            }
        except Exception:
            _INSTALLED_CACHE = set()
    return _INSTALLED_CACHE


@dataclass
class Theme:
    name: str
    # palette (hex, no #)
    primary: str        # dominant, 60-70% weight (title/section slide backgrounds)
    secondary: str      # supporting tone
    accent: str         # sharp accent, used sparingly for the one thing that matters
    ink: str            # body text color on content slides
    muted: str          # captions, sources, footnotes
    bg: str             # content-slide background
    dark_content: bool = False   # True = content slides are dark (Onyx)
    on_dark: str = "FFFFFF"      # text on the primary/dark background
    on_dark_muted: str = None    # muted text on dark; defaults to secondary
    # typography
    header_font: str = "Georgia"
    body_font: str = "Calibri"
    header_fallbacks: tuple = ()   # tried in order if header_font isn't installed
    body_fallbacks: tuple = ()     # tried in order if body_font isn't installed
    size_title: int = 40
    size_section: int = 22
    size_body: int = 15
    size_caption: int = 11
    size_stat: int = 66
    # geometry (inches)
    slide_w: float = 13.333
    slide_h: float = 7.5
    margin: float = 0.5
    gap: float = 0.4

    def __post_init__(self):
        if self.on_dark_muted is None:
            self.on_dark_muted = self.secondary

    def _resolve(self, primary, fallbacks):
        """Return the first installed font from [primary, *fallbacks]. If none are
        detected, return `primary` anyway so the .pptx still names the intended font
        (correct on machines that DO have it, e.g. a State Farm-managed laptop)."""
        candidates = [primary, *fallbacks]
        installed = _installed_fonts()
        for name in candidates:
            if name.lower() in installed:
                return name
        return primary

    @property
    def resolved_header(self):
        return self._resolve(self.header_font, self.header_fallbacks)

    @property
    def resolved_body(self):
        return self._resolve(self.body_font, self.body_fallbacks)

    @property
    def mpl(self):
        """matplotlib-friendly hex (with #) for chart code."""
        return {
            "primary": f"#{self.primary}",
            "secondary": f"#{self.secondary}",
            "accent": f"#{self.accent}",
            "ink": f"#{self.ink}",
            "muted": f"#{self.muted}",
            "bg": f"#{self.bg}",
        }


# --- Theme registry ----------------------------------------------------------
THEMES = {
    # State Farm: navy-dominant with the brand red as the sharp accent. Red is the
    # logo color but full-red slides fatigue an exec audience, so red carries the
    # one figure that matters while corporate navy anchors the deck.
    "state_farm": Theme(
        name="State Farm",
        primary="1B2A4A",     # deep corporate navy (dominant)
        secondary="A8B6CE",   # cool steel blue (support)
        accent="ED1D24",      # State Farm red (official) - accent only
        ink="1A1A1A",
        muted="6B7280",
        bg="FFFFFF",
        on_dark_muted="C7D0E0",
        # Mecherle Sans is State Farm's proprietary typeface (Regular + Semi Bold).
        # It's licensed/installed only on State Farm-managed machines, so we name it
        # first and fall back to a humanist-sans look-alike everywhere else. Segoe UI
        # is the closest widely-installed match (Office default on Windows).
        header_font="Mecherle Sans Semi Bold",
        header_fallbacks=("Mecherle Sans", "Segoe UI Semibold", "Segoe UI",
                          "Frutiger", "Arial"),
        body_font="Mecherle Sans",
        body_fallbacks=("Segoe UI", "Frutiger", "Calibri", "Arial"),
    ),

    # Onyx: premium dark-throughout. Charcoal base, warm gold accent, restrained.
    "onyx": Theme(
        name="Onyx",
        primary="1C1C1E",     # near-black charcoal
        secondary="48484A",   # graphite
        accent="C9A227",      # muted gold
        ink="EDEDED",         # light ink: Onyx content slides are dark
        muted="9A9A9E",
        bg="161618",          # dark content background
        dark_content=True,
        on_dark="F5F5F2",
        on_dark_muted="B8B8BC",
        header_font="Palatino",
        body_font="Calibri Light",
        size_title=42,
    ),

    # Atelier: soft, editorial, light. Ink navy + warm clay accent on near-white.
    "atelier": Theme(
        name="Atelier",
        primary="2D3142",     # ink navy (dark slides)
        secondary="BFC0C0",   # soft gray
        accent="C96F4A",      # warm clay / terracotta
        ink="2D3142",
        muted="8A8D98",
        bg="FCFCFA",          # near-white (not cream)
        on_dark_muted="C5C6CB",
        header_font="Cambria",
        body_font="Calibri",
    ),

    # Nordic: cool, minimal, modern. Slate teal + crisp mint, lots of whitespace.
    "nordic": Theme(
        name="Nordic",
        primary="1F3A3D",     # deep slate teal (dark slides)
        secondary="9DB4B5",   # muted seafoam
        accent="3DD6A0",      # crisp mint (the accent that pops)
        ink="1B2B2C",
        muted="76898A",
        bg="FFFFFF",
        on_dark_muted="BCD1D2",
        header_font="Trebuchet MS",
        body_font="Calibri",
    ),
}

# Active theme (default). Mutated by use().
ACTIVE = THEMES["state_farm"]


def use(name: str) -> Theme:
    """Set the active theme by key and return it."""
    global ACTIVE
    if name not in THEMES:
        raise KeyError(f"Unknown theme {name!r}. Options: {', '.join(THEMES)}")
    ACTIVE = THEMES[name]
    return ACTIVE


def current() -> Theme:
    return ACTIVE
