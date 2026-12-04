"""
rf_design.py - ResearchFlow visual theme and UI helpers for Streamlit.

Look: "black & white design 1" (black / white / greys only), light and dark.
The earlier teal version is kept beside this file as rf_design.teal.py.

Only streamlit + the standard library. Google Fonts is the only external resource.
Needs Streamlit >= 1.39 for key-based styling (st.container(key=...), st-key-* classes).
On older versions the app still works, but the Next Step card and sidebar
buttons look less polished.

See the usage example at the very end of this file.
"""

from __future__ import annotations

import html
import re
from urllib.parse import quote

import streamlit as st

# --------------------------------------------------------------------------- #
# Palette
# --------------------------------------------------------------------------- #
INK = "#1C1E20"        # black used for active items, buttons, icons (light mode)
INK_DARK = "#000000"
MUTED = "#5C6165"      # secondary text (light mode)
WHITE = "#FFFFFF"
# Charts: one series = CHART_COLOR (cyan, Ko Soe's pick v3.65); several series =
# CHART_GREYS in order (also set as theme.chartCategoricalColors in
# .streamlit/config.toml). In dark mode the chart picture is turned over by
# _DARK_GRID_CSS, so these light-mode values come out as near-white / lighter
# greys on a near-black chart; do NOT give dark-mode colours here.
CHART_COLOR = "#14926E"
CHART_GREYS = ["#1C1E20", "#8E9498", "#5C6165", "#C9CED2"]
# Desktop size (Ko Soe 2026-11-29 22:25: "bigger than needed; 80% zoom looks right").
# On screens wider than SCALE_MAX_PHONE the root text size is SCALE x 16px, so everything
# measured in rem (Streamlit's own widgets and this module) is drawn at 80% - the same
# picture as browser zoom 80%. Phones and narrow windows (<= SCALE_MAX_PHONE) keep 16px
# and look exactly as before. Set SCALE = 1.0 to switch the whole thing off.
SCALE = 0.875   # 14px root. Was 0.8 in v3.61; 2026-11-30 he showed an ordinary web page as "normal": body 14-16px, menu 14px
SCALE_MAX_PHONE = 768   # px; at or below this width nothing is scaled
# Reading floor: a plain 80% would draw Streamlit's normal text at 11.2px. Text is therefore
# never drawn smaller than these sizes (boxes, gaps, icons and headings still shrink to 80%).
# Normal text (14px or more before) stops at TEXT_MIN_PX, small labels (under 14px before) at
# SMALL_MIN_PX. A floor is never larger than the old size, so phones are not touched by it.
# Set both to 0 for an exact 80% picture.
TEXT_MIN_PX = 14
SMALL_MIN_PX = 12


def _rem(px: float) -> str:
    """A px length written in rem (16px = 1rem), so it follows the desktop SCALE."""
    return f"{px / 16:.4f}".rstrip("0").rstrip(".") + "rem"


_PX_RE = re.compile(r"(?<![\w.#])(\d*\.?\d+)px\b")


def px_to_rem(css: str) -> str:
    """Rewrite px lengths in a CSS text as rem so they follow the desktop SCALE.
    Left as they are: the conditions of @media rules (screen widths), hairlines of 3px
    or less (borders, rings) and the 999px pill radius. At 16px root (phones) the result
    is the same size as before, to the dot."""
    def one(m):
        v = float(m.group(1))
        return m.group(0) if v <= 3 or v == 999 else _rem(v)
    parts = re.split(r"(@media[^{]*\{)", css)
    return "".join(part if part.startswith("@media") else _PX_RE.sub(one, part) for part in parts)


_FS_RE = re.compile(r"font-size:\s*(\d*\.?\d+)(px|rem)\b")


def _font_floor(old_px: float) -> float:
    """Smallest size (px) a text of old size old_px may be drawn at. Never above old_px."""
    floor = TEXT_MIN_PX if old_px >= 14 else SMALL_MIN_PX
    return min(floor, old_px)


def floor_fonts(css: str) -> str:
    """Give every font-size in a CSS text its reading floor: `font-size: max(<rem>, <floor>px)`
    where the 80% size would fall under the floor. Run before px_to_rem."""
    if abs(SCALE - 1.0) < 1e-9:
        return css

    def one(m):
        v, unit = float(m.group(1)), m.group(2)
        old_px = v if unit == "px" else v * 16
        floor = _font_floor(old_px)
        if floor <= 0 or old_px * SCALE >= floor - 1e-9:
            return m.group(0)
        # "PX" in capitals on purpose: same unit to the browser, but px_to_rem leaves it alone,
        # so the floor stays a fixed size instead of shrinking with the root.
        return f"font-size: max({_rem(old_px)}, {floor:g}PX)"
    return _FS_RE.sub(one, css)


def _scale_css(font_scale: float = 1.0) -> str:
    """Root-size rules. Desktop: SCALE shrinks everything rem-based; the user's
    font-size setting (v3.64: small 0.9 / normal 1.0 / large 1.15) multiplies the
    root on top, desktop and phone alike. Phones had no rule before — the setting
    adds one only when it is not Normal, so Normal changes nothing."""
    fs = max(0.8, min(1.3, float(font_scale or 1.0)))
    if abs(SCALE - 1.0) < 1e-9 and abs(fs - 1.0) < 1e-9:
        return ""
    # Desktop only (phones are not touched at all):
    # - root text size 16px -> 12.8px, so everything written in rem draws at 80%;
    # - the menu column: Streamlit writes its width in px on the element itself (300px), so it is
    #   restated in rem to shrink with the rest (300px -> 240px);
    # - Streamlit's own normal text (paragraphs, widget labels, captions, button text, tab and
    #   expander titles, plain tables) gets the reading floor instead of 11.2px.
    #   v3.75: the floor is now the 4 size tokens — body text Body, captions Small.
    floor = (f'  .stApp :is([data-testid="stMarkdownContainer"], [data-testid="stWidgetLabel"], '
             f'[data-testid="stTable"]) {{ font-size: var(--rf-body); }}\n'
             f'  .stApp [data-testid="stCaptionContainer"] {{ font-size: var(--rf-small); }}\n') if TEXT_MIN_PX > 0 else ""
    out = (f"@media (min-width: {SCALE_MAX_PHONE + 1}px) {{\n"
           f"  html {{ font-size: {16 * SCALE * fs:g}px !important; }}\n"
           f'  section[data-testid="stSidebar"][data-collapsed="false"] {{ width: {_rem(300)} !important; }}\n'
           + floor + "}")
    if abs(fs - 1.0) >= 1e-9:
        out += (f"\n@media (max-width: {SCALE_MAX_PHONE}px) {{\n"
                f"  html {{ font-size: {16 * fs:g}px !important; }}\n}}")
    return out


# Old names from the teal version, kept so older calling code does not break.
TEAL = INK
TEAL_DARK = INK_DARK

# Every colour the CSS uses, per mode. Greys only (r = g = b, or within a few points).
_PALETTES = {
    # v-theme 2026-12-04 (Ko Soe's approved colours). Light: white + neutral greys,
    # ONLY two greens: dark #063C31 (header band, logo badge, secondary buttons)
    # and light #14926E (primary button, bars, selected-menu marker, done marks).
    "light": {
        "bg": "#FFFFFF",        # page
        "card": "#FFFFFF",      # cards, fields
        "side": "#FAFBFB",      # sidebar
        "soft": "#F0F2F3",      # table heads, hover, expander heads
        "soft2": "#FAFBFB",     # next-step card
        "chip": "#E6E9EB",      # pills, number circles, avatar, icon circles
        "track": "#F0F2F3",     # progress-bar track
        "ink": "#14926E",       # solid fills: primary button, bars, done steps
        "ink-hover": "#10745A",
        "ink2": "#063C31",      # dark green
        "warn": "#A16207",       # v3.67: warning text (no background) — dark amber, reads on white
        "on-ink": "#FFFFFF",    # text / icons on a solid fill
        "ink-chip": "#14926E",  # number circle on the active menu row
        "on-ink-chip": "#FFFFFF",
        "text": "#1C1E20",      # headings, body, stage names
        "text2": "#5C6165",     # secondary text
        "muted": "#5C6165",     # placeholders, captions
        "line": "#E6E9EB",      # card borders, dividers
        "line2": "#C9CED2",     # field borders, upcoming step circles and line
        "art1": "#F0F2F3", "art2": "#EBEEEF", "art3": "#E6E9EB",   # grey shapes behind the next-step drawing
        "paper": "#FFFFFF",     # the document drawing
        "shadow": "0 1px 2px rgba(17,17,17,.05), 0 6px 18px rgba(17,17,17,.04)",
        "track-filter": "none",
        "banner-bg": "linear-gradient(90deg, #063C31 0%, #10745A 100%)",   # page header band
        "banner-text": "#FFFFFF", "banner-line": "#063C31",
        "banner-art1": "rgba(255,255,255,.05)", "banner-art2": "rgba(255,255,255,.06)", "banner-art3": "rgba(255,255,255,.07)",   # wave shapes on the band
        "link": "#063C31",      # links (the light green is too pale for text on white)
        "mark": "#14926E",      # small selected marks (sub-page icon)
        "btn2-bg": "#FFFFFF", "btn2-text": "#063C31", "btn2-line": "#063C31", "btn2-hover": "#F0F2F3",   # secondary buttons: white, dark-green outline (less green)
        "nav-on-bg": "#FFFFFF", "nav-on-text": "#1C1E20",   # selected menu row (marker bar is --rfd-ink)
        "badge-bg": "#063C31", "badge-fg": "#FFFFFF",       # logo badge (brain)
    },
    # Dark: neutral grey + black, one green #12705A used sparingly.
    "dark": {
        "bg": "#26282A",
        "card": "#323537",
        "side": "#1A1B1D",
        "soft": "#3A3D40",
        "soft2": "#2C2E30",
        "chip": "#4A4E51",
        "track": "#1E2021",
        "ink": "#12705A",
        "ink-hover": "#0F5F4C",
        "ink2": "#12705A",
        "warn": "#FDE047",       # v3.67: warning text (no background) — bright yellow on black
        "on-ink": "#F5F7F6",
        "ink-chip": "#12705A",
        "on-ink-chip": "#F5F7F6",
        "text": "#ECEEEF",
        "text2": "#AAAFB2",
        "muted": "#AAAFB2",
        "line": "#4A4E51",
        "line2": "#6A6F73",
        "art1": "#383B3D", "art2": "#3D4042", "art3": "#424548",
        "paper": "#323537",
        "shadow": "0 1px 2px rgba(0,0,0,.5), 0 6px 18px rgba(0,0,0,.35)",
        "track-filter": "invert(1)",
        "banner-bg": "#323537",
        "banner-text": "#ECEEEF", "banner-line": "#4A4E51",
        "banner-art1": "#383B3D", "banner-art2": "#3D4042", "banner-art3": "#424548",
        "link": "#ECEEEF",
        "mark": "#ECEEEF",
        "btn2-bg": "#ECEEEF", "btn2-text": "#1A1B1D", "btn2-line": "#ECEEEF", "btn2-hover": "#D5D9DB",
        "nav-on-bg": "#323537", "nav-on-text": "#ECEEEF",
        "badge-bg": "#12705A", "badge-fg": "#ECEEEF",
    },
}

# --------------------------------------------------------------------------- #
# Inline SVG line icons (24x24 grid, stroke only, no emoji)
# --------------------------------------------------------------------------- #
_ICONS = {
    "document": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/>'
                '<path d="M14 3v5h5"/><path d="M9 13h6M9 17h6"/>',
    "cube": '<path d="M12 3l8 4.5v9L12 21l-8-4.5v-9z"/><path d="M4 7.5l8 4.5 8-4.5M12 12v9"/>',
    "people": '<circle cx="9" cy="8" r="3.2"/><path d="M3.5 19c.5-3.2 2.7-5 5.5-5s5 1.8 5.5 5"/>'
              '<circle cx="17" cy="9" r="2.4"/><path d="M16 14.2c2.6-.3 4.5 1.2 5 4.3"/>',
    "waveform": '<path d="M4 11v2M8 8v8M12 4v16M16 8v8M20 11v2"/>',
    "bars": '<rect x="4" y="12" width="4" height="8" rx="1.2"/>'
            '<rect x="10" y="4" width="4" height="16" rx="1.2"/>'
            '<rect x="16" y="9" width="4" height="11" rx="1.2"/>',
    "check": '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
    "upload": '<path d="M12 19V6M6.5 11.5L12 6l5.5 5.5"/>',
    "arrow": '<path d="M5 12h14M13 6l6 6-6 6"/>',
    "search": '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/>',
    "chevron": '<path d="M6 9.5l6 6 6-6"/>',
    # --- research / analysis set (pass 3) ---
    "home": '<path d="M4 11l8-7 8 7"/><path d="M6 9.5V20h12V9.5"/><path d="M10 20v-5h4v5"/>',
    "brief": '<rect x="5" y="4.5" width="14" height="16.5" rx="2"/><rect x="9" y="2.5" width="6" height="4" rx="1.2"/>'
             '<path d="M9 11h6M9 14.5h6M9 18h3.5"/>',
    "quote": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
             '<path d="M8.5 12.5h7M8.5 16h7M11 12.5c2.2 0 2.2 3.5 0 3.5l3 3"/>',
    "checklist": '<rect x="5" y="4.5" width="14" height="16.5" rx="2"/><rect x="9" y="2.5" width="6" height="4" rx="1.2"/>'
                 '<path d="M8.2 11.2l1.3 1.3 2.3-2.5M8.2 16.2l1.3 1.3 2.3-2.5M14 11.5h2.5M14 16.5h2.5"/>',
    "mic": '<rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5.5 11.5a6.5 6.5 0 0 0 13 0M12 18v3M8.5 21h7"/>',
    "folder": '<path d="M3.5 7a2 2 0 0 1 2-2h4l2 2.5h7a2 2 0 0 1 2 2V18a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2z"/>',
    "folder-up": '<path d="M3.5 7a2 2 0 0 1 2-2h4l2 2.5h7a2 2 0 0 1 2 2V18a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2z"/>'
                 '<path d="M12 17v-5.5M9.5 13.8L12 11.3l2.5 2.5"/>',
    "layers": '<path d="M12 3.5l8.5 4.5-8.5 4.5L3.5 8z"/><path d="M3.5 12.2l8.5 4.5 8.5-4.5M3.5 16.2l8.5 4.5 8.5-4.5"/>',
    "scissors": '<circle cx="6.5" cy="6.5" r="2.6"/><circle cx="6.5" cy="17.5" r="2.6"/>'
                '<path d="M8.6 8.2L20 18M8.6 15.8L20 6"/>',
    "transcript": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
                  '<path d="M8.5 12h2M12.5 12h3M8.5 15h4M14.5 15h1M8.5 18h3"/>',
    "shield-check": '<path d="M12 3l7.5 2.8v5.4c0 4.6-3 8-7.5 9.8-4.5-1.8-7.5-5.2-7.5-9.8V5.8z"/>'
                    '<path d="M8.6 12.2l2.5 2.5 4.4-4.8"/>',
    "magnifier-chart": '<circle cx="10.5" cy="10.5" r="6.8"/><path d="M15.6 15.6L21 21"/>'
                       '<path d="M7.8 13v-2M10.5 13V8M13.2 13v-3.5"/>',
    "pie": '<path d="M12 3.5a8.5 8.5 0 1 0 8.5 8.5H12z"/><path d="M15 3.2A8.6 8.6 0 0 1 20.8 9H15z"/>',
    "bulb": '<path d="M8.5 14.5A6 6 0 1 1 15.5 14.5c-.8.7-1.2 1.5-1.2 2.5H9.7c0-1-.4-1.8-1.2-2.5z"/><path d="M9.8 20h4.4"/>',
    "report": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
              '<path d="M9 17.5v-3M12 17.5V11M15 17.5v-4.5"/>',
    "edit": '<path d="M12 5H6.5a2 2 0 0 0-2 2v10.5a2 2 0 0 0 2 2H17a2 2 0 0 0 2-2V12"/>'
            '<path d="M17.8 3.9a1.9 1.9 0 0 1 2.7 2.7L12.5 14.6 9 15.4l.8-3.5z"/>',
    "slides": '<rect x="3.5" y="4.5" width="17" height="11.5" rx="1.5"/><path d="M12 16v2.5M8 21l4-2.5 4 2.5"/>'
              '<path d="M8 12.5v-2M12 12.5V8M16 12.5v-3.2"/>',
    "book": '<path d="M12 6.5c-2-1.5-4.6-2-8-2v13.5c3.4 0 6 .5 8 2 2-1.5 4.6-2 8-2V4.5c-3.4 0-6 .5-8 2z"/><path d="M12 6.5V20"/>',
    "plus": '<circle cx="12" cy="12" r="8.5"/><path d="M12 8.2v7.6M8.2 12h7.6"/>',
    "gear": '<circle cx="12" cy="12" r="3"/><path d="M12 3v2.5M12 18.5V21M3 12h2.5M18.5 12H21M5.6 5.6l1.8 1.8M16.6 16.6l1.8 1.8M5.6 18.4l1.8-1.8M16.6 7.4l1.8-1.8"/>',
}
# Where each icon is meant to be used (also drawn on the icon sheet).
ICON_USES = {
    "home": "Dashboard (sidebar)", "plus": "New project (sidebar, page title)", "book": "Prompt Library",
    "brief": "Stage 1 Client Brief; Client Brief page", "quote": "Proposal & Quotation page",
    "checklist": "Stage 2 Research Design; Research Design page",
    "mic": "Stage 3 Fieldworks; Fieldworks page", "people": "Interviews / respondents stat card",
    "folder": "Stage 4 Data Cleansing; projects stat card", "folder-up": "Upload & Transcribe page",
    "layers": "Batch Processing page", "scissors": "Upload & Split page", "transcript": "Transcripts page; transcripts stat card",
    "shield-check": "Data Cleansing (Quality Control) page", "waveform": "Audio files stat card",
    "magnifier-chart": "Stage 5 Analysis & Reports; Market Analysis page", "pie": "Quantitative Analysis page",
    "bulb": "Insights page", "report": "Reports page; reports stat card", "edit": "Report Editor page",
    "slides": "Presentation page", "bars": "generic number card", "document": "generic document",
    "gear": "Settings (sidebar)", "search": "Search field", "check": "done mark", "arrow": "button arrow",
}
# Default icon for stage 1..5 (used when a stage does not specify its own).
_STAGE_ICONS = ["brief", "checklist", "mic", "folder", "magnifier-chart"]


def _svg(name: str, size: int = 22, color: str = "currentColor", stroke: float = 2, scaled: bool = True) -> str:
    """Return an inline <svg> string for a named icon (takes the text colour by default).
    scaled=True: the size is also given in rem, so the icon follows the desktop SCALE."""
    sty = f'style="width:{_rem(size)};height:{_rem(size)}" ' if scaled else ""
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" {sty}'
        f'viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="{stroke}" '
        f'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
        f'{_ICONS.get(name, _ICONS["document"])}</svg>'
    )


def _icon_uri(name: str, color: str = "#000000", stroke: float = 2) -> str:
    """CSS-ready data URI of an icon. Used as a CSS mask, so the icon is painted in
    the current text colour and follows light / dark by itself."""
    return "data:image/svg+xml;utf8," + quote(_svg(name, 24, color, stroke, scaled=False))


def _esc(value) -> str:
    return html.escape(str(value), quote=True)


# --------------------------------------------------------------------------- #
# Global CSS
# --------------------------------------------------------------------------- #
_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Noto+Sans+Myanmar:wght@400;500;600;700&display=swap');

/* Black & white base, one cyan accent (v3.65, Ko Soe's pick: modern colour with
   black — replaces the v3.64 blue). Variable names start with --rfd- so they
   cannot collide with the app's own older --rf-* variables. The colour values
   are written by apply_theme(mode=...) in a :root block placed after this text,
   so the same rules serve light and dark. */
:root{
  --rfd-radius:16px;
  --rfd-font:'Inter','Noto Sans Myanmar','Pyidaungsu','Myanmar Text',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;
  /* v3.75: 4 font sizes only (Ko Soe: heading 2 + body 2). Every font-size in
     this file and in app.py uses one of these — no other sizes exist.
     Phones get smaller values below; the values respect the reading floors
     (body 14px, small 12px) at both root sizes. */
  --rf-h1:1.75rem; --rf-h2:1.25rem; --rf-body:1rem; --rf-small:.85rem;
}
@media (max-width: 640px) {
  :root{ --rf-h1:1.35rem; --rf-h2:1rem; --rf-body:.9rem; --rf-small:.75rem; }
}

/* ---- base: font, background, text colour ------------------------------ */
html, body, .stApp,
.stApp :is(p, li, label, h1, h2, h3, h4, h5, h6, input, textarea, button, select, td, th, a, summary, small),
.stApp [data-testid="stMarkdownContainer"], .stApp :is([class^="rf-"], [class*=" rf-"], .rfd-logo span) { font-family: var(--rfd-font) !important; }
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] { background: var(--rfd-bg); color: var(--rfd-text); }
.stApp :is(p, li, label, td, th, summary, [data-testid="stMarkdownContainer"]) { color: var(--rfd-text); }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: var(--rfd-text2) !important; opacity: 1 !important; }
/* leftovers pass: the top strip is solid, so page text no longer shows through it when scrolled */
[data-testid="stHeader"] { background: var(--rfd-bg) !important; height: 2.75rem; }
[data-testid="stHeader"] :is(button, a, span, svg), [data-testid="stToolbar"] { color: var(--rfd-text) !important; }
[data-testid="stSidebarCollapseButton"] :is(button, span), [data-testid="stExpandSidebarButton"] :is(button, span) { color: var(--rfd-text2) !important; }
footer, [data-testid="stDecoration"] { display: none; }
[data-testid="stToolbarActions"], [data-testid="stAppDeployButton"], [data-testid="stMainMenu"], #MainMenu { display: none !important; }
.block-container { max-width: 1180px; padding: 2.9rem 2.4rem 4rem; animation: rfSlideIn .18s ease-out; }
/* v3.87: page change slides in from the right — translate only, opacity stays
   1, so it reads as motion, not loading. (v3.85 removed the fade: opacity 0->1
   on every rerun felt laggy.) Replays on each rerun by design. */
@keyframes rfSlideIn { from { transform: translateX(10px); } to { transform: translateX(0); } }
.stApp :is(h1, h2, h3, h4, h5, h6) { color: var(--rfd-text); font-weight: 700; line-height: 1.45; }
h2 { font-size: var(--rf-h2); margin-top: 1.4rem; }
h3 { font-size: var(--rf-h2); }
.stApp a, .stApp a:visited { color: var(--rfd-link); text-decoration: underline; text-underline-offset: 3px; }
.stApp a:hover { text-decoration-thickness: 2px; }
.stApp hr { border-color: var(--rfd-line); margin: 1.5rem 0; }
::selection { background: var(--rfd-ink); color: var(--rfd-on-ink); }

/* ---- buttons: pill-shaped; primary = solid ink ------------------------- */
.stButton > button, .stDownloadButton > button, .stFormSubmitButton > button,
[data-testid="stBaseButton-secondary"], [data-testid="stBaseButton-primary"] {
  border-radius: 999px; min-height: 2.7rem; padding: .35rem 1.4rem;
  font-weight: 600; border: 1.5px solid var(--rfd-btn2-line);
  background: var(--rfd-btn2-bg); color: var(--rfd-btn2-text); box-shadow: none;
  transition: background .15s, border-color .15s, color .15s, transform .1s ease-out, box-shadow .15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover, .stFormSubmitButton > button:hover {
  border-color: var(--rfd-btn2-hover); color: var(--rfd-btn2-text); background: var(--rfd-btn2-hover);
}
.stButton > button:active, .stDownloadButton > button:active, .stFormSubmitButton > button:active {
  background: var(--rfd-btn2-hover); color: var(--rfd-btn2-text); border-color: var(--rfd-btn2-hover);
  transform: scale(.97);
}
.stButton > button p, .stDownloadButton > button p, .stFormSubmitButton > button p { color: inherit; }
.stApp [data-testid^="stBaseButton-secondary"] { --rfd-text: var(--rfd-btn2-text); }
/* the main button of a form (type="primary") is drawn as a primary button too */
.stApp [data-testid="stBaseButton-primaryFormSubmit"] { background: var(--rfd-ink); border-color: var(--rfd-ink); color: var(--rfd-on-ink); --rfd-text: var(--rfd-on-ink); }
.stApp [data-testid="stBaseButton-primaryFormSubmit"]:hover { background: var(--rfd-ink-hover); border-color: var(--rfd-ink-hover); color: var(--rfd-on-ink); }
.stApp button[kind="primary"], .stApp [data-testid="stBaseButton-primary"] {
  background: var(--rfd-ink); border-color: var(--rfd-ink); color: var(--rfd-on-ink);
}
.stApp button[kind="primary"]:hover, .stApp [data-testid="stBaseButton-primary"]:hover,
.stApp button[kind="primary"]:active, .stApp [data-testid="stBaseButton-primary"]:active,
.stApp button[kind="primary"]:focus:not(:active) {
  background: var(--rfd-ink-hover); border-color: var(--rfd-ink-hover); color: var(--rfd-on-ink);
}
.stApp button[kind="primary"] p, .stApp [data-testid="stBaseButton-primary"] p { color: var(--rfd-on-ink); }
button:focus-visible, a:focus-visible, [role="tab"]:focus-visible, summary:focus-visible {
  outline: 2px solid var(--rfd-ink) !important; outline-offset: 2px; box-shadow: none !important;
}
.stButton > button:focus:not(:active), .stDownloadButton > button:focus:not(:active) {
  border-color: var(--rfd-ink); box-shadow: none;
}
.stButton > button[kind="secondary"]:focus:not(:active) { color: var(--rfd-btn2-text); }
/* v3.89: disabled buttons (any kind) — quiet grey pill with readable grey label, both themes */
.stApp button:disabled, .stApp button:disabled:hover, .stApp button[disabled], .stApp [data-testid^="stBaseButton"]:disabled {
  background: var(--rfd-soft) !important; border-color: var(--rfd-line2) !important; color: var(--rfd-text2) !important;
  --rfd-text: var(--rfd-text2); opacity: 1 !important; cursor: not-allowed;
}
.stApp button:disabled p, .stApp button:disabled span, .stApp button[disabled] p { color: var(--rfd-text2) !important; opacity: 1 !important; }

/* ---- inputs (Streamlit 1.67 has no BaseWeb: fields are data-testid / role=group) */
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"],
[data-testid="stNumberInputContainer"], [data-testid="stDateInput"] > div > div,
[data-testid="stSelectbox"] [role="group"], [data-testid="stMultiSelect"] [role="group"] {
  border-radius: 12px !important; background-color: var(--rfd-card) !important;
  border: 1.5px solid var(--rfd-line2) !important; color: var(--rfd-text) !important;
  transition: border-color .15s ease, box-shadow .15s ease !important;
}
/* v3.84: inputs brighten their border on hover, so fields feel alive before focus. */
[data-testid="stTextInputRootElement"]:hover, [data-testid="stTextAreaRootElement"]:hover,
[data-testid="stNumberInputContainer"]:hover,
[data-testid="stSelectbox"] [role="group"]:hover, [data-testid="stMultiSelect"] [role="group"]:hover {
  border-color: var(--rfd-ink) !important;
}
[data-testid="stTextInputRootElement"]:focus-within, [data-testid="stTextAreaRootElement"]:focus-within,
[data-testid="stNumberInputContainer"]:focus-within,
[data-testid="stSelectbox"] [role="group"]:focus-within, [data-testid="stMultiSelect"] [role="group"]:focus-within {
  border-color: var(--rfd-ink) !important; box-shadow: 0 0 0 3px var(--rfd-chip) !important;
}
.stApp input, .stApp textarea { caret-color: var(--rfd-text); color: var(--rfd-text) !important; background-color: transparent !important; }
.stApp input::placeholder, .stApp textarea::placeholder { color: var(--rfd-muted) !important; opacity: 1 !important; }
[data-testid="stSelectbox"] button, [data-testid="stMultiSelect"] button, [data-testid="stNumberInput"] button {
  color: var(--rfd-text) !important; background-color: transparent !important;
}
[data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] :is(p, div, span, label) { color: var(--rfd-text) !important; }
[data-testid="stWidgetLabel"] p { font-weight: 500; }
[data-testid="stSelectboxVirtualDropdown"], [data-testid="stMultiSelectDropdown"] {
  background-color: var(--rfd-card) !important; border: 1px solid var(--rfd-line2) !important; border-radius: 12px;
}
[data-testid="stSelectboxVirtualDropdown"] :is(ul, li, div), [data-testid="stMultiSelectDropdown"] :is(ul, li, div) {
  color: var(--rfd-text) !important; background-color: var(--rfd-card) !important;
}
[data-testid="stSelectboxVirtualDropdown"] li:hover, [data-testid="stMultiSelectDropdown"] li:hover,
[data-testid="stSelectboxVirtualDropdown"] li[aria-selected="true"], [data-testid="stMultiSelectDropdown"] li[aria-selected="true"],
[data-testid="stSelectboxVirtualDropdown"] :is([data-hovered], [data-focused]),
[data-testid="stMultiSelectDropdown"] :is([data-hovered], [data-focused]),
[data-testid="stSelectboxVirtualDropdown"] :is(li:hover, li[aria-selected="true"], [data-hovered], [data-focused]) div,
[data-testid="stMultiSelectDropdown"] :is(li:hover, li[aria-selected="true"], [data-hovered], [data-focused]) div {
  background-color: var(--rfd-chip) !important;
}
[data-testid="stFileUploaderDropzone"], [data-testid="stFileUploader"] section {
  border-radius: var(--rfd-radius); border: 1.5px dashed var(--rfd-line2) !important; background: var(--rfd-card) !important;
}
[data-testid="stFileUploader"] section :is(p, span, small, div) { color: var(--rfd-text) !important; }
[data-testid="stFileUploader"] section small { color: var(--rfd-muted) !important; }
[data-testid="stCodeBlock"], [data-testid="stCodeBlock"] pre { background: var(--rfd-soft) !important; }
[data-testid="stCodeBlock"] code, .stApp code { color: var(--rfd-text) !important; background: var(--rfd-soft) !important; }

/* Tick boxes, radio buttons, switches, slider, tags, progress bar: ink, not the
   Streamlit accent colour. */
[data-testid="stCheckbox"] label > div:first-of-type { border-color: var(--rfd-line2) !important; background-color: var(--rfd-card) !important; }
[data-testid="stCheckbox"] label:has(input[role="switch"]) > div:first-of-type { background-color: var(--rfd-line2) !important; }
[data-testid="stCheckbox"] label:has(input[role="switch"]) > div:first-of-type > div { background-color: var(--rfd-on-ink) !important; }
[data-testid="stCheckbox"] label:has(input:checked) > div:first-of-type {
  background-color: var(--rfd-ink) !important; border-color: var(--rfd-ink) !important;
}
[data-testid="stCheckbox"] label:has(input:checked) > div:first-of-type svg { color: var(--rfd-on-ink) !important; stroke: var(--rfd-on-ink) !important; }
[data-testid="stCheckbox"] label :is(p, span, div), [data-testid="stRadio"] label :is(p, span) { color: var(--rfd-text) !important; }
label[data-testid="stRadioOption"] > div > div:first-child { border-color: var(--rfd-line2) !important; background-color: var(--rfd-card) !important; }
label[data-testid="stRadioOption"]:not(:has(input:checked)) > div > div:first-child > div { background-color: var(--rfd-card) !important; }
label[data-testid="stRadioOption"]:has(input:checked) > div > div:first-child {
  background-color: var(--rfd-ink) !important; border-color: var(--rfd-ink) !important;
}
label[data-testid="stRadioOption"]:has(input:checked) > div > div:first-child > div { background-color: var(--rfd-on-ink) !important; }
/* the slider track is an inline gradient built from the config colours; in dark it is flipped */
[data-testid="stSlider"] [role="group"] > div > div:first-child { filter: var(--rfd-track-filter); }
[data-testid="stSlider"] div:has(> div > input[type="range"]) { background-color: var(--rfd-ink) !important; box-shadow: none !important; }
[data-testid="stSlider"] [data-testid="stSliderThumbValue"], [data-testid="stSlider"] [data-testid="stSliderThumbValue"] p,
[data-testid="stSlider"] [data-testid="stSliderTickBar"] * { color: var(--rfd-text) !important; }
[data-testid="stMultiSelectTagsContainer"] [role="group"] > span { background-color: var(--rfd-ink) !important; color: var(--rfd-on-ink) !important; }
[data-testid="stMultiSelectTagsContainer"] [role="group"] > span :is(span, button, svg) { color: var(--rfd-on-ink) !important; }
[data-testid="stProgress"] [role="progressbar"] > div, [data-testid="stProgressBarTrack"] { background-color: var(--rfd-track) !important; }
[data-testid="stProgressBarTrack"] > div, [data-testid="stProgress"] [role="progressbar"] > div > div { background-color: var(--rfd-ink) !important; }
[data-testid="stSpinner"] i { border-top-color: var(--rfd-ink) !important; }

/* ---- expanders, tabs, tables, alerts, metrics -------------------------- */
[data-testid="stExpander"] details {
  border: 1px solid var(--rfd-line) !important; border-radius: var(--rfd-radius); background: var(--rfd-card) !important;
  transition: border-color .2s ease, box-shadow .2s ease !important;
}
[data-testid="stExpander"] summary { background-color: var(--rfd-soft) !important; padding: .8rem 1.1rem; font-weight: 600; color: var(--rfd-text) !important; transition: background-color .15s ease, color .15s ease !important; }
[data-testid="stExpander"] summary :is(p, span, div) { color: var(--rfd-text) !important; }
[data-testid="stExpander"] summary:hover svg { fill: var(--rfd-text); }
[data-testid="stExpanderDetails"] { border-color: var(--rfd-line) !important; }
/* v3.68: Settings pills live in the 224px sidebar — the labels were cut to
   "E...", "Li...", "D..." because the buttons were too wide for their columns.
   Smaller font, tight padding, narrower column gaps, and text that wraps
   instead of truncating. Scoped to the settings button keys only. */
[data-testid="stSidebar"] [data-testid="stExpanderDetails"] { padding: .6rem .7rem !important; }
[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] { gap: .4rem !important; }
/* v3.80: Settings rows are segmented controls now — the v3.68–v3.79 pill
   rules were removed with the two-button pills. The control sizes itself to
   its options and joins them natively; options stay Small text. v3.81: force
   the option text to the theme ink — in dark mode the unselected option was
   faint grey on a light pill. */
[data-testid="stSegmentedControl"] button { font-size: var(--rf-small) !important; color: var(--rfd-text) !important; transition: background-color .15s ease, color .15s ease, transform .1s ease !important; }
[data-testid="stSegmentedControl"] button:active { transform: scale(.96) !important; }
/* v3.86: the option pills kept Streamlit's own light fill in dark mode (white
   pill, near-white text = unreadable). The rule above never matched: this
   Streamlit (1.67) marks the options data-variant="segmented_control" inside
   stButtonGroup, there is no stSegmentedControl test id. Paint them from the
   palette in both modes: unselected = card fill, selected = chip fill +
   strong border + bold. Sizes are left as they are. */
button[data-variant="segmented_control"] { background-color: var(--rfd-card) !important; border-color: var(--rfd-line2) !important; color: var(--rfd-text) !important; }
button[data-variant="segmented_control"] :is(p, span, div) { color: var(--rfd-text) !important; }
button[data-variant="segmented_control"]:hover { background-color: var(--rfd-soft) !important; }
button[data-variant="segmented_control"][aria-checked="true"] { background-color: var(--rfd-chip) !important; border-color: var(--rfd-text) !important; }
button[data-variant="segmented_control"][aria-checked="true"] p { font-weight: 600; }
/* v3.71: Settings redesign — compact rows, label left / control right. */
.rf-side-label { font-size: var(--rf-small); color: var(--rfd-text2); line-height: 1.9rem; margin: 0; white-space: nowrap; }
[data-testid="stSidebar"] [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] { gap: 0 !important; }
[data-testid="stTabs"] [role="tablist"] { border-bottom-color: var(--rfd-line) !important; box-shadow: inset 0 -1px 0 var(--rfd-line); }
[data-testid="stTabs"] [role="tab"] { color: var(--rfd-text2) !important; font-weight: 500; transition: color .15s ease, border-color .15s ease !important; }
[data-testid="stTabs"] [role="tab"]:hover { color: var(--rfd-text) !important; }
[data-testid="stTabs"] [role="tab"] p { color: inherit !important; }
/* leftovers pass: the small scroll arrows at the ends of a long tab row follow the page colour (they were white in dark) */
[data-testid="stTabsScrollRight"] { background: linear-gradient(to right, transparent, var(--rfd-bg) 40%) !important; color: var(--rfd-text2) !important; }
[data-testid="stTabsScrollLeft"] { background: linear-gradient(to left, transparent, var(--rfd-bg) 40%) !important; color: var(--rfd-text2) !important; }
:is([data-testid="stTabsScrollRight"], [data-testid="stTabsScrollLeft"]) svg { color: var(--rfd-text2) !important; fill: currentColor; }
[data-testid="stTabs"] [role="tab"][aria-selected="true"] { color: var(--rfd-text) !important; font-weight: 700; }
[data-testid="stTabs"] [role="tab"][aria-selected="true"] > div[data-rac] { background-color: var(--rfd-ink) !important; transition: background-color .2s ease !important; }
[data-testid="stDataFrame"], [data-testid="stTable"] {
  border: 1px solid var(--rfd-line); border-radius: 14px; overflow: hidden; background: var(--rfd-card);
}
[data-testid="stTable"] table { border-collapse: collapse; width: 100%; }
[data-testid="stTable"] th { background: var(--rfd-soft) !important; color: var(--rfd-text) !important; font-weight: 600; text-align: left; }
[data-testid="stTable"] td { background: var(--rfd-card) !important; color: var(--rfd-text) !important; }
[data-testid="stTable"] th, [data-testid="stTable"] td { padding: .6rem .8rem; border: none !important; border-bottom: 1px solid var(--rfd-line) !important; }
[data-testid="stAlert"] { border-radius: 14px; }
/* Information and success notes are grey. Error notes keep their own colours
   on purpose (both modes), so a problem is never missed. Warning notes (v3.67,
   Ko Soe's pick): NO background — yellow text + a ⚠️ sign only. */
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]),
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) {
  background: var(--rfd-soft) !important; color: var(--rfd-text) !important;
  border: 1px solid var(--rfd-line); border-left: 4px solid var(--rfd-ink);
}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) :is(p, li, span, svg, div),
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) :is(p, li, span, svg, div) {
  color: var(--rfd-text) !important; fill: var(--rfd-text) !important;
}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) {
  background: transparent !important; border: none !important; box-shadow: none !important;
}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) :is(p, li, span, div) {
  color: var(--rfd-warn) !important;
}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) svg { display: none !important; }
[data-testid="stAlertContentWarning"] p:first-of-type::before { content: "⚠️ "; }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) :is(p, li, span, div) { color: #1B1B1B !important; }
[data-testid="stMetric"] {
  background: var(--rfd-card); border: 1px solid var(--rfd-line); border-radius: var(--rfd-radius); padding: .9rem 1.1rem;
}
[data-testid="stMetric"] :is(p, div, label) { color: var(--rfd-text) !important; }
/* Generic card: wrap content in st.container(key="rf_card_<name>") */
[class*="st-key-rf_card"] {
  background: var(--rfd-card); border: 1px solid var(--rfd-line); border-radius: 18px; padding: 1.3rem 1.5rem;
  box-shadow: var(--rfd-shadow);
}

/* ---- sidebar (white / dark card) --------------------------------------- */
section[data-testid="stSidebar"], section[data-testid="stSidebar"] > div { background: var(--rfd-side) !important; }
section[data-testid="stSidebar"] { border-right: 1px solid var(--rfd-line); }
@media (min-width: 992px) {
  section[data-testid="stSidebar"][aria-expanded="true"] { width: 312px !important; min-width: 312px !important; }
}
[data-testid="stSidebarHeader"] { height: 2.75rem !important; min-height: 2.75rem; padding-top: .4rem; padding-bottom: 0; }
section[data-testid="stSidebar"] [data-testid="stSidebarContent"] { padding-left: .2rem; padding-right: .2rem; scrollbar-gutter: stable; }
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] { padding: .15rem .75rem 1.5rem !important; }
section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap: .4rem; }
.rfd-logo { display: flex; align-items: center; gap: .7rem; padding: .2rem .7rem 1.9rem; height: 46px; box-sizing: content-box; color: var(--rfd-text); }
.rfd-logo :is(svg, img) { flex: 0 0 auto; }
.rfd-logo span { font-size: 1.02rem !important; font-weight: 700; color: var(--rfd-text); white-space: nowrap; }
.rfd-logo span.rf-latin { letter-spacing: -0.02em; }

/* nav buttons (keys: rf_nav_*, rf_navon_*, rf_sub_*, rf_subon_*) */
[class*="st-key-rf_nav"], [class*="st-key-rf_sub"], [class*="st-key-home_stage_"] { --rfd-btn2-text: var(--rfd-text); }
[class*="st-key-rf_nav"], [class*="st-key-rf_sub"] { width: 100%; }
[class*="st-key-rf_nav"] button, [class*="st-key-rf_sub"] button {
  width: 100%; display: flex; justify-content: flex-start; align-items: center; gap: .65rem;
  background: transparent; border: none; border-radius: 16px; box-shadow: none;
  padding: .8rem .35rem .8rem .95rem; min-height: 4.1rem; color: var(--rfd-text); font-weight: 500; text-align: left;
  transition: background-color .18s ease, color .18s ease, transform .1s ease-out, box-shadow .18s ease;
}
/* v3.84: sidebar items press in slightly on click, so navigation feels tactile. */
[class*="st-key-rf_nav"] button:active, [class*="st-key-rf_sub"] button:active { transform: scale(.98); }
.stApp [class*="st-key-rf_nav"] button p, .stApp [class*="st-key-rf_sub"] button p {
  text-align: left; color: inherit; line-height: 1.45; font-size: var(--rf-body); font-weight: inherit;
}
[class*="st-key-rf_nav"] [data-testid="stElementContainer"], [class*="st-key-rf_sub"] [data-testid="stElementContainer"],
[class*="st-key-rf_nav"][data-testid="stElementContainer"], [class*="st-key-rf_sub"][data-testid="stElementContainer"],
[class*="st-key-rf_nav"] .stButton, [class*="st-key-rf_sub"] .stButton { width: 100% !important; }
[class*="st-key-rf_nav"] button > div, [class*="st-key-rf_sub"] button > div {
  flex: 1 1 auto; display: flex; justify-content: flex-start; align-items: center; gap: .55rem; text-align: left;
}
[class*="st-key-rf_nav"] button::before {      /* stage icon: a mask, painted in the text colour */
  content: ""; flex: 0 0 30px; height: 30px; background-color: currentColor;
  -webkit-mask-repeat: no-repeat; mask-repeat: no-repeat; -webkit-mask-position: center; mask-position: center;
  -webkit-mask-size: contain; mask-size: contain;
}
[class*="st-key-rf_nav"] button > div::before { /* small numbered circle; the number comes from per-button CSS */
  flex: 0 0 26px; width: 26px; height: 26px; border-radius: 50%;
  display: flex; align-items: center; justify-content: center;
  background: var(--rfd-chip); color: var(--rfd-text); font-size: var(--rf-small); font-weight: 600; line-height: 1;
}
[class*="st-key-rf_nav"] button:hover, [class*="st-key-rf_sub"] button:hover,
[class*="st-key-rf_nav"] button:focus:not(:active), [class*="st-key-rf_sub"] button:focus:not(:active) {
  background: var(--rfd-soft); color: var(--rfd-text); border: none;
}
[class*="st-key-rf_navon_"] button, [class*="st-key-rf_navon_"] button:hover,
[class*="st-key-rf_navon_"] button:focus:not(:active), [class*="st-key-rf_navon_"] button:active {
  background: var(--rfd-nav-on-bg); color: var(--rfd-nav-on-text); font-weight: 600; border: none;
  box-shadow: inset 4px 0 0 var(--rfd-ink), 0 0 0 1px var(--rfd-line);
}
.stApp [class*="st-key-rf_navon_"] button p { color: var(--rfd-nav-on-text); }
[class*="st-key-rf_navon_"] button > div::before { background: var(--rfd-ink-chip); color: var(--rfd-on-ink-chip); }
/* pages under the active stage: reachable, but quiet */
[class*="st-key-rf_sub"] button { min-height: 2.05rem; padding: .2rem .8rem .2rem 4.35rem; position: relative; color: var(--rfd-text2); border-radius: 10px; }
.stApp [class*="st-key-rf_sub"] button p { font-size: var(--rf-small); }  /* v3.66: sub-pages are secondary — smaller */
[class*="st-key-rf_sub"] button { padding-left: 4.9rem; }
[class*="st-key-rf_sub"] button::after {       /* small line icon per page (mask; falls back to nothing) */
  content: ""; position: absolute; left: 3.25rem; top: 50%; width: 19px; height: 19px; margin-top: -9.5px;
  background-color: var(--rfd-muted);
  -webkit-mask-repeat: no-repeat; mask-repeat: no-repeat; -webkit-mask-position: center; mask-position: center;
  -webkit-mask-size: contain; mask-size: contain;
}
[class*="st-key-rf_subon_"] button { color: var(--rfd-text); font-weight: 700; background: var(--rfd-soft); }
[class*="st-key-rf_subon_"] button::after { background-color: var(--rfd-mark); }
/* items outside the stages (Dashboard, New project, Prompt Library): same row, no number circle */
[class*="st-key-rf_navx"] button { min-height: 3.1rem; padding-top: .45rem; padding-bottom: .45rem; }
[class*="st-key-rf_navx"] button::before { flex-basis: 26px; height: 26px; margin: 0 2px; }
[class*="st-key-rf_navx"] button > div::before { display: none; }
[class*="st-key-rf_navxon_"] button, [class*="st-key-rf_navxon_"] button:hover,
[class*="st-key-rf_navxon_"] button:focus:not(:active), [class*="st-key-rf_navxon_"] button:active {
  background: var(--rfd-nav-on-bg); color: var(--rfd-nav-on-text); font-weight: 600; border: none;
  box-shadow: inset 4px 0 0 var(--rfd-ink), 0 0 0 1px var(--rfd-line);
}
.stApp [class*="st-key-rf_navxon_"] button p { color: var(--rfd-nav-on-text); }
.rf-nav-gap { height: .5rem; border-top: 1px solid var(--rfd-line); margin: .6rem .7rem 0; }

/* ---- top bar: project picker pill, search field, initials avatar -------- */
[class*="st-key-rf_topbar"] { margin: 0 0 1.2rem; gap: .8rem; }
[class*="st-key-rf_topbar"] [data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; align-items: center; gap: 1rem; }
[class*="st-key-rf_topbar"] [data-testid="stColumn"] { min-width: 0 !important; }
[class*="st-key-rf_topbar"] [data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }
[class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(1) { flex: 0 1 250px !important; width: 250px !important; }
[class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2) { flex: 1 1 auto !important; width: auto !important; }
[class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2) > div { max-width: 620px; margin: 0 auto; width: 100%; }
[class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(3) { flex: 0 0 54px !important; width: 54px !important; }
[class*="st-key-rf_topbar"] [data-testid="stSelectbox"] [role="group"],
[class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"] {
  border-radius: 999px !important; height: 54px; min-height: 54px; border: 1.5px solid var(--rfd-line2) !important;
  background-color: var(--rfd-card) !important; align-items: center;
}
[class*="st-key-rf_topbar"] [data-testid="stSelectbox"] input { font-weight: 700; font-size: var(--rf-body); padding-left: 1.35rem; height: 50px; }
[class*="st-key-rf_topbar"] [data-testid="stSelectbox"] button { padding-right: .7rem; }
[class*="st-key-rf_topbar"] [data-testid="stSelectbox"] button svg { width: 1.5rem; height: 1.5rem; }
[class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"] { position: relative; }
[class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"]::before {
  content: ""; position: absolute; left: 1.25rem; top: 50%; width: 24px; height: 24px; margin-top: -12px;
  background-color: var(--rfd-text); pointer-events: none;
  -webkit-mask: url("__SEARCH__") center / contain no-repeat; mask: url("__SEARCH__") center / contain no-repeat;
}
[class*="st-key-rf_topbar"] [data-testid="stTextInputField"] { padding-left: 3.4rem; font-size: var(--rf-body); height: 50px; }
[class*="st-key-rf_topbar"] [data-testid="InputInstructions"] { display: none; }
.rf-avatar {
  width: 54px; height: 54px; border-radius: 50%; background: var(--rfd-chip); color: var(--rfd-text);
  display: flex; align-items: center; justify-content: center; font-weight: 700; font-size: var(--rf-body); line-height: 1;
}
.rf-tb-brand { display: none; align-items: center; justify-content: space-between; }
.rf-tb-brand .rfd-logo { padding: 0; height: auto; }

/* ---- page header (plain) and header banner card ------------------------ */
.rf-page-header { margin: 0 0 1.3rem; }
.rf-page-header h1 { font-size: var(--rf-h1); line-height: 1.45; margin: 0; padding: 0; color: var(--rfd-text); }
.rf-page-header p { margin: .35rem 0 0; color: var(--rfd-text2); font-size: var(--rf-body); line-height: 1.6; }
.rf-eyebrow { font-size: var(--rf-body); font-weight: 500; color: var(--rfd-text2); line-height: 1.6; margin: 0 0 .1rem; }
/* v3.79: small section heading (Profile page) — body size, bold. A subheader
   (H2) was nearly as big as the page title; sections must read subordinate. */
.rf-sec { font-size: var(--rf-body); font-weight: 700; color: var(--rfd-text); line-height: 1.5; margin: 1.3rem 0 .5rem; }
.rf-eyebrow.rf-latin { text-transform: uppercase; letter-spacing: .07em; }
.rf-page-header.rf-banner {
  position: relative; overflow: hidden; background: var(--rfd-banner-bg); border: 1px solid var(--rfd-banner-line);
  --rfd-text: var(--rfd-banner-text); --rfd-text2: var(--rfd-banner-text);
  --rfd-art1: var(--rfd-banner-art1); --rfd-art2: var(--rfd-banner-art2); --rfd-art3: var(--rfd-banner-art3);
  border-radius: 22px; padding: 1.9rem 2.4rem 2.1rem; margin: 0 0 2rem;
}
.rf-banner h1 { font-size: var(--rf-h1); font-weight: 700; line-height: 1.35; position: relative; z-index: 1; }
.rf-banner h1.rf-latin { letter-spacing: -0.02em; line-height: 1.25; }
.rf-banner p, .rf-banner .rf-eyebrow { position: relative; z-index: 1; }
.rf-banner p { color: var(--rfd-text); font-size: var(--rf-body); margin-top: .4rem; }
.rf-banner-art { position: absolute; right: 0; top: 0; height: 100%; width: 50%; pointer-events: none; }
.rf-banner-art svg { width: 100%; height: 100%; display: block; }
.rf-a1 { fill: var(--rfd-art1); } .rf-a2 { fill: var(--rfd-art2); } .rf-a3 { fill: var(--rfd-art3); }
.rf-paper { fill: var(--rfd-paper); stroke: var(--rfd-text); }
.rf-pen { fill: none; stroke: var(--rfd-text); }
.rf-dot { fill: var(--rfd-ink); } .rf-dot-pen { fill: none; stroke: var(--rfd-on-ink); }

/* ---- progress tracker (numbered circles) ------------------------------- */
.rf-steps { display: flex; margin: .2rem 0 1.9rem; }
.rf-step {
  flex: 1 1 0; min-width: 0; position: relative; display: flex; flex-direction: column;
  align-items: center; text-align: center; gap: .75rem; padding: 0 .25rem;
}
.rf-step::before {            /* connector to previous step */
  content: ""; position: absolute; top: 19px; right: 50%; width: 100%; height: 2px;
  background: var(--rfd-line2);
}
.rf-step:first-child::before { display: none; }
.rf-step.line-on::before { background: var(--rfd-ink); height: 3px; top: 18.5px; }
.rf-node {
  position: relative; z-index: 1; width: 40px; height: 40px; border-radius: 50%;
  display: flex; align-items: center; justify-content: center;
  background: var(--rfd-card); border: 2px solid var(--rfd-line2);
  color: var(--rfd-text2); font-size: var(--rf-body); font-weight: 600; line-height: 1;
}
.rf-step.done .rf-node { background: var(--rfd-ink); border-color: var(--rfd-ink); color: var(--rfd-on-ink); }
.rf-step.current .rf-node { border: 3px solid var(--rfd-ink); color: var(--rfd-text); font-weight: 700; }
.rf-step-label { font-size: var(--rf-body); line-height: 1.4; color: var(--rfd-text2); font-weight: 500; max-width: 9.5rem; }
.rf-step.done .rf-step-label, .rf-step.current .rf-step-label { color: var(--rfd-text); }
.rf-step.current .rf-step-label { font-weight: 700; }

/* ---- next-step card ---------------------------------------------------- */
[class*="st-key-rf_next_"] {
  position: relative; overflow: hidden; background: var(--rfd-soft2); border: 1px solid var(--rfd-line);
  border-radius: 22px; padding: 1.9rem 2.2rem 2.1rem; margin: .2rem 0 .9rem; gap: 1.1rem;
}
.rf-next-body { max-width: calc(100% - 300px); position: relative; z-index: 1; }
.rf-next-eyebrow {
  display: inline-block; background: var(--rfd-chip); color: var(--rfd-text); font-weight: 600;
  font-size: var(--rf-small); line-height: 1.5; padding: .3rem 1.1rem; border-radius: 999px; margin-bottom: .9rem;
}
.rf-next-title { font-size: var(--rf-h1); font-weight: 700; line-height: 1.4; color: var(--rfd-text); }
.rf-next-title.rf-latin { letter-spacing: -0.015em; line-height: 1.3; }
.rf-next-text { margin-top: .45rem; margin-bottom: .35rem; color: var(--rfd-text); font-size: var(--rf-body); line-height: 1.6; }
.rf-next-art { position: absolute; top: 50%; right: 2.2rem; width: 290px; transform: translateY(-50%); pointer-events: none; }
.rf-next-art svg { width: 100%; height: auto; display: block; }
[class*="st-key-rf_next_"] .stButton { position: relative; z-index: 1; }
[class*="st-key-rf_next_"] .stButton > button {
  min-height: 3.6rem; padding: .4rem 2.5rem; gap: .9rem; display: flex; align-items: center; justify-content: center;
}
[class*="st-key-rf_next_"] .stButton > button p { font-size: var(--rf-body); font-weight: 600; }
[class*="st-key-rf_next_"] .stButton > button > div { flex: 0 1 auto; width: auto; }
[class*="st-key-rf_next_"] .stButton > button::after {   /* arrow, painted in the button's text colour */
  content: ""; flex: 0 0 22px; width: 22px; height: 22px; background-color: currentColor;
  -webkit-mask: url("__ARROW__") center / contain no-repeat; mask: url("__ARROW__") center / contain no-repeat;
}

/* ---- stat cards -------------------------------------------------------- */
.rf-stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 1.4rem; margin: .3rem 0 1.4rem; }
.rf-stat {
  display: flex; align-items: center; gap: 1.3rem; background: var(--rfd-card);
  border: 1px solid var(--rfd-line); border-radius: 18px; padding: 1.5rem 1.6rem; box-shadow: var(--rfd-shadow);
}
.rf-stat-icon {
  flex: 0 0 76px; height: 76px; border-radius: 50%; background: var(--rfd-chip); color: var(--rfd-text);
  display: flex; align-items: center; justify-content: center;
}
.rf-stat-value { font-size: var(--rf-h1); font-weight: 700; line-height: 1.2; color: var(--rfd-text); }
.rf-stat-label { color: var(--rfd-text2); font-size: var(--rf-body); line-height: 1.5; margin-top: .1rem; }

/* ---- narrower windows: keep things from crowding ---------------------- */
@media (max-width: 1100px) {


  .rf-stat { padding: 1.1rem 1.2rem; gap: 1rem; }
  .rf-stat-icon { flex-basis: 60px; height: 60px; }
}

/* ---- phones ------------------------------------------------------------ */
@media (max-width: 640px) {
  .block-container { padding: 3.1rem 1rem 3rem; }
  .rf-tb-brand { display: flex; }
  .rf-tb-brand .rfd-logo span { font-size: var(--rf-h2); }
  .rf-tb-brand .rf-avatar { width: 44px; height: 44px; font-size: var(--rf-body); }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] [role="group"], [class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"] { height: 50px; min-height: 50px; }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] input, [class*="st-key-rf_topbar"] [data-testid="stTextInputField"] { height: 46px; }
  [class*="st-key-rf_topbar"] { margin-bottom: 1.3rem; gap: 1rem; }
  [class*="st-key-rf_topbar"] [data-testid="stHorizontalBlock"] { gap: .7rem; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(1) { flex: 1 1 auto !important; width: auto !important; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2) { flex: 0 0 50px !important; width: 50px !important; }
  /* open while it is being used OR while it still holds a search word (so the word stays readable next to its results) */
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2):is(:focus-within, :has(input:not(:placeholder-shown))) { flex: 1 1 62% !important; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(3) { display: none !important; }
  [class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"]::before { left: 12px; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2):not(:focus-within):has(input:placeholder-shown) [data-testid="stTextInputField"] { padding-left: 0; opacity: 0; }
  /* the app keeps columns side by side on a phone; number cards and button rows then
     got cut ("Full ...", "Open F..."). Number cards go two per row, button rows stack. */
  [data-testid="stMain"] [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [data-testid="stMetric"]) { flex-wrap: wrap !important; }
  [data-testid="stMain"] [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [data-testid="stMetric"]) > [data-testid="stColumn"] { flex: 1 1 calc(50% - .5rem) !important; min-width: calc(50% - .5rem) !important; }
  [data-testid="stMetric"] { padding: .7rem .85rem; }
  [data-testid="stMetricValue"] { font-size: var(--rf-h1) !important; }
  [data-testid="stMetricValue"], [data-testid="stMetricValue"] *, [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] * { white-space: normal !important; overflow: visible !important; text-overflow: clip !important; overflow-wrap: anywhere; }
  [data-testid="stMain"] [data-testid="stHorizontalBlock"]:not(:has(.rf-home-stage)):has(> [data-testid="stColumn"] .stButton):not(:has([data-testid="stMetric"])) { flex-wrap: wrap !important; }
  [data-testid="stMain"] [data-testid="stHorizontalBlock"]:not(:has(.rf-home-stage)):has(> [data-testid="stColumn"] .stButton):not(:has([data-testid="stMetric"])) > [data-testid="stColumn"] { flex: 1 1 100% !important; min-width: 100% !important; }
  .rf-page-header h1 { font-size: var(--rf-h1); }
  .rf-page-header.rf-banner { padding: 1.1rem 1.2rem 1.25rem; border-radius: 18px; margin-bottom: 1.4rem; }
  .rf-page-header.rf-banner.rf-phone-hide { display: none; }
  .rf-banner h1 { font-size: var(--rf-h1); }
  .rf-banner p { font-size: var(--rf-body); }
  .rf-banner-art { width: 60%; opacity: .8; }
  .rf-steps { margin: .3rem -.35rem 1.5rem; }
  .rf-step { gap: .7rem; padding: 0 .05rem; }
  .rf-step::before { top: 15px; }
  .rf-step.line-on::before { top: 14.5px; }
  .rf-node { width: 32px; height: 32px; font-size: var(--rf-body); }
  .rf-step-label { font-size: var(--rf-small); line-height: 1.4; }
  [class*="st-key-rf_next_"] { padding: 1.25rem 1.2rem 1.35rem; border-radius: 18px; gap: .9rem; }
  .rf-next-body { max-width: calc(100% - 108px); }
  .rf-next-eyebrow { font-size: var(--rf-small); padding: .22rem .85rem; margin-bottom: .7rem; }
  .rf-next-title { font-size: var(--rf-h1); }
  .rf-next-text { font-size: var(--rf-body); }
  .rf-next-art { width: 104px; top: .5rem; right: .3rem; transform: none; }
  [class*="st-key-rf_next_"] [data-testid="stElementContainer"]:has(.stButton),
  [class*="st-key-rf_next_"] .stButton, [class*="st-key-rf_next_"] .stButton > button { width: 100% !important; }
  .rf-stats { grid-template-columns: 1fr; gap: .8rem; }
  .rf-stat { padding: 1.1rem 1.2rem; gap: 1.1rem; border-radius: 16px; }
  .rf-stat-icon { flex-basis: 52px; height: 52px; }
  .rf-stat-icon svg { width: 27px !important; height: 27px !important; }
  .rf-stat-value { font-size: var(--rf-h1); }
  .rf-stat-label { font-size: var(--rf-body); }
}
""".replace("__ARROW__", _icon_uri("arrow", "#000000", 2.2)).replace("__SEARCH__", _icon_uri("search", "#000000", 2))


# --------------------------------------------------------------------------- #
# Compact pass (Ko Soe 2026-11-30 00:13, after seeing live v3.61 on his computer):
# his window is short (about 1130-1410 x 435-545), so the first view must show the top bar,
# a one-line banner, the whole 5-step tracker and the Next-step card with its button.
# Written in rem directly (desktop root = 16px x SCALE = 14px, phone root = 16px); text floors are
# written as max(<rem>, Npx). Comes after _CSS, so it wins at equal weight.
# Delete this block (and its use in apply_theme) to get the v3.61 look back.
# --------------------------------------------------------------------------- #
SIDEBAR_PX = 224          # desktop menu column width on screen
_D = '[data-testid="stMainBlockContainer"]:has(.rf-banner)'    # the Dashboard only
_FIT_CSS = """
/* style-only blocks take no row of their own (each one cost a gap) */
[data-testid="stMain"] [data-testid="stElementContainer"]:has([data-testid="stMarkdownContainer"] > style:only-child) { display: none; }

@media (min-width: 769px) {
  /* ---- menu column: about __SBW__ wide, one line per item where the words allow ---- */
  section[data-testid="stSidebar"][data-collapsed="false"] { width: __SBREM__ !important; min-width: __SBREM__ !important; }
  section[data-testid="stSidebar"] [data-testid="stSidebarContent"] { padding-left: 0; padding-right: 0; }
  section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] { padding: .1rem .3rem 1rem !important; }
  section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap: .45rem; }
  .rfd-logo { gap: .5rem; padding: .1rem .5rem .9rem; height: 2.2rem; }
  .rfd-logo :is(svg, img) { width: 1.7rem !important; height: 1.7rem !important; }
  .rfd-logo span { font-size: var(--rf-h2); }
  [class*="st-key-rf_nav"] button { min-height: 3.1rem; padding: .5rem .15rem .5rem .45rem; gap: .4rem; border-radius: .8rem; }
  [class*="st-key-rf_nav"] button > div { gap: .35rem; }
  .stApp [class*="st-key-rf_nav"] button p, .stApp [class*="st-key-rf_sub"] button p { font-size: var(--rf-body); line-height: 1.4; }
  [class*="st-key-rf_nav"] button::before { flex: 0 0 1.4rem; height: 1.4rem; }
  [class*="st-key-rf_nav"] button > div::before { flex: 0 0 1.3rem; width: 1.3rem; height: 1.3rem; font-size: var(--rf-small); }
  [class*="st-key-rf_navx"] button { min-height: 2.6rem; padding-top: .25rem; padding-bottom: .25rem; }
  [class*="st-key-rf_navx"] button::before { flex-basis: 1.4rem; height: 1.4rem; margin: 0; }
  [class*="st-key-rf_sub"] button { min-height: 2.5rem; padding: .3rem .4rem .3rem 3.3rem; }
  [class*="st-key-rf_sub"] button::after { left: 1.9rem; width: 1.15rem; height: 1.15rem; margin-top: -.575rem; }
  .rf-nav-gap { height: .3rem; margin: .3rem .5rem 0; }

  /* ---- top bar: lower ---- */
  .block-container { padding-top: 3.95rem; }   /* clears the 3.75rem top strip */
  [class*="st-key-rf_topbar"] { margin: 0 0 .1rem; gap: 0; }
  [class*="st-key-rf_topbar"] [data-testid="stElementContainer"]:has(.rf-tb-brand) { display: none; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(1) { flex: 0 1 15rem !important; width: 15rem !important; }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(3) { flex: 0 0 2.75rem !important; width: 2.75rem !important; }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] [role="group"],
  [class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"] { height: 2.75rem; min-height: 2.75rem; }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] input { font-size: var(--rf-body); padding-left: 1rem; height: 2.5rem; }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] button svg { width: 1.25rem; height: 1.25rem; }
  [class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"]::before { left: .95rem; width: 1.2rem; height: 1.2rem; margin-top: -.6rem; }
  [class*="st-key-rf_topbar"] [data-testid="stTextInputField"] { padding-left: 2.7rem; font-size: var(--rf-body); height: 2.5rem; }
  .rf-avatar { width: 2.75rem; height: 2.75rem; font-size: var(--rf-body); }

  /* ---- page titles a little smaller everywhere ---- */
  [data-testid="stMain"] [data-testid="stHeading"] h1 { font-size: var(--rf-h1); padding-top: .4rem; padding-bottom: .5rem; }
  .rf-page-header h1 { font-size: var(--rf-h1); }

  /* ---- Dashboard: more air between the blocks (v3.64: compact was too tight) ---- */
  __D__ { padding-bottom: 1.5rem; }
  __D__ > div > [data-testid="stVerticalBlock"], __D__ > [data-testid="stVerticalBlock"] { gap: 1rem; }

  /* banner: one line - small label, project name, sentence */
  .rf-page-header.rf-banner { display: flex; flex-wrap: wrap; align-items: baseline; gap: .1rem 1rem;
    padding: .7rem 1.4rem .8rem; margin: 0 0 1.4rem; border-radius: 1rem; }
  .rf-banner .rf-eyebrow { font-size: var(--rf-small); margin: 0; line-height: 1.5; }
  .stApp .rf-banner h1, .stApp .rf-banner h1.rf-latin { font-size: var(--rf-h1); line-height: 1.4; }
  .rf-banner p { font-size: var(--rf-body); margin: 0; line-height: 1.5; }
  .rf-banner-art { width: 38%; }

  /* tracker: smaller circles, one-line names */
  .rf-steps { margin: .4rem 0 1.4rem; }
  .rf-step { gap: .35rem; }
  .rf-step::before { top: 1.05rem; }
  .rf-step.line-on::before { top: 1rem; }
  .rf-node { width: 2.2rem; height: 2.2rem; font-size: var(--rf-body); }
  .rf-step-label { font-size: var(--rf-body); line-height: 1.4; max-width: 13rem; }
  __D__ [data-testid="stCaptionContainer"] { margin: -.5rem 0 0; }
  __D__ [data-testid="stCaptionContainer"] p { line-height: 1.4; }

  /* next-step card */
  [class*="st-key-rf_next_"] { border-radius: 1rem; padding: .9rem 1.4rem 1rem; margin: 0; gap: .3rem; }
  .rf-next-body { max-width: calc(100% - 13rem); }
  .rf-next-eyebrow { font-size: var(--rf-small); line-height: 1.4; padding: .15rem .8rem; margin-bottom: .35rem; }
  .rf-next-title, .rf-next-title.rf-latin { font-size: var(--rf-h1); line-height: 1.35; }
  .rf-next-text { font-size: var(--rf-body); line-height: 1.5; margin: .1rem 0 1rem; }
  .rf-next-art { width: 10.5rem; right: 1.6rem; }
  [class*="st-key-rf_next_"] .stButton > button { min-height: 2.9rem; padding: .2rem 1.8rem; gap: .6rem; }
  [class*="st-key-rf_next_"] .stButton > button p { font-size: var(--rf-body); }
  [class*="st-key-rf_next_"] .stButton > button::after { flex: 0 0 1.25rem; width: 1.25rem; height: 1.25rem; }

  /* number cards: one tidy row of four small cards */
  .rf-stats { grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 1rem; margin: 0 0 1rem; }
  .rf-stat { gap: .8rem; padding: .8rem 1.1rem; border-radius: .9rem; min-width: 0; }
  .rf-stat-icon { flex: 0 0 2.9rem; height: 2.9rem; }
  .rf-stat-icon svg { width: 1.5rem !important; height: 1.5rem !important; }
  .rf-stat-value { font-size: var(--rf-h1); line-height: 1.15; }
  .rf-stat-label { font-size: var(--rf-body); line-height: 1.35; margin: 0; }

  /* the three boxes under the cards */
  __D__ [data-testid="stExpander"] summary { padding: .45rem .9rem; }

  /* ---- reading floor for typed / chosen values and drop-down lines (were 11.2px) ---- */
  [data-testid="stSelectbox"] input, [data-testid="stMultiSelect"] input,
  [data-testid="stMain"] :is([data-testid="stTextInputField"], textarea, [data-testid="stNumberInput"] input, [data-testid="stDateInput"] input) { font-size: var(--rf-body); }
  :is([data-testid="stSelectboxVirtualDropdown"], [data-testid="stMultiSelectDropdown"]) :is(li, [role="option"], [role="option"] *, li *) { font-size: var(--rf-body) !important; }
}

/* narrow desktop windows: cards two by two rather than squeezed */
@media (min-width: 769px) and (max-width: 1000px) {
  .rf-stats { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}

/* ---- phones: smaller headings, less padding; number cards two by two ---- */
@media (max-width: 640px) {
  .block-container { padding: 2.9rem .85rem 2rem; }
  __D__ > div > [data-testid="stVerticalBlock"], __D__ > [data-testid="stVerticalBlock"] { gap: .7rem; }
  [class*="st-key-rf_topbar"] { margin-bottom: .2rem; gap: .6rem; }
  .rf-tb-brand .rfd-logo span { font-size: var(--rf-h2); }
  .rf-tb-brand .rfd-logo :is(svg, img) { width: 1.7rem !important; height: 1.7rem !important; }
  .rf-tb-brand .rf-avatar { width: 2.4rem; height: 2.4rem; font-size: var(--rf-body); }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] [role="group"], [class*="st-key-rf_topbar"] [data-testid="stTextInputRootElement"] { height: 2.75rem; min-height: 2.75rem; }
  [class*="st-key-rf_topbar"] [data-testid="stSelectbox"] input, [class*="st-key-rf_topbar"] [data-testid="stTextInputField"] { height: 2.5rem; font-size: var(--rf-body); }
  [class*="st-key-rf_topbar"] [data-testid="stColumn"]:nth-child(2) { flex: 0 0 2.75rem !important; width: 2.75rem !important; }
  [data-testid="stMain"] [data-testid="stHeading"] h1 { font-size: var(--rf-h1); }
  .rf-page-header h1 { font-size: var(--rf-h1); }
  .rf-page-header.rf-banner { display: flex; flex-wrap: wrap; align-items: baseline; gap: 0 .7rem; padding: .6rem .9rem .7rem; margin: 0 0 1rem; border-radius: .9rem; }
  .rf-banner .rf-eyebrow { font-size: var(--rf-small); margin: 0; flex: 1 0 100%; }
  .stApp .rf-banner h1, .stApp .rf-banner h1.rf-latin { font-size: var(--rf-h1); line-height: 1.4; }
  .rf-banner p { font-size: var(--rf-body); margin: 0; line-height: 1.5; }
  .rf-steps { margin: .3rem -.3rem 1rem; }
  .rf-step { gap: .3rem; }
  .rf-step::before { top: 13px; }
  .rf-step.line-on::before { top: 12.5px; }
  .rf-node { width: 28px; height: 28px; font-size: var(--rf-body); }
  .rf-step-label { font-size: var(--rf-small); line-height: 1.35; }
  [class*="st-key-rf_next_"] { padding: .85rem .95rem 1rem; border-radius: .9rem; gap: .5rem; margin: 0; }
  .rf-next-body { max-width: calc(100% - 84px); }
  .rf-next-eyebrow { font-size: var(--rf-small); padding: .15rem .7rem; margin-bottom: .4rem; }
  .rf-next-title, .rf-next-title.rf-latin { font-size: var(--rf-h1); line-height: 1.35; }
  .rf-next-text { font-size: var(--rf-body); margin: .1rem 0 1rem; line-height: 1.5; }
  .rf-next-art { width: 80px; top: .5rem; right: .4rem; }
  [class*="st-key-rf_next_"] .stButton > button { min-height: 2.8rem; }
  [class*="st-key-rf_next_"] .stButton > button p { font-size: var(--rf-body); }
  .rf-stats { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .5rem; margin: 0 0 1rem; }
  .rf-stat { padding: .6rem .7rem; gap: .6rem; border-radius: .8rem; min-width: 0; }
  .rf-stat-icon { flex: 0 0 2.4rem; height: 2.4rem; }
  .rf-stat-icon svg { width: 1.25rem !important; height: 1.25rem !important; }
  .rf-stat-value { font-size: var(--rf-h1); line-height: 1.2; }
  .rf-stat-label { font-size: var(--rf-small); line-height: 1.35; margin: 0; overflow-wrap: anywhere; }
  __D__ [data-testid="stExpander"] summary { padding: .55rem .9rem; }
}
""".replace("__D__", _D).replace("__SBREM__", _rem(SIDEBAR_PX / SCALE if SCALE else SIDEBAR_PX)).replace("__SBW__", f"{SIDEBAR_PX}px")


def _vars_css(mode: str) -> str:
    pal = _PALETTES[mode]
    return ":root{" + "".join(f"--rfd-{k}:{v};" for k, v in pal.items()) + f"color-scheme:{mode};" + "}"


def current_mode() -> str:
    """"light" or "dark": the mode last passed to apply_theme() in this session."""
    return st.session_state.get("_rf_mode", "light")


# Dark mode, interactive tables (st.dataframe / st.data_editor): these are painted by
# Streamlit on a canvas in Streamlit's own theme, which the Light/Dark buttons of the app
# cannot switch. As the tables are black/white/grey only, the picture is turned over
# instead (white -> near-black, dark text -> light). A display workaround, not a theme
# setting: delete this block to get the light tables back. The small pop-up that opens
# while typing in a cell is drawn outside the table and keeps Streamlit's light look.
# Leftovers pass: the same is done for charts (st.bar_chart) and for the sound recorder box
# (st.audio_input), which Streamlit also paints in its own light theme. Bars are drawn
# near-black (CHART_COLOR), so turned over they show near-white in dark.
_DARK_GRID_CSS = """
[data-testid="stDataFrame"] > * { filter: invert(.85) hue-rotate(180deg); }
[data-testid="stVegaLiteChart"] { filter: invert(.85) hue-rotate(180deg); }
[data-testid="stAudioInput"] > :not(label):not([data-testid="stWidgetLabel"]) { filter: invert(.85) hue-rotate(180deg); }
"""


def apply_theme(mode: str = "light", font_scale: float = 1.0) -> None:
    """Inject the ResearchFlow CSS. Call once, right after st.set_page_config().

    mode: "light" (default; old calls apply_theme() are unchanged) or "dark".
          Dark = near-black page, dark-grey cards, white text; the active stage
          and the main button turn white with black text. Warning and error
          notes keep their own colours in both. Light mode has one cyan accent
          (#0891B2, v3.65 — Ko Soe's pick) for solid fills, links and focus;
          dark mode uses a lighter cyan (#22D3EE) for the same elements.
    font_scale: the user's font-size setting (v3.64): 0.9 small, 1.0 normal,
          1.15 large. Multiplies the root size, desktop and phone alike.
    """
    mode = "dark" if str(mode).lower() == "dark" else "light"
    st.session_state["_rf_mode"] = mode
    st.markdown(f"<style>{px_to_rem(floor_fonts(_CSS))}\n{_vars_css(mode)}{_DARK_GRID_CSS if mode == 'dark' else ''}\n{_scale_css(font_scale)}\n{_FIT_CSS}</style>",
                unsafe_allow_html=True)


def _latin(text) -> str:
    """CSS class for text with no Myanmar script (only then is letter-spacing applied)."""
    return " rf-latin" if str(text).isascii() else ""


_LOGO_BRAIN = "data:image/png;base64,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"
# v-theme 2026-12-04: brain badge (Ko Soe's logo pick #4) in the old 34x34 logo slot.
# The brain is a white-on-black picture used as a mask, painted in --rfd-badge-fg.
_LOGO_ICON = "data:image/png;base64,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"
# v3.91: one logo everywhere — bold gold brain on dark green (same picture as the app/tab icon).
_LOGO_SVG = ('<img src="' + _LOGO_ICON + '" width="40" height="40" style="width:2.5rem;height:2.5rem;border-radius:50%;display:block;flex:0 0 auto" alt="" aria-hidden="true"/>')


def _logo_html(name: str = "ResearchFlow Master") -> str:
    return f'<div class="rfd-logo">{_LOGO_SVG}<span class="{_latin(name).strip()}">{_esc(name)}</span></div>'


# --------------------------------------------------------------------------- #
# Sidebar
# --------------------------------------------------------------------------- #
def _norm_stages(stages) -> list[dict]:
    """Accept dicts {"label","pages","icon"} or tuples (label, pages[, icon])."""
    out = []
    for i, s in enumerate(stages):
        if isinstance(s, dict):
            label = s.get("label") or s.get("name") or f"Stage {i + 1}"
            pages, icon = s.get("pages") or [label], s.get("icon")
        else:
            label = s[0]
            pages = s[1] if len(s) > 1 else [label]
            icon = s[2] if len(s) > 2 else None
        pages = [pages] if isinstance(pages, str) else list(pages)
        out.append({"label": str(label), "pages": pages,
                    "icon": icon or _STAGE_ICONS[i % len(_STAGE_ICONS)]})
    return out


def _goto(page) -> None:
    """Button callback: runs before the rerun, so no st.rerun() is needed."""
    st.session_state["rf_page"] = page
    st.session_state["_rf_clicked"] = True


def render_sidebar(stages, current_page=None, page_labels=None, page_icons=None,
                   top_items=None, bottom_items=None, stage_targets=None):
    """Draw the sidebar (logo + numbered stages; the active one is a solid pill) and return the selected page.

    stages: list of {"label": str, "pages": [str, ...], "icon": optional icon name}
            (or tuples (label, pages[, icon])). Pages are shown only under the
            active stage, and only when that stage has more than one page.
    current_page: the page the app currently considers active.
    page_labels:  optional {page: text shown} for the pages under a stage (e.g. Myanmar names).
    page_icons:   optional {page: icon name}; the small icon in front of a page under a stage.
    top_items / bottom_items: optional lists of (page, label, icon) drawn above / below the
                  stages, for pages outside the stages (Dashboard, New project, ...).
    stage_targets: optional list, one page per stage: the page a stage button opens
                  (default: the stage's first page).
    """
    page_labels, page_icons = page_labels or {}, page_icons or {}
    top_items, bottom_items = list(top_items or []), list(bottom_items or [])
    items = _norm_stages(stages)
    all_pages = [p for s in items for p in s["pages"]] + [t[0] for t in top_items + bottom_items]
    ss = st.session_state

    # A sidebar click made on this run wins. Otherwise follow the app's own page,
    # including pages outside the stages (e.g. Dashboard): then no stage is lit.
    if ss.pop("_rf_clicked", False) and ss.get("rf_page") in all_pages:
        page = ss["rf_page"]
    elif current_page is not None:
        page = current_page
    else:
        page = ss.get("rf_page")
        if page not in all_pages:
            page = all_pages[0] if all_pages else None
    ss["rf_page"] = page

    active = next((i for i, s in enumerate(items) if page in s["pages"]), None)

    # Stage icons are painted by CSS on the button's ::before (st.button labels can't hold SVG).
    # They are CSS masks filled with the button's text colour, so they follow light / dark.
    icon_css = []

    def _extra(group, tag):
        for i, it in enumerate(group):
            p, label = it[0], it[1]
            icon = it[2] if len(it) > 2 else "document"
            prefix = "rf_navxon_" if p == page else "rf_navx_"
            st.button(str(label), key=f"{prefix}{tag}{i}", on_click=_goto, args=(p,))
            uri = _icon_uri(icon)
            icon_css.append(f'.st-key-{prefix}{tag}{i} button::before{{-webkit-mask-image:url("{uri}");mask-image:url("{uri}")}}')

    with st.sidebar:
        st.markdown(_logo_html(), unsafe_allow_html=True)
        _extra(top_items, "t")
        for i, s in enumerate(items):
            on = i == active
            prefix = "rf_navon_" if on else "rf_nav_"
            # The stage number is not typed into the label: it is drawn by CSS as a
            # small circle, like the mockup.
            st.button(s["label"], key=f"{prefix}{i}",
                      on_click=_goto, args=(page if on else (
                          stage_targets[i] if stage_targets and i < len(stage_targets)
                          and stage_targets[i] in s["pages"] else s["pages"][0]),))
            uri = _icon_uri(s["icon"])
            icon_css.append(
                f'.st-key-{prefix}{i} button::before{{-webkit-mask-image:url("{uri}");mask-image:url("{uri}")}}'
                f'.st-key-{prefix}{i} button > div::before{{content:"{i + 1}"}}'
            )
            if on and len(s["pages"]) > 1:
                for j, p in enumerate(s["pages"]):
                    pon = p == page
                    skey = f"{'rf_subon_' if pon else 'rf_sub_'}{i}_{j}"
                    st.button(str(page_labels.get(p, p)), key=skey, on_click=_goto, args=(p,))
                    suri = _icon_uri(page_icons.get(p, "document"))
                    icon_css.append(f'.st-key-{skey} button::after{{-webkit-mask-image:url("{suri}");mask-image:url("{suri}")}}')
        if bottom_items:
            st.markdown('<div class="rf-nav-gap"></div>', unsafe_allow_html=True)
        _extra(bottom_items, "b")
        st.markdown(f"<style>{''.join(icon_css)}</style>", unsafe_allow_html=True)
    return page


# --------------------------------------------------------------------------- #
# Top bar
# --------------------------------------------------------------------------- #
def _tb_changed(flag_key: str) -> None:
    st.session_state[flag_key] = True


def render_topbar(projects, current=None, initials: str = "SM", key: str = "main",
                  search_placeholder: str = "Search project...", show_search: bool = True):
    """Top bar of the mockup: project picker pill, search field, round initials avatar.
    On a phone: logo + avatar on one row, then the picker and a round search button
    (tap it and it opens into a field).

    Look only. The caller decides what a new selection or a search text means.

    projects: list of project names.   current: the project the app has open.
    Returns the selected project name (current, unless the user just picked another).
    The search text is in st.session_state[f"rf_tbq_{key}"] (empty string when unused).
    """
    projects = [str(p) for p in projects]
    ss = st.session_state
    sel_key, q_key, flag = f"rf_tbsel_{key}", f"rf_tbq_{key}", f"_rf_tbchg_{key}"
    current = str(current) if current is not None else (projects[0] if projects else None)
    if current is not None and current not in projects:
        projects = [current] + projects
    # A pick made by the user on this run wins; otherwise the picker follows the app.
    if not ss.pop(flag, False) and current is not None and ss.get(sel_key) != current:
        ss[sel_key] = current
    avatar = f'<div class="rf-avatar" aria-label="User">{_esc(initials)}</div>'
    try:
        box = st.container(key=f"rf_topbar_{key}")
    except TypeError:
        box = st.container()
    with box:
        # phone-only row (hidden on wide screens, where the logo sits in the sidebar)
        st.markdown(f'<div class="rf-tb-brand">{_logo_html()}{avatar}</div>', unsafe_allow_html=True)
        c1, c2, c3 = st.columns([2, 6, 1])
        with c1:
            selected = st.selectbox("Project", projects, key=sel_key, label_visibility="collapsed",
                                    on_change=_tb_changed, args=(flag,)) if projects else None
        with c2:
            if show_search:
                st.text_input("Search", key=q_key, placeholder=search_placeholder, label_visibility="collapsed")
        with c3:
            st.markdown(avatar, unsafe_allow_html=True)
    return selected


# --------------------------------------------------------------------------- #
# Page header
# --------------------------------------------------------------------------- #
_BANNER_ART = (
    '<svg viewBox="0 0 400 160" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
    '<path class="rf-a1" d="M0 160C70 152 120 118 180 80 250 36 310 10 400 0v160z"/>'
    '<path class="rf-a2" d="M110 160c50-14 92-44 146-70 52-25 92-36 144-38v108z"/>'
    '<path class="rf-a3" d="M230 160c36-12 66-30 98-44 26-11 48-15 72-15v59z"/></svg>'
)


def page_header(title: str, subtitle: str = "", eyebrow: str = "", banner: bool = False,
                hide_on_phone: bool = False) -> None:
    """Page title with an optional subtitle.

    eyebrow: optional small label above the title (shown in small capitals when it is English).
    banner:  True draws the grey header banner card of the dashboard mockup.
    hide_on_phone: with banner=True, do not show the banner on a phone (the mockup's
                   phone screen has no banner; the project name is in the picker).
    Old calls page_header(title) and page_header(title, subtitle) work unchanged.
    """
    eye = f'<div class="rf-eyebrow{_latin(eyebrow)}">{_esc(eyebrow)}</div>' if eyebrow else ""
    sub = f"<p>{_esc(subtitle)}</p>" if subtitle else ""
    art = f'<div class="rf-banner-art">{_BANNER_ART}</div>' if banner else ""
    cls = "rf-page-header rf-banner" if banner else "rf-page-header"
    if banner and hide_on_phone:
        cls += " rf-phone-hide"
    st.markdown(f'<div class="{cls}">{art}{eye}<h1 class="{_latin(title).strip()}">{_esc(title)}</h1>{sub}</div>',
                unsafe_allow_html=True)


def title_icon(icon: str) -> None:
    """Put a line icon in front of the page title drawn by st.title() on this page
    (replaces the emoji that used to be typed into the title). Call once per page."""
    uri = _icon_uri(icon)
    st.markdown(
        '<style>.stApp [data-testid="stMain"] [data-testid="stHeading"] h1::before{content:"";display:inline-block;'
        'width:1.05em;height:1.05em;margin-right:.45em;vertical-align:-.16em;background-color:currentColor;'
        f'-webkit-mask:url("{uri}") center / contain no-repeat;mask:url("{uri}") center / contain no-repeat}}</style>',
        unsafe_allow_html=True)


def render_icon_sheet(names=None) -> None:
    """Every icon with its name and where it is used (for review)."""
    names = list(names or ICON_USES.keys())
    cells = "".join(
        f'<div class="rf-stat" style="padding:.8rem 1rem;gap:.9rem"><div class="rf-stat-icon" style="flex:0 0 3.25rem;height:3.25rem">'
        f'{_svg(n, 28, "currentColor", 2)}</div><div><div style="font-weight:700;color:var(--rfd-text)">{_esc(n)}</div>'
        f'<div class="rf-stat-label" style="font-size:var(--rf-body)">{_esc(ICON_USES.get(n, ""))}</div></div></div>' for n in names)
    st.markdown(f'<div class="rf-stats" style="grid-template-columns:repeat(auto-fit,minmax(18.75rem,1fr));gap:.8rem">{cells}</div>',
                unsafe_allow_html=True)


def render_banner(title: str, subtitle: str = "", eyebrow: str = "Project dashboard",
                  hide_on_phone: bool = False) -> None:
    """Grey header banner card: small label, big bold name, subtitle."""
    page_header(title, subtitle, eyebrow=eyebrow, banner=True, hide_on_phone=hide_on_phone)


# --------------------------------------------------------------------------- #
# Progress tracker
# --------------------------------------------------------------------------- #
def _norm_status(stage_status) -> list[tuple[str, str]]:
    """Accept {label: status}, [(label, status)] or [{"label":..,"status":..}]."""
    pairs = stage_status.items() if isinstance(stage_status, dict) else stage_status
    out = []
    for p in pairs:
        label, status = (p["label"], p.get("status")) if isinstance(p, dict) else (p[0], p[1])
        s = str(status).lower()
        if s in ("done", "complete", "completed", "finished"):
            s = "done"
        elif s in ("current", "active", "in_progress", "doing"):
            s = "current"
        else:
            s = "todo"
        out.append((str(label), s))
    return out


def render_progress(stage_status) -> None:
    """Horizontal step tracker with numbered circles.

    done    = solid circle with the number in the opposite colour; the line between
              two done steps (and into the current step) is solid and thicker.
    current = ring in the solid colour with a bold number and bold label.
    to do   = card-coloured circle with a grey outline and number.
    """
    parts, prev_done = [], False
    for i, (label, status) in enumerate(_norm_status(stage_status)):
        line_on = i > 0 and prev_done and status in ("done", "current")
        cls = f"rf-step {status}" + (" line-on" if line_on else "")
        inner = str(i + 1)
        parts.append(f'<div class="{cls}" role="listitem"><div class="rf-node">{inner}</div>'
                     f'<div class="rf-step-label">{_esc(label)}</div></div>')
        prev_done = status == "done"
    # Single line, no blank lines: keeps Markdown from treating the HTML as code.
    st.markdown(f'<div class="rf-steps" role="list">{"".join(parts)}</div>', unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Next-step card
# --------------------------------------------------------------------------- #
_NEXT_ART = (
    '<svg viewBox="0 0 240 170" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
    '<path class="rf-a1" d="M10 118C-6 70 40 30 96 34c34 2 50-26 86-14 38 12 56 60 34 98-18 32-66 46-112 42-50-4-84-12-94-42z"/>'
    '<path class="rf-a2" d="M96 138c-22-34 8-78 50-84 38-5 74 16 78 50 4 30-20 58-56 62-32 3-58-8-72-28z"/>'
    '<path class="rf-paper" d="M70 24h52l26 26v76a9 9 0 0 1-9 9H70a9 9 0 0 1-9-9V33a9 9 0 0 1 9-9z" stroke-width="3.2" stroke-linejoin="round"/>'
    '<path class="rf-pen" d="M122 24v18a8 8 0 0 0 8 8h18" stroke-width="3.2" stroke-linejoin="round"/>'
    '<path class="rf-pen" d="M77 66h48M77 82h48M77 98h48M77 114h30" stroke-width="3.2" stroke-linecap="round"/>'
    '<circle class="rf-dot" cx="156" cy="124" r="31"/>'
    '<path class="rf-dot-pen" d="M156 140v-31M143 121.5l13-13 13 13" stroke-width="4" '
    'stroke-linecap="round" stroke-linejoin="round"/></svg>'
)


def _next_art(icon: str = "") -> str:
    """The card drawing. With an icon name: the grey shapes with that line icon, large,
    and a small solid circle holding an arrow (so the drawing matches the next task)."""
    if not icon or icon not in _ICONS:
        return _NEXT_ART
    return (
        '<svg viewBox="0 0 240 170" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path class="rf-a1" d="M10 118C-6 70 40 30 96 34c34 2 50-26 86-14 38 12 56 60 34 98-18 32-66 46-112 42-50-4-84-12-94-42z"/>'
        '<path class="rf-a2" d="M96 138c-22-34 8-78 50-84 38-5 74 16 78 50 4 30-20 58-56 62-32 3-58-8-72-28z"/>'
        '<g class="rf-pen rf-big-icon" transform="translate(46 18) scale(4.7)" stroke-width="1.15" '
        f'stroke-linecap="round" stroke-linejoin="round">{_ICONS[icon]}</g>'
        '<circle class="rf-dot" cx="168" cy="128" r="27"/>'
        '<path class="rf-dot-pen" d="M156 128h24M170 118l10 10-10 10" stroke-width="4" '
        'stroke-linecap="round" stroke-linejoin="round"/></svg>')


def render_next_step(title: str, text: str, button_label: str, key: str, eyebrow: str = "Next step",
                     icon: str = "") -> bool:
    """Light-grey call-to-action card with a "Next step" pill and a solid pill button.
    Returns True on the run where the button was clicked."""
    try:
        box = st.container(key=f"rf_next_{key}")   # keyed container => stylable card (Streamlit >= 1.39)
    except TypeError:
        box = st.container()                       # older Streamlit: works, just unstyled
    with box:
        st.markdown(
            f'<div class="rf-next-body"><div class="rf-next-eyebrow">{_esc(eyebrow)}</div>'
            f'<div class="rf-next-title{_latin(title)}">{_esc(title)}</div>'
            f'<div class="rf-next-text">{_esc(text)}</div></div>'
            f'<div class="rf-next-art">{_next_art(icon)}</div>',
            unsafe_allow_html=True,
        )
        return bool(st.button(button_label, key=key, type="primary"))


# --------------------------------------------------------------------------- #
# Stat cards
# --------------------------------------------------------------------------- #
def render_stat_cards(items) -> None:
    """Row of small number cards (wraps to a single column on phones).

    items: list of {"value": 24, "label": "Interviews done", "icon": "people"}
           or tuples (value, label[, icon]). Icons: people, document, bars, waveform, cube.
    """
    cards = []
    for it in items:
        if isinstance(it, dict):
            value, label, icon = it.get("value", ""), it.get("label", ""), it.get("icon", "bars")
        else:
            value, label = it[0], it[1]
            icon = it[2] if len(it) > 2 else "bars"
        cards.append(
            f'<div class="rf-stat"><div class="rf-stat-icon">{_svg(icon, 38, "currentColor", 2.2)}</div>'
            f'<div><div class="rf-stat-value">{_esc(value)}</div>'
            f'<div class="rf-stat-label">{_esc(label)}</div></div></div>'
        )
    st.markdown(f'<div class="rf-stats">{"".join(cards)}</div>', unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Usage example
# --------------------------------------------------------------------------- #
def _usage_example():
    """
    Usage in app.py (logic unchanged; only the presentation calls are new):

        import streamlit as st
        import rf_design as rf

        st.set_page_config(page_title="ResearchFlow Master", layout="wide")
        rf.apply_theme(mode="light")          # or mode="dark"

        STAGES = [
            {"label": "Brief & Proposal",      "pages": ["Brief", "Proposal"]},
            {"label": "Research Design",       "pages": ["Design", "Questionnaire"]},
            {"label": "Fieldwork",             "pages": ["Fieldwork"]},
            {"label": "Transcripts & Cleansing", "pages": ["Transcripts", "Cleansing"]},
            {"label": "Analysis & Reports",    "pages": ["Analysis", "Reports"]},
        ]

        page = rf.render_sidebar(STAGES, st.session_state.get("page", "Brief"))
        st.session_state["page"] = page

        picked = rf.render_topbar(["CMHL 2027", "YKKO"], current="CMHL 2027", initials="SM")
        # if picked != current project: the app switches project here (its own logic)

        rf.render_banner("CMHL 2027", "Track your research project at every stage.")   # dashboard
        # other pages:  rf.page_header("Research Design", "CMHL 2027")
        rf.render_progress([("Brief & Proposal", "done"), ("Research Design", "done"),
                            ("Fieldwork", "done"), ("Transcripts & Cleansing", "current"),
                            ("Analysis & Reports", "todo")])

        if rf.render_next_step("Upload interview transcripts",
                               "Add files or confirm with your fieldwork team.",
                               "Go to Transcripts", key="next_transcripts"):
            st.session_state["page"] = "Transcripts"
            st.rerun()

        rf.render_stat_cards([
            {"value": 24, "label": "Interviews done",  "icon": "people"},
            {"value": 22, "label": "Transcripts ready", "icon": "document"},
            {"value": 1,  "label": "Reports ready",     "icon": "bars"},
        ])

    Needed for a fully black & white look: .streamlit/config.toml, so built-in
    widgets (slider track, focus borders, anything this CSS cannot reach) use
    black instead of Streamlit's default red accent:

        [theme]
        primaryColor = "#14926E"
        backgroundColor = "#FFFFFF"
        secondaryBackgroundColor = "#F0F2F3"
        textColor = "#1C1E20"
        font = "sans serif"

    Dark mode is done by this module's CSS on top of that light Streamlit theme
    (the same way the app does its dark mode today). Things CSS cannot reach keep
    Streamlit's light look in dark mode: dataframe grids, charts, the audio
    recorder's waveform.

    Styling hooks for your own code: wrap content in st.container(key="rf_card_xyz")
    to get a rounded card.

    Not black & white on purpose: st.error keeps its colours; st.warning is
    yellow text with a ⚠️ sign and no background (v3.67, Ko Soe's pick).
    """
