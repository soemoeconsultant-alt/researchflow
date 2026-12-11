"""
rf_themes.py — PowerPoint-style theme colours for rf_report_design.py
(2026-12-11, owner direction: add theme colours like PowerPoint's picker).

A theme = colour scheme (lt1, dk1, lt2, dk2, accent1-6) + heading/body
fonts, exactly the slots PowerPoint stores in a:clrScheme / a:fontScheme.
Choosing a theme recolours the whole report: to_report_theme() maps the
slots onto ReportTheme roles (spec mapping: accent1 -> primary,
accent2 -> accent, light1 -> background, dark1 -> text, major font ->
heading, minor font -> body), with a contrast guard so white headline
text and dark body text stay readable on every theme.

Exact vs approximate palettes:
  * Office Theme is EXACT (from the python-pptx reference theme XML).
  * Every other palette is an APPROXIMATION sampled from our v4 theme
    previews (files/template-previews-v4/) and the theme's known design
    character. Exact values live in the .thmx / ppt/theme/themeN.xml of
    the target PowerPoint version — extract and drop them into THEMES
    below when available; nothing else needs to change.

Picker grid: theme_color_grid() returns the PowerPoint picker layout —
Theme Colors row (lt1, dk1, lt2, dk2, accent1-6), five tint/shade rows
under each column (Lighter 80/60/40%, Darker 25/50% — the standard
OOXML lumMod/lumOff steps, applied here as RGB mixes toward white/black,
visually equivalent for swatches), plus the Standard Colors row.
"""

from dataclasses import dataclass

from rf_report_design import ReportTheme


@dataclass(frozen=True)
class PowerPointTheme:
    name: str
    lt1: str          # Light 1  — main background
    dk1: str          # Dark 1   — main text
    lt2: str          # Light 2  — secondary background
    dk2: str          # Dark 2   — secondary text
    accents: tuple    # accent1 .. accent6 (chart colours, in order)
    heading_font: str = "Calibri"
    body_font: str = "Calibri"
    exact: bool = False   # True only when palette came from theme XML


# PowerPoint "Standard Colors" row (fixed across themes).
STANDARD_COLORS = ("C00000", "FF0000", "FFC000", "FFFF00", "92D050",
                   "00B050", "00B0F0", "0070C0", "002060", "7030A0")

_SLOT_NAMES = ("Light 1", "Dark 1", "Light 2", "Dark 2",
               "Accent 1", "Accent 2", "Accent 3",
               "Accent 4", "Accent 5", "Accent 6")

# Picker variant rows under each theme colour (PowerPoint order).
VARIANT_LABELS = ("Lighter 80%", "Lighter 60%", "Lighter 40%",
                  "Darker 25%", "Darker 50%")


def _t(name, lt1, dk1, lt2, dk2, accents, heading="Calibri",
       body="Calibri", exact=False):
    return PowerPointTheme(name, lt1, dk1, lt2, dk2, tuple(accents),
                           heading, body, exact)


# Registry. Office Theme exact; all others approximate (see docstring).
THEMES = {t.name: t for t in [
    _t("Office Theme", "FFFFFF", "000000", "EEECE1", "1F497D",
       ("4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"),
       exact=True),
    _t("Facet", "FFFFFF", "262626", "EAF2F8", "1F3864",
       ("2E9CCA", "7FB069", "2A9D8E", "1F3864", "8FCAE3", "6A7B98"),
       heading="Calibri Light"),
    _t("Integral", "FFFFFF", "262626", "FBE9D9", "5B7C99",
       ("E87722", "5B7C99", "849EB5", "EE9A5B", "7A9B3A", "392F29")),
    _t("Ion", "FFFFFF", "262626", "EAF1F8", "2E75B6",
       ("2E75B6", "ED7D31", "FFC000", "5B9BD5", "70AD47", "A5A5A5")),
    _t("Ion Boardroom", "FFFFFF", "1A1A1A", "EDEBE6", "232A35",
       ("232A35", "C9A227", "5C6B7A", "8F782C", "3E5C76", "A6A6A6")),
    _t("Organic", "FDF8EE", "2F2A24", "F1E8D2", "56442F",
       ("7A9B3A", "C98A2D", "A9C46B", "56442F", "4E7A5A", "E8CCA1")),
    _t("Retrospect", "FBF3E8", "33261C", "F3E3D3", "5E4939",
       ("A0512C", "BC8666", "7F6D5C", "C98A2D", "6B7F5E", "DBBDA4"),
       heading="Georgia"),
    _t("Slice", "FFFFFF", "1A1A1A", "EAF0F7", "2E6FA7",
       ("2E6FA7", "E4002B", "DCB42F", "6DA66B", "F74932", "404040")),
    _t("Wisp", "FFFFFF", "263238", "EDF2F3", "294D56",
       ("5D787F", "8FA8AD", "294D56", "A8C3BC", "C9A227", "7A8B99"),
       heading="Calibri Light"),
    _t("Banded", "FFFFFF", "262626", "E9F2EE", "2E7D5B",
       ("2E7D5B", "468EBC", "E5B413", "83B29E", "C0504D", "5B7C99")),
    _t("Basis", "FFFFFF", "262626", "F2EEE9", "595959",
       ("E4572E", "3E7AAE", "17A398", "F2B705", "7A4E9E", "8C8C8C")),
    _t("Berlin", "FFFFFF", "1A1A1A", "E8ECF3", "203764",
       ("305496", "ED7D31", "FFC000", "5B9BD5", "70AD47", "A5A5A5")),
    _t("Circuit", "FFFFFF", "0B1220", "E6F2F5", "10182B",
       ("0C4257", "00B0C7", "057D93", "C9A227", "2E9CCA", "5C6B7A")),
    _t("Dividend", "FFFFFF", "1A1A1A", "EFEAD8", "14213D",
       ("14213D", "C9A227", "3D485F", "776730", "5B7C99", "A6A6A6"),
       heading="Georgia"),
    _t("Droplet", "FFFFFF", "14313D", "E7F3F6", "0F3E58",
       ("2EA2B1", "7BC4CE", "42687D", "0F3E58", "6C8A9B", "F2B705")),
    _t("Frame", "FFFFFF", "1D2127", "EAF1FD", "1A6CEB",
       ("1A6CEB", "F6CF59", "5793F0", "1D2127", "8FB7F5", "C0504D")),
    _t("Gallery", "FDFBF7", "2B2620", "F3EDE2", "6B5B43",
       ("9E845D", "BAA78B", "6B5B43", "8A9B7A", "C9A227", "5C6B7A"),
       heading="Georgia"),
    _t("Main Event", "FFFFFF", "000000", "F2F2F2", "404040",
       ("D92323", "E4B818", "822727", "BF8F00", "595959", "262626"),
       heading="Arial"),
    _t("Metropolitan", "FFFFFF", "1F2733", "ECEFF2", "2E3A45",
       ("2E3A45", "E6B23C", "5C6B7A", "AA8B3F", "3E7AAE", "A6A6A6")),
    _t("Parallax", "FFFFFF", "16283D", "EAF1F8", "1B3556",
       ("1B3556", "F2C14E", "3E6E9E", "6E9CC0", "A5C4DD", "C0504D")),
    _t("Savon", "FDFBF8", "33262B", "F5ECEF", "6B4A55",
       ("9B6B7A", "C4A3AD", "6B4A55", "8A9B7A", "C9A227", "A6A6A6"),
       heading="Georgia"),
    _t("View", "FFFFFF", "262626", "F2F2F2", "595959",
       ("404040", "2E75B6", "A6A6A6", "ED7D31", "70AD47", "FFC000"),
       heading="Calibri Light"),
    _t("Wood Type", "FBF5EA", "2E2015", "F1E4CF", "5E4939",
       ("7B4B2A", "C9A227", "A67C52", "5E4939", "8C6D4F", "6B7F5E"),
       heading="Georgia"),
]}

THEME_NAMES = list(THEMES)


# ------------------------------------------------------------ colour maths
def _channels(hex_color):
    v = str(hex_color).replace("#", "")
    return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))


def _hex(rgb):
    return "".join(f"{max(0, min(255, round(c))):02X}" for c in rgb)


def tint(hex_color, amount):
    """Mix toward white by amount 0..1 (PowerPoint 'Lighter')."""
    return _hex(tuple(c + (255 - c) * amount
                      for c in _channels(hex_color)))


def shade(hex_color, amount):
    """Mix toward black by amount 0..1 (PowerPoint 'Darker')."""
    return _hex(tuple(c * (1 - amount) for c in _channels(hex_color)))


def _luminance(hex_color):
    def lin(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (lin(c) for c in _channels(hex_color))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    la, lb = _luminance(a), _luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def _darken_for_white(hex_color, min_ratio=4.5):
    """Darken in shade steps until white text on it is readable."""
    color = hex_color
    for _ in range(12):
        if contrast(color, "FFFFFF") >= min_ratio:
            return color
        color = shade(color, 0.12)
    return color


def _lighten_for_ink(hex_color, ink, min_ratio=4.5):
    """Lighten in tint steps until dark ink text on it is readable."""
    color = hex_color
    for _ in range(12):
        if contrast(color, ink) >= min_ratio:
            return color
        color = tint(color, 0.18)
    return color


# ------------------------------------------------------------- picker grid
def theme_color_grid(theme):
    """PowerPoint picker data for one theme.

    Returns {name, exact, columns: [{slot, base, variants[5]} x10],
    standard: [10 hex]} — columns in picker order lt1, dk1, lt2, dk2,
    accent1-6; variants Lighter 80/60/40%, Darker 25/50%.
    """
    if isinstance(theme, str):
        theme = THEMES[theme]
    bases = (theme.lt1, theme.dk1, theme.lt2, theme.dk2) + theme.accents
    columns = []
    for slot, base in zip(_SLOT_NAMES, bases):
        columns.append({
            "slot": slot,
            "base": base,
            "variants": [tint(base, 0.8), tint(base, 0.6),
                         tint(base, 0.4), shade(base, 0.25),
                         shade(base, 0.5)],
        })
    return {"name": theme.name, "exact": theme.exact,
            "variant_labels": list(VARIANT_LABELS),
            "columns": columns, "standard": list(STANDARD_COLORS)}


# ------------------------------------------------------- theme -> report
def to_report_theme(theme, client_name="SAMPLE CLIENT"):
    """Map a PowerPoint theme onto ReportTheme roles.

    Spec mapping: accent1 -> primary, accent2 -> accent, lt1 ->
    background, dk1 -> text, dk2 -> muted, major/minor -> fonts.
    Contrast guard: primary is darkened until white headline text
    passes 4.5:1; accent_soft (cover title on primary, hero-card
    background under ink text) is lightened until ink passes 4.5:1.
    Chart colours stay the theme's accent1-6 as-is.
    """
    if isinstance(theme, str):
        theme = THEMES[theme]
    a = theme.accents
    ink = theme.dk1
    primary = _darken_for_white(a[0])
    return ReportTheme(
        name=f"PowerPoint theme: {theme.name}",
        primary=primary,
        primary_mid=_darken_for_white(a[0], min_ratio=3.0),
        accent=a[1],
        accent_soft=_lighten_for_ink(tint(a[1], 0.35), ink),
        takeaway_bg=tint(a[1], 0.88),
        ink=ink,
        muted=theme.dk2,
        surface=tint(a[0], 0.92),
        border=tint(ink, 0.82),
        white=theme.lt1 if contrast(theme.lt1, ink) >= 4.5 else "FFFFFF",
        series=(a[0], a[1], a[2]),
        accents=tuple(a),
        heading_font=theme.heading_font,
        body_font=theme.body_font,
        client_name=client_name,
    )


def report_theme(name, client_name="SAMPLE CLIENT"):
    """Convenience: report_theme('Facet') -> ReportTheme for slide calls."""
    return to_report_theme(THEMES[name], client_name=client_name)
