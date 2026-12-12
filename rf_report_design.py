"""
rf_report_design.py — owner's report style as code design (2026-12-11).

Converted from the owner's own report templates (style only — no client
content, names, logos or numbers are copied or shipped). Layout language
follows files/report-style-spec-2026-12-09.md and his slide samples:
  * 16:9 (13.333 x 7.5 in), one slide = one question + headline conclusion
  * ALL-CAPS section label, headline conclusion, KEY TAKEAWAY box
  * big-number heroes: mean X.XX / 5.0, Top-Box / T2B %, N = base
  * charts split Total / Segment A / Segment B, N= on every series
  * evidence = question code + wording + verbatim quote + n=X of Y + source
  * straight header bands, circle page number, footer project + date
  * no diagonal decoration, no cartoon illustration
Colours and fonts are per-client parameters (ReportTheme). The default
palette is the spec's green + gold; override per project, never hard-code
one client's colours into a deck.

Evidence rules enforced in code:
  * base < 10  -> percentage is NOT shown; "(*)" flag + count/base shown
  * every series carries its own base; quote text passes through verbatim
  * numbers are formatted here, never invented here — callers pass
    Python-counted values from the project's own data.

Dependency: python-pptx. All elements are editable native shapes/tables.
"""

from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN = 0.62
CONTENT_W = SLIDE_W - 2 * MARGIN
SMALL_BASE = 10  # base below this: flag (*), never show a bare %


# ---------------------------------------------------------------- theme
@dataclass
class ReportTheme:
    """Per-client colours + fonts. Hex without '#'."""
    name: str = "Owner style default (green + gold)"
    primary: str = "06562C"        # dark band / cover background
    primary_mid: str = "277E3E"    # section labels, Total series
    accent: str = "FFC000"         # gold accent, rules, pills
    accent_soft: str = "FFCB4A"    # hero cards, cover title
    takeaway_bg: str = "FDE8D7"    # KEY TAKEAWAY cream box
    ink: str = "0F172A"            # body text (near-black navy)
    muted: str = "475569"          # secondary text
    surface: str = "F2F2F2"        # table alt rows / panels
    border: str = "D9D9D9"
    warning: str = "C00000"        # negatives / friction only
    white: str = "FFFFFF"
    # chart series: Total / Segment A / Segment B
    series: tuple = ("277E3E", "E8A317", "156082")
    # theme accent1-6 for dashboard/chart palettes (rf_themes.py);
    # empty = derive palette from the roles above (owner default)
    accents: tuple = ()
    heading_font: str = "Plus Jakarta Sans"
    body_font: str = "Arial"
    client_name: str = "SAMPLE CLIENT"


DEFAULT_THEME = ReportTheme()


def _rgb(hex_color):
    v = str(hex_color).replace("#", "").strip()
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


# ------------------------------------------------------- evidence format
def format_mean(value, scale=5.0):
    """Mean hero, e.g. '4.43 / 5.0'. Scale always stated."""
    return f"{value:.2f} / {scale:.1f}"


def format_pct(value, base):
    """Percentage with small-base rule: base < 10 -> '(*)', no % shown."""
    if base is not None and base < SMALL_BASE:
        return "(*)"
    return f"{value:.1f}%" if abs(value - round(value)) > 0.05 else f"{value:.0f}%"


def format_count(count, base):
    """Count form for tiny bases, e.g. '2 of 2 (*)'."""
    flag = " (*)" if base < SMALL_BASE else ""
    return f"{count} of {base}{flag}"


def base_label(name, base):
    return f"{name} [N={base}]"

def _mix(color_a, color_b, t):
    """Blend two hex colours; t=0 -> a, t=1 -> b. (Canonical copy —
    rf_more_design / rf_visual_design import this; do not duplicate.)"""
    a = [int(str(color_a).replace("#", "")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(str(color_b).replace("#", "")[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(a[i] + (b[i] - a[i]) * t):02X}" for i in range(3))


def _text_on(bg_hex, theme):
    """Readable text colour on a filled shape (relative luminance)."""
    v = str(bg_hex).replace("#", "")
    r, g, b = (int(v[i:i + 2], 16) / 255 for i in (0, 2, 4))
    lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
    return theme.white if lum < 0.45 else theme.ink


def _check_count(label, count, base, where):
    if count < 0 or count > base:
        raise ValueError(f"{where}: count {count} for {label!r} "
                         f"outside base {base}")


def _share(count, base):
    """'% of base' text; small base -> count form + (*), no bare %."""
    if base < SMALL_BASE:
        return f"{count} of {base} (*)"
    return _pct_text(100.0 * count / base, base)



# ---------------------------------------------------------------- helpers
def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs


def save_report(prs, output_path):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return str(output_path)


def _slide(prs, theme, bg=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(bg or theme.white)
    return slide


def _rect(slide, x, y, w, h, fill, line=None, rounded=False, line_w=1.0):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shape.adjustments[0] = 0.08
        except Exception:
            pass
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = _rgb(line)
        shape.line.width = Pt(line_w)
    shape.shadow.inherit = False
    return shape


def _line(slide, x1, y1, x2, y2, color, width=1.0):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = _rgb(color)
    conn.line.width = Pt(width)
    conn.shadow.inherit = False
    return conn


def _txt(slide, x, y, w, h, text, size=12, bold=False, color="0F172A",
         font="Arial", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         italic=False, line_spacing=1.05):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        for run in p.runs:
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.italic = italic
            run.font.name = font
            run.font.color.rgb = _rgb(color)
    return box


def _pill(slide, x, y, text, theme, w=1.15):
    """Question-code tag, e.g. [Q: GN9] — black pill, white text."""
    _rect(slide, x, y, w, 0.26, theme.ink, rounded=True)
    _txt(slide, x, y + 0.015, w, 0.24, text, size=8.5, bold=True,
         color=theme.white, font=theme.body_font, align=PP_ALIGN.CENTER)


def _page_circle(slide, page, theme):
    if page is None:
        return
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(SLIDE_W - 0.72),
                                 Inches(0.14), Inches(0.5), Inches(0.5))
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(theme.primary_mid)
    shp.line.color.rgb = _rgb(theme.white)
    shp.line.width = Pt(1.5)
    shp.shadow.inherit = False
    _txt(slide, SLIDE_W - 0.72, 0.2, 0.5, 0.4, str(page), size=16,
         color=theme.white, font=theme.body_font, align=PP_ALIGN.CENTER)


def _footer(slide, theme, project, date, dark=False):
    color = theme.white if dark else theme.muted
    _txt(slide, MARGIN, SLIDE_H - 0.34, 8.5, 0.25,
         f"{project}  |  {date}" if date else project,
         size=8.5, color=color, font=theme.body_font)
    _txt(slide, SLIDE_W - MARGIN - 3.4, SLIDE_H - 0.34, 3.4, 0.25,
         "Confidential — do not reshare.", size=8.5, italic=True,
         color=color, font=theme.body_font, align=PP_ALIGN.RIGHT)


def _header(slide, theme, section, headline, page=None):
    """Straight primary band: gold section label + white headline."""
    _rect(slide, 0, 0, SLIDE_W, 1.32, theme.primary)
    _rect(slide, 0, 1.32, SLIDE_W, 0.045, theme.accent)
    _txt(slide, MARGIN, 0.14, CONTENT_W - 0.8, 0.3, section.upper(),
         size=12, bold=True, color=theme.accent_soft, font=theme.body_font)
    _txt(slide, MARGIN, 0.42, CONTENT_W - 0.8, 0.85, headline,
         size=25, bold=True, color=theme.white, font=theme.heading_font,
         line_spacing=1.0)
    _page_circle(slide, page, theme)
    return 1.55  # content top


def _takeaway(slide, theme, x, y, w, text, h=0.92):
    """KEY TAKEAWAY cream box with gold left bar (owner's exec style)."""
    _rect(slide, x, y, w, h, theme.takeaway_bg, rounded=True)
    _rect(slide, x, y, 0.07, h, theme.accent)
    _txt(slide, x + 0.22, y + 0.1, w - 0.44, 0.25, "KEY TAKEAWAY",
         size=10.5, bold=True, color=theme.ink, font=theme.body_font)
    _txt(slide, x + 0.22, y + 0.34, w - 0.44, h - 0.4, text,
         size=14.5, bold=True, italic=True, color=theme.ink,
         font=theme.body_font, line_spacing=1.05)


def _table(slide, theme, x, y, w, col_widths, rows, header=True,
           font_size=11, header_size=11, row_h=0.42, aligns=None):
    """Editable native table; primary header row, alternating surface rows."""
    n_rows, n_cols = len(rows), len(col_widths)
    total_h = row_h * n_rows
    frame = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y),
                                   Inches(w), Inches(total_h))
    table = frame.table
    scale = w / sum(col_widths)
    for j, cw in enumerate(col_widths):
        table.columns[j].width = Inches(cw * scale)
    for i, row in enumerate(rows):
        table.rows[i].height = Inches(row_h)
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.09)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            is_head = header and i == 0
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(
                theme.primary if is_head else
                (theme.surface if i % 2 == 0 else theme.white))
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = str(value)
            p.alignment = (aligns[j] if aligns else PP_ALIGN.LEFT)
            for run in p.runs:
                run.font.size = Pt(header_size if is_head else font_size)
                run.font.bold = is_head
                run.font.name = theme.body_font
                run.font.color.rgb = _rgb(theme.white if is_head else theme.ink)
    return y + total_h


# ------------------------------------------------------------------ slides
def add_cover_slide(prs, theme=DEFAULT_THEME, title="", subtitle="",
                    prepared_by="", role="", date="", sample=False):
    """Full primary cover: gold CAPS title, italic subtitle, prepared-by."""
    slide = _slide(prs, theme, bg=theme.primary)
    _txt(slide, MARGIN, 0.55, CONTENT_W, 0.35, theme.client_name.upper(),
         size=14, bold=True, color=theme.accent_soft, font=theme.body_font,
         align=PP_ALIGN.CENTER)
    _txt(slide, MARGIN, 1.55, CONTENT_W, 1.9, title.upper(),
         size=40, bold=True, color=theme.accent_soft,
         font=theme.heading_font, align=PP_ALIGN.CENTER, line_spacing=1.05)
    if subtitle:
        _txt(slide, MARGIN, 3.35, CONTENT_W, 0.6, subtitle,
             size=19, italic=True, color=theme.white,
             font=theme.body_font, align=PP_ALIGN.CENTER)
    _rect(slide, SLIDE_W / 2 - 0.55, 4.15, 1.1, 0.05, theme.accent)
    if sample:
        _pill(slide, SLIDE_W / 2 - 0.85, 4.45, "SAMPLE DATA", theme, w=1.7)
    prep = "\n".join(p for p in
                     ["Prepared by", prepared_by, role, date] if p)
    _txt(slide, MARGIN, SLIDE_H - 1.55, 4.6, 1.2, prep, size=12.5,
         italic=True, color=theme.accent_soft, font=theme.body_font,
         line_spacing=1.15)
    _txt(slide, MARGIN, SLIDE_H - 0.4, CONTENT_W, 0.25,
         "Highly confidential — for internal use only, do not reshare.",
         size=9, italic=True, color=theme.white, font=theme.body_font,
         align=PP_ALIGN.CENTER)
    return slide


def add_section_divider(prs, theme=DEFAULT_THEME, number=1, title="",
                        pillars=None, base_line="", page=None):
    """Section divider: gold bar, SECTION n, big title, pillar labels."""
    slide = _slide(prs, theme, bg=theme.primary)
    _rect(slide, MARGIN, 1.7, 0.09, 2.5, theme.accent)
    _txt(slide, MARGIN + 0.35, 1.75, CONTENT_W - 0.4, 0.4,
         f"SECTION {number}", size=15, bold=True, color=theme.accent_soft,
         font=theme.body_font)
    _txt(slide, MARGIN + 0.35, 2.15, CONTENT_W - 0.4, 1.5, title,
         size=38, bold=True, color=theme.white, font=theme.heading_font,
         line_spacing=1.05)
    if pillars:
        _txt(slide, MARGIN + 0.35, 3.95, CONTENT_W - 0.4, 0.5,
             "   •   ".join(pillars), size=15, color=theme.accent_soft,
             font=theme.body_font)
    if base_line:
        _txt(slide, MARGIN + 0.35, 4.6, CONTENT_W - 0.4, 0.4, base_line,
             size=13, italic=True, color=theme.white, font=theme.body_font)
    _page_circle(slide, page, theme)
    return slide


def add_headline_hero_slide(prs, theme=DEFAULT_THEME, section="",
                            headline="", takeaway="", heroes=None,
                            insights=None, project="", date="", page=None):
    """Executive style (owner's sample): dark primary background, gold
    headline, KEY TAKEAWAY box, gold hero cards, insight columns below.
    heroes: [{label, value, sub, q}] — value pre-formatted by caller
    (format_mean / format_pct / f'N = {base}'). insights: [(lead, text)]."""
    heroes = heroes or []
    slide = _slide(prs, theme, bg=theme.primary)
    _txt(slide, MARGIN, 0.42, CONTENT_W - 0.8, 0.32, section.upper(),
         size=13, bold=True, color=theme.accent_soft, font=theme.body_font)
    _txt(slide, MARGIN, 0.74, CONTENT_W - 0.8, 0.85, headline,
         size=34 if len(headline or "") <= 70 else
         (27 if len(headline or "") <= 110 else 22),
         bold=True, color=theme.accent_soft,
         font=theme.heading_font, line_spacing=1.0)
    _page_circle(slide, page, theme)
    y = 1.68
    if takeaway:
        _takeaway(slide, theme, MARGIN, y, CONTENT_W, takeaway, h=0.95)
        y += 1.12
    if heroes:
        gap = 0.28
        card_w = (CONTENT_W - gap * (len(heroes) - 1)) / len(heroes)
        for i, hero in enumerate(heroes):
            x = MARGIN + i * (card_w + gap)
            _rect(slide, x, y, card_w, 1.95, theme.accent_soft, rounded=True)
            _txt(slide, x + 0.22, y + 0.16, card_w - 1.5, 0.3,
                 hero.get("label", "").upper(), size=11.5, bold=True,
                 color=theme.ink, font=theme.body_font)
            if hero.get("q"):
                _pill(slide, x + card_w - 1.32, y + 0.14,
                      f"[Q: {hero['q']}]", theme, w=1.12)
            _txt(slide, x + 0.15, y + 0.55, card_w - 0.3, 0.85,
                 hero.get("value", ""), size=42, bold=True, color=theme.ink,
                 font=theme.heading_font, align=PP_ALIGN.CENTER)
            _txt(slide, x + 0.22, y + 1.42, card_w - 0.44, 0.48,
                 hero.get("sub", ""), size=11, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.CENTER,
                 line_spacing=1.05)
        y += 2.15
    if insights:
        gap = 0.35
        col_w = (CONTENT_W - gap * (len(insights) - 1)) / len(insights)
        for i, (lead, text) in enumerate(insights):
            x = MARGIN + i * (col_w + gap)
            _txt(slide, x, y, col_w, 0.32, lead, size=12.5, bold=True,
                 color=theme.accent_soft, font=theme.body_font)
            _txt(slide, x, y + 0.32, col_w, 0.95, text, size=11.5,
                 color=theme.white, font=theme.body_font, line_spacing=1.1)
    _footer(slide, theme, project, date, dark=True)
    return slide


def add_chart_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                    question="", categories=None, series=None,
                    insight="", project="", date="", page=None):
    """Grouped bars Total / A / B. series: [{name, base, values:[%]}].
    Base < 10: bar greyed, label '(*) n=base', no % (evidence rule).
    Delta vs Total in points shown for A/B when bases allow."""
    categories = categories or []
    series = series or []
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    # legend with bases
    lx = MARGIN
    for i, s in enumerate(series):
        color = theme.series[i % len(theme.series)]
        _rect(slide, lx, y + 0.04, 0.3, 0.2, color)
        label = base_label(s["name"], s["base"])
        _txt(slide, lx + 0.38, y, 2.6, 0.3, label, size=11.5, bold=True,
             color=theme.ink, font=theme.body_font)
        lx += 3.1
    chart_top = y + 0.5
    chart_bottom = 5.95 if insight else 6.55
    chart_h = chart_bottom - chart_top
    axis_x, axis_w = MARGIN + 0.55, CONTENT_W - 0.75
    for grid in (0, 25, 50, 75, 100):
        gy = chart_bottom - chart_h * grid / 100
        _line(slide, axis_x, gy, axis_x + axis_w, gy,
              theme.border, width=0.75)
        _txt(slide, MARGIN - 0.05, gy - 0.11, 0.5, 0.22, f"{grid}%",
             size=9, color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.RIGHT)
    if categories and series:
        group_w = axis_w / len(categories)
        bar_w = min(0.52, (group_w - 0.5) / len(series))
        total_vals = series[0]["values"]
        for ci, cat in enumerate(categories):
            gx = axis_x + ci * group_w + (group_w - bar_w * len(series)) / 2
            for si, s in enumerate(series):
                value = s["values"][ci]
                small = s["base"] < SMALL_BASE
                bh = chart_h * max(0, min(100, value)) / 100
                color = theme.border if small else \
                    theme.series[si % len(theme.series)]
                _rect(slide, gx + si * bar_w, chart_bottom - bh,
                      bar_w - 0.06, bh, color)
                if small:
                    label = f"(*) n={s['base']}"
                elif si == 0:
                    label = format_pct(value, s["base"])
                else:
                    delta = value - total_vals[ci]
                    label = f"{format_pct(value, s['base'])} ({delta:+.0f})"
                _txt(slide, gx + si * bar_w - 0.22,
                     chart_bottom - bh - 0.3, bar_w + 0.38, 0.26, label,
                     size=10, bold=True, color=theme.ink,
                     font=theme.body_font, align=PP_ALIGN.CENTER)
            _txt(slide, axis_x + ci * group_w, chart_bottom + 0.08,
                 group_w, 0.3, cat, size=11.5, bold=True, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.CENTER)
    if insight:
        _rect(slide, MARGIN, 6.42, CONTENT_W, 0.62, theme.surface,
              rounded=True)
        _rect(slide, MARGIN, 6.42, 0.07, 0.62, theme.accent)
        _txt(slide, MARGIN + 0.22, 6.52, CONTENT_W - 0.44, 0.45,
             f"Insight: {insight}", size=12, color=theme.ink,
             font=theme.body_font, line_spacing=1.05)
    _footer(slide, theme, project, date)
    return slide


def add_evidence_slide(prs, theme=DEFAULT_THEME, section="",
                       headline="", question="", quote="", n=None,
                       total=None, source="", rows=None, project="",
                       date="", page=None, finding="",
                       evidence_summary="", interpretation="",
                       implication="", recommendation="",
                       priority=""):
    """Findings-first slide (owner 2026-12-12): business analysis,
    not rewritten talk.

    Headline = finding conclusion. Then, in order: Evidence summary
    (n=X, pattern) -> Interpretation (why it matters) -> Business
    implication -> Recommendation / action. ONE short verbatim
    quote maximum, small, at the foot as proof — never the headline,
    never bulk. Legacy rows [(theme, direct_voice, action)] still
    render, but direct voice is NOT repeated per row: only the
    single quote proof shows."""
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    blocks = []
    if finding and finding.strip() != (headline or "").strip():
        blocks.append(("FINDING", finding))
    ev = evidence_summary
    if not ev and n is not None and total is not None:
        ev = f"n={n} of {total}"
    if ev:
        blocks.append(("EVIDENCE", ev))
    if question and not blocks:
        blocks.append(("QUESTION", question))
    if interpretation:
        blocks.append(("INTERPRETATION — WHY IT MATTERS",
                       interpretation))
    if implication:
        blocks.append(("BUSINESS IMPLICATION", implication))
    rec = recommendation
    if priority and rec:
        rec = f"{rec}  (Priority: {priority})"
    if rec:
        blocks.append(("RECOMMENDATION / ACTION", rec))
    if not blocks and rows:
        # Legacy content: finding -> action only, no voice column.
        for theme_share, _voice, action in rows[:4]:
            blocks.append(("FINDING", str(theme_share)))
            if action:
                blocks.append(("RECOMMENDATION / ACTION", str(action)))
    quote_h = 0.92 if quote else 0.0
    avail = 6.95 - y - quote_h
    if blocks:
        bh = min(1.28, avail / len(blocks))
        for label, text in blocks:
            _rect(slide, MARGIN, y, CONTENT_W, bh - 0.14,
                  theme.surface, rounded=True)
            _rect(slide, MARGIN, y, 0.07, bh - 0.14, theme.accent)
            _txt(slide, MARGIN + 0.25, y + 0.09, CONTENT_W - 0.5,
                 0.26, label, size=10.5, bold=True,
                 color=theme.primary_mid, font=theme.body_font)
            _txt(slide, MARGIN + 0.25, y + 0.36, CONTENT_W - 0.5,
                 bh - 0.46, text,
                 size=13 if len(text) <= 180 else 11.5,
                 color=theme.ink, font=theme.body_font,
                 line_spacing=1.08)
            y += bh
    if quote:
        qy = max(y + 0.06, 6.95 - quote_h)
        _rect(slide, MARGIN, qy, CONTENT_W, 0.82, theme.takeaway_bg,
              rounded=True)
        _rect(slide, MARGIN, qy, 0.07, 0.82, theme.accent)
        _txt(slide, MARGIN + 0.25, qy + 0.08, CONTENT_W - 0.5, 0.42,
             f'Proof: "{quote}"',
             size=11.5 if len(quote) <= 160 else 10, italic=True,
             color=theme.ink, font=theme.body_font,
             line_spacing=1.05)
        meta = []
        if n is not None and total is not None:
            meta.append(f"n={n} of {total}")
        if source:
            meta.append(f"Source: {source}")
        if meta:
            _txt(slide, MARGIN + 0.25, qy + 0.54, CONTENT_W - 0.5,
                 0.24, "  |  ".join(meta), size=10, bold=True,
                 color=theme.primary_mid, font=theme.body_font)
    _footer(slide, theme, project, date)
    return slide

def add_persona_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                      number=1, label="", motive="", profile=None,
                      ratings=None, quote="", n=None, total=None,
                      source="", project="", date="", page=None):
    """Persona card in owner's shape: #n, CAPS label, CAPS motive,
    profile table, ratings bars, verbatim quote with n=X of Y + source.
    profile: [(item, detail)]; ratings: [(item, mean)] on 5-point scale."""
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    # left identity card
    card_w = 4.1
    _rect(slide, MARGIN, y, card_w, 2.0, theme.primary, rounded=True)
    _txt(slide, MARGIN + 0.25, y + 0.18, card_w - 0.5, 0.55,
         f"PERSONA #{number}", size=15, bold=True,
         color=theme.accent_soft, font=theme.body_font)
    _txt(slide, MARGIN + 0.25, y + 0.58, card_w - 0.5, 0.85,
         label.upper(), size=21, bold=True, color=theme.white,
         font=theme.heading_font, line_spacing=1.05)
    _rect(slide, MARGIN + 0.25, y + 1.48, 0.7, 0.045, theme.accent)
    _txt(slide, MARGIN + 0.25, y + 1.6, card_w - 0.5, 0.32,
         f"MOTIVE: {motive.upper()}", size=12, bold=True,
         color=theme.accent_soft, font=theme.body_font)
    if profile:
        _table(slide, theme, MARGIN, y + 2.2, card_w, [1.55, 2.55],
               [["PROFILE", "DETAIL"]] + [list(p) for p in profile],
               font_size=10.5, header_size=10, row_h=0.4)
    # right: ratings + quote
    rx = MARGIN + card_w + 0.45
    rw = CONTENT_W - card_w - 0.45
    _txt(slide, rx, y, rw, 0.32, "RATINGS (MEAN / 5.0)", size=12,
         bold=True, color=theme.primary_mid, font=theme.body_font)
    ry = y + 0.45
    for item, mean in (ratings or []):
        _txt(slide, rx, ry, 2.5, 0.3, item, size=11.5, color=theme.ink,
             font=theme.body_font)
        bar_x, bar_w = rx + 2.6, rw - 3.55
        _rect(slide, bar_x, ry + 0.03, bar_w, 0.24, theme.surface)
        _rect(slide, bar_x, ry + 0.03, bar_w * max(0, min(5, mean)) / 5,
              0.24, theme.primary_mid)
        _txt(slide, bar_x + bar_w + 0.12, ry, 0.85, 0.3,
             format_mean(mean), size=11, bold=True, color=theme.ink,
             font=theme.body_font)
        ry += 0.48
    if quote:
        qy = max(ry + 0.25, 5.35)
        _rect(slide, rx, qy, rw, 1.15, theme.takeaway_bg, rounded=True)
        _rect(slide, rx, qy, 0.07, 1.15, theme.accent)
        _txt(slide, rx + 0.25, qy + 0.12, rw - 0.5, 0.6, f'"{quote}"',
             size=13, italic=True, color=theme.ink, font=theme.body_font,
             line_spacing=1.1)
        meta = []
        if n is not None and total is not None:
            meta.append(f"n={n} of {total}")
        if source:
            meta.append(f"Source: {source}")
        _txt(slide, rx + 0.25, qy + 0.8, rw - 0.5, 0.28,
             "  |  ".join(meta), size=10.5, bold=True,
             color=theme.primary_mid, font=theme.body_font)
    _footer(slide, theme, project, date)
    return slide


def add_positioning_map_slide(prs, theme=DEFAULT_THEME, section="",
                              headline="", x_label="", y_label="",
                              brands=None, attributes=None, series=None,
                              project="", date="", page=None):
    """2-axis positioning map (left) + personality attribute bars
    Total/A/B (right). brands: [(name, x 0-100, y 0-100)];
    attributes: [(name, [total, a, b])]; series: [(name, base)]."""
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    # map panel
    mx, my, mw, mh = MARGIN, y + 0.15, 5.9, 4.35
    _rect(slide, mx, my, mw, mh, theme.white, line=theme.border,
          rounded=True)
    px, py, pw, ph = mx + 0.55, my + 0.4, mw - 1.1, mh - 0.95
    _rect(slide, px, py, pw / 2, ph / 2, theme.surface)
    _rect(slide, px + pw / 2, py + ph / 2, pw / 2, ph / 2, theme.surface)
    _line(slide, px + pw / 2, py, px + pw / 2, py + ph, theme.border)
    _line(slide, px, py + ph / 2, px + pw, py + ph / 2, theme.border)
    _line(slide, px, py + ph, px + pw, py + ph, theme.muted)
    _line(slide, px, py, px, py + ph, theme.muted)
    dot_colors = [theme.primary_mid, theme.series[1], theme.series[2],
                  theme.warning, theme.primary]
    for i, (name, bx, by) in enumerate(brands or []):
        cx = px + pw * max(0, min(100, bx)) / 100
        cy = py + ph * (1 - max(0, min(100, by)) / 100)
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.11),
                                     Inches(cy - 0.11), Inches(0.22),
                                     Inches(0.22))
        dot.fill.solid()
        dot.fill.fore_color.rgb = _rgb(dot_colors[i % len(dot_colors)])
        dot.line.color.rgb = _rgb(theme.white)
        dot.line.width = Pt(1.25)
        dot.shadow.inherit = False
        _txt(slide, cx - 0.75, cy - 0.42, 1.5, 0.26, name, size=11,
             bold=True, color=theme.ink, font=theme.body_font,
             align=PP_ALIGN.CENTER)
    _txt(slide, px, my + mh - 0.42, pw, 0.28, x_label, size=10.5,
         bold=True, color=theme.muted, font=theme.body_font,
         align=PP_ALIGN.CENTER)
    _txt(slide, mx + 0.22, my + 0.1, mw - 0.44, 0.28, y_label, size=10.5,
         bold=True, color=theme.muted, font=theme.body_font)
    # attribute bars right (clear of the map panel — no overlap)
    rx = mx + mw + 0.5
    rw = SLIDE_W - MARGIN - rx
    _txt(slide, rx, y + 0.15, rw, 0.32, "PERSONALITY ATTRIBUTES (%)",
         size=12, bold=True, color=theme.primary_mid, font=theme.body_font)
    ly = y + 0.52
    lx = rx
    for i, (name, base) in enumerate(series or []):
        _rect(slide, lx, ly + 0.03, 0.28, 0.18,
              theme.series[i % len(theme.series)])
        _txt(slide, lx + 0.34, ly, 1.75, 0.28, base_label(name, base),
             size=10.5, bold=True, color=theme.ink, font=theme.body_font)
        lx += 2.05
    ay = ly + 0.48
    for name, values in (attributes or []):
        _txt(slide, rx, ay, rw, 0.28, name, size=11.5, bold=True,
             color=theme.ink, font=theme.body_font)
        ay += 0.3
        for i, value in enumerate(values):
            base = series[i][1] if series and i < len(series) else None
            small = base is not None and base < SMALL_BASE
            bar_w = (rw - 1.15) * max(0, min(100, value)) / 100
            _rect(slide, rx, ay, max(bar_w, 0.04), 0.2,
                  theme.border if small
                  else theme.series[i % len(theme.series)])
            label = f"(*) n={base}" if small else format_pct(value, base)
            _txt(slide, rx + bar_w + 0.1, ay - 0.02, 1.05, 0.24, label,
                 size=10, bold=True, color=theme.ink, font=theme.body_font)
            ay += 0.26
        ay += 0.14
    _footer(slide, theme, project, date)
    return slide


def add_data_table_slide(prs, theme=DEFAULT_THEME, section="",
                         headline="", question="", col_widths=None,
                         rows=None, footnote="", project="", date="",
                         page=None):
    """Appendix / data table: section-bar table, base in footnote.
    Caller formats % cells with format_pct so small bases show (*)."""
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.45
    rows = rows or []
    col_widths = col_widths or [CONTENT_W / max(1, len(rows[0]))] * len(rows[0])
    n = max(1, len(rows))
    row_h = min(0.52, (6.55 - y) / n)
    end_y = _table(slide, theme, MARGIN, y, CONTENT_W, col_widths, rows,
                   font_size=11.5, header_size=11, row_h=row_h,
                   aligns=[PP_ALIGN.LEFT] +
                   [PP_ALIGN.CENTER] * (len(col_widths) - 1))
    if footnote:
        _txt(slide, MARGIN, end_y + 0.14, CONTENT_W, 0.55, footnote,
             size=10, italic=True, color=theme.muted, font=theme.body_font,
             line_spacing=1.1)
    _footer(slide, theme, project, date)
    return slide


# ---------------------------------------------------------- dashboard slide
def _panel_data(panel):
    """Validate one dashboard panel; return (labels, counts, base, pcts).

    Data is counts only — percentages are computed here from the counts
    (largest-remainder rounding, so displayed % always sum to 100.0).
    An explicit base must equal the sum of counts, otherwise the panel
    would misstate its base, so that is an error, not a silent fix.
    """
    data = panel.get("data") or []
    if not data:
        raise ValueError(f"dashboard panel {panel.get('title')!r}: no data")
    labels, counts = [], []
    for label, count in data:
        if count < 0:
            raise ValueError(f"dashboard panel {panel.get('title')!r}: "
                             f"negative count for {label!r}")
        labels.append(str(label))
        counts.append(count)
    base = sum(counts)
    if base <= 0:
        raise ValueError(f"dashboard panel {panel.get('title')!r}: "
                         "counts sum to zero")
    if panel.get("base") is not None and panel["base"] != base:
        raise ValueError(f"dashboard panel {panel.get('title')!r}: base "
                         f"{panel['base']} != sum of counts {base}")
    raw = [100.0 * c / base for c in counts]
    pcts = [int(r * 10) / 10 for r in raw]  # floor to 0.1
    remainder = round(100.0 - sum(pcts), 1)
    order = sorted(range(len(raw)),
                   key=lambda i: raw[i] * 10 - int(raw[i] * 10),
                   reverse=True)
    i = 0
    while remainder > 0.05 and order:
        pcts[order[i % len(order)]] = round(
            pcts[order[i % len(order)]] + 0.1, 1)
        remainder = round(remainder - 0.1, 1)
        i += 1
    return labels, counts, base, pcts


def _pct_text(pct, base):
    """'60%' / '33.3%'; small base -> '(*)' and no % (evidence rule)."""
    if base < SMALL_BASE:
        return "(*)"
    return f"{pct:.0f}%" if abs(pct - round(pct)) < 0.05 else f"{pct:.1f}%"


def _panel_palette(theme):
    if theme.accents:  # PowerPoint theme chosen: chart colours = accent1-6
        return list(theme.accents)
    return [theme.primary_mid, theme.accent, theme.series[2],
            theme.series[1], theme.muted, theme.primary]


def _draw_donut(slide, theme, x, y, w, h, labels, counts, base, pcts):
    palette = _panel_palette(theme)
    d = min(1.42, h - 0.18)
    cx, cy = x + 0.14, y + (h - d) / 2
    start = 270.0  # 12 o'clock, clockwise
    for i, count in enumerate(counts):
        if count == 0:
            continue
        sweep = 360.0 * count / base
        # BLOCK_ARC angles must stay in [0, 360]: split at the boundary
        remaining, angle = sweep, start
        while remaining > 0.01:
            seg_start = angle % 360.0
            chunk = min(remaining, 360.0 - seg_start)
            if chunk >= 359.9:  # full ring needs a hairline gap
                chunk = 359.9
            arc = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, Inches(cx),
                                         Inches(cy), Inches(d), Inches(d))
            arc.adjustments[0] = seg_start * 0.6  # DrawingML angle unit
            arc.adjustments[1] = (seg_start + chunk) * 0.6
            arc.adjustments[2] = 0.24             # ring thickness ratio
            arc.fill.solid()
            arc.fill.fore_color.rgb = _rgb(palette[i % len(palette)])
            arc.line.color.rgb = _rgb(theme.white)
            arc.line.width = Pt(1.5)
            arc.shadow.inherit = False
            angle += chunk
            remaining -= chunk
        start += sweep
    # legend right of the ring: swatch, label, count + %
    lx = cx + d + 0.18
    lw = x + w - lx - 0.1
    row_h = min(0.34, (h - 0.1) / max(1, len(labels)))
    ly = y + (h - row_h * len(labels)) / 2
    for i, (label, count, pct) in enumerate(zip(labels, counts, pcts)):
        _rect(slide, lx, ly + 0.045, 0.17, 0.17, palette[i % len(palette)])
        value = (f"{count} ({_pct_text(pct, base)})" if base >= SMALL_BASE
                 else f"{count} of {base} (*)")
        _txt(slide, lx + 0.24, ly, lw - 0.24, row_h,
             f"{label} — {value}", size=10, bold=True, color=theme.ink,
             font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
        ly += row_h


def _draw_pictogram(slide, theme, x, y, w, h, labels, counts, base, pcts):
    """One row per group: label, %, 10 person icons (filled = share)."""
    palette = _panel_palette(theme)
    row_h = min(0.42, (h - 0.06) / max(1, len(labels)))
    ry = y + (h - row_h * len(labels)) / 2
    icons_x = x + 1.62
    icon_w = min(0.21, (x + w - icons_x - 0.12) / 10)
    for i, (label, count, pct) in enumerate(zip(labels, counts, pcts)):
        _txt(slide, x + 0.14, ry, 0.92, row_h, label, size=10, bold=True,
             color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE)
        _txt(slide, x + 1.04, ry, 0.56, row_h, _pct_text(pct, base),
             size=10.5, bold=True, color=theme.primary_mid,
             font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
        filled = int(round(pct / 10)) if base >= SMALL_BASE else 0
        for k in range(10):
            color = palette[i % len(palette)] if k < filled else theme.border
            ix = icons_x + k * icon_w
            head = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(ix + icon_w * 0.28),
                Inches(ry + row_h * 0.08), Inches(icon_w * 0.44),
                Inches(row_h * 0.34))
            head.fill.solid()
            head.fill.fore_color.rgb = _rgb(color)
            head.line.fill.background()
            head.shadow.inherit = False
            _rect(slide, ix + icon_w * 0.12, ry + row_h * 0.46,
                  icon_w * 0.76, row_h * 0.46, color, rounded=True)
        ry += row_h


def _draw_bars(slide, theme, x, y, w, h, labels, counts, base, pcts):
    palette = _panel_palette(theme)
    top, bottom = y + 0.3, y + h - 0.34
    chart_h = bottom - top
    slot_w = (w - 0.3) / max(1, len(labels))
    bar_w = min(0.56, slot_w - 0.24)
    peak = max(pcts) if pcts else 100
    scale = chart_h / max(peak * 1.12, 1)
    _line(slide, x + 0.15, bottom, x + w - 0.15, bottom, theme.muted)
    for i, (label, count, pct) in enumerate(zip(labels, counts, pcts)):
        bx = x + 0.15 + i * slot_w + (slot_w - bar_w) / 2
        bh = max(pct * scale, 0.03)
        _rect(slide, bx, bottom - bh, bar_w, bh,
              palette[i % len(palette)])
        _txt(slide, bx - 0.2, bottom - bh - 0.28, bar_w + 0.4, 0.24,
             _pct_text(pct, base), size=10.5, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        _txt(slide, x + 0.15 + i * slot_w, bottom + 0.05, slot_w, 0.26,
             label, size=9.5, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER)


_PANEL_DRAWERS = {"donut": _draw_donut, "pictogram": _draw_pictogram,
                  "bar": _draw_bars}


def add_dashboard_slide(prs, theme=DEFAULT_THEME, section="",
                        headline="", subtitle="", panels=None,
                        project="", date="", page=None):
    """Dashboard summary: up to 6 chart panels in a 3x2 grid, each with a
    rounded title pill, base N= shown, % computed from counts in Python
    (sum to 100; small base <10 flagged (*) with counts, no %).

    panels: [{title, type: 'donut'|'pictogram'|'bar',
              data: [(label, count), ...], base: optional check}]
    """
    panels = panels or []
    if not panels or len(panels) > 6:
        raise ValueError("dashboard needs 1-6 panels")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if subtitle:
        _txt(slide, MARGIN, y - 0.06, CONTENT_W, 0.32, subtitle,
             size=11.5, italic=True, color=theme.muted,
             font=theme.body_font)
        y += 0.3
    cols = 3 if len(panels) > 2 else len(panels)
    rows = (len(panels) + cols - 1) // cols
    gap_x, gap_y = 0.26, 0.3
    grid_top = y + 0.16
    grid_h = (SLIDE_H - 0.48) - grid_top
    panel_w = (CONTENT_W - gap_x * (cols - 1)) / cols
    panel_h = (grid_h - gap_y * (rows - 1)) / rows
    for i, panel in enumerate(panels):
        kind = panel.get("type", "donut")
        if kind not in _PANEL_DRAWERS:
            raise ValueError(f"unknown dashboard panel type {kind!r}")
        labels, counts, base, pcts = _panel_data(panel)
        px = MARGIN + (i % cols) * (panel_w + gap_x)
        py = grid_top + (i // cols) * (panel_h + gap_y)
        _rect(slide, px, py, panel_w, panel_h, theme.white,
              line=theme.border, rounded=True)
        # rounded title pill overlapping the panel top edge
        pill_w = min(panel_w - 0.5, 0.62 + 0.082 * len(panel["title"]))
        pill_x = px + (panel_w - pill_w) / 2
        _rect(slide, pill_x, py - 0.17, pill_w, 0.38, theme.primary,
              rounded=True)
        _txt(slide, pill_x + 0.08, py - 0.17, pill_w - 0.16, 0.38,
             panel["title"], size=11, bold=True, color=theme.white,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
        _PANEL_DRAWERS[kind](slide, theme, px + 0.06, py + 0.3,
                             panel_w - 0.12, panel_h - 0.58,
                             labels, counts, base, pcts)
        _txt(slide, px + panel_w - 1.35, py + panel_h - 0.27, 1.2, 0.22,
             f"N={base}" + (" (*)" if base < SMALL_BASE else ""),
             size=9.5, bold=True, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.RIGHT)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------- sample deck
def build_sample_deck(output_path, theme=DEFAULT_THEME,
                      include_dashboard=False):
    """SAMPLE data only — one slide per function, for owner review."""
    prs = create_presentation()
    project, date = "Sample Study — Owner Style", "December 2026"
    add_cover_slide(
        prs, theme, title="Sample Market Research Report",
        subtitle="Owner report style converted to code design",
        prepared_by="ResearchFlow", role="Market Research Consultant",
        date=date, sample=True)
    add_section_divider(
        prs, theme, number=1, title="Key Findings & Evidence",
        pillars=["Headline first", "Evidence always", "Base on every slide"],
        base_line="Validation Sample: N = 300 (SAMPLE)", page=2)
    add_headline_hero_slide(
        prs, theme, section="Sample Study Analysis",
        headline="Executive Summary & Overview",
        takeaway="Broad acceptance overall, with friction centred on "
                 "qualification rules. (SAMPLE)",
        heroes=[
            {"label": "Sample Size", "value": "N = 300",
             "sub": "50% Segment A (150) • 50% Segment B (150)",
             "q": "ID"},
            {"label": "Overall Preference", "value": "82%",
             "sub": "Prefer the new offer over the current one",
             "q": "GN7"},
            {"label": "Overall Satisfaction",
             "value": format_mean(4.18),
             "sub": "72% Top-Box Rating (Scale 4–5)", "q": "GN9"},
        ],
        insights=[
            ("Strong concept acceptance",
             "82% prefer the updated offer for clarity and instant benefit."),
            ("Segment transition",
             "Segment B approves overall, though satisfaction drops on "
             "qualification thresholds."),
            ("Primary friction point",
             "Qualification rating lowest at 3.64 / 5.0 vs overall 4.18 / 5.0."),
        ], project=project, date=date, page=3)
    add_chart_slide(
        prs, theme, section="Behaviour & Usage",
        headline="Awareness is strong; preference is where segments split",
        question="Q: B1. Which brands do you know / consider / prefer? "
                 "(SAMPLE)",
        categories=["Awareness", "Consideration", "Preference"],
        series=[
            {"name": "Total", "base": 300, "values": [88, 64, 47]},
            {"name": "Segment A", "base": 150, "values": [92, 72, 56]},
            {"name": "Segment B", "base": 150, "values": [84, 56, 38]},
        ],
        insight="Segment A leads preference by 18 points over Segment B; "
                 "close the preference gap first. (SAMPLE)",
        project=project, date=date, page=4)
    add_evidence_slide(
        prs, theme, section="Pain Points — Voice of Customer",
        headline="Rules feel unclear, not unfair — clarity is the fix",
        question="Q: GN12. What would stop you joining? (SAMPLE)",
        quote="I want to join, but I do not understand how the points "
              "become a reward.",
        n=42, total=300, source="FGD 1 transcript (SAMPLE)",
        rows=[
            ("Unclear qualification rules — 38%",
             '"Nobody explained how many points I need."',
             "Print the threshold on every receipt and app screen."),
            ("Reward feels far away — 27%",
             '"It will take too long before I get anything back."',
             "Add a small instant benefit at first purchase."),
            ("Staff cannot explain — 19%",
             '"The staff also did not know the answer."',
             "One-page staff script + mock briefing before launch."),
        ], project=project, date=date, page=5)
    add_persona_slide(
        prs, theme, section="The Persona — Who",
        headline="Persona #1 buys for value, stays for trust",
        number=1, label="Modern / Efficiency Seekers", motive="Stability",
        profile=[("Age", "25–34"), ("Life stage", "Young working adults"),
                 ("Basket", "Weekly, planned"), ("Channel", "Modern trade")],
        ratings=[("Value for money", 4.5), ("Trust", 4.2),
                 ("Convenience", 3.8), ("Novelty", 3.1)],
        quote="If the price is fair and quality is steady, I do not "
              "change brands.",
        n=38, total=300, source="IDI transcripts (SAMPLE)",
        project=project, date=date, page=6)
    add_positioning_map_slide(
        prs, theme, section="Competitive Landscape",
        headline="Brand A owns quality; value space is still open",
        x_label="Value for money →", y_label="Quality perception ↑",
        brands=[("Brand A", 38, 82), ("Brand B", 66, 58),
                ("Brand C", 78, 34), ("Brand D", 24, 40)],
        attributes=[("Trustworthy", [72, 80, 64]),
                    ("Modern", [58, 66, 50]),
                    ("For people like me", [64, 70, 58])],
        series=[("Total", 300), ("Segment A", 150), ("Segment B", 150)],
        project=project, date=date, page=7)
    add_data_table_slide(
        prs, theme, section="Appendix — Data Table",
        headline="Feature ratings by segment (mean / 5.0, Top-Box %)",
        question="Q: GN9–GN14. Rate each feature (5-point scale). (SAMPLE)",
        col_widths=[4.2, 2.0, 2.0, 2.0, 1.9],
        rows=[
            ["Feature", "Total [N=300]", "Segment A [N=150]",
             "Segment B [N=150]", "Top-Box %"],
            ["Overall satisfaction", "4.18", "4.35", "4.01", "72%"],
            ["Value for money", "3.94", "4.12", "3.76", "63%"],
            ["Qualification clarity", "3.64", "3.81", "3.47", "51%"],
            ["Staff explanation", "3.52", "3.66", "3.38", "47%"],
            ["New-user subgroup", format_pct(88, 8), "—", "—",
             format_count(7, 8)],
        ],
        footnote="Base: all respondents unless stated. (*) small base "
                 "(n < 10) — count shown, no % (evidence rule). "
                 "SAMPLE data.",
        project=project, date=date, page=8)
    if include_dashboard:
        add_dashboard_slide(
            prs, theme, section="Survey Summary — Dashboard",
            headline="Summary of product market survey results",
            subtitle="Who answered, and how they rate the product — "
                     "all panels SAMPLE data, base N on every panel.",
            panels=[
                {"title": "Belong to which gender?", "type": "donut",
                 "data": [("Female", 180), ("Male", 120)]},
                {"title": "Belong to which age group?", "type": "pictogram",
                 "data": [("18–24", 45), ("25–34", 105),
                          ("35–44", 90), ("45+", 60)]},
                {"title": "Household income category", "type": "bar",
                 "data": [("<$300", 60), ("$300–500", 90),
                          ("$501–800", 105), (">$800", 45)]},
                {"title": "How did you discover us?", "type": "donut",
                 "data": [("Social media", 120), ("Friends", 75),
                          ("In store", 60), ("Ads", 45)]},
                {"title": "Do you like the product design?",
                 "type": "donut",
                 "data": [("Yes", 240), ("No", 60)]},
                {"title": "Would you recommend us to others?",
                 "type": "donut",
                 "data": [("Yes", 255), ("No", 45)]},
            ], project=project, date=date, page=9)
    return save_report(prs, output_path)


if __name__ == "__main__":
    out = Path(__file__).with_name("owner-style-sample.pptx")
    print(build_sample_deck(out))
