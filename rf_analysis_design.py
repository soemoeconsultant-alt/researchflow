"""
rf_analysis_design.py — dense consulting analysis slides (2026-12-11).

Companion to rf_report_design.py: same ReportTheme, header band, footer
and circle page number, but denser analysis layouts modelled on the
owner's sample grid (Target Audience / Customer Segment / Customer
Needs / Customer Behavior analysis):
  * add_audience_profile_slide  demographics panels + insight column
  * add_segment_needs_slide     segment cards with needs % bars
  * add_word_cloud_slide        bubble word cloud sized by real counts
  * add_behaviour_journey_slide diamond stage flow with n / % per stage

Evidence rules (same as rf_report_design):
  * base N= on every panel / card / stage
  * percentages computed here from Python-counted counts; distribution
    panels use largest-remainder rounding so % sum to 100.0
  * multiple-response items (needs, word mentions, journey stages) show
    % of their stated base per item — they need not sum to 100, and the
    slide says so
  * base < 10 -> "(*)" flag + count/base, never a bare %
  * bubble sizes are computed from the counts passed in, never invented

Dependency: python-pptx (via rf_report_design). Editable native shapes.
"""

import math
from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from rf_report_design import (
    CONTENT_W, DEFAULT_THEME, MARGIN, SLIDE_H, SLIDE_W, SMALL_BASE,
    _check_count, _draw_donut, _footer, _header, _line, _panel_data,
    _panel_palette, _pct_text, _rect, _rgb, _share, _slide, _txt,
    create_presentation, save_report,
)

CONTENT_TOP = 1.55
CONTENT_BOTTOM = SLIDE_H - 0.45


# ------------------------------------------------------------------ helpers


def _panel_frame(slide, theme, x, y, w, h, title, base):
    """White panel, primary title strip, base N= bottom-right."""
    _rect(slide, x, y, w, h, theme.white, line=theme.border, rounded=True)
    _rect(slide, x, y, w, 0.34, theme.primary, rounded=True)
    _rect(slide, x, y + 0.2, w, 0.14, theme.primary)  # square the strip base
    _txt(slide, x + 0.16, y + 0.045, w - 1.5, 0.26, title.upper(),
         size=10.5, bold=True, color=theme.white, font=theme.body_font)
    _txt(slide, x + w - 1.34, y + 0.045, 1.18, 0.26,
         f"N={base}" + (" (*)" if base < SMALL_BASE else ""),
         size=10, bold=True, color=theme.accent_soft,
         font=theme.body_font, align=PP_ALIGN.RIGHT)
    return y + 0.44  # body top


def _hbar_rows(slide, theme, x, y, w, h, labels, counts, base, pcts,
               label_w=1.45):
    """Compact horizontal bars: label | bar | count + %."""
    palette = _panel_palette(theme)
    row_h = min(0.34, h / max(1, len(labels)))
    ry = y + (h - row_h * len(labels)) / 2
    bar_x = x + label_w
    bar_max = w - label_w - 1.28
    peak = max(pcts) if pcts else 100
    for i, (label, count, pct) in enumerate(zip(labels, counts, pcts)):
        _txt(slide, x, ry, label_w - 0.08, row_h, label, size=9.5,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE)
        _rect(slide, bar_x, ry + row_h * 0.18, bar_max, row_h * 0.64,
              theme.surface)
        _rect(slide, bar_x, ry + row_h * 0.18,
              max(bar_max * pct / max(peak, 1), 0.03), row_h * 0.64,
              palette[i % len(palette)])
        value = (f"{count} ({_pct_text(pct, base)})"
                 if base >= SMALL_BASE else f"{count} of {base} (*)")
        _txt(slide, bar_x + bar_max + 0.08, ry, 1.2, row_h, value,
             size=9.5, bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE)
        ry += row_h


def _insight_column(slide, theme, x, y, w, h, title, bullets):
    _rect(slide, x, y, w, h, theme.takeaway_bg, rounded=True)
    _rect(slide, x, y, 0.07, h, theme.accent)
    _txt(slide, x + 0.22, y + 0.14, w - 0.44, 0.3, title.upper(),
         size=11, bold=True, color=theme.ink, font=theme.body_font)
    by = y + 0.56
    for head, body in bullets:
        _txt(slide, x + 0.22, by, w - 0.44, 0.3, head, size=11.5,
             bold=True, color=theme.primary, font=theme.body_font)
        _txt(slide, x + 0.22, by + 0.3, w - 0.44, 0.78, body, size=10.5,
             color=theme.ink, font=theme.body_font, line_spacing=1.08)
        by += 1.18


# ------------------------------------------------------- audience profile
def add_audience_profile_slide(prs, theme=DEFAULT_THEME, section="",
                               headline="", panels=None, insights=None,
                               insight_title="What this means",
                               project="", date="", page=None):
    """Dense demographics: up to 5 panels (2+2+1 wide) + insight column.

    panels: [{title, type: 'hbar'|'donut', data: [(label, count), ...],
              note: optional small line under the chart}]
    Distribution panels: counts must sum to the panel base (N= shown).
    """
    panels = panels or []
    if not panels or len(panels) > 5:
        raise ValueError("audience profile needs 1-5 panels")
    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    insight_w = 3.29 if insights else 0
    grid_w = CONTENT_W - (insight_w + 0.25 if insights else 0)
    grid_h = CONTENT_BOTTOM - CONTENT_TOP
    gap = 0.18
    row_h = (grid_h - 2 * gap) / 3
    col_w = (grid_w - gap) / 2
    for i, panel in enumerate(panels):
        kind = panel.get("type", "hbar")
        if kind not in ("hbar", "donut"):
            raise ValueError(f"unknown audience panel type {kind!r}")
        labels, counts, base, pcts = _panel_data(panel)
        if i < 4:
            px = MARGIN + (i % 2) * (col_w + gap)
            py = CONTENT_TOP + (i // 2) * (row_h + gap)
            pw = col_w
        else:  # 5th panel spans the full grid width
            px, py, pw = MARGIN, CONTENT_TOP + 2 * (row_h + gap), grid_w
        body_y = _panel_frame(slide, theme, px, py, pw, row_h,
                              panel["title"], base)
        note_h = 0.26 if panel.get("note") else 0
        body_h = row_h - 0.52 - note_h
        if kind == "donut":
            _draw_donut(slide, theme, px + 0.12, body_y - 0.04,
                        pw - 0.24, body_h + 0.08, labels, counts, base, pcts)
        else:
            _hbar_rows(slide, theme, px + 0.16, body_y, pw - 0.32, body_h,
                       labels, counts, base, pcts,
                       label_w=1.7 if i == 4 else 1.45)
        if panel.get("note"):
            _txt(slide, px + 0.16, py + row_h - 0.3, pw - 0.32, 0.24,
                 panel["note"], size=9.5, italic=True, color=theme.muted,
                 font=theme.body_font)
    if insights:
        _insight_column(slide, theme, MARGIN + grid_w + 0.25, CONTENT_TOP,
                        insight_w, grid_h, insight_title, insights)
    _footer(slide, theme, project, date)
    return slide


# --------------------------------------------------------- segment needs
def add_segment_needs_slide(prs, theme=DEFAULT_THEME, section="",
                            headline="", segments=None, total_base=None,
                            footnote="", project="", date="", page=None):
    """Segment cards: share of total, profile, needs % bars per segment.

    segments: [{name, count, profile, needs: [(label, count), ...],
                quote: optional}]
    Segment counts sum to total_base (checked). Needs are multiple-
    response: each % is of that segment's own base (N= on the card).
    """
    segments = segments or []
    if not (2 <= len(segments) <= 4):
        raise ValueError("segment needs slide needs 2-4 segments")
    total = sum(s["count"] for s in segments)
    if total_base is not None and total_base != total:
        raise ValueError(f"segment counts sum to {total}, "
                         f"not total_base {total_base}")
    _, _, _, share_pcts = _panel_data(
        {"title": "segments",
         "data": [(s["name"], s["count"]) for s in segments]})
    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    gap = 0.22
    card_w = (CONTENT_W - gap * (len(segments) - 1)) / len(segments)
    card_y, card_h = CONTENT_TOP, CONTENT_BOTTOM - CONTENT_TOP - 0.34
    palette = _panel_palette(theme)
    for i, seg in enumerate(segments):
        x = MARGIN + i * (card_w + gap)
        base = seg["count"]
        color = palette[i % len(palette)]
        _rect(slide, x, card_y, card_w, card_h, theme.white,
              line=theme.border, rounded=True)
        _rect(slide, x, card_y, card_w, 0.92, theme.primary, rounded=True)
        _rect(slide, x, card_y + 0.62, card_w, 0.3, theme.primary)
        _rect(slide, x, card_y + 0.92, card_w, 0.06, color)
        _txt(slide, x + 0.18, card_y + 0.1, card_w - 0.36, 0.55,
             seg["name"].upper(), size=13.5, bold=True, color=theme.white,
             font=theme.heading_font, line_spacing=1.0)
        _txt(slide, x + 0.18, card_y + 0.56, card_w - 0.36, 0.3,
             f"{_pct_text(share_pcts[i], total)} of total  ·  "
             f"n={base} of N={total}", size=10.5, bold=True,
             color=theme.accent_soft, font=theme.body_font)
        y = card_y + 1.14
        if seg.get("profile"):
            _txt(slide, x + 0.18, y, card_w - 0.36, 0.62, seg["profile"],
                 size=10.5, italic=True, color=theme.muted,
                 font=theme.body_font, line_spacing=1.08)
            y += 0.68
        _txt(slide, x + 0.18, y, card_w - 0.36, 0.28,
             f"TOP NEEDS  [N={base}]", size=10.5, bold=True,
             color=theme.primary, font=theme.body_font)
        y += 0.34
        needs = seg.get("needs") or []
        for label, count in needs:
            _check_count(label, count, base, f"segment {seg['name']!r}")
        needs = sorted(needs, key=lambda t: -t[1])
        row_h = 0.52
        for label, count in needs[:5]:
            pct = 100.0 * count / base if base else 0
            _txt(slide, x + 0.18, y, card_w - 1.15, 0.26, label, size=10.5,
                 bold=True, color=theme.ink, font=theme.body_font)
            _txt(slide, x + card_w - 1.05, y, 0.87, 0.26,
                 _share(count, base), size=10.5, bold=True,
                 color=theme.primary_mid, font=theme.body_font,
                 align=PP_ALIGN.RIGHT)
            _rect(slide, x + 0.18, y + 0.27, card_w - 0.36, 0.13,
                  theme.surface)
            _rect(slide, x + 0.18, y + 0.27,
                  max((card_w - 0.36) * pct / 100.0, 0.03), 0.13, color)
            y += row_h
        if seg.get("quote"):
            qy = card_y + card_h - 1.02
            _rect(slide, x + 0.18, qy, card_w - 0.36, 0.84,
                  theme.takeaway_bg, rounded=True)
            _rect(slide, x + 0.18, qy, 0.06, 0.84, theme.accent)
            _txt(slide, x + 0.38, qy + 0.08, card_w - 0.72, 0.7,
                 seg["quote"], size=10, italic=True, color=theme.ink,
                 font=theme.body_font, line_spacing=1.05)
    _txt(slide, MARGIN, CONTENT_BOTTOM - 0.28, CONTENT_W, 0.24,
         footnote or "Needs are multiple-response: % of each segment's "
                     "own base; rows need not sum to 100%.",
         size=9.5, italic=True, color=theme.muted, font=theme.body_font)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------- word cloud
def _pack_bubbles(words, x, y, w, h):
    """Deterministic circle packing: largest first, spiral placement.

    Radius is proportional to sqrt(count) so bubble AREA reflects the
    count. Returns [(word, count, cx, cy, r)] inside the box.
    """
    peak = max(c for _, c in words)
    placed = []
    cx0, cy0 = x + w / 2, y + h / 2
    for word, count in words:
        r = 0.30 + 0.58 * math.sqrt(count / peak)
        spot = None
        # spiral search outward from centre, fine steps
        for step in range(4000):
            ang = step * 0.35
            rad = 0.045 * step ** 0.62
            cx = cx0 + rad * math.cos(ang) * (w / max(h, 0.1)) ** 0.35
            cy = cy0 + rad * math.sin(ang)
            if not (x + r <= cx <= x + w - r and y + r <= cy <= y + h - r):
                continue
            if all(math.hypot(cx - px, cy - py) >= r + pr + 0.045
                   for _, _, px, py, pr in placed):
                spot = (cx, cy)
                break
        if spot is None:  # shrink once rather than drop the word
            r *= 0.72
            for step in range(4000):
                ang = step * 0.35
                rad = 0.045 * step ** 0.62
                cx = cx0 + rad * math.cos(ang) * (w / max(h, 0.1)) ** 0.35
                cy = cy0 + rad * math.sin(ang)
                if not (x + r <= cx <= x + w - r
                        and y + r <= cy <= y + h - r):
                    continue
                if all(math.hypot(cx - px, cy - py) >= r + pr + 0.04
                       for _, _, px, py, pr in placed):
                    spot = (cx, cy)
                    break
        if spot is None:
            raise ValueError(f"word cloud: no room for {word!r} — "
                             "reduce words or enlarge the panel")
        placed.append((word, count, spot[0], spot[1], r))
    return placed


def add_word_cloud_slide(prs, theme=DEFAULT_THEME, section="",
                         headline="", words=None, base=None,
                         base_label_text="respondents mentioning",
                         insights=None, insight_title="Top mentions",
                         project="", date="", page=None):
    """Bubble word cloud: circle area ∝ count, label + n (+ % of base).

    words: [(word, count), ...] — counts are real mentions counted in
    Python by the caller; base is the respondent base for % (N= shown).
    Multiple mentions per respondent are allowed; % need not sum to 100.
    """
    words = sorted(words or [], key=lambda t: -t[1])
    if not words:
        raise ValueError("word cloud needs words")
    if base is None or base <= 0:
        raise ValueError("word cloud needs a positive base")
    for word, count in words:
        _check_count(word, count, base, "word cloud")
    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    side_w = 3.29 if insights else 0
    cloud_w = CONTENT_W - (side_w + 0.25 if insights else 0)
    cloud_h = CONTENT_BOTTOM - CONTENT_TOP
    _rect(slide, MARGIN, CONTENT_TOP, cloud_w, cloud_h, theme.white,
          line=theme.border, rounded=True)
    _txt(slide, MARGIN + 0.18, CONTENT_TOP + 0.1, cloud_w - 0.36, 0.26,
         f"Bubble size = mentions  ·  base N={base} {base_label_text}"
         + ("  (*)" if base < SMALL_BASE else ""),
         size=10, bold=True, color=theme.muted, font=theme.body_font)
    palette = _panel_palette(theme) + [theme.primary, theme.muted]
    bubbles = _pack_bubbles(words, MARGIN + 0.15, CONTENT_TOP + 0.42,
                            cloud_w - 0.3, cloud_h - 0.6)
    for i, (word, count, cx, cy, r) in enumerate(bubbles):
        color = palette[i % len(palette)]
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r),
                                     Inches(cy - r), Inches(2 * r),
                                     Inches(2 * r))
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(color)
        shp.line.color.rgb = _rgb(theme.white)
        shp.line.width = Pt(1.5)
        shp.shadow.inherit = False
        dark_text = color in (theme.accent, theme.accent_soft)
        size = max(8.5, min(17, 7 + 11 * r))
        _txt(slide, cx - r, cy - 0.34, 2 * r, 0.68,
             f"{word}\nn={count} ({_share(count, base)})"
             if base >= SMALL_BASE else f"{word}\n{count} of {base} (*)",
             size=size, bold=True,
             color=theme.ink if dark_text else theme.white,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    if insights:
        _insight_column(slide, theme, MARGIN + cloud_w + 0.25, CONTENT_TOP,
                        side_w, cloud_h, insight_title, insights)
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------- behaviour journey
def add_behaviour_journey_slide(prs, theme=DEFAULT_THEME, section="",
                                headline="", stages=None, base=None,
                                insight="", project="", date="", page=None):
    """Diamond stage flow: connecting line, n + % of base per stage,
    description card under each stage, drop-off between stages.

    stages: [{name, count, desc}] in journey order; base = total base
    every stage % is taken from (N= shown). Counts must not exceed base.
    """
    stages = stages or []
    if not (3 <= len(stages) <= 6):
        raise ValueError("behaviour journey needs 3-6 stages")
    if base is None or base <= 0:
        raise ValueError("behaviour journey needs a positive base")
    for st in stages:
        _check_count(st["name"], st["count"], base, "behaviour journey")
    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    _txt(slide, MARGIN, CONTENT_TOP + 0.02, CONTENT_W, 0.28,
         f"Base N={base} — every stage % is of this base"
         + ("  (*)" if base < SMALL_BASE else ""),
         size=10.5, bold=True, color=theme.muted, font=theme.body_font)
    n = len(stages)
    slot_w = CONTENT_W / n
    line_y = CONTENT_TOP + 1.62
    _line(slide, MARGIN + slot_w / 2, line_y,
          MARGIN + CONTENT_W - slot_w / 2, line_y, theme.border, width=3)
    palette = _panel_palette(theme)
    for i, st in enumerate(stages):
        cx = MARGIN + slot_w * (i + 0.5)
        color = palette[i % len(palette)]
        # % hero above the diamond
        _txt(slide, cx - slot_w / 2, line_y - 1.06, slot_w, 0.5,
             _share(st["count"], base), size=24, bold=True,
             color=theme.primary, font=theme.heading_font,
             align=PP_ALIGN.CENTER)
        _txt(slide, cx - slot_w / 2, line_y - 0.58, slot_w, 0.28,
             f"n={st['count']} of N={base}", size=10, bold=True,
             color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.CENTER)
        # diamond on the line, stage number inside
        d = 0.92
        shp = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(cx - d / 2),
                                     Inches(line_y - d / 2), Inches(d),
                                     Inches(d))
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(color)
        shp.line.color.rgb = _rgb(theme.white)
        shp.line.width = Pt(2)
        shp.shadow.inherit = False
        _txt(slide, cx - 0.3, line_y - 0.21, 0.6, 0.42, str(i + 1),
             size=17, bold=True,
             color=theme.ink if color == theme.accent else theme.white,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
        # drop-off to next stage, on the line between diamonds
        if i < n - 1:
            drop = st["count"] - stages[i + 1]["count"]
            if drop > 0 and base >= SMALL_BASE:
                _txt(slide, cx + slot_w / 2 - 0.62, line_y - 0.34, 1.24,
                     0.26, f"−{drop} ({100.0 * drop / base:.0f} pts)",
                     size=9.5, bold=True, color=theme.warning,
                     font=theme.body_font, align=PP_ALIGN.CENTER)
        # stage name + description card below
        card_x = cx - slot_w / 2 + 0.09
        card_w = slot_w - 0.18
        card_y = line_y + 0.72
        _rect(slide, card_x, card_y, card_w, 1.98, theme.white,
              line=theme.border, rounded=True)
        _rect(slide, card_x, card_y, card_w, 0.07, color)
        _txt(slide, card_x + 0.14, card_y + 0.16, card_w - 0.28, 0.62,
             st["name"].upper(), size=12, bold=True, color=theme.primary,
             font=theme.heading_font, align=PP_ALIGN.CENTER,
             line_spacing=1.0)
        if st.get("desc"):
            _txt(slide, card_x + 0.14, card_y + 0.78, card_w - 0.28, 1.1,
                 st["desc"], size=10.5, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.CENTER,
                 line_spacing=1.1)
    if insight:
        iy = CONTENT_BOTTOM - 0.78
        _rect(slide, MARGIN, iy, CONTENT_W, 0.72, theme.takeaway_bg,
              rounded=True)
        _rect(slide, MARGIN, iy, 0.07, 0.72, theme.accent)
        _txt(slide, MARGIN + 0.22, iy + 0.08, CONTENT_W - 0.44, 0.24,
             "KEY TAKEAWAY", size=10, bold=True, color=theme.ink,
             font=theme.body_font)
        _txt(slide, MARGIN + 0.22, iy + 0.3, CONTENT_W - 0.44, 0.38,
             insight, size=13, bold=True, italic=True, color=theme.ink,
             font=theme.body_font)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------- sample deck
def build_sample_deck(output_path, theme=DEFAULT_THEME):
    """SAMPLE data only — one slide per function, for owner review."""
    prs = create_presentation()
    project, date = "Sample Study — Analysis Design", "December 2026"
    add_audience_profile_slide(
        prs, theme, section="Target Audience Analysis",
        headline="Core audience is 25–44, urban and employed (SAMPLE)",
        panels=[
            {"title": "Age & gender", "type": "hbar",
             "data": [("18–24", 45), ("25–34", 105),
                      ("35–44", 90), ("45+", 60)],
             "note": "Female 180 (60%) · Male 120 (40%) — N=300"},
            {"title": "Household income / month", "type": "hbar",
             "data": [("<$300", 60), ("$300–500", 90),
                      ("$501–800", 105), (">$800", 45)]},
            {"title": "Education", "type": "hbar",
             "data": [("High school", 75), ("Diploma", 60),
                      ("Bachelor", 120), ("Postgraduate", 45)]},
            {"title": "Occupation", "type": "donut",
             "data": [("Employee", 135), ("Business owner", 60),
                      ("Homemaker", 60), ("Student", 45)]},
            {"title": "Geography", "type": "hbar",
             "data": [("Yangon", 150), ("Mandalay", 60),
                      ("Other urban", 45), ("Rural", 45)]},
        ],
        insights=[
            ("Young working core",
             "65% are 25–44 and 45% are employees — weekday, "
             "commute-time media fits best. (SAMPLE)"),
            ("Mid-income majority",
             "65% sit in $300–800 households; price framing must "
             "stay mid-market. (SAMPLE)"),
            ("Urban skew",
             "85% urban, half in Yangon alone — rural read needs "
             "its own base before use. (SAMPLE)"),
        ], project=project, date=date, page=1)
    add_segment_needs_slide(
        prs, theme, section="Target Customer Segment Analysis",
        headline="Each segment wants a different first benefit (SAMPLE)",
        total_base=300,
        segments=[
            {"name": "Value Seekers", "count": 105,
             "profile": "Price-first weekly shoppers, planned basket.",
             "needs": [("Low price", 92), ("Promotions", 78),
                       ("Big pack value", 64), ("Near home", 51)],
             "quote": '"If the price is fair, I do not change brands."'},
            {"name": "Quality First", "count": 90,
             "profile": "Brand-trusting, checks ingredients and origin.",
             "needs": [("Trusted quality", 81), ("Safe ingredients", 74),
                       ("Consistent taste", 66), ("Premium image", 40)],
             "quote": '"I pay more when I trust what is inside."'},
            {"name": "Convenience Led", "count": 60,
             "profile": "Busy workers, small frequent top-up trips.",
             "needs": [("Fast to buy", 52), ("Near workplace", 47),
                       ("Ready to use", 44), ("Delivery", 31)],
             "quote": '"No time — it must be on my way home."'},
            {"name": "New Explorers", "count": 45,
             "profile": "Young triallists, social-media led discovery.",
             "needs": [("New flavours", 38), ("Social buzz", 34),
                       ("Trial size", 29), ("Attractive pack", 26)],
             "quote": '"I saw it online, so I wanted to try it."'},
        ], project=project, date=date, page=2)
    add_word_cloud_slide(
        prs, theme, section="Customer Needs Analysis",
        headline="Price and quality dominate what customers ask for "
                 "(SAMPLE)",
        base=300,
        words=[("Good price", 180), ("Quality", 165), ("Trust", 140),
               ("Convenience", 120), ("Taste", 105), ("Promotion", 95),
               ("Near home", 88), ("Fresh", 76), ("Brand", 64),
               ("Pack size", 52), ("Delivery", 44), ("Service", 38),
               ("Variety", 30), ("Eco pack", 18)],
        insights=[
            ("Price + quality first",
             "Top two mentions reach 60% and 55% of respondents — "
             "value, not cheapness alone. (SAMPLE)"),
            ("Trust is third",
             "47% mention trust unprompted; proof points belong "
             "on pack and shelf. (SAMPLE)"),
            ("Long tail is real",
             "Delivery, variety and eco pack are small but "
             "present — niche, not noise. (SAMPLE)"),
        ], project=project, date=date, page=3)
    add_behaviour_journey_slide(
        prs, theme, section="Customer Behavior Analysis",
        headline="Biggest leak is awareness to consideration (SAMPLE)",
        base=300,
        stages=[
            {"name": "Aware", "count": 285,
             "desc": "Knows the brand exists."},
            {"name": "Consider", "count": 210,
             "desc": "Would think of buying it."},
            {"name": "Try", "count": 150,
             "desc": "Bought at least once."},
            {"name": "Buy again", "count": 105,
             "desc": "Repeat purchase in 3 months."},
            {"name": "Recommend", "count": 68,
             "desc": "Told others to try it."},
        ],
        insight="75 of 300 (25 pts) drop before consideration — fix "
                "clarity of benefit first. (SAMPLE)",
        project=project, date=date, page=4)
    return save_report(prs, output_path)


if __name__ == "__main__":
    out = Path(__file__).with_name("analysis-sample.pptx")
    print(build_sample_deck(out))
