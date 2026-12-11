"""
rf_visual_design.py — remaining visual element slide designs (2026-12-11).

ChatGPT listed 10 visual categories for report decks; the design code
already covered most. This file adds the missing visual types. Owner
direction: build the set complete; unwanted designs can be deleted
later. Every function here is separate/removable — delete a function
and nothing else changes.

  * add_map_slide        geographic coverage (ranked region panel)
  * add_gauge_slide      KPI semicircle gauges, value vs target
  * add_waterfall_slide  waterfall: start, +/- changes, end
  * add_radar_slide      radar/spider, Total / A / B polygons
  * add_venn_slide       Venn diagram, 2-3 circles, overlap n/%
  * add_pyramid_slide    pyramid hierarchy, label + n/%
  * add_cycle_slide      cycle/process diagram, steps in a circle
  * add_scatter_slide    scatter plot, labelled points, quadrants
  * (SWOT = rf_more_design.add_matrix_slide quadrants — one 2x2
    design only, deduped 2026-12-11; see sample slide 9)
  * add_org_chart_slide  hierarchy/org chart, boxes + connectors

Map approach: ranked region panel with pins list — deliberately NOT a
drawn Myanmar outline. A hand-drawn outline from shapes would invent
geography (region shapes/borders we cannot verify), which breaks the
evidence rule. Regions are ranked by counted n, bars show % of base.

Same conventions as rf_report_design: ReportTheme colours/fonts per
client, straight header band, circle page number, footer, editable
native shapes, no diagonal decoration.

Evidence rules (same as the rest of the design code):
  * base N= shown wherever a % or mean is shown
  * percentages computed here from Python-counted counts
  * base < 10 -> "(*)" flag + count/base, never a bare %
  * values are never invented here — callers pass counted values;
    out-of-range values raise instead of being silently clamped

Dependency: python-pptx (via rf_report_design).
"""

import math
from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from rf_report_design import (
    CONTENT_W, DEFAULT_THEME, MARGIN, SLIDE_H, SLIDE_W, SMALL_BASE,
    _check_count, _footer, _header, _line, _mix, _panel_palette,
    _pct_text, _rect, _rgb, _share, _slide, _takeaway, _text_on, _txt,
    create_presentation, save_report,
)

CONTENT_TOP = 1.55
CONTENT_BOTTOM = SLIDE_H - 0.45


# ------------------------------------------------------------------ helpers




def _footnote(slide, theme, text, y=6.84):
    if text:
        _txt(slide, MARGIN, y, CONTENT_W, 0.3, text, size=10, italic=True,
             color=theme.muted, font=theme.body_font, line_spacing=1.05)


def _insight(slide, theme, text):
    """KEY TAKEAWAY strip at the bottom; returns main-area bottom."""
    if text:
        _takeaway(slide, theme, MARGIN, 5.98, CONTENT_W, text, h=0.82)
        return 5.82
    return CONTENT_BOTTOM - 0.1


def _oval(slide, x, y, w, h, fill, line=None, line_w=1.5):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y),
                                 Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    return shp


def _set_alpha(shape, opacity_pct):
    """Set solid-fill opacity (0-100) via DrawingML alpha element."""
    solid = shape.fill._xPr.find(qn("a:solidFill"))
    if solid is None:
        return
    srgb = solid.find(qn("a:srgbClr"))
    if srgb is None:
        return
    alpha = srgb.makeelement(qn("a:alpha"),
                             {"val": str(int(opacity_pct * 1000))})
    srgb.append(alpha)


def _freeform(slide, points, fill=None, line=None, line_w=1.5,
              close=True, opacity=None):
    """Polygon/polyline from [(x, y), ...] in inches. Editable shape."""
    builder = slide.shapes.build_freeform(
        Inches(points[0][0]), Inches(points[0][1]), scale=1.0)
    builder.add_line_segments(
        [(Inches(x), Inches(y)) for x, y in points[1:]], close=close)
    shp = builder.convert_to_shape()
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
        if opacity is not None:
            _set_alpha(shp, opacity)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    return shp


def _arc_band(slide, cx, cy, r_out, r_in, start_deg, end_deg, fill):
    """Annulus sector. Angles in degrees, 0 = right, 90 = top,
    measured counter-clockwise (screen y grows downward)."""
    steps = max(8, int(abs(end_deg - start_deg) / 4))
    pts = []
    for i in range(steps + 1):
        a = math.radians(start_deg + (end_deg - start_deg) * i / steps)
        pts.append((cx + r_out * math.cos(a), cy - r_out * math.sin(a)))
    for i in range(steps, -1, -1):
        a = math.radians(start_deg + (end_deg - start_deg) * i / steps)
        pts.append((cx + r_in * math.cos(a), cy - r_in * math.sin(a)))
    return _freeform(slide, pts, fill=fill)


# ---------------------------------------------------------------------- map
def add_map_slide(prs, theme=DEFAULT_THEME, section="Coverage",
                  headline="", regions=None, base=None, insight="",
                  footnote="", project="", date="", page=None):
    """Geographic coverage as a ranked region panel (NOT a drawn map —
    no invented geography). regions: [{name, count, note?}] counted by
    caller; ranked here by count. base: total base N (defaults to sum
    of region counts; pass explicitly when regions are a subset)."""
    regions = list(regions or [])
    if not (2 <= len(regions) <= 10):
        raise ValueError("map slide needs 2-10 regions")
    total = sum(r["count"] for r in regions)
    base = total if base is None else base
    if base < total:
        raise ValueError(f"map slide: base {base} below region sum {total}")
    for r in regions:
        _check_count(r["name"], r["count"], base, "map slide")
    regions.sort(key=lambda r: -r["count"])
    palette = _panel_palette(theme)

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    # left: ranked bars with rank pins
    x0, bar_x, bar_w = MARGIN, MARGIN + 2.55, 4.55
    top, avail = CONTENT_TOP + 0.25, bottom - CONTENT_TOP - 0.45
    row_h = avail / len(regions)
    _txt(slide, x0, CONTENT_TOP + 0.02, 7.2, 0.3,
         f"Respondents by region  [Base N={base}]", size=12, bold=True,
         color=theme.primary, font=theme.body_font)
    max_count = max(r["count"] for r in regions) or 1
    for i, r in enumerate(regions):
        cy = top + row_h * i + row_h / 2
        color = palette[i % len(palette)]
        pin = _oval(slide, x0, cy - 0.17, 0.34, 0.34, color)
        _txt(slide, x0, cy - 0.115, 0.34, 0.26, str(i + 1), size=11,
             bold=True, color=_text_on(color, theme),
             font=theme.body_font, align=PP_ALIGN.CENTER)
        _txt(slide, x0 + 0.45, cy - 0.16, 2.0, 0.55, r["name"], size=12,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.95)
        _rect(slide, bar_x, cy - 0.16, bar_w, 0.32,
              _mix(theme.surface, theme.white, 0.4), rounded=True)
        w = bar_w * r["count"] / max_count
        if w > 0.05:
            _rect(slide, bar_x, cy - 0.16, w, 0.32, color, rounded=True)
        _txt(slide, bar_x + bar_w + 0.12, cy - 0.16, 1.55, 0.34,
             f"n={r['count']}  {_share(r['count'], base)}", size=11.5,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE)

    # right: coverage summary panel (computed, not invented)
    px = MARGIN + 8.55
    pw = SLIDE_W - MARGIN - px
    _rect(slide, px, CONTENT_TOP + 0.25, pw, avail, theme.surface,
          rounded=True)
    _txt(slide, px + 0.25, CONTENT_TOP + 0.45, pw - 0.5, 0.35,
         "COVERAGE", size=12, bold=True, color=theme.primary,
         font=theme.body_font)
    top_r = regions[0]
    lines = [
        (f"{len(regions)}", "regions covered"),
        (f"{top_r['name']}", f"largest — n={top_r['count']} "
                              f"({_share(top_r['count'], base)})"),
        (f"N={base}", "total base"),
    ]
    if base > total:
        lines.append((f"n={base - total}",
                      f"other / not stated ({_share(base - total, base)})"))
    ly = CONTENT_TOP + 0.88
    for big, small in lines:
        _txt(slide, px + 0.25, ly, pw - 0.5, 0.45, big, size=21,
             bold=True, color=theme.primary_mid, font=theme.heading_font)
        _txt(slide, px + 0.25, ly + 0.44, pw - 0.5, 0.55, small,
             size=11, color=theme.muted, font=theme.body_font,
             line_spacing=1.0)
        ly += 0.94
    notes = [r for r in regions if r.get("note")]
    if notes and ly < bottom - 0.35:
        _txt(slide, px + 0.25, ly, pw - 0.5, bottom - ly - 0.1,
             "\n".join(f"{r['name']}: {r['note']}" for r in notes[:3]),
             size=10.5, italic=True, color=theme.muted,
             font=theme.body_font, line_spacing=1.1)
    _footnote(slide, theme, footnote or
              "Ranked region panel — not a geographic map; region "
              "shapes are not drawn, so no geography is invented.")
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------------------- gauge
def add_gauge_slide(prs, theme=DEFAULT_THEME, section="KPI gauges",
                    headline="", gauges=None, insight="", footnote="",
                    project="", date="", page=None):
    """KPI semicircle gauges, value vs target.
    gauges: [{label, value, target, max, unit?, base?, sub?}] 2-4 items.
    Values passed in (counted/scored by caller); out-of-range raises."""
    gauges = list(gauges or [])
    if not (2 <= len(gauges) <= 4):
        raise ValueError("gauge slide needs 2-4 gauges")
    for g in gauges:
        if not (0 <= g["value"] <= g["max"]):
            raise ValueError(f"gauge {g['label']!r}: value {g['value']} "
                             f"outside 0-{g['max']}")
        if not (0 <= g["target"] <= g["max"]):
            raise ValueError(f"gauge {g['label']!r}: target "
                             f"{g['target']} outside 0-{g['max']}")
    palette = _panel_palette(theme)

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    n = len(gauges)
    cell_w = CONTENT_W / n
    cy = CONTENT_TOP + 2.05
    r_out = min(1.45, cell_w / 2 - 0.35)
    r_in = r_out * 0.68
    for i, g in enumerate(gauges):
        cx = MARGIN + cell_w * i + cell_w / 2
        color = palette[i % len(palette)]
        unit = g.get("unit", "")
        frac = g["value"] / g["max"] if g["max"] else 0
        t_frac = g["target"] / g["max"] if g["max"] else 0
        # track + value arc (180 deg = left/zero, 0 deg = right/max)
        _arc_band(slide, cx, cy, r_out, r_in, 180, 0,
                  _mix(theme.surface, theme.border, 0.5))
        if frac > 0.005:
            _arc_band(slide, cx, cy, r_out, r_in, 180,
                      180 - 180 * frac, color)
        # target tick across the band
        ta = math.radians(180 - 180 * t_frac)
        _line(slide, cx + (r_in - 0.07) * math.cos(ta),
              cy - (r_in - 0.07) * math.sin(ta),
              cx + (r_out + 0.07) * math.cos(ta),
              cy - (r_out + 0.07) * math.sin(ta), theme.ink, width=2.5)
        # needle + hub
        na = math.radians(180 - 180 * frac)
        _line(slide, cx, cy, cx + (r_in - 0.12) * math.cos(na),
              cy - (r_in - 0.12) * math.sin(na), theme.ink, width=3.0)
        _oval(slide, cx - 0.09, cy - 0.09, 0.18, 0.18, theme.ink)
        # scale end labels
        _txt(slide, cx - r_out - 0.25, cy + 0.06, 0.55, 0.28, "0",
             size=10.5, color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.CENTER)
        _txt(slide, cx + r_out - 0.3, cy + 0.06, 0.6, 0.28,
             f"{g['max']:g}{unit}", size=10.5, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        # value + label under gauge
        val = f"{g['value']:g}{unit}"
        _txt(slide, cx - cell_w / 2 + 0.15, cy + 0.42, cell_w - 0.3, 0.55,
             val, size=30, bold=True, color=theme.primary,
             font=theme.heading_font, align=PP_ALIGN.CENTER)
        _txt(slide, cx - cell_w / 2 + 0.15, cy + 1.02, cell_w - 0.3, 0.35,
             g["label"], size=13, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             line_spacing=0.95)
        sub = f"Target {g['target']:g}{unit}"
        if g.get("base") is not None:
            sub += f"  [N={g['base']}]"
            if g["base"] < SMALL_BASE:
                sub += " (*)"
        if g.get("sub"):
            sub += f"\n{g['sub']}"
        _txt(slide, cx - cell_w / 2 + 0.15, cy + 1.38, cell_w - 0.3, 0.6,
             sub, size=11, color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.CENTER, line_spacing=1.05)
    _footnote(slide, theme, footnote or
              "Black tick on each gauge = target. Values as counted/"
              "scored in Python; bases shown where a % or mean is used.")
    _footer(slide, theme, project, date)
    return slide


# ---------------------------------------------------------------- waterfall
def add_waterfall_slide(prs, theme=DEFAULT_THEME, section="Waterfall",
                        headline="", start=None, changes=None,
                        end_label="End", unit="", insight="",
                        footnote="", project="", date="", page=None):
    """Waterfall chart. start: {label, value}; changes: [{label, delta}]
    signed, counted by caller. Running total + end computed here."""
    if not start or "value" not in start:
        raise ValueError("waterfall slide needs start {label, value}")
    changes = list(changes or [])
    if not (1 <= len(changes) <= 8):
        raise ValueError("waterfall slide needs 1-8 changes")
    cum = [start["value"]]
    for c in changes:
        cum.append(cum[-1] + c["delta"])
    end_value = cum[-1]

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    bars = [(start["label"], 0, start["value"], theme.primary,
             f"{start['value']:g}{unit}")]
    for i, c in enumerate(changes):
        lo, hi = min(cum[i], cum[i + 1]), max(cum[i], cum[i + 1])
        color = theme.primary_mid if c["delta"] >= 0 else theme.warning
        sign = "+" if c["delta"] > 0 else ""
        bars.append((c["label"], lo, hi, color,
                     f"{sign}{c['delta']:g}{unit}"))
    bars.append((end_label, 0, end_value, theme.primary,
                 f"{end_value:g}{unit}"))

    plot_x, plot_w = MARGIN + 0.55, CONTENT_W - 0.75
    plot_top, plot_bot = CONTENT_TOP + 0.55, bottom - 0.75
    v_lo = min(0, min(cum))
    v_hi = max(cum + [0])
    span = (v_hi - v_lo) or 1
    v_lo -= span * 0.12
    v_hi += span * 0.18

    def y_of(v):
        return plot_bot - (v - v_lo) / (v_hi - v_lo) * (plot_bot - plot_top)

    # zero line + axis
    _line(slide, plot_x - 0.15, y_of(0), plot_x + plot_w, y_of(0),
          theme.border, width=1.25)
    _txt(slide, MARGIN - 0.25, y_of(0) - 0.14, 0.7, 0.28, "0", size=10.5,
         color=theme.muted, font=theme.body_font, align=PP_ALIGN.RIGHT)

    n = len(bars)
    slot = plot_w / n
    bar_w = min(1.15, slot * 0.58)
    prev_top = None
    for i, (label, lo, hi, color, vlabel) in enumerate(bars):
        cx = plot_x + slot * i + slot / 2
        x = cx - bar_w / 2
        y_hi, y_lo = y_of(hi), y_of(lo)
        if prev_top is not None:
            _line(slide, prev_top[0], prev_top[1], x, prev_top[1],
                  theme.muted, width=1.0)
        _rect(slide, x, y_hi, bar_w, max(0.04, y_lo - y_hi), color,
              rounded=True)
        # value label above bar (below if bar hangs under zero)
        above = hi >= 0
        _txt(slide, cx - slot / 2 + 0.05,
             y_hi - 0.36 if above else y_lo + 0.06, slot - 0.1, 0.32,
             vlabel, size=13, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        _txt(slide, cx - slot / 2 + 0.05, plot_bot + 0.08, slot - 0.1,
             0.62, label, size=11, bold=(i in (0, n - 1)),
             color=theme.ink, font=theme.body_font,
             align=PP_ALIGN.CENTER, line_spacing=0.95)
        prev_top = (x + bar_w, y_of(cum[i]) if i < len(cum) else y_hi)
    _footnote(slide, theme, footnote or
              "Running total and end value computed in Python from the "
              "start value and signed changes.")
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------------------- radar
def add_radar_slide(prs, theme=DEFAULT_THEME, section="Radar",
                    headline="", attributes=None, series=None,
                    scale_max=5.0, scale_label="", insight="",
                    footnote="", project="", date="", page=None):
    """Radar/spider chart. attributes: [str] 4-8 axes.
    series: [{name, values, base}] 1-3 (Total / A / B); values are
    means/scores counted by caller, validated against scale_max."""
    attributes = list(attributes or [])
    series = list(series or [])
    if not (4 <= len(attributes) <= 8):
        raise ValueError("radar slide needs 4-8 attributes")
    if not (1 <= len(series) <= 3):
        raise ValueError("radar slide needs 1-3 series")
    for s in series:
        if len(s["values"]) != len(attributes):
            raise ValueError(f"radar series {s['name']!r}: "
                             f"{len(s['values'])} values for "
                             f"{len(attributes)} attributes")
        for v in s["values"]:
            if not (0 <= v <= scale_max):
                raise ValueError(f"radar series {s['name']!r}: value "
                                 f"{v} outside 0-{scale_max}")
    palette = [theme.series[0], theme.series[1], theme.series[2]]

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    cx, cy = MARGIN + 3.55, (CONTENT_TOP + bottom) / 2 - 0.08
    radius = min(1.95, (bottom - CONTENT_TOP) / 2 - 0.58)
    k = len(attributes)

    def pt(i, frac):
        a = math.radians(90 - 360 * i / k)
        return (cx + radius * frac * math.cos(a),
                cy - radius * frac * math.sin(a))

    # grid rings + scale labels on top axis
    for ring in (0.25, 0.5, 0.75, 1.0):
        _freeform(slide, [pt(i, ring) for i in range(k)],
                  line=theme.border, line_w=1.0)
        gx, gy = pt(0, ring)
        _txt(slide, gx + 0.06, gy - 0.13, 0.65, 0.26,
             f"{scale_max * ring:g}", size=9.5, color=theme.muted,
             font=theme.body_font)
    # spokes + attribute labels
    for i, attr in enumerate(attributes):
        ex, ey = pt(i, 1.0)
        _line(slide, cx, cy, ex, ey, theme.border, width=1.0)
        lx, ly = pt(i, 1.14)
        align = (PP_ALIGN.CENTER if abs(lx - cx) < 0.35 else
                 PP_ALIGN.LEFT if lx > cx else PP_ALIGN.RIGHT)
        _txt(slide, lx - 0.85, ly - 0.28, 1.7, 0.56, attr, size=11.5,
             bold=True, color=theme.ink, font=theme.body_font,
             align=align, anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.95)
    # series polygons
    for si, s in enumerate(series):
        pts = [pt(i, v / scale_max) for i, v in enumerate(s["values"])]
        _freeform(slide, pts, fill=palette[si], line=palette[si],
                  line_w=2.25, opacity=32)
        for (vx, vy) in pts:
            _oval(slide, vx - 0.045, vy - 0.045, 0.09, 0.09, palette[si],
                  line=theme.white, line_w=1.0)
    # legend + scale note, right column
    lx = MARGIN + 7.35
    _txt(slide, lx, CONTENT_TOP + 0.3, 4.4, 0.35, "SERIES", size=12,
         bold=True, color=theme.primary, font=theme.body_font)
    ly = CONTENT_TOP + 0.75
    for si, s in enumerate(series):
        _rect(slide, lx, ly + 0.05, 0.34, 0.22, palette[si], rounded=True)
        base_txt = f"  [N={s['base']}]" if s.get("base") is not None else ""
        if s.get("base") is not None and s["base"] < SMALL_BASE:
            base_txt += " (*)"
        _txt(slide, lx + 0.48, ly, 4.2, 0.35, f"{s['name']}{base_txt}",
             size=13, bold=True, color=theme.ink, font=theme.body_font)
        ly += 0.48
    note = scale_label or f"Scale 0–{scale_max:g} (mean score)"
    _txt(slide, lx, ly + 0.15, 4.4, 0.6, note, size=11.5,
         color=theme.muted, font=theme.body_font, line_spacing=1.1)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# --------------------------------------------------------------------- venn
def add_venn_slide(prs, theme=DEFAULT_THEME, section="Overlap",
                   headline="", sets=None, regions=None, base=None,
                   insight="", footnote="", project="", date="",
                   page=None):
    """Venn diagram, 2-3 circles. sets: [{label}] 2-3.
    regions: counted region sizes from caller —
      2 sets: {"only": [a, b], "overlap": ab}
      3 sets: {"only": [a, b, c], "pair": [ab, bc, ac], "centre": abc}
    base: total base N for % (defaults to sum of all regions)."""
    sets = list(sets or [])
    regions = regions or {}
    if len(sets) not in (2, 3):
        raise ValueError("venn slide needs 2 or 3 sets")
    only = list(regions.get("only") or [])
    if len(only) != len(sets):
        raise ValueError("venn slide: regions.only must match sets")
    if len(sets) == 2:
        pair, centre = [regions.get("overlap", 0)], 0
        region_counts = only + pair
    else:
        pair = list(regions.get("pair") or [])
        if len(pair) != 3:
            raise ValueError("venn slide: regions.pair needs 3 counts "
                             "[AB, BC, AC]")
        centre = regions.get("centre", 0)
        region_counts = only + pair + [centre]
    total = sum(region_counts)
    base = total if base is None else base
    if base < total:
        raise ValueError(f"venn slide: base {base} below region sum {total}")
    for c in region_counts:
        _check_count("region", c, base, "venn slide")
    palette = _panel_palette(theme)

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)
    mid_y = (CONTENT_TOP + bottom) / 2 - 0.05

    def region_label(count):
        return f"n={count}\n{_share(count, base)}"

    if len(sets) == 2:
        d, cx = 3.3, SLIDE_W / 2
        centers = [(cx - 1.0, mid_y), (cx + 1.0, mid_y)]
    else:
        d, cx = 2.7, SLIDE_W / 2
        centers = [(cx - 0.85, mid_y - 0.58), (cx + 0.85, mid_y - 0.58),
                   (cx, mid_y + 0.8)]
    for i, (ccx, ccy) in enumerate(centers):
        shp = _oval(slide, ccx - d / 2, ccy - d / 2, d, d, palette[i],
                    line=palette[i], line_w=2.0)
        _set_alpha(shp, 42)
    # set labels outside the circles (left / right), two lines each
    for i, s in enumerate(sets):
        set_total = only[i] + (pair[0] if len(sets) == 2 else
                               sum(pair[j] for j in range(3)
                                   if i in ((0, 1), (1, 2), (0, 2))[j])
                               + centre)
        ccx, ccy = centers[i]
        text = f"{s['label']}\nn={set_total} ({_share(set_total, base)})"
        if i == 0:
            _txt(slide, ccx - d / 2 - 2.85, ccy - 0.55, 2.7, 0.8, text,
                 size=13, bold=True, color=theme.primary,
                 font=theme.body_font, align=PP_ALIGN.RIGHT,
                 line_spacing=1.05)
        else:
            _txt(slide, ccx + d / 2 + 0.15, ccy - 0.55, 2.7, 0.8, text,
                 size=13, bold=True, color=theme.primary,
                 font=theme.body_font, align=PP_ALIGN.LEFT,
                 line_spacing=1.05)
    # region counts inside
    if len(sets) == 2:
        spots = [(centers[0][0] - 0.85, mid_y), (centers[1][0] + 0.85, mid_y),
                 (cx, mid_y)]
        counts = [only[0], only[1], pair[0]]
    else:
        spots = [(centers[0][0] - 0.62, centers[0][1] - 0.38),
                 (centers[1][0] + 0.62, centers[1][1] - 0.38),
                 (centers[2][0], centers[2][1] + 0.72),
                 (cx, mid_y - 0.82), (cx + 0.82, mid_y + 0.36),
                 (cx - 0.82, mid_y + 0.36), (cx, mid_y + 0.02)]
        counts = [only[0], only[1], only[2], pair[0], pair[1], pair[2],
                  centre]
    for (sx, sy), count in zip(spots, counts):
        _txt(slide, sx - 0.75, sy - 0.32, 1.5, 0.64, region_label(count),
             size=12.5, bold=True, color=theme.ink, font=theme.body_font,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
             line_spacing=1.0)
    _txt(slide, MARGIN, bottom - 0.38, 3.4, 0.3,
         f"Base N={base}" + ("  (*) small base — counts only"
                             if base < SMALL_BASE else ""),
         size=11, bold=True, color=theme.muted, font=theme.body_font)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------ pyramid
def add_pyramid_slide(prs, theme=DEFAULT_THEME, section="Pyramid",
                      headline="", levels=None, base=None, insight="",
                      footnote="", project="", date="", page=None):
    """Pyramid hierarchy, apex first. levels: [{label, count, note?}]
    3-6 levels, counted by caller. base defaults to sum of counts."""
    levels = list(levels or [])
    if not (3 <= len(levels) <= 6):
        raise ValueError("pyramid slide needs 3-6 levels")
    total = sum(lv["count"] for lv in levels)
    base = total if base is None else base
    if base < total:
        raise ValueError(f"pyramid slide: base {base} below level "
                         f"sum {total}")
    for lv in levels:
        _check_count(lv["label"], lv["count"], base, "pyramid slide")

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    n = len(levels)
    cx = MARGIN + 3.6
    top = CONTENT_TOP + 0.3
    avail_h = bottom - top - 0.35
    level_h = avail_h / n
    max_half = 2.85
    for i, lv in enumerate(levels):
        # trapezoid slice of the full triangle at this level
        f_top, f_bot = i / n, (i + 1) / n
        y0 = top + level_h * i + 0.035
        y1 = top + level_h * (i + 1) - 0.035
        hw0 = max(0.28, max_half * f_top)
        hw1 = max_half * f_bot
        color = _mix(theme.primary, theme.accent, i / max(1, n - 1) * 0.85)
        _freeform(slide, [(cx - hw0, y0), (cx + hw0, y0),
                          (cx + hw1, y1), (cx - hw1, y1)], fill=color)
        _txt(slide, cx - hw1, y0, hw1 * 2, y1 - y0, lv["label"],
             size=13 if hw1 > 1.1 else 11.5, bold=True,
             color=_text_on(color, theme), font=theme.body_font,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
             line_spacing=0.95)
        # n / % + note to the right of the level
        rx = cx + max_half + 0.45
        _line(slide, cx + hw1 + 0.08, (y0 + y1) / 2, rx - 0.12,
              (y0 + y1) / 2, theme.border, width=1.0)
        txt = f"n={lv['count']}  ({_share(lv['count'], base)})"
        if lv.get("note"):
            txt += f"  —  {lv['note']}"
        _txt(slide, rx, y0, SLIDE_W - MARGIN - rx, y1 - y0, txt,
             size=12.5, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    _txt(slide, MARGIN, bottom - 0.38, 3.4, 0.3,
         f"Base N={base}" + ("  (*) small base — counts only"
                             if base < SMALL_BASE else ""),
         size=11, bold=True, color=theme.muted, font=theme.body_font)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------------------- cycle
def add_cycle_slide(prs, theme=DEFAULT_THEME, section="Cycle",
                    headline="", steps=None, centre_label="",
                    insight="", footnote="", project="", date="",
                    page=None):
    """Cycle/process diagram. steps: [{title, detail?}] 3-6 steps in a
    circle with arc arrows between nodes."""
    steps = list(steps or [])
    if not (3 <= len(steps) <= 6):
        raise ValueError("cycle slide needs 3-6 steps")
    palette = _panel_palette(theme)

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    cx = SLIDE_W / 2
    cy = (CONTENT_TOP + bottom) / 2 + 0.12
    ring_r = min(1.62, (bottom - CONTENT_TOP) / 2 - 0.62)
    node_d = 0.92
    n = len(steps)

    def node_pt(i):
        a = math.radians(90 - 360 * i / n)
        return (cx + ring_r * math.cos(a), cy - ring_r * math.sin(a))

    # arc arrows between consecutive nodes (clockwise)
    for i in range(n):
        a0 = 90 - 360 * i / n
        a1 = 90 - 360 * (i + 1) / n
        gap = 360 / n * 0.30  # leave room for the node circles
        seg = []
        steps_arc = 18
        for j in range(steps_arc + 1):
            a = math.radians(a0 - gap / 2 +
                             (a1 - a0 + gap) * j / steps_arc)
            seg.append((cx + ring_r * math.cos(a),
                        cy - ring_r * math.sin(a)))
        _freeform(slide, seg, line=theme.muted, line_w=2.25, close=False)
        # arrowhead at arc end, pointing along travel direction
        ex, ey = seg[-1]
        a_end = math.radians(a1 + gap / 2)
        # tangent for clockwise motion at angle a_end
        tx, ty = math.sin(a_end), math.cos(a_end)
        tip = (ex + 0.13 * tx, ey + 0.13 * ty)
        px, py = -ty, tx  # perpendicular
        _freeform(slide, [tip,
                          (ex - 0.07 * tx + 0.075 * px,
                           ey - 0.07 * ty + 0.075 * py),
                          (ex - 0.07 * tx - 0.075 * px,
                           ey - 0.07 * ty - 0.075 * py)],
                  fill=theme.muted)
    # centre label
    if centre_label:
        _txt(slide, cx - 1.05, cy - 0.42, 2.1, 0.84, centre_label,
             size=14, bold=True, color=theme.primary,
             font=theme.heading_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    # nodes + outside labels
    for i, step in enumerate(steps):
        nx, ny = node_pt(i)
        color = palette[i % len(palette)]
        _oval(slide, nx - node_d / 2, ny - node_d / 2, node_d, node_d,
              color, line=theme.white, line_w=2.0)
        _txt(slide, nx - node_d / 2, ny - 0.21, node_d, 0.42, str(i + 1),
             size=19, bold=True, color=_text_on(color, theme),
             font=theme.heading_font, align=PP_ALIGN.CENTER)
        # label pushed radially outward from centre
        dx, dy = nx - cx, ny - cy
        dist = math.hypot(dx, dy) or 1
        lx = nx + dx / dist * 0.62
        ly = ny + dy / dist * 0.66
        label = step["title"]
        if step.get("detail"):
            label += f"\n{step['detail']}"
        if abs(dx) < 0.4:      # top / bottom node: centred label
            _txt(slide, lx - 1.25, ly - 0.42, 2.5, 0.84, label,
                 size=12.5, bold=True, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        elif dx > 0:           # right node: label grows rightward
            _txt(slide, lx, ly - 0.42, 2.5, 0.84, label, size=12.5,
                 bold=True, color=theme.ink, font=theme.body_font,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.0)
        else:                  # left node: label grows leftward
            _txt(slide, lx - 2.5, ly - 0.42, 2.5, 0.84, label,
                 size=12.5, bold=True, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------ scatter
def add_scatter_slide(prs, theme=DEFAULT_THEME, section="Scatter",
                      headline="", points=None, x_label="", y_label="",
                      x_range=None, y_range=None, quadrants=False,
                      x_mid=None, y_mid=None, quadrant_labels=None,
                      base=None, insight="", footnote="", project="",
                      date="", page=None):
    """Scatter plot. points: [{label, x, y, group?}] values counted/
    scored by caller. Ranges default to data min/max padded; points
    outside an explicit range raise (never silently clipped)."""
    points = list(points or [])
    if not (2 <= len(points) <= 24):
        raise ValueError("scatter slide needs 2-24 points")
    xs = [p["x"] for p in points]
    ys = [p["y"] for p in points]
    if x_range is None:
        pad = (max(xs) - min(xs)) * 0.15 or 1
        x_range = (min(xs) - pad, max(xs) + pad)
    if y_range is None:
        pad = (max(ys) - min(ys)) * 0.15 or 1
        y_range = (min(ys) - pad, max(ys) + pad)
    for p in points:
        if not (x_range[0] <= p["x"] <= x_range[1] and
                y_range[0] <= p["y"] <= y_range[1]):
            raise ValueError(f"scatter point {p['label']!r} "
                             f"({p['x']}, {p['y']}) outside axis ranges")
    groups = []
    for p in points:
        g = p.get("group", "")
        if g not in groups:
            groups.append(g)
    palette = _panel_palette(theme)
    group_color = {g: palette[i % len(palette)]
                   for i, g in enumerate(groups)}

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    plot_x = MARGIN + 0.85
    plot_w = CONTENT_W - 3.1
    plot_top = CONTENT_TOP + 0.35
    plot_bot = bottom - 0.85
    plot_h = plot_bot - plot_top

    def px(v):
        return plot_x + (v - x_range[0]) / (x_range[1] - x_range[0]) * plot_w

    def py(v):
        return plot_bot - (v - y_range[0]) / (y_range[1] - y_range[0]) * plot_h

    # gridlines + tick labels (min / mid / max each axis)
    for frac in (0, 0.25, 0.5, 0.75, 1.0):
        gx = plot_x + plot_w * frac
        gy = plot_top + plot_h * frac
        _line(slide, gx, plot_top, gx, plot_bot, theme.border, width=0.75)
        _line(slide, plot_x, gy, plot_x + plot_w, gy, theme.border,
              width=0.75)
    for frac in (0, 0.5, 1.0):
        xv = x_range[0] + (x_range[1] - x_range[0]) * frac
        yv = y_range[0] + (y_range[1] - y_range[0]) * frac
        _txt(slide, plot_x + plot_w * frac - 0.4, plot_bot + 0.07, 0.8,
             0.28, f"{xv:g}", size=10.5, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        _txt(slide, plot_x - 0.82, py(yv) - 0.14, 0.72, 0.28, f"{yv:g}",
             size=10.5, color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.RIGHT)
    # quadrant dividers + labels
    if quadrants:
        xm = (x_range[0] + x_range[1]) / 2 if x_mid is None else x_mid
        ym = (y_range[0] + y_range[1]) / 2 if y_mid is None else y_mid
        _line(slide, px(xm), plot_top, px(xm), plot_bot, theme.muted,
              width=1.25)
        _line(slide, plot_x, py(ym), plot_x + plot_w, py(ym), theme.muted,
              width=1.25)
        labels = quadrant_labels or ["", "", "", ""]  # TL TR BL BR
        spots = [(plot_x + 0.12, plot_top + 0.08),
                 (plot_x + plot_w - 2.12, plot_top + 0.08),
                 (plot_x + 0.12, plot_bot - 0.36),
                 (plot_x + plot_w - 2.12, plot_bot - 0.36)]
        for (qx, qy), lab in zip(spots, labels):
            if lab:
                _txt(slide, qx, qy, 2.0, 0.3, lab, size=10.5, bold=True,
                     color=theme.muted, font=theme.body_font,
                     align=PP_ALIGN.CENTER if qx > plot_x + 1
                     else PP_ALIGN.LEFT)
    # axis titles
    _txt(slide, plot_x, plot_bot + 0.38, plot_w, 0.32, x_label,
         size=12, bold=True, color=theme.primary, font=theme.body_font,
         align=PP_ALIGN.CENTER)
    _txt(slide, MARGIN - 0.35, plot_top - 0.32, 3.2, 0.3, y_label,
         size=12, bold=True, color=theme.primary, font=theme.body_font)
    # points + labels (label flips left near right edge)
    for p in points:
        cxp, cyp = px(p["x"]), py(p["y"])
        _oval(slide, cxp - 0.085, cyp - 0.085, 0.17, 0.17,
              group_color[p.get("group", "")], line=theme.white,
              line_w=1.25)
        if cxp > plot_x + plot_w - 1.5:
            _txt(slide, cxp - 1.62, cyp - 0.15, 1.45, 0.3, p["label"],
                 size=11, bold=True, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.RIGHT)
        else:
            _txt(slide, cxp + 0.15, cyp - 0.15, 1.6, 0.3, p["label"],
                 size=11, bold=True, color=theme.ink,
                 font=theme.body_font)
    # legend right (only when groups named)
    named = [g for g in groups if g]
    if named:
        lx = plot_x + plot_w + 0.45
        _txt(slide, lx, CONTENT_TOP + 0.35, 2.2, 0.35, "GROUP", size=12,
             bold=True, color=theme.primary, font=theme.body_font)
        ly = CONTENT_TOP + 0.8
        for g in named:
            _oval(slide, lx, ly + 0.04, 0.18, 0.18, group_color[g])
            _txt(slide, lx + 0.3, ly, 2.0, 0.32, g, size=12,
                 color=theme.ink, font=theme.body_font)
            ly += 0.42
    if base is not None:
        _txt(slide, plot_x + plot_w + 0.45, bottom - 0.42, 2.2, 0.32,
             f"Base N={base}" + (" (*)" if base < SMALL_BASE else ""),
             size=11, bold=True, color=theme.muted, font=theme.body_font)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide



# ---------------------------------------------------------------- org chart
def add_org_chart_slide(prs, theme=DEFAULT_THEME, section="Structure",
                        headline="", root=None, insight="",
                        footnote="", project="", date="", page=None):
    """Hierarchy/org chart. root: {label, sub?, children: [...]}
    nested dict, max depth 4, max 18 boxes. Boxes + elbow connectors."""
    if not root or not root.get("label"):
        raise ValueError("org chart slide needs root {label, children}")

    def depth(node):
        kids = node.get("children") or []
        return 1 + max((depth(k) for k in kids), default=0)

    def count(node):
        return 1 + sum(count(k) for k in node.get("children") or [])

    def leaves(node):
        kids = node.get("children") or []
        return max(1, sum(leaves(k) for k in kids))

    if depth(root) > 4:
        raise ValueError("org chart slide: max depth 4")
    if count(root) > 18:
        raise ValueError("org chart slide: max 18 boxes")

    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    bottom = _insight(slide, theme, insight)

    levels = depth(root)
    top = CONTENT_TOP + 0.3
    level_h = (bottom - top - 0.25) / levels
    box_h = min(0.78, level_h - 0.42)
    total_leaves = leaves(root)
    leaf_w = CONTENT_W / total_leaves
    box_w = min(2.35, leaf_w - 0.18)
    font_size = 12.5 if box_w > 1.7 else 10.5

    def draw(node, x0, level):
        """Draw subtree in leaf-slot span starting x0; return centre x."""
        kids = node.get("children") or []
        span = leaves(node) * leaf_w
        cx = x0 + span / 2
        y = top + level_h * level
        is_root = level == 0
        fill = theme.primary if is_root else theme.surface
        _rect(slide, cx - box_w / 2, y, box_w, box_h, fill,
              line=None if is_root else theme.border, rounded=True)
        label = node["label"]
        if node.get("sub"):
            label += f"\n{node['sub']}"
        _txt(slide, cx - box_w / 2 + 0.08, y + 0.05, box_w - 0.16,
             box_h - 0.1, label, size=font_size, bold=True,
             color=theme.white if is_root else theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        if kids:
            mid_y = y + box_h + (level_h - box_h) / 2
            child_centres = []
            child_x = x0
            for kid in kids:
                child_centres.append(draw(kid, child_x, level + 1))
                child_x += leaves(kid) * leaf_w
            _line(slide, cx, y + box_h, cx, mid_y, theme.muted, width=1.25)
            _line(slide, child_centres[0], mid_y, child_centres[-1],
                  mid_y, theme.muted, width=1.25)
            for ccx in child_centres:
                _line(slide, ccx, mid_y, ccx, y + level_h, theme.muted,
                      width=1.25)
        return cx

    draw(root, MARGIN, 0)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------- sample
def build_visual_designs_sample(output_path, theme=DEFAULT_THEME):
    """One SAMPLE slide per visual function (owner review)."""
    prs = create_presentation()
    meta = {"project": "Visual designs — SAMPLE", "date": "December 2026"}
    add_map_slide(
        prs, theme, section="Geographic coverage",
        headline="Yangon and Mandalay carry two-thirds of the sample "
                 "(SAMPLE)",
        regions=[
            {"name": "Yangon", "count": 126, "note": "urban core"},
            {"name": "Mandalay", "count": 74},
            {"name": "Ayeyarwady", "count": 38},
            {"name": "Bago", "count": 27},
            {"name": "Sagaing", "count": 19},
            {"name": "Shan", "count": 16}],
        base=300,
        insight="Weight Yangon/Mandalay reads; small regions are "
                "directional only. (SAMPLE)", page=1, **meta)
    add_gauge_slide(
        prs, theme, section="KPI gauges",
        headline="Satisfaction on target; awareness still short (SAMPLE)",
        gauges=[
            {"label": "Awareness", "value": 62, "target": 75, "max": 100,
             "unit": "%", "base": 300},
            {"label": "Satisfaction (mean)", "value": 4.18, "target": 4.0,
             "max": 5, "base": 300, "sub": "Top-2-box 72%"},
            {"label": "Repeat purchase", "value": 48, "target": 50,
             "max": 100, "unit": "%", "base": 300},
            {"label": "NPS", "value": 34, "target": 40, "max": 100,
             "base": 300}],
        insight="Close the awareness gap first; satisfaction already "
                "beats target. (SAMPLE)", page=2, **meta)
    add_waterfall_slide(
        prs, theme, section="Waterfall",
        headline="Price rises ate the volume gain (SAMPLE)",
        start={"label": "Q1 revenue", "value": 100},
        changes=[
            {"label": "Volume", "delta": 18},
            {"label": "Price", "delta": -12},
            {"label": "New outlets", "delta": 9},
            {"label": "Churn", "delta": -6},
            {"label": "Promo cost", "delta": -4}],
        end_label="Q2 revenue", unit="m",
        insight="Net +5m: growth is real but price sensitivity is the "
                "drag. (SAMPLE)", page=3, **meta)
    add_radar_slide(
        prs, theme, section="Brand image radar",
        headline="Brand A leads on quality, trails on value (SAMPLE)",
        attributes=["Quality", "Value", "Service", "Range",
                    "Availability", "Trust"],
        series=[
            {"name": "Total", "base": 300,
             "values": [4.1, 3.4, 3.9, 3.6, 3.8, 4.0]},
            {"name": "Segment A", "base": 150,
             "values": [4.4, 3.1, 4.2, 3.9, 4.0, 4.3]},
            {"name": "Segment B", "base": 150,
             "values": [3.8, 3.7, 3.6, 3.3, 3.6, 3.7]}],
        scale_max=5.0, scale_label="Mean score, scale 0–5 (SAMPLE)",
        insight="Value is the fixable gap, especially for Segment A. "
                "(SAMPLE)", page=4, **meta)
    add_venn_slide(
        prs, theme, section="Channel overlap",
        headline="Most shoppers use both modern and traditional trade "
                 "(SAMPLE)",
        sets=[{"label": "Modern trade"}, {"label": "Traditional trade"},
              {"label": "Online"}],
        regions={"only": [42, 58, 21], "pair": [66, 18, 30],
                 "centre": 45},
        base=300,
        insight="Plan for the overlap shopper, not single-channel "
                "buyers. (SAMPLE)", page=5, **meta)
    add_pyramid_slide(
        prs, theme, section="Income pyramid",
        headline="The base is broad; premium is a thin top (SAMPLE)",
        levels=[
            {"label": "Premium", "count": 24, "note": "top tier"},
            {"label": "Upper-middle", "count": 57},
            {"label": "Middle", "count": 96},
            {"label": "Lower-middle", "count": 78},
            {"label": "Base", "count": 45}],
        base=300,
        insight="Volume sits in the middle; premium needs a reason to "
                "pay. (SAMPLE)", page=6, **meta)
    add_cycle_slide(
        prs, theme, section="Purchase cycle",
        headline="The loop restarts at trigger, not at shelf (SAMPLE)",
        steps=[
            {"title": "Trigger", "detail": "Need or occasion"},
            {"title": "Search", "detail": "Ask, scroll, compare"},
            {"title": "Buy", "detail": "Outlet + pack choice"},
            {"title": "Use", "detail": "Experience at home"},
            {"title": "Share", "detail": "Recommend or warn"}],
        centre_label="Purchase\ncycle",
        insight="Win the search moment; the shelf only confirms. "
                "(SAMPLE)", page=7, **meta)
    add_scatter_slide(
        prs, theme, section="Price vs quality",
        headline="Brand C is priced above its quality read (SAMPLE)",
        points=[
            {"label": "Brand A", "x": 3.2, "y": 4.3, "group": "Ours"},
            {"label": "Brand B", "x": 2.4, "y": 3.5, "group": "Competitor"},
            {"label": "Brand C", "x": 4.4, "y": 3.6, "group": "Competitor"},
            {"label": "Brand D", "x": 1.8, "y": 2.6, "group": "Competitor"},
            {"label": "Brand E", "x": 3.9, "y": 4.6, "group": "Competitor"},
            {"label": "Brand F", "x": 2.9, "y": 3.1, "group": "Ours"}],
        x_label="Perceived price (mean, 0–5)", y_label="Perceived quality",
        x_range=(1.0, 5.0), y_range=(2.0, 5.0), quadrants=True,
        quadrant_labels=["Value heroes", "Premium justified",
                         "Weak value", "Overpriced risk"],
        base=300,
        insight="Hold A's price; C is exposed if quality slips. "
                "(SAMPLE)", page=8, **meta)
    from rf_more_design import add_matrix_slide
    add_matrix_slide(
        prs, theme, section="SWOT",
        headline="Trust is the strength; availability is the gap (SAMPLE)",
        quadrants=[
            {"title": "S — STRENGTHS", "color": theme.primary_mid,
             "items": [{"text": "Trusted quality", "n": 216, "base": 300},
                       {"text": "Service praised in FGDs", "n": 24,
                        "base": 32}]},
            {"title": "W — WEAKNESSES", "color": theme.warning,
             "items": [{"text": "Hard to find in rural outlets",
                        "n": 118, "base": 300},
                       "Price seen as high by Segment B"]},
            {"title": "O — OPPORTUNITIES", "color": theme.series[2],
             "items": ["Online channel still small (n=114 of 300 use it)",
                       {"text": "Premium tier growing", "n": 57,
                        "base": 300}]},
            {"title": "T — THREATS", "color": theme.accent,
             "items": ["Competitor C discounting",
                       {"text": "Input cost rises squeeze margin", "n": 9,
                        "base": 12}]}],
        footnote="Evidence counts shown where given; (*) = base under 10.",
        page=9, **meta)
    add_org_chart_slide(
        prs, theme, section="Fieldwork structure",
        headline="Three regional teams report to one field manager "
                 "(SAMPLE)",
        root={"label": "Field Manager", "sub": "1 person",
              "children": [
                  {"label": "Yangon Team", "sub": "6 interviewers",
                   "children": [{"label": "Supervisor A"},
                                {"label": "Supervisor B"}]},
                  {"label": "Mandalay Team", "sub": "4 interviewers",
                   "children": [{"label": "Supervisor C"}]},
                  {"label": "Rural Team", "sub": "4 interviewers",
                   "children": [{"label": "Supervisor D"},
                                {"label": "Supervisor E"}]}]},
        insight="Yangon carries the load; rural cover is thinnest. "
                "(SAMPLE)", page=10, **meta)
    return save_report(prs, output_path)


if __name__ == "__main__":
    out = Path(__file__).with_name("visual-designs-sample.pptx")
    print(build_visual_designs_sample(out))
