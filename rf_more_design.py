"""
rf_more_design.py — remaining gap slide designs (2026-12-11).

Owner direction: build the set complete; unwanted designs can be
deleted later. Every function here is separate/removable — delete a
function and nothing else changes.

  * add_agenda_slide           numbered contents
  * add_recommendations_slide  finding -> implication -> action table
  * add_photo_slide            picture-led + verbatim quote evidence
  * add_heatmap_slide          dimension-ratings heatmap
  * add_trend_slide            wave trend lines (Total / A / B)
  * add_funnel_slide           KPI funnel with conversion
  * add_evp_gap_slide          EVP promised vs felt gap
  * add_matrix_slide           2x2 framework / segment matrix grid
  * add_timeline_slide         phases / milestones timeline
  * add_jar_slide              just-about-right stacked bars
  * add_blind_test_slide       blind vs branded trio, winner marked
  * add_closing_slide          thank-you / next steps / contact
  * add_factor_path_slide      driver boxes, path arrows, coef, R2
  * add_before_after_slide     pre/post bars + significance markers
  * add_archetype_slide        archetype wheel + evidence quote

Same conventions as rf_report_design: ReportTheme colours/fonts per
client, straight header band, circle page number, footer, editable
native shapes/tables, no diagonal decoration.

Evidence rules (same as the rest of the design code):
  * base N= shown wherever a % or mean is shown
  * percentages computed here from Python-counted counts
  * base < 10 -> "(*)" flag + count/base, never a bare %
  * quotes pass through verbatim with n=X of Y + source
  * numbers are never invented here — callers pass counted values

Dependency: python-pptx (via rf_report_design).
"""

from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from rf_report_design import (
    CONTENT_W, DEFAULT_THEME, MARGIN, SLIDE_H, SLIDE_W, SMALL_BASE,
    _check_count, _footer, _header, _line, _mix, _panel_data,
    _panel_palette, _pct_text, _rect, _rgb, _share, _slide, _takeaway,
    _text_on, _txt, create_presentation,
    format_count, save_report,
)

CONTENT_TOP = 1.55
CONTENT_BOTTOM = SLIDE_H - 0.45


# ------------------------------------------------------------------ helpers
def _oval(slide, x, y, d, fill, line=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y),
                                 Inches(d), Inches(d))
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(1.5)
    shp.shadow.inherit = False
    return shp


def _footnote(slide, theme, text, y=CONTENT_BOTTOM - 0.32):
    if text:
        _txt(slide, MARGIN, y, CONTENT_W, 0.3, text, size=10, italic=True,
             color=theme.muted, font=theme.body_font, line_spacing=1.05)


# ------------------------------------------------------------------- agenda
def add_agenda_slide(prs, theme=DEFAULT_THEME, section="Agenda",
                     headline="What we will cover", items=None,
                     subtitle="", project="", date="", page=None):
    """Numbered contents. items: [str] or [{title, detail}] (1-10)."""
    items = items or []
    if not (1 <= len(items) <= 10):
        raise ValueError("agenda slide needs 1-10 items")
    norm = []
    for it in items:
        if isinstance(it, dict):
            norm.append((str(it.get("title", "")), str(it.get("detail", ""))))
        else:
            norm.append((str(it), ""))
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if subtitle:
        _txt(slide, MARGIN, y + 0.05, CONTENT_W, 0.35, subtitle, size=13,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.5
    cols = 1 if len(norm) <= 5 else 2
    per_col = (len(norm) + cols - 1) // cols
    gap = 0.35
    col_w = (CONTENT_W - gap * (cols - 1)) / cols
    top = y + 0.25
    row_h = min(1.55, (CONTENT_BOTTOM - 0.15 - top) / per_col)
    for i, (title, detail) in enumerate(norm):
        col, row = divmod(i, per_col)
        x = MARGIN + col * (col_w + gap)
        ry = top + row * row_h
        _rect(slide, x, ry, col_w, row_h - 0.14,
              theme.surface if i % 2 == 0 else theme.white,
              line=theme.border, rounded=True)
        _oval(slide, x + 0.18, ry + (row_h - 0.14 - 0.52) / 2, 0.52,
              theme.primary_mid)
        _txt(slide, x + 0.18, ry + (row_h - 0.14) / 2 - 0.19, 0.52, 0.38,
             str(i + 1), size=17, bold=True, color=theme.white,
             font=theme.heading_font, align=PP_ALIGN.CENTER)
        _txt(slide, x + 0.92, ry + 0.12, col_w - 1.1,
             0.4 if detail else row_h - 0.38, title, size=16, bold=True,
             color=theme.ink, font=theme.heading_font,
             anchor=MSO_ANCHOR.MIDDLE if not detail else MSO_ANCHOR.TOP)
        if detail:
            _txt(slide, x + 0.92, ry + 0.48, col_w - 1.1, 0.32, detail,
                 size=11.5, color=theme.muted, font=theme.body_font)
    _footer(slide, theme, project, date)
    return slide


# ---------------------------------------------------------- recommendations
def _normalise_recommendations(items, rows):
    """Accept structured items or a legacy table-rows list."""
    out = []
    if rows:
        body = list(rows)
        head = [str(c).strip().lower() for c in body[0]] if body else []
        if any(k in " ".join(head) for k in
               ("recommend", "finding", "owner", "action")):
            body = body[1:]
        for r in body:
            cells = [str(c) for c in r]
            if len(cells) >= 6:
                out.append({"finding": cells[1], "implication": cells[2],
                            "recommendation": cells[3],
                            "priority": cells[4], "owner": cells[5],
                            "timeline": cells[6] if len(cells) > 6 else ""})
            elif len(cells) == 5:
                out.append({"finding": cells[1], "implication": cells[2],
                            "recommendation": cells[3], "owner": cells[4]})
            elif len(cells) == 4:
                out.append({"finding": cells[1], "recommendation": cells[2],
                            "owner": cells[3]})
            elif len(cells) == 3:
                out.append({"recommendation": cells[1], "owner": cells[2]})
            elif len(cells) == 2:
                out.append({"recommendation": cells[0], "owner": cells[1]})
            elif cells:
                out.append({"recommendation": cells[0]})
        return out
    for it in items or []:
        if isinstance(it, dict):
            out.append({k: str(it.get(k, "")) for k in
                        ("finding", "implication", "recommendation",
                         "priority", "owner", "timeline")})
        elif isinstance(it, (list, tuple)):
            cells = [str(c) for c in it]
            if len(cells) >= 6:
                out.append({"finding": cells[0], "implication": cells[1],
                            "recommendation": cells[2],
                            "priority": cells[3], "owner": cells[4],
                            "timeline": cells[5]})
            elif len(cells) == 3:
                out.append({"finding": cells[0], "recommendation": cells[1],
                            "owner": cells[2]})
            elif len(cells) == 2:
                out.append({"recommendation": cells[0], "owner": cells[1]})
            elif cells:
                out.append({"recommendation": cells[0]})
        else:
            out.append({"recommendation": str(it)})
    return out


def add_recommendations_slide(prs, theme=DEFAULT_THEME,
                              section="Recommendations", headline="",
                              items=None, rows=None, footnote="",
                              project="", date="", page=None):
    """Finding -> implication -> recommendation -> priority/owner/time.

    items: [{finding, implication, recommendation, priority, owner,
    timeline}] (finding/implication optional; layout adapts), or legacy
    tuples (recommendation, owner/timing). rows: legacy table rows.
    """
    recs = _normalise_recommendations(items, rows)
    if not (1 <= len(recs) <= 8):
        raise ValueError("recommendations slide needs 1-8 items")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    has_finding = any(r.get("finding") for r in recs)
    has_impl = any(r.get("implication") for r in recs)
    cols = []  # (header, width, key)
    if has_finding:
        cols.append(("FINDING", 2.9, "finding"))
    if has_impl:
        cols.append(("IMPLICATION", 2.9, "implication"))
    cols.append(("RECOMMENDATION", 3.6 if has_finding else 7.6,
                 "recommendation"))
    cols.append(("PRIORITY / OWNER / TIMING",
                 CONTENT_W - sum(c[1] for c in cols), "_meta"))
    top = y + 0.22
    avail = CONTENT_BOTTOM - (0.42 if footnote else 0.1) - top
    row_h = avail / (len(recs) + 1)
    longest = max((len(str(r.get(k, ""))) for r in recs
                   for k in ("finding", "recommendation")), default=0)
    font = 12 if len(recs) <= 5 else 10.5
    if longest > 160:
        font = min(font, 9.5)
    elif longest > 110:
        font = min(font, 10.5)
    # header row
    x = MARGIN
    for title, w, _key in cols:
        _rect(slide, x, top, w, row_h, theme.primary)
        _txt(slide, x + 0.16, top, w - 0.3, row_h, title, size=11,
             bold=True, color=theme.white, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE)
        x += w
    for i, rec in enumerate(recs):
        ry = top + row_h * (i + 1)
        x = MARGIN
        for _title, w, key in cols:
            _rect(slide, x, ry, w, row_h,
                  theme.surface if i % 2 == 0 else theme.white,
                  line=theme.border)
            if key == "_meta":
                meta = " · ".join(p for p in (rec.get("priority", ""),
                                              rec.get("owner", ""),
                                              rec.get("timeline", "")) if p)
                _txt(slide, x + 0.16, ry + 0.08, w - 0.3, row_h - 0.16,
                     meta or "—", size=font, bold=bool(rec.get("priority")),
                     color=theme.primary if rec.get("priority")
                     else theme.ink, font=theme.body_font,
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.08)
            else:
                _txt(slide, x + 0.16, ry + 0.08, w - 0.3, row_h - 0.16,
                     rec.get(key, "") or "—", size=font,
                     bold=(key == "recommendation"), color=theme.ink,
                     font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE,
                     line_spacing=1.08)
            x += w
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------------------- photo
def _insert_picture_fill(slide, path, x, y, w, h):
    """Insert picture cropped to fill the box (no distortion)."""
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    img_w, img_h = pic.image.size
    img_ratio, box_ratio = img_w / img_h, w / h
    if img_ratio > box_ratio:      # too wide: crop left/right
        crop = (1 - box_ratio / img_ratio) / 2
        pic.crop_left = pic.crop_right = crop
    elif img_ratio < box_ratio:    # too tall: crop top/bottom
        crop = (1 - img_ratio / box_ratio) / 2
        pic.crop_top = pic.crop_bottom = crop
    pic.shadow.inherit = False
    return pic


def add_photo_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                    question="", photo_path=None, caption="",
                    placeholder_label="FIELDWORK PHOTO",
                    quote="", n=None, total=None, source="",
                    findings=None, rows=None, categories=None,
                    series=None, project="", date="", page=None):
    """Picture-led slide: large photo + caption, verbatim quote and
    findings beside it (diary / shop-along / POSM / pack & shelf).

    findings: [str]. rows: legacy evidence rows (theme, voice, action)
    — shown as "theme — action" bullets. Quote verbatim, n=X of Y +
    source shown; a quote without a source is an error.
    """
    if quote and not source:
        raise ValueError("photo slide: quote needs a source")
    bullets = list(findings or [])
    for ci, cat in enumerate(categories or []):
        parts = []
        for srs in series or []:
            base = srs.get("base")
            val = srs["values"][ci]
            parts.append(f"{srs.get('name', '')} "
                         + ("(*)" if base and base < SMALL_BASE
                            else _pct_text(val, base or 999))
                         + (f" [N={base}]" if base else ""))
        bullets.append(f"{cat}: " + " · ".join(parts))
    for r in rows or []:
        cells = [str(c) for c in r]
        bullets.append(f"{cells[0]} — {cells[2]}" if len(cells) >= 3
                       else cells[0])
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    photo_w, photo_h = 7.55, 4.18
    photo_y = y + 0.15
    if photo_path:
        if not Path(photo_path).exists():
            raise FileNotFoundError(f"photo slide: no file {photo_path}")
        _insert_picture_fill(slide, photo_path, MARGIN, photo_y,
                             photo_w, photo_h)
    else:
        _rect(slide, MARGIN, photo_y, photo_w, photo_h, theme.surface,
              line=theme.border, rounded=True)
        _oval(slide, MARGIN + photo_w / 2 - 0.55, photo_y + 1.25, 1.1,
              _mix(theme.surface, theme.primary_mid, 0.35))
        _rect(slide, MARGIN + 0.7, photo_y + 2.75, photo_w - 1.4, 0.55,
              _mix(theme.surface, theme.primary_mid, 0.55), rounded=True)
        _txt(slide, MARGIN, photo_y + 3.5, photo_w, 0.35,
             placeholder_label.upper(), size=13, bold=True,
             color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.CENTER)
        _txt(slide, MARGIN, photo_y + 3.85, photo_w, 0.3,
             "Placeholder — replace with the real fieldwork photo",
             size=10.5, italic=True, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER)
    if caption:
        _txt(slide, MARGIN, photo_y + photo_h + 0.1, photo_w, 0.55,
             caption, size=11, italic=True, color=theme.muted,
             font=theme.body_font, line_spacing=1.08)
    # right column: quote + findings
    rx = MARGIN + photo_w + 0.35
    rw = SLIDE_W - MARGIN - rx
    ry = photo_y
    if quote:
        _rect(slide, rx, ry, rw, 1.85, theme.takeaway_bg, rounded=True)
        _rect(slide, rx, ry, 0.07, 1.85, theme.accent)
        _txt(slide, rx + 0.22, ry + 0.14, rw - 0.42, 1.15, f'"{quote}"',
             size=13.5, italic=True, color=theme.ink,
             font=theme.body_font, line_spacing=1.12)
        meta = []
        if n is not None and total is not None:
            meta.append(f"n={n} of {total}")
        if source:
            meta.append(f"Source: {source}")
        _txt(slide, rx + 0.22, ry + 1.42, rw - 0.42, 0.35,
             "  |  ".join(meta), size=10, bold=True,
             color=theme.primary_mid, font=theme.body_font,
             line_spacing=1.05)
        ry += 2.05
    if bullets:
        _txt(slide, rx, ry, rw, 0.3, "WHAT WE SAW", size=11, bold=True,
             color=theme.primary, font=theme.body_font)
        ry += 0.38
        for b in bullets[:5]:
            _oval(slide, rx + 0.02, ry + 0.09, 0.11, theme.accent)
            _txt(slide, rx + 0.28, ry, rw - 0.28, 0.72, b, size=11.5,
                 color=theme.ink, font=theme.body_font, line_spacing=1.08)
            ry += 0.78
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------ heatmap
def _parse_number(cell):
    text = str(cell).replace("%", "").replace(",", "").strip()
    try:
        return float(text)
    except ValueError:
        return None


def add_heatmap_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                      question="", dimensions=None, columns=None,
                      values=None, bases=None, base=None, scale=None,
                      value_format="mean", rows=None, footnote="",
                      project="", date="", page=None):
    """Dimension-ratings heatmap: rows = dimensions, columns =
    concepts/segments, colour intensity by value, base N= per column.

    values: matrix matching dimensions x columns. value_format:
    'mean' (scale default 1-5) or 'pct' (0-100). bases: per-column
    base list (or single base). rows: legacy table rows to parse.
    Small base: pct cells show (*); mean cells show value + (*).
    """
    if rows and not values:
        head = [str(c) for c in rows[0]]
        columns = head[1:]
        dimensions, values = [], []
        for r in rows[1:]:
            dimensions.append(str(r[0]))
            values.append([_parse_number(c) for c in r[1:]])
        if any(v is None for row in values for v in row):
            raise ValueError("heatmap rows: non-numeric rating cell")
        if value_format == "mean" and any(v > 5 for row in values
                                          for v in row):
            value_format = "pct"
    dimensions = dimensions or []
    columns = columns or []
    values = values or []
    if not dimensions or not columns or len(values) != len(dimensions) \
            or any(len(r) != len(columns) for r in values):
        raise ValueError("heatmap: dimensions/columns/values mismatch")
    if bases is None:
        bases = [base] * len(columns) if base else [None] * len(columns)
    if len(bases) != len(columns):
        raise ValueError("heatmap: bases must match columns")
    lo, hi = scale or ((0, 100) if value_format == "pct" else (1, 5))
    for row in values:
        for v in row:
            if v < lo or v > hi:
                raise ValueError(f"heatmap: value {v} outside scale "
                                 f"{lo}-{hi}")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    label_w = 3.4
    cell_w = (CONTENT_W - label_w) / len(columns)
    top = y + 0.22
    avail = CONTENT_BOTTOM - (0.75 if footnote else 0.35) - top
    row_h = avail / (len(dimensions) + 1)
    # header
    _rect(slide, MARGIN, top, label_w, row_h, theme.primary)
    _txt(slide, MARGIN + 0.16, top, label_w - 0.3, row_h, "DIMENSION",
         size=11, bold=True, color=theme.white, font=theme.body_font,
         anchor=MSO_ANCHOR.MIDDLE)
    for j, col in enumerate(columns):
        x = MARGIN + label_w + j * cell_w
        _rect(slide, x, top, cell_w, row_h, theme.primary)
        label = str(col)
        if bases[j]:
            label += f"\nN={bases[j]}" + (" (*)" if bases[j] < SMALL_BASE
                                         else "")
        _txt(slide, x + 0.08, top + 0.04, cell_w - 0.16, row_h - 0.08,
             label, size=11, bold=True, color=theme.white,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    for i, dim in enumerate(dimensions):
        ry = top + row_h * (i + 1)
        _rect(slide, MARGIN, ry, label_w, row_h,
              theme.surface if i % 2 == 0 else theme.white,
              line=theme.border)
        _txt(slide, MARGIN + 0.16, ry, label_w - 0.3, row_h, str(dim),
             size=12, bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        for j, v in enumerate(values[i]):
            x = MARGIN + label_w + j * cell_w
            t = (v - lo) / (hi - lo) if hi > lo else 0
            fill = _mix(theme.surface, theme.primary_mid, 0.12 + 0.88 * t)
            _rect(slide, x, ry, cell_w, row_h, fill, line=theme.white)
            small = bases[j] is not None and bases[j] < SMALL_BASE
            if value_format == "pct":
                text = "(*)" if small else _pct_text(v, bases[j] or 999)
            else:
                text = f"{v:.2f}" + (" (*)" if small else "")
            _txt(slide, x, ry, cell_w, row_h, text, size=14, bold=True,
                 color=_text_on(fill, theme), font=theme.body_font,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    note = footnote or ("Darker = higher rating. "
                        + (f"Scale {lo:g}–{hi:g}. " if value_format == "mean"
                           else "")
                        + "Base N= per column; (*) = base under 10.")
    _footnote(slide, theme, note)
    _footer(slide, theme, project, date)
    return slide


# -------------------------------------------------------------------- trend
def add_trend_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                    question="", waves=None, categories=None, series=None,
                    insight="", footnote="", project="", date="",
                    page=None):
    """Wave trend lines. waves: [label]; series: [{name, values:[%],
    base or bases:[per wave]}]. Base shown per wave; small-base points
    labelled (*) with no %. categories = legacy chart-slide alias."""
    waves = waves or categories or []
    series = series or []
    if len(waves) < 2 or not series:
        raise ValueError("trend slide needs 2+ waves and 1+ series")
    for s in series:
        if len(s.get("values", [])) != len(waves):
            raise ValueError(f"trend: series {s.get('name')!r} values "
                             "must match waves")
        if any(v < 0 or v > 100 for v in s["values"]):
            raise ValueError("trend: values are % and must be 0-100")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    palette = _panel_palette(theme)
    lx = MARGIN
    for i, s in enumerate(series):
        _line(slide, lx, y + 0.14, lx + 0.55, y + 0.14,
              palette[i % len(palette)], width=3.0)
        _oval(slide, lx + 0.21, y + 0.075, 0.13, palette[i % len(palette)])
        _txt(slide, lx + 0.65, y, 2.4, 0.3, str(s.get("name", "")),
             size=11.5, bold=True, color=theme.ink, font=theme.body_font)
        lx += 3.1
    chart_top = y + 0.72
    chart_bottom = 5.42 if insight else 6.35
    chart_h = chart_bottom - chart_top
    axis_x, axis_w = MARGIN + 0.55, CONTENT_W - 1.1
    peak = max(v for s in series for v in s["values"])
    y_max = 100 if peak > 72 else (80 if peak > 55 else 60)
    for grid in range(0, y_max + 1, 20):
        gy = chart_bottom - chart_h * grid / y_max
        _line(slide, axis_x, gy, axis_x + axis_w, gy, theme.border,
              width=0.75)
        _txt(slide, MARGIN - 0.05, gy - 0.11, 0.5, 0.22, f"{grid}%",
             size=9, color=theme.muted, font=theme.body_font,
             align=PP_ALIGN.RIGHT)

    def point(i, v):
        px = axis_x + axis_w * i / (len(waves) - 1)
        py = chart_bottom - chart_h * v / y_max
        return px, py

    for si, s in enumerate(series):
        color = palette[si % len(palette)]
        bases = s.get("bases") or [s.get("base")] * len(waves)
        pts = [point(i, v) for i, v in enumerate(s["values"])]
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            _line(slide, x1, y1, x2, y2, color, width=3.0)
        for i, ((px, py), v) in enumerate(zip(pts, s["values"])):
            small = bases[i] is not None and bases[i] < SMALL_BASE
            _oval(slide, px - 0.075, py - 0.075, 0.15,
                  theme.border if small else color, line=theme.white)
            label = "(*)" if small else _pct_text(v, bases[i] or 999)
            # rank at this wave: highest label above, others below,
            # so close lines do not print labels on top of each other
            ranked = sorted((s2["values"][i] for s2 in series),
                            reverse=True)
            rank = ranked.index(v)
            above = rank == 0
            shift = (0, -0.42, 0.42, -0.42, 0.42)[min(rank, 4)]
            lx = min(max(px - 0.45 + shift, 0.15), SLIDE_W - 1.05)
            _rect(slide, lx + 0.12, (py - 0.4 if above else py + 0.16),
                  0.66, 0.26, theme.white)
            _txt(slide, lx, py - 0.4 if above else py + 0.16,
                 0.9, 0.26, label, size=10.5, bold=True, color=theme.ink,
                 font=theme.body_font, align=PP_ALIGN.CENTER)
    for i, wave in enumerate(waves):
        px, _py = point(i, 0)
        wave_bases = []
        for s in series:
            b = (s.get("bases") or [s.get("base")] * len(waves))[i]
            if b:
                wave_bases.append(b)
        base_txt = ""
        if wave_bases:
            base_txt = ("\nN=" + str(wave_bases[0]) if len(set(wave_bases)) == 1
                        else "\nN=" + "/".join(str(b) for b in wave_bases))
        _txt(slide, px - 0.8, chart_bottom + 0.08, 1.6, 0.55,
             f"{wave}{base_txt}", size=10.5, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.CENTER, line_spacing=1.0)
    if insight:
        _takeaway(slide, theme, MARGIN, 6.16, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote,
              y=CONTENT_BOTTOM - 0.3 if not insight else 6.9)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------- funnel
def add_funnel_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                     question="", stages=None, base=None, insight="",
                     footnote="", project="", date="", page=None):
    """KPI funnel. stages: [{label/name, count, desc}] in funnel order;
    base defaults to the first stage count. % of base + conversion
    from the previous stage computed here from counts."""
    stages = stages or []
    if not (2 <= len(stages) <= 6):
        raise ValueError("funnel slide needs 2-6 stages")
    norm = []
    for s in stages:
        if isinstance(s, dict):
            norm.append((str(s.get("label", s.get("name", ""))),
                         s.get("count"), str(s.get("desc", ""))))
        else:
            norm.append((str(s[0]), s[1], str(s[2]) if len(s) > 2 else ""))
    if any(c is None for _l, c, _d in norm):
        raise ValueError("funnel: every stage needs a count")
    base = base if base is not None else norm[0][1]
    if base <= 0:
        raise ValueError("funnel: base must be positive")
    prev = None
    for label, count, _d in norm:
        _check_count(label, count, base, "funnel")
        if prev is not None and count > prev:
            raise ValueError(f"funnel: stage {label!r} count {count} "
                             f"exceeds previous stage {prev}")
        prev = count
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    palette = _panel_palette(theme)
    top = y + 0.3
    avail = (5.95 if insight else CONTENT_BOTTOM - 0.35) - top
    row_h = avail / len(norm)
    label_w = 2.05
    bar_area_w = 6.55
    centre = MARGIN + label_w + bar_area_w / 2
    for i, (label, count, desc) in enumerate(norm):
        ry = top + i * row_h
        frac = count / base
        bar_w = max(2.4, bar_area_w * frac)
        x = centre - bar_w / 2
        color = palette[i % len(palette)]
        _rect(slide, x, ry, bar_w, row_h - 0.34, color, rounded=True)
        _txt(slide, MARGIN, ry, label_w - 0.18, row_h - 0.34, label,
             size=13.5, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.RIGHT,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        _txt(slide, x + bar_w - 2.1, ry, 1.9, row_h - 0.34,
             f"{count}  ·  {_share(count, base)}", size=13, bold=True,
             color=_text_on(color, theme), font=theme.body_font,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        # right rail: conversion + description
        rx = MARGIN + label_w + bar_area_w + 0.35
        rw = SLIDE_W - MARGIN - rx
        if i == 0:
            rail = f"Base N={base}" + (" (*)" if base < SMALL_BASE else "")
        else:
            prev_count = norm[i - 1][1]
            conv = (f"{count} of {prev_count} (*)"
                    if prev_count < SMALL_BASE else
                    f"{_pct_text(100.0 * count / prev_count, prev_count)}"
                    " convert")
            rail = conv + (f"  ·  −{prev_count - count} lost"
                           if prev_count > count else "")
        _txt(slide, rx, ry + 0.02, rw, 0.32, rail, size=11.5, bold=True,
             color=theme.primary, font=theme.body_font)
        if desc:
            _txt(slide, rx, ry + 0.34, rw, row_h - 0.4, desc, size=10.5,
                 color=theme.muted, font=theme.body_font, line_spacing=1.05)
    if insight:
        _takeaway(slide, theme, MARGIN, 6.16, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote or
              f"% of base N={base}; conversion from previous stage. "
              "(*) = base under 10, count shown, no %.",
              y=6.9 if insight else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# ----------------------------------------------------------------- EVP gap
def add_evp_gap_slide(prs, theme=DEFAULT_THEME, section="EVP gap",
                      headline="", items=None, rows=None, scale=5.0,
                      base=None, footnote="", project="", date="",
                      page=None):
    """EVP promised vs felt. items: [{dimension, employee (mean),
    promise (mean or text), evidence/quote, n, total, source}].
    Gap = promise − employee, computed here when both are numeric.
    rows: legacy (pillar, promised, felt) table rows.
    """
    norm = []
    if rows:
        body = list(rows)
        head = " ".join(str(c).lower() for c in body[0]) if body else ""
        if any(k in head for k in ("pillar", "promised", "dimension")):
            body = body[1:]
        for r in body:
            cells = [str(c) for c in r]
            norm.append({"dimension": cells[0],
                         "promise_text": cells[1] if len(cells) > 1 else "",
                         "felt_text": cells[2] if len(cells) > 2 else ""})
    for it in items or []:
        norm.append(dict(it))
    if not (1 <= len(norm) <= 7):
        raise ValueError("EVP gap slide needs 1-7 dimensions")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    cols = [("EVP DIMENSION", 2.7), ("EMPLOYEE RATING", 2.6),
            ("EMPLOYER PROMISE", 2.6), ("GAP", 1.5),
            ("EVIDENCE", CONTENT_W - 9.4)]
    top = y + 0.22
    avail = CONTENT_BOTTOM - 0.55 - top
    row_h = avail / (len(norm) + 1)
    x = MARGIN
    for title, w in cols:
        _rect(slide, x, top, w, row_h, theme.primary)
        _txt(slide, x + 0.14, top, w - 0.26, row_h, title, size=10.5,
             bold=True, color=theme.white, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        x += w
    for i, it in enumerate(norm):
        ry = top + row_h * (i + 1)
        fill = theme.surface if i % 2 == 0 else theme.white
        x = MARGIN
        for _t, w in cols:
            _rect(slide, x, ry, w, row_h, fill, line=theme.border)
            x += w
        _txt(slide, MARGIN + 0.14, ry + 0.06, cols[0][1] - 0.26,
             row_h - 0.12, str(it.get("dimension", "")), size=12.5,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        emp, prom = it.get("employee"), it.get("promise")
        # employee rating bar / felt text
        ex = MARGIN + cols[0][1]
        if isinstance(emp, (int, float)):
            if not (0 <= emp <= scale):
                raise ValueError(f"EVP: employee rating {emp} outside "
                                 f"0-{scale:g}")
            bar_w = cols[1][1] - 1.15
            _rect(slide, ex + 0.14, ry + row_h / 2 - 0.11, bar_w, 0.22,
                  theme.border)
            _rect(slide, ex + 0.14, ry + row_h / 2 - 0.11,
                  bar_w * emp / scale, 0.22, theme.primary_mid)
            _txt(slide, ex + 0.22 + bar_w, ry, 0.85, row_h,
                 f"{emp:.2f}", size=12, bold=True, color=theme.ink,
                 font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
        else:
            _txt(slide, ex + 0.14, ry + 0.06, cols[1][1] - 0.26,
                 row_h - 0.12, str(it.get("felt_text", "")), size=11.5,
                 color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        # promise bar / text
        px = ex + cols[1][1]
        if isinstance(prom, (int, float)):
            if not (0 <= prom <= scale):
                raise ValueError(f"EVP: promise rating {prom} outside "
                                 f"0-{scale:g}")
            bar_w = cols[2][1] - 1.15
            _rect(slide, px + 0.14, ry + row_h / 2 - 0.11, bar_w, 0.22,
                  theme.border)
            _rect(slide, px + 0.14, ry + row_h / 2 - 0.11,
                  bar_w * prom / scale, 0.22, theme.accent)
            _txt(slide, px + 0.22 + bar_w, ry, 0.85, row_h,
                 f"{prom:.2f}", size=12, bold=True, color=theme.ink,
                 font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
        else:
            _txt(slide, px + 0.14, ry + 0.06, cols[2][1] - 0.26,
                 row_h - 0.12,
                 str(it.get("promise_text", prom or "")), size=11.5,
                 color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        # gap
        gx = px + cols[2][1]
        if isinstance(emp, (int, float)) and isinstance(prom, (int, float)):
            gap = prom - emp
            gap_text = f"{gap:+.2f}"
            gap_color = theme.warning if gap >= 0.5 else theme.primary_mid
        else:
            felt = str(it.get("felt_text", "")).lower()
            gap_text = ("GAP" if felt.startswith("gap") else
                        "MOSTLY" if "mostly" in felt else
                        "DELIVERED" if "delivered" in felt or
                        "felt" in felt else "—")
            gap_color = (theme.warning if gap_text == "GAP"
                         else theme.primary_mid)
        _txt(slide, gx + 0.08, ry, cols[3][1] - 0.16, row_h, gap_text,
             size=14, bold=True, color=gap_color, font=theme.heading_font,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # evidence
        vx = gx + cols[3][1]
        ev = str(it.get("evidence", it.get("quote", "")))
        meta = []
        if it.get("n") is not None and it.get("total") is not None:
            meta.append(f"n={it['n']} of {it['total']}")
        if it.get("source"):
            meta.append(str(it["source"]))
        ev_text = (f'"{ev}"' if ev else "") + \
            (("\n" + "  |  ".join(meta)) if meta else "")
        _txt(slide, vx + 0.14, ry + 0.06, cols[4][1] - 0.26, row_h - 0.12,
             ev_text or "—", size=10.5, italic=bool(ev), color=theme.ink,
             font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE,
             line_spacing=1.05)
    note = footnote or (f"Ratings are means on a {scale:g}-point scale"
                        + (f", base N={base}" if base else "")
                        + ". Gap = promise − employee; "
                          "quotes verbatim with source.")
    _footnote(slide, theme, note)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------------- matrix
def _matrix_item_text(item, where="matrix"):
    """Quadrant/cell item: str, or {text, n, base} with evidence count."""
    if isinstance(item, dict):
        text = str(item.get("text", ""))
        if item.get("n") is not None:
            if item.get("base") is None:
                raise ValueError(f"{where}: item {text!r} has n without base")
            _check_count(text, item["n"], item["base"], where)
            flag = " (*)" if item["base"] < SMALL_BASE else ""
            text += f"  (n={item['n']} of {item['base']}{flag})"
        return text
    return str(item)


def add_matrix_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                     x_label="", y_label="", quadrants=None, cells=None,
                     row_labels=None, col_labels=None, brands=None,
                     attributes=None, series=None, rows=None,
                     footnote="", project="", date="", page=None):
    """Framework / segment matrix.

    quadrants: 4 x {title, items, color?} in order top-left, top-right,
    bottom-left, bottom-right (2x2 with axis labels). Items are str or
    {text, n, base} (evidence count shown, small-base (*) rule) — a
    SWOT slide is this function with S/W/O/T quadrant titles + colours
    (deduped 2026-12-11: no separate SWOT design).
    cells: grid of {title, items} rows x cols with row/col labels.
    brands: legacy positioning content [(name, x, y)] — placed into
    quadrants by x/y >= 50; attributes/series go to the footnote
    with bases. Nothing is re-scored here.
    """
    if rows and not quadrants and not cells:
        head = [str(c) for c in rows[0]]
        col_labels = col_labels or head[1:]
        row_labels = row_labels or [str(r[0]) for r in rows[1:]]
        cells = [[{"title": str(c), "items": []} for c in r[1:]]
                 for r in rows[1:]]
    if brands and not quadrants and not cells:
        quad_items = [[], [], [], []]
        for name, bx, by in brands:
            idx = (0 if by >= 50 else 2) + (1 if bx >= 50 else 0)
            quad_items[idx].append(f"{name} ({bx:g}, {by:g})")
        titles = ["High / Low", "High / High", "Low / Low", "Low / High"]
        quadrants = [{"title": t, "items": items}
                     for t, items in zip(titles, quad_items)]
        if attributes and series and not footnote:
            bases = ", ".join(f"{n} N={b}" for n, b in series)
            attrs = "; ".join(
                f"{a}: " + "/".join(str(v) for v in vals)
                for a, vals in attributes)
            footnote = f"{attrs}. Bases: {bases}."
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    top = y + 0.35
    bottom = CONTENT_BOTTOM - (0.42 if footnote else 0.12)
    palette = _panel_palette(theme)
    if cells:
        n_rows, n_cols = len(cells), len(cells[0])
        if any(len(r) != n_cols for r in cells):
            raise ValueError("matrix: cells rows must have equal length")
        label_w = 1.9 if row_labels else 0.0
        head_h = 0.42 if col_labels else 0.0
        grid_x, grid_w = MARGIN + label_w, CONTENT_W - label_w
        cell_w = grid_w / n_cols
        cell_h = (bottom - top - head_h) / n_rows
        if col_labels:
            for j, lab in enumerate(col_labels):
                _txt(slide, grid_x + j * cell_w, top, cell_w, head_h,
                     str(lab), size=12, bold=True, color=theme.primary,
                     font=theme.body_font, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
        for i, row in enumerate(cells):
            ry = top + head_h + i * cell_h
            if row_labels:
                _txt(slide, MARGIN, ry, label_w - 0.15, cell_h,
                     str(row_labels[i]), size=12, bold=True,
                     color=theme.primary, font=theme.body_font,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
                     line_spacing=1.05)
            for j, cell in enumerate(row):
                x = grid_x + j * cell_w
                fill = _mix(theme.white, palette[(i + j) % len(palette)],
                            0.16)
                _rect(slide, x + 0.04, ry + 0.04, cell_w - 0.08,
                      cell_h - 0.08, fill, line=theme.border, rounded=True)
                title = cell.get("title", "") if isinstance(cell, dict) \
                    else str(cell)
                items = cell.get("items", []) if isinstance(cell, dict) \
                    else []
                _txt(slide, x + 0.2, ry + 0.14, cell_w - 0.4, 0.35,
                     str(title), size=13, bold=True, color=theme.primary,
                     font=theme.heading_font, line_spacing=1.0)
                _txt(slide, x + 0.2, ry + 0.52, cell_w - 0.4,
                     cell_h - 0.65,
                     "\n".join(f"• {_matrix_item_text(it)}"
                               for it in items), size=11,
                     color=theme.ink, font=theme.body_font,
                     line_spacing=1.12)
    else:
        quadrants = quadrants or []
        if len(quadrants) != 4:
            raise ValueError("matrix: needs 4 quadrants or a cells grid")
        axis_w = 0.55
        grid_x, grid_w = MARGIN + axis_w, CONTENT_W - axis_w
        cell_w, cell_h = grid_w / 2, (bottom - top - 0.4) / 2
        for i, quad in enumerate(quadrants):
            col, row = i % 2, i // 2
            x = grid_x + col * cell_w
            ry = top + row * cell_h
            fill = _mix(theme.white, palette[i % len(palette)], 0.18)
            _rect(slide, x + 0.04, ry + 0.04, cell_w - 0.08, cell_h - 0.08,
                  fill, line=theme.border, rounded=True)
            band = quad.get("color")
            if band:  # e.g. SWOT S/W/O/T header band
                _rect(slide, x + 0.04, ry + 0.04, cell_w - 0.08, 0.52,
                      band, rounded=True)
                _rect(slide, x + 0.04, ry + 0.34, cell_w - 0.08, 0.22,
                      band)  # square the join
            _txt(slide, x + 0.22, ry + 0.16, cell_w - 0.44, 0.38,
                 str(quad.get("title", "")), size=15, bold=True,
                 color=_text_on(band, theme) if band else theme.primary,
                 font=theme.heading_font)
            _txt(slide, x + 0.22, ry + (0.68 if band else 0.6),
                 cell_w - 0.44, cell_h - (0.83 if band else 0.75),
                 "\n".join(f"• {_matrix_item_text(it)}"
                           for it in quad.get("items", [])),
                 size=12, color=theme.ink, font=theme.body_font,
                 line_spacing=1.15)
        if y_label:
            _txt(slide, MARGIN, top - 0.34, 3.5, 0.3,
                 y_label, size=11, bold=True, color=theme.muted,
                 font=theme.body_font)
        if x_label:
            _txt(slide, grid_x, bottom - 0.38, grid_w, 0.32, x_label,
                 size=11, bold=True, color=theme.muted,
                 font=theme.body_font, align=PP_ALIGN.CENTER)
    _footnote(slide, theme, footnote)
    _footer(slide, theme, project, date)
    return slide


# ----------------------------------------------------------------- timeline
def add_timeline_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                       phases=None, stages=None, base=None, insight="",
                       footnote="", project="", date="", page=None):
    """Project/programme timeline. phases: [{label/title, date,
    desc, milestone}] (3-6). stages: legacy journey stages
    [{name, count, desc}] with base — counts shown as n of base."""
    items = []
    for p in phases or []:
        items.append({"label": str(p.get("label", p.get("title", ""))),
                      "date": str(p.get("date", p.get("when", ""))),
                      "desc": str(p.get("desc", "")),
                      "milestone": str(p.get("milestone", ""))})
    for s in stages or []:
        count = s.get("count")
        meta = ""
        if count is not None and base:
            _check_count(s.get("name", ""), count, base, "timeline")
            meta = f"{count} of {base} · {_share(count, base)}"
        items.append({"label": str(s.get("name", "")), "date": meta,
                      "desc": str(s.get("desc", "")), "milestone": ""})
    if not (3 <= len(items) <= 6):
        raise ValueError("timeline slide needs 3-6 phases")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    palette = _panel_palette(theme)
    axis_y = 4.18
    axis_x, axis_w = MARGIN + 0.4, CONTENT_W - 0.8
    _line(slide, axis_x, axis_y, axis_x + axis_w, axis_y, theme.primary,
          width=3.0)
    step = axis_w / (len(items) - 1)
    card_w = min(2.55, step + 0.55)
    for i, it in enumerate(items):
        cx = axis_x + i * step
        color = palette[i % len(palette)]
        above = i % 2 == 0
        _oval(slide, cx - 0.17, axis_y - 0.17, 0.34, color,
              line=theme.white)
        _txt(slide, cx - 0.17, axis_y - 0.14, 0.34, 0.3, str(i + 1),
             size=12, bold=True, color=_text_on(color, theme),
             font=theme.body_font, align=PP_ALIGN.CENTER)
        card_x = min(max(cx - card_w / 2, MARGIN),
                     SLIDE_W - MARGIN - card_w)
        card_h = 1.85
        card_y = axis_y - 0.45 - card_h if above else axis_y + 0.45
        _line(slide, cx, axis_y + (-0.2 if above else 0.2), cx,
              card_y + card_h if above else card_y, color, width=1.75)
        _rect(slide, card_x, card_y, card_w, card_h, theme.white,
              line=theme.border, rounded=True)
        _rect(slide, card_x, card_y, card_w, 0.09, color)
        _txt(slide, card_x + 0.16, card_y + 0.18, card_w - 0.32, 0.55,
             it["label"], size=13, bold=True, color=theme.primary,
             font=theme.heading_font, line_spacing=1.0)
        if it["date"]:
            _txt(slide, card_x + 0.16, card_y + 0.68, card_w - 0.32, 0.3,
                 it["date"], size=10.5, bold=True, color=theme.muted,
                 font=theme.body_font)
        _txt(slide, card_x + 0.16, card_y + 0.98, card_w - 0.32, 0.68,
             it["desc"] or it["milestone"], size=10.5, color=theme.ink,
             font=theme.body_font, line_spacing=1.08)
    if insight:
        _takeaway(slide, theme, MARGIN, 6.16, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote, y=6.9 if insight
              else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# ---------------------------------------------------------------------- JAR
def add_jar_slide(prs, theme=DEFAULT_THEME, section="", headline="",
                  question="", attributes=None, categories=None,
                  series=None, insight="", footnote="", project="",
                  date="", page=None):
    """Just-about-right scale: too little / JAR / too much stacked bars.

    attributes: [{label, too_little, jar, too_much, base}] as counts —
    % computed here, base N= per row, small base (*) count form.
    Legacy chart content (categories + 3 series of %) also accepted;
    % then shown as passed after a sum-to-100 check.
    """
    rows = []  # (label, [pct x3], base, [counts x3] or None)
    if attributes:
        for a in attributes:
            counts = [a.get("too_little", 0), a.get("jar", 0),
                      a.get("too_much", 0)]
            labels, _c, base, pcts = _panel_data(
                {"title": a.get("label", ""),
                 "data": [("too little", counts[0]), ("JAR", counts[1]),
                          ("too much", counts[2])],
                 "base": a.get("base")})
            rows.append((str(a.get("label", "")), pcts, base, counts))
    elif categories and series:
        if len(series) != 3:
            raise ValueError("JAR legacy content needs exactly 3 series "
                             "(too little / JAR / too much)")
        for ci, cat in enumerate(categories):
            pcts = [s["values"][ci] for s in series]
            if abs(sum(pcts) - 100) > 1.5:
                raise ValueError(f"JAR: {cat!r} % sum {sum(pcts):.1f} "
                                 "is not 100")
            bases = [s.get("base") for s in series]
            base = bases[0] if len(set(bases)) == 1 else None
            rows.append((str(cat), pcts, base, None))
    if not (1 <= len(rows) <= 8):
        raise ValueError("JAR slide needs 1-8 attributes")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    seg_labels = ["Too little", "Just about right", "Too much"]
    seg_colors = [theme.series[2], theme.primary_mid, theme.accent]
    lx = MARGIN
    for label, color in zip(seg_labels, seg_colors):
        _rect(slide, lx, y + 0.04, 0.3, 0.2, color)
        _txt(slide, lx + 0.38, y, 2.2, 0.3, label, size=11.5, bold=True,
             color=theme.ink, font=theme.body_font)
        lx += 2.75
    top = y + 0.55
    avail = (5.95 if insight else CONTENT_BOTTOM - 0.4) - top
    row_h = avail / len(rows)
    label_w, base_w = 2.9, 1.35
    bar_x = MARGIN + label_w
    bar_w = CONTENT_W - label_w - base_w
    for i, (label, pcts, base, counts) in enumerate(rows):
        ry = top + i * row_h
        bar_h = min(0.52, row_h - 0.22)
        by = ry + (row_h - bar_h) / 2
        _txt(slide, MARGIN, ry, label_w - 0.15, row_h, label, size=12.5,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        x = bar_x
        for j, pct in enumerate(pcts):
            w = bar_w * pct / 100
            if w > 0.02:
                _rect(slide, x, by, w, bar_h, seg_colors[j],
                      line=theme.white)
                if w > 0.75:
                    if counts is not None and base and base < SMALL_BASE:
                        text = f"{counts[j]} (*)"
                    else:
                        text = _pct_text(pct, base or 999)
                    _txt(slide, x, by, w, bar_h, text, size=11.5,
                         bold=True, color=_text_on(seg_colors[j], theme),
                         font=theme.body_font, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)
            x += w
        _txt(slide, bar_x + bar_w + 0.12, ry, base_w - 0.12, row_h,
             f"N={base}" + (" (*)" if base and base < SMALL_BASE else "")
             if base else "", size=11, bold=True, color=theme.muted,
             font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
    if insight:
        _takeaway(slide, theme, MARGIN, 6.16, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote or
              "% from counts per attribute; base N= per row; "
              "(*) = base under 10, counts shown, no %.",
              y=6.9 if insight else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------- proof sample

# ------------------------------------------------------------- blind test
def add_blind_test_slide(prs, theme=DEFAULT_THEME, section="Blind test",
                         headline="", question="", products=None,
                         base=None, metric="Overall liking (T2B)",
                         insight="", footnote="", project="", date="",
                         page=None):
    """Blind vs branded trio. products: [{name, blind_count,
    branded_count, base?, note?}] (2-4). % computed here from counts;
    winner = highest blind score, highlighted. Lift = branded-blind
    in points, computed here. Small base -> count + (*), no %."""
    products = products or []
    if not (2 <= len(products) <= 4):
        raise ValueError("blind test slide needs 2-4 products")
    norm = []
    for p in products:
        if not isinstance(p, dict):
            raise ValueError("blind test: each product must be a dict")
        name = str(p.get("name", p.get("label", "")))
        blind, branded = p.get("blind_count"), p.get("branded_count")
        pbase = p.get("base", base)
        if blind is None or branded is None or not pbase:
            raise ValueError(f"blind test: {name!r} needs blind_count, "
                             "branded_count and a base")
        _check_count(name, blind, pbase, "blind test")
        _check_count(name, branded, pbase, "blind test")
        norm.append({"name": name, "blind": blind, "branded": branded,
                     "base": pbase, "note": str(p.get("note", ""))})
    winner = max(range(len(norm)),
                 key=lambda i: norm[i]["blind"] / norm[i]["base"])
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    _txt(slide, MARGIN, y, CONTENT_W, 0.32,
         f"{metric}  ·  Blind (unbranded) vs Branded",
         size=12.5, bold=True, color=theme.primary,
         font=theme.body_font)
    top = y + 0.48
    card_h = (5.78 if insight else 6.62) - top
    gap = 0.35
    card_w = (CONTENT_W - gap * (len(norm) - 1)) / len(norm)
    for i, p in enumerate(norm):
        x = MARGIN + i * (card_w + gap)
        is_win = i == winner
        _rect(slide, x, top, card_w, card_h,
              theme.takeaway_bg if is_win else theme.surface,
              line=theme.accent if is_win else theme.border,
              rounded=True, line_w=2.5 if is_win else 1.0)
        _txt(slide, x + 0.25, top + 0.18, card_w - 0.5, 0.45, p["name"],
             size=17, bold=True, color=theme.primary,
             font=theme.heading_font, align=PP_ALIGN.CENTER)
        if is_win:
            _rect(slide, x + card_w / 2 - 0.85, top + 0.62, 1.7, 0.34,
                  theme.accent, rounded=True)
            _txt(slide, x + card_w / 2 - 0.85, top + 0.65, 1.7, 0.3,
                 "★ BLIND WINNER", size=10.5, bold=True,
                 color=theme.ink, font=theme.body_font,
                 align=PP_ALIGN.CENTER)
        by = top + 1.08
        for label, count, color in (
                ("Blind", p["blind"], theme.muted),
                ("Branded", p["branded"], theme.primary_mid)):
            _txt(slide, x + 0.25, by, 1.5, 0.3, label, size=12,
                 bold=True, color=theme.ink, font=theme.body_font)
            _txt(slide, x + card_w - 1.75, by, 1.5, 0.3,
                 _share(count, p["base"]), size=13, bold=True,
                 color=color, font=theme.body_font,
                 align=PP_ALIGN.RIGHT)
            track_w = card_w - 0.5
            _rect(slide, x + 0.25, by + 0.32, track_w, 0.34,
                  theme.border, rounded=True)
            _rect(slide, x + 0.25, by + 0.32,
                  max(0.12, track_w * count / p["base"]), 0.34,
                  color, rounded=True)
            by += 0.82
        lift = 100.0 * (p["branded"] - p["blind"]) / p["base"]
        lift_text = (f"Brand lift {lift:+.0f} pts"
                     if p["base"] >= SMALL_BASE else
                     f"Brand lift {p['branded'] - p['blind']:+d} of "
                     f"{p['base']} (*)")
        _txt(slide, x + 0.25, by + 0.02, card_w - 0.5, 0.35, lift_text,
             size=13, bold=True,
             color=theme.primary_mid if lift >= 0 else theme.warning,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        base_line = (f"Base N={p['base']}"
                     + (" (*)" if p["base"] < SMALL_BASE else "")
                     + (f"  ·  {p['note']}" if p["note"] else ""))
        _txt(slide, x + 0.15, by + 0.38, card_w - 0.3, 0.55,
             base_line, size=10.5, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             line_spacing=1.05)
    if insight:
        _takeaway(slide, theme, MARGIN, 5.95, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote or
              "Blind = tasted/seen without branding; branded = same "
              "product with branding. % from counts; (*) = base "
              "under 10, count shown, no %.",
              y=6.78 if insight else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# ---------------------------------------------------------------- closing
def add_closing_slide(prs, theme=DEFAULT_THEME, title="Thank you",
                      message="", next_steps=None, contact=None,
                      project="", date="", page=None, sample=False):
    """Closing / thank-you slide in theme design (cover language).
    next_steps: [str]; contact: [str] or {label: value}."""
    slide = _slide(prs, theme, bg=theme.primary)
    _rect(slide, 0, 0, SLIDE_W, 0.14, theme.accent)
    if sample:
        _rect(slide, SLIDE_W - 2.95, 0.42, 1.55, 0.36, theme.accent,
              rounded=True)
        _txt(slide, SLIDE_W - 2.95, 0.47, 1.55, 0.3, "SAMPLE",
             size=11, bold=True, color=theme.ink, font=theme.body_font,
             align=PP_ALIGN.CENTER)
    _txt(slide, MARGIN, 1.15, CONTENT_W, 1.0, title, size=46, bold=True,
         color=theme.accent_soft, font=theme.heading_font)
    _rect(slide, MARGIN, 2.28, 1.6, 0.06, theme.accent)
    y = 2.6
    if message:
        _txt(slide, MARGIN, y, 7.6, 1.1, message, size=16,
             color=theme.white, font=theme.body_font, line_spacing=1.15)
        y += 1.25
    steps = [str(s) for s in (next_steps or [])]
    if steps:
        if len(steps) > 5:
            raise ValueError("closing slide: at most 5 next steps")
        _txt(slide, MARGIN, y, 7.6, 0.35, "NEXT STEPS", size=12.5,
             bold=True, color=theme.accent_soft, font=theme.body_font)
        y += 0.45
        for i, step in enumerate(steps, 1):
            _oval(slide, MARGIN, y + 0.02, 0.34, theme.accent)
            _txt(slide, MARGIN, y + 0.05, 0.34, 0.3, str(i), size=12,
                 bold=True, color=theme.ink, font=theme.body_font,
                 align=PP_ALIGN.CENTER)
            _txt(slide, MARGIN + 0.55, y, 7.0, 0.55, step, size=14,
                 color=theme.white, font=theme.body_font,
                 line_spacing=1.05)
            y += 0.62
    lines = []
    if isinstance(contact, dict):
        lines = [f"{k}: {v}" for k, v in contact.items()]
    elif contact:
        lines = [str(c) for c in contact]
    if lines:
        cx, cw = 9.05, SLIDE_W - MARGIN - 9.05
        _rect(slide, cx, 2.6, cw, 0.5 + 0.42 * len(lines),
              theme.primary_mid, rounded=True)
        _txt(slide, cx + 0.28, 2.78, cw - 0.56, 0.35, "CONTACT",
             size=12, bold=True, color=theme.accent_soft,
             font=theme.body_font)
        _txt(slide, cx + 0.28, 3.2, cw - 0.56, 0.42 * len(lines),
             "\n".join(lines), size=12.5, color=theme.white,
             font=theme.body_font, line_spacing=1.25)
    from rf_report_design import _page_circle
    _page_circle(slide, page, theme)
    _footer(slide, theme, project, date, dark=True)
    return slide


# ----------------------------------------------------------- factor / path
def add_factor_path_slide(prs, theme=DEFAULT_THEME, section="Drivers",
                          headline="", question="", drivers=None,
                          outcome=None, r_squared=None, base=None,
                          coef_label="β", method="", insight="",
                          footnote="", project="", date="", page=None):
    """Factor / path diagram. drivers: [{label, coef, note?}] (2-6);
    outcome: str or {label, note}. Coefficients and R² are passed in
    from the Python model — never computed or invented here."""
    drivers = drivers or []
    if not (2 <= len(drivers) <= 6):
        raise ValueError("factor/path slide needs 2-6 drivers")
    norm = []
    for d in drivers:
        if not isinstance(d, dict) or d.get("coef") is None:
            raise ValueError("factor/path: every driver needs a coef "
                             "from the fitted model")
        coef = float(d["coef"])
        norm.append((str(d.get("label", d.get("name", ""))), coef,
                     str(d.get("note", ""))))
    if isinstance(outcome, dict):
        out_label = str(outcome.get("label", outcome.get("name", "")))
        out_note = str(outcome.get("note", ""))
    else:
        out_label, out_note = str(outcome or ""), ""
    if not out_label:
        raise ValueError("factor/path slide needs an outcome label")
    if r_squared is not None and not (0 <= float(r_squared) <= 1):
        raise ValueError("factor/path: r_squared must be 0-1")
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    top = y + 0.25
    bottom = 5.78 if insight else 6.55
    row_h = (bottom - top) / len(norm)
    box_h = min(0.92, row_h - 0.22)
    dx, dw = MARGIN, 3.55
    ox, ow = 9.35, SLIDE_W - MARGIN - 9.35
    oy = (top + bottom) / 2 - 0.75
    palette = _panel_palette(theme)
    for i, (label, coef, note) in enumerate(norm):
        by = top + i * row_h + (row_h - box_h) / 2
        color = palette[i % len(palette)]
        _rect(slide, dx, by, dw, box_h, theme.surface, line=color,
              rounded=True, line_w=1.75)
        _rect(slide, dx, by, 0.14, box_h, color)
        _txt(slide, dx + 0.32, by + 0.08, dw - 0.5, box_h - 0.16,
             label + (f"\n{note}" if note else ""), size=13.5,
             bold=True, color=theme.ink, font=theme.body_font,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        x1, y1 = dx + dw, by + box_h / 2
        x2, y2 = ox, oy + 0.75
        width = 1.0 + min(4.0, abs(coef) * 6.0)
        line_color = theme.primary_mid if coef >= 0 else theme.warning
        conn = _line(slide, x1, y1, x2 - 0.16, y2, line_color,
                     width=width)
        if coef < 0:
            try:
                from pptx.enum.line import MSO_LINE_DASH_STYLE
                conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            except Exception:
                pass
        tri = slide.shapes.add_shape(
            MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x2 - 0.2),
            Inches(y2 - 0.11), Inches(0.22), Inches(0.22))
        tri.rotation = 90
        tri.fill.solid()
        tri.fill.fore_color.rgb = _rgb(line_color)
        tri.line.fill.background()
        tri.shadow.inherit = False
        mx, my = (x1 + x2) / 2, (y1 + y2) / 2
        _rect(slide, mx - 0.62, my - 0.19, 1.24, 0.38, theme.white,
              line=line_color, rounded=True)
        _txt(slide, mx - 0.62, my - 0.14, 1.24, 0.3,
             f"{coef_label} = {coef:+.2f}", size=12, bold=True,
             color=line_color, font=theme.body_font,
             align=PP_ALIGN.CENTER)
    _rect(slide, ox, oy, ow, 1.5, theme.primary, rounded=True)
    _txt(slide, ox + 0.25, oy + 0.14, ow - 0.5, 1.25,
         out_label + (f"\n{out_note}" if out_note else ""),
         size=16, bold=True, color=theme.white,
         font=theme.heading_font, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
    stats = []
    if r_squared is not None:
        stats.append(f"R² = {float(r_squared):.2f}")
    if base is not None:
        stats.append(f"Base N={base}"
                     + (" (*)" if base < SMALL_BASE else ""))
    if stats:
        _txt(slide, ox, oy + 1.62, ow, 0.4, "  ·  ".join(stats),
             size=14, bold=True, color=theme.primary,
             font=theme.body_font, align=PP_ALIGN.CENTER)
    if insight:
        _takeaway(slide, theme, MARGIN, 5.95, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote or
              (method or "Coefficients from the fitted model; arrow "
               "width ∝ |coefficient|; red = negative."),
              y=6.78 if insight else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------------ before/after
def add_before_after_slide(prs, theme=DEFAULT_THEME, section="TVC",
                           headline="", question="", metrics=None,
                           before_label="Before", after_label="After",
                           insight="", footnote="", project="",
                           date="", page=None):
    """Pre/post bars per metric. metrics: [{label, before_count,
    after_count, before_base, after_base, marker?}] (2-6). % and
    change in points computed here from counts; significance marker
    (letter/star/ns) is passed in from the Python test — never
    decided here."""
    metrics = metrics or []
    if not (2 <= len(metrics) <= 6):
        raise ValueError("before/after slide needs 2-6 metrics")
    norm = []
    for m in metrics:
        if not isinstance(m, dict):
            raise ValueError("before/after: each metric must be a dict")
        label = str(m.get("label", m.get("name", "")))
        bc, ac = m.get("before_count"), m.get("after_count")
        bb, ab = m.get("before_base"), m.get("after_base")
        if None in (bc, ac, bb, ab) or not bb or not ab:
            raise ValueError(f"before/after: {label!r} needs counts "
                             "and bases for both waves")
        _check_count(label, bc, bb, "before/after")
        _check_count(label, ac, ab, "before/after")
        norm.append({"label": label, "bc": bc, "ac": ac, "bb": bb,
                     "ab": ab, "marker": str(m.get("marker", ""))})
    slide = _slide(prs, theme)
    y = _header(slide, theme, section, headline, page)
    if question:
        _txt(slide, MARGIN, y, CONTENT_W, 0.35, question, size=12,
             italic=True, color=theme.muted, font=theme.body_font)
        y += 0.42
    bbases = {m["bb"] for m in norm}
    abases = {m["ab"] for m in norm}
    legend = (f"■ {before_label}"
              + (f"  N={norm[0]['bb']}" if len(bbases) == 1 else "")
              + f"     ■ {after_label}"
              + (f"  N={norm[0]['ab']}" if len(abases) == 1 else ""))
    _txt(slide, MARGIN, y, CONTENT_W, 0.32, legend, size=12.5,
         bold=True, color=theme.primary, font=theme.body_font)
    top = y + 0.52
    bottom = 5.78 if insight else 6.55
    row_h = (bottom - top) / len(norm)
    label_w, bar_x, bar_w = 2.75, MARGIN + 2.9, 6.1
    change_x = bar_x + bar_w + 0.35
    for i, m in enumerate(norm):
        ry = top + i * row_h
        _txt(slide, MARGIN, ry, label_w, row_h - 0.15, m["label"],
             size=13.5, bold=True, color=theme.ink,
             font=theme.body_font, align=PP_ALIGN.RIGHT,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        bar_h = min(0.3, (row_h - 0.3) / 2)
        for j, (count, base, color) in enumerate((
                (m["bc"], m["bb"], theme.muted),
                (m["ac"], m["ab"], theme.primary_mid))):
            by = ry + 0.08 + j * (bar_h + 0.1)
            _rect(slide, bar_x, by, bar_w, bar_h, theme.border,
                  rounded=True)
            _rect(slide, bar_x, by,
                  max(0.1, bar_w * count / base), bar_h, color,
                  rounded=True)
            _txt(slide, bar_x + bar_w + 0.12, by - 0.03, 1.15,
                 bar_h + 0.06, _share(count, base), size=12,
                 bold=True, color=color, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
        small = m["bb"] < SMALL_BASE or m["ab"] < SMALL_BASE
        change = 100.0 * (m["ac"] / m["ab"] - m["bc"] / m["bb"])
        change_text = ("(*) small base" if small else
                       f"{change:+.0f} pts"
                       + (f"  {m['marker']}" if m["marker"] else ""))
        _txt(slide, change_x + 1.05, ry, SLIDE_W - MARGIN
             - change_x - 1.05, row_h - 0.15, change_text, size=14,
             bold=True,
             color=(theme.muted if small else
                    theme.primary_mid if change >= 0 else theme.warning),
             font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
        if len(bbases) > 1 or len(abases) > 1:
            _txt(slide, MARGIN, ry + row_h - 0.32, label_w, 0.28,
                 f"N={m['bb']} → {m['ab']}", size=10,
                 color=theme.muted, font=theme.body_font,
                 align=PP_ALIGN.RIGHT)
    if insight:
        _takeaway(slide, theme, MARGIN, 5.95, CONTENT_W, insight, h=0.68)
    _footnote(slide, theme, footnote or
              "Change in percentage points, computed from counts. "
              "Significance markers from the Python test (95%); "
              "(*) = a wave base under 10, count shown, no %.",
              y=6.78 if insight else CONTENT_BOTTOM - 0.3)
    _footer(slide, theme, project, date)
    return slide


# --------------------------------------------------------------- archetype
DEFAULT_ARCHETYPES = (
    "Innocent", "Sage", "Explorer", "Outlaw", "Magician", "Hero",
    "Lover", "Jester", "Everyman", "Caregiver", "Ruler", "Creator")


def add_archetype_slide(prs, theme=DEFAULT_THEME, section="Archetypes",
                        headline="", brand="", archetypes=None,
                        highlight=None, quote="", quote_n=None,
                        quote_base=None, quote_source="", insight="",
                        footnote="", project="", date="", page=None):
    """Archetype wheel. archetypes: [str] or [{name, score?,
    highlighted?}] (4-12; default the 12 classic archetypes).
    highlight: [names] for the brand's archetypes. Evidence quote
    verbatim + n/base + source on the right rail."""
    import math
    raw = archetypes if archetypes is not None else list(
        DEFAULT_ARCHETYPES)
    if not (4 <= len(raw) <= 12):
        raise ValueError("archetype slide needs 4-12 archetypes")
    hl = {str(h).lower() for h in (highlight or [])}
    norm = []
    for a in raw:
        if isinstance(a, dict):
            name = str(a.get("name", a.get("label", "")))
            norm.append({"name": name, "score": a.get("score"),
                         "hl": bool(a.get("highlighted"))
                         or name.lower() in hl})
        else:
            norm.append({"name": str(a), "score": None,
                         "hl": str(a).lower() in hl})
    if quote and not quote_source:
        raise ValueError("archetype: evidence quote needs a source")
    slide = _slide(prs, theme)
    _header(slide, theme, section, headline, page)
    cx, cy, radius = 3.75, 4.32, 1.92
    ring = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - radius), Inches(cy - radius),
        Inches(radius * 2), Inches(radius * 2))
    ring.fill.background()
    ring.line.color.rgb = _rgb(theme.border)
    ring.line.width = Pt(1.5)
    ring.shadow.inherit = False
    centre = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - 0.85), Inches(cy - 0.85),
        Inches(1.7), Inches(1.7))
    centre.fill.solid()
    centre.fill.fore_color.rgb = _rgb(theme.primary)
    centre.line.color.rgb = _rgb(theme.accent)
    centre.line.width = Pt(2.0)
    centre.shadow.inherit = False
    _txt(slide, cx - 0.8, cy - 0.55, 1.6, 1.1, brand or "Brand",
         size=15, bold=True, color=theme.white,
         font=theme.heading_font, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
    for i, a in enumerate(norm):
        ang = -math.pi / 2 + 2 * math.pi * i / len(norm)
        nx, ny = cx + radius * math.cos(ang), cy + radius * math.sin(ang)
        nw, nh = 1.42, 0.66
        node = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(nx - nw / 2), Inches(ny - nh / 2),
            Inches(nw), Inches(nh))
        node.fill.solid()
        node.fill.fore_color.rgb = _rgb(
            theme.accent if a["hl"] else theme.surface)
        node.line.color.rgb = _rgb(
            theme.primary if a["hl"] else theme.border)
        node.line.width = Pt(2.0 if a["hl"] else 1.0)
        node.shadow.inherit = False
        label = a["name"] + (f"\n{a['score']}" if a["score"] is not None
                             else "")
        _txt(slide, nx - nw / 2, ny - nh / 2 + 0.04, nw, nh - 0.08,
             label, size=10.5, bold=a["hl"],
             color=theme.ink if a["hl"] else theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=0.95)
    rx, rw = 7.55, SLIDE_W - MARGIN - 7.55
    ry = 1.85
    chosen = [a["name"] for a in norm if a["hl"]]
    if highlight:
        order = {str(h).lower(): i for i, h in enumerate(highlight)}
        chosen.sort(key=lambda n: order.get(n.lower(), 99))
    _txt(slide, rx, ry, rw, 0.35, "BRAND ARCHETYPE"
         + ("S" if len(chosen) != 1 else ""), size=12, bold=True,
         color=theme.primary_mid, font=theme.body_font)
    ry += 0.42
    _txt(slide, rx, ry, rw, 0.9,
         " + ".join(chosen) if chosen else "— not measured —",
         size=20, bold=True, color=theme.primary,
         font=theme.heading_font, line_spacing=1.05)
    ry += 1.0
    if quote:
        _rect(slide, rx, ry, rw, 1.85, theme.takeaway_bg, rounded=True)
        _rect(slide, rx, ry, 0.09, 1.85, theme.accent)
        _txt(slide, rx + 0.3, ry + 0.16, rw - 0.55, 1.15,
             f"“{quote}”", size=13, italic=True, color=theme.ink,
             font=theme.body_font, line_spacing=1.12)
        attrib = quote_source
        if quote_n is not None and quote_base is not None:
            attrib = (f"n={quote_n} of {quote_base}"
                      + (" (*)" if quote_base < SMALL_BASE else "")
                      + f"  |  {quote_source}")
        _txt(slide, rx + 0.3, ry + 1.42, rw - 0.55, 0.35, attrib,
             size=10.5, color=theme.muted, font=theme.body_font)
        ry += 2.05
    if insight:
        _takeaway(slide, theme, rx, ry, rw, insight, h=1.05)
    _footnote(slide, theme, footnote or
              "Highlighted = measured brand archetype(s); quote "
              "verbatim with source. (*) = base under 10.")
    _footer(slide, theme, project, date)
    return slide


def build_last_designs_sample(output_path, theme=DEFAULT_THEME):
    """One SAMPLE slide per last-gap function (owner review)."""
    prs = create_presentation()
    meta = {"project": "Last designs — SAMPLE", "date": "December 2026"}
    add_blind_test_slide(
        prs, theme, section="Blind product test",
        headline="Product B wins blind; branding lifts A most (SAMPLE)",
        question="Q: Overall liking, top-2-box (SAMPLE)",
        products=[
            {"name": "Product A", "blind_count": 96,
             "branded_count": 126, "base": 150,
             "note": "Brand adds the most"},
            {"name": "Product B", "blind_count": 117,
             "branded_count": 123, "base": 150,
             "note": "Wins on product alone"},
            {"name": "Product C", "blind_count": 84,
             "branded_count": 93, "base": 150,
             "note": "Weakest blind and branded"}],
        insight="Fix A's product before spending on brand; B can "
                "lead with taste. (SAMPLE)", page=1, **meta)
    add_closing_slide(
        prs, theme, title="Thank you",
        message="Questions and discussion welcome — the full data "
                "tables are in the appendix. (SAMPLE)",
        next_steps=["Agree the priority actions this week",
                    "Confirm owners and timing for quick wins",
                    "Book the follow-up readout"],
        contact={"ResearchFlow": "research@example.com",
                 "Prepared by": "Soe Moe (SAMPLE)"},
        sample=True, page=2, **meta)
    add_factor_path_slide(
        prs, theme, section="Path analysis",
        headline="Service quality drives loyalty most (SAMPLE)",
        question="Standardised path coefficients (SAMPLE model)",
        drivers=[
            {"label": "Service quality", "coef": 0.46,
             "note": "Strongest driver"},
            {"label": "Value for money", "coef": 0.31},
            {"label": "Product range", "coef": 0.18},
            {"label": "Waiting time", "coef": -0.22,
             "note": "Longer wait, lower loyalty"}],
        outcome={"label": "Loyalty", "note": "Recommend + repeat"},
        r_squared=0.58, base=600,
        insight="Invest in service first; waiting time is the "
                "drag to remove. (SAMPLE)", page=3, **meta)
    add_before_after_slide(
        prs, theme, section="TVC effectiveness",
        headline="Awareness and consideration both lift (SAMPLE)",
        question="Q: Which brands do you know / would consider? "
                 "(SAMPLE)",
        metrics=[
            {"label": "Brand awareness", "before_count": 168,
             "after_count": 228, "before_base": 400,
             "after_base": 400, "marker": "a"},
            {"label": "Consideration", "before_count": 112,
             "after_count": 156, "before_base": 400,
             "after_base": 400, "marker": "a"},
            {"label": "Preference", "before_count": 72,
             "after_count": 88, "before_base": 400,
             "after_base": 400, "marker": "ns"},
            {"label": "Ad recall", "before_count": 40,
             "after_count": 132, "before_base": 400,
             "after_base": 400, "marker": "a"}],
        before_label="Before TVC", after_label="After TVC",
        insight="Awareness +15 pts (a = significant at 95%); "
                "preference not yet significant. (SAMPLE)",
        page=4, **meta)
    add_archetype_slide(
        prs, theme, section="Archetype framework",
        headline="Brand A reads as Caregiver + Everyman (SAMPLE)",
        brand="Brand A\n(SAMPLE)",
        highlight=["Caregiver", "Everyman"],
        quote="They look after people like us — it feels like "
              "family, not a big company. (SAMPLE)",
        quote_n=24, quote_base=32,
        quote_source="FGD 2, brand personification (SAMPLE)",
        insight="Warmth is the equity; protect it in every "
                "execution. (SAMPLE)", page=5, **meta)
    return save_report(prs, output_path)


def build_more_designs_sample(output_path, theme=DEFAULT_THEME):
    """One SAMPLE slide per new function (owner review)."""
    prs = create_presentation()
    meta = {"project": "More designs — SAMPLE", "date": "December 2026"}
    add_agenda_slide(
        prs, theme, headline="What we will cover (SAMPLE)",
        subtitle="Sample agenda — section order follows the brief",
        items=[{"title": "Overview & objective",
                "detail": "Why this study, who we heard"},
               {"title": "Findings summary",
                "detail": "Headline conclusions first"},
               {"title": "Persona cards",
                "detail": "One slide per persona, with evidence"},
               {"title": "EVP gap",
                "detail": "Promised vs felt, dimension by dimension"},
               {"title": "Framework matrix",
                "detail": "Where each persona sits"},
               {"title": "Recommendations",
                "detail": "Quick wins first, owners and timing"}],
        page=1, **meta)
    add_recommendations_slide(
        prs, theme, headline="Recommendations — quick wins first (SAMPLE)",
        items=[
            {"finding": "18 of 32 cannot see the growth path",
             "implication": "Climbers leave to grow elsewhere",
             "recommendation": "Publish one-page growth path per dept",
             "priority": "P1", "owner": "HR", "timeline": "Month 1"},
            {"finding": "Fair roster mentioned by 15 of 32",
             "implication": "Swap rules decide daily trust",
             "recommendation": "Post swap rules unchanged, brief leads",
             "priority": "P1", "owner": "Operations",
             "timeline": "Month 1"},
            {"finding": "Training by chance — 10 of 32",
             "implication": "Access feels unfair, motivation drops",
             "recommendation": "Open training calendar with fair slots",
             "priority": "P2", "owner": "HR", "timeline": "Month 2"},
            {"finding": "Pay review silence — 8 of 32",
             "implication": "Rumours fill the gap before reviews",
             "recommendation": "Announce pay review dates in advance",
             "priority": "P2", "owner": "Management",
             "timeline": "Month 2"}],
        footnote="Findings from coded quotes, mapped base N=32. SAMPLE.",
        page=2, **meta)
    add_photo_slide(
        prs, theme, section="Shop-along diary",
        headline="The shelf decides in the first three seconds (SAMPLE)",
        question="Q: Show us how you chose. (SAMPLE)",
        caption="SAMPLE caption — shopper at the cooking-oil shelf, "
                "morning mission. Replace placeholder with fieldwork photo.",
        quote="I look for the pack I know first — if it is not at eye "
              "level, I take the one beside it.",
        n=14, total=24, source="Shop-along diaries (SAMPLE)",
        findings=["Eye-level facings win the first reach — 14 of 24",
                  "Price strip checked second, pack size third",
                  "Out-of-stock at eye level switches brand, not store"],
        page=3, **meta)
    add_heatmap_slide(
        prs, theme, section="Concept evaluation",
        headline="Concept B leads on taste and value (SAMPLE)",
        question="Q: Rate each concept. Mean score, 5-point scale. (SAMPLE)",
        dimensions=["Taste appeal", "Value for money", "Pack standout",
                    "Buy intention", "Uniqueness"],
        columns=["Concept A", "Concept B", "Concept C"],
        values=[[3.82, 4.41, 3.55], [3.64, 4.18, 3.92],
                [4.05, 3.88, 4.32], [3.71, 4.26, 3.48],
                [3.20, 3.95, 4.10]],
        bases=[150, 150, 150], page=4, **meta)
    add_trend_slide(
        prs, theme, section="Brand tracker",
        headline="Awareness is recovering, led by Segment A (SAMPLE)",
        question="Q: Which brands have you heard of? % aware. (SAMPLE)",
        waves=["Wave 1", "Wave 2", "Wave 3", "Wave 4"],
        series=[{"name": "Total", "base": 300,
                 "values": [62, 58, 64, 71]},
                {"name": "Segment A", "base": 150,
                 "values": [68, 66, 73, 79]},
                {"name": "Segment B", "base": 150,
                 "values": [56, 50, 55, 63]}],
        insight="Recovery is real in both segments; A is pulling away. "
                "(SAMPLE)", page=5, **meta)
    add_funnel_slide(
        prs, theme, section="KPI funnel",
        headline="Trial is the leak, not awareness (SAMPLE)",
        question="Q: Funnel from awareness to regular use. (SAMPLE)",
        stages=[{"label": "Aware of brand", "count": 285,
                 "desc": "Heard of the brand"},
                {"label": "Considered", "count": 210,
                 "desc": "Would consider buying"},
                {"label": "Tried", "count": 132,
                 "desc": "Bought at least once"},
                {"label": "Repeat", "count": 88,
                 "desc": "Bought again in 3 months"},
                {"label": "Regular user", "count": 57,
                 "desc": "Uses weekly or more"}],
        base=300,
        insight="Only 63% of considerers have tried — sampling and "
                "first-pack price are the levers. (SAMPLE)",
        page=6, **meta)
    add_evp_gap_slide(
        prs, theme, headline="EVP gap — promised vs felt (SAMPLE)",
        items=[
            {"dimension": "Stability", "employee": 4.42, "promise": 4.50,
             "evidence": "Steady work and a fair roster — that is why "
                         "I stay.", "n": 24, "total": 32,
             "source": "FGD 1–5 (SAMPLE)"},
            {"dimension": "Growth", "employee": 3.05, "promise": 4.60,
             "evidence": "I do not know what I need to become a "
                         "supervisor.", "n": 18, "total": 32,
             "source": "FGD 1–5 (SAMPLE)"},
            {"dimension": "Fairness", "employee": 3.88, "promise": 4.40,
             "evidence": "Swap rules are clear, so no arguments.",
             "n": 15, "total": 32, "source": "FGD 1–2 (SAMPLE)"},
            {"dimension": "Belonging", "employee": 4.15, "promise": 4.30,
             "evidence": "My team is the reason hard weeks feel "
                         "possible.", "n": 11, "total": 32,
             "source": "FGD 3–5 (SAMPLE)"}],
        base=32, page=7, **meta)
    add_matrix_slide(
        prs, theme, section="Framework matrix",
        headline="Stability vs growth — where each persona sits (SAMPLE)",
        x_label="Growth drive →", y_label="Stability need ↑",
        quadrants=[
            {"title": "Protect & reassure",
             "items": ["Steady Builders (11 of 32)",
                       "Keep roster fairness visible"]},
            {"title": "Grow & retain",
             "items": ["Team Carers (7 of 32)",
                       "Mentor roles + visible next step"]},
            {"title": "Watch",
             "items": ["Practical Earners (8 of 32)",
                       "Overtime certainty decides"]},
            {"title": "Promote or lose",
             "items": ["Quiet Climbers (6 of 32)",
                       "Publish the path or they leave"]}],
        footnote="Persona counts sum to mapped base N=32. SAMPLE.",
        page=8, **meta)
    add_timeline_slide(
        prs, theme, section="Programme timeline",
        headline="Twelve weeks from brief to board readout (SAMPLE)",
        phases=[
            {"label": "Brief & design", "date": "Weeks 1–2",
             "desc": "Screener first, then discussion guide"},
            {"label": "Recruitment", "date": "Weeks 2–3",
             "desc": "Quota by department and tenure"},
            {"label": "Fieldwork", "date": "Weeks 4–7",
             "desc": "5 focus groups, transcripts per chunk"},
            {"label": "Coding & audit", "date": "Weeks 8–10",
             "desc": "Speaker mapping, Python counts, audit gate"},
            {"label": "Report & readout", "date": "Weeks 11–12",
             "desc": "Persona deck, EVP gap, quick wins"}],
        page=9, **meta)
    add_jar_slide(
        prs, theme, section="Sensory battery (CLT)",
        headline="Sweetness is right; salt is the fix (SAMPLE)",
        question="Q: How is the level of each attribute? (SAMPLE)",
        attributes=[
            {"label": "Sweetness", "too_little": 18, "jar": 118,
             "too_much": 14, "base": 150},
            {"label": "Saltiness", "too_little": 52, "jar": 84,
             "too_much": 14, "base": 150},
            {"label": "Spiciness", "too_little": 24, "jar": 96,
             "too_much": 30, "base": 150},
            {"label": "Thickness", "too_little": 36, "jar": 102,
             "too_much": 12, "base": 150},
            {"label": "Aroma", "too_little": 21, "jar": 111,
             "too_much": 18, "base": 150}],
        insight="Salt: 35% say too little — lift salt before launch. "
                "(SAMPLE)", page=10, **meta)
    return save_report(prs, output_path)


if __name__ == "__main__":
    here = Path(__file__).resolve().parent
    out = build_more_designs_sample(here / "more-designs-sample.pptx")
    print(out)
