"""
rf_buyer_persona.py — buyer-persona slide design (2026-12-11).

Built from the owner's sample image ("Buyer persona": dark top band with
accent corner shape, big title, circular photo left, profile fields with
vertical divider lines, description block right, trait bars, donut split
with legend entries + short descriptions), redrawn in our theme system:
colours/fonts come from ReportTheme parameters, straight conventions,
footer + circle page number. No sample content, names or numbers copied.

Evidence rules (same as rf_report_design):
  * donut % computed here from counts (largest-remainder, sums to 100.0),
    base N= always shown; base < 10 -> "(*)" flag, counts, no %
  * trait % are caller-counted values, validated to 0-100; pass
    trait_base to apply the small-base (*) rule to trait labels too
  * numbers are formatted here, never invented here

Dependency: python-pptx. All elements are editable native shapes/text.
"""

from pathlib import Path

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from rf_report_design import (
    CONTENT_W,
    DEFAULT_THEME,
    MARGIN,
    SMALL_BASE,
    SLIDE_H,
    SLIDE_W,
    ReportTheme,  # noqa: F401  (re-exported for callers)
    _footer,
    _line,
    _page_circle,
    _panel_data,
    _panel_palette,
    _pct_text,
    _pill,
    _rect,
    _rgb,
    _slide,
    _txt,
    create_presentation,
    save_report,
)

__all__ = ["add_buyer_persona_slide", "add_target_persona_slide",
           "build_sample_deck"]


# ------------------------------------------------------------------ photo
def _initials(name):
    parts = [p for p in str(name).replace("-", " ").split() if p]
    if not parts:
        return "?"
    if len(parts) == 1:
        return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def _circle_photo(slide, theme, x, y, d, photo_path, initials):
    """Circular photo if a real picture is given, else initials disc."""
    if photo_path and Path(photo_path).exists():
        pic = slide.shapes.add_picture(str(photo_path), Inches(x),
                                       Inches(y), Inches(d), Inches(d))
        # centre-crop to square so the circle crop does not stretch
        iw, ih = pic.image.size
        if iw and ih and iw != ih:
            if iw > ih:
                crop = (1 - ih / iw) / 2
                pic.crop_left = pic.crop_right = crop
            else:
                crop = (1 - iw / ih) / 2
                pic.crop_top = pic.crop_bottom = crop
        # crop the picture itself to an ellipse (DrawingML preset geometry)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        sp_pr = pic._element.spPr
        for tag in ("a:prstGeom", "a:custGeom"):
            for el in sp_pr.findall(tag, ns):
                sp_pr.remove(el)
        geom = etree.SubElement(
            sp_pr, "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                   "prstGeom")
        geom.set("prst", "ellipse")
        etree.SubElement(
            geom, "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                  "avLst")
        pic.line.color.rgb = _rgb(theme.border)
        pic.line.width = Pt(1.5)
        pic.shadow.inherit = False
        return pic
    disc = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y),
                                  Inches(d), Inches(d))
    disc.fill.solid()
    disc.fill.fore_color.rgb = _rgb(theme.primary_mid)
    disc.line.color.rgb = _rgb(theme.accent)
    disc.line.width = Pt(2.25)
    disc.shadow.inherit = False
    _txt(slide, x, y + d / 2 - 0.42, d, 0.85, initials, size=40, bold=True,
         color=theme.white, font=theme.heading_font,
         align=PP_ALIGN.CENTER)
    return disc


# ------------------------------------------------------------------ donut
def _donut_ring(slide, theme, cx, cy, d, counts, base):
    """Donut ring only (legend drawn by caller); returns palette used."""
    palette = _panel_palette(theme)
    start = 270.0  # 12 o'clock, clockwise
    for i, count in enumerate(counts):
        if count == 0:
            continue
        sweep = 360.0 * count / base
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
            arc.adjustments[2] = 0.30             # ring thickness ratio
            arc.fill.solid()
            arc.fill.fore_color.rgb = _rgb(palette[i % len(palette)])
            arc.line.color.rgb = _rgb(theme.white)
            arc.line.width = Pt(1.5)
            arc.shadow.inherit = False
            angle += chunk
            remaining -= chunk
        start += sweep
    return palette


def _split_rows(split):
    """Normalise split input to [(label, count, description), ...]."""
    rows = []
    for item in split or []:
        if isinstance(item, dict):
            rows.append((str(item.get("label", "")), item.get("count", 0),
                         str(item.get("description", ""))))
        else:
            label, count = item[0], item[1]
            desc = item[2] if len(item) > 2 else ""
            rows.append((str(label), count, str(desc)))
    return rows


# ------------------------------------------------------------------ slide
def add_buyer_persona_slide(prs, theme=DEFAULT_THEME, section="",
                            title="Buyer persona", persona_name="",
                            initials=None, photo_path=None, profile=None,
                            description_title="", description="",
                            traits=None, trait_base=None,
                            split_title="", split=None, split_base=None,
                            project="", date="", page=None, sample=False):
    """Buyer-persona slide in the owner's sample layout, theme colours.

    profile: [(label, value), ...] up to 5 rows (Name/Age/Occupation/...).
    traits:  [(label, percent), ...] up to 5; percent caller-counted,
             0-100. trait_base applies the small-base (*) rule.
    split:   [(label, count, description), ...] or dicts; donut % are
             computed here from counts and sum to 100; base N= shown;
             split_base, if given, must equal the sum of counts.
    photo_path: optional real picture, circle-cropped; otherwise an
             initials disc is drawn (initials from persona_name/profile).
    """
    profile = list(profile or [])[:5]
    traits = list(traits or [])[:5]
    for label, pct in traits:
        if not 0 <= pct <= 100:
            raise ValueError(f"trait {label!r}: percent {pct} outside 0-100")
    split_rows = _split_rows(split)

    slide = _slide(prs, theme)

    # top band + accent corner shape (sample language, theme colours)
    _rect(slide, 0, 0, SLIDE_W, 0.62, theme.primary)
    _rect(slide, 0, 0.62, SLIDE_W, 0.045, theme.accent)
    for (cx, cy, d, color) in ((11.55, -1.55, 2.6, theme.accent_soft),
                               (12.15, -1.75, 2.6, theme.accent)):
        blob = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx),
                                      Inches(cy), Inches(d), Inches(d))
        blob.fill.solid()
        blob.fill.fore_color.rgb = _rgb(color)
        blob.line.fill.background()
        blob.shadow.inherit = False
    if section:
        _txt(slide, MARGIN, 0.17, 8.5, 0.3, section.upper(), size=12,
             bold=True, color=theme.accent_soft, font=theme.body_font)
    _page_circle(slide, page, theme)

    # title
    _txt(slide, MARGIN, 0.82, CONTENT_W - 1.2, 0.75, title, size=36,
         bold=True, color=theme.primary, font=theme.heading_font,
         line_spacing=1.0)
    if sample:
        _pill(slide, SLIDE_W - MARGIN - 1.7, 0.95, "SAMPLE DATA", theme,
              w=1.7)

    # ---- top row: photo | profile fields | description
    top_y, top_h = 1.78, 2.62
    name_for_initials = persona_name or next(
        (v for k, v in profile if str(k).strip().lower() == "name"), "")
    _circle_photo(slide, theme, 0.78, top_y + 0.06, 2.5, photo_path,
                  initials or _initials(name_for_initials))

    prof_x = 3.95
    _line(slide, prof_x, top_y + 0.18, prof_x, top_y + top_h - 0.18,
          theme.primary, width=1.75)
    if profile:
        row_h = min(0.62, (top_h - 0.3) / len(profile))
        ry = top_y + (top_h - row_h * len(profile)) / 2
        for label, value in profile:
            _txt(slide, prof_x + 0.24, ry, 1.62, row_h, str(label),
                 size=15, bold=True, color=theme.ink,
                 font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
            _txt(slide, prof_x + 1.98, ry, 1.95, row_h, str(value),
                 size=14, color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
            ry += row_h

    desc_x = 8.28
    _line(slide, desc_x, top_y + 0.18, desc_x, top_y + top_h - 0.18,
          theme.primary, width=1.75)
    if description_title:
        _txt(slide, desc_x + 0.24, top_y + 0.16, SLIDE_W - MARGIN
             - desc_x - 0.24, 0.42, description_title, size=19, bold=True,
             color=theme.primary, font=theme.heading_font)
    if description:
        _txt(slide, desc_x + 0.24, top_y + 0.68,
             SLIDE_W - MARGIN - desc_x - 0.24, top_h - 0.8, description,
             size=13, color=theme.ink, font=theme.body_font,
             line_spacing=1.18)

    # ---- bottom row: trait bars | donut split + legend
    bot_y = 4.78
    if traits:
        label_w, bar_x, bar_w = 1.72, MARGIN + 1.82, 2.62
        row_h = min(0.5, 2.1 / len(traits))
        ry = bot_y + 0.12
        for label, pct in traits:
            _txt(slide, MARGIN, ry, label_w, 0.34, str(label), size=13.5,
                 bold=True, color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
            _rect(slide, bar_x, ry + 0.035, bar_w, 0.27, theme.surface)
            if pct > 0:
                _rect(slide, bar_x, ry + 0.035, bar_w * pct / 100.0, 0.27,
                      theme.series[2])
            pct_label = (_pct_text(pct, trait_base)
                         if trait_base is not None
                         else f"{pct:.0f}%" if abs(pct - round(pct)) < 0.05
                         else f"{pct:.1f}%")
            _txt(slide, bar_x + bar_w + 0.14, ry, 0.85, 0.34, pct_label,
                 size=13, bold=True, color=theme.ink,
                 font=theme.body_font, anchor=MSO_ANCHOR.MIDDLE)
            ry += row_h
        if trait_base is not None:
            _txt(slide, MARGIN, ry + 0.02, label_w + bar_w, 0.24,
                 f"Traits base N={trait_base}"
                 + (" (*)" if trait_base < SMALL_BASE else ""),
                 size=9.5, bold=True, color=theme.muted,
                 font=theme.body_font)

    if split_rows:
        labels, counts, base, pcts = _panel_data({
            "title": split_title or "split",
            "data": [(label, count) for label, count, _ in split_rows],
            "base": split_base,
        })
        if split_title:
            _txt(slide, 6.55, bot_y - 0.06, 3.2, 0.3, split_title,
                 size=12, bold=True, color=theme.primary,
                 font=theme.body_font)
        d = 1.82
        donut_x, donut_y = 6.62, bot_y + 0.28
        palette = _donut_ring(slide, theme, donut_x, donut_y, d,
                              counts, base)
        _txt(slide, donut_x, donut_y + d + 0.04, d, 0.24,
             f"N={base}" + (" (*)" if base < SMALL_BASE else ""),
             size=10, bold=True, color=theme.muted,
             font=theme.body_font, align=PP_ALIGN.CENTER)
        # legend: swatch + label + %/count, short description under
        leg_x = donut_x + d + 0.42
        leg_w = SLIDE_W - MARGIN - leg_x
        row_h = min(0.78, 2.15 / len(split_rows))
        ly = bot_y + 0.3
        for i, ((label, count, desc), pct) in enumerate(
                zip(split_rows, pcts)):
            _rect(slide, leg_x, ly + 0.04, 0.24, 0.24,
                  palette[i % len(palette)])
            value = (_pct_text(pct, base) if base >= SMALL_BASE
                     else f"{count} of {base} (*)")
            _txt(slide, leg_x + 0.38, ly, leg_w - 0.38, 0.34,
                 f"{label} — {value}", size=14, bold=True,
                 color=theme.ink, font=theme.body_font)
            if desc:
                _txt(slide, leg_x + 0.38, ly + 0.34, leg_w - 0.38,
                     row_h - 0.34, desc, size=11.5, color=theme.muted,
                     font=theme.body_font, line_spacing=1.1)
            ly += row_h

    _footer(slide, theme, project, date)
    return slide


# ------------------------------------------------------- target persona
def _section_parts(section):
    if isinstance(section, dict):
        return (str(section.get("title", "")),
                str(section.get("type", "bullets")),
                list(section.get("items") or []))
    return str(section[0]), str(section[1]), list(section[2])


def _rect_photo(slide, theme, x, y, w, h, photo_path, initials):
    """Rectangular photo (fill-cropped) or initials placeholder."""
    if photo_path and Path(photo_path).exists():
        pic = slide.shapes.add_picture(str(photo_path), Inches(x),
                                       Inches(y), Inches(w), Inches(h))
        iw, ih = pic.image.size
        if iw and ih:
            target, actual = w / h, iw / ih
            if actual > target:      # too wide: crop left/right
                crop = (1 - target / actual) / 2
                pic.crop_left = pic.crop_right = crop
            elif actual < target:    # too tall: crop top/bottom
                crop = (1 - actual / target) / 2
                pic.crop_top = pic.crop_bottom = crop
        pic.line.color.rgb = _rgb(theme.accent)
        pic.line.width = Pt(1.5)
        pic.shadow.inherit = False
        return pic
    _rect(slide, x, y, w, h, theme.surface, line=theme.accent, line_w=1.5)
    _txt(slide, x, y + h / 2 - 0.55, w, 0.8, initials, size=36, bold=True,
         color=theme.primary, font=theme.heading_font,
         align=PP_ALIGN.CENTER)
    _txt(slide, x, y + h / 2 + 0.32, w, 0.3, "PHOTO", size=10, bold=True,
         color=theme.muted, font=theme.body_font, align=PP_ALIGN.CENTER)
    return None


def _bio_row(slide, theme, x, y, w, label, value):
    """Centred 'Label : value' with bold label (sample BIO language)."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w),
                                   Inches(0.4))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    size = 14.5 if len(str(label)) + len(str(value)) <= 30 else 12.5
    for text, bold in ((f"{label} : ", True), (str(value), False)):
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = theme.body_font
        run.font.color.rgb = _rgb(theme.white)


def _dot(slide, x, y, color, d=0.09):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y),
                                 Inches(d), Inches(d))
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(color)
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _target_section(slide, theme, x, y, w, h, number, title, kind, items):
    """One numbered section: header + rule, then bars/bullets/sliders."""
    _txt(slide, x, y, 0.52, 0.32, f"{number:02d}", size=14, bold=True,
         color=theme.primary_mid, font=theme.heading_font)
    _txt(slide, x + 0.55, y, w - 0.55, 0.32, title, size=14.5, bold=True,
         color=theme.ink, font=theme.heading_font)
    _line(slide, x, y + 0.34, x + w, y + 0.34, theme.border, width=1.25)
    body_y, body_h = y + 0.4, h - 0.42
    if not items:
        return
    row_h = min(0.34, body_h / len(items))
    font = 11 if row_h >= 0.24 else 10.5
    palette = _panel_palette(theme)
    ry = body_y
    for i, item in enumerate(items):
        if kind == "bars":
            label, value = str(item[0]), item[1]
            if not 0 <= value <= 100:
                raise ValueError(f"bar {label!r}: value {value} "
                                 "outside 0-100")
            _dot(slide, x + 0.02, ry + row_h / 2 - 0.045, theme.ink)
            _txt(slide, x + 0.24, ry, 1.32, row_h, label, size=font,
                 color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
            bar_x, bar_w = x + 1.62, w - 1.72
            _rect(slide, bar_x, ry + row_h / 2 - 0.065, bar_w, 0.13,
                  theme.surface)
            if value > 0:
                _rect(slide, bar_x, ry + row_h / 2 - 0.065,
                      bar_w * value / 100.0, 0.13,
                      palette[i % len(palette)])
        elif kind == "sliders":
            left, right, pos = str(item[0]), str(item[1]), item[2]
            if not 0 <= pos <= 100:
                raise ValueError(f"slider {left!r}: position {pos} "
                                 "outside 0-100")
            _dot(slide, x + 0.02, ry + row_h / 2 - 0.045, theme.ink)
            _txt(slide, x + 0.24, ry, 1.08, row_h, left, size=font,
                 color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
            track_x, track_w = x + 1.4, w - 2.62
            _line(slide, track_x, ry + row_h / 2, track_x + track_w,
                  ry + row_h / 2, theme.border, width=2.0)
            _dot(slide, track_x + track_w * pos / 100.0 - 0.055,
                 ry + row_h / 2 - 0.055, palette[i % len(palette)],
                 d=0.11)
            _txt(slide, track_x + track_w + 0.12, ry, 1.05, row_h, right,
                 size=font, color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE)
        elif kind == "bullets":
            _txt(slide, x + 0.24, ry, w - 0.3, row_h, f"○  {item}",
                 size=font, color=theme.ink, font=theme.body_font,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
            if i == 0:
                _dot(slide, x + 0.02, ry + row_h / 2 - 0.045, theme.ink)
        else:
            raise ValueError(f"unknown section type {kind!r} "
                             "(bars|bullets|sliders)")
        ry += row_h


def add_target_persona_slide(prs, theme=DEFAULT_THEME, title="",
                             subtitle="", caption="", persona_name="",
                             initials=None, photo_path=None, profile=None,
                             sections=None, project="", date="",
                             page=None, sample=False):
    """Target-persona slide (owner's second sample), theme colours.

    Left dark panel: photo rectangle (optional photo_path, else initials
    placeholder), caption strip, BIO heading with rule, centred profile
    fields. Right: big title + subtitle, numbered sections in two
    columns. sections: [{title, type: 'bars'|'bullets'|'sliders',
    items}] — bars items (label, 0-100), bullets items strings,
    sliders items (left label, right label, position 0-100 where
    0 = left pole, 100 = right pole). Up to 8 sections.
    """
    profile = list(profile or [])[:6]
    sections = [_section_parts(s) for s in (sections or [])]
    if len(sections) > 8:
        raise ValueError("target persona supports up to 8 sections")
    for sec_title, kind, _items in sections:
        if kind not in ("bars", "bullets", "sliders"):
            raise ValueError(f"section {sec_title!r}: unknown type "
                             f"{kind!r} (bars|bullets|sliders)")
    slide = _slide(prs, theme)

    # ---- left dark panel
    panel_w = 3.55
    _rect(slide, 0, 0, panel_w, SLIDE_H, theme.primary)
    _rect(slide, panel_w, 0, 0.045, SLIDE_H, theme.accent)
    name_for_initials = persona_name or next(
        (v for k, v in profile if str(k).strip().lower() == "name"), "")
    _rect_photo(slide, theme, 0.55, 0.5, 2.45, 2.05, photo_path,
                initials or _initials(name_for_initials))
    if caption:
        _rect(slide, 0, 2.42, 2.62, 0.66, theme.takeaway_bg)
        _txt(slide, 0.18, 2.5, 2.32, 0.52, caption, size=10.5,
             color=theme.ink, font=theme.body_font, line_spacing=1.1)
    _txt(slide, 0.3, 3.28, panel_w - 0.6, 0.45, "BIO", size=20, bold=True,
         color=theme.white, font=theme.heading_font,
         align=PP_ALIGN.CENTER)
    _line(slide, 0.45, 3.82, panel_w - 0.45, 3.82, theme.accent_soft,
          width=1.25)
    _dot(slide, 0.4, 3.78, theme.accent_soft)
    _dot(slide, panel_w - 0.49, 3.78, theme.accent_soft)
    ry = 4.08
    for label, value in profile:
        _bio_row(slide, theme, 0.25, ry, panel_w - 0.5, label, value)
        ry += 0.5

    # ---- right side: title, subtitle, numbered sections
    rx = panel_w + 0.42
    rw = SLIDE_W - MARGIN - rx
    _txt(slide, rx, 0.32, rw - 0.75, 0.95, title, size=28, bold=True,
         color=theme.primary, font=theme.heading_font, line_spacing=1.02)
    _page_circle(slide, page, theme)
    if sample:
        _pill(slide, SLIDE_W - MARGIN - 1.7, 1.02, "SAMPLE DATA", theme,
              w=1.7)
    if subtitle:
        _txt(slide, rx, 1.3, rw - 1.85, 0.55, subtitle, size=11,
             italic=True, color=theme.muted, font=theme.body_font,
             line_spacing=1.12)

    top, bottom = 1.84, SLIDE_H - 0.46
    left_n = len(sections) // 2 if len(sections) > 1 else 1
    if len(sections) == 7:
        left_n = 3  # sample split: 01-03 left, 04-07 right
    columns = [(rx, sections[:left_n]),
               (rx + rw / 2 + 0.18, sections[left_n:])]
    col_w = rw / 2 - 0.18
    for col_x, col_sections in columns:
        if not col_sections:
            continue
        slot_h = (bottom - top) / len(col_sections)
        for j, (sec_title, kind, items) in enumerate(col_sections):
            _target_section(slide, theme, col_x, top + j * slot_h,
                            col_w, slot_h - 0.14,
                            (j + 1) if col_x == rx else
                            (left_n + j + 1),
                            sec_title, kind, items)

    # footer on the light side only (dark panel stays clean)
    _txt(slide, rx, SLIDE_H - 0.34, 5.5, 0.25,
         f"{project}  |  {date}" if date else project, size=8.5,
         color=theme.muted, font=theme.body_font)
    _txt(slide, SLIDE_W - MARGIN - 3.4, SLIDE_H - 0.34, 3.4, 0.25,
         "Confidential — do not reshare.", size=8.5, italic=True,
         color=theme.muted, font=theme.body_font, align=PP_ALIGN.RIGHT)
    return slide


# ------------------------------------------------------------- sample deck
def build_sample_deck(output_path, theme=DEFAULT_THEME):
    """SAMPLE data only — fictional personas, for owner review."""
    prs = create_presentation()
    add_buyer_persona_slide(
        prs, theme,
        section="Persona profile",
        title="Buyer persona",
        persona_name="Sample Persona A",
        profile=[("Name", "Sample Persona A"),
                 ("Age", "30–39 years"),
                 ("Occupation", "Office worker (sample)")],
        description_title="Value seeker",
        description=("Sample description: compares price and quality before "
                     "buying, trusts recommendations from family and "
                     "friends, and prefers shops that explain products "
                     "clearly. Fictional sample text only."),
        traits=[("Price sensitive", 78), ("Brand loyal", 42),
                ("Online research", 64), ("Promo driven", 71)],
        trait_base=300,
        split_title="Main buying channel (sample)",
        split=[("In-store", 168, "Prefers to see and test the product."),
               ("Online", 132, "Orders after checking reviews and price.")],
        project="SAMPLE PROJECT", date="December 2026", page=1,
        sample=True)
    add_buyer_persona_slide(
        prs, theme,
        section="Persona profile",
        title="Buyer persona — small base check",
        persona_name="Sample Persona B",
        profile=[("Name", "Sample Persona B"),
                 ("Age", "20–29 years"),
                 ("Occupation", "Student (sample)")],
        description_title="Trend follower",
        description=("Sample description: follows social media trends and "
                     "buys small sizes first to try. Fictional sample "
                     "text only; split base is tiny on purpose to show "
                     "the (*) small-base rule."),
        traits=[("Social-led", 85), ("Price sensitive", 55),
                ("Brand loyal", 30), ("Promo driven", 66)],
        split_title="Main buying channel (sample)",
        split=[("Online", 5, "Small base — count shown, no %."),
               ("In-store", 3, "Small base — count shown, no %.")],
        project="SAMPLE PROJECT", date="December 2026", page=2,
        sample=True)
    add_target_persona_slide(
        prs, theme,
        title="Target market persona",
        subtitle=("Sample subtitle: who this persona is, what they need "
                  "and what they want to achieve. Fictional sample only."),
        caption="Sample Persona C is a digital worker (sample).",
        persona_name="Sample Persona C",
        profile=[("Name", "Sample Persona C"), ("Age", "27"),
                 ("Qualification", "Bachelor (sample)"),
                 ("Occupation", "Digital worker (sample)"),
                 ("Status", "Single (sample)")],
        sections=[
            {"title": "Data", "type": "bars",
             "items": [("Incentive", 55), ("Achievement", 72),
                       ("Recognition", 64), ("Security", 48)]},
            {"title": "Technology", "type": "bars",
             "items": [("Mobile", 88), ("Network", 76),
                       ("E-commerce", 69), ("Social media", 82)]},
            {"title": "Challenges", "type": "bullets",
             "items": ["Finding good value near home (sample)",
                       "Needs to decide within one month (sample)",
                       "Limited free time (sample)"]},
            {"title": "Needs", "type": "bullets",
             "items": ["Near to market (sample)",
                       "Clear price information (sample)",
                       "Trusted recommendations (sample)"]},
            {"title": "Goals", "type": "bullets",
             "items": ["Save time each week (sample)",
                       "Stay within monthly budget (sample)",
                       "Buy quality that lasts (sample)"]},
            {"title": "Personality", "type": "sliders",
             "items": [("Extrovert", "Introvert", 68),
                       ("Sensing", "Intuition", 58),
                       ("Thinking", "Feeling", 45),
                       ("Judging", "Perceiving", 38)]},
            {"title": "Social network", "type": "bullets",
             "items": ["Family group chat (sample)",
                       "Work colleagues (sample)",
                       "Online community (sample)"]},
        ],
        project="SAMPLE PROJECT", date="December 2026", page=3,
        sample=True)
    return save_report(prs, output_path)


if __name__ == "__main__":
    here = Path(__file__).resolve().parent
    print(build_sample_deck(here / "buyer-persona-sample.pptx"))
