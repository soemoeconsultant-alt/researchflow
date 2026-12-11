"""
rf_docx_design.py — DOCX report designs (2026-12-11).

Companion to rf_report_design.py (PPTX). Same ReportTheme colours/fonts as
parameters, so a client theme recolours PPTX + DOCX together. Layout follows
files/report-style-spec-2026-12-09.md §3 (DOCX): A4, 0.79 in margins,
2–3-page short report, fixed section order, bold ALL-CAPS headings,
snapshot table first, limits stated honestly. Spec font is Times New Roman —
pass a theme with body_font/heading_font set to it for that look; default
follows the theme passed in.

Each design is a separate, removable function (owner direction 2026-12-11:
keep building; unwanted designs can be deleted later):
  * build_idi_report         — IDI Key Analysis Report (spec 10 sections)
  * build_persona_summary    — persona blocks + comparison table
  * build_immersion_summary  — mindset label, moments, insight table

Evidence rules enforced in code:
  * quotes pass through verbatim; every quote needs a source or the build
    raises — no quote without provenance
  * counts shown as n=X of Y; % computed here from counts, never passed in
    as a finished number to print blindly; base < 10 -> "(*)", no %
  * numbers are formatted/computed here from caller-counted values only
  * no respondent names — Participant_IDs / topic tags only (caller duty,
    headings here never ask for a name)

Dependency: python-docx.
"""

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt, RGBColor

from rf_report_design import DEFAULT_THEME, SMALL_BASE, format_count

A4_W, A4_H = 8.27, 11.69
MARGIN = 0.79


# ---------------------------------------------------------------- helpers
def _c(hex_color):
    v = str(hex_color).replace("#", "").strip()
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def _shade(cell, hex_color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), str(hex_color).replace("#", ""))
    tc_pr.append(shd)


def _cell_borders(cell, color="D9D9D9", size="4"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:color"), color)
        borders.append(el)
    tc_pr.append(borders)


def _para_border(p, edge="bottom", color="FFC000", size="12"):
    p_pr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), size)
    el.set(qn("w:color"), color)
    el.set(qn("w:space"), "4")
    borders.append(el)
    p_pr.append(borders)


def _run(p, text, theme, size=11, bold=False, italic=False, color=None,
         font=None, caps=False):
    r = p.add_run(str(text))
    r.font.name = font or theme.body_font
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.color.rgb = _c(color or theme.ink)
    if caps:
        r.font.all_caps = True
    # Myanmar / complex-script fallback follows the same font choice
    rPr = r._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is not None:
        rFonts.set(qn("w:cs"), font or theme.body_font)
    return r


def _new_doc(theme, footer_text):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(A4_W), Inches(A4_H)
    for attr in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(sec, attr, Inches(MARGIN))
    style = doc.styles["Normal"]
    style.font.name = theme.body_font
    style.font.size = Pt(11)
    style.font.color.rgb = _c(theme.ink)
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.07
    # footer: project line + page number field
    footer_p = sec.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(footer_p, f"{footer_text}   ·   Page ", theme, size=8,
         color=theme.muted)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    footer_p._p.append(fld)
    return doc


def _save(doc, output_path):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return str(output_path)


def _header_block(doc, theme, kicker, title, subtitle=None, meta_lines=(),
                  sample=False):
    """Kicker + title + gold rule + meta lines (spec header, section 1)."""
    if sample:
        p = doc.add_paragraph()
        _run(p, "SAMPLE — fictional data, design preview only", theme,
             size=8, bold=True, color=theme.warning)
        p.paragraph_format.space_after = Pt(2)
    if kicker:
        p = doc.add_paragraph()
        _run(p, kicker, theme, size=10, bold=True, color=theme.primary_mid,
             font=theme.heading_font, caps=True)
        p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    _run(p, title, theme, size=18, bold=True, color=theme.primary,
         font=theme.heading_font)
    p.paragraph_format.space_after = Pt(2)
    if subtitle:
        p = doc.add_paragraph()
        _run(p, subtitle, theme, size=12, bold=True, color=theme.ink,
             font=theme.heading_font)
        p.paragraph_format.space_after = Pt(4)
    _para_border(p, "bottom", theme.accent, "18")
    for line in meta_lines:
        p = doc.add_paragraph()
        if isinstance(line, (tuple, list)) and len(line) == 2:
            _run(p, f"{line[0]}: ", theme, size=10, bold=True)
            _run(p, line[1], theme, size=10)
        else:
            _run(p, line, theme, size=10)
        p.paragraph_format.space_after = Pt(1)


def _heading(doc, theme, text):
    """Bold ALL-CAPS section heading with gold rule (spec style)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    _run(p, text, theme, size=12, bold=True, color=theme.primary,
         font=theme.heading_font, caps=True)
    _para_border(p, "bottom", theme.accent, "8")
    return p


def _para(doc, theme, text, size=11, italic=False, color=None, bold=False,
          space_after=6):
    p = doc.add_paragraph()
    _run(p, text, theme, size=size, italic=italic, color=color, bold=bold)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def _bullet(doc, theme, text, label=None, size=11):
    p = doc.add_paragraph(style="List Bullet")
    if label:
        _run(p, f"{label} ", theme, size=size, bold=True)
    _run(p, text, theme, size=size)
    p.paragraph_format.space_after = Pt(3)
    return p


def _quote(doc, theme, quote, attribution):
    """Verbatim quote block: shaded cell, gold left edge, attribution line.

    Raises without attribution — no quote without provenance.
    """
    if not quote or not str(quote).strip():
        raise ValueError("quote text is empty")
    if not attribution or not str(attribution).strip():
        raise ValueError("quote needs attribution (n=X of Y + source)")
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    _shade(cell, theme.takeaway_bg)
    _cell_borders(cell, theme.border)
    # thick gold left edge
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.find(qn("w:tcBorders"))
    left = borders.find(qn("w:left"))
    left.set(qn("w:sz"), "24")
    left.set(qn("w:color"), theme.accent)
    p = cell.paragraphs[0]
    _run(p, f"“{quote}”", theme, size=11, italic=True)
    p2 = cell.add_paragraph()
    _run(p2, f"— {attribution}", theme, size=9, color=theme.muted)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _table(doc, theme, headers, rows, widths=None, font_size=10):
    """Theme table: primary header row, white bold text, alt-row shading."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = widths is None
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        _shade(cell, theme.primary)
        _cell_borders(cell, theme.border)
        p = cell.paragraphs[0]
        _run(p, h, theme, size=font_size, bold=True, color=theme.white,
             font=theme.heading_font)
        p.paragraph_format.space_after = Pt(2)
    for i, row in enumerate(rows):
        if len(row) != len(headers):
            raise ValueError(
                f"table row {i} has {len(row)} cells, expected {len(headers)}")
        for j, value in enumerate(row):
            cell = table.cell(i + 1, j)
            if i % 2 == 1:
                _shade(cell, theme.surface)
            _cell_borders(cell, theme.border)
            p = cell.paragraphs[0]
            bold = j == 0 and len(headers) == 2  # snapshot Item column
            _run(p, value, theme, size=font_size, bold=bold)
            p.paragraph_format.space_after = Pt(2)
    if widths:
        for j, w in enumerate(widths):
            for i in range(len(rows) + 1):
                table.cell(i, j).width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _share_text(count, base):
    """'n=12 of 32 (38%)' — % computed here; base < 10 -> count + (*)."""
    if base is None or base <= 0:
        raise ValueError("base must be a positive count")
    if count < 0 or count > base:
        raise ValueError(f"count {count} outside base {base}")
    if base < SMALL_BASE:
        return f"n={format_count(count, base)}"
    pct = round(100.0 * count / base)
    return f"n={count} of {base} ({pct}%)"


def _evidence_line(item):
    """Attribution from a finding/quote dict; raises if source missing."""
    source = item.get("source")
    if not source:
        raise ValueError("evidence item needs a source")
    parts = []
    if item.get("n") is not None and item.get("base") is not None:
        parts.append(_share_text(item["n"], item["base"]))
    elif item.get("tag"):
        parts.append(str(item["tag"]))
    parts.append(str(source))
    return "  ·  ".join(parts)


# ------------------------------------------------------------- IDI report
def build_idi_report(output_path, *, theme=DEFAULT_THEME, project,
                     idi_label, topic, moderator, date, snapshot,
                     gains_intro, gains, findings, customer_needs,
                     market_needs, actions, key_quotes, missing,
                     source_line, sample=False):
    """IDI Key Analysis Report — spec fixed 10-section order.

    snapshot: [(item, detail), ...] 5–8 rows, no prose.
    gains: [(bold_label, text), ...]
    findings: [{title, paragraphs:[...], quote, n, base, source}, ...]
              quote optional per finding, but if present source is required.
    actions: [(bold_imperative_title, why_text), ...]
    key_quotes: [{quote, tag, source}, ...] verbatim, topic tag, no names.
    missing: [limit bullet, ...] — state n=1 honestly when it is one IDI.
    """
    doc = _new_doc(theme, f"{project} — {idi_label}")
    _header_block(
        doc, theme, project,
        f"{idi_label} — KEY ANALYSIS REPORT — {topic}",
        meta_lines=[("Moderator / Report Writer", moderator),
                    ("Date", date)],
        sample=sample)

    _heading(doc, theme, "Respondent Snapshot")
    _table(doc, theme, ["Item", "Detail"],
           [[str(k), str(v)] for k, v in snapshot], widths=[2.2, 4.5])

    _heading(doc, theme, "What the Client Gains From This IDI")
    _para(doc, theme, gains_intro)
    _para(doc, theme, "What the client gets from this IDI:", bold=True,
          space_after=3)
    for label, text in gains:
        _bullet(doc, theme, text, label=label)

    _heading(doc, theme, "Key Findings")
    for f in findings:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        _run(p, f["title"], theme, size=11, bold=True, color=theme.primary)
        for text in f.get("paragraphs", []):
            _para(doc, theme, text)
        if f.get("quote"):
            _quote(doc, theme, f["quote"], _evidence_line(f))

    _heading(doc, theme, "Customer Needs (what this user wants)")
    for text in customer_needs:
        _bullet(doc, theme, text)

    _heading(doc, theme, "Market Needs (what the market signals)")
    for text in market_needs:
        _bullet(doc, theme, text)

    _heading(doc, theme, "What the Client Should Do")
    for title, why in actions:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        _run(p, title, theme, size=11, bold=True, color=theme.primary)
        _para(doc, theme, why)

    _heading(doc, theme, "Key Quotes (translated from Myanmar)")
    for q in key_quotes:
        _quote(doc, theme, q["quote"], _evidence_line(q))

    _heading(doc, theme, "What Is Still Missing")
    for text in missing:
        _bullet(doc, theme, text)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    _run(p, "Source: ", theme, size=9, bold=True, color=theme.muted)
    _run(p, source_line, theme, size=9, color=theme.muted)
    return _save(doc, output_path)


# -------------------------------------------------------- persona summary
def build_persona_summary(output_path, *, theme=DEFAULT_THEME, project,
                          title, subtitle, date, total_base, personas,
                          comparison_headers=None, comparison_rows=None,
                          missing=(), source_line=None, sample=False):
    """Persona Summary — one block per persona + comparison table.

    personas: [{number, label, motive, count, profile:[(k, v), ...],
                needs:[...], quote, n, source}, ...]
    count is this persona's mapped participants; share computed against
    total_base here. Persona counts must not exceed total_base in sum.
    """
    total_mapped = sum(p["count"] for p in personas)
    if total_mapped > total_base:
        raise ValueError(
            f"persona counts sum to {total_mapped}, above total base "
            f"{total_base} — audit the mapping before reporting")
    doc = _new_doc(theme, f"{project} — Persona Summary")
    _header_block(doc, theme, "Persona Summary", title, subtitle=subtitle,
                  meta_lines=[("Project", project), ("Date", date),
                              ("Base", f"mapped {total_mapped} of "
                                       f"{total_base} participants")],
                  sample=sample)

    for persona in personas:
        _heading(doc, theme,
                 f"#{persona['number']}  {persona['label']} — "
                 f"{persona['motive']}")
        _para(doc, theme,
              f"Share of mapped participants: "
              f"{_share_text(persona['count'], total_base)}",
              bold=True, space_after=4)
        if persona.get("profile"):
            _table(doc, theme, ["Item", "Detail"],
                   [[str(k), str(v)] for k, v in persona["profile"]],
                   widths=[2.2, 4.5])
        if persona.get("needs"):
            _para(doc, theme, "Top needs:", bold=True, space_after=3)
            for text in persona["needs"]:
                _bullet(doc, theme, text)
        if persona.get("quote"):
            _quote(doc, theme, persona["quote"], _evidence_line(persona))

    if comparison_rows:
        _heading(doc, theme, "Persona Comparison")
        headers = comparison_headers or ["Persona", "Count", "Motive",
                                         "Top need"]
        _table(doc, theme, headers,
               [[str(c) for c in row] for row in comparison_rows])

    if missing:
        _heading(doc, theme, "What Is Still Missing")
        for text in missing:
            _bullet(doc, theme, text)
    if source_line:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        _run(p, "Source: ", theme, size=9, bold=True, color=theme.muted)
        _run(p, source_line, theme, size=9, color=theme.muted)
    return _save(doc, output_path)


# ------------------------------------------------------ immersion summary
def build_immersion_summary(output_path, *, theme=DEFAULT_THEME, project,
                            title, date, mindset_label, mindset_text,
                            snapshot, moments, insights, key_quotes,
                            missing=(), source_line=None, sample=False):
    """Immersion Summary — mindset label, moments, insight table.

    moments: [{time, moment, observation, quote, source}, ...]
             quote optional; source required when quote present.
    insights: [(moment, insight, implication), ...] insight table rows.
    key_quotes: [{quote, tag, source}, ...] verbatim.
    """
    doc = _new_doc(theme, f"{project} — Immersion Summary")
    _header_block(doc, theme, "Immersion Summary", title,
                  meta_lines=[("Project", project), ("Date", date)],
                  sample=sample)

    _heading(doc, theme, "Mindset")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    _run(p, mindset_label, theme, size=16, bold=True, color=theme.primary,
         font=theme.heading_font, caps=True)
    _para(doc, theme, mindset_text)

    _heading(doc, theme, "Respondent Snapshot")
    _table(doc, theme, ["Item", "Detail"],
           [[str(k), str(v)] for k, v in snapshot], widths=[2.2, 4.5])

    _heading(doc, theme, "Moments That Mattered")
    for m in moments:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        _run(p, f"{m['time']} — {m['moment']}", theme, size=11, bold=True,
             color=theme.primary)
        _para(doc, theme, m["observation"])
        if m.get("quote"):
            _quote(doc, theme, m["quote"], _evidence_line(m))

    _heading(doc, theme, "Insights & Implications")
    _table(doc, theme, ["Moment", "Insight", "Implication"],
           [[str(a), str(b), str(c)] for a, b, c in insights],
           widths=[1.8, 2.45, 2.45])

    _heading(doc, theme, "Key Quotes (translated from Myanmar)")
    for q in key_quotes:
        _quote(doc, theme, q["quote"], _evidence_line(q))

    if missing:
        _heading(doc, theme, "What Is Still Missing")
        for text in missing:
            _bullet(doc, theme, text)
    if source_line:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        _run(p, "Source: ", theme, size=9, bold=True, color=theme.muted)
        _run(p, source_line, theme, size=9, color=theme.muted)
    return _save(doc, output_path)
