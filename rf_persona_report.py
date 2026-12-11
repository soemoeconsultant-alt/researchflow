"""Employee Persona report wiring + missing content builders (office33).

Closes helper blockers 3+4+5+6 (2026-12-11):
 3 persona export printed quote IDs / raw-id headings / zero-quote
   personas / no DOCX font;
 4 exports carried literal markdown marks, no Myanmar font, thin
   Topline (no verbatim quote);
 5 "EVP not configured" although the codebook has EVP codes;
 6 missing content: objective-by-objective, topic frequency,
   topic x group, role x persona grid, verbatim by role/department,
   "what the data cannot answer".

Evidence rules (absolute): counts are Python counts of unique
Participant_IDs from coded data only; verbatim quote text is passed
through unedited with piece + timestamp; names never appear (role /
department tags only); base shown everywhere; base < 10 -> count +
(*) and no %; a persona with zero coded quotes is SKIPPED and
reported, never rendered; nothing is invented — a section with no
data is skipped and reported.

Inputs are the shapes already in the app:
 coded_quotes rows (app _coded_quotes_clean / rf_audit
   normalize_coded_quotes): id, quote, speaker, source, codes[],
   participant_id, department, chunk_file, timestamp, unclear, evp
 speaker_map rows: fgd, chunk_file, speaker, department,
   participant_id, confidence
 respondents rows: participant_id, department, position, fgd
 personas: [{name, members:[participant_id], motive?, ...}]
 codebook: {"codes":[{id,dimension,name_en,...}]} (other shapes
   tolerated — see resolve_evp_cards)
 audit_result: rf_audit output {base:{mapped_x,total_n,base_text},
   counts, checks, rating_stats}
"""
import re
from collections import Counter, defaultdict

MYANMAR_FONT = "Pyidaungsu"  # Myanmar-capable house font on owner
# machines; caller may override (e.g. "Noto Sans Myanmar")
UNMAPPED = "Unmapped"
SMALL_BASE = 10


def _txt(v):
    return " ".join(str(v if v is not None else "").split()).strip()


# ---------------------------------------------------------------- fonts
def theme_with_font(theme=None, font=MYANMAR_FONT):
    """ReportTheme copy with Myanmar-capable heading/body font.
    theme: None | theme name | ReportTheme (rf_template_decks rules)."""
    from dataclasses import replace
    from rf_template_decks import _resolve_theme
    th = _resolve_theme(theme)
    # Body font carries verbatim Myanmar quotes; heading font stays
    # the theme's (headings are English; a Myanmar font as heading
    # font distorts Latin spacing in some renderers).
    return replace(th, body_font=font)


def set_docx_font(doc, font=MYANMAR_FONT):
    """Set font on every style + run, incl. complex-script (w:cs) so
    Myanmar text renders in Word/LibreOffice, not just Latin runs."""
    from docx.oxml.ns import qn
    for style in doc.styles:
        try:
            style.font.name = font
            rpr = style.element.get_or_add_rPr()
            rfonts = rpr.get_or_add_rFonts()
            for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rfonts.set(qn(attr), font)
        except Exception:
            continue
    for para in doc.paragraphs:
        for run in para.runs:
            run.font.name = font
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.font.name = font
    return doc


# ------------------------------------------------------- markdown strip
_MD_HEAD = re.compile(r"^#{1,6}\s+")
_MD_QUOTE = re.compile(r"^>\s?")
_MD_BULLET = re.compile(r"^[-*+]\s+")
_MD_BOLD = re.compile(r"(\*\*|__)(.+?)\1")
_MD_ITALIC = re.compile(r"(?<!\w)[*_]([^*_]+)[*_](?!\w)")
_MD_CODE = re.compile(r"`([^`]+)`")
_MD_LINK = re.compile(r"\[([^\]]+)\]\([^)]*\)")


def strip_markdown_line(line):
    """One export line with literal markdown marks removed.
    '### Finding' -> 'Finding'; '> \"quote\"' -> '\"quote\"' (quote text
    itself untouched); '**x**' -> 'x'. Heading LEVEL is reported by
    clean_export_text, not kept as literal '#' characters."""
    s = str(line or "").strip()
    s = _MD_HEAD.sub("", s)
    while s.startswith(">"):
        s = _MD_QUOTE.sub("", s).strip()
    s = _MD_BULLET.sub("", s)
    s = _MD_LINK.sub(r"\1", s)
    s = _MD_BOLD.sub(r"\2", s)
    s = _MD_ITALIC.sub(r"\1", s)
    s = _MD_CODE.sub(r"\1", s)
    return s.strip()


def clean_export_text(text):
    """Analysis text -> parse_sections-ready text with NO literal
    markdown in content lines. '## ' stays the section marker (the
    app's parse_sections contract); '### x' becomes a plain bold-able
    content line 'x'; '> quote' becomes the verbatim quote line.
    This is the fix for blocker 4 in Summary / Full report / quick
    DOCX + PPTX: run analysis text through here before export."""
    out = []
    for raw in str(text or "").splitlines():
        line = raw.strip()
        if not line:
            out.append("")
            continue
        if line.startswith("## ") and not line.startswith("### "):
            out.append("## " + strip_markdown_line(line))
        elif line.startswith("# "):
            out.append("## " + strip_markdown_line(line))
        else:
            out.append(strip_markdown_line(line))
    return "\n".join(out)


def analysis_to_docx_clean(analysis_text, title_text, out_path,
                           font=MYANMAR_FONT):
    """Quick DOCX export fixed: markdown stripped, Myanmar font set
    on styles + runs. Sections = '## ' headings (app contract)."""
    from docx import Document
    from docx.shared import Pt, RGBColor
    doc = Document()
    doc.add_heading(strip_markdown_line(title_text), level=0)
    doc.add_paragraph("Market Research AI — ResearchFlow")
    section, lines = None, []
    sections = []
    for raw in clean_export_text(analysis_text).splitlines():
        if raw.startswith("## "):
            if section is not None or lines:
                sections.append((section or "Overview", lines))
            section, lines = raw[3:].strip() or "Section", []
        elif raw.strip():
            lines.append(raw.strip())
    sections.append((section or "Analysis", lines))
    for title, sec_lines in sections:
        if not sec_lines and title in ("Overview", "Analysis"):
            continue
        heading = doc.add_heading(title, level=1)
        for run in heading.runs:
            run.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)
            run.font.size = Pt(14)
        for line in sec_lines:
            doc.add_paragraph(line)
    set_docx_font(doc, font)
    doc.save(out_path)
    return out_path


def topline_text_with_quotes(brief, analysis_text, source_name="",
                             quotes=None, max_quotes=3):
    """Topline DOCX text (blocker 4: was 9 lines, no verbatim quote).
    Headline findings from the analysis Executive Summary / Key
    Findings section + verbatim quotes (blockquote lines from the
    analysis, or coded quotes passed in) with source. Nothing
    invented: no findings -> section omitted; no quotes -> omitted
    and the caller can see quotes_used == 0 in the return of
    build_topline_docx."""
    brief = brief or {}
    lines = []
    if brief.get("client_name"):
        lines.append("Client: %s" % brief["client_name"])
    if brief.get("objectives"):
        lines += ["", "## Research Objectives"]
        lines += [l.strip() for l in str(brief["objectives"]).splitlines()
                  if l.strip()]
    findings = []
    current = ""
    for raw in clean_export_text(analysis_text).splitlines():
        if raw.startswith("## "):
            current = raw[3:].strip().lower()
        elif raw.strip() and ("executive summary" in current
                              or "key finding" in current):
            findings.append(raw.strip())
    if findings:
        lines += ["", "## Executive Summary"] + findings[:8]
    verbatim = []
    for q in quotes or []:
        if isinstance(q, dict):
            text = str(q.get("quote") or "")
            src = _quote_source(q)
        else:
            text, src = str(q or ""), source_name
        if text.strip():
            verbatim.append((text.strip(), src))
    if not verbatim:
        for raw in str(analysis_text or "").splitlines():
            s = raw.strip()
            if s.startswith(">"):
                q = strip_markdown_line(s).strip('"“”')
                if q:
                    verbatim.append((q, source_name))
    if verbatim:
        lines += ["", "## What participants said (verbatim)"]
        for text, src in verbatim[:max_quotes]:
            lines.append('"%s"%s' % (text, " — %s" % src if src else ""))
    if source_name:
        lines += ["", "Source analysis: %s" % source_name]
    return "\n".join(lines), len(verbatim[:max_quotes])


def build_topline_docx(brief, analysis_text, title_text, out_path,
                       source_name="", quotes=None, font=MYANMAR_FONT):
    text, n_quotes = topline_text_with_quotes(
        brief, analysis_text, source_name, quotes)
    analysis_to_docx_clean(text, title_text, out_path, font=font)
    return out_path, n_quotes


# ------------------------------------------------------------------- EVP
def _codebook_codes(codebook):
    """Code rows from any shape the app/helper may pass: dict with
    'codes', bare list, dict of dimension -> codes, or dimensions
    carrying nested 'codes'. Returns list of dicts."""
    if isinstance(codebook, list):
        return [c for c in codebook if isinstance(c, dict)]
    if not isinstance(codebook, dict):
        return []
    if isinstance(codebook.get("codes"), list):
        return [c for c in codebook["codes"] if isinstance(c, dict)]
    out = []
    for dim in codebook.get("dimensions") or []:
        if isinstance(dim, dict) and isinstance(dim.get("codes"), list):
            for c in dim["codes"]:
                if isinstance(c, dict):
                    row = dict(c)
                    row.setdefault("dimension", dim.get("id", ""))
                    out.append(row)
    if out:
        return out
    for key, val in codebook.items():
        if isinstance(val, list):
            for c in val:
                if isinstance(c, dict) and (c.get("id") or c.get("code")):
                    row = dict(c)
                    row.setdefault("dimension", key)
                    out.append(row)
    return out


def resolve_evp_cards(config, codebook):
    """EVP Card A (promises) / Card B (values) — blocker 5 fix.

    rf_audit.resolve_evp_cards only matched codebook={'codes':[...]}
    with dimension exactly 'motivations'/'behaviors'. In the app the
    codebook can arrive as a bare list, dimension display names
    ('Core Motivations'), 'behaviour' spelling, or codes whose EVP
    marker is only in the name ('EVP: ...') — all of which made it
    report "EVP not configured" while EVP codes existed. This
    resolver tolerates every shape; returns (card_a, card_b, reason)
    where reason explains the source for the UI/report footnote."""
    cfg = config or {}
    a = [_txt(c) for c in (cfg.get("evp_card_a") or []) if _txt(c)]
    b = [_txt(c) for c in (cfg.get("evp_card_b") or []) if _txt(c)]
    if a or b:
        return a, b, "project config"
    evp = []
    for c in _codebook_codes(codebook):
        cid = _txt(c.get("id") or c.get("code"))
        name = _txt(c.get("name_en") or c.get("name"))
        if cid.lower().startswith("evp_") or name.lower().startswith("evp"):
            evp.append((cid, name, _txt(c.get("dimension")).lower()))
    if not evp:
        return [], [], "no EVP codes in config or codebook"
    for cid, name, dim in evp:
        low_name = name.lower()
        if "value" in low_name or "behavio" in dim:
            b.append(cid)
        elif "motivation" in dim or low_name.startswith("evp:"):
            a.append(cid)
        else:
            a.append(cid)   # EVP code, unknown split: promise side,
                            # never dropped silently
    return a, b, "codebook EVP codes (%d)" % len(evp)


# ------------------------------------------------------------- quote core
def _is_clean(q):
    return not q.get("unclear") and "[unclear]" not in str(q.get("quote") or "")


def _pid(q):
    return _txt(q.get("participant_id") or q.get("Participant_ID"))


def _quote_source(q):
    """'FGD 2 · piece_03 · 12:40' — piece + timestamp, never a name."""
    parts = []
    fgd = _txt(q.get("fgd") or q.get("FGD"))
    piece = _txt(q.get("chunk_file") or q.get("source"))
    ts = _txt(q.get("timestamp") or q.get("time"))
    if fgd:
        parts.append(fgd if fgd.upper().startswith("FGD") else "FGD " + fgd)
    if piece:
        parts.append(piece)
    if ts:
        parts.append(ts)
    return " · ".join(parts)


def _role_tag(q, respondents_by_id):
    """Role/department tag only — names never reach a report."""
    r = respondents_by_id.get(_pid(q), {})
    role = _txt(r.get("position") or q.get("position"))
    dept = _txt(r.get("department") or q.get("department"))
    return ", ".join(p for p in (role, dept) if p) or "Participant"


def _fmt_share(n, base):
    """'n=X of Y' + % only when base >= SMALL_BASE, else '(*)'. """
    if not base:
        return "n=%d" % n
    if base < SMALL_BASE:
        return "n=%d of %d (*)" % (n, base)
    return "n=%d of %d (%d%%)" % (n, base, round(100.0 * n / base))


def _code_name(codebook, code_id):
    for c in _codebook_codes(codebook):
        if _txt(c.get("id") or c.get("code")) == code_id:
            return _txt(c.get("name_en") or c.get("name")) or code_id
    return code_id


def _mapped_base(personas, audit_result, respondents):
    base = (audit_result or {}).get("base", {}) or {}
    mapped = base.get("mapped_x")
    if not mapped:
        mapped = len({m for p in personas or []
                      for m in (p.get("members") or []) if _txt(m)})
    total = base.get("total_n") or len(respondents or []) or mapped
    return mapped, total


# ------------------------------------------------------- content builders
def topic_frequency(quotes, codebook, base):
    """Topic frequency rows: mentions (quotes), people (unique IDs),
    share of mapped base, positive/negative (evp match/gap flags +
    pain-dimension codes count negative), groups that raised it.
    Python counts only."""
    code_dim = {_txt(c.get("id") or c.get("code")):
                _txt(c.get("dimension")).lower()
                for c in _codebook_codes(codebook)}
    by_code = {}
    for q in quotes or []:
        if not _is_clean(q):
            continue
        for code in q.get("codes") or []:
            code = _txt(code)
            if not code:
                continue
            row = by_code.setdefault(code, {
                "code": code, "topic": _code_name(codebook, code),
                "mentions": 0, "people": set(), "positive": set(),
                "negative": set(), "groups": set()})
            row["mentions"] += 1
            pid = _pid(q)
            if pid and pid != UNMAPPED:
                row["people"].add(pid)
                flag = _txt(q.get("evp")).lower()
                if flag == "match":
                    row["positive"].add(pid)
                elif flag == "gap" or code_dim.get(code) == "pain":
                    row["negative"].add(pid)
            grp = _txt(q.get("fgd") or q.get("FGD"))
            if grp:
                row["groups"].add(grp)
    rows = []
    for row in sorted(by_code.values(),
                      key=lambda r: (-len(r["people"]), -r["mentions"],
                                     r["topic"])):
        n = len(row["people"])
        rows.append({
            "code": row["code"], "topic": row["topic"],
            "mentions": row["mentions"], "n_people": n,
            "share": _fmt_share(n, base),
            "positive": len(row["positive"]),
            "negative": len(row["negative"]),
            "groups": sorted(row["groups"]),
        })
    return rows


def topic_by_group(quotes, codebook, respondents):
    """Topic x group table rows: people per group per topic."""
    fgd_of = {_txt(r.get("participant_id")): _txt(r.get("fgd"))
              for r in respondents or []}
    groups = sorted({g for g in fgd_of.values() if g} |
                    {_txt(q.get("fgd")) for q in quotes or []
                     if _txt(q.get("fgd"))})
    cells = defaultdict(lambda: defaultdict(set))
    for q in quotes or []:
        if not _is_clean(q):
            continue
        pid = _pid(q)
        grp = _txt(q.get("fgd")) or fgd_of.get(pid, "")
        if not grp or not pid or pid == UNMAPPED:
            continue
        for code in q.get("codes") or []:
            if _txt(code):
                cells[_txt(code)][grp].add(pid)
    rows = []
    for code in sorted(cells, key=lambda c: -sum(
            len(v) for v in cells[c].values())):
        rows.append({"code": code, "topic": _code_name(codebook, code),
                     "by_group": {g: len(cells[code].get(g, ()))
                                  for g in groups},
                     "groups": groups})
    return rows, groups


def role_persona_grid(personas, respondents):
    """Role x persona grid: member counts per role per persona."""
    by_id = {_txt(r.get("participant_id")): r for r in respondents or []}
    roles = sorted({_txt(r.get("position")) or "Not specified"
                    for r in respondents or []})
    grid = {}
    for role in roles:
        grid[role] = {}
        for p in personas or []:
            name = _txt(p.get("name")) or "Persona"
            grid[role][name] = sum(
                1 for m in p.get("members") or []
                if (_txt(by_id.get(_txt(m), {}).get("position"))
                    or "Not specified") == role)
    return grid, roles


def objective_answers(objectives, quotes, codebook, base):
    """Objective-by-objective: each brief objective matched to coded
    topics by shared keywords; answer = topic counts + one verbatim
    quote. No match -> 'no coded evidence' (feeds cannot-answer)."""
    if isinstance(objectives, str):
        objectives = [l.strip(" -•\t") for l in objectives.splitlines()
                      if l.strip()]
    freq = topic_frequency(quotes, codebook, base)
    out = []
    for obj in objectives or []:
        obj = _txt(obj)
        if not obj:
            continue
        words = {w for w in re.findall(r"[a-z]{4,}", obj.lower())}
        matched = [r for r in freq
                   if words & set(re.findall(r"[a-z]{4,}",
                                             (r["topic"] + " " +
                                              r["code"]).lower()))]
        quote = ""
        if matched:
            codes = {r["code"] for r in matched}
            for q in quotes or []:
                if _is_clean(q) and codes & {_txt(c) for c in
                                             q.get("codes") or []}:
                    quote = str(q.get("quote") or "")
                    break
        out.append({"objective": obj, "topics": matched[:4],
                    "quote": quote,
                    "answered": bool(matched)})
    return out


def cannot_answer(objectives, quotes, codebook, base, audit_result=None):
    """'What the data cannot answer' rows: objectives with no coded
    evidence, EVP codes nobody mentioned, unmapped share."""
    rows = []
    for oa in objective_answers(objectives, quotes, codebook, base):
        if not oa["answered"]:
            rows.append("Objective with no coded evidence: %s"
                        % oa["objective"])
    card_a, card_b, _reason = resolve_evp_cards({}, codebook)
    mentioned = {_txt(c) for q in quotes or [] if _is_clean(q)
                 for c in q.get("codes") or []}
    for code in card_a + card_b:
        if code not in mentioned:
            rows.append("EVP code with no evidence: %s"
                        % _code_name(codebook, code))
    base_d = (audit_result or {}).get("base", {}) or {}
    if base_d.get("unmapped_y"):
        rows.append("Unmapped participants: %d of %d — their views "
                    "are counted separately, not in personas."
                    % (base_d["unmapped_y"], base_d.get("total_n", 0)))
    if not rows:
        rows.append("No gaps found in coded data — every objective "
                    "and EVP code has coded evidence.")
    return rows


def verbatim_by_role(quotes, respondents, codebook, limit=8):
    """Verbatim evidence rows tagged role/department only."""
    by_id = {_txt(r.get("participant_id")): r for r in respondents or []}
    rows = []
    for q in quotes or []:
        if not _is_clean(q) or not str(q.get("quote") or "").strip():
            continue
        rows.append({
            "quote": str(q.get("quote")),
            "tag": _role_tag(q, by_id),
            "source": _quote_source(q),
            "topics": [_code_name(codebook, _txt(c))
                       for c in q.get("codes") or [] if _txt(c)],
        })
        if len(rows) >= limit:
            break
    return rows


# ------------------------------------------------- persona deck content
def build_persona_content(personas, quotes, codebook, respondents=None,
                          audit_result=None, objectives=None,
                          title="Employee Personas", project="",
                          date="", subtitle="", recommendations=None,
                          config=None):
    """Content dict for rf_template_decks Employee Personas builder,
    fed from coded data (blockers 3+6). Returns (content, report):
    report lists skipped zero-quote personas + skipped sections.
    Headings are proper titles, never raw ids; evidence is verbatim
    text + piece + timestamp; counts are unique people."""
    respondents = respondents or []
    by_id = {_txt(r.get("participant_id")): r for r in respondents}
    mapped, total = _mapped_base(personas, audit_result, respondents)
    clean = [q for q in quotes or [] if _is_clean(q)]
    skipped_personas, persona_slides = [], []
    for i, p in enumerate(personas or [], 1):
        members = {_txt(m) for m in p.get("members") or [] if _txt(m)}
        own = [q for q in clean if _pid(q) in members]
        name = _txt(p.get("name")) or "Persona %d" % i
        if not own:
            skipped_personas.append(
                "%s (0 coded quotes — skipped, not rendered)" % name)
            continue
        depts = Counter(_txt(by_id.get(m, {}).get("department"))
                        or "Not specified" for m in members)
        roles = Counter(_txt(by_id.get(m, {}).get("position"))
                        or "Not specified" for m in members)
        top = topic_frequency(own, codebook, len(members))[:3]
        best = max(own, key=lambda q: len(str(q.get("quote") or "")))
        persona_slides.append({
            "headline": "%s — %s" % (
                name, _fmt_share(len(members), mapped)),
            "number": len(persona_slides) + 1,
            "label": name,
            "motive": _txt(p.get("motive")) or (
                top[0]["topic"] if top else ""),
            "profile": [("People", _fmt_share(len(members), mapped)),
                        ("Departments", ", ".join(
                            "%s %d" % kv for kv in depts.most_common())),
                        ("Roles", ", ".join(
                            "%s %d" % kv for kv in roles.most_common())),
                        ("Top topics", "; ".join(
                            "%s (%s)" % (t["topic"], t["share"])
                            for t in top))],
            "ratings": [],
            "quote": str(best.get("quote") or ""),
            "n": len(members), "total": mapped,
            "source": "%s · %s" % (_role_tag(best, by_id),
                                   _quote_source(best)),
        })
    freq = topic_frequency(clean, codebook, mapped)
    ev_rows = []
    for row in freq[:4]:
        sample = next((q for q in clean
                       if row["code"] in {_txt(c) for c in
                                          q.get("codes") or []}), None)
        if sample is None:
            continue
        ev_rows.append((
            "%s — %s" % (row["topic"], row["share"]),
            '"%s" (%s · %s)' % (str(sample.get("quote") or ""),
                                _role_tag(sample, by_id),
                                _quote_source(sample)),
            "Groups: %s" % (", ".join(row["groups"]) or "—")))
    card_a, card_b, evp_reason = resolve_evp_cards(config, codebook)
    evp_rows = [["EVP", "Side", "Evidence (people)"]]
    for side, codes in (("Promise", card_a), ("Value", card_b)):
        for code in codes:
            people = {_pid(q) for q in clean
                      if code in {_txt(c) for c in q.get("codes") or []}
                      and _pid(q) and _pid(q) != UNMAPPED}
            evp_rows.append([_code_name(codebook, code), side,
                             _fmt_share(len(people), mapped)
                             + (" — GAP: no evidence" if not people
                                else "")])
    grid, roles = role_persona_grid(personas, respondents)
    persona_names = [_txt(p.get("name")) or "Persona"
                     for p in personas or []]
    appendix = []
    if freq:
        appendix.append({
            "headline": "Appendix — topic frequency (coded quotes)",
            "col_widths": [4.2, 1.6, 2.2, 1.5, 2.8],
            "rows": [["Topic", "Mentions", "People", "+ / −", "Groups"]] +
                    [[r["topic"], str(r["mentions"]), r["share"],
                      "%d / %d" % (r["positive"], r["negative"]),
                      ", ".join(r["groups"]) or "—"] for r in freq[:10]],
            "footnote": "Base: %s. Counts = unique people, Python-"
                        "counted from coded quotes." %
                        _fmt_share(mapped, total)})
    tbg, groups = topic_by_group(clean, codebook, respondents)
    if tbg and groups:
        appendix.append({
            "headline": "Appendix — topic × group (people)",
            "col_widths": [5.0] + [6.3 / max(len(groups), 1)] * len(groups),
            "rows": [["Topic"] + groups] +
                    [[r["topic"]] + [str(r["by_group"].get(g, 0))
                                     for g in groups]
                     for r in tbg[:10]],
            "footnote": "People per group mentioning the topic; "
                        "speaker numbers reset per piece, people are "
                        "counted by Participant_ID."})
    if grid and persona_names:
        appendix.append({
            "headline": "Appendix — role × persona (people)",
            "col_widths": [4.0] + [7.3 / max(len(persona_names), 1)]
                          * len(persona_names),
            "rows": [["Role"] + persona_names] +
                    [[role] + [str(grid[role].get(n, 0))
                               for n in persona_names] for role in roles],
            "footnote": "Members per persona; personas sum to mapped "
                        "base only."})
    oa = objective_answers(objectives, clean, codebook, mapped)
    if oa:
        appendix.append({
            "headline": "Appendix — objective by objective",
            "col_widths": [5.5, 5.8],
            "rows": [["Objective", "Coded evidence"]] +
                    [[o["objective"],
                      "; ".join("%s (%s)" % (t["topic"], t["share"])
                                for t in o["topics"])
                      or "No coded evidence — see cannot-answer"]
                     for o in oa],
            "footnote": "Matched by topic keywords; counts from "
                        "coded quotes."})
    appendix.append({
        "headline": "What the data cannot answer",
        "col_widths": [11.3],
        "rows": [["Gap"]] + [[r] for r in cannot_answer(
            objectives, clean, codebook, mapped, audit_result)],
        "footnote": "Stated plainly — no conclusion without evidence."})
    content = {
        "meta": {"title": title, "subtitle": subtitle,
                 "project": project or title, "date": date,
                 "prepared_by": "ResearchFlow"},
        "agenda": ["Overview", "Findings summary", "Persona cards",
                   "EVP gap", "Appendix — tables & gaps"],
        "overview": {
            "headline": "Who was heard — mapped base stated plainly",
            "takeaway": "Personas sum to mapped people only; "
                        "unmapped counted separately.",
            "heroes": [
                {"label": "Mapped people", "value": str(mapped),
                 "sub": _fmt_share(mapped, total)},
                {"label": "Personas shown",
                 "value": str(len(persona_slides)),
                 "sub": "%d skipped (no quotes)"
                        % len(skipped_personas)},
                {"label": "Coded quotes", "value": str(len(clean)),
                 "sub": "Verbatim, piece + timestamp"}],
            "insights": [(r["topic"], r["share"]) for r in freq[:3]]},
        "findings_summary": {
            "headline": "Findings summary — top coded topics",
            "takeaway": "Ranked by unique people mentioning, "
                        "Python-counted.",
            "heroes": [{"label": r["topic"],
                        "value": "%d of %d" % (r["n_people"], mapped),
                        "sub": r["share"]} for r in freq[:3]],
            "insights": [(r["topic"],
                          "Groups: %s" % (", ".join(r["groups"])
                                          or "—"))
                         for r in freq[:3]]},
        "culture_evidence": ([{
            "headline": "Evidence — verbatim, role-tagged only",
            "question": "Coded quotes (text + piece + timestamp)",
            "quote": ev_rows[0][1] if ev_rows else "",
            "n": freq[0]["n_people"] if freq else None,
            "total": mapped,
            "source": "coded_quotes.json",
            "rows": ev_rows}] if ev_rows else []),
        "personas": persona_slides,
        "evp_gap": ({"headline": "EVP gap — promised vs felt",
                     "col_widths": [5.0, 2.0, 4.3],
                     "rows": evp_rows,
                     "footnote": "EVP source: %s. Base: %s."
                                 % (evp_reason,
                                    _fmt_share(mapped, total))}
                    if len(evp_rows) > 1 else {}),
        "appendix": appendix,
    }
    if recommendations:
        content["recommendations"] = {
            "headline": "Recommendations",
            "items": list(recommendations)}
    report = {"skipped_personas": skipped_personas,
              "personas_shown": len(persona_slides),
              "mapped": mapped, "total": total,
              "coded_quotes": len(clean),
              "evp_reason": evp_reason,
              "evp_promises": card_a, "evp_values": card_b}
    return content, report


def build_persona_deck(personas, quotes, codebook, output_path,
                       respondents=None, audit_result=None,
                       objectives=None, theme=None, font=MYANMAR_FONT,
                       **kw):
    """Employee Personas PPTX via design system, Myanmar font."""
    from rf_template_decks import build_employee_personas_deck
    content, report = build_persona_content(
        personas, quotes, codebook, respondents, audit_result,
        objectives, **kw)
    result = build_employee_personas_deck(
        content, theme=theme_with_font(theme, font),
        output_path=str(output_path))
    result["persona_report"] = report
    return result


def build_persona_docx(personas, quotes, codebook, output_path,
                       respondents=None, audit_result=None,
                       objectives=None, title="Employee Personas",
                       font=MYANMAR_FONT):
    """Persona Summary DOCX from coded data (was: raised 'needs
    mapped persona data'). Verbatim quotes + piece/time, proper
    headings, zero-quote personas skipped + noted, Myanmar font."""
    from docx import Document
    content, report = build_persona_content(
        personas, quotes, codebook, respondents, audit_result,
        objectives, title=title)
    doc = Document()
    doc.add_heading(title, level=0)
    doc.add_paragraph("Base: %s · coded quotes: %d"
                      % (_fmt_share(report["mapped"], report["total"]),
                         report["coded_quotes"]))
    for slide in content["personas"]:
        doc.add_heading(slide["label"], level=1)
        doc.add_paragraph(slide["headline"])
        for item, detail in slide["profile"]:
            doc.add_paragraph("%s: %s" % (item, detail))
        doc.add_paragraph('"%s" — %s' % (slide["quote"],
                                         slide["source"]))
    for skipped in report["skipped_personas"]:
        doc.add_paragraph("Skipped: %s" % skipped)
    if content.get("evp_gap"):
        doc.add_heading("EVP gap — promised vs felt", level=1)
        for row in content["evp_gap"]["rows"][1:]:
            doc.add_paragraph("%s (%s): %s" % tuple(row))
    doc.add_heading("What the data cannot answer", level=1)
    for row in cannot_answer(objectives, quotes, codebook,
                             report["mapped"], audit_result):
        doc.add_paragraph(row)
    set_docx_font(doc, font)
    doc.save(str(output_path))
    return str(output_path), report
