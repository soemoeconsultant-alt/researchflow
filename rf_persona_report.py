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
 codebook: {"codes":[{id,dimension,name_en,...}]} or the real
   bare-list shape [{id,label,dg_section,objectives}] (other shapes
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
                             quotes=None, max_quotes=1):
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
        lines += ["", "## Proof quote (verbatim, one only)"]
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


def _code_id(c):
    return _txt(c.get("id") or c.get("code")) if isinstance(c, dict) else ""


def _code_label(c):
    """Display label from any codebook shape. The real codebook uses
    `label` (bare list {id,label,dg_section,objectives}); older
    shapes use name_en / name / title."""
    if not isinstance(c, dict):
        return ""
    return _txt(c.get("label") or c.get("name_en") or c.get("name")
                or c.get("title"))


def _norm_code_id(cid):
    return re.sub(r"[^a-z0-9]+", "_", _txt(cid).lower()).strip("_")


def _code_objectives(c):
    """Objective ids from `objectives` (list or scalar) / `objective`."""
    if not isinstance(c, dict):
        return []
    raw = c.get("objectives")
    if raw is None:
        raw = c.get("objective") or c.get("objective_id")
    if isinstance(raw, (list, tuple)):
        vals = [_txt(v.get("id") if isinstance(v, dict) else v)
                for v in raw]
    elif raw is None:
        vals = []
    else:
        vals = [_txt(v) for v in re.split(r"[,;]", str(raw))]
    return [v for v in vals if v]


_EVP_LABEL_RE = re.compile(
    r"\bevp\b|employer (?:value proposition|promise)"
    r"|employee value proposition", re.I)


def _is_evp_code(c):
    """True when a code is an EVP code in ANY known shape: id token
    EVP with any separator (EVP-*, EVP_*, EVP.*, EVP *), or an EVP
    keyword in label / dimension / family. A bare `value:` label
    also counts (values card) — in this builder values are the
    experience side of the employer promise."""
    cid = _norm_code_id(_code_id(c))
    if cid == "evp" or cid.startswith("evp_") or cid.endswith("_evp") \
            or "_evp_" in cid:
        return True
    label = _code_label(c)
    if _EVP_LABEL_RE.search(label):
        return True
    if label.lower().startswith(("value:", "values:")):
        return True
    for field in ("dimension", "family", "category", "section"):
        if _EVP_LABEL_RE.search(_txt(c.get(field))):
            return True
    return False


def _evp_side(c):
    """'Promise' (card A) or 'Value' (card B, experience side).
    Explicit value/behaviour/experience wording wins; everything
    else EVP is a promise offer — never dropped silently."""
    hay = " ".join([_norm_code_id(_code_id(c)), _code_label(c).lower(),
                    _txt(c.get("dimension")).lower(),
                    _txt(c.get("family")).lower()])
    if ("value" in hay or "behavio" in hay
            or "experience" in hay or "lived" in hay):
        return "Value"
    return "Promise"


def resolve_evp_cards(config, codebook):
    """EVP Card A (promises) / Card B (values) — blocker 5 fix.

    rf_audit.resolve_evp_cards only matched codebook={'codes':[...]}
    with dimension exactly 'motivations'/'behaviors'. Real shapes
    that made it report "EVP not configured" while EVP codes
    existed: bare-list codebook {id,label,dg_section,objectives}
    with EVP-* hyphen ids and no dimension; dimension display names
    ('Core Motivations'); 'behaviour' spelling; EVP marker only in
    the label ('EVP: ...'). This resolver tolerates every shape —
    id token EVP with any separator, or EVP keywords in label /
    dimension / family (see _is_evp_code) — and returns
    (card_a, card_b, reason), reason explaining the source (or the
    honest absence) for the UI/report footnote."""
    cfg = config or {}
    a = [_txt(c) for c in (cfg.get("evp_card_a") or []) if _txt(c)]
    b = [_txt(c) for c in (cfg.get("evp_card_b") or []) if _txt(c)]
    if a or b:
        return a, b, "project config"
    evp = [c for c in _codebook_codes(codebook)
           if _code_id(c) and _is_evp_code(c)]
    if not evp:
        return [], [], ("no EVP codes in config or codebook "
                        "(checked id EVP-*/EVP_* and label keywords)")
    seen = set()
    for c in evp:
        cid = _code_id(c)
        if cid in seen:
            continue
        seen.add(cid)
        (b if _evp_side(c) == "Value" else a).append(cid)
    return a, b, "codebook EVP codes (%d)" % len(seen)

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
        if _code_id(c) == code_id:
            return _code_label(c) or code_id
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
                sentiment = _txt(q.get("sentiment")).lower()
                if flag == "match" or sentiment.startswith("pos"):
                    row["positive"].add(pid)
                elif flag == "gap" or sentiment.startswith("neg") \
                        or code_dim.get(code) == "pain":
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
        best = min(own, key=lambda q: len(str(q.get("quote") or "")))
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
    meta_by_id = {_code_id(c): c for c in _codebook_codes(codebook)}
    evp_rows = [["EVP", "Side", "Evidence (people)",
                 "Experience (+ / − mentions)", "Objectives"]]
    for side, codes in (("Promise", card_a), ("Value", card_b)):
        for code in codes:
            rows_q = [q for q in clean
                      if code in {_txt(c) for c in q.get("codes") or []}]
            people = {_pid(q) for q in rows_q
                      if _pid(q) and _pid(q) != UNMAPPED}
            # Promise vs experience: sentiment / evp flag on the
            # coded quotes is the experience read; objectives come
            # from the codebook row + the quotes themselves.
            pos = sum(1 for q in rows_q
                      if _txt(q.get("sentiment")).lower().startswith("pos")
                      or _txt(q.get("evp")).lower() == "match")
            neg = sum(1 for q in rows_q
                      if _txt(q.get("sentiment")).lower().startswith("neg")
                      or _txt(q.get("evp")).lower() == "gap")
            mixed = sum(1 for q in rows_q
                        if _txt(q.get("sentiment")).lower()
                        .startswith("mix"))
            coded = any(_txt(q.get("sentiment")) or _txt(q.get("evp"))
                        for q in rows_q)
            objectives = sorted(
                set(_code_objectives(meta_by_id.get(code, {})))
                | {o for q in rows_q
                   for o in _code_objectives(q)})
            evp_rows.append([
                _code_name(codebook, code), side,
                _fmt_share(len(people), mapped)
                + (" — GAP: no evidence" if not people else ""),
                (("%d / %d" % (pos, neg))
                 + (" (+%d mixed)" % mixed if mixed else ""))
                if coded else "sentiment not coded",
                ", ".join(objectives) or "—"])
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
        # Findings-first: one slide per top topic — conclusion,
        # evidence summary, interpretation, one short proof quote.
        "culture_evidence": [{
            "headline": "%s — %s" % (r["topic"], r["share"]),
            "finding": "%s is a leading coded topic (%s)."
                       % (r["topic"], r["share"]),
            "evidence_summary": "%d mentions · %s · groups: %s"
                                % (r["mentions"], r["share"],
                                   ", ".join(r["groups"]) or "—"),
            "interpretation": ("Raised across groups — treat as a "
                               "shared pattern."
                               if len(r["groups"]) > 1 else
                               "Raised in one group — treat as "
                               "group-specific."),
            "implication": "", "recommendation": "",
            "quote": next((str(q.get("quote") or "") for q in
                           sorted(clean, key=lambda q: len(
                               str(q.get("quote") or "")))
                           if r["code"] in {_txt(c) for c in
                                            q.get("codes") or []}),
                          ""),
            "n": r["n_people"], "total": mapped,
            "source": "coded_quotes.json", "rows": []}
            for r in freq[:4]],
        "personas": persona_slides,
        "evp_gap": ({"headline": "EVP gap — promised vs felt",
                     "col_widths": [3.6, 1.4, 2.4, 2.4, 1.5],
                     "rows": evp_rows,
                     "footnote": "EVP source: %s. Base: %s. "
                                 "Experience = sentiment of coded "
                                 "mentions, not people."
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
                       project_config=None, speaker_map=None,
                       participants=None, review_list=None, brief=None,
                       **kw):
    """Employee Personas PPTX, Myanmar font. office34: when the app
    passes project_config / speaker_map / participants / review_list
    the real-work shape is built; office33 calls (none of those)
    keep the previous design-system deck unchanged."""
    if project_config is not None or speaker_map is not None \
            or participants is not None or review_list is not None:
        return build_realshape_deck(
            personas, quotes, codebook, output_path,
            respondents=respondents, audit_result=audit_result,
            objectives=objectives, theme=theme, font=font,
            project_config=project_config, speaker_map=speaker_map,
            participants=participants, review_list=review_list,
            brief=brief, **kw)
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
            # EVP / Side / Evidence / Experience / Objectives
            doc.add_paragraph(
                "%s (%s): %s · experience %s · objectives %s"
                % tuple((list(row) + ["—"] * 5)[:5]))
    doc.add_heading("What the data cannot answer", level=1)
    for row in cannot_answer(objectives, quotes, codebook,
                             report["mapped"], audit_result):
        doc.add_paragraph(row)
    set_docx_font(doc, font)
    doc.save(str(output_path))
    return str(output_path), report


# ============================================================ real shape
"""Real-work report shape (office34): opening + brief authority,
summary up front, Part 1 situation, Part 2 what the client can do,
closing + appendix, and a per-group Word report.

Everything is driven by project config + coded data passed in —
nothing client-specific is hard-coded. Counts: MENTIONS are coded-
quote counts; PEOPLE come only from the speaker map ("mapped X of
N"); a section/framework/persona with no data is skipped AND
reported, never rendered empty and never invented. Names never
reach output: quotes are tagged role/department + piece + time,
service is long/short only, and a quote containing a participant
name is withheld from display (counted, not edited)."""

# Part 1 section catalogue: (key, title, match words in code
# id/name/family/objective text, journey stage or "")
SECTION_CATALOG = [
    ("joining", "Why people join", ("join", "attract", "apply", "recruit_reason"), "join"),
    ("pride_stay", "Pride and reasons to stay", ("pride", "stay", "belong", "loyal"), "stay_leave"),
    ("leaving", "Leaving triggers", ("leav", "quit", "resign", "turnover", "exit"), "stay_leave"),
    ("culture", "Culture and personification", ("culture", "personif", "atmosphere", "family_feel"), "settle"),
    ("best_worst", "Best and worst day", ("best_day", "worst_day", "best day", "worst day"), "settle"),
    ("support_voice", "Support and voice", ("support", "voice", "speak_up", "listen", "manager_help"), "settle"),
    ("pain_points", "Pain points", ("pain", "barrier", "frustrat", "workload", "pressure"), "settle"),
    ("magic_wand", "Magic wand — one change", ("magic", "wand", "one_change", "wish"), ""),
    ("role_fit", "Role fit", ("role_fit", "fit_role", "job_fit", "right_role"), "settle"),
    ("skills_training", "Skills and training", ("skill", "training", "learn", "onboard", "induction"), "first_month"),
    ("growth_promotion", "Growth and promotion", ("growth", "promot", "career_path", "advance"), "stay_leave"),
    ("aspirations", "Aspirations", ("aspir", "ambition", "future_self", "dream"), "stay_leave"),
    ("competitor", "Competitor comparison — win / lose", ("competitor", "rival", "other_employer", "compare_employer"), "attract"),
    ("evp", "Employer promise (EVP) — recall and offers", ("evp", "promise", "offer_"), "attract"),
    ("values", "Values — lived vs hard", ("value", "behavio"), "settle"),
    ("media", "Media habits and channels", ("media", "channel", "facebook", "tiktok", "viber", "telegram"), "attract"),
    ("job_search", "Job search behaviour", ("job_search", "job search", "look_for_job", "search_job"), "attract"),
    ("fit_advice", "Fit and advice to newcomers", ("advice", "newcomer", "fit_in", "who_fits"), "first_month"),
    ("messages_mgmt", "Messages to management", ("message_mgmt", "to_management", "tell_management", "management_message", "message to management", "messages to management"), ""),
]
JOURNEY_STAGES = [("attract", "Attract"), ("join", "Join"),
                  ("first_month", "First month"), ("settle", "Settle"),
                  ("stay_leave", "Stay / leave")]
_LABELS_MM = {"Opening": "အဖွင့်", "Summary": "အကျဉ်းချုပ်",
              "Part 1 — The situation": "အပိုင်း ၁ — လက်ရှိအခြေအနေ",
              "Part 2 — What you can do": "အပိုင်း ၂ — လုပ်နိုင်တာများ",
              "Closing": "အပိတ်", "Appendix": "နောက်ဆက်တွဲ",
              "Thank you": "ကျေးဇူးတင်ပါတယ်"}


def _as_list(v):
    if v is None:
        return []
    if isinstance(v, (list, tuple)):
        return list(v)
    return [l.strip(" -•\t") for l in str(v).splitlines() if l.strip()]


def _obj_list(objectives):
    out = []
    for i, o in enumerate(_as_list(objectives), 1):
        if isinstance(o, dict):
            text = _txt(o.get("text") or o.get("objective") or o.get("title"))
            oid = _txt(o.get("id")) or "O%d" % i
        else:
            text, oid = _txt(o), "O%d" % i
        if text:
            out.append({"id": oid, "text": text})
    return out


def _dg_list(dg):
    """DG sections from list of dicts, or raw guide text (headings)."""
    if isinstance(dg, list):
        out = []
        for i, s in enumerate(dg, 1):
            if isinstance(s, dict):
                title = _txt(s.get("title") or s.get("section") or s.get("name"))
                qs = [_txt(q.get("text") if isinstance(q, dict) else q)
                      for q in _as_list(s.get("questions"))]
                sid = _txt(s.get("id")) or "DG%d" % i
            else:
                title, qs, sid = _txt(s), [], "DG%d" % i
            if title:
                out.append({"id": sid, "title": title,
                            "questions": [q for q in qs if q]})
        return out
    out, cur = [], None
    for raw in str(dg or "").splitlines():
        line = raw.strip().strip("#* ")
        if not line:
            continue
        if re.match(r"(?i)(section|part)\s*\d|^\d+[\.\)]\s+[A-Z]", line) \
                and len(line) < 90:
            cur = {"id": "DG%d" % (len(out) + 1), "title": line,
                   "questions": []}
            out.append(cur)
        elif cur is not None and line.endswith("?"):
            cur["questions"].append(line)
    return out


def normalize_project_config(config=None, brief=None, objectives=None):
    """One config dict from whatever the app has: explicit config
    wins, brief fields fill gaps. Keys: project, prepared_by, date,
    background, objectives, dg_sections/dg_text, sources{...},
    groups[{group,role,work_stream,date,planned_n,departments}],
    promises, ratings, language, confidentiality, next_steps,
    actions, additional_findings."""
    cfg = dict(config or {})
    brief = brief or {}
    cfg.setdefault("project", _txt(brief.get("project_code")
                                   or brief.get("client_name")))
    cfg.setdefault("background", _txt(brief.get("background")
                                      or brief.get("client_need")))
    cfg.setdefault("method", _txt(brief.get("methodology")
                                  or brief.get("method")))
    objs = objectives if objectives is not None else (
        cfg.get("objectives") or brief.get("objectives")
        or brief.get("research_questions"))
    cfg["objectives"] = _obj_list(objs)
    cfg["dg_sections"] = _dg_list(cfg.get("dg_sections")
                                  or cfg.get("dg_text")
                                  or brief.get("discussion_guide"))
    cfg["promises"] = [_txt(p.get("text") if isinstance(p, dict) else p)
                       for p in _as_list(cfg.get("promises")
                                         or cfg.get("proposal_promises")
                                         or brief.get("deliverables"))]
    cfg["promises"] = [p for p in cfg["promises"] if p]
    cfg["sources"] = cfg.get("sources") or {}
    cfg["groups"] = [g for g in (cfg.get("groups") or [])
                     if isinstance(g, dict)]
    cfg["language"] = _txt(cfg.get("language") or "en").lower()
    return cfg


def _service_band(row):
    """Service long/short only — never years in output."""
    v = _txt((row or {}).get("service") or (row or {}).get("service_band")
             or (row or {}).get("tenure")).lower()
    if "long" in v:
        return "long service"
    if "short" in v or "new" in v:
        return "short service"
    m = re.search(r"(\d+(?:\.\d+)?)\s*(year|yr)", v)
    if m:
        return "long service" if float(m.group(1)) >= 2 else "short service"
    m = re.search(r"(\d+)\s*(month|mo)", v)
    if m:
        return "long service" if int(m.group(1)) >= 24 else "short service"
    return ""


def _participant_rows(participants, respondents):
    rows = participants or respondents or []
    out = []
    for r in rows:
        if not isinstance(r, dict):
            continue
        out.append({
            "participant_id": _txt(r.get("participant_id")
                                   or r.get("Participant_ID") or r.get("id")),
            "name": _txt(r.get("name")),  # internal only, stripped later
            "role": _txt(r.get("position") or r.get("role")),
            "department": _txt(r.get("department") or r.get("dept")),
            "group": _txt(r.get("fgd") or r.get("group") or r.get("session")),
            "work_stream": _txt(r.get("work_stream") or r.get("stream")),
            "level": _txt(r.get("level") or r.get("grade")),
            "service": _service_band(r)})
    return out


def _mapped_people(speaker_map, participants, audit_result, personas):
    """(mapped_ids, total_n, source). People counts come from the
    speaker map when one is supplied; audit/persona members are the
    stated fallback, never silently mixed."""
    total = len(participants) or (audit_result or {}).get(
        "base", {}).get("total_n") or 0
    if speaker_map:
        mapped = {_txt(m.get("participant_id"))
                  for m in speaker_map if isinstance(m, dict)
                  and _txt(m.get("participant_id"))
                  and _txt(m.get("participant_id")) != UNMAPPED
                  and _txt(m.get("confidence")).lower() in ("", "sure", "high")}
        if mapped:
            return mapped, max(total, len(mapped)), "speaker map"
    base = (audit_result or {}).get("base", {}) or {}
    members = {_txt(m) for p in personas or []
               for m in (p.get("members") or []) if _txt(m)}
    if members:
        return members, max(total, len(members)), "persona members (audit)"
    if base.get("mapped_x"):
        return set(), max(total, base["mapped_x"]), "audit base"
    return set(), total, "none"


def _code_meta(codebook):
    meta = {}
    for c in _codebook_codes(codebook):
        cid = _txt(c.get("id") or c.get("code"))
        if cid:
            meta[cid] = {
                "name": _code_label(c) or cid,
                "family": _txt(c.get("family") or c.get("dimension")),
                "objective": ", ".join(_code_objectives(c)),
                "objectives": _code_objectives(c),
                "dg": _txt(c.get("dg") or c.get("dg_section")
                           or c.get("guide_question")),
                "section": _txt(c.get("section") or c.get("report_section"))}
    return meta


def _section_of_code(cid, meta):
    m = meta.get(cid, {})
    if m.get("section"):
        for key, _t, _w, _j in SECTION_CATALOG:
            if m["section"].lower() == key:
                return key
    hay = (cid + " " + m.get("name", "") + " "
           + m.get("family", "")).lower()
    for key, _t, words, _j in SECTION_CATALOG:
        if any(w in hay for w in words):
            return key
    return ""


def _sentiment(q, meta):
    s = _txt(q.get("sentiment")).lower()
    if s.startswith("pos"):
        return "positive"
    if s.startswith("neg"):
        return "negative"
    if s.startswith("mix"):
        return "mixed"
    flag = _txt(q.get("evp")).lower()
    if flag == "match":
        return "positive"
    if flag == "gap":
        return "negative"
    for c in q.get("codes") or []:
        fam = meta.get(_txt(c), {}).get("family", "").lower()
        if "pain" in fam or "barrier" in fam:
            return "negative"
    return "neutral"


def _enrich_quotes(quotes, participants, meta, names):
    by_id = {p["participant_id"]: p for p in participants
             if p["participant_id"]}
    out = []
    for q in quotes or []:
        if not isinstance(q, dict) or not _is_clean(q):
            continue
        text = str(q.get("quote") or q.get("verbatim") or "")
        if not text.strip():
            continue
        pid = _pid(q)
        person = by_id.get(pid, {})
        codes = [_txt(c) for c in (q.get("codes") or []) if _txt(c)]
        row = {
            "quote": text, "gist": _txt(q.get("gist")),
            "participant_id": pid,
            "speaker": _txt(q.get("speaker") or q.get("speaker_label")),
            "piece": _txt(q.get("chunk_file") or q.get("piece")
                          or q.get("source")),
            "time": _txt(q.get("timestamp") or q.get("time")),
            "group": _txt(q.get("fgd") or q.get("group"))
                     or person.get("group", ""),
            "role": _txt(q.get("position") or q.get("role"))
                    or person.get("role", ""),
            "department": _txt(q.get("department"))
                          or person.get("department", ""),
            "work_stream": _txt(q.get("work_stream"))
                           or person.get("work_stream", ""),
            "level": _txt(q.get("level")) or person.get("level", ""),
            "service": _service_band(q) or person.get("service", ""),
            "codes": codes,
            "objectives": [_txt(o) for o in _as_list(
                q.get("objectives") or q.get("objective")) if _txt(o)],
            "sections": sorted({_section_of_code(c, meta) for c in codes}
                               - {""}),
            "sentiment": _sentiment(q, meta),
            "dg": _txt(q.get("dg") or q.get("dg_section")),
            "name_in_quote": any(n and n.lower() in text.lower()
                                 for n in names)}
        out.append(row)
    return out


def _quote_tag(q):
    tag = ", ".join(p for p in (q.get("role"), q.get("department"),
                                q.get("service")) if p) or "Participant"
    src = " · ".join(p for p in (q.get("group"), q.get("piece"),
                                 q.get("time")) if p)
    return tag + (" · " + src if src else "")


def _pick_quotes(rows, limit=3):
    """Display quotes: verbatim, name-free, spread across groups."""
    usable = [q for q in rows if not q["name_in_quote"]]
    # Findings-first: ONE short verbatim proof — shortest usable
    # quote first, verbatim, never truncated.
    usable.sort(key=lambda q: (len(q["quote"]), q["piece"], q["time"]))
    picked, seen_groups = [], set()
    for q in usable:
        if q["group"] not in seen_groups:
            picked.append(q)
            seen_groups.add(q["group"])
        if len(picked) >= limit:
            return picked
    for q in usable:
        if q not in picked:
            picked.append(q)
        if len(picked) >= limit:
            break
    return picked


def mentions_table(quotes, codebook, groups_total):
    """Most-discussed topics. Counts are MENTIONS (coded quotes);
    share is share of mentions, labelled as such — never a
    population %. Positive/negative are mention counts too."""
    meta = _code_meta(codebook)
    total_mentions = sum(len(q["codes"]) for q in quotes)
    by_code = {}
    for q in quotes:
        for code in q["codes"]:
            r = by_code.setdefault(code, {"code": code,
                "topic": meta.get(code, {}).get("name", code),
                "mentions": 0, "positive": 0, "negative": 0,
                "groups": set()})
            r["mentions"] += 1
            if q["sentiment"] in ("positive", "negative"):
                r[q["sentiment"]] += 1
            if q["group"]:
                r["groups"].add(q["group"])
    rows = []
    for r in sorted(by_code.values(),
                    key=lambda r: (-r["mentions"], r["topic"])):
        rows.append({**r, "groups": sorted(r["groups"]),
                     "share_of_mentions": (round(100.0 * r["mentions"]
                                                 / total_mentions)
                                           if total_mentions else 0),
                     "groups_raised": "%d of %d" % (len(r["groups"]),
                                                    groups_total)})
    return rows, total_mentions


def _dg_link(rows, codes, meta, dg_sections):
    """Guide-question link: explicit code/quote DG mapping first,
    else DG section whose title shares words with the topic."""
    refs = []
    for c in codes:
        if meta.get(c, {}).get("dg"):
            refs.append(meta[c]["dg"])
    for q in rows:
        if q.get("dg"):
            refs.append(q["dg"])
    titles = {d["id"].lower(): d for d in dg_sections}
    for ref in refs:
        d = titles.get(ref.lower())
        if d:
            return "%s — %s" % (d["id"], d["title"])
        return ref
    words = set()
    for c in codes:
        words |= {w for w in re.findall(r"[a-z]{4,}",
                  (meta.get(c, {}).get("name", "") + " " + c).lower())}
    best, best_n = None, 0
    for d in dg_sections:
        n = len(words & set(re.findall(r"[a-z]{4,}", d["title"].lower())))
        if n > best_n:
            best, best_n = d, n
    return ("%s — %s" % (best["id"], best["title"])) if best else ""


def _finding(rows, codes, meta, dg_sections, groups_total, label):
    """One findings-first slide spec (owner 2026-12-12): headline
    conclusion from counts, evidence summary (mentions, groups,
    sentiment pattern), interpretation from the counted pattern
    only, ONE short verbatim quote as proof. Implication /
    recommendation are left for config/analysis text — never
    invented from counts. No claim beyond the coded data."""
    if not rows:
        return None
    counts = Counter(c for q in rows for c in q["codes"] if c in codes)
    top = counts.most_common(5)
    if not top:
        return None
    groups = sorted({q["group"] for q in rows if q["group"]})
    pos = sum(1 for q in rows if q["sentiment"] == "positive")
    neg = sum(1 for q in rows if q["sentiment"] == "negative")
    top_name = meta.get(top[0][0], {}).get("name", top[0][0])
    headline = "%s leads %s — %d mentions, raised in %d of %d groups" % (
        top_name, label, sum(counts.values()), len(groups), groups_total)
    keywords = []
    for code, n in top:
        gists = [q["gist"] for q in rows
                 if code in q["codes"] and q["gist"]]
        keywords.append({"keyword": meta.get(code, {}).get("name", code),
                         "mentions": n,
                         "detail": gists[0] if gists else
                         "%d mentions" % n})
    pads = [{"keyword": "Positive mentions", "mentions": pos,
             "detail": "%d positive / %d negative mentions" % (pos, neg)},
            {"keyword": "Groups raised", "mentions": len(groups),
             "detail": "%d of %d groups" % (len(groups), groups_total)}]
    for pad in pads:  # pad to 3 blocks from counts, still data only
        if len(keywords) >= 3:
            break
        keywords.append(pad)
    return {"headline": headline, "keywords": keywords[:5],
            "finding": headline,
            "evidence_summary": "%d mentions · raised in %d of %d "
                                "groups · %d positive / %d negative "
                                "mentions" % (sum(counts.values()),
                                              len(groups),
                                              groups_total, pos, neg),
            "interpretation": ("Pattern is broad across groups."
                               if len(groups) > 1 else
                               "Pattern is concentrated in one "
                               "group — read as group-specific, "
                               "not company-wide."),
            "implication": "", "recommendation": "",
            "quotes": [{"quote": q["quote"], "tag": _quote_tag(q)}
                       for q in _pick_quotes(rows, 1)],
            "groups_raised": "Groups raised: %s (%d of %d)"
                             % (", ".join(groups) or "—", len(groups),
                                groups_total),
            "mentions": sum(counts.values()), "positive": pos,
            "negative": neg,
            "dg_link": _dg_link(rows, [c for c, _n in top], meta,
                                dg_sections)}


def _section_rows(quotes, key):
    return [q for q in quotes if key in q["sections"]]


def _journey(quotes, meta, dg_sections, groups_total):
    stages = []
    for stage, label in JOURNEY_STAGES:
        keys = [k for k, _t, _w, j in SECTION_CATALOG if j == stage]
        rows = [q for q in quotes
                if set(q["sections"]) & set(keys)]
        if not rows:
            stages.append({"stage": label, "helps": [], "hurts": [],
                           "mentions": 0})
            continue
        helps = Counter(meta.get(c, {}).get("name", c) for q in rows
                        if q["sentiment"] == "positive" for c in q["codes"]
                        if _section_of_code(c, meta) in keys)
        hurts = Counter(meta.get(c, {}).get("name", c) for q in rows
                        if q["sentiment"] == "negative" for c in q["codes"]
                        if _section_of_code(c, meta) in keys)
        stages.append({"stage": label,
                       "helps": ["%s (%d mentions)" % kv
                                 for kv in helps.most_common(2)],
                       "hurts": ["%s (%d mentions)" % kv
                                 for kv in hurts.most_common(2)],
                       "mentions": len(rows)})
    return stages


def _persona_blocks(persona, quotes, participants, meta, mapped_total):
    """5-block persona card data from member quotes only."""
    members = {_txt(m) for m in persona.get("members") or [] if _txt(m)}
    own = [q for q in quotes if q["participant_id"] in members]
    by_id = {p["participant_id"]: p for p in participants}
    people = [by_id[m] for m in members if m in by_id]

    def topics(keys, sentiment=None, limit=3):
        c = Counter()
        for q in own:
            if sentiment and q["sentiment"] != sentiment:
                continue
            for code in q["codes"]:
                if keys is None or _section_of_code(code, meta) in keys:
                    c[meta.get(code, {}).get("name", code)] += 1
        return ["%s (%d mentions)" % kv for kv in c.most_common(limit)]

    def field(name, fallback):
        v = persona.get(name)
        items = [_txt(x) for x in _as_list(v) if _txt(x)]
        return items or fallback

    about = _pick_quotes(own, 1)
    where = Counter("%s · %s" % (p["role"] or "Role not stated",
                                 p["department"] or "Department not stated")
                    for p in people)
    return {
        "name": _txt(persona.get("name")) or "Persona",
        "members": len(members), "mapped_total": mapped_total,
        "quotes_n": len(own), "quotes_total": len(quotes),
        "snapshot": field("snapshot", topics(None, limit=3)),
        "about_me": ('"%s" — %s' % (about[0]["quote"],
                                    _quote_tag(about[0])))
                    if about else "",
        "motivations": field("motivations",
                             topics({"joining", "pride_stay", "aspirations"})),
        "pain_points": field("pain_points",
                             topics({"pain_points", "leaving"}, "negative")),
        "career": field("career_expectations",
                        topics({"growth_promotion", "skills_training",
                                "role_fit"})),
        "media": field("media_habits", topics({"media", "job_search"})),
        "who": field("who", ["%s (%d people)" % kv
                             for kv in where.most_common(3)]),
        "needs": field("needs", topics({"support_voice", "skills_training"})),
        "wants": field("wants", topics({"magic_wand", "aspirations"})),
        "worries": field("worries", topics({"leaving"}, "negative")),
        "hopes": field("hopes", topics({"aspirations", "growth_promotion"},
                                       "positive")),
        "how_to_manage": field("how_to_manage",
                               topics({"support_voice", "messages_mgmt"})),
        "how_to_recruit": field("how_to_recruit",
                                topics({"joining", "media", "job_search"})),
        "where_found": ["%s (%d people)" % kv
                        for kv in where.most_common(4)],
        "groups": sorted({p["group"] for p in people if p["group"]}),
        "service": sorted({p["service"] for p in people if p["service"]}),
        "quotes": [{"quote": q["quote"], "tag": _quote_tag(q)}
                   for q in _pick_quotes(own, 1)],
        "empty": not own}


def _evp_analysis(quotes, codebook, config, groups):
    """Offers one by one: believed (positive mentions), example
    quote, gap (negative mentions); offers×groups grid in mentions;
    most-true / biggest-gap; missing offers + wording flags."""
    card_a, card_b, reason = resolve_evp_cards(config, codebook)
    meta = _code_meta(codebook)
    offers = []
    for side, codes in (("Promise", card_a), ("Value", card_b)):
        for code in codes:
            rows = [q for q in quotes if code in q["codes"]]
            pos = [q for q in rows if q["sentiment"] == "positive"]
            neg = [q for q in rows if q["sentiment"] == "negative"]
            mixed = [q for q in rows if q["sentiment"] == "mixed"]
            objectives = sorted(
                set(meta.get(code, {}).get("objectives") or [])
                | {o for q in rows for o in q.get("objectives") or []})
            ex = _pick_quotes(pos or rows, 1)
            offers.append({
                "code": code, "side": side,
                "offer": meta.get(code, {}).get("name", code),
                "mentions": len(rows), "believed": len(pos),
                "gap": len(neg), "mixed": len(mixed),
                "experience_positive": len(pos),
                "experience_negative": len(neg),
                "objectives": objectives,
                "example": ('"%s" — %s' % (ex[0]["quote"],
                                           _quote_tag(ex[0])))
                           if ex else "",
                "by_group": {g: sum(1 for q in rows if q["group"] == g)
                             for g in groups},
                "wording": [q["gist"] for q in rows
                            if "word" in q["gist"].lower()][:2]})
    heard = [o for o in offers if o["mentions"]]
    return {"offers": offers, "reason": reason,
            "most_true": max(heard, key=lambda o: o["believed"],
                             default=None),
            "biggest_gap": max(heard, key=lambda o: o["gap"],
                               default=None),
            "missing": [o["offer"] for o in offers if not o["mentions"]]}


def _gap_map(evp):
    keep = [o["offer"] for o in evp["offers"]
            if o["believed"] > o["gap"] and o["mentions"]]
    fix = [o["offer"] for o in evp["offers"]
           if o["gap"] >= o["believed"] and o["mentions"]]
    stop = [o["offer"] for o in evp["offers"] if not o["mentions"]]
    return {"keep": keep, "fix": fix, "stop": stop}


def _action_plan(quotes, meta, evp, config):
    """Staged plan from config actions when supplied; otherwise
    staged from the strongest gap/pain evidence — each action
    names its evidence, nothing is free-floating advice."""
    given = config.get("actions") or {}
    if isinstance(given, dict) and any(given.values()):
        return {k: [_txt(x) for x in _as_list(given.get(k)) if _txt(x)]
                for k in ("now", "next", "later")}
    pain = Counter(meta.get(c, {}).get("name", c) for q in quotes
                   if q["sentiment"] == "negative" for c in q["codes"]
                   if _section_of_code(c, meta) in
                   ("pain_points", "leaving", "support_voice"))
    gaps = sorted((o for o in evp["offers"] if o["gap"]),
                  key=lambda o: -o["gap"])
    now = ["Fix the promise gap on %s (%d negative mentions) — "
           "check what was promised against daily experience"
           % (o["offer"], o["gap"]) for o in gaps[:2]]
    now += ["Address %s (%d negative mentions) with the teams "
            "who raised it" % kv for kv in pain.most_common(2)]
    nxt = ["Re-test wording for %s with employees before reuse"
           % o["offer"] for o in evp["offers"] if o["wording"]][:2]
    nxt += ["Build recruitment proof from the most-believed offer"
            + (": %s (%d positive mentions)"
               % (evp["most_true"]["offer"], evp["most_true"]["believed"])
               if evp["most_true"] else "")]
    later = ["Re-run this read after changes; compare mentions by "
             "group, not population %"]
    if evp["missing"]:
        later.append("Decide on unheard offers (%s): launch properly "
                     "or drop from the promise"
                     % ", ".join(evp["missing"][:3]))
    return {"now": now or ["No gap evidence — confirm priorities "
                           "with management before acting"],
            "next": nxt, "later": later}


def _ratings_rows(config, audit_result):
    rows = []
    raw = config.get("ratings") or (audit_result or {}).get("rating_stats")
    if isinstance(raw, dict):
        raw = [{"item": k, **(v if isinstance(v, dict) else {"mean": v})}
               for k, v in raw.items()]
    for r in raw or []:
        if isinstance(r, dict) and _txt(r.get("item") or r.get("name")):
            rows.append([_txt(r.get("item") or r.get("name")),
                         _txt(r.get("group") or "All"),
                         _txt(r.get("mean")), _txt(r.get("scale") or "5"),
                         _txt(r.get("base") or r.get("n"))])
    return rows


def build_realshape_content(personas, quotes, codebook, respondents=None,
                            audit_result=None, objectives=None,
                            project_config=None, brief=None,
                            speaker_map=None, participants=None,
                            review_list=None, title="Employee Personas",
                            project="", date="", subtitle="",
                            recommendations=None, config=None):
    """Full real-work shape as slide specs + report dict.
    Returns (content, report); content['slides'] is render-ready,
    report lists every skipped section/persona/framework."""
    cfg = normalize_project_config(project_config or config, brief,
                                   objectives)
    if project:
        cfg["project"] = project
    if date:
        cfg["date"] = date
    people = _participant_rows(participants, respondents)
    names = [p["name"] for p in people if p["name"]]
    meta = _code_meta(codebook)
    clean = _enrich_quotes(quotes, people, meta, names)
    mapped_ids, total_n, mapped_src = _mapped_people(
        speaker_map, people, audit_result, personas)
    mapped_x = len(mapped_ids) or (audit_result or {}).get(
        "base", {}).get("mapped_x", 0)
    groups = sorted({p["group"] for p in people if p["group"]}
                    | {q["group"] for q in clean if q["group"]})
    g_total = len(groups) or 1
    lang = cfg["language"]

    def L(text):
        return _LABELS_MM.get(text, text) if lang.startswith("m") else text

    slides, refs, skipped = [], {}, []

    def add(kind, section, headline, ref=None, **kw):
        slide = {"kind": kind, "section": L(section),
                 "headline": headline, **kw}
        slides.append(slide)
        if ref:
            refs.setdefault(ref, []).append(len(slides))
        return slide

    def table_slide(section, headline, rows, widths, ref=None,
                    footnote="", takeaway=""):
        return add("table", section, headline, ref=ref, rows=rows,
                   col_widths=widths, footnote=footnote,
                   takeaway=takeaway)

    # ---- A. Opening -------------------------------------------------
    add("cover", "Opening", title, ref="cover",
        subtitle=subtitle or cfg.get("subtitle", ""),
        project=cfg.get("project", ""), prepared_by=cfg.get(
            "prepared_by", "ResearchFlow"), date=cfg.get("date", ""),
        confidentiality=cfg.get("confidentiality",
                                "Confidential — internal use only"))
    add("agenda", "Opening", "Agenda", ref="agenda", items=[
        "Opening — background, method, how to read",
        "Summary — answers first, journey, personas at a glance",
        "Part 1 — The situation (findings by objective, role, group)",
        "Part 2 — What you can do (personas, promise, actions)",
        "Closing — cautions, checklist, limits",
        "Appendix — group one-pagers, sample, guide, ratings"])
    obj_rows = [["#", "Objective (as asked)"]] + [
        [o["id"], o["text"]] for o in cfg["objectives"]]
    table_slide("Opening", "Background and objectives", obj_rows,
                [1.0, 10.3], ref="background",
                takeaway=cfg.get("background") or
                "Background as stated in the brief; objectives below "
                "are answered one by one in the Summary.")
    group_meta = { _txt(g.get("group")): g for g in cfg["groups"]}
    method_rows = [["Group", "Roles", "Work stream", "Date",
                    "Planned N", "Departments"]]
    for g in groups:
        gp = [p for p in people if p["group"] == g]
        gm = group_meta.get(g, {})
        method_rows.append([
            g, _txt(gm.get("role")) or ", ".join(sorted(
                {p["role"] for p in gp if p["role"]})) or "—",
            _txt(gm.get("work_stream")) or ", ".join(sorted(
                {p["work_stream"] for p in gp if p["work_stream"]})) or "—",
            _txt(gm.get("date")) or "—",
            _txt(gm.get("planned_n")) or str(len(gp) or "—"),
            _txt(gm.get("departments")) or ", ".join(sorted(
                {p["department"] for p in gp if p["department"]})) or "—"])
    table_slide("Opening", "Method and sample — who was heard",
                method_rows, [1.5, 2.6, 2.0, 1.3, 1.2, 2.7], ref="method",
                takeaway="Method: %s. People counted from %s: "
                         "mapped %d of %d." % (
                             cfg.get("method") or "qualitative groups",
                             mapped_src, mapped_x, total_n),
                footnote="Roles and departments only — no names. "
                         "Service shown as long/short only.")
    add("bullets", "Opening", "How to read this report", ref="how_to_read",
        bullets=[
            "Qualitative read: counts are MENTIONS in coded quotes, "
            "not population % — share shown is share of mentions.",
            "People are counted only from the speaker map: "
            "mapped %d of %d. Unmapped voices are never put into a "
            "persona." % (mapped_x, total_n),
            "Every finding carries verbatim quotes tagged role / "
            "department + piece + time, and the guide question it "
            "answers.",
            "A topic raised in few groups is a local signal, not a "
            "company-wide fact — groups raised is shown each time.",
            "Sections with no coded data are skipped and listed "
            "under Limits — absence is stated, never filled in."])
    authority = add("table", "Opening",
                    "Brief authority — what was asked, where it is answered",
                    ref="authority", rows=[], col_widths=[1.0, 6.3, 4.0],
                    footnote="")
    who_rows = [["Group", "Roles in the room", "Departments",
                 "Service mix"]] + [[
        g, ", ".join("%s (%d)" % kv for kv in Counter(
            p["role"] or "Role not stated" for p in people
            if p["group"] == g).most_common()),
        ", ".join(sorted({p["department"] for p in people
                          if p["group"] == g and p["department"]})) or "—",
        ", ".join("%s (%d)" % kv for kv in Counter(
            p["service"] or "not stated" for p in people
            if p["group"] == g).most_common())] for g in groups]
    table_slide("Opening", "Brief authority — who was in each group",
                who_rows, [1.5, 4.3, 3.2, 2.3], ref="authority_who",
                footnote="Roles/departments only. Sources: " + (
                    "; ".join("%s: %s" % kv for kv in
                              cfg["sources"].items())
                    or "brief / proposal / guide / transcripts / "
                       "participant list as supplied in project config"))

    # ---- B. Summary up front ---------------------------------------
    add("divider", "Summary", L("Summary"), ref="summary_divider",
        number=1, pillars=["Answers first", "Journey", "Personas"])
    obj_answers = []
    for o in cfg["objectives"]:
        rows = [q for q in clean if o["id"] in q["objectives"]
                or o["text"] in q["objectives"]]
        if not rows:
            codes = [c for c, m in meta.items()
                     if m["objective"] in (o["id"], o["text"])]
            rows = [q for q in clean if set(q["codes"]) & set(codes)]
        if not rows:
            words = {w for w in re.findall(r"[a-z]{4,}", o["text"].lower())}
            codes = [c for c, m in meta.items() if words & set(
                re.findall(r"[a-z]{4,}", (m["name"] + " " + c).lower()))]
            rows = [q for q in clean if set(q["codes"]) & set(codes)]
        top = Counter(meta.get(c, {}).get("name", c)
                      for q in rows for c in q["codes"]).most_common(2)
        obj_answers.append({"objective": o, "rows": rows, "top": top,
                            "groups": sorted({q["group"] for q in rows
                                              if q["group"]})})
    table_slide("Summary", "Executive summary — one answer per objective",
                [["Objective", "Answer from coded evidence",
                  "Mentions / groups"]] + [[
                    "%s. %s" % (a["objective"]["id"], a["objective"]["text"]),
                    ("; ".join("%s (%d mentions)" % kv for kv in a["top"])
                     if a["top"] else
                     "No coded evidence — see What the data cannot answer"),
                    "%d mentions · %d of %d groups" % (
                        len(a["rows"]), len(a["groups"]), g_total)]
                    for a in obj_answers] or
                [["—", "No objectives in project config", "—"]],
                [4.2, 4.6, 2.5], ref="exec_summary",
                footnote="Mentions = coded quotes. People: mapped "
                         "%d of %d (%s)." % (mapped_x, total_n, mapped_src))
    m_rows, total_mentions = mentions_table(clean, codebook, g_total)
    table_slide("Summary", "Most-discussed topics (mentions, not people)",
                [["Topic", "Mentions", "Share of mentions",
                  "Positive / negative mentions", "Groups raised"]] + [[
                    r["topic"], str(r["mentions"]),
                    "%d%% of mentions" % r["share_of_mentions"],
                    "%d / %d" % (r["positive"], r["negative"]),
                    "%s groups" % r["groups_raised"]]
                    for r in m_rows[:10]],
                [4.4, 1.5, 2.0, 2.2, 1.7], ref="mentions",
                footnote="Base: %d coded mentions from %d coded quotes. "
                         "Share is of mentions only — qualitative, "
                         "not a population %%." % (total_mentions,
                                                  len(clean)))
    journey = _journey(clean, meta, cfg["dg_sections"], g_total)
    add("journey", "Summary", "Employee journey — helps and hurts",
        ref="journey", stages=journey,
        footnote="Helps/hurts are positive/negative mentions per stage.")
    persona_cards, skipped_personas = [], []
    for p in personas or []:
        card = _persona_blocks(p, clean, people, meta, mapped_x)
        if card["empty"]:
            skipped_personas.append(
                "%s (0 coded quotes — skipped, not rendered)"
                % card["name"])
        else:
            persona_cards.append(card)
    add("tiles", "Summary", "Personas at a glance", ref="personas_glance",
        tiles=[{"title": c["name"],
                "lines": ["%d of %d mapped people" % (c["members"],
                                                      mapped_x),
                          "; ".join(c["snapshot"][:2]),
                          "Groups: %s" % (", ".join(c["groups"]) or "—")]}
               for c in persona_cards] or
        [{"title": "No persona with coded quotes",
          "lines": ["See Limits — personas need mapped coded quotes."]}],
        footnote="Personas sum to mapped people only (mapped %d of %d)."
                 % (mapped_x, total_n))

    # ---- C. Part 1 — situation --------------------------------------
    add("divider", "Part 1 — The situation", L("Part 1 — The situation"),
        ref="part1_divider", number=2,
        pillars=["By objective", "By section", "By role / group"])
    for a in obj_answers:
        if not a["rows"]:
            skipped.append("Objective %s finding (no coded evidence)"
                           % a["objective"]["id"])
            continue
        codes = {c for q in a["rows"] for c in q["codes"]}
        f = _finding(a["rows"], codes, meta, cfg["dg_sections"],
                     g_total, "objective %s" % a["objective"]["id"])
        if f:
            add("finding", "Part 1 — By objective",
                f["headline"], ref="objective_" + a["objective"]["id"],
                finding=f,
                takeaway="Objective %s: %s" % (a["objective"]["id"],
                                               a["objective"]["text"]))
    evp = _evp_analysis(clean, codebook, cfg, groups)
    section_findings = {}
    for key, sec_title, _w, _j in SECTION_CATALOG:
        rows = _section_rows(clean, key)
        if not rows:
            skipped.append("Part 1 section: %s (no coded data)" % sec_title)
            continue
        codes = {c for q in rows for c in q["codes"]
                 if _section_of_code(c, meta) == key}
        f = _finding(rows, codes, meta, cfg["dg_sections"], g_total,
                     sec_title.lower())
        if f:
            section_findings[key] = f
            add("finding", "Part 1 — " + sec_title, f["headline"],
                ref="section_" + key, finding=f)
        # special tables that belong to a section
        if key == "pain_points":
            levels = sorted({q["level"] for q in rows if q["level"]})
            streams = sorted({q["work_stream"] for q in rows
                              if q["work_stream"]})
            topics = [r["topic"] for r in m_rows
                      if _section_of_code(r["code"], meta) == key][:6]
            if levels and topics:
                table_slide("Part 1 — Pain points",
                            "Pain points by level (mentions)",
                            [["Pain topic"] + levels] + [[
                                t] + [str(sum(1 for q in rows
                                              if q["level"] == lv and t in
                                              [meta.get(c, {}).get("name", c)
                                               for c in q["codes"]]))
                                      for lv in levels]
                                for t in topics],
                            [4.5] + [6.8 / len(levels)] * len(levels),
                            ref="pain_by_level",
                            footnote="Mentions, not people.")
            else:
                skipped.append("Pain by level table (no level data)")
            if streams and topics:
                table_slide("Part 1 — Pain points",
                            "Pain points by work stream (mentions)",
                            [["Pain topic"] + streams] + [[
                                t] + [str(sum(1 for q in rows
                                              if q["work_stream"] == s and t in
                                              [meta.get(c, {}).get("name", c)
                                               for c in q["codes"]]))
                                      for s in streams]
                                for t in topics],
                            [4.5] + [6.8 / len(streams)] * len(streams),
                            ref="pain_by_stream",
                            footnote="Mentions, not people.")
            else:
                skipped.append("Pain by work-stream table (no stream data)")
        if key == "skills_training":
            table_slide("Part 1 — Skills and training",
                        "Skills and training — what is asked for",
                        [["Topic", "Mentions", "Positive / negative",
                          "Groups raised"]] + [[
                            r["topic"], str(r["mentions"]),
                            "%d / %d" % (r["positive"], r["negative"]),
                            r["groups_raised"]] for r in m_rows
                            if _section_of_code(r["code"], meta) == key][:8],
                        [5.0, 1.8, 2.5, 2.0], ref="skills_table",
                        footnote="Mentions from coded quotes.")
        if key == "competitor":
            table_slide("Part 1 — Competitor comparison",
                        "Competitor comparison — where we win / lose",
                        [["Topic", "Win (positive mentions)",
                          "Lose (negative mentions)", "Groups raised"]] + [[
                            r["topic"], str(r["positive"]),
                            str(r["negative"]), r["groups_raised"]]
                            for r in m_rows
                            if _section_of_code(r["code"], meta) == key][:8],
                        [5.0, 2.4, 2.4, 1.5], ref="competitor_table",
                        footnote="Win/lose = sentiment of mentions, "
                                 "not market share.")
        if key == "evp" and evp["offers"]:
            table_slide("Part 1 — Employer promise",
                        "EVP offers one by one — believed, example, gap",
                        [["Offer", "Believed", "Gap", "Example (verbatim)"]]
                        + [[o["offer"], "%d mentions" % o["believed"],
                            "%d mentions" % o["gap"],
                            o["example"] or "No example in coded quotes"]
                           for o in evp["offers"][:7]],
                        [3.2, 1.6, 1.4, 5.1], ref="evp_offers",
                        footnote="EVP source: %s. Believed/gap are "
                                 "mention counts." % evp["reason"])
            table_slide("Part 1 — Employer promise",
                        "Most-true / biggest-gap grid (offers × groups, mentions)",
                        [["Offer"] + groups + ["Total"]] + [[
                            o["offer"]] + [str(o["by_group"].get(g, 0))
                                           for g in groups]
                            + [str(o["mentions"])] for o in evp["offers"]],
                        [4.3] + [5.5 / max(g_total, 1)] * g_total + [1.5],
                        ref="evp_grid",
                        takeaway="Most true: %s. Biggest gap: %s." % (
                            evp["most_true"]["offer"] if evp["most_true"]
                            else "—",
                            evp["biggest_gap"]["offer"]
                            if evp["biggest_gap"] else "—"))
            add("bullets", "Part 1 — Employer promise",
                "EVP recall, missing offers and wording", ref="evp_missing",
                bullets=[
                    "Recall: %d of %d offers were mentioned at all."
                    % (len(evp["offers"]) - len(evp["missing"]),
                       len(evp["offers"])),
                    "Missing (never mentioned): %s"
                    % (", ".join(evp["missing"]) or "none"),
                    "Wording flags: %s" % ("; ".join(
                        "%s — %s" % (o["offer"], "; ".join(o["wording"]))
                        for o in evp["offers"] if o["wording"])
                        or "none in coded gists")])
        if key == "values":
            table_slide("Part 1 — Values",
                        "Values — lived vs hard (mentions)",
                        [["Value", "Lived (positive)", "Hard (negative)",
                          "Groups raised"]] + [[
                            r["topic"], str(r["positive"]),
                            str(r["negative"]), r["groups_raised"]]
                            for r in m_rows
                            if _section_of_code(r["code"], meta) == key][:8],
                        [5.0, 2.2, 2.2, 1.9], ref="values_table",
                        footnote="Mentions, not people.")
    # findings by role / group (slice table)
    roles = sorted({p["role"] for p in people if p["role"]})
    if roles:
        slice_rows = [["Role", "Top topic (mentions)", "Groups"]]
        for role in roles:
            rows = [q for q in clean if q["role"] == role]
            top = Counter(meta.get(c, {}).get("name", c)
                          for q in rows for c in q["codes"]).most_common(1)
            slice_rows.append([role,
                               "%s (%d mentions)" % top[0] if top
                               else "No coded quotes",
                               ", ".join(sorted({q["group"] for q in rows
                                                 if q["group"]})) or "—"])
        table_slide("Part 1 — By role and group",
                    "Findings by role — top topic per role",
                    slice_rows, [3.5, 5.3, 2.5], ref="by_role",
                    footnote="Mentions within each role's coded quotes.")
    else:
        skipped.append("Findings by role (no role data)")
    table_slide("Part 1 — By role and group",
                "Findings by group — top topics per group",
                [["Group", "People (roster)", "Coded quotes",
                  "Top topics (mentions)"]] + [[
                    g, str(sum(1 for p in people if p["group"] == g)),
                    str(sum(1 for q in clean if q["group"] == g)),
                    "; ".join("%s (%d)" % kv for kv in Counter(
                        meta.get(c, {}).get("name", c)
                        for q in clean if q["group"] == g
                        for c in q["codes"]).most_common(3)) or "—"]
                    for g in groups],
                [1.8, 1.8, 1.8, 5.9], ref="by_group",
                footnote="Roster people vs coded quotes — mentions "
                         "are not people.")

    # ---- D. Part 2 — what the client can do -------------------------
    add("divider", "Part 2 — What you can do", L("Part 2 — What you can do"),
        ref="part2_divider", number=3,
        pillars=["Personas", "Promise", "Actions"])
    for card in persona_cards:
        add("persona_a", "Part 2 — Persona cards",
            "%s — snapshot" % card["name"],
            ref="persona_" + card["name"], persona=card)
        add("persona_b", "Part 2 — Persona cards",
            "%s — who, needs, how to manage and recruit" % card["name"],
            persona=card)
    if persona_cards and evp["offers"]:
        grid_rows = [["EVP offer"] + [c["name"] for c in persona_cards]]
        member_sets = [{_txt(m) for m in p.get("members") or []}
                       for p in personas or []
                       if any(c["name"] == _txt(p.get("name"))
                              for c in persona_cards)]
        for o in evp["offers"]:
            grid_rows.append([o["offer"]] + [
                str(sum(1 for q in clean if o["code"] in q["codes"]
                        and q["participant_id"] in ms))
                for ms in member_sets])
        table_slide("Part 2 — Promise × persona",
                    "EVP × persona grid (mentions)",
                    grid_rows,
                    [4.3] + [7.0 / max(len(persona_cards), 1)]
                    * len(persona_cards),
                    ref="evp_persona_grid",
                    footnote="Mentions by persona members' coded quotes.")
    else:
        skipped.append("EVP × persona grid (needs personas + EVP "
                       "offers — %s)" % evp["reason"])
    if persona_cards:
        table_slide("Part 2 — Recruitment",
                    "Recruitment message per persona",
                    [["Persona", "Message (from their top joining topic)",
                      "Proof (verbatim)", "Channel"]] + [[
                        c["name"],
                        (c["motivations"][0] if c["motivations"]
                         else "No joining evidence"),
                        ('"%s" — %s' % (c["quotes"][0]["quote"],
                                        c["quotes"][0]["tag"]))
                        if c["quotes"] else "—",
                        "; ".join(c["media"][:2]) or
                        "Channel not in coded data"]
                        for c in persona_cards],
                    [2.4, 3.4, 3.8, 1.7], ref="recruitment",
                    footnote="Message/proof/channel all trace to coded "
                             "quotes; missing channel is stated.")
    gap = _gap_map(evp)
    if evp["offers"]:
        add("tiles", "Part 2 — Gap map",
            "Gap map — promise vs experience: keep / fix / stop",
            ref="gap_map", tiles=[
                {"title": "KEEP", "lines": gap["keep"] or ["—"]},
                {"title": "FIX", "lines": gap["fix"] or ["—"]},
                {"title": "STOP / DECIDE", "lines": gap["stop"] or ["—"]}],
            footnote="Keep = believed more than gap; fix = gap at or "
                     "above believed; stop/decide = never mentioned.")
    else:
        skipped.append("Gap map (no EVP offers — %s)" % evp["reason"])
    plan = _action_plan(clean, meta, evp, cfg)
    if recommendations:
        plan["next"] = list(recommendations) + plan["next"]
    add("tiles", "Part 2 — Action plan", "Staged action plan",
        ref="action_plan", tiles=[
            {"title": "NOW", "lines": plan["now"]},
            {"title": "NEXT", "lines": plan["next"]},
            {"title": "LATER", "lines": plan["later"]}],
        footnote="Each action names its evidence count.")
    frameworks_used = ["Employee journey", "Most-discussed topics",
                       "Persona cards"]
    if evp["offers"]:
        frameworks_used += ["EVP offers × groups grid", "Gap map"]
    else:
        skipped.append("Framework: EVP grid / gap map (%s)"
                           % evp["reason"])
    if not any(s["mentions"] for s in journey):
        skipped.append("Framework: employee journey (no stage data)")

    # ---- E. Closing --------------------------------------------------
    add("divider", "Closing", L("Closing"), ref="closing_divider",
        number=4, pillars=["Additional", "Cautions", "Checklist"])
    additional = [_txt(x) for x in _as_list(cfg.get("additional_findings"))
                  if _txt(x)]
    orphan = Counter(meta.get(c, {}).get("name", c) for q in clean
                     if not q["sections"] and not q["objectives"]
                     for c in q["codes"])
    additional += ["%s — %d mentions outside brief objectives/sections"
                   % kv for kv in orphan.most_common(5)]
    add("bullets", "Closing",
        "Additional findings (outside the brief — labelled as such)",
        ref="additional",
        bullets=additional or ["None — every coded topic sits inside "
                               "the brief objectives/sections."])
    review_rows = [r for r in (review_list or []) if isinstance(r, dict)]
    add("bullets", "Closing", "Cautions — read before acting",
        ref="cautions", bullets=[
            "Qualitative groups: mentions show what was talked "
            "about, not how many employees in total hold a view.",
            "People base is mapped %d of %d (%s); unmapped voices "
            "are excluded from personas." % (mapped_x, total_n, mapped_src),
            "Quotes withheld from display because a name appears "
            "in the verbatim text: %d (counted, never edited)."
            % sum(1 for q in clean if q["name_in_quote"]),
            "Uncertain spots awaiting listen-check (review list): "
            "%d item(s)." % len(review_rows),
            "Small groups: a topic in 1 of %d groups is a local "
            "signal until checked wider." % g_total])
    cannot = []
    for a in obj_answers:
        if not a["rows"]:
            cannot.append("Objective %s has no coded evidence: %s"
                          % (a["objective"]["id"], a["objective"]["text"]))
    cannot += ["EVP offer never mentioned: %s" % o for o in evp["missing"]]
    dg_covered = {q["dg"] for q in clean if q["dg"]}
    for d in cfg["dg_sections"]:
        if d["id"] not in dg_covered and not any(
                d["title"].lower() in (f.get("dg_link") or "").lower()
                for f in section_findings.values()):
            cannot.append("Guide section with no linked coded quotes: "
                          "%s — %s" % (d["id"], d["title"]))
    if total_n and mapped_x < total_n:
        cannot.append("%d of %d people are unmapped — their views "
                      "cannot be placed in personas."
                      % (total_n - mapped_x, total_n))
    add("bullets", "Closing", "What the data cannot answer",
        ref="cannot_answer",
        bullets=cannot or ["No gaps found — every objective, offer "
                           "and guide section has coded evidence."])
    checklist_slide = add("table", "Closing",
                          "Proposal-promise checklist — promised → where",
                          ref="checklist", rows=[],
                          col_widths=[6.8, 4.5], footnote="")
    add("bullets", "Closing", "Limits and next steps", ref="limits",
        bullets=([_txt(x) for x in _as_list(cfg.get("next_steps"))
                  if _txt(x)] or
                 ["Confirm priorities from the staged action plan.",
                  "Listen-check the %d review-list item(s) before "
                  "quoting those spots." % len(review_rows),
                  "Re-run after changes and compare mentions by group."])
        + ["Skipped (no data, not rendered): %s"
           % ("; ".join(skipped) if skipped else "nothing")])
    add("closing", "Closing", L("Thank you"), ref="thank_you",
        subtitle=cfg.get("project", ""),
        prepared_by=cfg.get("prepared_by", "ResearchFlow"),
        date=cfg.get("date", ""))

    # ---- Appendix -----------------------------------------------------
    add("divider", "Appendix", L("Appendix"), ref="appendix_divider",
        number=5, pillars=["Groups", "Sample", "Guide"])
    for g in groups:
        gp = [p for p in people if p["group"] == g]
        gq = [q for q in clean if q["group"] == g]
        top = Counter(meta.get(c, {}).get("name", c)
                      for q in gq for c in q["codes"]).most_common(4)
        ex = _pick_quotes(gq, 1)
        add("bullets", "Appendix — Group one-pager",
            "%s — one-pager" % g, ref="group_" + g, bullets=[
                "People on roster: %d · coded quotes: %d · roles: %s"
                % (len(gp), len(gq), ", ".join(sorted(
                    {p["role"] for p in gp if p["role"]})) or "—"),
                "Departments: %s" % (", ".join(sorted(
                    {p["department"] for p in gp if p["department"]}))
                    or "—"),
                "Top topics: %s" % ("; ".join(
                    "%s (%d mentions)" % kv for kv in top) or "—"),
                ('Verbatim: "%s" — %s' % (ex[0]["quote"],
                                          _quote_tag(ex[0])))
                if ex else "No displayable verbatim quote."])
    table_slide("Appendix", "Sample detail (roles/departments only)",
                [["Group", "Role", "Department", "Work stream",
                  "Service"]] + [[p["group"], p["role"], p["department"],
                                  p["work_stream"], p["service"]]
                                 for p in people[:24]],
                [1.6, 2.8, 2.8, 2.3, 1.8], ref="sample_detail",
                footnote="No names. Service long/short only. "
                         "Mapped %d of %d." % (mapped_x, total_n))
    if cfg["dg_sections"]:
        table_slide("Appendix", "Discussion guide outline",
                    [["Section", "Title", "Questions"]] + [[
                        d["id"], d["title"],
                        " | ".join(d["questions"][:3]) or "—"]
                        for d in cfg["dg_sections"]],
                    [1.4, 3.9, 6.0], ref="dg_outline",
                    footnote="Guide as supplied in project config.")
    else:
        skipped.append("Appendix DG outline (no guide in config)")
    rating_rows = _ratings_rows(cfg, audit_result)
    if rating_rows:
        table_slide("Appendix", "Rating tables (as supplied)",
                    [["Item", "Group", "Mean", "Scale", "Base"]]
                    + rating_rows, [5.0, 2.2, 1.5, 1.3, 1.3],
                    ref="ratings",
                    footnote="Ratings passed through from project "
                             "config/audit; scale and base stated.")
    else:
        skipped.append("Appendix rating tables (no ratings supplied)")
    if review_rows:
        by_status = Counter(_txt(r.get("status") or r.get("type")
                                 or "open") for r in review_rows)
        table_slide("Appendix", "Review-list summary (count only)",
                    [["Status / type", "Items"]] + [[k, str(v)] for k, v
                                                    in by_status.items()],
                    [7.0, 4.3], ref="review_summary",
                    footnote="Count only — uncertain spots are "
                             "listen-checked by the researcher; no "
                             "quote text or names here.")
    else:
        skipped.append("Appendix review-list summary (review list empty)")

    # ---- fill authority + checklist now page refs exist -------------
    def where_for(text, fallback_refs, always_fallback=False):
        words = {w for w in re.findall(r"[a-z]{4,}", text.lower())}
        hits = []
        for key, _t, sec_words, _j in SECTION_CATALOG:
            if any(w.startswith(sw) or sw.startswith(w)
                   for w in words for sw in sec_words if len(sw) > 3):
                hits += refs.get("section_" + key, [])
        # Fallback slides only count when the text actually matches
        # them (or caller guarantees it, e.g. brief objectives) —
        # otherwise an uncovered promise would look covered.
        extra = {"action_plan": {"action", "plan", "recommend"},
                 "personas_glance": {"persona", "personas"},
                 "exec_summary": {"summary", "answer", "answers"}}
        for r in fallback_refs:
            if always_fallback or words & extra.get(r, set()):
                hits += refs.get(r, [])
        return ("Slides " + ", ".join(str(h) for h in sorted(set(hits)))
                ) if hits else "Not covered — no coded evidence"

    authority["rows"] = [["#", "What the client asked",
                          "Where it is answered"]] + [[
        o["id"], o["text"],
        where_for(o["text"], ["exec_summary",
                              "objective_" + o["id"]],
                          always_fallback=True)]
        for o in cfg["objectives"]]
    authority["footnote"] = ("Sources: " + ("; ".join(
        "%s: %s" % kv for kv in cfg["sources"].items()) or
        "brief / proposal / guide / transcripts / participant list "
        "as supplied in project config"))
    promises = cfg["promises"] or [o["text"] for o in cfg["objectives"]]
    checklist = [{"promised": p,
                  "where": where_for(p, ["exec_summary", "action_plan",
                                         "personas_glance"])}
                 for p in promises]
    checklist_slide["rows"] = [["Promised", "Where in this report"]] + [
        [c["promised"], c["where"]] for c in checklist]
    checklist_slide["footnote"] = (
        "Every promise is either located by slide or stated as not "
        "covered — nothing is silently dropped.")

    content = {"meta": {"title": title, "project": cfg.get("project", ""),
                        "date": cfg.get("date", ""),
                        "language": lang},
               "slides": slides, "refs": refs, "config": cfg}
    report = {"skipped_sections": skipped,
              "skipped_personas": skipped_personas,
              "personas_shown": len(persona_cards),
              "mapped": mapped_x, "total": total_n,
              "mapped_source": mapped_src,
              "groups": groups, "coded_quotes": len(clean),
              "total_mentions": total_mentions,
              "slides": len(slides), "checklist": checklist,
              "frameworks_used": frameworks_used,
              "evp_reason": evp["reason"],
              "dg_links": sum(1 for f in section_findings.values()
                              if f.get("dg_link")),
              "name_quotes_withheld": sum(
                  1 for q in clean if q["name_in_quote"])}
    return content, report


# ------------------------------------------------------- PPTX renderer
def _theme_colors(theme):
    try:
        from rf_template_decks import _resolve_theme
        th = _resolve_theme(theme)
        return {k: getattr(th, k) for k in
                ("primary", "primary_mid", "accent", "accent_soft",
                 "takeaway_bg", "ink", "muted", "surface", "border",
                 "white", "heading_font")}
    except Exception:
        return {"primary": "06562C", "primary_mid": "277E3E",
                "accent": "FFC000", "accent_soft": "FFCB4A",
                "takeaway_bg": "FDE8D7", "ink": "0F172A",
                "muted": "475569", "surface": "F2F2F2",
                "border": "D9D9D9", "white": "FFFFFF",
                "heading_font": "Arial"}


def render_realshape_pptx(content, output_path, theme=None,
                          font=MYANMAR_FONT):
    """Render slide specs to 16:9 PPTX with native shapes/tables.
    Self-contained (python-pptx only) so the files/ copy works even
    where the design modules are not deployed beside the app."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    C = _theme_colors(theme)
    W, H, M = 13.333, 7.5, 0.62
    CW = W - 2 * M
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)

    def rgb(h):
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    def slide_new(bg="FFFFFF"):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(C.get(bg, bg))
        return s

    def rect(s, x, y, w, h, fill, rounded=False):
        shp = s.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
            Inches(x), Inches(y), Inches(w), Inches(h))
        if rounded:
            try:
                shp.adjustments[0] = 0.07
            except Exception:
                pass
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(C.get(fill, fill))
        shp.line.fill.background()
        shp.shadow.inherit = False
        return shp

    def txt(s, x, y, w, h, text, size=12, bold=False, color="ink",
            align=PP_ALIGN.LEFT, italic=False, head=False):
        box = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w),
                                   Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        for i, line in enumerate(str(text).split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = line
            p.alignment = align
            p.line_spacing = 1.05
            for run in p.runs:
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.italic = italic
                run.font.name = C["heading_font"] if head else font
                run.font.color.rgb = rgb(C.get(color, color))
        return box

    def header(s, spec, page):
        rect(s, 0, 0, W, 1.28, "primary")
        rect(s, 0, 1.28, W, 0.045, "accent")
        txt(s, M, 0.13, CW - 0.8, 0.3, spec["section"].upper(), 11.5,
            bold=True, color="accent_soft")
        txt(s, M, 0.4, CW - 0.8, 0.85, spec["headline"], 23, bold=True,
            color="white", head=True)
        txt(s, W - 0.85, 0.35, 0.55, 0.4, str(page), 16, bold=True,
            color="accent_soft", align=PP_ALIGN.CENTER)
        meta = content.get("meta", {})
        txt(s, M, H - 0.34, 8.5, 0.25,
            "  |  ".join(p for p in (meta.get("project"),
                                     meta.get("date")) if p),
            8.5, color="muted")
        txt(s, W - M - 3.4, H - 0.34, 3.4, 0.25,
            "Confidential — do not reshare.", 8.5, color="muted",
            italic=True, align=PP_ALIGN.RIGHT)
        return 1.5

    def takeaway(s, y, text):
        if not text:
            return y
        rect(s, M, y, CW, 0.78, "takeaway_bg", rounded=True)
        rect(s, M, y, 0.07, 0.78, "accent")
        txt(s, M + 0.22, y + 0.09, CW - 0.44, 0.62, text, 13,
            bold=True, italic=True)
        return y + 0.92

    def footnote(s, text):
        if text:
            txt(s, M, H - 0.72, CW, 0.36, text, 9.5, color="muted",
                italic=True)

    def table(s, x, y, w, widths, rows):
        rows = [[str(c) for c in r] for r in rows] or [["—"]]
        ncols = max(len(r) for r in rows)
        rows = [r + [""] * (ncols - len(r)) for r in rows]
        widths = (list(widths) + [2.0] * ncols)[:ncols]
        avail = H - 0.85 - y
        est = []
        for r in rows:
            lines = 1
            for c, cw in zip(r, widths):
                lines = max(lines, -(-len(c) // max(8, int(cw * 11))))
            est.append(min(1.15, 0.34 + 0.19 * (lines - 1)))
        scale = min(1.0, avail / max(sum(est), 0.1))
        frame = s.shapes.add_table(len(rows), ncols, Inches(x),
                                   Inches(y), Inches(w),
                                   Inches(sum(est) * scale))
        tbl = frame.table
        total_w = sum(widths)
        for j, cw in enumerate(widths):
            tbl.columns[j].width = Inches(w * cw / total_w)
        size = 10.5 if len(rows) <= 9 else 9.5
        for i, row in enumerate(rows):
            tbl.rows[i].height = Inches(est[i] * scale)
            for j, val in enumerate(row):
                cell = tbl.cell(i, j)
                cell.margin_left = cell.margin_right = Inches(0.07)
                cell.margin_top = cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(
                    C["primary"] if i == 0 else
                    C["surface"] if i % 2 == 0 else C["white"])
                tf = cell.text_frame
                tf.word_wrap = True
                tf.text = val
                for p in tf.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(size)
                        run.font.bold = (i == 0)
                        run.font.name = font
                        run.font.color.rgb = rgb(
                            C["white"] if i == 0 else C["ink"])
        return y + sum(est) * scale

    def blocks(s, x, y, w, items, cols=2, block_h=1.55):
        gap = 0.25
        bw = (w - gap * (cols - 1)) / cols
        for i, (label, lines) in enumerate(items):
            bx = x + (i % cols) * (bw + gap)
            by = y + (i // cols) * (block_h + 0.2)
            rect(s, bx, by, bw, block_h, "surface", rounded=True)
            rect(s, bx, by, bw, 0.06, "accent")
            txt(s, bx + 0.16, by + 0.12, bw - 0.32, 0.28, label.upper(),
                10.5, bold=True, color="primary_mid")
            txt(s, bx + 0.16, by + 0.42, bw - 0.32, block_h - 0.5,
                "\n".join("• " + str(l) for l in lines) or "—", 11)
        rows_n = -(-len(items) // cols)
        return y + rows_n * (block_h + 0.2)

    for page, spec in enumerate(content["slides"], 1):
        kind = spec["kind"]
        if kind in ("cover", "closing"):
            s = slide_new("primary")
            txt(s, M, 0.6, CW, 0.4, (spec.get("project") or "").upper(),
                14, bold=True, color="accent_soft",
                align=PP_ALIGN.CENTER)
            txt(s, M, 1.7, CW, 1.8, spec["headline"].upper(), 38,
                bold=True, color="accent_soft", align=PP_ALIGN.CENTER,
                head=True)
            if spec.get("subtitle"):
                txt(s, M, 3.5, CW, 0.6, spec["subtitle"], 18,
                    italic=True, color="white", align=PP_ALIGN.CENTER)
            rect(s, W / 2 - 0.55, 4.3, 1.1, 0.05, "accent")
            prep = "\n".join(p for p in ("Prepared by",
                                         spec.get("prepared_by"),
                                         spec.get("date")) if p)
            txt(s, M, H - 1.6, 5.0, 1.1, prep, 12.5, italic=True,
                color="accent_soft")
            txt(s, M, H - 0.45, CW, 0.3,
                spec.get("confidentiality",
                         "Confidential — internal use only"),
                9.5, italic=True, color="white", align=PP_ALIGN.CENTER)
        elif kind == "divider":
            s = slide_new("primary")
            rect(s, M, 1.7, 0.09, 2.5, "accent")
            txt(s, M + 0.35, 1.75, CW - 0.4, 0.4,
                "SECTION %s" % spec.get("number", ""), 15, bold=True,
                color="accent_soft")
            txt(s, M + 0.35, 2.15, CW - 0.4, 1.5, spec["headline"], 36,
                bold=True, color="white", head=True)
            txt(s, M + 0.35, 3.95, CW - 0.4, 0.5,
                "   •   ".join(spec.get("pillars") or []), 15,
                color="accent_soft")
            txt(s, W - 0.85, 0.35, 0.55, 0.4, str(page), 16, bold=True,
                color="accent_soft", align=PP_ALIGN.CENTER)
        elif kind == "agenda":
            s = slide_new()
            y = header(s, spec, page)
            for i, item in enumerate(spec.get("items") or [], 1):
                txt(s, M, y, 0.7, 0.5, str(i), 22, bold=True,
                    color="primary_mid", align=PP_ALIGN.CENTER)
                txt(s, M + 0.85, y + 0.08, CW - 0.85, 0.5, item, 16)
                y += 0.78
        elif kind == "bullets":
            s = slide_new()
            y = header(s, spec, page)
            y = takeaway(s, y, spec.get("takeaway", ""))
            for b in spec.get("bullets") or []:
                rect(s, M, y + 0.1, 0.12, 0.12, "accent")
                txt(s, M + 0.35, y, CW - 0.35, 0.95, b, 14)
                y += 0.62 if len(str(b)) < 110 else 0.95
            footnote(s, spec.get("footnote", ""))
        elif kind == "table":
            s = slide_new()
            y = header(s, spec, page)
            y = takeaway(s, y, spec.get("takeaway", ""))
            table(s, M, y, CW, spec.get("col_widths") or [],
                  spec.get("rows") or [])
            footnote(s, spec.get("footnote", ""))
        elif kind == "finding":
            s = slide_new()
            y = header(s, spec, page)
            y = takeaway(s, y, spec.get("takeaway", ""))
            f = spec["finding"]
            kws = f["keywords"]
            gap = 0.22
            bw = (CW - gap * (len(kws) - 1)) / len(kws)
            for i, k in enumerate(kws):
                bx = M + i * (bw + gap)
                rect(s, bx, y, bw, 1.5, "accent_soft", rounded=True)
                txt(s, bx + 0.15, y + 0.12, bw - 0.3, 0.65, k["keyword"],
                    12.5, bold=True)
                txt(s, bx + 0.15, y + 0.78, bw - 0.3, 0.3,
                    "%d mentions" % k["mentions"], 11, bold=True,
                    color="primary")
                txt(s, bx + 0.15, y + 1.05, bw - 0.3, 0.42, k["detail"],
                    9.5, color="muted")
            y += 1.7
            for _label, _key in (("EVIDENCE", "evidence_summary"),
                                 ("INTERPRETATION", "interpretation"),
                                 ("BUSINESS IMPLICATION", "implication"),
                                 ("RECOMMENDATION", "recommendation")):
                if f.get(_key):
                    txt(s, M, y, CW, 0.3,
                        "%s: %s" % (_label, f[_key]), 11.5, bold=True,
                        color="primary_mid")
                    y += 0.34
            for q in f["quotes"][:1]:
                rect(s, M, y, CW, 0.92, "takeaway_bg", rounded=True)
                rect(s, M, y, 0.07, 0.92, "accent")
                txt(s, M + 0.25, y + 0.08, CW - 0.5, 0.5,
                    '"%s"' % q["quote"], 12.5, italic=True)
                txt(s, M + 0.25, y + 0.6, CW - 0.5, 0.26, q["tag"],
                    10, bold=True, color="primary_mid")
                y += 1.04
            txt(s, M, H - 0.72, CW, 0.36,
                "%s  |  Guide: %s" % (f["groups_raised"],
                                       f["dg_link"] or "not mapped"),
                10, bold=True, color="primary_mid")
        elif kind == "tiles":
            s = slide_new()
            y = header(s, spec, page)
            tiles = spec.get("tiles") or []
            gap = 0.3
            tw = (CW - gap * (len(tiles) - 1)) / max(len(tiles), 1)
            for i, t in enumerate(tiles):
                bx = M + i * (tw + gap)
                rect(s, bx, y, tw, 4.55, "surface", rounded=True)
                rect(s, bx, y, tw, 0.62, "primary")
                txt(s, bx + 0.18, y + 0.14, tw - 0.36, 0.4, t["title"],
                    14, bold=True, color="accent_soft")
                txt(s, bx + 0.18, y + 0.82, tw - 0.36, 3.6,
                    "\n".join("• " + str(l) for l in t["lines"]), 12)
            footnote(s, spec.get("footnote", ""))
        elif kind == "journey":
            s = slide_new()
            y = header(s, spec, page)
            stages = spec.get("stages") or []
            gap = 0.22
            bw = (CW - gap * (len(stages) - 1)) / max(len(stages), 1)
            for i, st in enumerate(stages):
                bx = M + i * (bw + gap)
                rect(s, bx, y, bw, 4.55, "surface", rounded=True)
                rect(s, bx, y, bw, 0.62, "primary")
                txt(s, bx + 0.14, y + 0.14, bw - 0.28, 0.4, st["stage"],
                    13, bold=True, color="accent_soft")
                txt(s, bx + 0.14, y + 0.78, bw - 0.28, 0.3, "HELPS",
                    10, bold=True, color="primary_mid")
                txt(s, bx + 0.14, y + 1.08, bw - 0.28, 1.4,
                    "\n".join("• " + h for h in st["helps"]) or "—", 10.5)
                txt(s, bx + 0.14, y + 2.6, bw - 0.28, 0.3, "HURTS",
                    10, bold=True, color="primary_mid")
                txt(s, bx + 0.14, y + 2.9, bw - 0.28, 1.4,
                    "\n".join("• " + h for h in st["hurts"]) or "—", 10.5)
                if i < len(stages) - 1:
                    txt(s, bx + bw - 0.05, y + 2.0, 0.32, 0.4, "›", 22,
                        bold=True, color="primary_mid",
                        align=PP_ALIGN.CENTER)
            footnote(s, spec.get("footnote", ""))
        elif kind in ("persona_a", "persona_b"):
            s = slide_new()
            y = header(s, spec, page)
            c = spec["persona"]
            if kind == "persona_a":
                rect(s, M, y, 4.0, 4.55, "primary", rounded=True)
                txt(s, M + 0.25, y + 0.2, 3.5, 0.35, "SNAPSHOT", 12,
                    bold=True, color="accent_soft")
                txt(s, M + 0.25, y + 0.58, 3.5, 0.9, c["name"], 21,
                    bold=True, color="white", head=True)
                txt(s, M + 0.25, y + 1.55, 3.5, 1.6,
                    "\n".join("• " + str(l) for l in c["snapshot"]),
                    12, color="white")
                txt(s, M + 0.25, y + 3.25, 3.5, 1.1,
                    "%d of %d mapped people · %d of %d coded quotes"
                    % (c["members"], c["mapped_total"], c["quotes_n"],
                       c["quotes_total"]), 11, bold=True,
                    color="accent_soft")
                rx, rw = M + 4.35, CW - 4.35
                blocks(s, rx, y, rw, [
                    ("Motivations / aspirations / values",
                     c["motivations"]),
                    ("Pain points / barriers", c["pain_points"]),
                    ("Career expectations / decision drivers", c["career"]),
                    ("Media habits / channels", c["media"])],
                    cols=2, block_h=1.62)
                if c["about_me"]:
                    rect(s, rx, y + 3.72, rw, 0.83, "takeaway_bg",
                         rounded=True)
                    txt(s, rx + 0.2, y + 3.82, rw - 0.4, 0.65,
                        "About me: " + c["about_me"], 11.5, italic=True)
            else:
                blocks(s, M, y, CW, [
                    ("Who", c["who"]), ("Needs", c["needs"]),
                    ("Wants", c["wants"]), ("Worries", c["worries"]),
                    ("Hopes", c["hopes"]),
                    ("How to manage", c["how_to_manage"]),
                    ("How to recruit", c["how_to_recruit"]),
                    ("Where found", c["where_found"]
                     + (["Service: " + ", ".join(c["service"])]
                        if c["service"] else []))],
                    cols=4, block_h=1.72)
                qy = y + 3.95
                for q in c["quotes"][:1]:
                    rect(s, M, qy, CW, 0.62, "takeaway_bg", rounded=True)
                    txt(s, M + 0.22, qy + 0.08, CW - 0.44, 0.5,
                        '"%s" — %s' % (q["quote"], q["tag"]), 11.5,
                        italic=True)
        else:
            s = slide_new()
            header(s, spec, page)
    prs.save(str(output_path))
    return {"output_path": str(output_path),
            "slides": len(content["slides"])}


def build_realshape_deck(personas, quotes, codebook, output_path,
                         respondents=None, audit_result=None,
                         objectives=None, theme=None, font=MYANMAR_FONT,
                         **kw):
    content, report = build_realshape_content(
        personas, quotes, codebook, respondents, audit_result,
        objectives, **kw)
    result = render_realshape_pptx(content, output_path, theme, font)
    result["persona_report"] = report
    result["content"] = content
    return result


# ------------------------------------------------- per-group Word report
def build_group_docx(group, personas, quotes, codebook, output_path,
                     respondents=None, audit_result=None, objectives=None,
                     project_config=None, brief=None, speaker_map=None,
                     participants=None, review_list=None,
                     title="Group report", font=MYANMAR_FONT):
    """Per-group Word report (3–4 pp): snapshot, what the client
    gains, key findings with quotes, needs/leave triggers, EVP
    check, media/recruitment, actions, key quotes, still missing.
    Same evidence rules; roles/departments only, no names."""
    from docx import Document
    from docx.shared import Pt, RGBColor
    cfg = normalize_project_config(project_config, brief, objectives)
    people = _participant_rows(participants, respondents)
    names = [p["name"] for p in people if p["name"]]
    meta = _code_meta(codebook)
    clean = _enrich_quotes(quotes, people, meta, names)
    gq = [q for q in clean if q["group"] == group]
    gp = [p for p in people if p["group"] == group]
    groups = sorted({p["group"] for p in people if p["group"]}
                    | {q["group"] for q in clean if q["group"]})
    mapped_ids, total_n, mapped_src = _mapped_people(
        speaker_map, people, audit_result, personas)
    evp = _evp_analysis(gq, codebook, cfg, [group])
    doc = Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = Pt(42)
    doc.add_heading(title, level=0)
    doc.add_paragraph("%s · %s · Confidential — internal use only"
                      % (cfg.get("project", ""), cfg.get("date", "")))
    doc.add_heading("1. Snapshot", level=1)
    snap = doc.add_table(rows=1, cols=2)
    snap.style = "Table Grid"
    rows = [("Group", group), ("People on roster", str(len(gp))),
            ("Coded quotes (mentions base)", str(len(gq))),
            ("Roles", ", ".join("%s (%d)" % kv for kv in Counter(
                p["role"] or "Role not stated" for p in gp).most_common())),
            ("Departments", ", ".join(sorted(
                {p["department"] for p in gp if p["department"]})) or "—"),
            ("Work streams", ", ".join(sorted(
                {p["work_stream"] for p in gp if p["work_stream"]})) or "—"),
            ("Service mix", ", ".join("%s (%d)" % kv for kv in Counter(
                p["service"] or "not stated" for p in gp).most_common())),
            ("People base (whole study)",
             "mapped %d of %d (%s)" % (len(mapped_ids), total_n,
                                       mapped_src))]
    snap.rows[0].cells[0].text, snap.rows[0].cells[1].text = rows[0]
    for k, v in rows[1:]:
        cells = snap.add_row().cells
        cells[0].text, cells[1].text = k, v
    doc.add_heading("2. What the client gains from this group", level=1)
    gains = []
    for o in cfg["objectives"]:
        n = sum(1 for q in gq if o["id"] in q["objectives"])
        gains.append("Objective %s (%s): %d coded quotes from this group."
                     % (o["id"], o["text"], n))
    for line in gains or ["No objectives in project config — gains "
                          "cannot be tied to the brief."]:
        doc.add_paragraph(line, style="List Bullet")
    doc.add_heading("3. Key findings", level=1)
    shown = 0
    for key, sec_title, _w, _j in SECTION_CATALOG:
        rows_q = [q for q in gq if key in q["sections"]]
        if not rows_q or shown >= 4:
            continue
        codes = {c for q in rows_q for c in q["codes"]
                 if _section_of_code(c, meta) == key}
        f = _finding(rows_q, codes, meta, cfg["dg_sections"],
                     len(groups) or 1, sec_title.lower())
        if not f:
            continue
        shown += 1
        doc.add_heading(f["headline"], level=2)
        doc.add_paragraph("Keywords: " + "; ".join(
            "%s (%d mentions)" % (k["keyword"], k["mentions"])
            for k in f["keywords"]))
        for q in f["quotes"][:1]:
            doc.add_paragraph('"%s" — %s' % (q["quote"], q["tag"]))
        doc.add_paragraph("%s · Guide: %s" % (
            f["groups_raised"], f["dg_link"] or "not mapped"))
    if not shown:
        doc.add_paragraph("No coded findings for this group yet.")
    doc.add_heading("4. Needs and leave triggers", level=1)
    for label, keys in (("Needs", ("support_voice", "skills_training")),
                        ("Leave triggers", ("leaving", "pain_points"))):
        c = Counter(meta.get(code, {}).get("name", code)
                    for q in gq if set(q["sections"]) & set(keys)
                    for code in q["codes"]
                    if _section_of_code(code, meta) in keys)
        doc.add_paragraph("%s: %s" % (label, "; ".join(
            "%s (%d mentions)" % kv for kv in c.most_common(4))
            or "no coded evidence in this group"))
    doc.add_heading("5. EVP check for this group", level=1)
    if evp["offers"]:
        tbl = doc.add_table(rows=1, cols=4)
        tbl.style = "Table Grid"
        for j, h in enumerate(("Offer", "Believed", "Gap", "Example")):
            tbl.rows[0].cells[j].text = h
        for o in evp["offers"]:
            cells = tbl.add_row().cells
            cells[0].text = o["offer"]
            cells[1].text = "%d mentions" % o["believed"]
            cells[2].text = "%d mentions" % o["gap"]
            cells[3].text = o["example"] or "—"
    else:
        doc.add_paragraph("No EVP offers configured — nothing to check.")
    doc.add_heading("6. Media and recruitment notes", level=1)
    media = Counter(meta.get(code, {}).get("name", code)
                    for q in gq if set(q["sections"])
                    & {"media", "job_search", "joining"}
                    for code in q["codes"])
    doc.add_paragraph("Channels / joining routes mentioned: %s"
                      % ("; ".join("%s (%d mentions)" % kv
                                   for kv in media.most_common(5))
                         or "no coded evidence in this group"))
    doc.add_heading("7. Actions from this group", level=1)
    plan = _action_plan(gq, meta, evp, cfg)
    for stage in ("now", "next", "later"):
        doc.add_paragraph("%s: %s" % (stage.upper(),
                                      " ".join(plan[stage])))
    doc.add_heading("8. Proof quote (verbatim, one only)", level=1)
    for q in _pick_quotes(gq, 1):
        doc.add_paragraph('"%s" — %s' % (q["quote"], _quote_tag(q)))
    doc.add_heading("9. Still missing", level=1)
    _no_data = [t for k, t, _w, _j in SECTION_CATALOG
                if not any(k in q["sections"] for q in gq)]
    missing = (["Sections with no coded data in this group: %s"
                % "; ".join(_no_data)] if _no_data else [])
    missing.append("Review-list items (whole study): %d"
                   % len([r for r in (review_list or [])
                          if isinstance(r, dict)]))
    missing.append("People base: mapped %d of %d — unmapped voices "
                   "are not placed in personas."
                   % (len(mapped_ids), total_n))
    for line in missing:
        doc.add_paragraph(line, style="List Bullet")
    set_docx_font(doc, font)
    doc.save(str(output_path))
    return str(output_path), {"group": group, "people": len(gp),
                               "coded_quotes": len(gq),
                               "findings_shown": shown,
                               "missing": missing}
