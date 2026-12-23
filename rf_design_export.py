"""office31: design-system report export section for the Reports page.

Template choice = system suggestion from Brief method/target/objectives
+ manual override (20 report template types). Theme choice = owner
default + 23 PowerPoint themes. PPTX via rf_template_decks builders;
DOCX/Excel template types via rf_docx_design / rf_excel_design.

Evidence rule: only real project content is passed in — brief fields,
analysis section headings, finding bullets and verbatim quotes exactly
as saved. Sections with no data are skipped by the builders and
reported; nothing is invented here.

Findings-first (owner critique 2026-12-12): a business report is
analysis ON findings, not rewritten talk. Every finding slide is
Finding (headline conclusion) -> Evidence summary (n=X, pattern)
-> Interpretation (why) -> Business implication -> Recommendation/
action, with ONE short verbatim quote maximum as proof. Quotes are
never the headline and never bulk content.
"""
import datetime
import json
import re
from pathlib import Path

import streamlit as st

TEMPLATES = [
    ("report-employee-personas", "Employee Personas (PPTX)"),
    ("report-qual-concept-test", "Qual Concept Test (PPTX)"),
    ("report-quant-full", "Quant Full (PPTX)"),
    ("report-topline-ua", "Topline / U&A (PPTX)"),
    ("report-quant-tracker", "Quant Tracker (PPTX)"),
    ("report-tvc-effectiveness", "TVC Effectiveness (PPTX)"),
    ("report-one-segment-deep-dive", "One-Segment Deep Dive (PPTX)"),
    ("report-programme-evaluation", "Programme Evaluation (PPTX)"),
    ("report-qual-shopper-full", "Qual Shopper Full (PPTX)"),
    ("report-b2b-qual", "B2B / Merchant Qual (PPTX)"),
    ("report-trade-posm-qual", "Trade / POSM Qual (PPTX)"),
    ("report-quant-segmentation", "Quant Segmentation (PPTX)"),
    ("report-brand-study", "Brand Study (PPTX)"),
    ("report-qual-ua-full", "Qual U&A Full (PPTX)"),
    ("report-pack-shelf-test", "Pack & Shelf Test (PPTX)"),
    ("report-ad-creative-test", "Ad Creative Test (PPTX)"),
    ("docx-idi-report", "IDI Report (DOCX)"),
    ("docx-persona-summary", "Persona Summary (DOCX)"),
    ("docx-immersion-summary", "Immersion Summary (DOCX)"),
    ("excel-observation-notes", "Observation Notes (Excel)"),
]

# template_id -> primary evidence repeat key in its builder sequence, so
# the same quotes are not duplicated across every evidence section.
_EVIDENCE_KEY = {
    "report-employee-personas": "culture_evidence",
    "report-qual-concept-test": "triggers",
    "report-quant-full": "pain_points",
    "report-topline-ua": "missions",
    "report-tvc-effectiveness": "discussion",
    "report-one-segment-deep-dive": "aspirations",
    "report-programme-evaluation": "pain_points",
    "report-qual-shopper-full": "shopping_habits",
    "report-b2b-qual": "core_finding",
    "report-trade-posm-qual": "region_findings",
    "report-qual-ua-full": "lifestyle",
    "report-pack-shelf-test": "lifestyle",
    "report-ad-creative-test": "first_impression",
    "report-brand-study": "key_finding_slides",
    "report-quant-tracker": "key_finding_slides",
    "report-quant-segmentation": "key_finding_slides",
}
_HERO_KEYS = ("overview", "background", "summary", "key_insights",
              "executive_summary", "headline", "findings_summary",
              "key_findings", "key_takeaway", "objectives",
              "wrap_up", "summing_up", "overall", "strategy")


def suggest_template(brief, design):
    """System suggestion from Brief method/target/objectives (owner
    direction 2026-12-10: system suggests, user overrides manually)."""
    text = " ".join(str((brief or {}).get(k, "")) for k in
                    ("methodology", "target_audience", "objectives",
                     "industry", "client_need")).lower()
    text += " " + str((design or {}).get("method", "")).lower()
    rules = [
        (("employee", "persona", "evp", "staff"), "report-employee-personas"),
        (("tracker", "tracking", "wave"), "report-quant-tracker"),
        (("tvc", "tv commercial", "advertis"), "report-tvc-effectiveness"),
        (("pack", "shelf", "packaging"), "report-pack-shelf-test"),
        (("concept", "clt", "product test"), "report-qual-concept-test"),
        (("shopper", "shop-along", "shop along"), "report-qual-shopper-full"),
        (("merchant", "b2b", "retailer interview"), "report-b2b-qual"),
        (("posm", "trade", "display"), "report-trade-posm-qual"),
        (("segment", "sizing"), "report-quant-segmentation"),
        (("brand", "positioning", "perception"), "report-brand-study"),
        (("programme", "program", "membership", "evaluation"),
         "report-programme-evaluation"),
        (("survey", "quant", "questionnaire", "sample size"),
         "report-quant-full"),
        (("idi", "in-depth", "depth interview"), "docx-idi-report"),
        (("immersion", "home visit"), "docx-immersion-summary"),
        (("observation", "fieldwork notes"), "excel-observation-notes"),
        (("fgd", "focus group", "qual"), "report-qual-ua-full"),
    ]
    for words, tid in rules:
        if any(w in text for w in words):
            return tid
    return "report-topline-ua"


def _clean_md(s):
    """Strip markdown markers for display; words/numbers unchanged.
    Removes heading/bullet/number/quote markers, bold/italic/code,
    and link syntax. [unclear] and n=X/Y are kept."""
    s = str(s or "").strip()
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^\s*>\s?", "", s)
    s = re.sub(r"^\s*(?:[-*•]|\d+[.)])\s+", "", s)
    s = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", s)
    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
    s = re.sub(r"__(.*?)__", r"\1", s)
    s = re.sub(r"(?<!\w)\*([^*\n]+)\*(?!\w)", r"\1", s)
    s = s.replace("**", "").replace("`", "")
    return re.sub(r"\s+", " ", s).strip(" \t-–—")


def _sections(text):
    """[(heading, [raw lines])] from markdown-ish analysis text.
    Raw lines keep indentation so numbered/bold items with indented
    sub-bullets (quote / Priority / Finding) parse as one item."""
    out, head, lines = [], "Analysis", []
    for raw in (text or "").splitlines():
        line = raw.strip()
        m = re.match(r"^#{1,3}\s+(.*)$", line)
        if m:
            if lines or out:
                out.append((head, lines))
            head, lines = _clean_md(m.group(1)), []
        elif line:
            lines.append(raw.rstrip())
    out.append((head, lines))
    return [(h, ls) for h, ls in out if ls or h != "Analysis"]


_LABELS = ("priority", "owner", "timeline", "timing", "finding",
           "follows from", "based on", "implication",
           "business implication", "so what", "interpretation",
           "why it matters", "why", "recommendation", "action",
           "evidence", "evidence summary", "pattern", "quote",
           "source")


def _label_value(text):
    """('priority', 'High') for 'Priority: High', else (None, text)."""
    m = re.match(r"^(?:\*\*)?([A-Za-z][A-Za-z /]{1,24}?)(?:\*\*)?\s*[:：]\s*(.+)$",
                 str(text or "").strip())
    if m and m.group(1).strip().lower() in _LABELS:
        return m.group(1).strip().lower(), _clean_md(m.group(2))
    return None, text


def _is_quote_text(text):
    t = str(text or "").strip()
    t = re.sub(r"^(?:[-*•]|\d+[.)])\s+", "", t)
    return t.startswith(">")


def _parse_items(lines, limit=None):
    """Structured items from a section: numbered / bullet / bold-lead
    items with indented sub-bullets attached, never as separate items.

    Multi-analysis shape (office42 live bug): findings/recommendations
    are numbered bold items; the quote and 'Priority: High' /
    'Finding: ...' lines are indented sub-bullets. The old bullet-only
    parser took those sub-bullets AS the findings/recommendations, so
    slides showed raw '> "quote"' headlines and 'Priority: High' as
    the recommendation text. Returns [{text, priority, finding,
    implication, owner, timeline, quote}]."""
    items, cur = [], None

    def start(text):
        nonlocal cur
        cur = {"text": _clean_md(text), "priority": "", "finding": "",
               "implication": "", "interpretation": "",
               "recommendation": "", "evidence_summary": "",
               "owner": "", "timeline": "", "quote": "", "quotes": []}
        items.append(cur)

    for raw in lines:
        stripped = raw.strip()
        if not stripped or re.fullmatch(r"[-=_*]{3,}", stripped):
            continue
        indent = len(raw) - len(raw.lstrip())
        # markdown table row (recommendations sometimes arrive as one)
        if stripped.startswith("|") and stripped.endswith("|"):
            cells = [_clean_md(c) for c in stripped.strip("|").split("|")]
            if not any(cells) or all(re.fullmatch(r":?-{2,}:?", c or "-")
                                     for c in cells):
                continue
            low = " ".join(cells).lower()
            if "recommend" in low and "priority" in low and \
                    len(cells[0]) < 30:
                continue  # header row
            start(cells[1] if len(cells) > 2 else cells[0])
            if len(cells) > 2:
                cur["finding"] = cells[0]
                cur["priority"] = cells[2] if len(cells) > 2 else ""
            continue
        body = re.sub(r"^(?:[-*•]|\d+[.)])\s+", "", stripped)
        is_bullet = bool(re.match(r"^[-*•]\s+", stripped))
        is_numbered = bool(re.match(r"^\d+[.)]\s+", stripped))
        # quote line: evidence for current item, never an item itself
        if _is_quote_text(stripped):
            if cur is not None:
                q = _clean_md(body)
                if q and q not in cur["quotes"]:
                    cur["quotes"].append(q)
            continue
        label, value = _label_value(body)
        if label in ("finding", "follows from", "based on") and \
                indent == 0 and cur is not None and cur["text"] and \
                (cur["priority"] or cur["finding"] or "priority" in cur["text"].lower()):
            start("")  # new label-block item: Finding:/Recommendation:
            cur["finding"] = value
            continue
        if label and (indent > 0 or cur is not None) and \
                label in ("priority", "owner", "timeline", "timing",
                          "finding", "follows from", "based on",
                          "implication", "business implication",
                          "so what", "interpretation",
                          "why it matters", "why", "evidence",
                          "evidence summary", "pattern", "quote",
                          "source"):
            if cur is None:
                continue  # stray label with no item — never a finding
            if label in ("evidence", "quote"):
                # 'Evidence: n=X of Y, pattern...' is a summary, not
                # talk; a quoted string is the verbatim proof.
                if value.startswith(('"', "“")) or label == "quote":
                    q = value.strip('"“”')
                    if q and q not in cur["quotes"]:
                        cur["quotes"].append(q)
                elif not cur["evidence_summary"]:
                    cur["evidence_summary"] = value
            elif label in ("evidence summary", "pattern"):
                cur["evidence_summary"] = value
            elif label in ("finding", "follows from", "based on"):
                cur["finding"] = value
            elif label in ("interpretation", "why it matters", "why"):
                cur["interpretation"] = value
            elif label in ("implication", "business implication",
                           "so what"):
                cur["implication"] = value
            elif label in ("timeline", "timing"):
                cur["timeline"] = value
            else:
                cur[label] = value
            continue
        if label in ("recommendation", "action") and cur is not None:
            # Finding item: recommendation is its own field, never
            # merged into the finding text. Label-block item (no
            # text yet): the recommendation IS the item text.
            cur["recommendation"] = value
            if not cur["text"]:
                cur["text"] = value
            continue
        # new item: numbered, top-level bullet, bold-lead paragraph,
        # or first plain paragraph; indented/plain lines continue it
        bold_lead = bool(re.match(r"^\*\*.+?\*\*", body))
        if is_numbered or (is_bullet and indent == 0) or bold_lead \
                or cur is None:
            start(body)
        else:
            cur["text"] = (cur["text"] + " " + _clean_md(body)).strip()
    out = []
    for it in items:
        text = it["text"]
        # inline priority: '(Priority: High)' / '— Priority High'
        m = re.search(r"\(?\bPriority\s*[:：]?\s*(High|Medium|Low)\b\)?",
                      text, re.IGNORECASE)
        if m:
            if not it["priority"]:
                it["priority"] = m.group(1).title()
            text = re.sub(r"\s*\(?\bPriority\s*[:：]?\s*"
                          r"(?:High|Medium|Low)\b\)?", "", text,
                          flags=re.IGNORECASE).strip(" -–—;")
        it["text"] = _clean_md(text)
        # ONE short verbatim proof: shortest attached quote, verbatim
        # (never truncated/edited). The rest stay in the analysis.
        if it.get("quotes"):
            it["quote"] = min(it["quotes"], key=len)
        if it["text"] and not _is_quote_text(it["text"]) and \
                it["text"].lower() not in ("no evidence in transcripts",):
            out.append(it)
    return out if limit is None else out[:limit]


def _bullets(lines, limit=None):
    """Item texts only — quote/Priority sub-bullets are not items."""
    return [it["text"] for it in _parse_items(lines, limit=limit)]


def _quotes(text, limit=None):
    """Verbatim quotes: blockquote lines (incl. '- > "..."'), marker
    stripped, words exactly as saved."""
    out = []
    for raw in (text or "").splitlines():
        line = raw.strip()
        body = re.sub(r"^(?:[-*•]|\d+[.)])\s+", "", line)
        label, value = _label_value(body)
        cand = value if label in ("evidence", "quote") else body
        if cand.startswith(">"):
            q = cand.lstrip("> ").strip()
            if q:
                out.append(q)
    return out if limit is None else out[:limit]


def _headline_of(text, title=""):
    """Slide headline from a finding: its lead clause (before an
    em-dash explanation) or first sentence — never a raw quote and
    never cut mid-word. Full finding text stays in insights."""
    t = _clean_md(text)
    t = re.sub(r"\s*\(n\s*=\s*\d+\s*(?:of|/)\s*\d+\)\s*$", "", t)
    if not t or _is_quote_text(t):
        return title
    lead = re.split(r"\s+[—–]\s+", t, maxsplit=1)[0].strip()
    if 12 <= len(lead) <= 110:
        return lead
    m = re.match(r"^(.{12,110}?[.!?])\s", t)
    if m:
        return m.group(1)
    return t if len(t) <= 140 else t[:137].rsplit(" ", 1)[0] + "…"


def _count_of(text):
    """(n, total) from 'n=X of Y' / 'n=X/Y' in finding text, else
    (None, None). Counts are read, never invented."""
    m = re.search(r"\bn\s*=\s*(\d+)\s*(?:of|/)\s*(\d+)", text or "",
                  re.IGNORECASE)
    return (int(m.group(1)), int(m.group(2))) if m else (None, None)


def _evidence_summary(item, source_name=""):
    """Evidence summary line: stated summary first, else the count
    as written in the finding. No pattern is invented."""
    if item.get("evidence_summary"):
        return item["evidence_summary"]
    n, total = _count_of(item.get("text", ""))
    if n is not None:
        return f"n={n} of {total}" + (f" · {source_name}"
                                       if source_name else "")
    return ""


def _finding_slide(item, rec_item, source_name):
    """One findings-first slide dict from a parsed finding item.
    Recommendation/implication fall back to the matched
    recommendation item only when the finding lacks its own."""
    rec_item = rec_item or {}
    n, total = _count_of(item.get("text", ""))
    return {
        "headline": _headline_of(item["text"], "Finding"),
        "finding": item["text"],
        "evidence_summary": _evidence_summary(item, source_name),
        "interpretation": item.get("interpretation", ""),
        "implication": item.get("implication", "")
        or rec_item.get("implication", ""),
        "recommendation": item.get("recommendation", "")
        or rec_item.get("text", ""),
        "priority": item.get("priority", "")
        or rec_item.get("priority", ""),
        "quote": item.get("quote", ""),  # one short proof, verbatim
        "n": n, "total": total, "source": source_name,
        "rows": [],
    }


def build_content(template_id, brief, analysis_text, title, project,
                  source_name, theme_selection=None):
    """Findings-first content (owner 2026-12-12): slides are built
    from finding items — conclusion, evidence summary, interpretation,
    business implication, recommendation — with at most ONE short
    verbatim quote per slide as proof. Talk/quotes never lead."""
    brief = brief or {}
    secs = _sections(analysis_text)
    headings = [h for h, _ in secs if h.lower() != "analysis"]
    finding_items, rec_items = [], []
    for head, lines in secs:
        low = head.lower()
        if "recommend" in low or "action plan" in low:
            rec_items += _parse_items(lines)
        elif "quote" in low:
            continue  # quotes are proof, never findings
        elif any(k in low for k in ("finding", "insight", "summary",
                                    "conclusion", "key", "implication")):
            finding_items += _parse_items(lines)
    if not finding_items:
        for head, lines in secs:
            if "quote" in head.lower() or "recommend" in head.lower():
                continue
            finding_items += _parse_items(lines)
    finding_items = [it for it in finding_items if it["text"]]  # office49: no findings cap
    # Attach a lone section quote only to a finding with none, and
    # only the shortest one — proof, not bulk talk.
    loose = sorted(_quotes(analysis_text), key=len)
    for it in finding_items:
        if not it.get("quote") and loose:
            it["quote"] = loose.pop(0)
    if theme_selection:  # office46: selected themes only
        try:
            import rf_themes_extract as _rfth
            finding_items = [it for it in finding_items
                             if _rfth.text_in_scope(it["text"],
                                                    theme_selection)]
            rec_items = [it for it in rec_items
                         if _rfth.text_in_scope(it["text"],
                                                theme_selection)]
        except Exception:
            pass
    findings = [it["text"] for it in finding_items]
    recommendations = [it["text"] for it in rec_items]
    quotes = [it["quote"] for it in finding_items if it.get("quote")]
    date = datetime.date.today().strftime("%b %Y")
    content = {"meta": {"title": _clean_md(title), "project": project,
                        "date": date,
                        "subtitle": str(brief.get("client_name", "")),
                        "prepared_by": "ResearchFlow"}}
    if headings:
        content["agenda"] = {"items": headings}
    # Hero = business summary: lead conclusion, implication as
    # takeaway, evidence counts as hero numbers, next findings with
    # their implication (not raw talk).
    first = finding_items[0] if finding_items else {}
    heroes = []
    for it in finding_items[:3]:
        n, total = _count_of(it["text"])
        if n is not None:
            heroes.append({"label": _headline_of(it["text"], "Finding"),
                           "value": f"{n} of {total}",
                           "sub": "as analysed (n= as written)"})
    hero = {"headline": _headline_of(findings[0], title)
            if findings else _clean_md(title),
            "takeaway": first.get("implication")
            or first.get("interpretation")
            or _clean_md(brief.get("objectives", ""))[:300],
            "heroes": heroes,
            "insights": [(_headline_of(it["text"], f"Finding {i + 2}"),
                          it.get("implication")
                          or it.get("interpretation") or it["text"])
                         for i, it in enumerate(finding_items[1:4])]}
    for key in _HERO_KEYS:
        content[key] = hero
    # Finding slides: one per finding, matched recommendation by
    # position only as fallback for missing fields.
    ev_key = _EVIDENCE_KEY.get(template_id)
    if ev_key and finding_items:
        content[ev_key] = [
            _finding_slide(it, rec_items[i] if i < len(rec_items)
                           else None, source_name)
            for i, it in enumerate(finding_items)]  # uncapped
    if rec_items:
        content["recommendations"] = {
            "headline": "Recommendations",
            "items": [{
                "finding": it["finding"] or (
                    _headline_of(findings[i], "")
                    if i < len(findings) else ""),
                "implication": it["implication"] or (
                    finding_items[i].get("implication", "")
                    if i < len(finding_items) else ""),
                "recommendation": it["text"],
                "priority": it["priority"], "owner": it["owner"],
                "timeline": it["timeline"]}
                for i, it in enumerate(rec_items)]}  # uncapped; deck chunks per slide
        content["conclusions"] = content["recommendations"]
    elif finding_items and any(it.get("recommendation")
                               for it in finding_items):
        content["recommendations"] = {
            "headline": "Recommendations",
            "items": [{
                "finding": _headline_of(it["text"], ""),
                "implication": it.get("implication", ""),
                "recommendation": it["recommendation"],
                "priority": it.get("priority", ""), "owner": "",
                "timeline": ""}
                for it in finding_items if it.get("recommendation")]}
        content["conclusions"] = content["recommendations"]
    content["closing"] = {"title": "Thank you",
                          "next_steps": recommendations[:3] or
                          [it["recommendation"] for it in finding_items
                           if it.get("recommendation")][:3]}
    return content, findings, quotes, recommendations

# ------------------------------------------------ report_content/1 route
# office49 (helper request 7644680175, owner 2026-12-12): researcher-
# prepared structured file -> full findings-first deck, NO AI.
# Contract report_content/1 (notes/report_content.json):
# {contract, meta{title,subtitle,project,date,prepared_by},
#  slides[{section,objective,title,headline,finding,interpretation,
#          implication,recommendation,strength,evidence,notes,
#          quote{id,text,tag}}],
#  personas[{label,headline,motive,profile,ratings,quote,n,total,source}],
#  evp_gap[{pillar,promised,felt,evidence}],
#  recommendations[{recommendation,priority,horizon,owner,finding,
#                    implication}],
#  limits[str|{title,detail}], appendix[{headline,rows,footnote,text}]}
# Uncapped: every slide/persona/recommendation is built (chunked per
# physical slide where a layout has a row limit). Quote proof shows
# id + group tag. Counts are shown exactly as written in evidence —
# never converted to "X of Y respondents".
REPORT_CONTENT_CONTRACT = "report_content/1"
_OVERFLOW_BUDGET = {"headline": 120, "finding": 460, "interpretation": 340,
                    "implication": 340, "recommendation": 340,
                    "evidence": 240, "quote": 260}
_OVERFLOW_TOTAL = 1450


def _rc_str(v):
    return str(v or "").strip()


def validate_report_content(data):
    """(normalized, errors, warnings). Errors block the build;
    warnings (incl. overflow) are reported, never silently fixed by
    truncating evidence/quote text."""
    if isinstance(data, dict) and data.get("contract") == \
            REPORT_CONTENT_V2_CONTRACT:
        return validate_report_content_v2(data)
    errors, warnings = [], []
    if not isinstance(data, dict):
        return None, ["report_content must be a JSON object"], warnings
    if data.get("contract") != REPORT_CONTENT_CONTRACT:
        errors.append(f"contract must be {REPORT_CONTENT_CONTRACT!r}, "
                      f"got {data.get('contract')!r}")
    meta = data.get("meta") or {}
    if not isinstance(meta, dict):
        errors.append("meta must be an object"); meta = {}
    out = {"contract": REPORT_CONTENT_CONTRACT,
           "meta": {k: _rc_str(meta.get(k)) for k in
                    ("title", "subtitle", "project", "date",
                     "prepared_by")}}
    slides = data.get("slides") or []
    if not isinstance(slides, list) or not slides:
        errors.append("slides[] must be a non-empty list")
        slides = slides if isinstance(slides, list) else []
    norm_slides = []
    for i, sl in enumerate(slides, 1):
        if not isinstance(sl, dict):
            errors.append(f"slides[{i}] must be an object"); continue
        q = sl.get("quote") or {}
        if q and not isinstance(q, dict):
            errors.append(f"slides[{i}].quote must be an object"); q = {}
        item = {k: _rc_str(sl.get(k)) for k in
                ("section", "objective", "title", "headline", "finding",
                 "interpretation", "implication", "recommendation",
                 "strength", "evidence", "notes", "icon")}
        item["quote"] = {"id": _rc_str(q.get("id")),
                         "text": _rc_str(q.get("text")),
                         "tag": _rc_str(q.get("tag"))}
        if not (item["headline"] or item["title"] or item["finding"]):
            errors.append(f"slides[{i}] needs headline/title/finding")
        if item["quote"]["text"] and not (item["quote"]["id"]
                                          or item["quote"]["tag"]):
            warnings.append(f"slides[{i}] quote has no id/group tag")
        if "respondent" in item["evidence"].lower():
            warnings.append(f"slides[{i}] evidence says 'respondents' "
                            "— counts shown exactly as written")
        norm_slides.append(item)
    out["slides"] = norm_slides
    for block in ("personas", "evp_gap", "recommendations", "limits",
                  "appendix"):
        v = data.get(block) or []
        if not isinstance(v, list):
            errors.append(f"{block} must be a list"); v = []
        out[block] = v
    warnings += overflow_warnings(out)
    return out, errors, warnings


def overflow_warnings(content):
    """Long-text check per finding slide (char budgets). Overflow is
    split across continuation slides at build, never truncated."""
    warns = []
    for i, sl in enumerate((content or {}).get("slides") or [], 1):
        total = 0
        for field, budget in _OVERFLOW_BUDGET.items():
            text = sl["quote"]["text"] if field == "quote" \
                else sl.get(field, "")
            total += len(text or "")
            if len(text or "") > budget:
                warns.append(f"slides[{i}] {field} {len(text)} chars "
                             f"> {budget} — split, not truncated")
        if total > _OVERFLOW_TOTAL:
            warns.append(f"slides[{i}] total {total} chars > "
                         f"{_OVERFLOW_TOTAL} — continuation slide(s)")
    return warns


def _split_text(text, budget):
    """Sentence-boundary chunks <= budget (word-boundary fallback)."""
    text = _rc_str(text)
    if len(text) <= budget:
        return [text] if text else []
    parts, cur = [], ""
    for sent in re.split(r"(?<=[.!?])\s+", text):
        while len(sent) > budget:
            cut = sent.rfind(" ", 0, budget)
            cut = cut if cut > 40 else budget
            if cur:
                parts.append(cur); cur = ""
            parts.append(sent[:cut].strip()); sent = sent[cut:].strip()
        if cur and len(cur) + 1 + len(sent) > budget:
            parts.append(cur); cur = sent
        else:
            cur = f"{cur} {sent}".strip()
    if cur:
        parts.append(cur)
    return parts


def _split_slide(sl):
    """One content slide -> 1+ physical slides within budgets.
    Quote proof + evidence stay on the first; continuations carry
    the overflow fields only, headline marked (continued)."""
    fields = ("finding", "interpretation", "implication",
              "recommendation")
    chunks = {f: _split_text(sl.get(f, ""), _OVERFLOW_BUDGET[f])
              for f in fields}
    n = max([len(c) for c in chunks.values()] + [1])
    # total-budget overflow with each field in budget: pair fields
    total = sum(len(sl.get(f, "")) for f in fields) + \
        len(sl.get("evidence", "")) + len(sl["quote"]["text"])
    if n == 1 and total > _OVERFLOW_TOTAL:
        n = 2
        for f in ("implication", "recommendation"):
            if chunks[f]:
                chunks[f] = ["", chunks[f][0]]
    out = []
    for i in range(n):
        item = dict(sl)
        for f in fields:
            item[f] = chunks[f][i] if i < len(chunks[f]) else ""
        if i:
            item["headline"] = (sl["headline"] or sl["title"]
                                or "Finding") + " (continued)"
            item["evidence"] = ""
            item["quote"] = {"id": "", "text": "", "tag": ""}
            item["notes"] = ""
        out.append(item)
    return out


def load_personas_fallback(notes_dir):
    """notes/personas.json (employee_types/1) -> persona card dicts.
    Tolerant shapes; [] when absent/unreadable (never invented)."""
    if not notes_dir:
        return []
    path = Path(notes_dir) / "personas.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return []
    raw = []
    if isinstance(data, dict):
        for key in ("personas", "employee_types", "types", "items"):
            if isinstance(data.get(key), list):
                raw = data[key]; break
    elif isinstance(data, list):
        raw = data
    out = []
    for i, p in enumerate(raw, 1):
        if not isinstance(p, dict):
            continue
        profile = p.get("profile") or []
        if isinstance(profile, dict):
            profile = [[str(k), str(v)] for k, v in profile.items()]
        ratings = []
        for r in p.get("ratings") or []:
            if isinstance(r, dict):
                ratings.append([_rc_str(r.get("label") or r.get("item")),
                                r.get("mean", r.get("value"))])
            elif isinstance(r, (list, tuple)) and len(r) >= 2:
                ratings.append([str(r[0]), r[1]])
        q = p.get("quote") or {}
        out.append({
            "headline": _rc_str(p.get("headline")),
            "number": p.get("number", i),
            "label": _rc_str(p.get("label") or p.get("name")
                             or f"Type {i}"),
            "motive": _rc_str(p.get("motive")),
            "profile": [[str(a), str(b)] for a, b in profile
                        if isinstance((a, b), tuple) or True][:6]
            if profile else [],
            "ratings": [(a, float(b)) for a, b in ratings
                        if isinstance(b, (int, float))][:6],
            "quote": _rc_str(q.get("text") if isinstance(q, dict) else q),
            "n": p.get("n", p.get("count")), "total": p.get("total"),
            "source": _rc_str(p.get("source")
                              or (q.get("tag") if isinstance(q, dict)
                                  else ""))})
    return out


def _chunks(seq, size):
    return [seq[i:i + size] for i in range(0, len(seq), size)]


def build_report_content_deck(content, theme=None, output_path=None,
                              personas_fallback=None, title="",
                              project=""):
    """report_content/1 -> PPTX. Findings-first, uncapped, no AI.
    Returns {slides, built, warnings, output}."""
    if (content or {}).get("contract") == REPORT_CONTENT_V2_CONTRACT:
        return build_report_content_v2_deck(
            content, theme=theme, output_path=output_path,
            title=title, project=project)
    from rf_report_design import (DEFAULT_THEME, create_presentation,
                                  save_report, add_cover_slide,
                                  add_section_divider,
                                  add_evidence_slide, add_persona_slide,
                                  add_data_table_slide)
    from rf_more_design import (add_agenda_slide, add_evp_gap_slide,
                                add_recommendations_slide,
                                add_closing_slide)
    if theme is None or isinstance(theme, str):
        from rf_themes import report_theme
        th = report_theme(theme) if theme else DEFAULT_THEME
    else:
        th = theme
    meta = content.get("meta") or {}
    deck_title = meta.get("title") or title or "Report"
    deck_project = meta.get("project") or project or deck_title
    date = meta.get("date") or datetime.date.today().strftime("%b %Y")
    prs = create_presentation()
    built, page = [], 0

    def emit(name, fn, **kw):
        nonlocal page
        page += 1
        import inspect as _inspect
        _params = _inspect.signature(fn).parameters
        kw = {k: v for k, v in kw.items() if k in _params}
        if "page" in _params:
            kw["page"] = page
        fn(prs, th, **kw)
        built.append(name)

    emit("Cover", add_cover_slide, title=deck_title,
         subtitle=meta.get("subtitle", ""),
         prepared_by=meta.get("prepared_by", "ResearchFlow"),
         date=date)
    sections = []
    for sl in content["slides"]:
        key = sl["objective"] or sl["section"]
        if key and key not in sections:
            sections.append(key)
    for block, label in (("personas", "Personas"), ("evp_gap", "EVP gap"),
                         ("recommendations", "Recommendations"),
                         ("limits", "Limits"), ("appendix", "Appendix")):
        if content.get(block) or (block == "personas"
                                  and personas_fallback):
            sections.append(label)
    for _chunk in _chunks(sections, 10):  # agenda slide max 10
        emit("Agenda", add_agenda_slide, section="Agenda",
             headline="Contents", items=_chunk,
             project=deck_project, date=date)
    seen_section, div_n = None, 0
    for sl in content["slides"]:
        key = sl["objective"] or sl["section"]
        if key and key != seen_section:
            seen_section, div_n = key, div_n + 1
            emit(f"Divider: {key}", add_section_divider,
                 number=div_n, title=key,
                 pillars=[sl["section"]] if sl["section"]
                 and sl["section"] != key else None)
        for part in _split_slide(sl):
            q = part["quote"]
            source = " · ".join(x for x in (q["id"], q["tag"]) if x)
            evidence = part["evidence"]
            if part["strength"]:
                evidence = (evidence + " · " if evidence else "") + \
                    f"Strength: {part['strength']}"
            emit(part["headline"] or part["title"] or "Finding",
                 add_evidence_slide,
                 section=part["section"] or part["objective"]
                 or "Findings",
                 headline=part["headline"] or part["title"]
                 or _headline_of(part["finding"], "Finding"),
                 finding=part["finding"], evidence_summary=evidence,
                 interpretation=part["interpretation"],
                 implication=part["implication"],
                 recommendation=part["recommendation"],
                 quote=q["text"], source=source,
                 project=deck_project, date=date)
            if part.get("icon"):
                try:
                    from rf_icons import add_icon_chip
                    add_icon_chip(prs.slides[-1], th, part["icon"],
                                  12.35, 0.32, 0.55)
                except Exception:
                    pass  # unknown icon never breaks the deck
            if part["notes"]:
                try:
                    tf = prs.slides[-1].notes_slide.notes_text_frame
                    tf.text = part["notes"]
                except Exception:
                    pass
    personas = content.get("personas") or personas_fallback or []
    for i, p in enumerate(personas, 1):
        if not isinstance(p, dict):
            continue
        profile = p.get("profile") or []
        if isinstance(profile, dict):
            profile = [[str(k), str(v)] for k, v in profile.items()]
        ratings = []
        for r in p.get("ratings") or []:
            if isinstance(r, dict):
                ratings.append((_rc_str(r.get("label")
                                        or r.get("item")),
                                r.get("mean", r.get("value"))))
            elif isinstance(r, (list, tuple)) and len(r) >= 2:
                ratings.append((str(r[0]), r[1]))
        q = p.get("quote") or {}
        emit(f"Persona: {p.get('label') or i}", add_persona_slide,
             section="Personas",
             headline=_rc_str(p.get("headline")),
             number=p.get("number", i),
             label=_rc_str(p.get("label") or p.get("name")
                           or f"Type {i}"),
             motive=_rc_str(p.get("motive")),
             profile=[list(x) for x in profile][:6],
             ratings=[(a, float(b)) for a, b in ratings
                      if isinstance(b, (int, float))][:6],
             quote=_rc_str(q.get("text") if isinstance(q, dict) else q),
             n=p.get("n", p.get("count")), total=p.get("total"),
             source=_rc_str(p.get("source")
                            or (q.get("tag") if isinstance(q, dict)
                                else "")),
             project=deck_project, date=date)
    evp = content.get("evp_gap") or []
    evp_items = []
    for e in evp:
        if isinstance(e, dict):
            evp_items.append({
                "dimension": _rc_str(e.get("pillar")
                                     or e.get("dimension")),
                "promise_text": _rc_str(e.get("promised")
                                        or e.get("promise")),
                "felt_text": _rc_str(e.get("felt")),
                "evidence": _rc_str(e.get("evidence"))})
        elif isinstance(e, (list, tuple)) and e:
            evp_items.append({"dimension": str(e[0]),
                              "promise_text": str(e[1]) if len(e) > 1
                              else "",
                              "felt_text": str(e[2]) if len(e) > 2
                              else ""})
    for chunk in _chunks(evp_items, 7):
        emit("EVP gap", add_evp_gap_slide, section="EVP gap",
             headline="EVP gap — promised vs felt", items=chunk,
             project=deck_project, date=date)
    recs = []
    for r in content.get("recommendations") or []:
        if isinstance(r, dict):
            recs.append({
                "finding": _rc_str(r.get("finding")),
                "implication": _rc_str(r.get("implication")),
                "recommendation": _rc_str(r.get("recommendation")
                                          or r.get("text")),
                "priority": _rc_str(r.get("priority")),
                "owner": _rc_str(r.get("owner")),
                "timeline": _rc_str(r.get("horizon")
                                    or r.get("timeline"))})
        elif r:
            recs.append({"recommendation": str(r)})
    for chunk in _chunks([r for r in recs if r["recommendation"]], 6):
        emit("Recommendations", add_recommendations_slide,
             section="Recommendations", headline="Recommendations",
             items=chunk, project=deck_project, date=date)
    limit_rows = [["Limit", "Detail"]]
    for lim in content.get("limits") or []:
        if isinstance(lim, dict):
            limit_rows.append([_rc_str(lim.get("title")),
                               _rc_str(lim.get("detail")
                                       or lim.get("text"))])
        elif lim:
            limit_rows.append([str(lim), ""])
    for chunk in _chunks(limit_rows[1:], 10):
        emit("Limits", add_data_table_slide, section="Limits",
             headline="Limits — what this report cannot claim",
             col_widths=[4.2, 8.1], rows=[limit_rows[0]] + chunk,
             project=deck_project, date=date)
    for app in content.get("appendix") or []:
        if isinstance(app, str):
            app = {"headline": "Appendix", "text": app}
        if not isinstance(app, dict):
            continue
        rows = app.get("rows") or []
        if not rows and app.get("text"):
            rows = [["Appendix"], [str(app["text"])]]
        if not rows and app.get("items"):
            rows = [["Item"]] + [[str(x)] for x in app["items"]]
        rows = [[str(c) for c in r] for r in rows]
        if not rows:
            continue
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        for chunk in _chunks(rows[1:], 11) or [[]]:
            emit("Appendix", add_data_table_slide, section="Appendix",
                 headline=_rc_str(app.get("headline")
                                  or app.get("title")) or "Appendix",
                 col_widths=[12.3 / width] * width,
                 rows=[rows[0]] + chunk,
                 footnote=_rc_str(app.get("footnote")),
                 project=deck_project, date=date)
    emit("Thank you", add_closing_slide, title="Thank you",
         project=deck_project, date=date)
    result = {"slides": page, "built": built,
              "warnings": overflow_warnings(content), "output": None}
    if output_path:
        result["output"] = save_report(prs, output_path)
    return result


# ------------------------------------------------ report_content/2 route (R0, office53)
# Helper spec 2026-12-22 (Issue #1 7945067202 + private handover):
# ordered slides[] file order, white frame, theme overrides,
# evidence {people,groups,times} -> pills (issue) / footer line,
# cover prints meta.client_name. Layout bodies R1+; R0 renders frame
# + generic body text so no content is dropped. /1 unchanged.
REPORT_CONTENT_V2_CONTRACT = "report_content/2"
V2_LAYOUTS = ("cover","contents_cards","study_method","statement_quote",
 "objectives_answered","topic_overview","two_sides","strengths_glance",
 "issues_glance","section_divider","types_overview","persona_profile",
 "persona_insight","issue_detail","evp_status_cards","evp_score_scale",
 "evp_where_felt","needs_pyramid","steps_staircase",
 "priority_considerations","further_considerations",
 "recruitment_messages","evidence_table","closing_photo")
_V2_THEME_DEFAULTS = {"primary":"06562C","primary_mid":"277E3E",
 "accent":"FFCB4A","accent_tint":"FFF4D6","strength":"06562C",
 "strength_tint":"EEF5F0","problem":"C0392B","problem_tint":"FBEDEB",
 "ink":"1F1F1F","muted":"6B7280","white":"FFFFFF",
 "scale":["06562C","5FA463","FFCB4A","E8894A","C0392B"],
 "heading_font":"Arial","body_font":"Arial","margin_in":0.45}

def resolve_v2_theme(content, theme=None):
    th = dict(_V2_THEME_DEFAULTS)
    over = (content or {}).get("theme") or {}
    if isinstance(over, dict):
        for k, v in over.items():
            if k in th and v not in (None, ""):
                th[k] = v
    if isinstance(theme, dict):  # explicit caller overrides win
        th.update({k: v for k, v in theme.items() if k in th})
    return th

def _v2_refs(obj):
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == "ref" and isinstance(v, str): out.append(v)
            elif k == "refs" and isinstance(v, list):
                out += [x for x in v if isinstance(x, str)]
            else: out += _v2_refs(v)
    elif isinstance(obj, list):
        for v in obj: out += _v2_refs(v)
    return out

def validate_report_content_v2(data):
    errors, warnings = [], []
    if not isinstance(data, dict):
        return None, ["report_content must be a JSON object"], warnings
    if data.get("contract") != REPORT_CONTENT_V2_CONTRACT:
        errors.append(f"contract must be {REPORT_CONTENT_V2_CONTRACT!r}")
    meta = data.get("meta") or {}
    if not isinstance(meta, dict):
        errors.append("meta must be an object"); meta = {}
    for f in ("title", "client_name"):
        if not _rc_str(meta.get(f)):
            errors.append(f"meta.{f} is required")
    base = data.get("evidence_base") or {}
    if not isinstance(base, dict):
        errors.append("evidence_base must be an object"); base = {}
    for f in ("people_total", "groups_total"):
        if not isinstance(base.get(f), int) or base.get(f, 0) < 1:
            errors.append(f"evidence_base.{f} must be an integer >= 1")
    theme = data.get("theme") or {}
    if not isinstance(theme, dict):
        errors.append("theme must be an object"); theme = {}
    for k, v in theme.items():
        if k in _V2_THEME_DEFAULTS and k not in ("scale","heading_font",
                "body_font","margin_in") and not re.fullmatch(
                r"[0-9A-Fa-f]{6}", str(v)):
            errors.append(f"theme.{k} must be 6-digit hex")
    if "scale" in theme and not (isinstance(theme["scale"], list)
            and len(theme["scale"]) == 5 and all(re.fullmatch(
            r"[0-9A-Fa-f]{6}", str(x)) for x in theme["scale"])):
        errors.append("theme.scale must be 5 hex colours")
    if "margin_in" in theme and not (isinstance(theme["margin_in"],
            (int, float)) and 0.3 <= theme["margin_in"] <= 1.0):
        errors.append("theme.margin_in must be 0.3-1.0")
    slides = data.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("slides[] must be a non-empty list"); slides = []
    ids = []
    for i, sl in enumerate(slides, 1):
        if not isinstance(sl, dict):
            errors.append(f"slides[{i}] must be an object"); continue
        sid, layout = _rc_str(sl.get("id")), _rc_str(sl.get("layout"))
        if not sid: errors.append(f"slides[{i}].id is required")
        elif sid in ids: errors.append(f"duplicate slide id {sid!r}")
        ids.append(sid)
        if layout not in V2_LAYOUTS:
            errors.append(f"slides[{i}] unknown layout {layout!r}")
        if len(_rc_str(sl.get("kicker"))) > 46:
            errors.append(f"slides[{i}] kicker > 46 chars")
        hmax = 68 if layout == "issue_detail" else 86
        if len(_rc_str(sl.get("headline"))) > hmax:
            errors.append(f"slides[{i}] headline > {hmax} chars")
        if len(_rc_str(sl.get("consider"))) > 162:
            errors.append(f"slides[{i}] consider > 162 chars")
        ev = sl.get("evidence")
        if ev is not None:
            if not isinstance(ev, dict):
                errors.append(f"slides[{i}].evidence must be an object")
            else:
                for f, tot in (("people","people_total"),
                               ("groups","groups_total")):
                    if f in ev and (not isinstance(ev[f], int)
                            or ev[f] < 0 or (isinstance(base.get(tot), int)
                            and ev[f] > base[tot])):
                        errors.append(f"slides[{i}].evidence.{f} "
                                      f"out of range")
                if "times" in ev and (not isinstance(ev["times"], int)
                        or ev["times"] < 0):
                    errors.append(f"slides[{i}].evidence.times invalid")
        if isinstance(sl.get("count"), int):
            for key in ("items", "types", "steps", "offers"):
                if isinstance(sl.get(key), list) and \
                        sl["count"] != len(sl[key]):
                    errors.append(f"slides[{i}] count {sl['count']} != "
                                  f"{len(sl[key])} {key}")
    for i, sl in enumerate(slides, 1):
        if isinstance(sl, dict):
            for r in _v2_refs(sl):
                if r not in ids:
                    errors.append(f"slides[{i}] ref {r!r} not found")
    banned = ((meta.get("lint") or {}).get("banned_words") or [])
    blob = json.dumps(slides, ensure_ascii=False).lower()
    for w in banned:
        if re.search(r"\b" + re.escape(str(w).lower()) + r"\b", blob):
            warnings.append(f"banned word in slides: {w}")
    return data, errors, warnings

def load_report_content(source):
    """Path/str/dict -> (normalized, errors, warnings); /1 and /2."""
    data = source
    if isinstance(source, (str, Path)):
        data = json.loads(Path(source).read_text(encoding="utf-8"))
    if isinstance(data, dict) and data.get("contract") == \
            REPORT_CONTENT_V2_CONTRACT:
        return validate_report_content_v2(data)
    return validate_report_content(data)

def evidence_line(content, ev):
    if not isinstance(ev, dict) or not ev: return ""
    base = content.get("evidence_base") or {}
    parts = []
    if "people" in ev:
        parts.append(f"{ev['people']}/{base.get('people_total','?')} "
                     f"{base.get('people_word','people')}")
    if "groups" in ev:
        parts.append(f"{ev['groups']}/{base.get('groups_total','?')} "
                     f"{base.get('groups_word','groups')}")
    if "times" in ev:
        parts.append(f"{ev['times']} {base.get('times_word','times')}")
    return " · ".join(parts)

def _v2_body_lines(sl):
    skip = {"id","layout","kicker","headline","evidence","notes","ref",
            "refs","icon","icons","tone","count","number","of"}
    lines = []
    def walk(v, key=""):
        if len(lines) >= 14: return
        if isinstance(v, dict):
            head = _rc_str(v.get("head") or v.get("title") or
                           v.get("name") or v.get("label"))
            text = _rc_str(v.get("text") or v.get("detail") or
                           v.get("tagline") or v.get("summary"))
            if head or text:
                lines.append(" — ".join(x for x in (head, text) if x))
                return
            for k, x in v.items():
                if k not in skip: walk(x, k)
        elif isinstance(v, list):
            for x in v: walk(x, key)
        elif isinstance(v, str) and v.strip() and key not in skip:
            lines.append(v.strip())
    for k, v in sl.items():
        if k not in skip: walk(v, k)
    return lines[:14]

def build_report_content_v2_deck(content, theme=None, output_path=None,
                                 title="", project=""):
    """report_content/2 -> PPTX, file order, R0 white frame."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    th = resolve_v2_theme(content, theme if isinstance(theme, dict)
                          else None)
    meta = content.get("meta") or {}
    margin = float(th["margin_in"]); W, H = 13.333, 7.5
    prs = Presentation(); prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    def C(hexv): return RGBColor.from_string(str(hexv).upper())
    def box(slide, x, y, w, h, text, size, color, bold=False,
            fill=None, align=PP_ALIGN.LEFT):
        from pptx.enum.shapes import MSO_SHAPE
        shp = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE if fill else MSO_SHAPE.RECTANGLE,
            Inches(x), Inches(y), Inches(w), Inches(h))
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = C(fill)
        else:
            shp.fill.background()
        shp.line.fill.background(); shp.shadow.inherit = False
        tf = shp.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.05)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        p = tf.paragraphs[0]; p.alignment = align
        r = p.add_run(); r.text = str(text)
        r.font.size = Pt(size); r.font.bold = bold
        r.font.name = th["heading_font"] if bold else th["body_font"]
        r.font.color.rgb = C(color)
        return shp
    built = []
    for page, sl in enumerate(content.get("slides") or [], 1):
        slide = prs.slides.add_slide(blank)
        layout = sl.get("layout")
        ev_line = evidence_line(content, sl.get("evidence"))
        if layout in ("cover", "section_divider", "statement_quote",
                      "closing_photo"):
            box(slide, 0, 0, W, H, "", 12, th["white"], fill=th["primary"])
            box(slide, margin, 0.8, 0.59, 0.06, "", 12, th["accent"],
                fill=th["accent"])
            if layout == "cover":
                box(slide, margin, 1.0, 8, 0.5, meta.get("client_name",""),
                    20, th["accent"], bold=True)
                box(slide, margin, 1.7, 11.5, 1.6,
                    sl.get("title") or meta.get("title",""), 40,
                    th["white"], bold=True)
                box(slide, margin, 3.5, 11, 0.6,
                    sl.get("subtitle") or meta.get("subtitle",""), 22,
                    th["accent"], bold=True)
                box(slide, margin, 4.4, 11, 0.5, sl.get("detail",""),
                    15, th["white"])
                box(slide, margin, 5.4, 8, 0.5, sl.get("tagline",""),
                    15, th["accent"])
                box(slide, margin, 6.5, 11, 0.4,
                    " · ".join(x for x in (meta.get("prepared_by",""),
                    meta.get("date","")) if x), 12, th["white"])
            else:
                box(slide, margin, 0.95, 11, 0.35, sl.get("kicker",""),
                    13, th["accent"], bold=True)
                q = sl.get("quote") or {}
                main = (sl.get("title") or sl.get("headline") or
                        q.get("text",""))
                box(slide, margin, 1.6, 11.5, 1.8, main, 36,
                    th["white"], bold=True)
                rest = [sl.get("summary",""), sl.get("message",""),
                        sl.get("takeaway",""),
                        q.get("attribution","") if main != q.get("text")
                        else ""]
                box(slide, margin, 3.8, 11, 1.2,
                    "\n".join(x for x in rest if x), 16, th["accent"])
            if ev_line:
                box(slide, margin, 6.94, 10.8, 0.3, ev_line, 10,
                    th["accent"])
            box(slide, 11.43, 6.94, 0.6, 0.3, page, 10, th["accent"])
        else:
            box(slide, 0, 0, W, H, "", 12, th["ink"], fill=th["white"])
            box(slide, 0, 0, W, 0.37, "", 12, th["primary"],
                fill=th["primary"])
            box(slide, margin, 0.62, 0.59, 0.06, "", 12, th["accent"],
                fill=th["accent"])
            pills = layout == "issue_detail" and sl.get("evidence")
            box(slide, margin, 0.78, 7.5 if pills else 12.43, 0.3,
                sl.get("kicker",""), 12, th["primary_mid"], bold=True)
            if pills:
                ev, base = sl["evidence"], content["evidence_base"]
                vals = [(f"{ev.get('people','-')}/{base['people_total']}",
                         base.get("people_word","people")),
                        (f"{ev.get('groups','-')}/{base['groups_total']}",
                         base.get("groups_word","groups")),
                        (str(ev.get("times","-")),
                         base.get("times_word","times"))]
                for j, (v, w) in enumerate(vals):
                    box(slide, 8.12 + j * 1.62, 0.50, 1.53, 0.46,
                        f"{v} {w}", 12, th["white"], bold=True,
                        fill=th["primary"], align=PP_ALIGN.CENTER)
            box(slide, margin, 1.10, W - 2 * margin, 1.0,
                sl.get("headline") or sl.get("title",""), 28,
                th["primary"], bold=True)
            lines = _v2_body_lines(sl)
            y = 2.3
            for line in lines:
                box(slide, margin, y, W - 2 * margin, 0.32,
                    "• " + line, 13, th["ink"])
                y += 0.34
                if y > 5.7: break
            if sl.get("consider"):
                box(slide, margin, 5.98, W - 2 * margin, 0.74,
                    f"{meta.get('consider_label','MAY WISH TO CONSIDER')}"
                    f"  {sl['consider']}", 12, th["white"],
                    fill=th["primary"])
            box(slide, margin, 6.86, 10.98, 0.02, "", 8, th["muted"],
                fill=th["muted"])
            footer = ev_line or _rc_str((sl.get("evidence") or {})
                                        .get("note")) or \
                _rc_str(sl.get("footer_text"))
            box(slide, margin, 6.94, 10.82, 0.3, footer, 10, th["muted"])
            box(slide, 11.43, 6.94, 0.49, 0.3, page, 10, th["muted"])
            chip = _rc_str(meta.get("client_short") or
                           meta.get("client_name"))[:14]
            box(slide, 12.04, 6.80, 0.84, 0.5, chip, 8, th["white"],
                bold=True, fill=th["primary"], align=PP_ALIGN.CENTER)
        if _rc_str(sl.get("notes")):
            slide.notes_slide.notes_text_frame.text = sl["notes"]
        built.append(f"{page}:{layout}:{sl.get('id','')}")
    result = {"slides": len(built), "built": built, "warnings": [],
              "output": None}
    if output_path:
        prs.save(output_path); result["output"] = output_path
    return result


def render_design_export(T, brief, design, analysis_text, title, project,
                         source_name, reports_dir, store_upload,
                         persona_loader=None, notes_dir=None,
                         store_write=None):
    """Design-system export expander on the Reports page (office31).

    office33: persona_loader (optional callable from app.py) returns
    {personas, quotes, codebook, respondents, audit_result,
    objectives, config, evp_reason} from project notes, audit-gated.
    Employee Personas PPTX + Persona Summary DOCX then build from
    coded data via rf_persona_report; without it (or on its clear
    ValueError) the old generic-content exporter stays as fallback
    for PPTX and DOCX reports why persona data is missing."""
    with st.expander(T("Design report export (new templates + themes)",
                       "Design report export (template + theme အသစ်)")):
        try:
            from rf_themes import THEME_NAMES, report_theme
            from rf_template_decks import build_template_deck
        except Exception as e:  # guarded: never break the Reports page
            st.warning(f"Design modules unavailable: {e}")
            return
        suggested = suggest_template(brief, design)
        labels = [label for _tid, label in TEMPLATES]
        ids = [tid for tid, _label in TEMPLATES]
        st.caption(T(f"System suggestion: {labels[ids.index(suggested)]} "
                     "(from Brief method / target) — change it if needed.",
                     f"System အကြံ: {labels[ids.index(suggested)]} "
                     "(Brief method / target ကနေ) — လိုရင် ပြောင်းပါ။"))
        pick = st.selectbox(T("Report template", "Report template"),
                            labels, index=ids.index(suggested),
                            key="design_template_pick")
        template_id = ids[labels.index(pick)]
        theme_names = [T("Owner default", "Owner default")] + list(THEME_NAMES)
        theme_pick = st.selectbox(T("Theme", "Theme"), theme_names,
                                  key="design_theme_pick")
        theme = None if theme_pick == theme_names[0] else theme_pick
        # office49: report_content/1 route — researcher-prepared JSON,
        # no AI, uncapped findings-first deck (helper 7644680175).
        _rc_data = None
        with st.expander(T(
                "Full report from report_content.json (no AI)",
                "report_content.json ကနေ full report (AI မပါ)")):
            st.caption(T(
                "Upload notes/report_content.json (contract "
                "report_content/1 or /2): ordered slides, "
                "no AI call; every slide is built.",
                "notes/report_content.json တင်ပါ (contract "
                "report_content/1 or /2) — AI မခေါ်ဘူး၊ slide "
                "အကုန် ဆောက်တယ်။"))
            _up = st.file_uploader(
                "report_content.json", type=["json"],
                key="report_content_upload")
            if _up is not None:
                try:
                    _rc_data = json.loads(
                        _up.getvalue().decode("utf-8"))
                    if store_write is not None:
                        store_write("notes", "report_content.json",
                                    json.dumps(_rc_data,
                                               ensure_ascii=False,
                                               indent=2))
                except Exception as _e:
                    st.error(f"report_content.json unreadable: {_e}")
            if _rc_data is None and notes_dir:
                try:
                    _rc_data = json.loads(
                        (Path(notes_dir) / "report_content.json")
                        .read_text(encoding="utf-8"))
                except Exception:
                    _rc_data = None
            if _rc_data is not None:
                _rc, _errs, _warns = validate_report_content(_rc_data)
                for _e in _errs:
                    st.error(_e)
                for _w in _warns:
                    st.caption(f"⚠️ {_w}")
                if not _errs:
                    st.caption(T(
                        f"{len(_rc['slides'])} slides · "
                        f"{_rc.get('contract','')} — file order.",
                        f"Slide {len(_rc['slides'])} · "
                        f"{_rc.get('contract','')} — file order အတိုင်း။"))
                    if st.button(T("Generate full report (no AI)",
                                   "Full report ထုတ်ပါ (AI မပါ)"),
                                 key="report_content_generate"):
                        _rdir = Path(reports_dir)
                        _rdir.mkdir(parents=True, exist_ok=True)
                        _stem = re.sub(r"[^A-Za-z0-9_-]+", "_",
                                       title).strip("_") or "report"
                        _path = _rdir / f"{_stem}_full-report.pptx"
                        try:
                            _res = build_report_content_deck(
                                _rc, theme=theme,
                                output_path=str(_path),
                                personas_fallback=
                                load_personas_fallback(notes_dir),
                                title=title, project=project)
                            try:
                                store_upload("reports", _path.name)
                            except Exception:
                                pass
                            st.success(
                                f"Done — {_path.name} · "
                                f"{_res['slides']} slides")
                            st.download_button(
                                T("Download", "Download"),
                                data=_path.read_bytes(),
                                file_name=_path.name,
                                mime="application/vnd.openxmlformats-"
                                "officedocument.presentationml."
                                "presentation",
                                key="report_content_download")
                        except Exception as _e:
                            st.error("Full report failed: "
                                     f"{type(_e).__name__}: {_e}")
        _theme_sel = None
        try:  # office46: kept themes/quotes only, base stated
            import rf_themes_extract as _rfth
            _theme_sel = _rfth.load_selected(notes_dir)
            _cap = _rfth.base_caption(_theme_sel)
            if _cap:
                st.caption(T(_cap[0], _cap[1]))
        except Exception:
            _theme_sel = None
        content, findings, quotes, recs = build_content(
            template_id, brief, analysis_text, title, project, source_name,
            theme_selection=_theme_sel)
        # office41: per-slide design picker — suggested designs per
        # slide first, all designs available; choices saved to
        # notes/report_slide_designs.json. PPTX templates only; the
        # coded-data persona deck keeps its own fixed shape.
        # office42: per-slide PREVIEW before Generate + typed edit
        # instruction (ဘယ်လိုပြင်မလဲ) saved to
        # notes/report_slide_edits.json; deterministic hide/title/
        # headline/note only — no AI rewrite, evidence untouched.
        slide_designs, adapt, slide_edits = None, None, None
        if template_id.startswith("report-"):
            try:
                import rf_slide_picker as rfsp
                from rf_template_decks import slide_plan
                plan = slide_plan(template_id, content)
                saved = rfsp.load_choices(notes_dir, template_id)
                saved_edits = rfsp.load_edits(notes_dir, template_id)
                try:
                    preview_theme = (
                        report_theme(theme, client_name=project or
                                     "Client") if theme else None)
                    if preview_theme is None:
                        from rf_report_design import DEFAULT_THEME
                        preview_theme = DEFAULT_THEME
                except Exception:
                    preview_theme = None
                with st.expander(T(
                        f"Slide preview + designs ({len(plan)} "
                        "slides) — see & fix before generating",
                        f"Slide preview + design ({len(plan)} "
                        "slide) — မထုတ်ခင် ကြည့်ပြီး ပြင်ပါ")):
                    if template_id == "report-employee-personas":
                        st.caption(T(
                            "Applies to the generic template deck; "
                            "the coded-data persona deck keeps its "
                            "own shape.",
                            "Generic template deck အတွက်ပဲ; "
                            "coded-data persona deck က သူ့ပုံစံအတိုင်း "
                            "ဆက်ရှိမယ်။"))
                    picked, typed = rfsp.render_slide_editor(
                        T, template_id, plan, saved, saved_edits,
                        theme=preview_theme)
                if picked != saved:
                    rfsp.save_choices(store_write, notes_dir,
                                      template_id, picked)
                if typed != saved_edits:
                    rfsp.save_edits(store_write, notes_dir,
                                    template_id, typed)
                slide_designs = picked or None
                slide_edits = {k: rfsp.parse_instruction(v)
                               for k, v in typed.items()} or None
                adapt = rfsp.adapt_item
            except Exception as e:  # picker never breaks export
                st.warning(f"Slide picker unavailable: {e}")
        if not st.button(T("Generate design report",
                           "Design report ထုတ်ပါ"),
                         key="design_generate_btn"):
            return
        reports_dir = Path(reports_dir)
        reports_dir.mkdir(parents=True, exist_ok=True)
        stem = re.sub(r"[^A-Za-z0-9_-]+", "_", title).strip("_") or "report"
        try:
            with st.spinner(T("Generating...", "ထုတ်နေပါတယ်...")):
                if template_id == "docx-persona-summary" and persona_loader is not None:
                    path, mime = _build_persona_docx(
                        persona_loader, title, reports_dir, stem, T)
                elif template_id.startswith("docx-"):
                    path, mime = _build_docx(
                        template_id, theme, report_theme, brief, title,
                        project, source_name, findings, quotes, recs,
                        reports_dir, stem)
                elif template_id == "report-employee-personas" and persona_loader is not None:
                    path, mime = _build_persona_deck(
                        persona_loader, theme, title, project,
                        reports_dir, stem, T)
                    if path is None:  # fallback: generic-content deck
                        path = reports_dir / f"{stem}_{template_id}.pptx"
                        result = build_template_deck(
                            template_id, content, theme=theme,
                            output_path=str(path),
                            slide_designs=slide_designs, adapt=adapt,
                            slide_edits=slide_edits)
                        mime = ("application/vnd.openxmlformats-officedocument"
                                ".presentationml.presentation")
                        st.caption(T(
                            f"Slides built: {result.get('slides')} · "
                            f"skipped (no data): "
                            f"{', '.join(result.get('skipped') or []) or 'none'}",
                            f"Slide {result.get('slides')} ခု · "
                            f"data မရှိလို့ ကျော်တာ: "
                            f"{', '.join(result.get('skipped') or []) or 'မရှိ'}"))
                        for _fb in (result.get("design_fallbacks")
                                    or []):
                            st.caption(f"⚠️ {_fb}")
                        for _ea in (result.get("edits_applied")
                                    or []):
                            st.caption(f"✏️ {_ea}")
                elif template_id.startswith("excel-"):
                    path, mime = _build_excel(
                        theme, report_theme, title, project,
                        reports_dir, stem)
                else:
                    path = reports_dir / f"{stem}_{template_id}.pptx"
                    result = build_template_deck(
                        template_id, content, theme=theme,
                        output_path=str(path),
                        slide_designs=slide_designs, adapt=adapt,
                        slide_edits=slide_edits)
                    mime = ("application/vnd.openxmlformats-officedocument"
                            ".presentationml.presentation")
                    st.caption(T(
                        f"Slides built: {result.get('slides')} · "
                        f"skipped (no data): "
                        f"{', '.join(result.get('skipped') or []) or 'none'}",
                        f"Slide {result.get('slides')} ခု · "
                        f"data မရှိလို့ ကျော်တာ: "
                        f"{', '.join(result.get('skipped') or []) or 'မရှိ'}"))
                    for _fb in (result.get("design_fallbacks")
                                or []):
                        st.caption(f"⚠️ {_fb}")
                    for _ea in (result.get("edits_applied") or []):
                        st.caption(f"✏️ {_ea}")
        except Exception as e:
            st.error(f"Design export failed: {type(e).__name__}: {e}")
            return
        try:
            store_upload("reports", path.name)
        except Exception:
            pass
        st.success(f"Done — {path.name}")
        st.download_button(T("Download", "Download"), data=path.read_bytes(),
                           file_name=path.name, mime=mime,
                           key="design_download_btn")


def _persona_data_or_fallback(persona_loader, T):
    """(data, None) or (None, reason) — never invents personas."""
    try:
        return persona_loader(), None
    except Exception as e:
        return None, str(e)


def _build_persona_deck(persona_loader, theme, title, project,
                        reports_dir, stem, T):
    """Employee Personas PPTX from coded data (office33); falls back
    to the generic-content deck with a clear message when persona
    data is missing / audit has not passed."""
    data, reason = _persona_data_or_fallback(persona_loader, T)
    path = reports_dir / f"{stem}_report-employee-personas.pptx"
    mime = ("application/vnd.openxmlformats-officedocument"
            ".presentationml.presentation")
    if data is None:
        st.warning(T(
            f"Persona data not ready ({reason}) — generic template "
            "deck built instead; finish mapping/coding/audit on 3.3 "
            "for the real persona deck.",
            f"Persona data မပြင်ဆင်ရသေးဘူး ({reason}) — generic "
            "template deck ပဲ ထုတ်ထားတယ်; persona deck အစစ်အတွက် "
            "3.3 မှာ mapping/coding/audit အရင် ပြီးအောင်လုပ်ပါ။"))
        return None, None  # caller builds generic deck
    from rf_persona_report import build_persona_deck
    result = build_persona_deck(
        data["personas"], data["quotes"], data["codebook"], path,
        respondents=data.get("respondents"),
        audit_result=data.get("audit_result"),
        objectives=data.get("objectives"), theme=theme,
        config=data.get("config"),
        title=f"{title} — Employee Personas", project=project)
    rep = result.get("persona_report", {})
    st.caption(T(
        f"Slides built: {result.get('slides')} · personas "
        f"{rep.get('personas_shown')} · base {rep.get('mapped')} of "
        f"{rep.get('total')} · EVP source: {data.get('evp_reason', '')}",
        f"Slide {result.get('slides')} ခု · persona "
        f"{rep.get('personas_shown')} ခု · base {rep.get('mapped')} / "
        f"{rep.get('total')} · EVP အရင်းအမြစ်: {data.get('evp_reason', '')}"))
    for skipped in rep.get("skipped_personas", []):
        st.caption(T(f"Skipped: {skipped}", f"ကျော်ခဲ့တာ: {skipped}"))
    return path, mime


def _build_persona_docx(persona_loader, title, reports_dir, stem, T):
    """Persona Summary DOCX from coded data (office33). No fallback
    content exists for DOCX personas — clear error, never invented."""
    data, reason = _persona_data_or_fallback(persona_loader, T)
    if data is None:
        raise ValueError(
            "Persona Summary needs mapped persona data (%s) — finish "
            "mapping/coding/audit on 3.3 first." % reason)
    from rf_persona_report import build_persona_docx
    path = reports_dir / f"{stem}_docx-persona-summary.docx"
    _, rep = build_persona_docx(
        data["personas"], data["quotes"], data["codebook"], path,
        respondents=data.get("respondents"),
        audit_result=data.get("audit_result"),
        objectives=data.get("objectives"),
        title=f"{title} — Employee Personas")
    st.caption(T(
        f"Personas {rep.get('personas_shown')} · base "
        f"{rep.get('mapped')} of {rep.get('total')}",
        f"Persona {rep.get('personas_shown')} ခု · base "
        f"{rep.get('mapped')} / {rep.get('total')}"))
    for skipped in rep.get("skipped_personas", []):
        st.caption(T(f"Skipped: {skipped}", f"ကျော်ခဲ့တာ: {skipped}"))
    return path, ("application/vnd.openxmlformats-officedocument"
                  ".wordprocessingml.document")


def _theme_obj(theme, report_theme, project):
    if theme is None:
        from rf_report_design import DEFAULT_THEME
        return DEFAULT_THEME
    return report_theme(theme, client_name=project or "Client")


def _build_docx(template_id, theme, report_theme, brief, title, project,
                source_name, findings, quotes, recs, reports_dir, stem):
    th = _theme_obj(theme, report_theme, project)
    path = reports_dir / f"{stem}_{template_id}.docx"
    date = datetime.date.today().strftime("%d %b %Y")
    key_quotes = [{"quote": q, "tag": "Proof (one per finding)", "source": source_name} for q in quotes[:3]]
    if template_id == "docx-persona-summary":
        # No persona mapping data is passed here; never invent personas.
        raise ValueError("Persona Summary needs mapped persona data "
                         "(Stage 3 persona mapping) — not in this analysis.")
    if template_id == "docx-immersion-summary":
        from rf_docx_design import build_immersion_summary
        build_immersion_summary(
            str(path), theme=th, project=project, title=title, date=date,
            mindset_label="KEY FINDINGS",
            mindset_text=findings[0] if findings else title,
            snapshot=[("Project", project), ("Source", source_name),
                      ("Method", str(brief.get("methodology", ""))),
                      ("Target", str(brief.get("target_audience", "")))],
            moments=[{"time": "", "moment": f, "observation": "",
                      "quote": quotes[i] if i < len(quotes) else "",
                      "source": source_name}
                     for i, f in enumerate(findings[:5])],
            insights=[(f, "", recs[i] if i < len(recs) else "")
                      for i, f in enumerate(findings[:5])],
            key_quotes=key_quotes, source_line=f"Source: {source_name}")
    else:
        from rf_docx_design import build_idi_report
        build_idi_report(
            str(path), theme=th, project=project, idi_label=title,
            topic=str(brief.get("objectives", ""))[:120], moderator="",
            date=date,
            snapshot=[("Project", project), ("Source", source_name),
                      ("Method", str(brief.get("methodology", ""))),
                      ("Target", str(brief.get("target_audience", "")))],
            gains_intro="", gains=[],
            findings=[{"title": f, "paragraphs": [],
                       "quote": quotes[i] if i < len(quotes) else "",
                       "source": source_name}
                      for i, f in enumerate(findings[:6])],
            customer_needs=[], market_needs=[],
            actions=[(r, "") for r in recs], key_quotes=key_quotes, missing=(),
            source_line=f"Source: {source_name}")
    return path, ("application/vnd.openxmlformats-officedocument"
                  ".wordprocessingml.document")


def _build_excel(theme, report_theme, title, project, reports_dir, stem):
    from rf_excel_design import build_observation_workbook
    th = _theme_obj(theme, report_theme, project)
    path = reports_dir / f"{stem}_excel-observation-notes.xlsx"
    # Empty log template: no observation rows exist in the analysis, and
    # rows are never invented. Researcher fills the log in Excel/app.
    build_observation_workbook(str(path), theme=th, title=title,
                               project=project, rows=(), actions=())
    return path, ("application/vnd.openxmlformats-officedocument"
                  ".spreadsheetml.sheet")
