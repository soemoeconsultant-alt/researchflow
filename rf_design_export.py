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


def _parse_items(lines, limit=8):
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
    return out[:limit]


def _bullets(lines, limit=6):
    """Item texts only — quote/Priority sub-bullets are not items."""
    return [it["text"] for it in _parse_items(lines, limit=limit)]


def _quotes(text, limit=6):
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
    return out[:limit]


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
    headings = [h for h, _ in secs if h.lower() != "analysis"][:10]
    finding_items, rec_items = [], []
    for head, lines in secs:
        low = head.lower()
        if "recommend" in low or "action plan" in low:
            rec_items += _parse_items(lines, limit=6)
        elif "quote" in low:
            continue  # quotes are proof, never findings
        elif any(k in low for k in ("finding", "insight", "summary",
                                    "conclusion", "key", "implication")):
            finding_items += _parse_items(lines)
    if not finding_items:
        for head, lines in secs:
            if "quote" in head.lower() or "recommend" in head.lower():
                continue
            finding_items += _parse_items(lines, limit=3)
            if len(finding_items) >= 6:
                break
    finding_items = [it for it in finding_items if it["text"]][:8]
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
                           "sub": "respondents (n=, as analysed)"})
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
            for i, it in enumerate(finding_items[:6])]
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
                for i, it in enumerate(rec_items[:6])]}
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
