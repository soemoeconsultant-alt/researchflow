"""Template deck builders — 20 report template types (16 PPTX + 4 stubs).

Each builder is separate and removable: delete its function + its
TEMPLATE_DECKS entry and nothing else changes. Builders reuse the
existing slide functions only:

  rf_report_design   cover, divider, heroes, chart, evidence, persona,
                     positioning map, data table, dashboard
  rf_buyer_persona   buyer persona, target persona
  rf_analysis_design audience profile, segment needs, word cloud,
                     behaviour journey
  rf_more_design     agenda, recommendations, photo, heatmap, trend,
                     funnel, EVP gap, matrix, timeline, JAR, blind test,
                     closing, factor/path, before/after, archetype
  rf_themes          23 PowerPoint themes (pass theme="Facet" etc.)

Content is one dict per deck. ``meta`` holds title/subtitle/project/
date/sample. Every other key named in a builder's sequence holds either
one slide dict (kwargs for that slide function, minus theme/project/
date/page which are injected) or, for repeat steps, a list of slide
dicts — one slide each (personas, charts, evidence, concepts...).
Missing content is SKIPPED and reported, never faked: the result dict
lists built / skipped sections and every design gap (a section whose
ideal slide type does not exist yet, built with the closest existing
function and flagged here and in the report).

Evidence rules stay in the slide functions (base N=, small-base (*),
% from counts). Numbers arrive pre-counted from Python analysis;
this module never invents a number, quote or finding.

NOTE on count: rf_templates.py has 20 report templates = 16 PPTX +
3 DOCX + 1 Excel. The 4 non-PPTX types are stubs below.
"""
import inspect
import re

from rf_report_design import (
    DEFAULT_THEME, ReportTheme, create_presentation, save_report,
    add_cover_slide, add_section_divider, add_headline_hero_slide,
    add_chart_slide, add_evidence_slide, add_persona_slide,
    add_positioning_map_slide, add_data_table_slide, add_dashboard_slide,
)
from rf_buyer_persona import add_buyer_persona_slide, add_target_persona_slide
from rf_analysis_design import (
    add_audience_profile_slide, add_segment_needs_slide,
    add_word_cloud_slide, add_behaviour_journey_slide,
)
from rf_more_design import (
    add_agenda_slide, add_archetype_slide, add_before_after_slide,
    add_blind_test_slide, add_closing_slide, add_evp_gap_slide,
    add_factor_path_slide, add_funnel_slide, add_heatmap_slide,
    add_jar_slide, add_matrix_slide, add_photo_slide,
    add_recommendations_slide, add_timeline_slide, add_trend_slide,
)

# kind -> slide function. Add a kind here when a new slide type lands.
_SLIDE_KINDS = {
    "cover": add_cover_slide,
    "divider": add_section_divider,
    "heroes": add_headline_hero_slide,
    "chart": add_chart_slide,
    "evidence": add_evidence_slide,
    "persona": add_persona_slide,
    "buyer_persona": add_buyer_persona_slide,
    "target_persona": add_target_persona_slide,
    "map": add_positioning_map_slide,
    "table": add_data_table_slide,
    "dashboard": add_dashboard_slide,
    "audience": add_audience_profile_slide,
    "segment_needs": add_segment_needs_slide,
    "word_cloud": add_word_cloud_slide,
    "journey": add_behaviour_journey_slide,
    "agenda": add_agenda_slide,
    "recommendations": add_recommendations_slide,
    "photo": add_photo_slide,
    "heatmap": add_heatmap_slide,
    "trend": add_trend_slide,
    "funnel": add_funnel_slide,
    "evp_gap": add_evp_gap_slide,
    "matrix": add_matrix_slide,
    "timeline": add_timeline_slide,
    "jar": add_jar_slide,
    "blind_test": add_blind_test_slide,
    "closing": add_closing_slide,
    "factor_path": add_factor_path_slide,
    "before_after": add_before_after_slide,
    "archetype": add_archetype_slide,
}


def _clean_md(v):
    """Deck text without markdown markers (words unchanged)."""
    s = str(v or "").strip()
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^\s*>\s?", "", s)
    s = re.sub(r"^\s*(?:[-*•]|\d+[.)])\s+", "", s)
    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
    s = re.sub(r"__(.*?)__", r"\1", s)
    return s.replace("**", "").replace("`", "").strip()


def _clean_item(item):
    if isinstance(item, dict):
        return {k: _clean_item(v) for k, v in item.items()}
    if isinstance(item, (list, tuple)):
        return type(item)(_clean_item(v) for v in item) \
            if isinstance(item, tuple) else [_clean_item(v) for v in item]
    if isinstance(item, str):
        return _clean_md(item)
    return item


def _resolve_theme(theme):
    """None -> owner default; str -> PowerPoint theme name (rf_themes)."""
    if theme is None:
        return DEFAULT_THEME
    if isinstance(theme, ReportTheme):
        return theme
    if isinstance(theme, str):
        from rf_themes import report_theme
        return report_theme(theme)
    raise TypeError("theme must be None, a theme name, or ReportTheme")


def _call(prs, theme, kind, item, section, project, date, page):
    fn = _SLIDE_KINDS[kind]
    kwargs = dict(item)
    kwargs.setdefault("section", section)
    params = inspect.signature(fn).parameters
    for key, value in (("project", project), ("date", date),
                       ("page", page)):
        if key in params:
            kwargs.setdefault(key, value)
    kwargs = {k: v for k, v in kwargs.items() if k in params}
    return fn(prs, theme, **kwargs)


def _slide_key(key, repeat, idx):
    return f"{key}#{idx}" if repeat else key


def slide_plan(template_id, content):
    """Planned slides for this template + content, in build order:
    [{slide_key, section, kind (default design), key, item}].
    Mirrors _build exactly (empty sections skipped, cover always),
    so the per-slide picker lists the slides that will be built."""
    sequence = SEQUENCES.get(template_id)
    if sequence is None:
        return []
    content = content or {}
    meta = content.get("meta", {})
    plan = []
    for step in sequence:
        section, kind, key = step[0], step[1], step[2]
        repeat = len(step) > 3 and step[3] == "repeat"
        if kind == "cover":
            item = dict(content.get("cover", {}))
            item.setdefault("title", meta.get("title", ""))
            item.setdefault("subtitle", meta.get("subtitle", ""))
            plan.append({"slide_key": key, "section": section,
                         "kind": kind, "key": key, "item": item})
            continue
        raw = content.get(key)
        if raw is None or raw == [] or raw == {}:
            continue
        if kind in ("agenda", "recommendations") and isinstance(
                raw, list):
            raw = {"items": raw}
        items = raw if repeat else [raw]
        for idx, item in enumerate(items):
            plan.append({
                "slide_key": _slide_key(key, repeat, idx),
                "section": section if not repeat else
                f"{section} ({idx + 1} of {len(items)})",
                "kind": kind, "key": key, "item": item})
    return plan


def _build(template_id, sequence, content, theme=None, output_path=None,
           slide_designs=None, adapt=None, slide_edits=None):
    """Walk one template sequence. Returns result dict (see module doc).

    slide_designs: optional {slide_key: kind} per-slide design
    choices (rf_slide_picker); adapt(item, from_kind, to_kind,
    section) shapes the item for the chosen design, or returns None
    to fall back to the default design (reported, never empty).

    slide_edits: optional {slide_key: parsed instruction} from
    rf_slide_picker.parse_instruction — hide skips the slide,
    title/headline override, note goes to PowerPoint speaker notes.
    Evidence fields are never touched."""
    theme = _resolve_theme(theme)
    content = content or {}
    meta = content.get("meta", {})
    project = meta.get("project", meta.get("title", ""))
    date = meta.get("date", "")
    prs = create_presentation()
    built, skipped, gaps, fallbacks = [], [], [], []
    hidden, edits_applied = [], []
    page = 0

    def _emit(section, kind, key, repeat, idx, item):
        nonlocal page
        skey = _slide_key(key, repeat, idx)
        edit = (slide_edits or {}).get(skey) or {}
        if edit.get("hide"):
            hidden.append(section)
            skipped.append(f"{section} (hidden by editor)")
            edits_applied.append(f"{section}: hidden")
            return
        if edit.get("title") or edit.get("headline"):
            item = dict(item) if isinstance(item, dict) else {
                "headline": str(item)}
            if edit.get("title"):
                item["title"] = edit["title"]
                item["headline"] = edit["title"]
                edits_applied.append(f"{section}: title changed")
            if edit.get("headline"):
                item["headline"] = edit["headline"]
                item.setdefault("title", edit["headline"])
                edits_applied.append(f"{section}: headline changed")
        chosen = (slide_designs or {}).get(skey, kind)
        if chosen != kind and chosen in _SLIDE_KINDS and adapt:
            shaped = adapt(item, kind, chosen, section)
            if shaped is None:
                fallbacks.append(
                    f"{section}: no data for '{chosen}' design, "
                    f"default '{kind}' used")
            else:
                kind, item = chosen, shaped
        page += 1
        _call(prs, theme, kind, _clean_item(item), section, project,
              date, page)
        built.append(section)
        note = str(edit.get("note") or "").strip()
        if note:
            try:
                notes_tf = prs.slides[-1].notes_slide \
                    .notes_text_frame
                existing = notes_tf.text.strip()
                notes_tf.text = (existing + "\n" if existing else "") \
                    + f"Editor note: {note}"
                edits_applied.append(
                    f"{section}: editor note in speaker notes")
            except Exception:
                fallbacks.append(
                    f"{section}: editor note could not be saved")

    for step in sequence:
        section, kind, key = step[0], step[1], step[2]
        repeat = len(step) > 3 and step[3] == "repeat"
        gap = step[4] if len(step) > 4 else ""
        if gap:
            gaps.append(f"{section}: {gap}")
        if kind == "cover":
            item = dict(content.get("cover", {}))
            item.setdefault("title", meta.get("title", ""))
            item.setdefault("subtitle", meta.get("subtitle", ""))
            item.setdefault("prepared_by", meta.get("prepared_by", ""))
            item.setdefault("role", meta.get("role", ""))
            item.setdefault("date", date)
            item.setdefault("sample", bool(meta.get("sample")))
            _emit(section, kind, key, repeat, 0, item)
            continue
        raw = content.get(key)
        if raw is None or raw == [] or raw == {}:
            skipped.append(section)
            continue
        if kind == "agenda" and isinstance(raw, list):
            raw = {"items": raw}
        elif kind == "recommendations" and isinstance(raw, list):
            raw = {"items": raw}
        items = raw if repeat else [raw]
        for idx, item in enumerate(items):
            _emit(section, kind, key, repeat, idx, item)
    result = {"template_id": template_id, "prs": prs, "slides": page,
              "built": built, "skipped": skipped, "gaps": gaps,
              "hidden": hidden, "edits_applied": edits_applied,
              "design_fallbacks": fallbacks, "output": None}
    if output_path:
        result["output"] = save_report(prs, output_path)
    return result


# ------------------------------------------------------------ sequences
# (section as in rf_templates.py, slide kind, content key[, repeat[, gap]])
# GAP = ideal slide type does not exist yet; closest existing used.

_EMPLOYEE_PERSONAS = [
    ("Cover", "cover", "cover"),
    ("Agenda", "agenda", "agenda"),
    ("Overview & objective", "heroes", "overview"),
    ("Scope & quota", "table", "scope"),
    ("Findings summary", "heroes", "findings_summary"),
    ("Culture, values, motivations, challenges", "evidence",
     "culture_evidence", "repeat"),
    ("Key questions — root causes & impact", "evidence",
     "key_questions", "repeat"),
    ("Persona cards (one per persona)", "persona", "personas", "repeat"),
    ("EVP gap — Promised vs Felt", "evp_gap", "evp_gap"),
    ("Framework matrix", "matrix", "framework_matrix"),
    ("Marketing matrix", "matrix", "marketing_matrix"),
    ("Key takeaway", "heroes", "key_takeaway"),
    ("Recommendations — STAGE 1 Quick Wins first", "recommendations",
     "recommendations"),
    ("Appendix", "table", "appendix", "repeat"),
]

_QUAL_CONCEPT_TEST = [
    ("Cover", "cover", "cover"),
    ("Background & objective", "heroes", "background"),
    ("Target market", "audience", "target_market"),
    ("Summary & strategic context", "heroes", "summary"),
    ("Market opportunity", "chart", "market_opportunity"),
    ("Target persona", "target_persona", "target_personas", "repeat"),
    ("Core behavioral triggers", "evidence", "triggers", "repeat"),
    ("Consumer's desired target", "evidence", "desired_target", "repeat"),
    ("Brand mapping & competitor insights", "map", "brand_mapping"),
    ("Brand loyalties", "chart", "brand_loyalties"),
    ("Brand personification", "evidence", "personification", "repeat"),
    ("Evaluation metrics", "table", "evaluation_metrics"),
    ("Per-concept results", "chart", "concept_results", "repeat"),
    ("Blind product test", "blind_test", "blind_test"),
    ("Recommendations", "recommendations", "recommendations"),
    ("Thank you", "closing", "closing"),
]

_QUANT_FULL = [
    ("Cover", "cover", "cover"),
    ("Section divider", "divider", "divider"),
    ("Timeline", "timeline", "timeline"),
    ("Executive summary", "heroes", "executive_summary"),
    ("Method & sample", "audience", "method_sample"),
    ("One question = one slide", "chart", "questions", "repeat"),
    ("Segment splits", "segment_needs", "segment_splits"),
    ("JAR / sensory battery (CLT only)", "jar", "jar_battery", "repeat"),
    ("Blind test trio (CLT only)", "blind_test", "blind_test"),
    ("Pain points (VOC table)", "evidence", "pain_points", "repeat"),
    ("Evaluation slides", "heroes", "evaluation", "repeat"),
    ("Recommendations / action plan", "recommendations",
     "recommendations"),
    ("Appendix — full data tables", "table", "appendix", "repeat"),
]

_TOPLINE_UA = [
    ("Cover", "cover", "cover"),
    ("Outlines", "agenda", "agenda"),
    ("Setup", "table", "setup"),
    ("Key insight summary", "heroes", "key_insights"),
    ("Persona section", "buyer_persona", "personas", "repeat"),
    ("Missions — How & Why", "evidence", "missions", "repeat"),
    ("Competitive landscape", "map", "competitive_landscape"),
    ("Recommendations", "recommendations", "recommendations"),
]

_QUANT_TRACKER = [
    ("Headline finding", "heroes", "headline"),
    ("Methodology", "table", "methodology"),
    ("KPI funnel", "funnel", "kpi_funnel"),
    ("Factor analysis", "factor_path", "factor_analysis"),
    ("Path analysis", "factor_path", "path_analysis"),
    ("Per-segment blocks", "trend", "segment_blocks", "repeat"),
    ("Touchpoints", "dashboard", "touchpoints"),
    ("Campaign evaluation", "chart", "campaign_evaluation"),
    ("Key findings — business implications", "evidence",
     "key_finding_slides", "repeat"),
    ("Recommendations — CAPITALISE", "recommendations",
     "recommendations"),
    ("Appendix", "table", "appendix", "repeat"),
]

_TVC_EFFECTIVENESS = [
    ("Table of contents", "agenda", "agenda"),
    ("Background & objectives", "heroes", "background"),
    ("Research design", "table", "research_design"),
    ("Screening / quota", "table", "screening"),
    ("Key findings", "heroes", "key_findings"),
    ("Adoption-level journey", "journey", "adoption_journey"),
    ("Profile", "audience", "profile"),
    ("Brand awareness %", "before_after", "awareness", "repeat"),
    ("Stakeholder discussion", "evidence", "discussion", "repeat"),
    ("Usage", "chart", "usage", "repeat"),
    ("Conclusions", "recommendations", "conclusions"),
    ("Appendices", "table", "appendix", "repeat"),
]

_ONE_SEGMENT_DEEP_DIVE = [
    ("Cover", "cover", "cover"),
    ("Personality & values", "target_persona", "persona"),
    ("Aspirations", "evidence", "aspirations", "repeat"),
    ("Daily lifestyle", "photo", "lifestyle", "repeat"),
    ("Monthly budget", "dashboard", "budget"),
    ("Fashion & brands", "word_cloud", "brands"),
    ("Idols & media consumption", "dashboard", "media"),
    ("Roles & occasions", "evidence", "occasions", "repeat"),
    ("Brand choice", "chart", "brand_choice"),
    ("Impression toward new products", "evidence", "new_products",
     "repeat"),
    ("Role of other categories", "evidence", "other_categories",
     "repeat"),
]

_PROGRAMME_EVALUATION = [
    ("Cover", "cover", "cover"),
    ("Section divider", "divider", "divider"),
    ("Timeline", "timeline", "timeline"),
    ("Current vs new overview", "table", "current_vs_new"),
    ("Executive summary", "heroes", "executive_summary"),
    ("Behaviour / usage / feedback analysis", "chart", "behaviour",
     "repeat"),
    ("Pain points (VOC table)", "evidence", "pain_points", "repeat"),
    ("Evaluation per tier / section", "heroes", "tier_evaluation",
     "repeat"),
    ("Sentiment & feedback", "word_cloud", "sentiment"),
    ("Recommendations / action plan", "recommendations",
     "recommendations"),
    ("Closing divider", "divider", "closing"),
]

_QUAL_SHOPPER_FULL = [
    ("Cover & agenda", "cover", "cover"),
    ("Business objectives", "heroes", "objectives"),
    ("Method", "table", "method"),
    ("Target group definition", "audience", "target_group"),
    ("Target shopper personas", "buyer_persona", "personas", "repeat"),
    ("Per-segment profile & diary summary", "photo", "diary",
     "repeat"),
    ("Shopping missions by channel", "journey", "missions"),
    ("How they usually shop", "evidence", "shopping_habits", "repeat"),
    ("Findings illustrations", "photo", "findings", "repeat"),
    ("Recommendations", "recommendations", "recommendations"),
    ("Appendix — fieldwork record", "table", "appendix", "repeat"),
]

_B2B_QUAL = [
    ("Cover & study snapshot", "cover", "cover"),
    ("Objectives & what this study delivers", "heroes", "objectives"),
    ("Who we spoke to", "audience", "sample"),
    ("Key insights", "heroes", "key_insights"),
    ("Business personas (one per type)", "persona", "personas",
     "repeat"),
    ("Market assumptions vs reality", "table", "assumptions_vs_reality"),
    ("Supply channels & landscape", "map", "landscape"),
    ("Barriers & needs", "segment_needs", "barriers_needs"),
    ("Core finding", "evidence", "core_finding", "repeat"),
    ("Opportunities & recommendations", "recommendations",
     "recommendations"),
    ("Wrap-up", "heroes", "wrap_up"),
]

_TRADE_POSM_QUAL = [
    ("Cover & contents", "cover", "cover"),
    ("Background & objective", "heroes", "background"),
    ("Methodology", "table", "methodology"),
    ("Findings by region", "evidence", "region_findings", "repeat"),
    ("Retailer influence on brand choice", "chart", "retailer_influence"),
    ("Display style & display rules", "photo", "display_rules",
     "repeat"),
    ("Top-selling brands & illicit trade", "table", "top_brands"),
    ("Packaging perception", "evidence", "packaging", "repeat"),
    ("Design evaluation", "chart", "design_evaluation"),
    ("Display position", "evidence", "display_position", "repeat"),
    ("Way forward", "recommendations", "recommendations"),
]

_QUANT_SEGMENTATION = [
    ("Cover & contents", "cover", "cover"),
    ("Background & objective", "heroes", "background"),
    ("Methodology", "table", "methodology"),
    ("Market size", "heroes", "market_size"),
    ("Segmentation method", "table", "segmentation_method"),
    ("Segment list & key highlight", "segment_needs", "segments"),
    ("Comparable clusters table", "table", "clusters_table"),
    ("Per-cluster repeat block", "persona", "clusters", "repeat"),
    ("Consumer demand map", "map", "demand_map"),
    ("Per-category summaries", "chart", "category_summaries", "repeat"),
    ("Brand-to-segment management", "table", "brand_management"),
    ("Key findings — business implications", "evidence",
     "key_finding_slides", "repeat"),
    ("Appendix — full tables", "table", "appendix", "repeat"),
]

_BRAND_STUDY = [
    ("Cover", "cover", "cover"),
    ("Background & objective", "heroes", "background"),
    ("Method & who we talked to", "audience", "method"),
    ("User personas by variant / segment", "buyer_persona", "personas",
     "repeat"),
    ("Brand perception & personality", "chart", "perception",
     "repeat"),
    ("Competitor analysis matrix", "matrix", "competitor_matrix"),
    ("Perceptual brand mapping per segment", "map", "brand_maps",
     "repeat"),
    ("Archetype framework (only if measured)", "archetype",
     "archetypes"),
    ("NPD prioritisation matrix", "matrix", "npd_matrix"),
    ("Key findings — business implications", "evidence",
     "key_finding_slides", "repeat"),
    ("Recommendations", "recommendations", "recommendations"),
]

_QUAL_UA_FULL = [
    ("Cover", "cover", "cover"),
    ("Goal / background & objectives", "heroes", "background"),
    ("Methodology & sample", "audience", "methodology"),
    ("Lifestyle & shifting priorities", "evidence", "lifestyle",
     "repeat"),
    ("Segment introduction & targeting strategy", "segment_needs",
     "segments"),
    ("Summary of segment / category insight", "heroes", "summary"),
    ("Repeat block — deep insights", "evidence", "deep_insights",
     "repeat"),
    ("Repeat block — occasions, needs & the why", "evidence",
     "occasions", "repeat"),
    ("Repeat block — landscape, channels & brand journey", "journey",
     "brand_journey"),
    ("Repeat block — wishlist / buying habits", "word_cloud", "wishlist"),
    ("Strategy", "heroes", "strategy"),
    ("Action plan", "recommendations", "recommendations"),
]

_PACK_SHELF_TEST = [
    ("Cover", "cover", "cover"),
    ("Lifestyle highlights across profiles", "evidence", "lifestyle",
     "repeat"),
    ("Media consumption & advertising exposure", "dashboard", "media"),
    ("Category perceptions & priorities", "chart", "category_perceptions"),
    ("Priorities by profile", "segment_needs", "priorities"),
    ("Pre-purchase factors & loyalty drivers", "chart", "drivers"),
    ("Comparative brand analysis & personality", "map", "brand_analysis"),
    ("Shelf test evaluation", "photo", "shelf_test", "repeat"),
    ("Concept evaluation", "chart", "concept_evaluation", "repeat"),
    ("Packaging design evaluation", "photo", "pack_evaluation",
     "repeat"),
    ("Summing up", "heroes", "summing_up"),
]

_AD_CREATIVE_TEST = [
    ("Cover & report content", "cover", "cover"),
    ("Background & research design", "table", "research_design"),
    ("Key findings", "heroes", "key_findings"),
    ("Target consumer segments", "segment_needs", "segments"),
    ("First impression", "evidence", "first_impression", "repeat"),
    ("Concept / film evaluation by dimension", "heatmap",
     "dimension_ratings", "repeat"),
    ("Evaluation by segments", "chart", "segment_evaluation", "repeat"),
    ("Scene-by-scene assessment", "photo", "scenes", "repeat"),
    ("Key visual direction assessment", "photo", "key_visual",
     "repeat"),
    ("Tagline assessment", "evidence", "tagline", "repeat"),
    ("Overall evaluation & direction", "heroes", "overall"),
]


# template_id -> sequence (PPTX types only; DOCX/Excel have own builders)
SEQUENCES = {
    "report-employee-personas": _EMPLOYEE_PERSONAS,
    "report-qual-concept-test": _QUAL_CONCEPT_TEST,
    "report-quant-full": _QUANT_FULL,
    "report-topline-ua": _TOPLINE_UA,
    "report-quant-tracker": _QUANT_TRACKER,
    "report-tvc-effectiveness": _TVC_EFFECTIVENESS,
    "report-one-segment-deep-dive": _ONE_SEGMENT_DEEP_DIVE,
    "report-programme-evaluation": _PROGRAMME_EVALUATION,
    "report-qual-shopper-full": _QUAL_SHOPPER_FULL,
    "report-b2b-qual": _B2B_QUAL,
    "report-trade-posm-qual": _TRADE_POSM_QUAL,
    "report-quant-segmentation": _QUANT_SEGMENTATION,
    "report-brand-study": _BRAND_STUDY,
    "report-qual-ua-full": _QUAL_UA_FULL,
    "report-pack-shelf-test": _PACK_SHELF_TEST,
    "report-ad-creative-test": _AD_CREATIVE_TEST,
}


# ------------------------------------------------------- PPTX builders
# One function per template — delete a function + registry entry to
# remove that template. All take (content, theme=None, output_path=None).

def build_employee_personas_deck(content, theme=None, output_path=None):
    return _build("report-employee-personas", _EMPLOYEE_PERSONAS,
                  content, theme, output_path)


def build_qual_concept_test_deck(content, theme=None, output_path=None):
    return _build("report-qual-concept-test", _QUAL_CONCEPT_TEST,
                  content, theme, output_path)


def build_quant_full_deck(content, theme=None, output_path=None):
    return _build("report-quant-full", _QUANT_FULL,
                  content, theme, output_path)


def build_topline_ua_deck(content, theme=None, output_path=None):
    return _build("report-topline-ua", _TOPLINE_UA,
                  content, theme, output_path)


def build_quant_tracker_deck(content, theme=None, output_path=None):
    return _build("report-quant-tracker", _QUANT_TRACKER,
                  content, theme, output_path)


def build_tvc_effectiveness_deck(content, theme=None, output_path=None):
    return _build("report-tvc-effectiveness", _TVC_EFFECTIVENESS,
                  content, theme, output_path)


def build_one_segment_deep_dive_deck(content, theme=None,
                                     output_path=None):
    return _build("report-one-segment-deep-dive",
                  _ONE_SEGMENT_DEEP_DIVE, content, theme, output_path)


def build_programme_evaluation_deck(content, theme=None,
                                    output_path=None):
    return _build("report-programme-evaluation", _PROGRAMME_EVALUATION,
                  content, theme, output_path)


def build_qual_shopper_full_deck(content, theme=None, output_path=None):
    return _build("report-qual-shopper-full", _QUAL_SHOPPER_FULL,
                  content, theme, output_path)


def build_b2b_qual_deck(content, theme=None, output_path=None):
    return _build("report-b2b-qual", _B2B_QUAL,
                  content, theme, output_path)


def build_trade_posm_qual_deck(content, theme=None, output_path=None):
    return _build("report-trade-posm-qual", _TRADE_POSM_QUAL,
                  content, theme, output_path)


def build_quant_segmentation_deck(content, theme=None,
                                  output_path=None):
    return _build("report-quant-segmentation", _QUANT_SEGMENTATION,
                  content, theme, output_path)


def build_brand_study_deck(content, theme=None, output_path=None):
    return _build("report-brand-study", _BRAND_STUDY,
                  content, theme, output_path)


def build_qual_ua_full_deck(content, theme=None, output_path=None):
    return _build("report-qual-ua-full", _QUAL_UA_FULL,
                  content, theme, output_path)


def build_pack_shelf_test_deck(content, theme=None, output_path=None):
    return _build("report-pack-shelf-test", _PACK_SHELF_TEST,
                  content, theme, output_path)


def build_ad_creative_test_deck(content, theme=None, output_path=None):
    return _build("report-ad-creative-test", _AD_CREATIVE_TEST,
                  content, theme, output_path)


# ------------------------------------------------------------- stubs
# DOCX / Excel templates are handled by their own builders elsewhere.

def build_docx_idi_report_deck(content, theme=None, output_path=None):
    raise NotImplementedError(
        "docx-idi-report is a DOCX template — use the DOCX builder, "
        "not a PPTX deck builder.")


def build_docx_persona_summary_deck(content, theme=None,
                                    output_path=None):
    raise NotImplementedError(
        "docx-persona-summary is a DOCX template — use the DOCX "
        "builder, not a PPTX deck builder.")


def build_docx_immersion_summary_deck(content, theme=None,
                                      output_path=None):
    raise NotImplementedError(
        "docx-immersion-summary is a DOCX template — use the DOCX "
        "builder, not a PPTX deck builder.")


def build_excel_observation_notes_deck(content, theme=None,
                                       output_path=None):
    raise NotImplementedError(
        "excel-observation-notes is an Excel workbook template — use "
        "the Excel builder, not a PPTX deck builder.")


TEMPLATE_DECKS = {
    "report-employee-personas": build_employee_personas_deck,
    "report-qual-concept-test": build_qual_concept_test_deck,
    "report-quant-full": build_quant_full_deck,
    "report-topline-ua": build_topline_ua_deck,
    "report-quant-tracker": build_quant_tracker_deck,
    "report-tvc-effectiveness": build_tvc_effectiveness_deck,
    "report-one-segment-deep-dive": build_one_segment_deep_dive_deck,
    "report-programme-evaluation": build_programme_evaluation_deck,
    "report-qual-shopper-full": build_qual_shopper_full_deck,
    "report-b2b-qual": build_b2b_qual_deck,
    "report-trade-posm-qual": build_trade_posm_qual_deck,
    "report-quant-segmentation": build_quant_segmentation_deck,
    "report-brand-study": build_brand_study_deck,
    "report-qual-ua-full": build_qual_ua_full_deck,
    "report-pack-shelf-test": build_pack_shelf_test_deck,
    "report-ad-creative-test": build_ad_creative_test_deck,
    "docx-idi-report": build_docx_idi_report_deck,
    "docx-persona-summary": build_docx_persona_summary_deck,
    "docx-immersion-summary": build_docx_immersion_summary_deck,
    "excel-observation-notes": build_excel_observation_notes_deck,
}


def build_template_deck(template_id, content, theme=None,
                        output_path=None, slide_designs=None,
                        adapt=None, slide_edits=None):
    """Dispatch by rf_templates.py template id. slide_designs/adapt:
    per-slide design choices (see _build); slide_edits: parsed
    typed instructions per slide. Only PPTX sequences."""
    if (slide_designs or slide_edits) and template_id in SEQUENCES:
        return _build(template_id, SEQUENCES[template_id], content,
                      theme, output_path,
                      slide_designs=slide_designs, adapt=adapt,
                      slide_edits=slide_edits)
    try:
        builder = TEMPLATE_DECKS[template_id]
    except KeyError:
        raise KeyError(f"unknown report template: {template_id!r} "
                       f"(have: {sorted(TEMPLATE_DECKS)})") from None
    return builder(content, theme=theme, output_path=output_path)


# ------------------------------------------------------- proof sample
def employee_personas_sample_content():
    """SAMPLE data only — fictional, for owner review of the builder."""
    return {
        "meta": {"title": "Employee Personas (SAMPLE)",
                 "subtitle": "Employer branding & employee persona "
                             "development — sample deck",
                 "project": "Employee Personas — SAMPLE",
                 "date": "December 2026", "sample": True,
                 "prepared_by": "ResearchFlow",
                 "role": "Market Research Consultant"},
        "agenda": ["Overview & objective", "Findings summary",
                   "Persona cards", "EVP gap", "Recommendations"],
        "overview": {
            "headline": "Who our people are, and what keeps them here",
            "takeaway": "Pay gets people in; fair rosters and a "
                        "visible next step keep them. (SAMPLE)",
            "heroes": [
                {"label": "Employees heard", "value": "N = 32",
                 "sub": "5 focus groups (SAMPLE)", "q": "ID"},
                {"label": "Personas", "value": "4",
                 "sub": "Mapped from coded quotes (SAMPLE)"},
                {"label": "Would recommend", "value": "21 of 32",
                 "sub": "Count shown — small base (SAMPLE)"},
            ],
            "insights": [
                ("Stability first",
                 "Predictable income and roster beat small pay rises."),
                ("Growth must be visible",
                 "People stay when the next role is named, not hinted."),
                ("Fairness is daily",
                 "Shift swaps and overtime rules decide trust."),
            ]},
        "scope": {
            "headline": "Scope & quota — who was heard (SAMPLE)",
            "col_widths": [5.4, 3.4, 3.5],
            "rows": [["Group", "Department", "People"],
                     ["FGD 1–2", "Operations", "13"],
                     ["FGD 3–5", "Corporate & Kitchen", "19"],
                     ["Total", "—", "32"]],
            "footnote": "Base: mapped participants only; unmapped "
                        "counted separately. SAMPLE data."},
        "findings_summary": {
            "headline": "Findings summary — four personas, one promise",
            "takeaway": "The promise people repeat is stability; the "
                        "gap is growth visibility. (SAMPLE)",
            "heroes": [
                {"label": "Stability mentions", "value": "24 of 32",
                 "sub": "Coded quotes (SAMPLE)"},
                {"label": "Growth mentions", "value": "18 of 32",
                 "sub": "Coded quotes (SAMPLE)"},
                {"label": "Fair roster mentions", "value": "15 of 32",
                 "sub": "Coded quotes (SAMPLE)"},
            ],
            "insights": [
                ("Persona split",
                 "Builders, Earners, Carers and Climbers (SAMPLE)."),
                ("EVP gap",
                 "Promised growth, felt waiting (SAMPLE)."),
                ("Quick win",
                 "Publish the promotion path per department."),
            ]},
        "culture_evidence": [{
            "headline": "Culture is felt in the roster, not the poster",
            "question": "Q: What makes a good week here? (SAMPLE)",
            "quote": "When the roster is fair, I can plan my family "
                     "life around work.",
            "n": 15, "total": 32, "source": "FGD transcripts (SAMPLE)",
            "rows": [
                ("Fair roster — 15 of 32",
                 '"Swap rules are clear, so no arguments."',
                 "Keep swap rules published and unchanged."),
                ("Team cover — 11 of 32",
                 '"My team covers me when my child is sick."',
                 "Protect cover norms in supervisor training."),
                ("Respectful leads — 9 of 32",
                 '"My lead explains why, not only what."',
                 "Brief leads on explain-first huddles."),
            ]}],
        "key_questions": [{
            "headline": "Root cause: growth path is invisible",
            "question": "Q: What would make you leave? (SAMPLE)",
            "quote": "I do not know what I need to become a supervisor.",
            "n": 18, "total": 32, "source": "FGD transcripts (SAMPLE)",
            "rows": [
                ("No visible next step — 18 of 32",
                 '"Nobody showed me the path."',
                 "One-page path per department, posted."),
                ("Training by chance — 10 of 32",
                 '"Training depends who you know."',
                 "Open training calendar with fair slots."),
                ("Pay review silence — 8 of 32",
                 '"We hear nothing until it is done."',
                 "Announce review dates in advance."),
            ]}],
        "personas": [
            {"headline": "Persona #1 stays for stability, grows slowly",
             "number": 1, "label": "Steady Builders", "motive": "Stability",
             "profile": [("Department", "Operations (SAMPLE)"),
                         ("Tenure", "3+ years (SAMPLE)"),
                         ("Life stage", "Family at home (SAMPLE)")],
             "ratings": [("Job security", 4.5), ("Fair roster", 4.3),
                         ("Pay fairness", 3.6), ("Growth", 3.1)],
             "quote": "Steady work and a fair roster — that is why "
                      "I stay.",
             "n": 11, "total": 32, "source": "FGD 1–2 (SAMPLE)"},
            {"headline": "Persona #2 earns, then plans the next move",
             "number": 2, "label": "Practical Earners",
             "motive": "Income",
             "profile": [("Department", "Kitchen (SAMPLE)"),
                         ("Tenure", "1–3 years (SAMPLE)"),
                         ("Life stage", "Supporting parents (SAMPLE)")],
             "ratings": [("Pay fairness", 4.4), ("Overtime access", 4.1),
                         ("Job security", 3.8), ("Growth", 3.3)],
             "quote": "Overtime I can count on matters more than "
                      "promises.",
             "n": 8, "total": 32, "source": "FGD 3–5 (SAMPLE)"},
            {"headline": "Persona #3 cares for team and family alike",
             "number": 3, "label": "Team Carers", "motive": "Belonging",
             "profile": [("Department", "Corporate (SAMPLE)"),
                         ("Tenure", "2+ years (SAMPLE)"),
                         ("Life stage", "Young children (SAMPLE)")],
             "ratings": [("Team support", 4.6), ("Respectful leads", 4.4),
                         ("Flexibility", 3.9), ("Pay fairness", 3.5)],
             "quote": "My team is the reason hard weeks feel possible.",
             "n": 7, "total": 32, "source": "FGD 3–5 (SAMPLE)"},
            {"headline": "Persona #4 climbs — or leaves to climb",
             "number": 4, "label": "Quiet Climbers", "motive": "Growth",
             "profile": [("Department", "Operations (SAMPLE)"),
                         ("Tenure", "1–2 years (SAMPLE)"),
                         ("Life stage", "Early career (SAMPLE)")],
             "ratings": [("Growth", 4.7), ("Training", 4.5),
                         ("Recognition", 4.2), ("Job security", 3.4)],
             "quote": "Show me the next step and I will work for it.",
             "n": 6, "total": 32, "source": "FGD 1–5 (SAMPLE)"},
        ],
        "evp_gap": {
            "headline": "EVP gap — promised vs felt (SAMPLE)",
            "col_widths": [3.6, 4.35, 4.35],
            "rows": [["EVP pillar", "Promised", "Felt (n of 32)"],
                     ["Stability", "Secure, steady work",
                      "Delivered — 24 of 32"],
                     ["Growth", "Grow with us",
                      "Gap — 18 of 32 cannot see path"],
                     ["Fairness", "Fair for everyone",
                      "Mostly felt — 15 of 32"],
                     ["Belonging", "One team",
                      "Felt — 11 of 32 mention cover"]],
            "footnote": "Counts from coded quotes; personas sum to "
                        "mapped base only. SAMPLE data."},
        "framework_matrix": {
            "headline": "Framework — stability vs growth by persona",
            "x_label": "Growth drive →", "y_label": "Stability need ↑",
            "brands": [("Steady Builders", 30, 85),
                       ("Practical Earners", 45, 70),
                       ("Team Carers", 40, 60),
                       ("Quiet Climbers", 88, 35)],
            "attributes": [("Would recommend", [66, 70, 62]),
                           ("Sees next step", [34, 38, 30])],
            "series": [("Total", 32), ("Operations", 13),
                       ("Corporate & Kitchen", 19)]},
        "marketing_matrix": {
            "headline": "Marketing matrix — where to invest first",
            "x_label": "Reach (people) →", "y_label": "Impact ↑",
            "brands": [("Publish growth path", 80, 85),
                       ("Fair roster rules", 75, 70),
                       ("Training calendar", 55, 65),
                       ("Pay review dates", 60, 55)],
            "attributes": [("Quick win", [72, 75, 69])],
            "series": [("Total", 32), ("Operations", 13),
                       ("Corporate & Kitchen", 19)]},
        "key_takeaway": {
            "headline": "Key takeaway — make growth as visible as pay",
            "takeaway": "Stability is delivered; growth visibility is "
                        "the retention lever. (SAMPLE)",
            "heroes": [
                {"label": "Cannot see path", "value": "18 of 32",
                 "sub": "Coded quotes (SAMPLE)"},
                {"label": "Stability delivered", "value": "24 of 32",
                 "sub": "Coded quotes (SAMPLE)"},
                {"label": "Personas", "value": "4",
                 "sub": "Mapped base 32 (SAMPLE)"},
            ],
            "insights": [
                ("Fix first", "Publish one-page growth paths."),
                ("Protect", "Fair roster and team cover norms."),
                ("Announce", "Pay review and training dates early."),
            ]},
        "recommendations": {
            "headline": "Recommendations — STAGE 1 Quick Wins first",
            "items": [
                ("Publish growth path per department", "HR — month 1"),
                ("Post fair-roster swap rules unchanged",
                 "Operations — month 1"),
                ("Open training calendar, fair slots", "HR — month 2"),
                ("Announce pay review dates in advance",
                 "Management — month 2"),
            ]},
        "appendix": [{
            "headline": "Appendix — persona counts (SAMPLE)",
            "col_widths": [5.4, 3.4, 3.5],
            "rows": [["Persona", "People", "Share of mapped"],
                     ["Steady Builders", "11", "11 of 32"],
                     ["Practical Earners", "8", "8 of 32"],
                     ["Team Carers", "7", "7 of 32"],
                     ["Quiet Climbers", "6", "6 of 32"],
                     ["Total mapped", "32", "32 of 32"]],
            "footnote": "Personas sum to mapped base only; unmapped "
                        "reported separately. SAMPLE data."}],
    }


if __name__ == "__main__":
    from pathlib import Path
    here = Path(__file__).resolve().parent
    result = build_employee_personas_deck(
        employee_personas_sample_content(),
        output_path=here / "employee-personas-deck-sample.pptx")
    print(result["output"], result["slides"], "slides")
    print("skipped:", result["skipped"])
    print("gaps:", *result["gaps"], sep="\n  ")
