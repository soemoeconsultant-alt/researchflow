"""Per-slide design picker (owner order 2026-12-12).

For each planned slide in a template deck, show SUGGESTED slide-type
designs first (matched to the slide's content kind), then all designs.
The researcher's choice per slide is saved to
notes/report_slide_designs.json (per template) and the deck builder
respects it; no choice = template default.

Evidence rule: adapters only re-shape content that already exists in
the slide item (headline, quote, rows, chart series, heroes...).
They never invent a number, quote or finding. A design whose data
the slide does not have is marked incompatible and, if still chosen
from the all-designs list, falls back to the default design with a
reported note instead of rendering an empty slide.
"""
import json
from pathlib import Path

CHOICES_FILE = "report_slide_designs.json"

# kind -> (label, family, one-line description)
DESIGNS = {
    "cover": ("Cover", "cover", "Title slide"),
    "divider": ("Section divider", "cover", "Big section title"),
    "closing": ("Closing / Thank you", "cover", "Thank-you + next steps"),
    "agenda": ("Agenda", "agenda", "Contents list"),
    "heroes": ("Big numbers + insights", "big-number",
               "Headline, hero numbers, insight cards"),
    "dashboard": ("Dashboard panels", "big-number",
                  "KPI panels in a grid"),
    "audience": ("Audience profile", "persona",
                 "Who they are — panels + insights"),
    "chart": ("Chart", "chart", "Bar chart, one question one slide"),
    "trend": ("Trend", "chart", "Waves / over time"),
    "funnel": ("Funnel", "chart", "Stage-by-stage drop-off"),
    "jar": ("JAR battery", "chart", "Just-about-right scale"),
    "heatmap": ("Heatmap", "chart", "Dimension x segment grid"),
    "before_after": ("Before / after", "chart", "Two-point comparison"),
    "blind_test": ("Blind test", "chart", "Product trio comparison"),
    "evidence": ("Evidence + quote", "quote",
                 "Question, verbatim quote, action table"),
    "photo": ("Photo + findings", "quote",
              "Photo panel with findings / quote"),
    "archetype": ("Archetype", "quote", "Brand archetype + quote"),
    "word_cloud": ("Word cloud", "quote", "Words sized by mentions"),
    "table": ("Data table", "table", "Rows and columns with base"),
    "evp_gap": ("EVP gap table", "table", "Promised vs felt"),
    "matrix": ("Matrix / map", "matrix", "2-axis positioning"),
    "map": ("Positioning map", "matrix", "Brands on two axes"),
    "persona": ("Persona card", "persona",
                "Persona, ratings, verbatim quote"),
    "buyer_persona": ("Buyer persona", "persona",
                      "Buyer persona profile card"),
    "target_persona": ("Target persona", "persona",
                       "Target persona sections card"),
    "segment_needs": ("Segment needs", "persona",
                      "Segments and their needs"),
    "journey": ("Behaviour journey", "journey", "Stages of behaviour"),
    "timeline": ("Timeline", "journey", "Phases over time"),
    "factor_path": ("Factor / path", "journey",
                    "Drivers of an outcome"),
    "recommendations": ("Recommendations", "action",
                        "Finding -> recommendation list"),
}

# content kind -> suggested designs, best first (default is moved first)
_SUGGEST = {
    "cover": ["cover", "divider", "closing"],
    "agenda": ["agenda", "divider", "recommendations", "table"],
    "big-number": ["heroes", "dashboard", "audience", "table",
                   "evidence", "recommendations"],
    "chart": ["chart", "trend", "table", "dashboard", "heatmap",
              "funnel", "before_after", "heroes"],
    "quote": ["evidence", "photo", "heroes", "table",
              "recommendations", "archetype"],
    "table": ["table", "evp_gap", "recommendations", "heroes",
              "dashboard", "matrix"],
    "persona": ["persona", "buyer_persona", "target_persona",
                "evidence", "heroes", "table", "audience"],
    "matrix": ["matrix", "map", "table", "heroes"],
    "journey": ["journey", "timeline", "funnel", "heroes", "table"],
    "action": ["recommendations", "table", "heroes", "agenda",
               "closing"],
    "divider": ["divider", "cover", "agenda"],
    "closing": ["closing", "recommendations", "divider"],
    "word": ["word_cloud", "heroes", "table", "evidence"],
    "text": ["heroes", "evidence", "table", "recommendations",
             "agenda"],
}


def content_kind(default_kind, item):
    """What kind of content this planned slide actually carries."""
    item = item if isinstance(item, dict) else {}
    if default_kind in ("cover", "divider", "closing", "agenda"):
        return default_kind
    if item.get("categories") and item.get("series"):
        return "chart"
    if item.get("heroes"):
        return "big-number"
    if default_kind in ("persona", "buyer_persona", "target_persona",
                        "audience", "segment_needs"):
        return "persona"
    if item.get("quote"):
        return "quote"
    if default_kind in ("matrix", "map") or item.get("brands"):
        return "matrix"
    if default_kind in ("journey", "timeline", "factor_path",
                        "funnel"):
        return "journey"
    if default_kind == "recommendations":
        return "action"
    if default_kind == "word_cloud" or item.get("words"):
        return "word"
    if item.get("rows"):
        return "table"
    fam = DESIGNS.get(default_kind, ("", "text", ""))[1]
    return fam if fam in _SUGGEST else "text"


def _has(item, *keys):
    return any(isinstance(item, dict) and item.get(k) for k in keys)


def compatible(kind, item):
    """True when the slide item carries data this design can show."""
    if not isinstance(item, dict):
        item = {"items": item} if item else {}
    if kind in ("cover", "divider", "closing", "agenda", "heroes",
                "recommendations", "evidence", "table", "photo"):
        return True  # headline/items/rows can always be shaped
    if kind in ("chart", "trend", "jar"):
        return _has(item, "categories") and _has(item, "series")
    if kind == "heatmap":
        return _has(item, "values") or (
            _has(item, "categories") and _has(item, "series"))
    if kind in ("matrix", "map"):
        return _has(item, "brands") or _has(item, "cells") or _has(
            item, "quadrants")
    if kind in ("persona", "buyer_persona", "target_persona"):
        return _has(item, "label", "persona_name", "profile",
                    "ratings", "quote", "headline")
    if kind in ("dashboard", "audience"):
        panels = item.get("panels") or []
        return bool(panels) and all(
            isinstance(pn, dict) and pn.get("data") for pn in panels)
    if kind == "segment_needs":
        segs = item.get("segments") or []
        return 2 <= len(segs) <= 4 and all(
            isinstance(sg, dict) and sg.get("count") is not None
            for sg in segs)
    if kind == "journey":
        stages = item.get("stages") or []
        return 3 <= len(stages) <= 6 and bool(item.get("base"))
    if kind == "timeline":
        return 3 <= len(item.get("phases") or
                        item.get("stages") or []) <= 6
    if kind == "funnel":
        stages = item.get("stages") or []
        return 2 <= len(stages) <= 6 and all(
            (isinstance(sg, dict) and sg.get("count") is not None)
            or (isinstance(sg, (list, tuple)) and len(sg) > 1
                and isinstance(sg[1], (int, float)))
            for sg in stages)
    if kind == "word_cloud":
        return bool(item.get("words")) and bool(item.get("base"))
    if kind == "evp_gap":
        return _has(item, "rows", "items")
    if kind == "archetype":
        return _has(item, "quote", "archetypes", "headline")
    if kind == "before_after":
        return _has(item, "metrics", "categories")
    if kind == "blind_test":
        return _has(item, "products", "categories")
    if kind == "factor_path":
        return _has(item, "drivers", "rows", "insights")
    return True


def suggested_designs(slide):
    """Ordered suggested kinds for one planned slide dict
    {section, kind (default), key, item}. Default first, then
    content-kind matches that are compatible with the data."""
    default = slide.get("kind", "heroes")
    ck = content_kind(default, slide.get("item"))
    out = [default]
    for kind in _SUGGEST.get(ck, []):
        if kind not in out and compatible(kind, slide.get("item")):
            out.append(kind)
    return out


def all_designs(slide):
    """Suggested first, then every other design (owner: suggested
    shown, all still choosable)."""
    sug = suggested_designs(slide)
    return sug + [k for k in DESIGNS if k not in sug]


# ------------------------------------------------------------ adapters
def _is_num(v):
    try:
        float(v)
        return True
    except (TypeError, ValueError):
        return False


def _text(v):
    return "" if v is None else str(v)


def _pairs(v):
    out = []
    for x in v or []:
        if isinstance(x, (list, tuple)) and len(x) >= 2:
            out.append((_text(x[0]), _text(x[1])))
        elif isinstance(x, dict):
            out.append((_text(x.get("label") or x.get("title") or ""),
                        _text(x.get("value") or x.get("text") or
                              x.get("sub") or "")))
        elif x:
            out.append((_text(x), ""))
    return [p for p in out if p[0] or p[1]]


def _generic(item, section):
    """Extract every reusable field from a slide item, as-is."""
    if isinstance(item, list):
        item = {"items": item}
    if not isinstance(item, dict):
        item = {"headline": _text(item)}
    g = dict(item)
    g.setdefault("section", section)
    g["headline"] = _text(item.get("headline") or item.get("title")
                          or section)
    g["title"] = _text(item.get("title") or g["headline"])
    insights = _pairs(item.get("insights"))
    if not insights and item.get("rows"):
        insights = [(_text(r[0]), _text(r[1]) if len(r) > 1 else "")
                    for r in item["rows"][1:4]
                    if isinstance(r, (list, tuple)) and r]
    if not insights and item.get("items"):
        insights = _pairs(item["items"])[:3]
    g["insights"] = insights[:3]
    if not g.get("items"):
        g["items"] = ([{"finding": a, "recommendation": b}
                       for a, b in _pairs(item.get("insights"))]
                      or [{"finding": _text(r[0]),
                           "recommendation": _text(r[-1])
                           if len(r) > 1 else ""}
                          for r in (item.get("rows") or [])[1:]
                          if isinstance(r, (list, tuple)) and r]
                      or ([g["headline"]] if g["headline"] else []))
    if not g.get("rows"):
        rows = []
        if item.get("heroes"):
            rows = [["Measure", "Value", "Note"]] + [
                [_text(h.get("label")), _text(h.get("value")),
                 _text(h.get("sub"))]
                for h in item["heroes"] if isinstance(h, dict)]
        elif insights:
            rows = [["Finding", "Detail"]] + [[a, b] for a, b in
                                              _pairs(item.get(
                                                  "insights"))]
        elif item.get("items"):
            rows = [["Item", "Detail"]] + [[a, b] for a, b in
                                           _pairs(item["items"])]
        elif item.get("brands"):
            rows = [[_text(item.get("x_label") or "Item"), "X", "Y"]] + [
                [_text(b[0]), _text(b[1]) if len(b) > 1 else "",
                 _text(b[2]) if len(b) > 2 else ""]
                for b in item["brands"]
                if isinstance(b, (list, tuple)) and b]
            rows[0][0] = "Item"
        elif item.get("quote"):
            rows = [["Finding", "Evidence", "Source"],
                    [g["headline"], _text(item["quote"]),
                     _text(item.get("source"))]]
        g["rows"] = rows
    return g


def adapt_item(item, from_kind, to_kind, section):
    """Shape an existing slide item for a different design.
    Returns kwargs dict, or None when the data cannot fill the
    design (caller falls back to the default design)."""
    if to_kind == from_kind:
        return dict(item) if isinstance(item, dict) else item
    if not compatible(to_kind, item):
        return None
    g = _generic(item, section)
    if to_kind == "cover":
        return {"title": g["title"],
                "subtitle": _text(g.get("takeaway") or
                                  g.get("subtitle"))}
    if to_kind == "divider":
        return {"title": g["title"],
                "pillars": [a for a, _b in g["insights"]]}
    if to_kind == "closing":
        steps = [i.get("recommendation") or i.get("finding")
                 if isinstance(i, dict) else _text(i)
                 for i in g["items"]][:3]
        return {"title": g["title"], "next_steps": steps}
    if to_kind == "agenda":
        items = [i.get("finding") if isinstance(i, dict) else _text(i)
                 for i in g["items"]] or [a for a, _b in g["insights"]]
        return {"headline": g["headline"], "items": items}
    if to_kind in ("buyer_persona", "target_persona"):
        name = _text(g.get("label") or g.get("persona_name")
                     or g["headline"])
        out = {"title": g["headline"], "persona_name": name,
               "profile": _pairs(g.get("profile")),
               "quote": _text(g.get("quote")),
               "source": _text(g.get("source"))}
        if to_kind == "buyer_persona":
            out["description"] = _text(g.get("motive") or
                                       g.get("takeaway"))
            out["traits"] = [
                (a, round(float(b) * 20) if _is_num(b)
                 and float(b) <= 5 else b)
                for a, b in _pairs(g.get("ratings"))
                if _is_num(b)]
        else:
            out["sections"] = [
                {"title": a, "type": "bullets", "items": [b]}
                for a, b in g["insights"] if b]
        return out
    if to_kind == "persona":
        return {"headline": g["headline"],
                "label": _text(g.get("label") or
                               g.get("persona_name") or section),
                "motive": _text(g.get("motive") or g.get("takeaway")),
                "profile": _pairs(g.get("profile")) or g["insights"],
                "ratings": _pairs(g.get("ratings")),
                "quote": _text(g.get("quote")),
                "n": g.get("n"), "total": g.get("total"),
                "source": _text(g.get("source"))}
    if to_kind == "archetype":
        return {"headline": g["headline"],
                "brand": _text(g.get("brand") or section),
                "quote": _text(g.get("quote")),
                "quote_n": g.get("n"), "quote_base": g.get("total"),
                "quote_source": _text(g.get("source")),
                "insight": _text(g.get("takeaway"))}
    if to_kind == "recommendations":
        items = []
        for i in g["items"]:
            if isinstance(i, dict):
                items.append({"finding": _text(i.get("finding")),
                              "recommendation":
                              _text(i.get("recommendation"))})
            elif isinstance(i, (list, tuple)):
                items.append({"finding": "",
                              "recommendation": _text(i[0]),
                              "owner": _text(i[1]) if len(i) > 1
                              else ""})
            elif i:
                items.append({"finding": "",
                              "recommendation": _text(i)})
        items = [i for i in items if i["recommendation"]][:8]
        if not items:
            return None
        return {"headline": g["headline"], "items": items}
    if to_kind == "evp_gap":
        rows = g.get("rows") or []
        if not rows:
            return None
        return {"headline": g["headline"], "rows": rows[:8],
                "footnote": _text(g.get("footnote"))}
    if to_kind == "table":
        if not g.get("rows"):
            return None
        return {"headline": g["headline"], "rows": g["rows"],
                "footnote": _text(g.get("footnote") or
                                  g.get("source"))}
    # generic: pass every extracted field; the slide function
    # signature filter in rf_template_decks keeps what it accepts.
    return g


# ---------------------------------------------------------- persistence
def load_choices(notes_dir, template_id):
    """{slide_key: kind} saved for this template, {} when none."""
    if not notes_dir:
        return {}
    try:
        data = json.loads((Path(notes_dir) / CHOICES_FILE).read_text(
            encoding="utf-8"))
    except Exception:
        return {}
    if isinstance(data, dict):
        mine = data.get(template_id)
        if isinstance(mine, dict):
            return {str(k): v for k, v in mine.items()
                    if v in DESIGNS}
    return {}


def save_choices(store_write, notes_dir, template_id, choices):
    """Merge this template's choices into notes/report_slide_designs
    .json via the app's store_write_text (Drive sync included)."""
    data = {}
    if notes_dir:
        try:
            data = json.loads((Path(notes_dir) / CHOICES_FILE)
                              .read_text(encoding="utf-8"))
        except Exception:
            data = {}
    if not isinstance(data, dict):
        data = {}
    data[template_id] = {k: v for k, v in choices.items()
                         if v in DESIGNS}
    if store_write is not None:
        store_write("notes", CHOICES_FILE,
                    json.dumps(data, ensure_ascii=False, indent=2))
    return data[template_id]


# ------------------------------------------------------------------ UI
def design_label(kind, suggested=False, default=False):
    label, family, desc = DESIGNS[kind]
    mark = "⭐ " if suggested else ""
    tag = " (default)" if default else ""
    return f"{mark}{label}{tag} — {desc}"


def render_slide_picker(T, template_id, plan, saved):
    """Per-slide picker UI. plan = rf_template_decks.slide_plan().
    Returns {slide_key: kind} for slides the researcher changed
    (default choices omitted). Text cards only — no image assets."""
    import streamlit as st
    choices = {}
    st.markdown("**" + T("Slide designs — pick per slide",
                         "Slide design — တစ်ခုချင်း ရွေးပါ") + "**")
    st.caption(T(
        "⭐ = suggested for this slide's content. Suggested designs "
        "are listed first; all designs stay available below them.",
        "⭐ = ဒီ slide content နဲ့ ကိုက်တဲ့ အကြံပြု design။ "
        "အကြံပြုတာတွေ အရင် ပြထားတယ်၊ design အကုန်လုံးလည်း "
        "ရွေးလို့ရတယ်။"))
    for i, slide in enumerate(plan, start=1):
        sug = suggested_designs(slide)
        options = all_designs(slide)
        current = saved.get(slide["slide_key"], slide["kind"])
        if current not in options:
            current = slide["kind"]
        labels = [design_label(k, suggested=k in sug,
                               default=k == slide["kind"])
                  for k in options]
        pick = st.selectbox(
            T(f"Slide {i}: {slide['section']}",
              f"Slide {i}: {slide['section']}"),
            labels, index=options.index(current),
            key=f"slide_design_{template_id}_{slide['slide_key']}")
        chosen = options[labels.index(pick)]
        if chosen != slide["kind"]:
            choices[slide["slide_key"]] = chosen
            if not compatible(chosen, slide.get("item")):
                st.caption("⚠️ " + T(
                    "This slide has no data for that design — the "
                    "default design will be used instead.",
                    "ဒီ slide မှာ အဲဒီ design အတွက် data မရှိဘူး — "
                    "default design ပဲ သုံးမယ်။"))
    return choices
