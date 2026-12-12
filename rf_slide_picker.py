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
import html as _html
import json
import re
from pathlib import Path

CHOICES_FILE = "report_slide_designs.json"
EDITS_FILE = "report_slide_edits.json"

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
    "evidence": ("Finding (business)", "quote",
                 "Finding, evidence, implication, action; "
                 "one short proof quote"),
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


def _clean_md(v):
    """Display text without markdown markers (words unchanged):
    leading > quote marker, bullets/numbers, bold/italic/code."""
    s = _text(v).strip()
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^\s*>\s?", "", s)
    s = re.sub(r"^\s*(?:[-*•]|\d+[.)])\s+", "", s)
    s = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", s)
    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
    s = re.sub(r"__(.*?)__", r"\1", s)
    s = s.replace("**", "").replace("`", "")
    return re.sub(r"\s+", " ", s).strip()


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


# ------------------------------------------- typed edit instructions
# Owner order 2026-12-12: see each slide BEFORE generating, and type
# how to change it ("ဘယ်လိုပြင်မလဲ"). v1 is deterministic only —
# no AI rewrite, so no quota spend and evidence cannot be altered:
#   hide / skip / ဖျက်            -> slide is not built
#   title: X     / ခေါင်းစဉ်: X   -> slide title (+ headline) = X
#   headline: X  / အဓိက: X       -> slide headline = X
#   note: X      / မှတ်ချက်: X    -> editor note (PowerPoint speaker
#                                    notes, not on the slide face)
# Any other typed text is kept as an editor note the same way and
# shown in the preview — it is NOT applied to slide content in v1.
# Numbers and verbatim quotes are never changed by an instruction.
_HIDE_WORDS = ("hide", "skip", "remove", "ဖျက်", "မထည့်", "ကျော်")
_CMD_RE = re.compile(
    r"^(title|headline|note|ခေါင်းစဉ်|အဓိက|မှတ်ချက်)\s*[:：]\s*(.+)$",
    re.IGNORECASE)


def parse_instruction(text):
    """Typed instruction -> {hide, title, headline, note, raw,
    applied:[...]}. Pure/deterministic; unknown text -> note."""
    raw = _text(text).strip()
    out = {"hide": False, "title": "", "headline": "", "note": "",
           "raw": raw, "applied": []}
    if not raw:
        return out
    notes = []
    for part in re.split(r"[\n;]+", raw):
        part = part.strip()
        if not part:
            continue
        low = part.lower()
        if any(low == w or low.startswith(w + " ")
               or low.startswith(w + "ပါ") for w in _HIDE_WORDS):
            out["hide"] = True
            out["applied"].append("hide")
            continue
        m = _CMD_RE.match(part)
        if m:
            cmd, value = m.group(1).lower(), m.group(2).strip()
            if cmd in ("title", "ခေါင်းစဉ်"):
                out["title"] = value
                out["applied"].append("title")
            elif cmd in ("headline", "အဓိက"):
                out["headline"] = value
                out["applied"].append("headline")
            else:
                notes.append(value)
                out["applied"].append("note")
            continue
        notes.append(part)  # free text: editor note only (v1)
    out["note"] = " ".join(notes).strip()
    if out["note"] and "note" not in out["applied"]:
        out["applied"].append("note (free text, not applied to "
                               "slide content)")
    return out


def apply_instruction(item, parsed):
    """Copy of item with title/headline overrides. Evidence fields
    (heroes, quote, rows, series...) are never touched."""
    if not isinstance(item, dict):
        item = {"headline": _text(item)} if item else {}
    out = dict(item)
    if parsed.get("title"):
        out["title"] = parsed["title"]
        out["headline"] = parsed["title"]
    if parsed.get("headline"):
        out["headline"] = parsed["headline"]
        out.setdefault("title", parsed["headline"])
    return out


def load_edits(notes_dir, template_id):
    """{slide_key: instruction text} saved for this template."""
    if not notes_dir:
        return {}
    try:
        data = json.loads((Path(notes_dir) / EDITS_FILE).read_text(
            encoding="utf-8"))
    except Exception:
        return {}
    if isinstance(data, dict) and isinstance(
            data.get(template_id), dict):
        return {str(k): _text(v) for k, v in
                data[template_id].items() if _text(v).strip()}
    return {}


def save_edits(store_write, notes_dir, template_id, edits):
    """Merge this template's instructions into
    notes/report_slide_edits.json via store_write_text."""
    data = {}
    if notes_dir:
        try:
            data = json.loads((Path(notes_dir) / EDITS_FILE)
                              .read_text(encoding="utf-8"))
        except Exception:
            data = {}
    if not isinstance(data, dict):
        data = {}
    data[template_id] = {k: _text(v).strip() for k, v in
                         edits.items() if _text(v).strip()}
    if store_write is not None:
        store_write("notes", EDITS_FILE,
                    json.dumps(data, ensure_ascii=False, indent=2))
    return data[template_id]


# ------------------------------------------------------- HTML preview
# Approximation of the PPTX slide (no LibreOffice on Streamlit
# Cloud): theme colours + real slide content in a 16:9 card.
# Labelled as approximate in the UI; final PPTX layout may differ.
def _hex(value, fallback):
    v = _text(value).strip().lstrip("#")
    return v if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else fallback


def _theme_colours(theme):
    def get(name, fallback):
        if theme is None:
            return fallback
        if isinstance(theme, dict):
            return _hex(theme.get(name), fallback)
        return _hex(getattr(theme, name, None), fallback)
    return {
        "primary": get("primary", "06562C"),
        "primary_mid": get("primary_mid", "277E3E"),
        "accent": get("accent", "FFC000"),
        "accent_soft": get("accent_soft", "FFCB4A"),
        "ink": get("ink", "0F172A"),
        "muted": get("muted", "475569"),
        "surface": get("surface", "F2F2F2"),
        "white": get("white", "FFFFFF"),
    }


def _esc(v, limit=600):
    s = _clean_md(v)
    if len(s) > limit:
        s = s[:limit - 1].rstrip() + "…"
    return _html.escape(s)


def _preview_body(kind, item, c):
    """Body HTML from real item content only; '' when nothing."""
    if not isinstance(item, dict):
        item = {"items": item} if item else {}
    parts = []
    heroes = [h for h in (item.get("heroes") or [])
              if isinstance(h, dict)][:4]
    if heroes:
        cards = "".join(
            f'<div style="flex:1;background:#{c["surface"]};'
            f'border-top:4px solid #{c["accent"]};border-radius:6px;'
            f'padding:8px 10px;min-width:90px">'
            f'<div style="font-size:20px;font-weight:800;'
            f'color:#{c["primary"]}">{_esc(h.get("value"), 40)}</div>'
            f'<div style="font-size:11px;color:#{c["muted"]}">'
            f'{_esc(h.get("label"), 60)}</div>'
            f'<div style="font-size:10px;color:#{c["muted"]}">'
            f'{_esc(h.get("sub"), 80)}</div></div>'
            for h in heroes)
        parts.append(f'<div style="display:flex;gap:8px;'
                     f'flex-wrap:wrap">{cards}</div>')
    cats, series = item.get("categories") or [], item.get("series") or []
    if cats and series:
        vals = []
        first = series[0] if isinstance(series, list) else []
        if isinstance(first, dict):
            first = first.get("values") or first.get("data") or []
        for v in (first or [])[:6]:
            try:
                vals.append(float(v))
            except (TypeError, ValueError):
                vals.append(0.0)
        top = max(vals) if vals and max(vals) > 0 else 1.0
        bars = "".join(
            f'<div style="display:flex;align-items:center;gap:6px;'
            f'margin:2px 0"><div style="width:110px;font-size:11px;'
            f'color:#{c["ink"]};text-align:right">'
            f'{_esc(cats[i], 30)}</div>'
            f'<div style="height:14px;border-radius:3px;'
            f'background:#{c["primary_mid"]};'
            f'width:{max(2, int(55 * v / top))}%"></div>'
            f'<div style="font-size:11px;font-weight:700;'
            f'color:#{c["ink"]}">{_esc(v, 12)}</div></div>'
            for i, v in enumerate(vals) if i < len(cats))
        if bars:
            parts.append(f'<div>{bars}</div>')
    # Findings-first blocks (owner 2026-12-12): conclusion first,
    # quote last as one short proof.
    for _label, _key in (("Finding", "finding"),
                         ("Evidence", "evidence_summary"),
                         ("Interpretation", "interpretation"),
                         ("Business implication", "implication"),
                         ("Recommendation / action",
                          "recommendation")):
        if _clean_md(item.get(_key)):
            parts.append(
                f'<div style="font-size:12px;color:#{c["ink"]};'
                f'margin:3px 0"><b style="color:'
                f'#{c["primary_mid"]}">{_label}:</b> '
                f'{_esc(item[_key], 500)}</div>')
    if item.get("quote"):
        parts.append(
            f'<div style="border-left:4px solid #{c["accent"]};'
            f'padding:4px 10px;font-style:italic;font-size:12px;'
            f'color:#{c["ink"]}">Proof: “{_esc(item["quote"], 300)}”'
            + (f'<div style="font-style:normal;font-size:10px;'
               f'color:#{c["muted"]}">— {_esc(item.get("source"), 80)}'
               f'</div>' if item.get("source") else "")
            + "</div>")
    rows = [r for r in (item.get("rows") or [])
            if isinstance(r, (list, tuple)) and r][:6]
    if rows and not heroes:
        trs = ""
        for ri, r in enumerate(rows):
            cells = "".join(
                f'<td style="padding:3px 8px;font-size:11px;'
                f'border-bottom:1px solid #ddd;'
                + (f'background:#{c["primary"]};color:#fff;'
                   f'font-weight:700' if ri == 0 else
                   f'color:#{c["ink"]}')
                + f'">{_esc(cell, 300)}</td>'
                for cell in list(r)[:5])
            trs += f"<tr>{cells}</tr>"
        parts.append(f'<table style="border-collapse:collapse;'
                     f'width:100%">{trs}</table>')
    bullets = []
    rec_items = [it for it in (item.get("items") or [])
                 if isinstance(it, dict) and it.get("recommendation")]
    if rec_items:
        for it in rec_items[:6]:
            meta = " · ".join(_clean_md(it.get(k)) for k in
                              ("priority", "owner", "timeline")
                              if _clean_md(it.get(k)))
            bullets.append(
                (f"<b>{_esc(it.get('finding'), 300)}</b> → "
                 if _clean_md(it.get("finding")) else "")
                + _esc(it.get("recommendation"), 500)
                + (f" <b>({ _esc(meta, 80)})</b>" if meta else ""))
    if not bullets:
        for a, b in _pairs(item.get("insights"))[:3]:
            bullets.append(f"<b>{_esc(a, 120)}</b>"
                           + (f" — {_esc(b, 500)}" if b else ""))
    if not bullets:
        for it in (item.get("items") or [])[:6]:
            if isinstance(it, dict):
                txt = it.get("recommendation") or it.get("finding") \
                    or it.get("label") or ""
            else:
                txt = it
            if _clean_md(txt):
                bullets.append(_esc(txt, 500))
    if bullets and not rows:
        parts.append(
            '<ul style="margin:4px 0;padding-left:18px;font-size:12px;'
            f'color:#{c["ink"]}">'
            + "".join(f"<li>{b}</li>" for b in bullets) + "</ul>")
    if item.get("takeaway"):
        parts.append(
            f'<div style="background:#{c["surface"]};border-radius:6px;'
            f'padding:6px 10px;font-size:12px;color:#{c["ink"]}">'
            f'{_esc(item["takeaway"], 500)}</div>')
    return "".join(parts)


def preview_html(slide, chosen_kind=None, theme=None, parsed=None,
                 index=None, approx_label="Preview — approximate; "
                 "final PowerPoint may differ slightly"):
    """16:9 HTML preview card for one planned slide, reflecting the
    chosen design + typed instruction (hide/title/headline/note)."""
    parsed = parsed or parse_instruction("")
    item = apply_instruction(slide.get("item"), parsed)
    kind = chosen_kind or slide.get("kind", "heroes")
    c = _theme_colours(theme)
    section = _text(slide.get("section"))
    headline = _text(item.get("headline") or item.get("title")
                     or section)
    if kind == "cover":
        headline = _text(item.get("title") or headline)
    label = DESIGNS.get(kind, (kind, "", ""))[0]
    hidden = bool(parsed.get("hide"))
    body = _preview_body(kind, item, c)
    if kind == "cover":
        inner = (
            f'<div style="background:#{c["primary"]};color:#fff;'
            f'height:100%;display:flex;flex-direction:column;'
            f'justify-content:center;padding:28px 34px;'
            f'box-sizing:border-box">'
            f'<div style="width:54px;height:5px;'
            f'background:#{c["accent"]};margin-bottom:14px"></div>'
            f'<div style="font-size:26px;font-weight:800;'
            f'color:#{c["accent_soft"]};line-height:1.25">'
            f'{_esc(headline, 300)}</div>'
            f'<div style="font-size:13px;margin-top:10px;opacity:.9">'
            f'{_esc(item.get("subtitle"), 160)}</div></div>')
    else:
        inner = (
            f'<div style="background:#{c["primary"]};'
            f'padding:10px 18px 12px">'
            f'<div style="font-size:10px;font-weight:700;'
            f'letter-spacing:.08em;color:#{c["accent_soft"]};'
            f'text-transform:uppercase">{_esc(section, 80)}</div>'
            f'<div style="font-size:18px;font-weight:800;color:#fff;'
            f'line-height:1.3">{_esc(headline, 300)}</div></div>'
            f'<div style="height:4px;background:#{c["accent"]}"></div>'
            f'<div style="padding:12px 18px;display:flex;'
            f'flex-direction:column;gap:10px">{body}</div>')
    badge = (
        f'<div style="position:absolute;top:8px;right:8px;'
        f'background:#C00000;color:#fff;font-size:11px;'
        f'font-weight:800;padding:3px 10px;border-radius:999px">'
        f'HIDDEN — will not be built</div>' if hidden else "")
    note = (
        f'<div style="padding:6px 18px;font-size:11px;'
        f'color:#{c["muted"]};border-top:1px dashed #ccc">'
        f'✏️ Editor note: {_esc(parsed["note"], 200)}</div>'
        if parsed.get("note") else "")
    num = f"Slide {index} · " if index else ""
    return (
        f'<div style="position:relative;border:1px solid #ccc;'
        f'border-radius:10px;overflow:hidden;background:#fff;'
        f'width:100%;box-sizing:border-box;aspect-ratio:16/9;'
        f'{"opacity:.45;filter:grayscale(.6);" if hidden else ""}">'
        f'{badge}{inner}</div>'
        f'<div style="font-size:10px;color:#888;margin:2px 0 8px">'
        f'{num}{_esc(label, 40)} · {_esc(approx_label, 120)}</div>'
        f'{note}')


def render_slide_editor(T, template_id, plan, saved_designs,
                        saved_edits, theme=None):
    """Preview + design picker + typed instruction per slide.
    Returns (choices, edits): choices like render_slide_picker,
    edits = {slide_key: instruction text} (non-empty only)."""
    import streamlit as st
    choices, edits = {}, {}
    st.markdown("**" + T(
        "Slide preview — see & fix before generating",
        "Slide preview — မထုတ်ခင် ကြည့်ပြီး ပြင်ပါ") + "**")
    st.caption(T(
        "Each slide is previewed below (approximate). Pick a design "
        "(⭐ = suggested) and/or type how to change it: "
        "`hide` = skip slide · `title: …` · `headline: …` · "
        "`note: …` = editor note in PowerPoint speaker notes. "
        "Other typed text is kept as an editor note only — numbers "
        "and verbatim quotes are never changed.",
        "Slide တစ်ခုချင်း preview ပြထားတယ် (အနီးစပ်ဆုံး)။ "
        "Design ရွေးပါ (⭐ = အကြံပြု)၊ ပြင်ချင်တာကို စာရိုက်ထည့်ပါ: "
        "`hide` = slide ကျော် · `title: …` · `headline: …` · "
        "`note: …` = PowerPoint speaker notes ထဲက မှတ်ချက်။ "
        "အခြားစာသားက မှတ်ချက်အဖြစ်ပဲ သိမ်းမယ် — "
        "ကိန်းဂဏန်းနဲ့ quote အစစ်ကို ဘယ်တော့မှ မပြောင်းဘူး။"))
    for i, slide in enumerate(plan, start=1):
        sug = suggested_designs(slide)
        options = all_designs(slide)
        current = saved_designs.get(slide["slide_key"],
                                    slide["kind"])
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
        instruction = st.text_input(
            T(f"Slide {i} — how to change it (ဘယ်လိုပြင်မလဲ)",
              f"Slide {i} — ဘယ်လိုပြင်မလဲ"),
            value=saved_edits.get(slide["slide_key"], ""),
            placeholder="hide · title: … · headline: … · note: …",
            key=f"slide_edit_{template_id}_{slide['slide_key']}")
        if _text(instruction).strip():
            edits[slide["slide_key"]] = _text(instruction).strip()
        st.markdown(
            preview_html(
                slide, chosen_kind=chosen, theme=theme,
                parsed=parse_instruction(instruction), index=i,
                approx_label=T(
                    "Preview — approximate; final PowerPoint may "
                    "differ slightly",
                    "Preview — အနီးစပ်ဆုံး; PowerPoint အစစ်နဲ့ "
                    "အနည်းငယ် ကွာနိုင်တယ်")),
            unsafe_allow_html=True)
    return choices, edits
