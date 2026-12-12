"""rf_themes_extract.py — theme extraction + human/system selection (3.3 Coding).

Owner direction (2026-12-12): extract themes — show words with a theme
picker, split into categories, highlight with background colour; the
person AND the system can select, e.g. separate what is needed from
what is not needed.

How it works:
- The SYSTEM proposes themes in pure Python (no AI quota): one theme
  per codebook code that has coded quotes, grouped under its codebook
  dimension/category; plus keyword themes from frequent words in
  quotes that carry no code. Every theme gets its own colour.
- Quote text is shown with the theme's keywords highlighted in that
  theme's background colour (HTML), so the eye can scan by colour.
- The PERSON selects: keep/remove per theme, keep/remove per quote,
  rename a theme, merge themes, split a theme by group/department.
- Saving writes notes/themes_selected.json: kept themes (with Python
  counts n=X quotes, people where participant_id is mapped), removed
  themes listed (never silently dropped), removed quotes listed.
  Original coded_quotes.json / codebook are never changed.
- Integration point: analysis/report builders should read
  load_selected(notes_dir) and use kept_themes_only(payload) /
  filter_quotes_to_kept(quotes, payload) so only kept themes/quotes
  feed findings. Nothing existing is changed by this module.

Evidence rules: quote text is shown verbatim (only HTML-escaped and
highlight-wrapped); counts are Python; people counted only from
mapped participant_id, otherwise speakers are labelled as speakers.
"""

import html
import json
import re
from collections import Counter, defaultdict

SELECTED_FILE = "themes_selected.json"

# Distinct background colours (light, readable with dark text).
PALETTE = [
    ("#FCE8A6", "#5C4300"), ("#C7E8CA", "#14532D"), ("#BFE3F2", "#0B3D5C"),
    ("#F5C6D6", "#6B1230"), ("#DCCBF5", "#3B1D6E"), ("#FAD9B8", "#6B3A00"),
    ("#B8E6E0", "#064E47"), ("#F2B8B5", "#6E1410"), ("#D6E8B8", "#365314"),
    ("#C9D6F2", "#1E3A6E"), ("#F5E1A4", "#5C4A00"), ("#E3C9F2", "#4A1D6E"),
]

_STOP = {
    "the", "and", "for", "with", "that", "this", "from", "have", "has",
    "are", "was", "were", "they", "them", "then", "than", "but", "not",
    "you", "your", "our", "their", "there", "what", "when", "how", "all",
    "can", "will", "would", "about", "because", "very", "just", "also",
    "speaker", "moderator", "respondent", "unclear", "quote", "finding",
}
_WORD_RE = re.compile(r"[A-Za-z][A-Za-z\-']{2,}|[က-႟]{3,}")


def _s(v):
    return str(v or "").strip()


def _quote_text(q):
    return _s(q.get("quote") or q.get("text") or q.get("verbatim"))


def _quote_codes(q):
    codes = q.get("codes") or q.get("code") or []
    if isinstance(codes, str):
        codes = [codes]
    return [_s(c) for c in codes if _s(c)]


def _person_key(q):
    pid = _s(q.get("participant_id"))
    if pid and pid.lower() != "unmapped":
        return ("person", pid)
    sp = _s(q.get("speaker"))
    if sp:
        return ("speaker", _s(q.get("source") or q.get("group") or q.get("fgd")) + "|" + sp)
    return None


def normalize_codebook(codebook):
    """{code_id: {name, name_mm, category}} from any known shape."""
    out = {}
    codes = []
    if isinstance(codebook, dict):
        codes = codebook.get("codes") or codebook.get("codebook") or []
    elif isinstance(codebook, list):
        codes = codebook
    for c in codes or []:
        if not isinstance(c, dict):
            continue
        cid = _s(c.get("id") or c.get("code"))
        if not cid:
            continue
        out[cid] = {
            "name": _s(c.get("name_en") or c.get("label") or c.get("name") or cid),
            "name_mm": _s(c.get("name_mm")),
            "category": _s(c.get("dimension") or c.get("category") or "Other"),
        }
    return out


def _keywords(texts, limit=8):
    cnt = Counter()
    for t in texts:
        for w in _WORD_RE.findall(t.lower()):
            if w not in _STOP and len(w) >= 3:
                cnt[w] += 1
    return [w for w, _ in cnt.most_common(limit)]


def _counts(quotes):
    people, speakers = set(), set()
    for q in quotes:
        k = _person_key(q)
        if k and k[0] == "person":
            people.add(k[1])
        elif k:
            speakers.add(k[1])
    return {"quotes": len(quotes), "people": len(people),
            "speakers_unmapped": len(speakers)}


def propose_themes(quotes, codebook, keyword_min=3, keyword_max=6):
    """System proposal: code themes by category + keyword themes for
    uncoded quotes. Returns list of theme dicts, largest first."""
    cb = normalize_codebook(codebook)
    by_code, uncoded = defaultdict(list), []
    for q in quotes or []:
        if not _quote_text(q):
            continue
        codes = _quote_codes(q)
        if codes:
            for c in codes:
                by_code[c].append(q)
        else:
            uncoded.append(q)
    themes = []
    for cid, qs in by_code.items():
        meta = cb.get(cid, {"name": cid, "name_mm": "", "category": "Other"})
        kws = _keywords([_quote_text(q) for q in qs])
        name_words = [w.lower() for w in _WORD_RE.findall(meta["name"])
                      if w.lower() not in _STOP]
        themes.append({
            "id": "code:" + cid, "code": cid, "kind": "code",
            "name": meta["name"], "name_mm": meta["name_mm"],
            "category": meta["category"],
            "keywords": list(dict.fromkeys(name_words + kws))[:10],
            "quote_ids": [_s(q.get("id")) for q in qs],
            "counts": _counts(qs),
        })
    # Keyword themes: frequent words among uncoded quotes only, so a
    # keyword theme never duplicates a code theme's evidence.
    if uncoded:
        freq = Counter()
        for q in uncoded:
            for w in set(_WORD_RE.findall(_quote_text(q).lower())):
                if w not in _STOP:
                    freq[w] += 1
        used = set()
        for word, n in freq.most_common(40):
            if n < keyword_min or len([t for t in themes if t["kind"] == "keyword"]) >= keyword_max:
                continue
            qs = [q for q in uncoded if word in _quote_text(q).lower()
                  and _s(q.get("id")) not in used]
            if len(qs) < keyword_min:
                continue
            used.update(_s(q.get("id")) for q in qs)
            themes.append({
                "id": "kw:" + word, "code": "", "kind": "keyword",
                "name": word, "name_mm": "", "category": "Keyword (uncoded)",
                "keywords": [word],
                "quote_ids": [_s(q.get("id")) for q in qs],
                "counts": _counts(qs),
            })
    themes.sort(key=lambda t: (-t["counts"]["quotes"], t["category"], t["name"]))
    for i, t in enumerate(themes):
        bg, fg = PALETTE[i % len(PALETTE)]
        t["colour"], t["text_colour"] = bg, fg
    return themes


def highlight_html(text, keywords, colour, text_colour="#1a1a1a"):
    """Verbatim text, HTML-escaped, keywords wrapped in colour spans."""
    out = html.escape(str(text or ""))
    kws = sorted({k for k in (keywords or []) if k and len(k) >= 3},
                 key=len, reverse=True)
    for kw in kws:
        pat = re.compile(re.escape(html.escape(kw)), re.IGNORECASE)
        out = pat.sub(
            lambda m: (f'<span style="background:{colour};color:{text_colour};'
                       f'padding:0 3px;border-radius:3px">{m.group(0)}</span>'),
            out)
    return out


def merge_themes(themes, theme_ids, new_name=None):
    """Merge selected themes into one (quotes union, counts recomputed
    from quote_ids only — caller passes quotes for people counts)."""
    ids = set(theme_ids or [])
    picked = [t for t in themes if t["id"] in ids]
    if len(picked) < 2:
        return list(themes)
    merged = dict(picked[0])
    merged["id"] = "merged:" + "+".join(sorted(ids))
    merged["name"] = new_name or " + ".join(t["name"] for t in picked)
    merged["kind"] = "merged"
    merged["keywords"] = list(dict.fromkeys(
        k for t in picked for k in t.get("keywords", [])))[:12]
    merged["quote_ids"] = list(dict.fromkeys(
        q for t in picked for q in t.get("quote_ids", [])))
    merged["merged_from"] = sorted(ids)
    rest = [t for t in themes if t["id"] not in ids]
    return [merged] + rest


def split_theme(theme, quotes_by_id, by="group"):
    """Split one theme by quote group/department. Returns [theme] when
    there is nothing to split."""
    groups = defaultdict(list)
    for qid in theme.get("quote_ids", []):
        q = quotes_by_id.get(qid, {})
        key = _s(q.get(by) or q.get("fgd") or q.get("department") or "—")
        groups[key].append(qid)
    if len(groups) < 2:
        return [theme]
    out = []
    for i, (key, qids) in enumerate(sorted(groups.items())):
        t = dict(theme)
        t["id"] = f"{theme['id']}::{key}"
        t["name"] = f"{theme['name']} — {key}"
        t["quote_ids"] = qids
        bg, fg = PALETTE[(len(out) + 3) % len(PALETTE)]
        t["colour"], t["text_colour"] = bg, fg
        out.append(t)
    return out


def build_selected_payload(themes, quotes, kept_theme_ids,
                           removed_quote_ids=None, renames=None):
    """Kept/removed selection with Python counts. Removed is listed,
    never silently dropped."""
    by_id = {_s(q.get("id")): q for q in quotes or []}
    removed_q = set(removed_quote_ids or [])
    renames = renames or {}
    kept, removed = [], []
    for t in themes or []:
        qids = [q for q in t.get("quote_ids", []) if q not in removed_q]
        qs = [by_id[q] for q in qids if q in by_id]
        row = {
            "id": t["id"], "code": t.get("code", ""), "kind": t.get("kind", ""),
            "name": renames.get(t["id"]) or t["name"],
            "name_mm": t.get("name_mm", ""), "category": t.get("category", ""),
            "colour": t.get("colour", ""), "keywords": t.get("keywords", []),
            "quote_ids": qids, "counts": _counts(qs),
        }
        (kept if t["id"] in set(kept_theme_ids or []) else removed).append(row)
    all_q = [q for q in quotes or [] if _quote_text(q)]
    return {
        "version": 1,
        "base": _counts(all_q),
        "kept_themes": kept,
        "removed_themes": removed,
        "removed_quote_ids": sorted(removed_q),
        "note": ("Kept themes only feed analysis/report. Removed themes "
                 "and quotes are listed here, not deleted from coding."),
    }


def kept_themes_only(payload):
    return list((payload or {}).get("kept_themes") or [])


def filter_quotes_to_kept(quotes, payload):
    """Quotes belonging to a kept theme and not removed. When no
    selection was saved yet, returns quotes unchanged (no breakage)."""
    if not payload or not payload.get("kept_themes"):
        return list(quotes or [])
    keep_ids = {q for t in payload["kept_themes"] for q in t.get("quote_ids", [])}
    removed = set(payload.get("removed_quote_ids") or [])
    return [q for q in quotes or []
            if _s(q.get("id")) in keep_ids and _s(q.get("id")) not in removed]


def load_selected(notes_dir):
    try:
        from pathlib import Path
        data = json.loads((Path(notes_dir) / SELECTED_FILE).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def save_selected(payload, store_write):
    return store_write("notes", SELECTED_FILE,
                       json.dumps(payload, ensure_ascii=False, indent=1))


# --- Streamlit UI (st passed in by app.py) ---

def render_themes_section(st, T, quotes, codebook, notes_dir, store_write,
                          flash=None):
    with st.expander(T("Themes — pick what is needed (colour highlight)",
                       "Theme များ — လိုတာရွေးပါ (အရောင် highlight)")):
        st.caption(T(
            "The system proposes themes from coded quotes (Python, no AI quota). "
            "Each theme has a colour; its words are highlighted in the quotes. "
            "You select: keep/remove theme, keep/remove quote, rename. "
            "Only kept themes feed analysis/report.",
            "System က coded quote တွေကနေ theme အဆိုပြုတယ် (Python, AI quota မကုန်)။ "
            "Theme တစ်ခုချင်းမှာ အရောင်ရှိတယ်၊ quote ထဲက စကားလုံးတွေကို အဲဒီအရောင်နဲ့ highlight ပြတယ်။ "
            "ကိုယ်တိုင် ရွေးပါ — theme ထား/ဖယ်၊ quote ထား/ဖယ်၊ နာမည်ပြောင်း။ "
            "ထားတဲ့ theme ပဲ analysis/report ထဲ ဝင်မယ်။"))
        themes = propose_themes(quotes, codebook)
        if not themes:
            st.info(T("No coded quotes yet — attach codes in the Quotes grid above first.",
                      "Coded quote မရှိသေးဘူး — အပေါ် Quotes grid မှာ code အရင် တပ်ပါ။"))
            return
        saved = load_selected(notes_dir) or {}
        saved_kept = {t["id"] for t in saved.get("kept_themes", [])}
        saved_removed_q = set(saved.get("removed_quote_ids", []))
        saved_names = {t["id"]: t["name"] for t in
                       saved.get("kept_themes", []) + saved.get("removed_themes", [])}
        by_id = {_s(q.get("id")): q for q in quotes or []}

        # Theme picker: categories with colour chips.
        cats = []
        for t in themes:
            if t["category"] not in cats:
                cats.append(t["category"])
        pick_cat = st.multiselect(
            T("Theme picker — categories", "Theme picker — category များ"),
            cats, default=cats, key="rfo_theme_cats")
        shown = [t for t in themes if t["category"] in pick_cat]

        kept_ids, removed_qids, renames = [], [], {}
        for t in shown:
            c = t["counts"]
            people = (f"n={c['people']} people" if c["people"]
                      else f"{c['speakers_unmapped']} speaker(s), unmapped")
            chip = (f'<span style="background:{t["colour"]};color:{t["text_colour"]};'
                    f'padding:2px 10px;border-radius:10px;font-weight:700">'
                    f'{html.escape(t["name"])}</span> '
                    f'<small>{html.escape(t["category"])} · {c["quotes"]} quote(s) · {people}</small>')
            st.markdown(chip, unsafe_allow_html=True)
            col1, col2 = st.columns([1, 3])
            keep = col1.checkbox(
                T("Keep", "ထား"), key=f"rfo_theme_keep_{t['id']}",
                value=(t["id"] in saved_kept) if saved else True)
            new_name = col2.text_input(
                T("Theme name", "Theme နာမည်"), key=f"rfo_theme_name_{t['id']}",
                value=saved_names.get(t["id"], t["name"]),
                label_visibility="collapsed")
            if keep:
                kept_ids.append(t["id"])
            if new_name.strip() and new_name.strip() != t["name"]:
                renames[t["id"]] = new_name.strip()
            with st.expander(T(f"Quotes in this theme ({len(t['quote_ids'])})",
                               f"ဒီ theme ထဲက quote များ ({len(t['quote_ids'])})")):
                for qid in t["quote_ids"][:50]:
                    q = by_id.get(qid, {})
                    qcol1, qcol2 = st.columns([1, 9])
                    qkeep = qcol1.checkbox(
                        T("Keep", "ထား"), key=f"rfo_theme_q_{t['id']}_{qid}",
                        value=qid not in saved_removed_q,
                        label_visibility="collapsed")
                    if not qkeep:
                        removed_qids.append(qid)
                    src = " · ".join(x for x in [_s(q.get("speaker")),
                                                  _s(q.get("source") or q.get("group")),
                                                  _s(q.get("timestamp") or q.get("time_in_piece"))]
                                     if x)
                    qcol2.markdown(
                        highlight_html(_quote_text(q), t["keywords"],
                                       t["colour"], t["text_colour"])
                        + (f"<br><small>{html.escape(src)}</small>" if src else ""),
                        unsafe_allow_html=True)
                if len(t["quote_ids"]) > 50:
                    st.caption(T(f"Showing first 50 of {len(t['quote_ids'])} quotes.",
                                 f"Quote {len(t['quote_ids'])} ခုအနက် ပထမ ၅၀ ပြထားတယ်။"))
        # Themes hidden by the category picker keep their saved state.
        for t in themes:
            if t not in shown and t["id"] in saved_kept:
                kept_ids.append(t["id"])
        removed_qids.extend(q for q in saved_removed_q if q not in removed_qids
                            and not any(q in t["quote_ids"] for t in shown))
        if st.button(T("Save theme selection", "Theme ရွေးချယ်မှု သိမ်းမယ်"),
                     key="rfo_theme_save", type="primary"):
            payload = build_selected_payload(themes, quotes, kept_ids,
                                             removed_qids, renames)
            save_selected(payload, store_write)
            msg = T(f"Themes saved — kept {len(payload['kept_themes'])}, "
                    f"removed {len(payload['removed_themes'])} (listed, not deleted).",
                    f"Theme သိမ်းပြီးပြီ — ထား {len(payload['kept_themes'])}၊ "
                    f"ဖယ် {len(payload['removed_themes'])} (စာရင်းမှာပါတယ်၊ မဖျက်ပါ)။")
            (flash or st.success)(msg)
            st.rerun()
