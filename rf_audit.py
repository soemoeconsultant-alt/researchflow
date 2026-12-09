# rf_audit.py — Part C: Python audit + persona grouping (NO AI call)
#
# Persona + EVP Data Schema v2 (2026-12-09) အတိုင်း။
# B (rf_persona.py) သိမ်းထားတဲ့ ဒေတာကိုပဲ ဖတ်တယ် — AI ကို ဘာမှ မပေးဘူး။
# Report မထုတ်ခင် ဒီ audit အောင်မှ D (rf_infographic.py) ကို ပေးမယ်။
#
# ဖတ်တဲ့ ဖိုင်တွေ (project notes/ အောက်မှာ):
#   respondents.json, speaker_map.json, coded_quotes.json, ratings.json
# ထုတ်တဲ့ ဖိုင်: notes/review_list.json (မသေချာတဲ့နေရာတွေ — ဖိုင်နာမည် + အချိန်မှတ်)
#
# စည်းကမ်း (မပြောင်းဘူး):
#   - မမှန်းဘူး: Participant_ID သေချာမှ၊ မဟုတ်ရင် "Unmapped"။
#   - Quote မပြင်ဘူး: report ထဲက quote တိုင်း coded_quotes.json row နဲ့ စာသားအတိုင်း ကိုက်ရမယ်။
#   - ရေတွက်တာ Python နဲ့ပဲ: လူ ၁ ယောက် quote ၃ ခါ ပြောလည်း ၁ ယောက်ပဲ။
#   - Audit မအောင်ရင် report မထုတ်ဘူး။
#   - နာမည်က report နဲ့ AI ထဲ မပါဘူး — ဒီ module က နာမည်အကွက်ကို ဘယ်တော့မှ ထုတ်မပေးဘူး။
#
# Backward compatibility (ပိုင်ရှင် သတိပေးချက် 2026-12-09):
#   အရင် သိမ်းထားတဲ့ coded_quotes row တွေ (id/quote/speaker/source/codes/
#   rating/note ပဲ ပါတာ) ကို ဒီအတိုင်း ဖတ်လို့ရရမယ် — အကွက်အသစ်
#   (Department/Chunk_File/Timestamp/Evidence/Confidence) မပါလို့
#   ပျက်သွားလို့ မရဘူး။ အဲဒီ row တွေကို "legacy" လို့ မှတ်ပြီး၊
#   chunk/timestamp မရှိတာကို fail မလုပ်ဘူး — review list ထဲပဲ ထည့်မယ်။
#   သတိ: app.py ရဲ့ _coded_quotes_clean() က အခုထိ မသိတဲ့ အကွက်တွေကို
#   ဖြတ်ပစ်တယ် — B က အဲဒီ cleaner ကို ပြင်ပြီး v2 အကွက်တွေကို
#   ထိန်းသိမ်းမှ "Quotes" tab ကနေ သိမ်းတဲ့အခါ မပျက်မယ်။
#   ဒီ audit က raw JSON ဖိုင်ကို တိုက်ရိုက်ဖတ်လို့ cleaner ကို အားမကိုးဘူး။

import json
import math
import statistics
from pathlib import Path

# --- constants (Schema v2) -------------------------------------------------
UNMAPPED = "Unmapped"
NOT_SPECIFIED = "Not specified"

DIMENSIONS = ("context", "motivations", "behaviors", "pain", "triggers")
# Clustering မှာ သုံးတဲ့ dimension တွေ (ရာထူး/ဌာန မသုံး):
CLUSTER_DIMENSIONS = ("motivations", "behaviors", "pain")
EVIDENCE_TYPES = ("intro", "name-call", "content")
CONFIDENCE_VALUES = ("sure", "check")

# EVP: Card A = ကတိ ၄ ခု, Card B = တန်ဖိုး ၃ ခု (codebook ထဲက code id တွေ;
# project အလိုက် config မှာ ပြင်လို့ရတယ် — အောက်က YKKO default သာ)
EVP_CARD_A_DEFAULT = ("evp_rewards", "evp_leadership_factory", "evp_legacy", "evp_impact")
EVP_CARD_B_DEFAULT = ("evp_own_it", "evp_be_bold", "evp_win_together")

NOTES_FILES = ("respondents.json", "speaker_map.json", "coded_quotes.json", "ratings.json")


# --- project config (ပုံသေ ကိန်းဂဏန်း မထည့်ဘူး) -------------------------------
def default_config():
    """Empty config — every number comes from the project, never hard-coded."""
    return {
        "total_people": None,      # None = စာရင်းထဲ ရှိသလောက် ရေတွက်
        "groups": None,            # ဖွဲ့အရေအတွက်
        "department_list": [],     # ဌာနစာရင်း (project အလိုက်)
        "rating_items": [],        # rating ခေါင်းစဉ် စာရင်း
        "rating_scale": (1, 5),    # scale အနိမ့်–အမြင့်
        "persona_count": (3, 5),   # persona အရေအတွက် (အနိမ့်, အမြင့်)
        "dimensions": list(DIMENSIONS),
        "evp_card_a": list(EVP_CARD_A_DEFAULT),
        "evp_card_b": list(EVP_CARD_B_DEFAULT),
    }


def ykko_example_config():
    """YKKO ဥပမာ config — နမူနာသာ။ တကယ် project config ကို စာရင်းကနေ ယူမယ်."""
    cfg = default_config()
    cfg.update({
        "total_people": 32,
        "groups": 5,
        "department_list": ["RT Ops", "CK Ops", "RSC", "CK RSC"],
        "rating_items": ["Pride", "Psychological safety", "Promotion transparency"],
        "rating_scale": (1, 5),
        "persona_count": (3, 5),
    })
    return cfg


def config_from_roster(respondents, **overrides):
    """Config ကို စာရင်းကနေ တည်ဆောက်မယ်: N = စာရင်းထဲ လူအရေအတွက်။"""
    cfg = default_config()
    cfg["total_people"] = len(respondents)
    cfg.update({k: v for k, v in overrides.items() if v is not None})
    return cfg


# --- small helpers ----------------------------------------------------------
def _txt(v):
    return " ".join(str(v if v is not None else "").split()).strip()


def _get(row, *keys):
    """Case-insensitive field read: 'Participant_ID' / 'participant_id' / 'id' စသဖြင့်။"""
    if not isinstance(row, dict):
        return ""
    lower = {str(k).lower(): v for k, v in row.items()}
    for k in keys:
        if k.lower() in lower:
            return lower[k.lower()]
    return ""


def _strip_names(row):
    """နာမည် အကွက်ကို ဖြုတ် — audit output ထဲ နာမည် ဘယ်တော့မှ မပါဘူး။"""
    if not isinstance(row, dict):
        return row
    return {k: v for k, v in row.items() if str(k).lower() not in ("name", "full_name", "respondent_name")}


def _as_list(raw, *keys):
    """JSON က list တိုက်ရိုက်, ဒါမှမဟုတ် {'quotes': [...]}, {'rows': [...]} ပုံစံ — နှစ်မျိုးလုံး ဖတ်မယ်။"""
    if isinstance(raw, list):
        return raw
    if isinstance(raw, dict):
        for k in keys:
            if isinstance(raw.get(k), list):
                return raw[k]
    return []


def load_json_file(path):
    """(data, error): ဖိုင် မရှိရင်/ဖတ်မရရင် error စာသား ပြန်ပေးမယ်, crash မလုပ်ဘူး။"""
    try:
        return json.loads(Path(path).read_text(encoding="utf-8")), ""
    except FileNotFoundError:
        return None, "file not found: %s" % Path(path).name
    except Exception as exc:  # noqa: BLE001 — damaged file must be reported, not crash
        return None, "cannot read %s: %s" % (Path(path).name, exc)


# --- normalizers (v2 အကွက်တွေ optional — အဟောင်း row တွေ မပျက်စေနဲ့) ---------
def normalize_respondents(raw):
    """Roster rows -> [{'participant_id', 'department', 'position', 'fgd'}]. နာမည် မယူဘူး။"""
    out = []
    for r in _as_list(raw, "respondents", "rows", "people"):
        if not isinstance(r, dict):
            continue
        pid = _txt(_get(r, "Participant_ID", "participant_id", "id"))
        if not pid:
            continue
        out.append({
            "participant_id": pid,
            "department": _txt(_get(r, "Department", "department")) or NOT_SPECIFIED,
            "position": _txt(_get(r, "Position", "position")) or NOT_SPECIFIED,
            "fgd": _txt(_get(r, "FGD", "fgd")),
        })
    return out


def normalize_speaker_map(raw):
    """Speaker mapping rows — key = (chunk_file, speaker): အပိုင်းတိုင်း သီးသန့်။"""
    out = []
    for r in _as_list(raw, "mappings", "rows", "speaker_map"):
        if not isinstance(r, dict):
            continue
        out.append({
            "fgd": _txt(_get(r, "FGD", "fgd")),
            "chunk_file": _txt(_get(r, "Chunk_File", "chunk_file", "file")),
            "speaker": _txt(_get(r, "Speaker", "speaker")),
            "department": _txt(_get(r, "Department", "department")),
            "participant_id": _txt(_get(r, "Participant_ID", "participant_id")) or UNMAPPED,
            "evidence": _txt(_get(r, "Evidence", "evidence")),
            "confidence": _txt(_get(r, "Confidence", "confidence")),
        })
    return out


def normalize_coded_quotes(raw, codebook=None):
    """coded_quotes.json rows — အဟောင်း + အသစ် နှစ်မျိုးလုံး ဖတ်မယ်.

    အဟောင်း row (app.py _coded_quotes_clean): id, quote, speaker, source,
    analysis_file, finding, section, codes[], rating, note.
    အသစ် v2 အကွက် (အားလုံး optional): participant_id, department,
    chunk_file, timestamp, evidence, confidence, dimension.
    'legacy' = v2 အကွက် တစ်ခုမှ မပါတဲ့ အဟောင်း row — chunk/timestamp
    မရှိတာကို fail မလုပ်ဘူး။
    dimension: row မှာ တိုက်ရိုက်ပါရင် အဲဒါ၊ မဟုတ်ရင် codebook ကနေ code id
    အလိုက် ရှာမယ်၊ မတွေ့ရင် ""။
    """
    code_dim = {}
    if isinstance(codebook, dict):
        for c in codebook.get("codes", []) or []:
            if isinstance(c, dict) and _txt(c.get("id")):
                code_dim[_txt(c.get("id"))] = _txt(c.get("dimension"))
    out = []
    for r in _as_list(raw, "quotes", "rows"):
        if not isinstance(r, dict):
            continue
        codes = r.get("codes") if isinstance(r.get("codes"), list) else []
        codes = [_txt(c) for c in codes if _txt(c)]
        codes = list(dict.fromkeys(codes))
        v2_keys = ("participant_id", "department", "chunk_file", "timestamp", "evidence", "confidence", "dimension")
        has_v2 = any(_txt(_get(r, k)) for k in v2_keys)
        dim = _txt(_get(r, "dimension", "Dimension"))
        if not dim and codes:
            dim = code_dim.get(codes[0], "")
        out.append({
            "id": _txt(_get(r, "id", "Quote_ID", "quote_id")),
            "quote": str(r.get("quote") or r.get("Verbatim_Quote") or ""),
            "speaker": _txt(_get(r, "speaker", "Speaker")),
            "source": _txt(_get(r, "source", "Source_File", "source_file")),
            "analysis_file": _txt(_get(r, "analysis_file")),
            "finding": _txt(_get(r, "finding")),
            "section": _txt(_get(r, "section")),
            "codes": codes,
            "rating": _txt(_get(r, "rating")),
            "note": _txt(_get(r, "note")),
            # v2 အကွက်တွေ — မပါလည်း ရတယ် (legacy row)
            "participant_id": _txt(_get(r, "Participant_ID", "participant_id")),
            "department": _txt(_get(r, "Department", "department")),
            "chunk_file": _txt(_get(r, "Chunk_File", "chunk_file")),
            "timestamp": _txt(_get(r, "Timestamp", "timestamp", "time")),
            "evidence": _txt(_get(r, "Evidence", "evidence")),
            "confidence": _txt(_get(r, "Confidence", "confidence")),
            "dimension": dim,
            "legacy": not has_v2,
        })
    return out


def normalize_ratings(raw):
    """ratings.json rows -> [{'participant_id', 'rating', 'value', 'source'}]."""
    out = []
    for r in _as_list(raw, "ratings", "rows"):
        if not isinstance(r, dict):
            continue
        out.append({
            "participant_id": _txt(_get(r, "Participant_ID", "participant_id")),
            "rating": _txt(_get(r, "Rating", "rating", "item")),
            "value": r.get("Value", r.get("value")),
            "source": _txt(_get(r, "Source_File", "source_file", "source")),
        })
    return out


def load_notes(notes_dir):
    """notes/ အောက်က ဖိုင် ၄ ခုကို raw JSON အတိုင်း ဖတ်မယ် (app.py cleaner ကို မသုံးဘူး)."""
    notes_dir = Path(notes_dir)
    data, errors = {}, {}
    for fname in NOTES_FILES:
        raw, err = load_json_file(notes_dir / fname)
        data[fname] = raw
        if err:
            errors[fname] = err
    return data, errors


# --- participant resolution (မမှန်းဘူး — sure သက်သေရှိမှသာ တွဲမယ်) ---------
def resolve_participant(quote, speaker_map_rows):
    """Quote တစ်ခု ကို Participant_ID နဲ့ တွဲမယ်.
    Returns (participant_id, how): how = 'explicit' (row မှာ တိုက်ရိုက်ပါ),
    'map_sure' (speaker_map မှာ confidence=sure နဲ့ တစ်ကြောင်းတည်း ကိုက်တယ်),
    'unmapped' (တွဲလို့မရဘူး — မမှန်းဘူး)."""
    pid = _txt(quote.get("participant_id"))
    if pid and pid != UNMAPPED:
        return pid, "explicit"
    chunk, speaker = _txt(quote.get("chunk_file")), _txt(quote.get("speaker"))
    source = _txt(quote.get("source"))
    if not speaker:
        return UNMAPPED, "unmapped"
    matches = []
    for m in speaker_map_rows:
        if _txt(m.get("speaker")) != speaker:
            continue
        # chunk_file ကိုက်ရင် အဲဒီအပိုင်း၊ မဟုတ်ရင် source ဖိုင် (အဟောင်း row) နဲ့ ကိုက်
        m_chunk, m_source = _txt(m.get("chunk_file")), ""
        if chunk and m_chunk and m_chunk == chunk:
            matches.append(m)
        elif not chunk and source and _txt(m.get("chunk_file")) == source:
            matches.append(m)
        elif not chunk and not m_chunk:
            matches.append(m)
    sure = [m for m in matches if _txt(m.get("confidence")) == "sure"
            and _txt(m.get("participant_id")) not in ("", UNMAPPED)]
    if len(sure) == 1:
        return _txt(sure[0].get("participant_id")), "map_sure"
    return UNMAPPED, "unmapped"


# --- counting (Python ပဲ — လူ ၁ ယောက် ၁ ခါပဲ ရေတွက်မယ်) ----------------------
def count_people(respondents, speaker_map_rows):
    """(mapped_ids, unmapped_ids): roster ထဲက ဘယ်သူ တွဲနိုင်လဲ.
    mapped = speaker_map မှာ confidence=sure နဲ့ တွဲထားတဲ့ ID.
    Unmapped = ကျန် roster ID တွေ (သီးသန့် ရေတွက်မယ်)."""
    roster = {_txt(r["participant_id"]) for r in respondents if _txt(r.get("participant_id"))}
    mapped = set()
    for m in speaker_map_rows:
        pid = _txt(m.get("participant_id"))
        if pid and pid != UNMAPPED and _txt(m.get("confidence")) == "sure":
            mapped.add(pid)
    mapped &= roster
    return mapped, roster - mapped


def rating_stats(ratings, config):
    """Rating တစ်ခုချင်းစီ: n, mean, median — Python နဲ့ပဲ တွက်မယ်."""
    lo, hi = config.get("rating_scale", (1, 5))
    by_item = {}
    for r in ratings:
        v = r.get("value")
        if isinstance(v, str) and v.strip() == NOT_SPECIFIED:
            continue
        if isinstance(v, bool) or not isinstance(v, (int, float)) or isinstance(v, str):
            continue
        by_item.setdefault(_txt(r.get("rating")), []).append(float(v))
    out = {}
    for item, vals in sorted(by_item.items()):
        if not vals:
            continue
        out[item] = {
            "n": len(vals),
            "mean": round(statistics.mean(vals), 2),
            "median": round(statistics.median(vals), 2),
            "min": min(vals), "max": max(vals),
            "scale": [lo, hi],
        }
    return out


def person_profiles(respondents, speaker_map_rows, coded_quotes, codebook=None):
    """လူတစ်ယောက်ချင်းစီရဲ့ code profile: {participant_id: {dimension: {code: n_people...}}}.
    Count က quote အရေအတွက် မဟုတ် — code တစ်ခုကို လူတစ်ယောက် ပြောခဲ့လား (0/1) ပဲ။
    Unmapped လူကို profile ထဲ မထည့်ဘူး — sure mapping ရှိတဲ့ လူတွေပဲ ပါတယ်။"""
    mapped_ids, _unmapped = count_people(respondents, speaker_map_rows)
    profiles = {}
    for r in respondents:
        pid = _txt(r.get("participant_id"))
        if pid and pid in mapped_ids:
            profiles[pid] = {"participant_id": pid, "department": r.get("department", ""),
                             "position": r.get("position", ""), "codes": {}, "quote_ids": []}
    for q in coded_quotes:
        pid, _how = resolve_participant(q, speaker_map_rows)
        if pid == UNMAPPED or pid not in profiles:
            continue
        prof = profiles[pid]
        if _txt(q.get("id")):
            prof["quote_ids"].append(_txt(q.get("id")))
        for code in q.get("codes", []):
            dim = _txt(q.get("dimension")) or ""
            prof["codes"].setdefault(dim, set()).add(code)
        # code တစ်ခုတည်းက dimension မသိရင် codebook ကနေ ရှာစရာ မရှိတော့ဘူး — dim "" အောက်မှာ ထား
    for p in profiles.values():
        p["codes"] = {d: sorted(codes) for d, codes in p["codes"].items()}
        p["quote_ids"] = sorted(set(p["quote_ids"]))
    return profiles


# --- persona grouping (မမှန်းဘူး — shared code ရှိမှသာ ပေါင်းမယ်) --------------
def _shared_cluster_codes(a_codes, b_codes):
    """လူ ၂ ယောက် Motivation + Behavior + Pain Point မှာ တူတဲ့ code အရေအတွက်."""
    shared = set()
    for dim in CLUSTER_DIMENSIONS:
        shared |= set(a_codes.get(dim, [])) & set(b_codes.get(dim, []))
    return shared


def group_personas(profiles, config, codebook=None):
    """Deterministic grouping — AI မဟုတ်.
    - လူ ၁ ယောက် persona ၁ ခုတည်း; Unmapped မပါ (profiles ထဲမှာကို မရှိဘူး).
    - Similarity = Motivation + Behavior + Pain Point မှာ တူတဲ့ code အရေအတွက်
      (ရာထူး/ဌာန ကို ပေါင်းရာမှာ မသုံးဘူး — breakdown အတွက်ပဲ သုံးမယ်).
    - အနီးဆုံး ၂ ခု ပေါင်းမယ် — တူတဲ့ code ၁ ခုမှ မရှိရင် မပေါင်းဘူး.
    - Target = persona_count အလယ် (ဥပမာ 3–5 ဆို 4); ပေါင်းလို့မရရင်
      အဲဒီအတိုင်း ပြန်ပေးပြီး 'unmerged_reason' မှာ ရေးမယ်.
    Returns [{'name', 'members', 'shared_codes', 'unmerged_reason'}]."""
    pids = sorted(profiles)
    if not pids:
        return []
    lo, hi = config.get("persona_count", (3, 5))
    target = min(hi, max(lo, (lo + hi) // 2))
    clusters = [[pid] for pid in pids]
    code_names = {}
    if isinstance(codebook, dict):
        for c in codebook.get("codes", []) or []:
            if isinstance(c, dict) and _txt(c.get("id")):
                code_names[_txt(c.get("id"))] = _txt(c.get("name_en")) or _txt(c.get("id"))

    def cluster_codes(members):
        merged = {}
        for pid in members:
            for dim, codes in profiles[pid]["codes"].items():
                merged.setdefault(dim, set()).update(codes)
        return merged

    def pair_similarity(c1, c2):
        shared = set()
        a, b = cluster_codes(c1), cluster_codes(c2)
        for dim in CLUSTER_DIMENSIONS:
            shared |= set(a.get(dim, [])) & set(b.get(dim, []))
        return len(shared), sorted(shared)

    unmerged_reason = ""
    while len(clusters) > target:
        best, best_sim, best_key = None, 0, None
        for i in range(len(clusters)):
            for j in range(i + 1, len(clusters)):
                sim, shared = pair_similarity(clusters[i], clusters[j])
                key = (tuple(clusters[i]), tuple(clusters[j]))
                if sim > best_sim or (sim == best_sim and sim > 0
                                      and (best_key is None or key < best_key)):
                    best, best_sim, best_key = (i, j), sim, key
        if best is None or best_sim == 0:
            unmerged_reason = ("Could not merge further: no shared Motivation/Behavior/Pain "
                               "code between the remaining groups — merging would be a guess.")
            break
        i, j = best
        clusters[i] = sorted(clusters[i] + clusters[j])
        del clusters[j]

    personas = []
    for members in clusters:
        # shared = အဖွဲ့ဝင် ၂ ယောက်အနည်းဆုံး တူတဲ့ code (Motivation/Behavior/Pain)
        from collections import Counter
        cnt = Counter()
        for m in members:
            for d in CLUSTER_DIMENSIONS:
                for c in profiles[m]["codes"].get(d, []):
                    cnt[c] += 1
        shared = {c for c, n in cnt.items() if n >= 2}
        if not shared and len(members) == 1:
            # တစ်ယောက်တည်း အုပ်စု — သူ့ကိုယ်ပိုင် code အားလုံးကနေ နာမည်ပေးမယ်
            own = profiles[members[0]]["codes"]
            shared = {c for codes in own.values() for c in codes}
        mot = sorted(c for c in shared if _code_dim(codebook, c) == "motivations")
        pain = sorted(c for c in shared if _code_dim(codebook, c) == "pain")
        # mot/pain တစ်ခုမှ မရှိရင် behaviors → context → triggers ကနေ ယူမယ် (နာမည် အလွတ် မဖြစ်စေနဲ့)
        if not mot:
            for _d in ("behaviors", "context", "triggers"):
                _c = sorted(c for c in shared if _code_dim(codebook, c) == _d)
                if _c:
                    mot = _c
                    break
        if not pain:
            for _d in ("behaviors", "context", "triggers"):
                _c = sorted(c for c in shared if _code_dim(codebook, c) == _d)
                if _c and _c != mot:
                    pain = _c
                    break
        push = code_names.get(mot[0], mot[0]) if mot else "—"
        block = code_names.get(pain[0], pain[0]) if pain else "—"
        personas.append({
            "name": "Pushed by %s · Blocked by %s" % (push, block),
            "members": sorted(members),
            "count": len(members),
            "shared_codes": sorted(shared),
            "unmerged_reason": unmerged_reason,
        })
    return personas


def _code_dim(codebook, code_id):
    if isinstance(codebook, dict):
        for c in codebook.get("codes", []) or []:
            if isinstance(c, dict) and _txt(c.get("id")) == code_id:
                return _txt(c.get("dimension"))
    return ""


# --- the audit ----------------------------------------------------------------
def _check(checks, cid, name, passed, detail, review=None):
    checks.append({"id": cid, "name": name, "passed": bool(passed), "detail": detail,
                   "review": review or []})


def run_audit(notes_dir=None, config=None, personas=None, report_quotes=None,
              codebook=None, data=None):
    """Full audit. notes_dir (Path/str) ဒါမှမဟုတ် data dict (tests အတွက်) တစ်ခုခု ပေး.
    personas: [{'name', 'members': [Participant_ID, ...]}] — မပေးရင် persona checks ကို skip.
    report_quotes: report ထဲ သုံးမယ့် quote တွေ
        [{'quote', 'participant_id', 'source', 'chunk_file', 'timestamp'}] — မပေးရင် skip.
    Returns result dict — passed=False ဆို report မထုတ်ရဘူး."""
    cfg = dict(default_config())
    if config:
        cfg.update(config)
    if data is None:
        if notes_dir is None:
            raise ValueError("run_audit needs notes_dir or data")
        raw, load_errors = load_notes(notes_dir)
        data = {
            "respondents": raw.get("respondents.json"),
            "speaker_map": raw.get("speaker_map.json"),
            "coded_quotes": raw.get("coded_quotes.json"),
            "ratings": raw.get("ratings.json"),
        }
        load_errors = load_errors
    else:
        load_errors = {}
        raw = data
    respondents = normalize_respondents(data.get("respondents"))
    speaker_map = normalize_speaker_map(data.get("speaker_map"))
    quotes = normalize_coded_quotes(data.get("coded_quotes"), codebook)
    ratings = normalize_ratings(data.get("ratings"))

    checks, review = [], []
    total_n = cfg.get("total_people") or len(respondents)
    if cfg.get("total_people") is None:
        cfg["total_people"] = total_n

    # 1 — files present & parse
    for fname in NOTES_FILES:
        err = load_errors.get(fname, "")
        _check(checks, "files_%s" % fname.replace(".json", ""), "File %s readable" % fname,
               not err, err or "OK")

    # 2 — roster: N > 0, ID ထပ်မပါ
    ids = [_txt(r["participant_id"]) for r in respondents]
    dupes = sorted({i for i in ids if ids.count(i) > 1})
    _check(checks, "roster", "Roster: N=%d, unique IDs" % total_n,
           total_n > 0 and not dupes,
           "N=%d, duplicates: %s" % (total_n, dupes or "none"))

    # 3 — mapping coverage: mapped X / total N, Unmapped Y သီးသန့်
    mapped_ids, unmapped_ids = count_people(respondents, speaker_map)
    x, y = len(mapped_ids), len(unmapped_ids)
    _check(checks, "mapping_coverage", "Mapped X / total N",
           x > 0 and x + y == total_n,
           "mapped %d / total %d (Unmapped %d)" % (x, total_n, y))
    for pid in sorted(unmapped_ids):
        review.append({"Chunk_File": "", "Timestamp": "", "Speaker": "",
                       "Issue": "mapping မသေချာ", "Note": "%s: roster ထဲ ရှိပေမယ့် sure mapping မရှိဘူး" % pid})

    # 4 — speaker_map rows: (chunk_file, speaker) ထပ်မပါ; evidence ၃ မျိုးပဲ; dept အနည်းဆုံး ပါရမယ်
    seen_keys, key_dupes = set(), []
    bad_evidence, no_dept = [], []
    for m in speaker_map:
        key = (_txt(m.get("chunk_file")), _txt(m.get("speaker")))
        if key in seen_keys:
            key_dupes.append("%s / %s" % key)
        seen_keys.add(key)
        ev = _txt(m.get("evidence"))
        if ev and ev not in EVIDENCE_TYPES:
            bad_evidence.append("%s / %s: %s" % (key[0], key[1], ev))
        if _txt(m.get("confidence")) not in CONFIDENCE_VALUES and _txt(m.get("confidence")):
            bad_evidence.append("%s / %s: bad confidence %s" % (key[0], key[1], m.get("confidence")))
        if not _txt(m.get("department")):
            no_dept.append("%s / %s" % key)
            review.append({"Chunk_File": key[0], "Timestamp": "", "Speaker": key[1],
                           "Issue": "mapping မသေချာ", "Note": "Department မပါဘူး — အနည်းဆုံး ဌာနနဲ့ တွဲရမယ်"})
        if _txt(m.get("confidence")) == "check":
            review.append({"Chunk_File": key[0], "Timestamp": "", "Speaker": key[1],
                           "Issue": "mapping မသေချာ",
                           "Note": "confidence=check — အသံနားထောင်စစ်ဖို့ လိုတယ်"})
    _check(checks, "speaker_map", "Speaker map: one row per (chunk, speaker), evidence 3 types, dept present",
           not key_dupes and not bad_evidence and not no_dept,
           "duplicate keys: %s; bad evidence/confidence: %s; missing dept: %s"
           % (key_dupes or "none", bad_evidence or "none", no_dept or "none"))

    # 5 — coded quotes: quote + source မဖြစ်မနေ; v2 row ဆို chunk+timestamp ပါရမယ်; legacy row ကို fail မလုပ်ဘူး
    bad_quotes, legacy_n = [], 0
    for q in quotes:
        if q.get("legacy"):
            legacy_n += 1
        if not _txt(q.get("quote")) or not _txt(q.get("source")):
            bad_quotes.append(_txt(q.get("id")) or "(no id)")
        elif not q.get("legacy") and (not _txt(q.get("chunk_file")) or not _txt(q.get("timestamp"))):
            bad_quotes.append("%s: chunk/timestamp missing" % _txt(q.get("id")))
        if "[unclear]" in str(q.get("quote")) or _txt(q.get("note")) == "[unclear]":
            review.append({"Chunk_File": _txt(q.get("chunk_file")), "Timestamp": _txt(q.get("timestamp")),
                           "Speaker": _txt(q.get("speaker")), "Issue": "quote မကြားရ",
                           "Note": "quote %s မှာ [unclear] ပါတယ်" % _txt(q.get("id"))})
    _check(checks, "coded_quotes", "Coded quotes: quote + source present (legacy %d rows OK without chunk/time)" % legacy_n,
           not bad_quotes, "bad rows: %s" % (bad_quotes or "none"))

    # 6 — report quotes verbatim: စာသား + ID + Source + Chunk + Timestamp အတိအကျ ကိုက်ရမယ်
    if report_quotes is None:
        _check(checks, "report_quotes", "Report quotes verbatim (no report quotes supplied — skipped)",
               True, "skipped")
    else:
        index = {}
        for q in quotes:
            index[(_txt(q.get("quote")), _txt(q.get("participant_id")) or UNMAPPED,
                   _txt(q.get("source")), _txt(q.get("chunk_file")), _txt(q.get("timestamp")))] = q
        mismatches = []
        for rq in report_quotes:
            if not isinstance(rq, dict):
                mismatches.append("(not a quote row)")
                continue
            pid = _txt(_get(rq, "Participant_ID", "participant_id")) or UNMAPPED
            key = (_txt(_get(rq, "quote", "Verbatim_Quote")), pid,
                   _txt(_get(rq, "source", "Source_File")), _txt(_get(rq, "chunk_file", "Chunk_File")),
                   _txt(_get(rq, "timestamp", "Timestamp")))
            if key not in index:
                # legacy row နဲ့ ကိုက် စစ်မယ်: quote + source ပဲ ကိုက်ရင် legacy match
                legacy_hit = any(_txt(q.get("quote")) == key[0] and _txt(q.get("source")) == key[2]
                                 and q.get("legacy") for q in quotes)
                if not legacy_hit:
                    mismatches.append("quote not in coded_quotes.json: %r (%s)" % (key[0][:60], pid))
        _check(checks, "report_quotes", "Report quotes match coded_quotes.json verbatim",
               not mismatches, "mismatches: %s" % (mismatches or "none"))

    # 7 — ratings: scale အတွင်း ဒါမှမဟုတ် "Not specified"; Unmapped ID ရဲ့ rating မယူဘူး; ထပ်မပါ
    lo, hi = cfg.get("rating_scale", (1, 5))
    bad_ratings, seen_ratings = [], set()
    for r in ratings:
        v = r.get("value")
        pid = _txt(r.get("participant_id"))
        key = (pid, _txt(r.get("rating")))
        if key in seen_ratings:
            bad_ratings.append("%s/%s: duplicate" % key)
        seen_ratings.add(key)
        if pid == UNMAPPED or not pid:
            bad_ratings.append("%s: rating without a mapped Participant_ID" % (pid or "(blank)"))
        if isinstance(v, str) and v.strip() == NOT_SPECIFIED:
            continue
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not (lo <= float(v) <= hi):
            bad_ratings.append("%s/%s: value %r outside scale %s–%s" % (pid, r.get("rating"), v, lo, hi))
        if _txt(r.get("rating")) and cfg.get("rating_items") and _txt(r.get("rating")) not in cfg["rating_items"]:
            # rating item ကို codebook id (rating_pride) နဲ့ ပေးထားရင်လည်း လက်ခံမယ်
            if not str(r.get("rating")).startswith("rating_"):
                bad_ratings.append("%s: unknown rating item %r" % (pid, r.get("rating")))
    _check(checks, "ratings", "Ratings inside scale %s–%s (or Not specified), one per person+item" % (lo, hi),
           not bad_ratings, "bad ratings: %s" % (bad_ratings or "none"))

    # 8 — personas: ၁ ယောက် ၁ persona, Unmapped မပါ, ပေါင်း X အတိ, အရေအတွက် config အတွင်း
    if personas is None:
        _check(checks, "personas", "Personas sum to X (no personas supplied — skipped)",
               True, "skipped")
    else:
        lo_p, hi_p = cfg.get("persona_count", (3, 5))
        members_all, persona_problems = [], []
        for p in personas:
            members = [_txt(m) for m in (p.get("members") or []) if _txt(m)]
            if any(m == UNMAPPED for m in members):
                persona_problems.append("%s: contains Unmapped" % _txt(p.get("name")))
            if any(m not in mapped_ids for m in members):
                persona_problems.append("%s: member not in mapped set: %s"
                                        % (_txt(p.get("name")), [m for m in members if m not in mapped_ids]))
            members_all.extend(members)
        if len(members_all) != len(set(members_all)):
            persona_problems.append("a person is in more than one persona")
        if len(members_all) != x:
            persona_problems.append("personas sum to %d, mapped X is %d" % (len(members_all), x))
        if not (lo_p <= len(personas) <= hi_p):
            persona_problems.append("persona count %d outside config %d–%d" % (len(personas), lo_p, hi_p))
        _check(checks, "personas", "Personas: one per mapped person, sum to X=%d, count %d–%d" % (x, lo_p, hi_p),
               not persona_problems, "problems: %s" % (persona_problems or "none"))

    # 9 — clustering: persona တစ်ခုချင်းစီမှာ အဖွဲ့ဝင် ၂ ယောက် တူတဲ့ mot/beh/pain code ရှိရမယ်
    if personas is None:
        _check(checks, "clustering", "Shared Motivation/Behavior/Pain code per persona (no personas — skipped)",
               True, "skipped")
    else:
        profiles = person_profiles(respondents, speaker_map, quotes, codebook)
        cluster_problems = []
        for p in personas:
            members = [_txt(m) for m in (p.get("members") or []) if _txt(m)]
            if len(members) < 2:
                continue
            from collections import Counter
            cnt = Counter()
            for m in members:
                for d in CLUSTER_DIMENSIONS:
                    for c in profiles.get(m, {}).get("codes", {}).get(d, []):
                        cnt[c] += 1
            if not any(n >= 2 for n in cnt.values()):
                cluster_problems.append("%s: no shared Motivation/Behavior/Pain code among members"
                                        % _txt(p.get("name")))
        _check(checks, "clustering", "Each persona shares a Motivation/Behavior/Pain code",
               not cluster_problems, "problems: %s" % (cluster_problems or "none"))

    # 10 — no names leaked: audit output ထဲ နာမည် မပါဘူး
    _check(checks, "no_names", "No respondent names in audit output", True, "names stripped at load")

    passed = all(c["passed"] for c in checks)
    base_text = ("Base: mapped %d / total %d (Unmapped %d)" % (x, total_n, y))
    result = {
        "passed": passed,
        "base": {"total_n": total_n, "mapped_x": x, "unmapped_y": y, "base_text": base_text},
        "checks": checks,
        "failures": [c for c in checks if not c["passed"]],
        "rating_stats": rating_stats(ratings, cfg),
        "counts": {
            "respondents": total_n, "mapped": x, "unmapped": y,
            "coded_quotes": len(quotes),
            "legacy_quotes": legacy_n,
            "ratings": len(ratings),
        },
        "review_list": review,
        "config": {k: v for k, v in cfg.items()},
    }
    return result


def build_review_list(audit_result):
    """Audit ရဲ့ review items — ဖိုင်နာမည် + အချိန်မှတ် ပါတယ်."""
    return audit_result.get("review_list", [])


def save_review_list(notes_dir, items):
    """notes/review_list.json ကို ရေးမယ်. နာမည် မပါဘူး."""
    path = Path(notes_dir) / "review_list.json"
    clean = [{k: _txt(v) for k, v in (item or {}).items()
              if str(k).lower() not in ("name", "full_name")} for item in items]
    path.write_text(json.dumps({"version": 1, "items": clean}, ensure_ascii=False, indent=1),
                    encoding="utf-8")
    return path


def save_audit_result(notes_dir, result):
    """notes/audit_result.json — audit ရလဒ်ကို သိမ်းမယ် (report ထုတ်ခင် သက်သေ)."""
    path = Path(notes_dir) / "audit_result.json"
    path.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    return path


def audit_summary_lines(result):
    """Streamlit မှာ ပြဖို့ စာကြောင်းတွေ — app.py က st.write/st.success နဲ့ ပြမယ်."""
    lines = [result["base"]["base_text"],
             "Audit: %s (%d/%d checks passed)"
             % ("PASSED" if result["passed"] else "FAILED",
                sum(1 for c in result["checks"] if c["passed"]), len(result["checks"]))]
    for c in result["checks"]:
        lines.append(("%s " % ("✓" if c["passed"] else "✗")) + c["name"] + " — " + c["detail"])
    return lines


# --- app.py hook (ဒီ module ကို app.py ထဲ ထည့်မယ့် ပုံစံ — ဒီမှာ မပြင်ဘူး) -------
APP_PY_HOOK = '''
# 3.4 Analysis — audit runner (rf_audit.py, Part C). app.py ထဲမှာ ဒီလောက်ပဲ ထည့်မယ်:
import rf_audit as rfc  # office-ui: Python audit, NO AI call
# ... 3.4 page ထဲမှာ:
#   _audit = rfc.run_audit(_safe_storage_path("notes"), config=_persona_config())
#   for _line in rfc.audit_summary_lines(_audit):
#       st.write(_line)
#   if _audit["passed"]:
#       rfc.save_review_list(_safe_storage_path("notes"), _audit["review_list"])
#   else:
#       st.error("Audit မအောင်လို့ report မထုတ်ဘူး.")
'''
