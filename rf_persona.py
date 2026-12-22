# rf_persona.py — Part B: persona mapping + coding additions (office-ui, NO AI call)
#
# Data contract v1: goals/researchflow-app-study/files/researchflow-persona-data-contract-2026-12-09.md
# Field names follow the helper's rf_audit.py / rf_infographic.py (Parts C, D):
#   chunk_file, speaker, department, participant_id, evidence, confidence,
#   timestamp, dimension, fgd, "mappings", "respondents", "ratings", "items".
#
# Rules that never change:
#   - No number is hard-coded: people, groups, departments, rating headings,
#     scale and persona range all come from the project's own files.
#   - Speaker numbers belong to ONE transcript piece (chunk_file), never a whole FGD.
#   - Department is the minimum mapping. participant_id is written only when
#     confidence == "sure"; otherwise it stays "" (= Unmapped). Never guessed.
#   - A quote's text is never edited here. Counts are made in Python.
#   - Names live only in respondents.json ("name") and never leave it:
#     public_respondents(), read_bundle() and audit_data() strip them.
#   - A missing file reads as empty. A damaged file reads as empty AND is
#     never overwritten (save raises DamagedFile).
#
# Streamlit is imported only inside the render_* functions, so the pure
# part can be tested (and read by Parts C/D) without it.

import functools
import hashlib
import math
import json
import os
import re
import unicodedata
import statistics
from datetime import datetime
from pathlib import Path

CONTRACT_VERSION = 1
UNMAPPED = "Unmapped"
NOT_SPECIFIED = "Not specified"

CONFIG_FILE = "persona_config.json"
RESPONDENTS_FILE = "respondents.json"
SPEAKER_MAP_FILE = "speaker_map.json"
RATINGS_FILE = "ratings.json"
REVIEW_FILE = "review_list.json"
CODED_QUOTES_FILE = "coded_quotes.json"
AUDIT_RESULT_FILE = "audit_result.json"

ROLES = ("respondent", "moderator", "other")
EVIDENCE_TYPES = ("intro", "name-call", "content")
CONFIDENCE_VALUES = ("sure", "check")
EVP_VALUES = ("match", "gap")
REVIEW_KINDS = ("speaker_map", "quote", "rating", "audit", "manual")
DEFAULT_DIMENSIONS = ("context", "motivations", "behaviors", "pain", "triggers")

# Optional fields on a coded_quotes.json row (all strings except unclear).
QUOTE_OPTIONAL_STR = ("participant_id", "department", "chunk_file", "timestamp",
                      "evidence", "confidence", "dimension", "evp")
QUOTE_OPTIONAL_BOOL = ("unclear",)
QUOTE_CORE = ("id", "quote", "speaker", "source", "analysis_file", "finding",
              "section", "codes", "rating", "note")
MAX_CODES = 3


class DamagedFile(Exception):
    """The saved file cannot be read — it is left exactly as it is."""


# --- small helpers -----------------------------------------------------------
def _txt(v):
    return " ".join(str(v if v is not None else "").split()).strip()


def _get(row, *keys):
    """Case-insensitive field read ('Chunk_File' / 'chunk_file')."""
    if not isinstance(row, dict):
        return ""
    lower = {str(k).lower(): v for k, v in row.items()}
    for k in keys:
        if k.lower() in lower and lower[k.lower()] is not None:
            return lower[k.lower()]
    return ""


def _int_or_none(v):
    if isinstance(v, bool) or v is None:
        return None
    try:
        f = float(str(v).strip())
    except (TypeError, ValueError):
        return None
    if f != f or f in (float("inf"), float("-inf")) or f != int(f):
        return None
    return int(f)


def _num_or_none(v):
    if isinstance(v, bool) or v is None:
        return None
    try:
        f = float(str(v).strip())
    except (TypeError, ValueError):
        return None
    if f != f or f in (float("inf"), float("-inf")):
        return None
    return int(f) if f == int(f) else f


def _slug(s, fallback="item"):
    out = re.sub(r"[^a-z0-9]+", "_", _txt(s).lower()).strip("_")
    return out or fallback


def _safe_extra(v, depth=0):
    """True when an unknown value is plain JSON data that is safe to keep."""
    if v is None or isinstance(v, (str, int, float, bool)):
        return not (isinstance(v, float) and v != v)
    if depth >= 3:
        return False
    if isinstance(v, list):
        return len(v) <= 200 and all(_safe_extra(x, depth + 1) for x in v)
    if isinstance(v, dict):
        return len(v) <= 200 and all(isinstance(k, str) and _safe_extra(x, depth + 1) for k, x in v.items())
    return False


# --- storage -------------------------------------------------------------------
class Store:
    """Where the notes/ files live. app.py passes its own read/write (local +
    Drive); tests use LocalStore. read_text(name) -> str or None (missing).
    write_text(name, text) must be atomic. guard(name), when given, is called
    before a write to a file that could not be read (app.py: _stop_if_damaged)."""

    def __init__(self, read_text, write_text, guard=None, now=None):
        self.read_text = read_text
        self.write_text = write_text
        self.guard = guard
        self.now = now or (lambda: datetime.now().strftime("%Y-%m-%d %H:%M"))


class LocalStore(Store):
    """Plain folder store (tests, harness, and read-only use by Parts C/D)."""

    def __init__(self, notes_dir, now=None):
        self.dir = Path(notes_dir)

        def _read(name):
            p = self.dir / name
            return p.read_text(encoding="utf-8") if p.exists() else None

        def _write(name, text):
            self.dir.mkdir(parents=True, exist_ok=True)
            p = self.dir / name
            tmp = self.dir / (".%s.tmp" % name)
            tmp.write_text(text, encoding="utf-8")
            os.replace(tmp, p)

        Store.__init__(self, _read, _write, None, now)


def read_json(store, name):
    """(data, state): state is 'ok', 'missing' or 'damaged'. Never raises."""
    try:
        text = store.read_text(name)
    except Exception:  # noqa: BLE001 — unreadable counts as damaged, not missing
        return None, "damaged"
    if text is None:
        return None, "missing"
    try:
        data = json.loads(text)
    except Exception:  # noqa: BLE001
        return None, "damaged"
    if not isinstance(data, (dict, list)):
        return None, "damaged"
    return data, "ok"


def write_json(store, name, data):
    """Atomic write through the store. Refuses to replace a damaged file."""
    _old, state = read_json(store, name)
    if state == "damaged":
        if store.guard:
            store.guard(name)
        raise DamagedFile(name)
    store.write_text(name, json.dumps(data, ensure_ascii=False, indent=1))


def _rows(raw, *keys):
    if isinstance(raw, list):
        return [r for r in raw if isinstance(r, dict)]
    if isinstance(raw, dict):
        for k in keys:
            if isinstance(raw.get(k), list):
                return [r for r in raw[k] if isinstance(r, dict)]
    return []


# --- config ----------------------------------------------------------------------
def default_config(codebook=None):
    """Empty project config. Rating headings start from the project codebook's
    rating tags when there are any; nothing else is pre-filled."""
    items = []
    if isinstance(codebook, dict):
        for r in codebook.get("rating_tags") or []:
            if isinstance(r, dict) and _txt(r.get("id")):
                items.append({"id": _txt(r.get("id")), "label_en": _txt(r.get("name_en")) or _txt(r.get("id")),
                              "label_mm": _txt(r.get("name_mm"))})
    return {"version": CONTRACT_VERSION, "groups": [], "departments": [], "rating_items": items,
            "rating_scale": {"min": 1, "max": 5}, "persona_count": {"min": 3, "max": 5}}


def _pair(v, lo, hi):
    a = b = None
    if isinstance(v, dict):
        a, b = _int_or_none(v.get("min")), _int_or_none(v.get("max"))
    elif isinstance(v, (list, tuple)) and len(v) == 2:
        a, b = _int_or_none(v[0]), _int_or_none(v[1])
    if a is None or b is None or a > b:
        a, b = lo, hi
    return {"min": a, "max": b}


def clean_config(raw, codebook=None):
    cfg = default_config(codebook)
    if not isinstance(raw, dict):
        return cfg
    groups, seen = [], set()
    for g in raw.get("groups") or []:
        gid = _txt(g.get("id") if isinstance(g, dict) else g)
        label = _txt(g.get("label")) if isinstance(g, dict) else ""
        if gid and gid not in seen:
            seen.add(gid)
            groups.append({"id": gid, "label": label or gid})
    depts = list(dict.fromkeys(_txt(d) for d in (raw.get("departments") or raw.get("department_list") or []) if _txt(d)))
    if "rating_items" in raw and isinstance(raw.get("rating_items"), list):
        items, seen = [], set()
        for r in raw["rating_items"]:
            if isinstance(r, dict):
                rid = _txt(r.get("id")) or _slug(r.get("label_en"), "")
                en, mm = _txt(r.get("label_en")) or rid, _txt(r.get("label_mm"))
            else:
                rid, en, mm = _slug(r, ""), _txt(r), ""
            if rid and rid not in seen:
                seen.add(rid)
                items.append({"id": rid, "label_en": en, "label_mm": mm})
        cfg["rating_items"] = items
    cfg["groups"], cfg["departments"] = groups, depts
    cfg["rating_scale"] = _pair(raw.get("rating_scale"), 1, 5)
    cfg["persona_count"] = _pair(raw.get("persona_count"), 3, 5)
    return cfg


def load_config(store, codebook=None):
    raw, state = read_json(store, CONFIG_FILE)
    return clean_config(raw, codebook), state


def save_config(store, cfg, codebook=None):
    clean = clean_config(cfg, codebook)
    write_json(store, CONFIG_FILE, clean)
    return clean


# --- respondents -------------------------------------------------------------------
RESPONDENT_FIELDS = ("participant_id", "fgd", "name", "department", "position",
                     "age", "service_years", "source_file", "note")


def clean_respondents(raw):
    out, seen = [], set()
    for r in _rows(raw, "respondents", "rows", "people"):
        pid = _txt(_get(r, "participant_id", "id"))
        if not pid or pid in seen or pid == UNMAPPED:
            continue
        seen.add(pid)
        out.append({"participant_id": pid, "fgd": _txt(_get(r, "fgd", "group")), "name": _txt(_get(r, "name")),
                    "department": _txt(_get(r, "department")), "position": _txt(_get(r, "position")),
                    "age": _int_or_none(_get(r, "age")), "service_years": _num_or_none(_get(r, "service_years")),
                    "source_file": _txt(_get(r, "source_file")), "note": _txt(_get(r, "note"))})
    return out


def load_respondents(store):
    raw, state = read_json(store, RESPONDENTS_FILE)
    return clean_respondents(raw), state


def save_respondents(store, rows):
    clean = clean_respondents(list(rows or []))
    write_json(store, RESPONDENTS_FILE, {"version": CONTRACT_VERSION, "respondents": clean})
    return clean


def public_respondents(rows):
    """Respondent rows WITHOUT the name — the only form that may leave B."""
    return [{k: v for k, v in r.items() if k != "name"} for r in rows or []]


def duplicate_ids(raw_rows):
    ids = [_txt(_get(r, "participant_id", "id")) for r in raw_rows or [] if isinstance(r, dict)]
    return sorted({i for i in ids if i and ids.count(i) > 1})


# --- speaker map (one row per chunk_file + speaker) ---------------------------------
def clean_speaker_map(raw):
    out, seen = [], set()
    for m in _rows(raw, "mappings", "maps", "rows", "speaker_map"):
        chunk, speaker = _txt(_get(m, "chunk_file", "piece", "file")), _txt(_get(m, "speaker"))
        if not chunk or not speaker or (chunk, speaker) in seen:
            continue
        seen.add((chunk, speaker))
        role = _txt(_get(m, "role")).lower()
        role = role if role in ROLES else "respondent"
        ev = _txt(_get(m, "evidence")).lower()
        ev = ev if ev in EVIDENCE_TYPES else ""
        conf = _txt(_get(m, "confidence")).lower()
        conf = conf if conf in CONFIDENCE_VALUES else "check"
        pid = _txt(_get(m, "participant_id"))
        pid = "" if pid == UNMAPPED else pid
        cand = _txt(_get(m, "candidate_id"))
        if role != "respondent":
            pid, cand = "", ""
        elif pid and (conf != "sure" or not ev):
            # not sure, or no evidence named -> the ID is only a candidate, never the mapping
            cand, pid, conf = cand or pid, "", "check"
        elif conf == "sure" and not pid:
            cand = ""
        out.append({"chunk_file": chunk, "speaker": speaker, "fgd": _txt(_get(m, "fgd", "group")), "role": role,
                    "department": _txt(_get(m, "department")) if role == "respondent" else "",
                    "participant_id": pid, "candidate_id": cand, "evidence": ev, "confidence": conf,
                    "timestamp": _txt(_get(m, "timestamp", "time")), "note": _txt(_get(m, "note"))})
    return out


def load_speaker_map(store):
    raw, state = read_json(store, SPEAKER_MAP_FILE)
    return clean_speaker_map(raw), state


def save_speaker_map(store, rows):
    clean = clean_speaker_map(list(rows or []))
    write_json(store, SPEAKER_MAP_FILE, {"version": CONTRACT_VERSION, "mappings": clean})
    return clean


def resolve_speaker(speaker_map, chunk_file, speaker):
    """The mapping row for one speaker in one piece, or None. Exact match only."""
    chunk, speaker = _txt(chunk_file), _txt(speaker)
    if not chunk or not speaker:
        return None
    for m in speaker_map or []:
        if m.get("chunk_file") == chunk and m.get("speaker") == speaker:
            return m
    return None


def speaker_needs_review(m):
    """Reason text when a mapping row is unsure, else ''."""
    if m.get("role") != "respondent":
        return ""
    if not m.get("department"):
        return "no department yet"
    if m.get("candidate_id"):
        return "participant not sure (candidate %s)" % m["candidate_id"]
    if m.get("confidence") == "check":
        return "mapping marked 'check'"
    return ""


# --- ratings (one per participant + rating item) --------------------------------------
def clean_ratings(raw, config=None):
    lo, hi = 1, 5
    if isinstance(config, dict):
        lo, hi = config["rating_scale"]["min"], config["rating_scale"]["max"]
    out, seen = [], set()
    for r in _rows(raw, "ratings", "rows"):
        pid, item = _txt(_get(r, "participant_id")), _txt(_get(r, "rating", "item"))
        if not pid or pid == UNMAPPED or not item or (pid, item) in seen:
            continue
        v = _get(r, "value")
        iv = _int_or_none(v)
        value = iv if (iv is not None and lo <= iv <= hi) else NOT_SPECIFIED
        seen.add((pid, item))
        out.append({"id": "%s|%s" % (pid, item), "participant_id": pid, "rating": item, "value": value,
                    "source_file": _txt(_get(r, "source_file", "chunk_file", "source")),
                    "timestamp": _txt(_get(r, "timestamp")), "note": _txt(_get(r, "note"))})
    return out


def load_ratings(store, config=None):
    raw, state = read_json(store, RATINGS_FILE)
    return clean_ratings(raw, config), state


def save_ratings(store, rows, config=None):
    clean = clean_ratings(list(rows or []), config)
    write_json(store, RATINGS_FILE, {"version": CONTRACT_VERSION, "ratings": clean})
    return clean


def rating_summary(ratings, config, respondents=None, by=None):
    """Python-only summary. {item_id: {label, n, not_specified, mean, median, min,
    max, scale, by: {key: {n, mean, median}}}}. by = None | 'department' | 'fgd'."""
    people = {r["participant_id"]: r for r in respondents or []}
    out = {}
    labels = {i["id"]: i["label_en"] for i in config.get("rating_items", [])}
    order = list(labels) + sorted({r["rating"] for r in ratings} - set(labels))
    for item in order:
        vals, ns, groups = [], 0, {}
        for r in ratings:
            if r["rating"] != item:
                continue
            if isinstance(r["value"], bool) or not isinstance(r["value"], int):
                ns += 1
                continue
            vals.append(r["value"])
            if by:
                key = _txt(people.get(r["participant_id"], {}).get(by)) or NOT_SPECIFIED
                groups.setdefault(key, []).append(r["value"])
        row = {"label": labels.get(item, item), "n": len(vals), "not_specified": ns,
               "mean": round(statistics.mean(vals), 2) if vals else None,
               "median": round(statistics.median(vals), 2) if vals else None,
               "min": min(vals) if vals else None, "max": max(vals) if vals else None,
               "scale": [config["rating_scale"]["min"], config["rating_scale"]["max"]], "by": {}}
        for key in sorted(groups):
            g = groups[key]
            row["by"][key] = {"n": len(g), "mean": round(statistics.mean(g), 2), "median": round(statistics.median(g), 2)}
        out[item] = row
    return out


# --- review list -------------------------------------------------------------------------
def clean_review(raw):
    out, seen = [], set()
    for n, it in enumerate(_rows(raw, "items", "rows")):
        chunk, ts = _txt(_get(it, "chunk_file", "piece")), _txt(_get(it, "timestamp"))
        speaker = _txt(_get(it, "speaker"))
        reason = _txt(_get(it, "reason", "issue"))
        note = _txt(_get(it, "note"))
        rid = _txt(_get(it, "id"))
        kind = _txt(_get(it, "kind")).lower()
        if not rid:      # a row written by another tool (e.g. rf_audit.save_review_list)
            rid = "a:" + hashlib.sha1(("%s|%s|%s|%s|%s" % (chunk, ts, speaker, reason, note)).encode("utf-8")).hexdigest()[:10]
            kind = kind or "audit"
        if rid in seen:
            continue
        seen.add(rid)
        status = _txt(_get(it, "status")).lower()
        row = {"id": rid, "kind": kind if kind in REVIEW_KINDS else "manual", "chunk_file": chunk,
               "timestamp": ts, "speaker": speaker, "reason": reason,
               "status": status if status in ("open", "done") else "open",
               "created_at": _txt(_get(it, "created_at")), "note": note}
        key = _txt(_get(it, "key"))
        if key:          # office14: the audit's own name for the issue (rf_audit "key"); absent on older rows
            row["key"] = key
        out.append(row)
    return out


def load_review_list(store):
    raw, state = read_json(store, REVIEW_FILE)
    return clean_review(raw), state


def save_review_list(store, items):
    clean = clean_review(list(items or []))
    write_json(store, REVIEW_FILE, {"version": CONTRACT_VERSION, "items": clean})
    return clean


def sync_review(items, kind, wanted, now=""):
    """Auto items of one kind: wanted = {id: {chunk_file, timestamp, speaker, reason}}.
    New ones are added as open, existing ones updated (status and note kept, a
    'done' item whose reason changed re-opens), ones no longer wanted are set
    done. Manual items and other kinds are untouched. Returns a new list."""
    out, have = [], set()
    for it in items or []:
        it = dict(it)
        if it["kind"] == kind:
            w = wanted.get(it["id"])
            if w is None:
                it["status"] = "done"
            else:
                if it["status"] == "done" and it["reason"] != _txt(w.get("reason")):
                    it["status"] = "open"
                for k in ("chunk_file", "timestamp", "speaker", "reason"):
                    it[k] = _txt(w.get(k))
            have.add(it["id"])
        out.append(it)
    for rid in wanted:
        if rid not in have:
            w = wanted[rid]
            out.append({"id": rid, "kind": kind, "chunk_file": _txt(w.get("chunk_file")),
                        "timestamp": _txt(w.get("timestamp")), "speaker": _txt(w.get("speaker")),
                        "reason": _txt(w.get("reason")), "status": "open", "created_at": now, "note": ""})
    return out


def speaker_review_wanted(speaker_map):
    wanted = {}
    for m in speaker_map:
        reason = speaker_needs_review(m)
        if reason:
            wanted["sm:%s:%s" % (m["chunk_file"], m["speaker"])] = {
                "chunk_file": m["chunk_file"], "timestamp": m["timestamp"], "speaker": m["speaker"], "reason": reason}
    return wanted


def quote_review_wanted(quotes):
    wanted = {}
    for q in quotes:
        reasons = []
        if q.get("unclear"):
            reasons.append("quote marked [unclear]")
        if q.get("chunk_file") and not q.get("timestamp"):
            reasons.append("no timestamp yet")
        if reasons:
            wanted["q:%s" % q["id"]] = {"chunk_file": q.get("chunk_file") or q.get("source", ""),
                                        "timestamp": q.get("timestamp", ""), "speaker": q.get("speaker", ""),
                                        "reason": "; ".join(reasons)}
    return wanted


def audit_item_b_id(item):
    """B's own review id for an audit item that names the same problem, from the helper's "key" field
    ("speaker:<chunk_file>:<speaker>:<kind>" -> "sm:<chunk_file>:<speaker>", "quote:<quote_id>:<kind>" -> "q:<quote_id>"); "" when none."""
    key = _txt(_get(item, "key"))
    if key.startswith("speaker:") and key.count(":") >= 3:
        return "sm:" + key[len("speaker:"):].rsplit(":", 1)[0]
    if key.startswith("quote:") and key.count(":") >= 2:
        return "q:" + key[len("quote:"):].rsplit(":", 1)[0]
    return ""


def audit_review_wanted(audit_items, skip_ids=None):
    """Review rows produced by rf_audit.run_audit()['review_list'] -> wanted dict.
    skip_ids: B's own open review ids — an audit item about the same speaker/quote is left out (no twin row)."""
    wanted = {}
    skip_ids = set(skip_ids or ())
    for it in audit_items or []:
        if skip_ids and audit_item_b_id(it) in skip_ids:
            continue
        chunk, ts, sp = _txt(_get(it, "chunk_file")), _txt(_get(it, "timestamp")), _txt(_get(it, "speaker"))
        reason = " — ".join(x for x in (_txt(_get(it, "issue")), _txt(_get(it, "note"))) if x)
        # office13: the helper's stable "key" names the item, so a change of wording does not make a second row
        rid = "a:" + hashlib.sha1((_txt(_get(it, "key")) or "%s|%s|%s|%s" % (chunk, ts, sp, reason)).encode("utf-8")).hexdigest()[:10]
        wanted[rid] = {"chunk_file": chunk, "timestamp": ts, "speaker": sp, "reason": reason}
    return wanted


# --- office14: one audit issue = one review row --------------------------------------------------
# Why rows doubled: the id of an audit row was made from its wording (office11/12), then from the helper's
# "key" (office13). Each change of wording or of id rule made a NEW row and set the old one "done", so the
# same issue stood in the list two or three times (Burmese wording, English wording, keyed).
# merge_audit_review() finds every existing audit row that names an issue of this run and keeps ONE:
#   1 same id · 2 same key · 3 the office12 id of the same wording ·
#   4 an older row without a key that has the same piece + speaker + time (for a roster issue: the same
#     Participant ID in its text) — only when exactly one issue of this run fits.
# The kept row is open when any of its copies is open, otherwise done (a human's "done" stays). Notes of all
# copies are kept (joined with " | "). Audit rows that match nothing are set done, as before, never removed.
# Manual rows and B's own speaker / quote rows are never changed, except that a note written on an audit copy
# of an issue B already lists is moved onto B's row before that copy is dropped.
def _audit_legacy_id(chunk, ts, sp, reason):
    return "a:" + hashlib.sha1(("%s|%s|%s|%s" % (chunk, ts, sp, reason)).encode("utf-8")).hexdigest()[:10]


def _fold(v):
    return _txt(v).casefold()


def _has_token(text, token):
    return bool(token) and re.search(r"(?<![0-9A-Za-z_])%s(?![0-9A-Za-z_])" % re.escape(token), _txt(text), re.I) is not None


def audit_review_targets(audit_items, b_open_ids=None):
    """rf_audit.run_audit()['review_list'] -> [{id, key, legacy_id, chunk_file, timestamp, speaker, reason, fold_into}].
    fold_into = B's own open review id when B already lists the same speaker / quote ("" otherwise)."""
    out, seen = [], set()
    b_open_ids = set(b_open_ids or ())
    for it in audit_items or []:
        chunk, ts, sp = _txt(_get(it, "chunk_file")), _txt(_get(it, "timestamp")), _txt(_get(it, "speaker"))
        reason = " — ".join(x for x in (_txt(_get(it, "issue")), _txt(_get(it, "note"))) if x)
        key = _txt(_get(it, "key"))
        legacy = _audit_legacy_id(chunk, ts, sp, reason)
        rid = ("a:" + hashlib.sha1(key.encode("utf-8")).hexdigest()[:10]) if key else legacy
        if rid in seen:
            continue
        seen.add(rid)
        b_id = audit_item_b_id(it)
        out.append({"id": rid, "key": key, "legacy_id": legacy, "chunk_file": chunk, "timestamp": ts, "speaker": sp,
                    "reason": reason, "fold_into": b_id if b_id in b_open_ids else ""})
    return out


def _audit_row_target(row, targets):
    """Index of the issue of this run that an existing audit row names, or None."""
    for i, t in enumerate(targets):
        if row["id"] == t["id"]:
            return i
    if row.get("key"):
        for i, t in enumerate(targets):
            if t["key"] and t["key"] == row["key"]:
                return i
        return None                   # a keyed row is matched by its key only
    for i, t in enumerate(targets):
        if row["id"] == t["legacy_id"]:
            return i
    sig = (_fold(row["chunk_file"]), _fold(row["speaker"]), _fold(row["timestamp"]))
    fits = []
    for i, t in enumerate(targets):
        if (_fold(t["chunk_file"]), _fold(t["speaker"]), _fold(t["timestamp"])) != sig:
            continue
        if t["key"].startswith("roster:"):
            if not _has_token(row["reason"], t["key"][len("roster:"):]):
                continue
        elif not (t["chunk_file"] or t["speaker"]):
            continue                  # nothing to tell the issue by
        fits.append(i)
    return fits[0] if len(fits) == 1 else None


def _join_notes(notes):
    out = []
    for n in notes:
        n = _txt(n)
        if n and n not in out and not any(n in o for o in out):
            out.append(n)
    return " | ".join(out)


def merge_audit_review(items, audit_items, now=""):
    """Review list after an audit run: one row per audit issue (see the note above). Returns a new list."""
    items = [dict(it) for it in items or []]
    b_open = {it["id"] for it in items if it["kind"] in ("speaker_map", "quote") and it["status"] == "open"}
    targets = audit_review_targets(audit_items, b_open)
    groups = {}                       # target index -> positions of its existing rows
    for pos, it in enumerate(items):
        if it["kind"] != "audit":
            continue
        ti = _audit_row_target(it, targets)
        if ti is None:
            it["status"] = "done"     # the audit no longer reports it
        else:
            groups.setdefault(ti, []).append(pos)
    drop, place, extra_note = set(), {}, {}
    for ti, t in enumerate(targets):
        rows = [items[p] for p in groups.get(ti, [])]
        if t["fold_into"]:            # B's own row is the one row for this issue
            notes = _join_notes(r["note"] for r in rows)
            if notes:
                extra_note[t["fold_into"]] = _join_notes([extra_note.get(t["fold_into"], ""), notes])
            drop.update(groups.get(ti, []))
            continue
        new = {"id": t["id"], "kind": "audit", "chunk_file": t["chunk_file"], "timestamp": t["timestamp"],
               "speaker": t["speaker"], "reason": t["reason"],
               "status": "open" if (not rows or any(r["status"] == "open" for r in rows)) else "done",
               "created_at": next((r["created_at"] for r in rows if r["created_at"]), now),
               "note": _join_notes(r["note"] for r in rows)}
        if t["key"]:
            new["key"] = t["key"]
        if rows:
            place[groups[ti][0]] = new
            drop.update(groups[ti][1:])
        else:
            place[("new", ti)] = new
    out = []
    for pos, it in enumerate(items):
        if pos in place:
            out.append(place[pos])
        elif pos not in drop:
            if it["id"] in extra_note:
                it["note"] = _join_notes([it["note"], extra_note[it["id"]]])
            out.append(it)
    out.extend(place[k] for k in sorted((k for k in place if isinstance(k, tuple)), key=lambda k: k[1]))
    return out


# --- coded quotes (the ONE quote file; optional fields only) --------------------------------
def clean_coded_quotes(data, max_codes=MAX_CODES):
    """Same rules as app.py _coded_quotes_clean, plus: the optional fields and
    any other plain-JSON unknown key are KEPT. Returns None when the data is
    not a coded-quotes file. Empty optional fields are left out, so an old row
    stays byte-for-byte an old row."""
    if not isinstance(data, dict) or not isinstance(data.get("quotes"), list):
        return None
    out, seen = [], set()
    for q in data["quotes"]:
        if not isinstance(q, dict):
            continue
        qid = str(q.get("id") or "").strip()
        codes = [str(c).strip() for c in (q.get("codes") or []) if str(c or "").strip()] \
            if isinstance(q.get("codes"), (list, tuple)) else []
        codes = list(dict.fromkeys(codes))[:max_codes]
        rating, note = str(q.get("rating") or "").strip(), str(q.get("note") or "").strip()
        extra = {}
        for k, v in q.items():
            if not isinstance(k, str) or k in QUOTE_CORE:
                continue
            if k in QUOTE_OPTIONAL_STR:
                v = _txt(v)
                if k == "participant_id" and v == UNMAPPED:
                    v = ""
                if v:
                    extra[k] = v
            elif k in QUOTE_OPTIONAL_BOOL:
                if v is True:
                    extra[k] = True
            elif v not in (None, "", [], {}) and _safe_extra(v):
                extra[k] = v
        if not qid or qid in seen or not (codes or rating or note or extra):
            continue
        seen.add(qid)
        row = {"id": qid, "quote": str(q.get("quote") or ""), "speaker": str(q.get("speaker") or ""),
               "source": str(q.get("source") or ""), "analysis_file": str(q.get("analysis_file") or ""),
               "finding": str(q.get("finding") or ""), "section": str(q.get("section") or ""),
               "codes": codes, "rating": rating, "note": note}
        row.update(extra)
        out.append(row)
    return {"version": 1, "quotes": out}


def load_coded_quotes(store):
    """(rows, state) — read-only helper for C/D and tests. app.py keeps its own
    loader/saver (Drive aware); both use the same cleaning rules."""
    raw, state = read_json(store, CODED_QUOTES_FILE)
    clean = clean_coded_quotes(raw) if state == "ok" else None
    if state == "ok" and clean is None:
        return [], "damaged"
    return (clean["quotes"] if clean else []), state


def code_dimensions(codebook):
    out = {}
    if isinstance(codebook, dict):
        for c in codebook.get("codes") or []:
            if isinstance(c, dict) and _txt(c.get("id")):
                out[_txt(c.get("id"))] = _txt(c.get("dimension"))
    return out


def dimension_ids(codebook):
    dims = []
    if isinstance(codebook, dict):
        for d in codebook.get("dimensions") or []:
            did = _txt(d.get("id")) if isinstance(d, dict) else _txt(d)
            if did:
                dims.append(did)
    return dims or list(DEFAULT_DIMENSIONS)


# --- transcript pieces (read only) ----------------------------------------------------------
_TS = r"\[(\d{1,3}:\d{2}(?::\d{2})?)\]"
# office27: the transcription also writes the label as **Speaker 1:** , **Speaker 1**: or [Speaker 1]: —
# all three are read as the same label (before this, such a turn was glued onto the turn above).
# office39: also **[mm:ss] Speaker 1:** — the whole label in bold with the time inside (seen in real FGD pieces).
_TURN_RE = re.compile(
    r"^\s*\**\s*(?:" + _TS + r"\s*)?[\*\[]*\s*(Speaker\s*\d+|Moderator|Respondent|Interviewer)\s*[\]\*]*\s*:\s*\**\s*(?:" + _TS + r"\s*)?(.*)$",
    re.IGNORECASE)


def _speaker_name(label):
    m = re.match(r"(?i)\s*speaker\s*(\d+)\s*$", label or "")
    return "Speaker %d" % int(m.group(1)) if m else _txt(label).capitalize()


def piece_turns(text, chunk_file=""):
    """One row per speaker turn: {chunk_file, turn, time, speaker, text}. Same
    line rules as rf_office.transcript_to_rows; the text is never changed."""
    rows, cur = [], None
    for raw in str(text or "").splitlines():
        s = raw.strip()
        if not s or s.startswith("===") or s.startswith("---"):
            continue
        m = _TURN_RE.match(s)
        if m:
            cur = {"chunk_file": chunk_file, "turn": len(rows) + 1, "time": m.group(1) or m.group(3) or "",
                   "speaker": _speaker_name(m.group(2)), "text": m.group(4).strip()}
            rows.append(cur)
        elif cur is None:
            cur = {"chunk_file": chunk_file, "turn": 1, "time": "", "speaker": "Unlabelled", "text": s}
            rows.append(cur)
        else:
            cur["text"] = (cur["text"] + " " + s).strip()
    return rows


def piece_speakers(turns):
    """[{speaker, turns, first_time, sample}] in order of first appearance."""
    out, idx = [], {}
    for t in turns:
        sp = t["speaker"]
        if sp not in idx:
            idx[sp] = {"speaker": sp, "turns": 0, "first_time": t["time"], "sample": _clip(t["text"], 140)}
            out.append(idx[sp])
        idx[sp]["turns"] += 1
        if not idx[sp]["first_time"] and t["time"]:
            idx[sp]["first_time"] = t["time"]
    return out


# office27: word-for-word matching that survives how Myanmar text is typed. Spaces are optional in Myanmar
# writing, and a copy of a quote can differ from the transcript only in spaces, zero-width marks or the
# order-equivalent Unicode form. Those are ignored; every letter must still be the same. Never a guess.
_ZW_RE = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")


@functools.lru_cache(maxsize=50000)
def _qnorm_str(s):
    return re.sub(r"\s+", "", _ZW_RE.sub("", unicodedata.normalize("NFC", " ".join(s.split()).strip())))


def _qnorm(v):
    # scale test (50 pieces / 4,300 turns / 300 quotes): the same turn text was normalised again for
    # every quote; the result is now remembered, so a full stamp no longer grows with quotes x turns.
    return _qnorm_str(str(v if v is not None else ""))


def _clip(text, n=140):
    """First n characters, never ending between a letter and its attached marks (Myanmar vowel signs,
    medials, asat) — a cut there shows a broken glyph."""
    s = _txt(text)
    if len(s) <= n:
        return s
    cut = n
    while cut > 0 and (unicodedata.category(s[cut]) in ("Mn", "Mc", "Me") or s[cut - 1] == "\u1039"):
        cut -= 1
    return s[:cut or n]


def find_quote_time(quote, speaker, turns):
    """Timestamp of the ONE turn that holds the quote word for word (same
    speaker when the quote names one). '' when there is no match, more than
    one match, or the turn has no time. Never a guess."""
    q = _txt(quote).strip("\"'“”‘’ ")
    if len(q) < 8:
        return ""
    sp = _txt(speaker)
    qn = _qnorm(q)
    hits = [t for t in turns if qn in _qnorm(t["text"]) and (not sp or _txt(t["speaker"]).lower() == sp.lower())]
    return hits[0]["time"] if len(hits) == 1 else ""


# --- which piece does a coded quote belong to? (office12) --------------------------------------
# The quote row written by the Quotes tab carries `source` (whatever the analysis
# wrote after the speaker — often just the word "Transcript") and `analysis_file`
# (the saved analysis it was read from). office11 only accepted `source` when it
# was exactly a piece's file name, so real quotes never got a piece.
_ANALYSIS_TAIL_RE = re.compile(r"_analysis\.txt$", re.IGNORECASE)
_VERSION_TAIL_RE = re.compile(r"_v\d+$", re.IGNORECASE)
_CHUNK_NO_RE = re.compile(r"\(\d+\)$")
TEXT_ONLY_MIN_CHARS = 20   # a piece found by text alone needs a quote at least this long


def _piece_key(name):
    k = _txt(name).strip("[]{}<>*_`\"'“”‘’.,;: ").lower()
    return k[:-4] if k.endswith(".txt") else k


def piece_candidates(quote, known):
    """Pieces the quote's OWN row points at (no text is read): (list, how).
    how 'transcript' = the row's transcript field names the piece;
    how 'analysis'   = the row's analysis file was made from that transcript
                       (<stem>_analysis.txt / <stem>_vN_analysis.txt / <stem>_full_analysis.txt -> <stem>.txt, <stem>(n).txt)."""
    known = sorted(known or [])
    src = _txt(quote.get("source"))
    if src and src in known:
        return [src], "transcript"
    by_key = {}
    for p in known:
        by_key.setdefault(_piece_key(p), []).append(p)
    k = _piece_key(src)
    if k and len(by_key.get(k, [])) == 1:
        return list(by_key[k]), "transcript"
    af = _txt(quote.get("analysis_file"))
    m = _ANALYSIS_TAIL_RE.search(af)
    if m:
        stem = af[:m.start()].lower()
        stems = {stem, _VERSION_TAIL_RE.sub("", stem)}
        stems |= {x[:-5] for x in list(stems) if x.endswith("_full")}
        stems.discard("")
        cands = [p for p in known if _piece_key(p) in stems or _CHUNK_NO_RE.sub("", _piece_key(p)) in stems]
        if cands:
            return cands, "analysis"
    return [], ""


def _quote_in_turns(quote, speaker, turns):
    q = _txt(quote).strip("\"'“”‘’ ")
    sp = _txt(speaker).lower()
    qn = _qnorm(q)
    return bool(qn) and any(qn in _qnorm(t["text"]) and (not sp or _txt(t["speaker"]).lower() == sp) for t in turns or [])


def resolve_piece(quote, known, turns_of=None):
    """(chunk_file, how) for one quote row. Never a guess:
      'typed'      the row already has chunk_file (kept as it is);
      'transcript' the row's transcript field is a known piece (file name, with or without .txt);
      'analysis'   the row's analysis file was made from ONE known piece, or from a group of
                   pieces and the quote is found word for word in exactly one of them;
      'text'       nothing on the row names a piece, but the quote (20+ characters, same speaker)
                   is found word for word in exactly ONE known piece;
      ''           unknown -> ('', '') and the row stays an old-style row."""
    typed = _txt(quote.get("chunk_file"))
    if typed:
        return typed, "typed"
    cands, how = piece_candidates(quote, known)
    if len(cands) == 1:
        return cands[0], how
    if not turns_of:
        return "", ""
    q = _txt(quote.get("quote")).strip("\"'“”‘’ ")
    if len(q) < (8 if cands else TEXT_ONLY_MIN_CHARS):
        return "", ""
    hits = [p for p in (cands or sorted(known or [])) if _quote_in_turns(q, quote.get("speaker"), turns_of(p))]
    if len(hits) == 1:
        return hits[0], ("analysis" if cands else "text")
    return "", ""


def _cached_turns(turns_of):
    """turns_of with a per-call cache; an unreadable piece just gives no turns."""
    if not turns_of:
        return None
    cache = {}

    def _get_turns(piece):
        if piece not in cache:
            try:
                cache[piece] = turns_of(piece) or []
            except Exception:  # noqa: BLE001
                cache[piece] = []
        return cache[piece]
    return _get_turns


# --- stamping the mapping onto quote rows -----------------------------------------------------
DERIVED_QUOTE_FIELDS = ("department", "participant_id", "evidence", "confidence", "dimension")


def stamp_quotes(quotes, speaker_map, codebook=None, pieces=None, turns_of=None):
    """New list of quote rows with the optional fields filled from the speaker
    map. chunk_file: kept when set, else worked out by resolve_piece() (the
    row's transcript name, its analysis file, or a word-for-word match in one
    piece — never a guess). department / participant_id / evidence /
    confidence / dimension are ALWAYS recomputed (they are derived, never
    typed): participant_id only from a 'sure' respondent row. timestamp: kept
    when set, else looked up word for word in the piece (exactly one turn). A
    row with no known piece gets no optional field and stays an old-style row.
    Returns (rows, n_changed)."""
    known = set(pieces or []) | {m["chunk_file"] for m in speaker_map or []}
    dims = code_dimensions(codebook)
    turns = _cached_turns(turns_of)
    out, changed = [], 0
    for q in quotes or []:
        row = dict(q)
        chunk, _how = resolve_piece(row, known, turns)
        for k in DERIVED_QUOTE_FIELDS:
            row.pop(k, None)
        if chunk:
            row["chunk_file"] = chunk
            m = resolve_speaker(speaker_map, chunk, row.get("speaker"))
            if m and m["role"] == "respondent":
                for k in ("department", "evidence", "confidence"):
                    if m.get(k):
                        row[k] = m[k]
                if m["participant_id"] and m["confidence"] == "sure":
                    row["participant_id"] = m["participant_id"]
            dim = next((dims[c] for c in row.get("codes") or [] if dims.get(c)), "")
            if dim:
                row["dimension"] = dim
            if not _txt(row.get("timestamp")) and turns:
                ts = find_quote_time(row.get("quote"), row.get("speaker"), turns(chunk))
                if ts:
                    row["timestamp"] = ts
        else:
            row.pop("chunk_file", None)
        if row != q:
            changed += 1
        out.append(row)
    return out, changed


VIEW_ONLY_QUOTE_FIELDS = ("chunk_resolved", "chunk_how", "time_found", "role", "fgd", "dimensions")


def enrich_quotes(quotes, speaker_map, respondents=None, codebook=None, pieces=None, turns_of=None):
    """Read-only view for the matrix / C / D: each row plus chunk_resolved,
    chunk_how ('typed' | 'transcript' | 'analysis' | 'text' | ''), time_found
    (the turn time a save would fill in when the row has no timestamp, else ''),
    role, department, participant_id ('' = Unmapped), fgd, dimensions[].
    Mapping is taken live from the speaker map (never from a stale stamp).
    pieces / turns_of are optional: with them a quote that has no chunk_file
    yet is shown with the piece a save would give it (same rule as stamp_quotes)."""
    people = {r["participant_id"]: r for r in respondents or []}
    known = {m["chunk_file"] for m in speaker_map or []} | set(pieces or [])
    dims = code_dimensions(codebook)
    turns = _cached_turns(turns_of)
    out = []
    for q in quotes or []:
        row = dict(q)
        chunk, how = resolve_piece(q, known, turns)
        m = resolve_speaker(speaker_map, chunk, q.get("speaker")) if chunk else None
        ok = bool(m and m["role"] == "respondent")
        pid = m["participant_id"] if ok and m["confidence"] == "sure" else ""
        row["chunk_resolved"] = chunk
        row["chunk_how"] = how
        row["time_found"] = (find_quote_time(q.get("quote"), q.get("speaker"), turns(chunk))
                             if chunk and turns and not _txt(q.get("timestamp")) else "")
        row["role"] = m["role"] if m else ""
        row["department"] = m["department"] if ok else ""
        row["participant_id"] = pid
        row["fgd"] = (people.get(pid, {}).get("fgd") if pid else "") or (m["fgd"] if ok else "") or ""
        row["dimensions"] = list(dict.fromkeys(dims[c] for c in q.get("codes") or [] if dims.get(c)))
        out.append(row)
    return out


def quote_needs(q):
    """What a coded quote (an enrich_quotes row) still lacks before the audit: '', 'piece', 'time' or 'piece+time'."""
    piece = bool(q.get("chunk_resolved") or _txt(q.get("chunk_file")))
    when = bool(_txt(q.get("timestamp")) or q.get("time_found"))
    return "" if piece and when else ("time" if piece else ("piece" if when else "piece+time"))


def mapping_base(respondents, speaker_map, quotes_enriched=None, review=None):
    """Honest base, counted in Python."""
    roster = {r["participant_id"] for r in respondents or []}
    resp = [m for m in speaker_map or [] if m["role"] == "respondent"]
    person = {m["participant_id"] for m in resp if m["participant_id"] and m["confidence"] == "sure"}
    q = [x for x in quotes_enriched or [] if x.get("role") != "moderator"]
    return {"n_respondents": len(roster), "n_people_mapped": len(person & roster),
            "n_speaker_rows": len(resp), "n_speaker_dept": sum(1 for m in resp if m["department"]),
            "n_speaker_person": sum(1 for m in resp if m["participant_id"] and m["confidence"] == "sure"),
            "n_speaker_check": sum(1 for m in resp if speaker_needs_review(m)),
            "n_pieces_mapped": len({m["chunk_file"] for m in speaker_map or []}),
            "n_quotes": len(q), "n_quotes_dept": sum(1 for x in q if x.get("department")),
            "n_quotes_person": sum(1 for x in q if x.get("participant_id")),
            "n_review_open": sum(1 for it in review or [] if it["status"] == "open")}


def base_text(base):
    return "mapped %d / total %d people (Unmapped %d)" % (
        base["n_people_mapped"], base["n_respondents"], base["n_respondents"] - base["n_people_mapped"])


def matrix_counts(quotes_enriched, codebook=None, by="department", unit="quotes"):
    """Framework matrix, Python only. by: 'department' | 'participant_id' | 'fgd'.
    unit 'quotes' = distinct coded quotes; 'people' = distinct sure-mapped
    participant_id. A quote counts once in every dimension one of its codes
    belongs to. Rows without the key go to 'Unmapped'. Moderator quotes are
    left out. Returns {by, unit, rows, cols, cells{row{col:n}}, row_totals, col_totals, total}."""
    cols = dimension_ids(codebook)
    cells, row_all, col_all, everything = {}, {}, {c: set() for c in cols}, set()
    for q in quotes_enriched or []:
        if q.get("role") == "moderator" or not q.get("dimensions"):
            continue
        token = q.get("id") if unit == "quotes" else q.get("participant_id")
        if not token:
            continue
        key = _txt(q.get(by)) or UNMAPPED
        for d in q["dimensions"]:
            if d in col_all:
                cells.setdefault(key, {}).setdefault(d, set()).add(token)
                row_all.setdefault(key, set()).add(token)
                col_all[d].add(token)
                everything.add(token)
    rows = sorted(k for k in cells if k != UNMAPPED) + ([UNMAPPED] if UNMAPPED in cells else [])
    return {"by": by, "unit": unit, "rows": rows, "cols": cols,
            "cells": {r: {c: len(cells[r].get(c, ())) for c in cols} for r in rows},
            "row_totals": {r: len(row_all[r]) for r in rows},
            "col_totals": {c: len(col_all[c]) for c in cols}, "total": len(everything)}


# --- one read for Parts C and D --------------------------------------------------------------
def read_bundle(store, coded_quotes=None, codebook=None, include_names=False, pieces=None, turns_of=None):
    """Everything B saved, cleaned, in one dict. Read-only. coded_quotes: the
    'quotes' list when the caller already loaded it (app.py), else read here.
    pieces / turns_of (optional, office12): see enrich_quotes()."""
    cfg, s_cfg = load_config(store, codebook)
    resp, s_resp = load_respondents(store)
    sm, s_sm = load_speaker_map(store)
    ratings, s_rat = load_ratings(store, cfg)
    review, s_rev = load_review_list(store)
    if coded_quotes is None:
        coded_quotes, s_q = load_coded_quotes(store)
    else:
        s_q = "ok"
    people = {r["participant_id"]: r for r in resp}
    quotes = enrich_quotes(coded_quotes, sm, resp, codebook, pieces, turns_of)
    rat = [dict(r, department=people.get(r["participant_id"], {}).get("department", ""),
                fgd=people.get(r["participant_id"], {}).get("fgd", "")) for r in ratings]
    return {"contract": CONTRACT_VERSION,
            "state": {CONFIG_FILE: s_cfg, RESPONDENTS_FILE: s_resp, SPEAKER_MAP_FILE: s_sm,
                      RATINGS_FILE: s_rat, REVIEW_FILE: s_rev, CODED_QUOTES_FILE: s_q},
            "config": cfg, "respondents": resp if include_names else public_respondents(resp),
            "speaker_map": sm, "ratings": rat, "review": review, "quotes": quotes,
            "base": mapping_base(resp, sm, quotes, review)}


def audit_config(config, respondents):
    """The config dict in the shape rf_audit.run_audit(config=...) expects."""
    return {"total_people": len(respondents or []), "groups": len(config.get("groups", [])),
            "department_list": list(config.get("departments", [])),
            "rating_items": [i["id"] for i in config.get("rating_items", [])],
            "rating_scale": (config["rating_scale"]["min"], config["rating_scale"]["max"]),
            "persona_count": (config["persona_count"]["min"], config["persona_count"]["max"])}


def audit_data(bundle, quotes_stamped=None):
    """The data dict in the shape rf_audit.run_audit(data=...) expects. No names."""
    quotes = quotes_stamped if quotes_stamped is not None else [
        {k: v for k, v in q.items() if k not in VIEW_ONLY_QUOTE_FIELDS}
        for q in bundle["quotes"]]
    return {"respondents": {"respondents": public_respondents(bundle["respondents"])},
            "speaker_map": {"mappings": [dict(m, participant_id=m["participant_id"] or UNMAPPED)
                                         for m in bundle["speaker_map"] if m["role"] == "respondent"]},
            "coded_quotes": {"quotes": quotes},
            "ratings": {"ratings": [{k: r[k] for k in ("participant_id", "rating", "value", "source_file")}
                                    for r in bundle["ratings"]]}}


# =============================================================================
# Glue for Parts C and D (the helper's files are passed in, never edited)
# =============================================================================
def audit_inputs(store, quotes, codebook, rfc, pieces=None, turns_of=None):
    """Run the helper's Python audit on B's data. Pure (no Streamlit, no AI,
    writes nothing). Returns {audit, personas, profiles, quotes, config, bundle, damaged}."""
    stamped, _n = stamp_quotes(quotes, load_speaker_map(store)[0], codebook, pieces, turns_of)
    bundle = read_bundle(store, stamped, codebook)
    damaged = sorted(k for k, v in bundle["state"].items() if v == "damaged")
    cfg = audit_config(bundle["config"], bundle["respondents"])
    data = audit_data(bundle, stamped)
    resp = rfc.normalize_respondents(data["respondents"])
    sm = rfc.normalize_speaker_map(data["speaker_map"])
    qn = rfc.normalize_coded_quotes(data["coded_quotes"], codebook)
    full_cfg = dict(rfc.default_config())
    full_cfg.update(cfg)
    profiles = rfc.person_profiles(resp, sm, qn, codebook)
    personas = rfc.group_personas(profiles, full_cfg, codebook)
    audit = rfc.run_audit(data=data, config=cfg, personas=personas, codebook=codebook)
    for q in qn:      # D reads participant_id from the row: give it the audited mapping
        pid, _how = rfc.resolve_participant(q, sm)
        q["participant_id"] = "" if pid == rfc.UNMAPPED else pid
    return {"audit": audit, "personas": personas, "profiles": profiles, "quotes": qn,
            "config": full_cfg, "bundle": bundle, "damaged": damaged}


# =============================================================================
# Streamlit screens (EN + Myanmar through L(en, mm); Myanmar wording is DRAFT)
# =============================================================================
_CSS = """<style>
.rfp-note{font-size:12.5px;color:#444;margin:2px 0 8px 0}
.rfp-base{font-size:13px;font-weight:600;color:#185c37;background:#eef6f0;border:1px solid #cfe3d6;
  border-radius:4px;padding:6px 10px;margin:6px 0 10px 0;display:inline-block}
.rfp-warn{font-size:13px;color:#7a4b00;background:#fff6e0;border:1px solid #f0d9a0;border-radius:4px;
  padding:6px 10px;margin:6px 0 10px 0}
table.rfp-grid{border-collapse:collapse;font-size:13px;background:#fff;color:#222;margin:4px 0 12px 0}
table.rfp-grid th{background:#f3f3f3;border:1px solid #d0d0d0;padding:5px 10px;font-weight:600;text-align:left}
table.rfp-grid td{border:1px solid #d9d9d9;padding:5px 10px;text-align:right;min-width:64px}
table.rfp-grid td.k{text-align:left;font-weight:600;background:#fafafa}
table.rfp-grid td.z{color:#b0b0b0}
table.rfp-grid tr.t td{background:#f3f3f3;font-weight:600}
/* office13 */
.rfp-note,.rfp-base,.rfp-warn,.rfp-line{white-space:normal!important;overflow:visible!important;text-overflow:clip!important;
  overflow-wrap:anywhere;word-break:break-word;max-width:100%;box-sizing:border-box}
.rfp-line{font-size:13.5px;color:#222;margin:2px 0 6px 0;line-height:1.5}
.rfp-line.x{color:#8a1c1c}
.rfp-stale{font-size:13px;font-weight:600;color:#7a4b00;background:#fff6e0;border:1px solid #e6c36a;border-left:4px solid #d4a017;
  border-radius:4px;padding:7px 10px;margin:6px 0 10px 0;white-space:normal;overflow-wrap:anywhere}
table.rfp-grid.rfp-full{width:100%;table-layout:fixed}
table.rfp-grid.rfp-full td,table.rfp-grid.rfp-full th{text-align:left;white-space:normal;overflow-wrap:anywhere;word-break:break-word;vertical-align:top;min-width:0}
.rfp-end{height:1rem}
.rfp-rev{font-size:13px;color:#33475b;background:#f1f5f9;border:1px solid #d5dde6;border-left:4px solid #6b7f95;border-radius:4px;
  padding:6px 10px;margin:2px 0 10px 0;white-space:normal;overflow-wrap:anywhere}
</style>"""


def _esc(s):
    return (str(s if s is not None else "").replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _st():
    import streamlit as st
    return st


def _head(st, L, title, sub):
    st.markdown(_CSS, unsafe_allow_html=True)
    st.subheader(title)
    st.markdown('<div class="rfp-note">%s</div>' % _esc(sub), unsafe_allow_html=True)


def _bad(st, L, name, state):
    if state == "damaged":
        st.warning(L("The saved file %s could not be read. It is left as it is and will not be overwritten — saving is off here." % name,
                     "သိမ်းထားတဲ့ဖိုင် %s ကို ဖတ်မရဘူး။ ဒီအတိုင်းထားမယ်၊ အပေါ်ကနေ ထပ်မရေးဘူး — ဒီနေရာမှာ သိမ်းလို့မရဘူး။" % name))
        return True
    return False


def _cell(v):
    return v.strip() if isinstance(v, str) else ("" if v is None or v != v else v)


def _flash_show(st, key):
    msg = st.session_state.pop(key, None)
    if msg:
        (st.warning if msg[0] == "w" else st.success)(msg[1])


def _page_end(st):
    """office13 drew a spacer here. office15: nothing is drawn — the page keeps its own room above the fixed
    bottom bars (rf_office), and the extra element only added an empty band under the last line."""
    return None


def _grid_h(n_rows, cap=520, extra=0):
    """Height of a data grid that shows n_rows without an empty filler row."""
    return min(cap, 40 + 35 * max(1, n_rows) + extra)


def _piece_w(names, lo=120, hi=236):
    """office36: pixel width of a Piece / file-name column — as wide as the longest name needs, within limits."""
    try:
        n = max([len(str(x)) for x in (names or []) if x] or [0])
    except Exception:  # noqa: BLE001
        n = 0
    return int(max(lo, min(hi, 22 + round(6.4 * n))))


_GRID_W = 912   # px a grid has inside the work frame at a ~1280px page (Boss's Chrome at 150%); office39: 930 less 18px for the grid's own scrollbar, which sat on the last heading


def _tall_rows(n_rows, cap=520, row_h=66):   # Streamlit wraps cell text only above 64px
    """office39: keyword arguments for a grid whose rows are two text lines high, so a long cell wraps instead of being cut."""
    return {"row_height": row_h, "height": int(min(cap, 40 + row_h * max(1, n_rows) + 3))}


def _editor(df, tall=None, **kw):
    """office39: st.data_editor with two-line rows when the Streamlit version has row_height; otherwise exactly as before."""
    import streamlit as st
    if tall:
        try:
            return st.data_editor(df, **dict(kw, **tall))
        except TypeError:
            pass
    return st.data_editor(df, **kw)


def _rest_w(fixed, lo=160, total=None):
    """office36: pixel width for the one long-text column of a grid = what the fixed short columns leave."""
    return int(max(lo, (total or _GRID_W) - int(fixed)))


def _head_w(label, lo=70, hi=190):
    """office36: pixel width a column needs to show its heading (editable columns carry an icon)."""
    return int(max(lo, min(hi, 44 + round(6.6 * len(str(label or ""))))))


TAG_QUOTE_CHARS = 56   # office41: what the Tags grid's Quote cell (about 180px wide, 76px row) shows without running into the next row
TAG_PERSON_W = 92      # office41: wide enough for the word 'Unmapped' on one line (68px broke it mid-word)


def _lines(text):
    return [ln.strip() for ln in str(text or "").splitlines() if ln.strip()]


def render_setup(store, L, codebook=None):
    """(a) Setup: project config + respondents grid."""
    st = _st()
    import pandas as pd
    _head(st, L, L("Setup — this project's people and headings", "Setup — ဒီ project ရဲ့ လူစာရင်းနဲ့ ခေါင်းစဉ်များ"),
          L("Nothing here is fixed by the app: groups, departments, rating headings, scale and the persona range are this project's own. "
            "The number of people is simply the number of rows in the list below.",
            "ဒီမှာ app က ပုံသေထားတာ ဘာမှမရှိဘူး — အဖွဲ့၊ ဌာန၊ rating ခေါင်းစဉ်၊ scale၊ persona အရေအတွက် အားလုံး ဒီ project အတွက်ပဲ။ လူအရေအတွက်က အောက်က စာရင်းထဲက အတန်းအရေအတွက်ပဲ။"))
    cfg, s_cfg = load_config(store, codebook)
    resp, s_resp = load_respondents(store)
    bad_cfg, bad_resp = _bad(st, L, CONFIG_FILE, s_cfg), _bad(st, L, RESPONDENTS_FILE, s_resp)

    st.markdown("**%s**" % L("1 · Project settings", "၁ · Project သတ်မှတ်ချက်"))
    st.caption(L("In the three boxes, type ONE item per line (press Enter for a new line), then press Save settings.",
                 "အကွက် ၃ ခုမှာ တစ်ကြောင်းကို တစ်ခုစီ ရိုက်ပါ (နောက်တစ်ကြောင်းအတွက် Enter)၊ ပြီးရင် သတ်မှတ်ချက် သိမ်းမယ် ကို နှိပ်ပါ။"))
    with st.form("rfp_cfg_form", border=False, enter_to_submit=False):
        c1, c2, c3 = st.columns(3)
        g_txt = c1.text_area(L("Groups — one per line:  id | label", "အဖွဲ့များ — တစ်ကြောင်းတစ်ခု:  id | နာမည်"),
                             "\n".join("%s | %s" % (g["id"], g["label"]) for g in cfg["groups"]), height=150, key="rfp_cfg_groups",
                             placeholder="G1 | Group one\nG2 | Group two",
                             help=L("One group per line: a short id, a bar ( | ), then the name. Press Enter to start the next line.",
                                    "တစ်ကြောင်းမှာ အဖွဲ့တစ်ခု: id တို၊ | ၊ ပြီးရင် နာမည်။ နောက်တစ်ကြောင်းအတွက် Enter နှိပ်ပါ။"))
        d_txt = c2.text_area(L("Departments — one per line", "ဌာနများ — တစ်ကြောင်းတစ်ခု"),
                             "\n".join(cfg["departments"]), height=150, key="rfp_cfg_depts",
                             placeholder="Department one\nDepartment two",
                             help=L("Type one department per line and press Enter for the next one. No commas. These become the choices in the Department columns.",
                                    "တစ်ကြောင်းမှာ ဌာနတစ်ခုပဲ ရိုက်ပြီး နောက်တစ်ခုအတွက် Enter နှိပ်ပါ။ ကော်မာ မသုံးပါနဲ့။ ဒါတွေက ဌာနအကွက်တွေမှာ ရွေးစရာ ဖြစ်လာမယ်။"))
        r_txt = c3.text_area(L("Rating headings — one per line:  id | English | Myanmar", "Rating ခေါင်းစဉ်များ — တစ်ကြောင်းတစ်ခု:  id | English | မြန်မာ"),
                             "\n".join(" | ".join(x for x in (i["id"], i["label_en"], i["label_mm"]) if x) for i in cfg["rating_items"]),
                             height=150, key="rfp_cfg_ratings",
                             help=L("One rating heading per line: id | English | Myanmar. A line with only a name gets its id made for it.",
                                    "တစ်ကြောင်းမှာ rating ခေါင်းစဉ်တစ်ခု: id | English | မြန်မာ။ နာမည်ပဲ ရိုက်ရင် id ကို အလိုအလျောက် လုပ်ပေးမယ်။"))
        n1, n2, n3, n4 = st.columns(4)
        s_lo = n1.number_input(L("Rating scale — lowest", "Rating scale — အနိမ့်ဆုံး"), value=cfg["rating_scale"]["min"], step=1, key="rfp_cfg_slo")
        s_hi = n2.number_input(L("Rating scale — highest", "Rating scale — အမြင့်ဆုံး"), value=cfg["rating_scale"]["max"], step=1, key="rfp_cfg_shi")
        p_lo = n3.number_input(L("Personas — at least", "Persona — အနည်းဆုံး"), value=cfg["persona_count"]["min"], step=1, min_value=1, key="rfp_cfg_plo")
        p_hi = n4.number_input(L("Personas — at most", "Persona — အများဆုံး"), value=cfg["persona_count"]["max"], step=1, min_value=1, key="rfp_cfg_phi")
        go_cfg_save = st.form_submit_button(L("Save settings", "သတ်မှတ်ချက် သိမ်းမယ်"), type="primary", disabled=bad_cfg)
    if go_cfg_save:
        if s_lo > s_hi or p_lo > p_hi:
            st.error(L("The lowest number must not be above the highest.", "အနိမ့်ဆုံးက အမြင့်ဆုံးထက် မကြီးရဘူး။"))
        else:
            groups = []
            for ln in _lines(g_txt):
                parts = [p.strip() for p in ln.split("|")]
                groups.append({"id": parts[0], "label": parts[1] if len(parts) > 1 else ""})
            items = []
            for ln in _lines(r_txt):
                parts = [p.strip() for p in ln.split("|")]
                if len(parts) == 1:
                    items.append({"id": _slug(parts[0]), "label_en": parts[0], "label_mm": ""})
                else:
                    items.append({"id": parts[0], "label_en": parts[1], "label_mm": parts[2] if len(parts) > 2 else ""})
            save_config(store, {"groups": groups, "departments": _lines(d_txt), "rating_items": items,
                                "rating_scale": {"min": int(s_lo), "max": int(s_hi)},
                                "persona_count": {"min": int(p_lo), "max": int(p_hi)}}, codebook)
            st.session_state["rfp_setup_flash"] = ("s", L("Settings saved.", "သတ်မှတ်ချက် သိမ်းပြီးပြီ။"))
            st.rerun()
    _flash_show(st, "rfp_setup_flash")

    st.markdown("**%s**" % L("2 · People in this project", "၂ · ဒီ project ထဲက လူစာရင်း"))
    st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
        "The Name column stays in this list only. It is never shown in the matrix, the audit, a report or any export — those use the Participant ID.",
        "နာမည်အကွက်က ဒီစာရင်းထဲမှာပဲ ရှိတယ်။ Matrix၊ audit၊ report၊ export ဘယ်မှာမှ မပြဘူး — အဲဒီမှာ Participant ID ပဲ သုံးတယ်။")), unsafe_allow_html=True)
    cols = ["Participant ID", "Group", "Name (internal)", "Department", "Position", "Age", "Years of service", "Source file", "Note"]
    recs = [{"Participant ID": r["participant_id"], "Group": r["fgd"] or None, "Name (internal)": r["name"],
             "Department": r["department"] or None, "Position": r["position"], "Age": r["age"],
             "Years of service": r["service_years"], "Source file": r["source_file"], "Note": r["note"]} for r in resp]
    df = pd.DataFrame(recs, columns=cols)
    for c in ("Age", "Years of service"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in ("Participant ID", "Group", "Name (internal)", "Department", "Position", "Source file", "Note"):
        df[c] = df[c].astype("object")
    g_ids = [g["id"] for g in cfg["groups"]]
    g_opts = list(dict.fromkeys(g_ids + [r["fgd"] for r in resp if r["fgd"]]))
    d_opts = list(dict.fromkeys(cfg["departments"] + [r["department"] for r in resp if r["department"]]))
    cc = {"Participant ID": st.column_config.TextColumn(L("ID", "ID"), required=True, width=72,
                                                        help=L("Participant ID — a short code such as P01. Reports use this, never the name.", "Participant ID — P01 လို ကုဒ်တို။ Report တွေမှာ နာမည်မဟုတ်ဘဲ ဒါကိုပဲ သုံးတယ်။")),
          "Name (internal)": st.column_config.TextColumn(L("Name (internal)", "နာမည် (အတွင်းသုံး)"), width=110),
          "Position": st.column_config.TextColumn(L("Position", "ရာထူး"), width=122),
          "Age": st.column_config.NumberColumn(L("Age", "အသက်"), min_value=0, max_value=120, step=1, width=52),
          "Years of service": st.column_config.NumberColumn(L("Years", "လုပ်သက်"), min_value=0.0, step=0.5, width=58,
                                                            help=L("Years of service", "လုပ်သက် (နှစ်)")),
          "Source file": st.column_config.TextColumn(L("Source file", "မူရင်းဖိုင်"), width=_rest_w(34 + 72 + 110 + 122 + 52 + 58 + 112 + 64 + 112, 105)),
          "Note": st.column_config.TextColumn(L("Note", "မှတ်စု"), width=112)}
    cc["Group"] = (st.column_config.SelectboxColumn(L("Group", "အဖွဲ့"), options=g_opts, width=64) if g_opts
                   else st.column_config.TextColumn(L("Group", "အဖွဲ့"), width=64))
    cc["Department"] = (st.column_config.SelectboxColumn(L("Department", "ဌာန"), options=d_opts, width=104) if d_opts
                        else st.column_config.TextColumn(L("Department", "ဌာန"), width=104))
    with st.form("rfp_resp_form", border=False, enter_to_submit=False):
        ed = st.data_editor(df, key="rfp_resp_editor", use_container_width=True, hide_index=True, num_rows="dynamic",
                            height=_grid_h(max(3, len(recs)), extra=37), column_config=cc)
        st.caption(L("%d people saved in this project's list." % len(resp), "ဒီ project စာရင်းထဲ လူ %d ယောက် သိမ်းပြီး။" % len(resp)))
        go_resp_save = st.form_submit_button(L("Save people", "လူစာရင်း သိမ်းမယ်"), type="primary", disabled=bad_resp)
    if go_resp_save:
        rows = []
        for _i, e in ed.iterrows():
            rows.append({"participant_id": _cell(e.get("Participant ID")), "fgd": _cell(e.get("Group")),
                         "name": _cell(e.get("Name (internal)")), "department": _cell(e.get("Department")),
                         "position": _cell(e.get("Position")), "age": _cell(e.get("Age")),
                         "service_years": _cell(e.get("Years of service")), "source_file": _cell(e.get("Source file")),
                         "note": _cell(e.get("Note"))})
        rows = [r for r in rows if any(_txt(v) for v in r.values())]
        dup = duplicate_ids(rows)
        no_id = sum(1 for r in rows if not _txt(r["participant_id"]))
        if dup or no_id:
            st.error(L("Not saved: %d row(s) have no Participant ID; repeated IDs: %s." % (no_id, ", ".join(dup) or "none"),
                       "မသိမ်းဘူး: Participant ID မပါတဲ့ အတန်း %d ခု; ထပ်နေတဲ့ ID: %s။" % (no_id, ", ".join(dup) or "မရှိ")))
        else:
            saved = save_respondents(store, rows)
            st.session_state["rfp_resp_flash"] = ("s", L("People saved — %d in the list." % len(saved), "လူစာရင်း သိမ်းပြီးပြီ — %d ယောက်။" % len(saved)))
            st.rerun()
    _flash_show(st, "rfp_resp_flash")
    _page_end(st)


def render_speakers(store, L, pieces, read_piece, quotes=None, save_quotes=None, codebook=None):
    """(b) Speaker mapping, one transcript piece at a time."""
    st = _st()
    import pandas as pd
    _head(st, L, L("Speakers — who is who in each transcript piece", "Speaker များ — အပိုင်းတစ်ခုချင်းစီမှာ ဘယ်သူက ဘယ်သူလဲ"),
          L("Speaker numbers start again in every piece, so each piece is mapped on its own. Department is the least you fill in. "
            "Pick a Participant ID only when you are sure and can name the evidence; anything else stays Unmapped and goes to the review list. No AI is used here.",
            "Speaker နံပါတ်တွေက အပိုင်းတိုင်းမှာ အသစ်ပြန်စတယ်၊ ဒါကြောင့် အပိုင်းတစ်ခုချင်း သီးသန့် တွဲရတယ်။ အနည်းဆုံး ဌာန ဖြည့်ပါ။ "
            "သေချာပြီး သက်သေပြနိုင်မှ Participant ID ရွေးပါ; မသေချာရင် Unmapped အဖြစ်ထားပြီး ပြန်စစ်ရန်စာရင်းထဲ ရောက်မယ်။ ဒီမှာ AI မသုံးဘူး။"))
    cfg, _s = load_config(store, codebook)
    resp, _s2 = load_respondents(store)
    sm, s_sm = load_speaker_map(store)
    review, s_rev = load_review_list(store)
    bad = _bad(st, L, SPEAKER_MAP_FILE, s_sm) | _bad(st, L, REVIEW_FILE, s_rev)
    pieces = list(pieces or [])
    if not pieces:
        st.info(L("No transcript pieces in this project yet — add or paste a transcript first (3.1).",
                  "ဒီ project မှာ transcript အပိုင်း မရှိသေးဘူး — transcript အရင် ထည့်ပါ (3.1)။"))
        return
    done = {m["chunk_file"] for m in sm}
    st.markdown('<div class="rfp-base">%s</div>' % _esc(L(
        "%d of %d pieces have a saved mapping" % (len(done & set(pieces)), len(pieces)),
        "အပိုင်း %d ခုအနက် %d ခု တွဲပြီး သိမ်းထားတယ်" % (len(pieces), len(done & set(pieces))))), unsafe_allow_html=True)
    piece = st.selectbox(L("Transcript piece", "Transcript အပိုင်း"), pieces, key="rfp_sm_piece",
                         format_func=lambda p: ("✓ " if p in done else "· ") + p)
    try:
        turns = piece_turns(read_piece(piece), piece)
    except Exception:  # noqa: BLE001
        turns = []
        st.warning(L("This piece could not be read.", "ဒီအပိုင်းကို ဖတ်မရဘူး။"))
    found = piece_speakers(turns)
    saved = {m["speaker"]: m for m in sm if m["chunk_file"] == piece}
    names = [s["speaker"] for s in found] + [sp for sp in saved if sp not in {s["speaker"] for s in found}]
    info = {s["speaker"]: s for s in found}
    ids = [r["participant_id"] for r in resp]
    recs = []
    for sp in names:
        m, i = saved.get(sp, {}), info.get(sp, {})
        guess_role = "moderator" if sp.lower() in ("moderator", "interviewer") else "respondent"
        recs.append({"Speaker": sp, "Turns": i.get("turns", 0), "First time": i.get("first_time", ""),
                     "First words": i.get("sample", ""), "Role": m.get("role", guess_role),
                     "Department": m.get("department") or None,
                     "Participant ID": (m.get("participant_id") or m.get("candidate_id")) or None,
                     "Evidence": m.get("evidence") or None, "Confidence": m.get("confidence", "check"),
                     "Time of evidence": m.get("timestamp", ""), "Note": m.get("note", "")})
    df = pd.DataFrame(recs, columns=["Speaker", "Turns", "First time", "First words", "Role", "Department",
                                     "Participant ID", "Evidence", "Confidence", "Time of evidence", "Note"])
    for c in ("Department", "Participant ID", "Evidence", "Time of evidence", "Note"):
        df[c] = df[c].astype("object")
    d_opts = list(dict.fromkeys(cfg["departments"] + [m["department"] for m in sm if m["department"]]))
    id_opts = list(dict.fromkeys(ids + [x for r in recs for x in [r["Participant ID"]] if x]))
    # office13: widths chosen so every column shows at ~1280px page width (no sideways scrolling)
    cc = {"Speaker": st.column_config.TextColumn(L("Speaker", "Speaker"), width=78),
          "First words": st.column_config.TextColumn(L("First words", "ပထမဆုံး စကား"), width=_rest_w(78 + 52 + 92 + 108 + 80 + 78 + 58 + 70 + 130, 160),   # office36: what the short columns leave
                                                    
                                                     help=L("The speaker's first words in this piece. Open 'Read one speaker's turns' below for all of them.", "ဒီအပိုင်းထဲက သူ့ပထမဆုံး စကား။ အားလုံးဖတ်ချင်ရင် အောက်က 'Speaker တစ်ယောက်ရဲ့ စကားတွေ ဖတ်မယ်' ကို ဖွင့်ပါ။")),
          "Turns": st.column_config.NumberColumn(L("Turns", "အကြိမ်"), width=52),
          "First time": st.column_config.TextColumn(L("From", "စချိန်"), width=52, help=L("Time of this speaker's first turn in the piece", "ဒီအပိုင်းထဲ သူ စပြောတဲ့အချိန်")),
          "Role": st.column_config.SelectboxColumn(L("Role", "အခန်းကဏ္ဍ"), options=list(ROLES), required=True, width=92),
          "Department": (st.column_config.SelectboxColumn(L("Department", "ဌာန"), options=d_opts, width=108) if d_opts
                         else st.column_config.TextColumn(L("Department", "ဌာန"), width=108)),
          "Participant ID": st.column_config.SelectboxColumn(L("ID (if sure)", "ID (သေချာမှ)"), options=id_opts, width=80,
                                                             help=L("Participant ID — pick it only when you are sure who this is and can name the evidence.", "Participant ID — ဘယ်သူလဲ သေချာပြီး သက်သေပြနိုင်မှ ရွေးပါ။")),
          "Evidence": st.column_config.SelectboxColumn(L("Evidence", "သက်သေ"), options=list(EVIDENCE_TYPES), width=78),
          "Confidence": st.column_config.SelectboxColumn(L("Sure?", "သေချာလား"), options=list(CONFIDENCE_VALUES), required=True, width=58,
                                                         help=L("Confidence: sure / check", "သေချာမှု: sure / check")),
          "Time of evidence": st.column_config.TextColumn(L("Ev. time", "သက်သေချိန်"), width=70, help=L("Time of the evidence in the piece (empty = first turn)", "သက်သေရှိတဲ့ အချိန် (အလွတ် = စပြောချိန်)")),
          "Note": st.column_config.TextColumn(L("Note", "မှတ်စု"), width=130)}   # office39: wider, and rows are two lines high
    with st.form("rfp_sm_form", border=False, enter_to_submit=False):
        ed = _editor(df, _tall_rows(len(recs), 480), key="rfp_sm_editor_%s" % hashlib.md5(piece.encode("utf-8")).hexdigest()[:8],
                            use_container_width=True, hide_index=True, num_rows="fixed",
                            disabled=["Speaker", "Turns", "First time", "First words"],
                            column_order=["Speaker", "First time", "First words", "Role", "Department", "Participant ID",
                                          "Evidence", "Confidence", "Time of evidence", "Note"],
                            height=_grid_h(len(recs), 480), column_config=cc)
        st.caption(L("Evidence: intro = said who they are · name-call = someone called them by name · content = what they said shows it. "
                     "An ID with confidence 'check', or with no evidence picked, is kept only as a candidate — the speaker stays Unmapped.",
                     "သက်သေ: intro = ကိုယ်တိုင် မိတ်ဆက်တာ · name-call = တခြားသူက နာမည်ခေါ်တာ · content = ပြောတဲ့အကြောင်းအရာက ပြတာ။ "
                     "'check' နဲ့ ဒါမှမဟုတ် သက်သေမရွေးဘဲ ထည့်တဲ့ ID ကို ဖြစ်နိုင်ချေအဖြစ်ပဲ မှတ်ထားမယ် — Speaker က Unmapped ပဲ။"))
        go_sm_save = st.form_submit_button(L("Save this piece's mapping", "ဒီအပိုင်းရဲ့ တွဲချက် သိမ်းမယ်"), type="primary", disabled=bad or not recs)
    if go_sm_save:
        new = [m for m in sm if m["chunk_file"] != piece]
        for _i, e in ed.iterrows():
            row = {"chunk_file": piece, "speaker": _cell(e.get("Speaker")), "role": _cell(e.get("Role")),
                   "department": _cell(e.get("Department")), "participant_id": _cell(e.get("Participant ID")),
                   "evidence": _cell(e.get("Evidence")), "confidence": _cell(e.get("Confidence")),
                   "timestamp": _cell(e.get("Time of evidence")) or info.get(_cell(e.get("Speaker")), {}).get("first_time", ""),
                   "note": _cell(e.get("Note"))}
            touched = (row["department"] or row["participant_id"] or row["evidence"] or row["note"]
                       or row["role"] != "respondent" or row["confidence"] == "sure" or row["speaker"] in saved)
            if touched:
                new.append(row)
        clean = save_speaker_map(store, new)
        fgd = {r["participant_id"]: r["fgd"] for r in resp}
        if any(m["participant_id"] and not m["fgd"] and fgd.get(m["participant_id"]) for m in clean):
            clean = save_speaker_map(store, [dict(m, fgd=m["fgd"] or fgd.get(m["participant_id"], "")) for m in clean])
        review2 = sync_review(review, "speaker_map", speaker_review_wanted(clean), store.now())
        n_stamp = n_q_piece = n_q_dept = n_q_all = 0
        if quotes is not None and save_quotes is not None:
            stamped, n_stamp = stamp_quotes(quotes, clean, codebook, pieces,
                                            lambda p: piece_turns(read_piece(p), p))
            if n_stamp:
                save_quotes(stamped)
            n_q_piece = sum(1 for q in stamped if q.get("chunk_file"))
            n_q_dept = sum(1 for q in stamped if q.get("department"))
            n_q_all = len(stamped)
            review2 = sync_review(review2, "quote", quote_review_wanted(stamped), store.now())
        save_review_list(store, review2)
        mine = [m for m in clean if m["chunk_file"] == piece and m["role"] == "respondent"]
        n_cand = sum(1 for m in mine if m["candidate_id"])
        msg = L("Saved — %d speaker(s) in this piece: %d with a department, %d with a sure Participant ID, %d sent to the review list. %d coded quote(s) updated."
                % (len(mine), sum(1 for m in mine if m["department"]), sum(1 for m in mine if m["participant_id"]),
                   sum(1 for m in mine if speaker_needs_review(m)), n_stamp),
                "သိမ်းပြီးပြီ — ဒီအပိုင်းမှာ Speaker %d ယောက်: ဌာနပါ %d၊ သေချာတဲ့ Participant ID ပါ %d၊ ပြန်စစ်ရန်စာရင်းထဲ %d။ Code တပ် quote %d ခု ပြင်ပြီး။"
                % (len(mine), sum(1 for m in mine if m["department"]), sum(1 for m in mine if m["participant_id"]),
                   sum(1 for m in mine if speaker_needs_review(m)), n_stamp))
        if n_q_all:
            msg += " " + L("Coded quotes now: %d of %d have a piece, %d have a department." % (n_q_piece, n_q_all, n_q_dept),
                           "Code တပ် quote အခု: %d ခုအနက် %d ခု အပိုင်းသိပြီး၊ %d ခု ဌာနပါပြီ။" % (n_q_all, n_q_piece, n_q_dept))
        if n_cand:
            msg += " " + L("%d ID(s) were kept as candidates only (not sure / no evidence)." % n_cand,
                           "ID %d ခုကို ဖြစ်နိုင်ချေအဖြစ်ပဲ မှတ်ထားတယ် (မသေချာ / သက်သေမပါ)။" % n_cand)
        st.session_state["rfp_sm_flash"] = ("w" if n_cand else "s", msg)
        st.rerun()
    _flash_show(st, "rfp_sm_flash")
    if turns:
        with st.expander(L("Read one speaker's turns in this piece", "ဒီအပိုင်းထဲက Speaker တစ်ယောက်ရဲ့ စကားတွေ ဖတ်မယ်")):
            who = st.selectbox(L("Speaker", "Speaker"), [s["speaker"] for s in found], key="rfp_sm_who")
            rows = [{"Time": t["time"], "Text": t["text"]} for t in turns if t["speaker"] == who]
            st.caption(L("%d turn(s) in this piece." % len(rows), "ဒီအပိုင်းထဲ %d ကြိမ် ပြောတယ်။" % len(rows)))
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True, height=_grid_h(len(rows), 360),
                         column_config={"Time": st.column_config.TextColumn(L("Time", "အချိန်"), width=58)})
    _page_end(st)


def render_tags(store, L, quotes, save_quotes, codebook=None, pieces=None, read_piece=None, quotes_bad=False):
    """(c) Coding additions on the saved coded quotes + numeric ratings."""
    st = _st()
    import pandas as pd
    _head(st, L, L("Tags & ratings — extra fields on the coded quotes", "Tag နဲ့ rating — code တပ် quote တွေပေါ်က အပိုအကွက်များ"),
          L("Codes are attached on the Quotes tab; here you add where the quote is (piece + time), the EVP flag and [unclear]. "
            "Quote text is locked. Department and Participant ID come from the Speakers tab and are never typed here.",
            "Code တွေကို Quotes tab မှာ တပ်တယ်; ဒီမှာ quote ရှိတဲ့နေရာ (အပိုင်း + အချိန်)၊ EVP အမှတ်နဲ့ [unclear] ကို ထည့်တယ်။ "
            "Quote စာသားကို ပြင်လို့မရဘူး။ ဌာနနဲ့ Participant ID က Speakers tab ကလာတယ်၊ ဒီမှာ မရိုက်ရဘူး။"))
    cfg, _s = load_config(store, codebook)
    resp, _s2 = load_respondents(store)
    sm, _s3 = load_speaker_map(store)
    review, s_rev = load_review_list(store)
    ratings, s_rat = load_ratings(store, cfg)
    bad_rev, bad_rat = _bad(st, L, REVIEW_FILE, s_rev), _bad(st, L, RATINGS_FILE, s_rat)
    if quotes_bad:
        _bad(st, L, CODED_QUOTES_FILE, "damaged")
    pieces = list(pieces or [])
    turns_of = (lambda p: piece_turns(read_piece(p), p)) if read_piece else None
    quotes = list(quotes or [])
    code_name = {}
    if isinstance(codebook, dict):
        code_name = {_txt(c.get("id")): _txt(c.get("name_en")) or _txt(c.get("id")) for c in codebook.get("codes") or [] if isinstance(c, dict)}
    st.markdown("**%s**" % L("1 · Coded quotes", "၁ · Code တပ် quote များ"))
    if not quotes:
        st.info(L("No coded quotes saved yet — attach codes on the Quotes tab first.", "Code တပ် quote မရှိသေးဘူး — Quotes tab မှာ code အရင်တပ်ပါ။"))
    else:
        view = enrich_quotes(quotes, sm, resp, codebook, pieces, turns_of)
        need_txt = {"": L("✓ ready", "✓ ရပြီ"), "piece": L("⚠ piece", "⚠ အပိုင်း"),
                    "time": L("⚠ time", "⚠ အချိန်"), "piece+time": L("⚠ piece+time", "⚠ အပိုင်း+ချိန်")}
        how_txt = {"typed": L("saved", "သိမ်းပြီးသား"), "transcript": L("transcript name", "transcript နာမည်"),
                   "analysis": L("its analysis file", "သူ့ analysis ဖိုင်"), "text": L("exact text match", "စာသား တိတိကျကျ တူ"), "": ""}
        p_opts = list(dict.fromkeys(pieces + [q["chunk_resolved"] for q in view if q["chunk_resolved"]]))
        recs = [{"Check": need_txt[quote_needs(q)], "Quote": q["quote"], "Speaker": q["speaker"], "Transcript": q["source"],
                 "Codes": ", ".join(code_name.get(c, c) for c in q["codes"]), "Dimension": ", ".join(q["dimensions"]),
                 "Department": q["department"], "Participant": q["participant_id"] or (UNMAPPED if q["chunk_resolved"] else ""),
                 "Piece": q["chunk_resolved"] or None, "Time": q.get("timestamp") or q.get("time_found") or "",
                 "Piece from": how_txt.get(q["chunk_how"], ""),
                 "EVP": q.get("evp") or None, "Unclear": bool(q.get("unclear"))} for q in view]
        n_need = sum(1 for q in view if quote_needs(q))
        n_auto = sum(1 for q in view if q["chunk_how"] not in ("typed", "") or q.get("time_found"))
        if n_need:
            st.markdown('<div class="rfp-warn">%s</div>' % _esc(L(
                "%d of %d coded quote(s) still need a piece or a time (see the Check column). Until both are filled in, such a row is not counted for any department or person, and the Python audit can fail on it — "
                "pick the Piece and type the Time (as written in the transcript), then press Save tags."
                % (n_need, len(view)),
                "Code တပ် quote %d ခုအနက် %d ခုမှာ အပိုင်း ဒါမှမဟုတ် အချိန် လိုသေးတယ် (Check အကွက်ကို ကြည့်ပါ)။ နှစ်ခုလုံး မဖြည့်မချင်း အဲဒီအတန်းကို ဘယ်ဌာန၊ ဘယ်သူ့အတွက်မှ မရေတွက်ဘူး၊ Python audit လည်း အဲဒီမှာ ကျနိုင်တယ် — "
                "အပိုင်း ရွေး၊ အချိန် ရိုက် (transcript ထဲက အတိုင်း)၊ ပြီးရင် Tag တွေ သိမ်းမယ် ကို နှိပ်ပါ။"
                % (len(view), n_need))), unsafe_allow_html=True)
        else:
            st.markdown('<div class="rfp-base">%s</div>' % _esc(L(
                "All %d coded quote(s) have a piece and a time." % len(view),
                "Code တပ် quote %d ခုလုံးမှာ အပိုင်းနဲ့ အချိန် ပါပြီ။" % len(view))), unsafe_allow_html=True)
        if n_auto:
            st.caption(L("%d row(s) show a piece or time worked out from the quote's own transcript / analysis file / exact text — it is written to the file when you press Save tags (or save a mapping on Speakers). Nothing is guessed: an unknown transcript stays empty."
                         % n_auto,
                         "အတန်း %d ခုမှာ အပိုင်း/အချိန်ကို quote ရဲ့ ကိုယ်ပိုင် transcript / analysis ဖိုင် / စာသားအတိအကျ ကနေ ရှာထားတာ ပြထားတယ် — Tag တွေ သိမ်းမယ် နှိပ်မှ (ဒါမှမဟုတ် Speakers မှာ တွဲချက်သိမ်းမှ) ဖိုင်ထဲ ရေးမယ်။ ဘာမှ မမှန်းဘူး: transcript မသိရင် အလွတ်ပဲ။"
                         % n_auto))
        df = pd.DataFrame(recs)
        # office41: the grid cell holds the START of the quote only, cut to what a row can show — a longer text ran over the
        # row below. The full text is in 'Full quotes and details' under the grid; saving never reads this column.
        df["Quote"] = [(_clip(r["Quote"], TAG_QUOTE_CHARS).rstrip() + " …") if len(_txt(r["Quote"])) > TAG_QUOTE_CHARS else r["Quote"] for r in recs]
        for c in ("Piece", "Time", "EVP"):
            df[c] = df[c].astype("object")
        with st.form("rfp_tag_form", border=False, enter_to_submit=False):
            ed = st.data_editor(df, key="rfp_tag_editor", use_container_width=True, hide_index=True, num_rows="fixed",
                                disabled=["Check", "Quote", "Speaker", "Transcript", "Codes", "Dimension", "Department", "Participant", "Piece from"],
                                height=_grid_h(len(recs)),
                                # office13: only the columns needed for the work, in widths that fit a ~1280px page;
                                # the full quote, codes, dimension, transcript and "piece from" are in the table below.
                                column_order=["Check", "Quote", "Speaker", "Piece", "Time", "Department", "Participant", "EVP", "Unclear"],
                                column_config={"Check": st.column_config.TextColumn(L("Check", "စစ်ချက်"), width=78,
                                                                                    help=L("✓ ready = has a piece and a time · ⚠ = what is still missing", "✓ ရပြီ = အပိုင်းနဲ့ အချိန် ပါပြီ · ⚠ = လိုသေးတာ")),
                                               "Quote": st.column_config.TextColumn(L("Quote", "Quote"), width=_rest_w(78 + 76 + _piece_w(p_opts, hi=204) + 62 + 96 + TAG_PERSON_W + 62 + 74, 180),   # office36: the rest
                                                                                   
                                                                                    help=L("Start of the quote — the full text is in 'Full quotes and details' below", "Quote အစ — စာသားအပြည့်က အောက်က 'Quote အပြည့်နဲ့ အသေးစိတ်' မှာ")),
                                               "Speaker": st.column_config.TextColumn(L("Speaker", "Speaker"), width=76),
                                               "Piece": st.column_config.SelectboxColumn(L("Piece", "အပိုင်း"), options=p_opts, width=_piece_w(p_opts, hi=204),
                                                                                         help=L("The transcript piece this quote is in", "ဒီ quote ပါတဲ့ transcript အပိုင်း")),
                                               "Time": st.column_config.TextColumn(L("Time", "အချိန်"), width=62,
                                                                                   help=L("As written in the transcript, e.g. 00:10", "Transcript ထဲက အတိုင်း၊ ဥပမာ 00:10")),
                                               "Department": st.column_config.TextColumn(L("Dept.", "ဌာန"), width=96,
                                                                                         help=L("Department — from the Speakers tab", "ဌာန — Speakers tab ကလာတယ်")),
                                               "Participant": st.column_config.TextColumn(L("Person", "လူ"), width=TAG_PERSON_W,
                                                                                          help=L("Participant ID — from the Speakers tab", "Participant ID — Speakers tab ကလာတယ်")),
                                               "EVP": st.column_config.SelectboxColumn(L("EVP", "EVP"), options=list(EVP_VALUES), width=62),
                                               "Unclear": st.column_config.CheckboxColumn(L("Unclear", "မရှင်း"), width=74,
                                                                                          help=L("Tick when the words are [unclear] in the recording", "အသံမရှင်းရင် အမှန်ခြစ်ပါ"))})
            n_nopiece = sum(1 for q in view if not q["chunk_resolved"])
            n_notime = sum(1 for q in view if q["chunk_resolved"] and not (q.get("timestamp") or q.get("time_found")))
            st.caption(L("%d coded quote(s): %d with a department, %d with a sure Participant ID. %d have no piece yet, %d have a piece but no time. "
                         "EVP: match = the promise is kept in this quote · gap = the promise is not kept. On save, a missing time is filled only when the quote is found word for word in exactly one turn of its piece."
                         % (len(view), sum(1 for q in view if q["department"]), sum(1 for q in view if q["participant_id"]), n_nopiece, n_notime),
                         "Code တပ် quote %d ခု: ဌာနပါ %d၊ သေချာတဲ့ Participant ID ပါ %d။ အပိုင်းမသိသေး %d၊ အပိုင်းသိပြီး အချိန်မပါ %d။ "
                         "EVP: match = ကတိအတိုင်း ဖြစ်နေတာ · gap = ကတိအတိုင်း မဖြစ်တာ။ သိမ်းတဲ့အခါ quote ကို သူ့အပိုင်းထဲက စကားတစ်ကြိမ်တည်းမှာ စာလုံးအတိအကျ တွေ့မှ အချိန်ကို ဖြည့်ပေးမယ်။"
                         % (len(view), sum(1 for q in view if q["department"]), sum(1 for q in view if q["participant_id"]), n_nopiece, n_notime)))
            go_tag_save = st.form_submit_button(L("Save tags", "Tag တွေ သိမ်းမယ်"), type="primary", disabled=quotes_bad or bad_rev or save_quotes is None)
        if go_tag_save:
            new = []
            for q, (_i, e) in zip(quotes, ed.iterrows()):
                row = dict(q)
                for k, col in (("chunk_file", "Piece"), ("timestamp", "Time"), ("evp", "EVP")):
                    v = _txt(_cell(e.get(col)))
                    if v:
                        row[k] = v
                    else:
                        row.pop(k, None)
                if bool(e.get("Unclear")) is True:
                    row["unclear"] = True
                else:
                    row.pop("unclear", None)
                new.append(row)
            stamped, _n = stamp_quotes(new, sm, codebook, pieces, turns_of)
            save_quotes(stamped)
            save_review_list(store, sync_review(review, "quote", quote_review_wanted(stamped), store.now()))
            n_left = sum(1 for q in stamped if not (q.get("chunk_file") and _txt(q.get("timestamp"))))
            st.session_state["rfp_tag_flash"] = ("w" if n_left else "s", L(
                "Tags saved — %d quote(s): %d with a piece, %d with a time, %d with a department. %d still need a piece or a time."
                % (len(stamped), sum(1 for q in stamped if q.get("chunk_file")), sum(1 for q in stamped if _txt(q.get("timestamp"))),
                   sum(1 for q in stamped if q.get("department")), n_left),
                "Tag တွေ သိမ်းပြီးပြီ — quote %d ခု: အပိုင်းပါ %d၊ အချိန်ပါ %d၊ ဌာနပါ %d။ အပိုင်း/အချိန် လိုသေးတာ %d ခု။"
                % (len(stamped), sum(1 for q in stamped if q.get("chunk_file")), sum(1 for q in stamped if _txt(q.get("timestamp"))),
                   sum(1 for q in stamped if q.get("department")), n_left)))
            st.rerun()
        _flash_show(st, "rfp_tag_flash")
        with st.expander(L("Full quotes and details (read only)", "Quote အပြည့်နဲ့ အသေးစိတ် (ကြည့်ရန်သာ)")):
            html = ['<table class="rfp-grid rfp-full"><colgroup><col style="width:4%%"><col style="width:10%%"><col style="width:40%%"><col style="width:18%%">'
                    '<col style="width:14%%"><col style="width:14%%"></colgroup><tr><th>#</th><th>%s</th><th>%s</th><th>%s</th><th>%s</th><th>%s</th></tr>'
                    % (_esc(L("Speaker", "Speaker")), _esc(L("Quote (full)", "Quote (အပြည့်)")), _esc(L("Codes · dimension", "Code · dimension")),
                       _esc(L("Transcript field", "Transcript အကွက်")), _esc(L("Piece from", "အပိုင်း ဘယ်ကရ")))]
            for i, r in enumerate(recs):
                html.append('<tr><td>%d</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>' % (
                    i + 1, _esc(r["Speaker"]), _esc(r["Quote"]),
                    _esc(r["Codes"]) + (('<br><span style="color:#777">%s</span>' % _esc(r["Dimension"])) if r["Dimension"] else ""),
                    _esc(r["Transcript"]), _esc(r["Piece from"])))
            st.markdown("".join(html) + "</table>", unsafe_allow_html=True)

    st.markdown("**%s**" % L("2 · Ratings — numbers each person gave", "၂ · Rating — လူတစ်ယောက်ချင်း ပေးတဲ့ အမှတ်"))
    lo, hi = cfg["rating_scale"]["min"], cfg["rating_scale"]["max"]
    if not cfg["rating_items"] or not resp:
        st.info(L("Add rating headings and the people list on the Setup tab first.", "Setup tab မှာ rating ခေါင်းစဉ်နဲ့ လူစာရင်း အရင်ထည့်ပါ။"))
        _page_end(st)
        return
    sure = {m["participant_id"] for m in sm if m["participant_id"]}
    have = {(r["participant_id"], r["rating"]): r for r in ratings}
    opts = [str(n) for n in range(lo, hi + 1)] + [NOT_SPECIFIED]
    labels = {i["id"]: L(i["label_en"], i["label_mm"] or i["label_en"]) for i in cfg["rating_items"]}
    recs = []
    for r in resp:
        row = {"Participant ID": r["participant_id"], "Department": r["department"], "Mapped": r["participant_id"] in sure}
        first = None
        for i in cfg["rating_items"]:
            h = have.get((r["participant_id"], i["id"]))
            row[i["id"]] = (str(h["value"]) if h else None)
            first = first or h
        row["Piece"] = (first or {}).get("source_file") or None
        row["Time"] = (first or {}).get("timestamp", "")
        row["Note"] = (first or {}).get("note", "")
        recs.append(row)
    df = pd.DataFrame(recs)
    for c in [i["id"] for i in cfg["rating_items"]] + ["Piece", "Time", "Note"]:
        df[c] = df[c].astype("object")
    # office13: fixed widths so all columns show at ~1280px page width; long rating headings keep their full text in the "?" help
    # office36: each rating column is as wide as its own heading needs (within limits), Piece takes the rest
    _rb = max(84, min(190, (_GRID_W - 66 - 92 - 62 - 130 - 56 - 70) // max(1, len(cfg["rating_items"]))))
    _short = {k: (re.sub(r"\s*[(（][^()（）]*[)）]\s*$", "", v) or v) for k, v in labels.items()}   # the scale is in the caption below; full heading in the "?" help
    _rws = {i["id"]: _head_w(_short[i["id"]], 84, _rb) for i in cfg["rating_items"]}
    cc = {i["id"]: st.column_config.SelectboxColumn(_short[i["id"]], options=opts, width=_rws[i["id"]], help=labels[i["id"]]) for i in cfg["rating_items"]}
    _pw = _rest_w(66 + 92 + 62 + 56 + 70 + sum(_rws.values()), 130)
    cc["Participant ID"] = st.column_config.TextColumn(L("Person", "လူ"), width=66, help=L("Participant ID", "Participant ID"))
    cc["Department"] = st.column_config.TextColumn(L("Dept.", "ဌာန"), width=92, help=L("Department", "ဌာန"))
    cc["Piece"] = (st.column_config.SelectboxColumn(L("Piece", "အပိုင်း"), options=list(dict.fromkeys(pieces + [x["Piece"] for x in recs if x["Piece"]])), width=_pw)
                   if pieces else st.column_config.TextColumn(L("Piece", "အပိုင်း"), width=_pw))
    cc["Time"] = st.column_config.TextColumn(L("Time", "အချိန်"), width=56)
    cc["Note"] = st.column_config.TextColumn(L("Note", "မှတ်စု"), width=70)
    cc["Mapped"] = st.column_config.CheckboxColumn(L("Mapped", "တွဲပြီး"), width=62, help=L("Ticked when this person is mapped to a speaker with confidence 'sure'", "ဒီလူကို speaker တစ်ယောက်နဲ့ 'sure' နဲ့ တွဲထားရင် အမှန်ခြစ်"))
    with st.form("rfp_rat_form", border=False, enter_to_submit=False):
        red = st.data_editor(df, key="rfp_rat_editor", use_container_width=True, hide_index=True, num_rows="fixed",
                             disabled=["Participant ID", "Department", "Mapped"], height=_grid_h(len(recs), 480), column_config=cc)
        st.caption(L("Scale %d–%d. Leave a cell empty when the person was not asked; pick \"%s\" when they were asked and gave no number. A rating belongs to a Participant ID, so it can only be entered for a person you could identify."
                     % (lo, hi, NOT_SPECIFIED),
                     "Scale %d–%d။ မမေးခဲ့ရင် အကွက်ကို အလွတ်ထားပါ; မေးပေမယ့် အမှတ်မပေးရင် \"%s\" ရွေးပါ။ Rating က Participant ID နဲ့ တွဲတာမို့ ဘယ်သူလဲ သိတဲ့လူအတွက်ပဲ ထည့်လို့ရတယ်။"
                     % (lo, hi, NOT_SPECIFIED)))
        go_rat_save = st.form_submit_button(L("Save ratings", "Rating သိမ်းမယ်"), type="primary", disabled=bad_rat)
    if go_rat_save:
        new = []
        for _i, e in red.iterrows():
            for i in cfg["rating_items"]:
                v = _txt(_cell(e.get(i["id"])))
                if v:
                    new.append({"participant_id": _cell(e.get("Participant ID")), "rating": i["id"], "value": v,
                                "source_file": _cell(e.get("Piece")), "timestamp": _cell(e.get("Time")), "note": _cell(e.get("Note"))})
        saved = save_ratings(store, new, cfg)
        st.session_state["rfp_rat_flash"] = ("s", L("Ratings saved — %d value(s)." % len(saved), "Rating သိမ်းပြီးပြီ — %d ခု။" % len(saved)))
        st.rerun()
    _flash_show(st, "rfp_rat_flash")
    summ = rating_summary(ratings, cfg, resp)
    if any(s["n"] or s["not_specified"] for s in summ.values()):
        html = ['<table class="rfp-grid"><tr><th>%s</th><th>n</th><th>%s</th><th>%s</th><th>%s</th><th>%s</th></tr>'
                % (_esc(L("Rating", "Rating")), _esc(L("Mean", "ပျမ်းမျှ")), _esc(L("Median", "အလယ်ကိန်း")),
                   _esc(L("Lowest–highest", "အနိမ့်–အမြင့်")), _esc(NOT_SPECIFIED))]
        for iid, s in summ.items():
            html.append('<tr><td class="k">%s</td><td>%d</td><td>%s</td><td>%s</td><td>%s</td><td>%d</td></tr>' % (
                _esc(labels.get(iid, s["label"])), s["n"], "—" if s["mean"] is None else "%.2f" % s["mean"],
                "—" if s["median"] is None else "%g" % s["median"],
                "—" if s["min"] is None else "%d–%d" % (s["min"], s["max"]), s["not_specified"]))
        st.markdown("".join(html) + "</table>", unsafe_allow_html=True)
        st.caption(L("Counted in Python from the saved ratings — n is the number of people with a number, out of %d in the list." % len(resp),
                     "သိမ်းထားတဲ့ rating တွေကနေ Python နဲ့ တွက်တယ် — n က အမှတ်ပေးတဲ့ လူအရေအတွက်၊ စာရင်းထဲ %d ယောက်အနက်။" % len(resp)))
    _page_end(st)


def _matrix_html(mx, L, dim_labels):
    head = "".join("<th>%s</th>" % _esc(dim_labels.get(c, c)) for c in mx["cols"])
    out = ['<table class="rfp-grid"><tr><th></th>%s<th>%s</th></tr>' % (head, _esc(L("Any dimension", "Dimension တစ်ခုခု")))]
    for r in mx["rows"]:
        tds = "".join('<td class="%s">%d</td>' % ("z" if not mx["cells"][r][c] else "", mx["cells"][r][c]) for c in mx["cols"])
        out.append('<tr><td class="k">%s</td>%s<td>%d</td></tr>' % (_esc(r), tds, mx["row_totals"][r]))
    tds = "".join("<td>%d</td>" % mx["col_totals"][c] for c in mx["cols"])
    out.append('<tr class="t"><td class="k">%s</td>%s<td>%d</td></tr></table>' % (_esc(L("All", "အားလုံး")), tds, mx["total"]))
    return "".join(out)


def render_matrix(store, L, quotes, codebook=None, rfc=None, pieces=None, read_piece=None):
    """(d) Framework matrix + review list (+ the helper's Python audit when rfc is given)."""
    st = _st()
    import pandas as pd
    _head(st, L, L("Matrix — who said what, by dimension", "Matrix — ဘယ်သူက ဘာပြောလဲ၊ dimension အလိုက်"),
          L("Read-only counts made in Python from the saved coded quotes and the speaker mapping. Nothing here comes from AI.",
            "သိမ်းထားတဲ့ code တပ် quote နဲ့ speaker တွဲချက်ကနေ Python နဲ့ ရေတွက်ထားတာ၊ ကြည့်ရန်သာ။ AI ကလာတာ ဘာမှမပါဘူး။"))
    _flash_show(st, "rfp_mx_flash")
    b = read_bundle(store, list(quotes or []), codebook, pieces=pieces,
                    turns_of=(lambda p: piece_turns(read_piece(p), p)) if read_piece else None)
    for name, state in b["state"].items():
        _bad(st, L, name, state)
    base = b["base"]
    st.markdown('<div class="rfp-base">%s</div>' % _esc(L(
        "Base: %s · speakers with a department %d / %d rows · coded quotes with a department %d / %d, with a sure person %d / %d"
        % (base_text(base), base["n_speaker_dept"], base["n_speaker_rows"], base["n_quotes_dept"], base["n_quotes"],
           base["n_quotes_person"], base["n_quotes"]),
        "အခြေခံ: လူ %d ယောက်အနက် %d ယောက် တွဲပြီး (Unmapped %d) · ဌာနပါတဲ့ speaker %d / %d · ဌာနပါတဲ့ quote %d / %d၊ လူသေချာတဲ့ quote %d / %d"
        % (base["n_respondents"], base["n_people_mapped"], base["n_respondents"] - base["n_people_mapped"],
           base["n_speaker_dept"], base["n_speaker_rows"], base["n_quotes_dept"], base["n_quotes"],
           base["n_quotes_person"], base["n_quotes"]))), unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    by_opts = [("department", L("Department", "ဌာန")), ("participant_id", L("Participant", "Participant")), ("fgd", L("Group", "အဖွဲ့"))]
    unit_opts = [("quotes", L("Quotes", "Quote အရေအတွက်")), ("people", L("People (sure mapping only)", "လူအရေအတွက် (သေချာတဲ့ တွဲချက်ပဲ)"))]
    by = c1.radio(L("Rows", "အတန်း"), [o[0] for o in by_opts], format_func=dict(by_opts).get, horizontal=True, key="rfp_mx_by")
    unit = c2.radio(L("Count", "ရေတွက်ပုံ"), [o[0] for o in unit_opts], format_func=dict(unit_opts).get, horizontal=True, key="rfp_mx_unit")
    mx = matrix_counts(b["quotes"], codebook, by, unit)
    dim_labels = {}
    if isinstance(codebook, dict):
        for d in codebook.get("dimensions") or []:
            if isinstance(d, dict) and _txt(d.get("id")):
                dim_labels[_txt(d.get("id"))] = L(_txt(d.get("name_en")) or _txt(d.get("id")), _txt(d.get("name_mm")) or _txt(d.get("name_en")) or _txt(d.get("id")))
    if not mx["rows"]:
        st.info(L("Nothing to count yet — code some quotes (Quotes tab) and map their speakers (Speakers tab).",
                  "ရေတွက်စရာ မရှိသေးဘူး — quote တွေကို code တပ်ပြီး (Quotes tab) speaker တွေကို တွဲပါ (Speakers tab)။"))
    else:
        st.markdown(_matrix_html(mx, L, dim_labels), unsafe_allow_html=True)
        st.caption(L("A quote counts once in each dimension its codes belong to, so a row's cells can add up to more than \"Any dimension\". "
                     "\"Unmapped\" = no department / person / group known for the speaker. Counting people uses only speakers mapped with confidence 'sure'.",
                     "Quote တစ်ခုက သူ့ code တွေပါတဲ့ dimension တိုင်းမှာ တစ်ခါစီ ရေတွက်တယ်၊ ဒါကြောင့် အတန်းတစ်ခုရဲ့ အကွက်တွေပေါင်းက \"Dimension တစ်ခုခု\" ထက် များနိုင်တယ်။ "
                     "\"Unmapped\" = speaker ရဲ့ ဌာန / လူ / အဖွဲ့ မသိတာ။ လူရေတွက်တဲ့အခါ 'sure' နဲ့ တွဲထားတဲ့ speaker ပဲ သုံးတယ်။"))

    # --- review list ---
    review = b["review"]
    bad_rev = b["state"][REVIEW_FILE] == "damaged"
    n_open = sum(1 for it in review if it["status"] == "open")
    st.markdown("**%s**" % L("Review list — %d open of %d" % (n_open, len(review)), "ပြန်စစ်ရန်စာရင်း — %d ခုအနက် %d ခု မပြီးသေး" % (len(review), n_open)))
    if review:
        rdf = pd.DataFrame([{"Piece": it["chunk_file"], "Time": it["timestamp"], "Speaker": it["speaker"],
                             "What to check": it["reason"], "Status": it["status"], "Note": it["note"]} for it in review])
        with st.form("rfp_rev_form", border=False, enter_to_submit=False):
            red = _editor(rdf, _tall_rows(len(review), 420), key="rfp_rev_editor", use_container_width=True, hide_index=True, num_rows="fixed",
                                 disabled=["Piece", "Time", "Speaker", "What to check"], height=_grid_h(len(review), 360),
                                 column_config={"Piece": st.column_config.TextColumn(L("Piece", "အပိုင်း"), width=_piece_w([it["chunk_file"] for it in review], hi=226)),
                                                "Time": st.column_config.TextColumn(L("Time", "အချိန်"), width=56),
                                                "Speaker": st.column_config.TextColumn(L("Speaker", "Speaker"), width=78),
                                                "What to check": st.column_config.TextColumn(L("What to check", "စစ်ရမယ့်အချက်"), width=_rest_w(_piece_w([it["chunk_file"] for it in review], hi=226) + 56 + 78 + 76 + 120, 240)),   # office36: the rest
                                                "Status": st.column_config.SelectboxColumn(L("Status", "အခြေအနေ"), options=["open", "done"], required=True, width=76),
                                                "Note": st.column_config.TextColumn(L("Note", "မှတ်စု"), width=120)})
            go_rev_save = st.form_submit_button(L("Save review list", "ပြန်စစ်ရန်စာရင်း သိမ်းမယ်"), disabled=bad_rev)
        if go_rev_save:
            new = [dict(it, status=_cell(e.get("Status")) or it["status"], note=_cell(e.get("Note")))
                   for it, (_i, e) in zip(review, red.iterrows())]
            save_review_list(store, new)
            st.session_state["rfp_rev_flash"] = ("s", L("Review list saved.", "ပြန်စစ်ရန်စာရင်း သိမ်းပြီးပြီ။"))
            st.rerun()
        _flash_show(st, "rfp_rev_flash")
        if any(len(it["reason"]) > 55 for it in review):
            with st.expander(L("Read the review items in full", "ပြန်စစ်ရန်အချက်တွေ အပြည့်ဖတ်မယ်")):
                for it in review:
                    st.markdown('<div class="rfp-line">%s</div>' % _esc("[%s] %s%s%s — %s" % (
                        it["status"], it["chunk_file"], (" · " + it["timestamp"]) if it["timestamp"] else "",
                        (" · " + it["speaker"]) if it["speaker"] else "", it["reason"])), unsafe_allow_html=True)
    else:
        st.caption(L("Empty. Unsure speaker mappings, [unclear] quotes and quotes without a time are added here automatically.",
                     "ဘာမှမရှိဘူး။ မသေချာတဲ့ speaker တွဲချက်၊ [unclear] quote နဲ့ အချိန်မပါတဲ့ quote တွေ ဒီထဲ အလိုအလျောက် ရောက်လာမယ်။"))
    with st.expander(L("Add your own item to the review list", "ပြန်စစ်ရန်စာရင်းထဲ ကိုယ်တိုင် ထည့်မယ်")):
        a1, a2, a3 = st.columns([2, 1, 1])
        m_piece = a1.text_input(L("Piece (file name)", "အပိုင်း (ဖိုင်နာမည်)"), key="rfp_rev_piece")
        m_time = a2.text_input(L("Time", "အချိန်"), key="rfp_rev_time")
        m_sp = a3.text_input(L("Speaker", "Speaker"), key="rfp_rev_sp")
        m_reason = st.text_input(L("What to check", "စစ်ရမယ့်အချက်"), key="rfp_rev_reason")
        if st.button(L("Add", "ထည့်မယ်"), key="rfp_rev_add", disabled=bad_rev):
            if not _txt(m_reason) or not _txt(m_piece):
                st.error(L("Give the piece and what to check.", "အပိုင်းနဲ့ စစ်ရမယ့်အချက် ထည့်ပါ။"))
            else:
                n = 1 + max([int(it["id"][2:]) for it in review if re.match(r"^m:\d+$", it["id"])] or [0])
                save_review_list(store, review + [{"id": "m:%d" % n, "kind": "manual", "chunk_file": m_piece, "timestamp": m_time,
                                                   "speaker": m_sp, "reason": m_reason, "status": "open", "created_at": store.now()}])
                st.session_state["rfp_mx_flash"] = ("s", L("Added.", "ထည့်ပြီးပြီ။"))
                st.rerun()

    render_audit(store, L, quotes, codebook, rfc, pieces, read_piece, where="matrix")
    _page_end(st)


_BLANK_PERSONA_RE = re.compile(r"^\s*Pushed by\s*[—–-]?\s*·\s*Blocked by\s*[—–-]?\s*$")


def persona_label(name, number, L=None):
    """The helper's persona name, or a plain label when it has no code to name the group by."""
    name = _txt(name)
    if name and not _BLANK_PERSONA_RE.match(name):
        # one half empty ("... · Blocked by —"): show only the half that has a code
        name = re.sub(r"\s*·\s*Blocked by\s*[—–-]\s*$", "", name)
        return re.sub(r"^Pushed by\s*[—–-]\s*·\s*", "", name)
    en = "Group %d (no motivation/pain code yet)" % number
    return L(en, "အုပ်စု %d (motivation/pain code မရှိသေး)" % number) if L else en


def audit_fingerprint(store, quotes, codebook=None):
    """Short hash of everything the audit reads AS SAVED: settings, people list (no names), speaker mapping,
    ratings and the coded-quote rows. Kept with the audit result; when it differs later, the data was saved
    again after that audit. Reads only; never raises (returns "" when a file is damaged)."""
    try:
        cfg, s1 = load_config(store, codebook)
        resp, s2 = load_respondents(store)
        sm, s3 = load_speaker_map(store)
        rat, s4 = load_ratings(store, cfg)
        if "damaged" in (s1, s2, s3, s4):
            return ""
        rows = [{k: v for k, v in q.items() if k not in VIEW_ONLY_QUOTE_FIELDS} for q in (quotes or []) if isinstance(q, dict)]
        blob = json.dumps({"c": cfg, "p": public_respondents(resp), "s": sm, "r": rat, "q": rows},
                          ensure_ascii=False, sort_keys=True, default=str)
        return hashlib.sha1(blob.encode("utf-8")).hexdigest()[:16]
    except Exception:  # noqa: BLE001
        return ""


def audit_view(audit, personas=None, damaged=None, saved=False, saved_at="", inputs=""):
    """Plain display dict from rf_audit.run_audit()'s result (or the saved audit_result.json)."""
    audit = audit if isinstance(audit, dict) else {}
    checks = [c for c in audit.get("checks") or [] if isinstance(c, dict)]
    base = audit.get("base") if isinstance(audit.get("base"), dict) else {}
    pers = []
    for p in personas or []:
        if isinstance(p, (list, tuple)) and len(p) >= 2:
            try:
                pers.append((_txt(p[0]), int(p[1])))
            except (TypeError, ValueError):
                pers.append((_txt(p[0]), 0))
    return {"passed": bool(audit.get("passed")), "n_checks": len(checks),
            "n_passed": sum(1 for c in checks if c.get("passed")),
            "base_text": _txt(base.get("base_text")) or "Base: mapped %s / total %s" % (base.get("mapped_x", 0), base.get("total_n", 0)),
            "checks": [{"name": _txt(c.get("name")), "detail": _txt(c.get("detail")), "passed": bool(c.get("passed"))} for c in checks],
            "personas": pers, "damaged": list(damaged or []), "saved": bool(saved), "saved_at": _txt(saved_at),
            "inputs": _txt(inputs)}


def run_and_save_audit(store, quotes, codebook, rfc, pieces=None, turns_of=None):
    """Run the helper's audit on B's data and keep the result. No AI, no Streamlit.
    Writes (through the store) the review list (merged, statuses kept) and
    audit_result.json = run_audit()'s dict + 'rfp_meta' {saved_at, personas[[name, count]], inputs (hash)}.
    Nothing is written when a file is damaged. Returns audit_view(...)."""
    res = audit_inputs(store, list(quotes or []), codebook, rfc, pieces, turns_of)
    personas = [(p.get("name", ""), p.get("count", 0)) for p in res["personas"]]
    view = audit_view(res["audit"], personas, res["damaged"])
    if not res["damaged"]:
        review, _s = load_review_list(store)
        if _s != "damaged":        # office14: one row per audit issue (merge_audit_review); a damaged list is left alone
            save_review_list(store, merge_audit_review(review, res["audit"].get("review_list"), store.now()))
        data = json.loads(json.dumps(res["audit"], ensure_ascii=False, default=list))
        data["rfp_meta"] = {"saved_at": store.now(), "personas": [[n, c] for n, c in view["personas"]],
                            "inputs": audit_fingerprint(store, quotes, codebook)}
        write_json(store, AUDIT_RESULT_FILE, data)
        view["saved"], view["saved_at"], view["inputs"] = True, data["rfp_meta"]["saved_at"], data["rfp_meta"]["inputs"]
    return view


def load_audit_view(store):
    """The last saved audit result of this project as an audit_view, or None."""
    data, state = read_json(store, AUDIT_RESULT_FILE)
    if state != "ok" or not isinstance(data, dict) or not isinstance(data.get("checks"), list):
        return None
    meta = data.get("rfp_meta") if isinstance(data.get("rfp_meta"), dict) else {}
    return audit_view(data, meta.get("personas"), saved=True, saved_at=meta.get("saved_at", ""), inputs=meta.get("inputs", ""))


def audit_is_stale(store, view, quotes, codebook=None):
    """True when the saved audit result was made from data that has been saved again since.
    False when it cannot be told (a result saved before office13 has no hash, or a file is damaged)."""
    if not view or not view.get("saved") or not view.get("inputs"):
        return False
    now = audit_fingerprint(store, quotes, codebook)
    return bool(now) and now != view["inputs"]


def review_open_note(store, L=None, where="matrix", limit=2):
    """office15: one plain line that keeps OPEN REVIEW ITEMS apart from the audit's pass / fail.
    The audit counts checks; the review list holds things a person still has to look at. An audit can pass
    13/13 while the review list has open items — said in so many words, so the two are not read as one.
    Returns "" when the list is empty of open items or cannot be read. Reads only; no audit logic."""
    try:
        items, state = load_review_list(store)
    except Exception:  # noqa: BLE001
        return ""
    if state == "damaged":
        return ""
    opened = [it for it in items or [] if isinstance(it, dict) and it.get("status") == "open"]
    if not opened:
        return ""
    n = len(opened)
    first = [_txt(it.get("reason")) for it in opened[:limit] if _txt(it.get("reason"))]
    more = n - len(first)
    tail_en = ("; ".join(first) + (" (+%d more)" % more if more > 0 and first else "")) if first else ""
    place_en = "in the review list on this sheet" if where == "matrix" else "on 3.3 Coding \u203a Matrix"
    place_mm = "ဒီ sheet က ပြန်စစ်ရန်စာရင်းမှာ" if where == "matrix" else "3.3 Coding \u203a Matrix မှာ"
    en = "Review list: %d open item%s to look at by hand (%s)%s. Open review items are not failed checks; they do not change the audit result above." % (
        n, "" if n == 1 else "s", place_en, (" \u2014 " + tail_en) if tail_en else "")
    mm = "ပြန်စစ်ရန်စာရင်း: ကိုယ်တိုင် ကြည့်ရမယ့်အချက် %d ခု ဖွင့်ထားဆဲ (%s)%s။ ဒါတွေက မအောင်တဲ့ စစ်ချက် မဟုတ်ဘူး; အပေါ်က audit ရလဒ်ကို မပြောင်းဘူး။" % (
        n, place_mm, (" \u2014 " + tail_en) if tail_en else "")
    return L(en, mm) if L else en


def has_persona_data(store):
    """True when this project has a people list or a speaker mapping saved."""
    return bool(load_respondents(store)[0] or load_speaker_map(store)[0])


def render_audit(store, L, quotes, codebook, rfc, pieces=None, read_piece=None, where="matrix"):
    """The Python audit section — ONE function for both places it is shown:
    where='matrix' (3.3 Coding > Matrix) and where='analysis' (3.4 Analysis).
    Runs the helper's rf_audit (Part C) on B's data. No AI. Shows the last saved
    result of this project (pass / fail, failed checks, mapped X / total N) and a
    button to run it again. On 3.4 it is shown only when the project has persona
    data; otherwise one line points to 3.3 Setup."""
    st = _st()
    st.markdown(_CSS, unsafe_allow_html=True)
    compact = where != "matrix"
    if compact:
        st.markdown("**%s**" % L("Python audit (no AI)", "Python audit (AI မပါ)"))
        if not has_persona_data(store):
            st.caption(L("No persona data in this project yet — add the people list on 3.3 Coding › Setup (then map speakers on the Speakers sheet) and the audit will show here.",
                         "ဒီ project မှာ persona ဒေတာ မရှိသေးဘူး — 3.3 Coding › Setup မှာ လူစာရင်း ထည့်ပါ (ပြီးရင် Speakers sheet မှာ speaker တွဲပါ)၊ ဒါဆို audit ဒီမှာ ပေါ်လာမယ်။"))
            return None
        st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
            "The same check as on 3.3 Coding › Matrix: it reads the saved people list, speaker mapping, coded quotes and ratings, and counts in Python. The persona report on 3.5 opens only when this passes.",
            "3.3 Coding › Matrix က စစ်ဆေးချက်နဲ့ အတူတူပဲ: သိမ်းထားတဲ့ လူစာရင်း၊ speaker တွဲချက်၊ code တပ် quote နဲ့ rating တွေကို ဖတ်ပြီး Python နဲ့ ရေတွက်တယ်။ ဒါအောင်မှ 3.5 က persona report ပွင့်မယ်။")),
            unsafe_allow_html=True)
    else:
        st.markdown("**%s**" % L("Check before the persona report (Python audit, no AI)", "Persona report မထုတ်ခင် စစ်ဆေးချက် (Python audit၊ AI မပါ)"))
        st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
            "Checks the saved mapping, quotes and ratings, and groups mapped people into personas by shared codes. The persona report on 3.5 opens only when this passes.",
            "သိမ်းထားတဲ့ တွဲချက်၊ quote၊ rating တွေကို စစ်ပြီး တွဲပြီးသားလူတွေကို တူတဲ့ code အလိုက် persona အုပ်စုခွဲတယ်။ ဒါအောင်မှ 3.5 က persona report ပွင့်မယ်။")),
            unsafe_allow_html=True)
    if rfc is None:
        st.caption(L("The audit part (rf_audit) is not loaded right now, so it cannot be run; the last saved result is still shown.",
                     "Audit အပိုင်း (rf_audit) ကို အခု မဖွင့်နိုင်သေးလို့ စစ်လို့မရဘူး; နောက်ဆုံး သိမ်းထားတဲ့ ရလဒ်ကိုတော့ ပြထားတယ်။"))
    view = None
    if st.button(L("Run the audit", "Audit စစ်မယ်"), key="rfp_audit_run_%s" % where, disabled=rfc is None):
        turns_of = (lambda p: piece_turns(read_piece(p), p)) if read_piece else None
        view = run_and_save_audit(store, quotes, codebook, rfc, pieces, turns_of)
        if view["saved"]:
            st.session_state["rfp_audit_flash"] = ("s" if view["passed"] else "w", L(
                "Audit run just now — result saved (%d of %d checks passed)." % (view["n_passed"], view["n_checks"]),
                "Audit အခုပဲ စစ်ပြီး — ရလဒ် သိမ်းပြီး (စစ်ချက် %d ခုအနက် %d ခု အောင်)။" % (view["n_checks"], view["n_passed"])))
            st.rerun()
    _flash_show(st, "rfp_audit_flash")
    if view is None:
        view = load_audit_view(store)
    if not view:
        st.caption(L("Not run yet for this project.", "ဒီ project အတွက် မစစ်ရသေးဘူး။"))
        return None
    if audit_is_stale(store, view, quotes, codebook):
        st.markdown('<div class="rfp-stale">%s</div>' % _esc(L(
            "Data changed since this audit — run it again. The result below was made before the last save of the people list, speaker mapping, tags, codes or ratings.",
            "ဒီ audit စစ်ပြီးနောက် ဒေတာ ပြောင်းသွားပြီ — ပြန်စစ်ပါ။ အောက်ကရလဒ်က လူစာရင်း၊ speaker တွဲချက်၊ tag၊ code ဒါမှမဟုတ် rating နောက်ဆုံးသိမ်းတာ မတိုင်ခင်က ရလဒ်ပါ။")),
            unsafe_allow_html=True)
    if view["damaged"]:
        st.warning(L("Damaged file(s): %s — the audit ran on what could be read; nothing was saved." % ", ".join(view["damaged"]),
                     "ပျက်နေတဲ့ဖိုင်: %s — ဖတ်လို့ရသလောက်နဲ့ စစ်တယ်; ဘာမှ မသိမ်းဘူး။" % ", ".join(view["damaged"])))
    (st.success if view["passed"] else st.error)(L(
        "Audit: %s (%d/%d checks passed)" % ("PASSED" if view["passed"] else "FAILED", view["n_passed"], view["n_checks"]),
        "Audit: %s (စစ်ချက် %d/%d အောင်)" % ("အောင်" if view["passed"] else "မအောင်", view["n_passed"], view["n_checks"])))
    st.markdown('<div class="rfp-base">%s</div>' % _esc(view["base_text"]), unsafe_allow_html=True)
    _rev_note = review_open_note(store, L, where)     # office15: open review items, apart from the checks
    if _rev_note:
        st.markdown('<div class="rfp-rev">%s</div>' % _esc(_rev_note), unsafe_allow_html=True)
    failed = [c for c in view["checks"] if not c["passed"]]
    if compact:
        for c in failed:
            st.markdown('<div class="rfp-line x">%s</div>' % _esc("✗ %s — %s" % (c["name"], c["detail"])), unsafe_allow_html=True)
        if failed:
            st.caption(L("Fix these on 3.3 Coding (Setup / Speakers / Tags & ratings), then run the audit again.",
                         "ဒါတွေကို 3.3 Coding (Setup / Speakers / Tags & ratings) မှာ ပြင်ပြီး audit ပြန်စစ်ပါ။"))
    else:
        for c in view["checks"]:
            st.markdown('<div class="rfp-line%s">%s</div>' % ("" if c["passed"] else " x", _esc("%s %s — %s" % ("✓" if c["passed"] else "✗", c["name"], c["detail"]))),
                        unsafe_allow_html=True)
    if view["personas"]:
        st.markdown('<div class="rfp-note">%s</div>' % _esc(L("Persona groups found: ", "တွေ့တဲ့ persona အုပ်စု: ")
                    + "; ".join("%s (%d)" % (persona_label(n, i + 1, L), c) for i, (n, c) in enumerate(view["personas"]))), unsafe_allow_html=True)
    if view["saved"]:
        when = (" · " + view["saved_at"]) if view["saved_at"] else ""
        st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
            "Last saved result%s (notes/audit_result.json). Audit items are merged into the review list on 3.3 Coding › Matrix. Run it again after you change the mapping, tags or ratings." % when,
            "နောက်ဆုံး သိမ်းထားတဲ့ ရလဒ်%s (notes/audit_result.json)။ Audit ကတွေ့တာတွေကို 3.3 Coding › Matrix က ပြန်စစ်ရန်စာရင်းထဲ ပေါင်းထည့်ထားတယ်။ တွဲချက်၊ tag၊ rating ပြင်ပြီးရင် ပြန်စစ်ပါ။" % when)), unsafe_allow_html=True)
    if compact:
        _page_end(st)     # office13: the last line of the section clears the fixed bottom bars on 3.4
    return view


def render_persona_report(store, L, quotes, codebook, rfc, rfd, exporters=None, title="Employee Personas",
                          project_name="", pieces=None, read_piece=None):
    """3.5 report type 'Employee Personas' (the helper's Part D). Audit-gated:
    when the audit has not passed, only the reasons are shown. No AI."""
    st = _st()
    st.markdown(_CSS, unsafe_allow_html=True)
    turns_of = (lambda p: piece_turns(read_piece(p), p)) if read_piece else None
    res = audit_inputs(store, list(quotes or []), codebook, rfc, pieces, turns_of)
    audit = res["audit"]
    if res["damaged"] or not audit.get("passed"):
        st.error(L("The persona report is not built yet: the Python audit has not passed. Fix the points below on 3.3 Coding (Setup / Speakers / Tags & ratings / Matrix), then come back.",
                   "Persona report မထုတ်သေးဘူး: Python audit မအောင်သေးလို့။ အောက်ကအချက်တွေကို 3.3 Coding (Setup / Speakers / Tags & ratings / Matrix) မှာ ပြင်ပြီး ပြန်လာပါ။"))
        if res["damaged"]:
            st.write(L("Damaged file(s): ", "ပျက်နေတဲ့ဖိုင်: ") + ", ".join(res["damaged"]))
        st.markdown('<div class="rfp-base">%s</div>' % _esc(audit.get("base", {}).get("base_text", "")), unsafe_allow_html=True)
        for c in audit.get("failures", []):
            st.write("✗ %s — %s" % (c.get("name", ""), c.get("detail", "")))
        return {"passed": False}
    cards = rfd.build_persona_cards(res["personas"], res["profiles"], res["quotes"], codebook, audit)
    evp = rfd.build_evp_gap(res["quotes"], codebook, res["config"], audit)
    matrix = rfd.build_framework_matrix(res["personas"], res["quotes"], codebook, audit)
    out = rfd.render_persona_report_page(st, cards, evp, matrix, audit, exporters=exporters, title=title, project_name=project_name)
    return {"passed": True, "result": out}



# =============================================================================
# office41 · Employee types — worked out from the findings (NO AI call)
# =============================================================================
# Owner's rule: a persona / employee type is NOT an input. It is defined from
# the findings (the coded quotes) and named by the researcher.
#
# What a type is here: a PATTERN OF STATEMENTS. The coded quotes are put into
# "profiles" at the most exact level the speaker mapping really supports:
#   person      — the speaker map gives a SURE person for the quote
#   department  — a department is known, the person is not
#   group       — only the discussion group is known
# A profile with too few quotes is folded into the next wider level (person ->
# department -> group); nothing is guessed. Profiles whose mix of codes is
# alike are joined into 3–7 types; what is left too thin goes to "not enough
# evidence". Everything is counted in Python. Nothing is written until the
# researcher presses Save (notes/personas.json).
PERSONAS_FILE = "personas.json"
ET_CONTRACT = "employee_types/1"
ET_LEVELS = ("person", "department", "group")
ET_DEFAULTS = {"min_unit_quotes": 20, "min_type_quotes": 30, "join_at": 0.15,
               "n_defining": 5, "n_examples": 4, "types_min": 3, "types_max": 7,
               "skip_dimensions": ["context"], "include_unclear": False}
ET_HISTORY_MAX = 20
_ET_SEP = "::"


def et_settings(raw=None, config=None, codebook=None):
    """Clean settings dict. types_min / types_max start from the project's own
    persona range (Setup); skip_dimensions keeps only dimensions that exist."""
    s = dict(ET_DEFAULTS)
    pc = (config or {}).get("persona_count") if isinstance(config, dict) else None
    if isinstance(pc, dict):
        lo, hi = _int_or_none(pc.get("min")), _int_or_none(pc.get("max"))
        if lo and hi and 1 <= lo <= hi:
            s["types_min"], s["types_max"] = lo, hi
    raw = raw if isinstance(raw, dict) else {}
    for k in ("min_unit_quotes", "min_type_quotes", "n_defining", "n_examples", "types_min", "types_max"):
        v = _int_or_none(raw.get(k))
        if v is not None and v >= 1:
            s[k] = v
    v = _num_or_none(raw.get("join_at"))
    if v is not None and -1 <= v <= 1:
        s["join_at"] = round(float(v), 2)
    if isinstance(raw.get("skip_dimensions"), (list, tuple)):
        s["skip_dimensions"] = [_txt(d) for d in raw["skip_dimensions"] if _txt(d)]
    if isinstance(raw.get("include_unclear"), bool):
        s["include_unclear"] = raw["include_unclear"]
    dims = dimension_ids(codebook)
    s["skip_dimensions"] = [d for d in s["skip_dimensions"] if d in dims]
    if len(s["skip_dimensions"]) >= len(dims):       # never skip every dimension
        s["skip_dimensions"] = []
    s["types_max"] = max(s["types_min"], s["types_max"])
    s["min_type_quotes"] = max(s["min_type_quotes"], 1)
    return s


def _et_uid(level, fgd="", department="", pid=""):
    return _ET_SEP.join([level, _txt(fgd), _txt(department), _txt(pid)])


def et_piece_groups(speaker_map):
    """{piece: group id} — the group most rows of the speaker map give that piece."""
    seen = {}
    for m in speaker_map or []:
        if _txt(m.get("fgd")) and _txt(m.get("chunk_file")):
            seen.setdefault(m["chunk_file"], {}).setdefault(m["fgd"], 0)
            seen[m["chunk_file"]][m["fgd"]] += 1
    return {p: sorted(c.items(), key=lambda kv: (-kv[1], kv[0]))[0][0] for p, c in seen.items()}


def et_usable(quotes_enriched, speaker_map=None, include_unclear=False):
    """(rows, left_out). rows: enrich_quotes() rows that may count toward a type,
    each with 'et_fgd' (its group, from the speaker or from its piece).
    left_out counts why a row is not used: moderator / no code / held / unclear
    (a quote marked Unclear is not clean evidence — the same rule as the audit —
    unless include_unclear is on; 'unclear_counted' then says how many are in)."""
    piece_fgd = et_piece_groups(speaker_map)
    rows, out = [], {"moderator": 0, "no_code": 0, "held": 0, "unclear": 0, "unclear_counted": 0}
    for q in quotes_enriched or []:
        if q.get("role") in ("moderator", "other"):
            out["moderator"] += 1
        elif not q.get("codes"):
            out["no_code"] += 1
        elif q.get("hold") is True:
            out["held"] += 1
        elif q.get("unclear") is True and not include_unclear:
            out["unclear"] += 1
        else:
            if q.get("unclear") is True:
                out["unclear_counted"] += 1
            rows.append(dict(q, et_fgd=_txt(q.get("fgd")) or piece_fgd.get(q.get("chunk_resolved") or "", "")))
    return rows, out


def et_fingerprint(rows):
    """Changes when a quote, its codes or its mapping changes (not when a name is edited)."""
    h = hashlib.sha1()
    for q in sorted(rows or [], key=lambda r: _txt(r.get("id"))):
        h.update(json.dumps([_txt(q.get("id")), list(q.get("codes") or []), _txt(q.get("participant_id")),
                             _txt(q.get("department")), _txt(q.get("et_fgd"))], ensure_ascii=False).encode("utf-8"))
    return h.hexdigest()[:16]


def et_units(rows, min_unit=ET_DEFAULTS["min_unit_quotes"]):
    """Profiles at the most exact level the mapping supports. Pure.
    Returns {uid: {id, level, fgd, department, participant_id, rows,
                   folded_people, folded_departments, thin}}.
    A person profile under min_unit is folded into its department profile, a
    department profile under min_unit into its group profile. A group profile
    under min_unit, and quotes with no known group, stay as 'thin' profiles
    (they can only go to 'not enough evidence')."""
    min_unit = max(1, int(min_unit or 1))
    units = {}

    def unit(level, fgd, dep="", pid=""):
        uid = _et_uid(level, fgd, dep, pid)
        if uid not in units:
            units[uid] = {"id": uid, "level": level, "fgd": fgd, "department": dep, "participant_id": pid,
                          "rows": [], "folded_people": 0, "folded_departments": 0, "thin": False}
        return units[uid]

    for q in rows or []:
        fgd, dep, pid = q.get("et_fgd") or "", _txt(q.get("department")), _txt(q.get("participant_id"))
        if pid:
            u = unit("person", fgd, "", pid)
            if dep:
                u.setdefault("_deps", {})[dep] = u.get("_deps", {}).get(dep, 0) + 1
            u["rows"].append(q)
        elif dep and fgd:
            unit("department", fgd, dep)["rows"].append(q)
        else:
            unit("group", fgd)["rows"].append(q)       # fgd '' = no group known
    for u in units.values():                          # office43: a person's department = the one most of their quotes carry
        deps = u.pop("_deps", None)                   # (ties: alphabetical) — never "whichever row came first"
        if deps:
            u["department"] = sorted(deps.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
    for uid in sorted(u for u in units if units[u]["level"] == "person"):
        u = units[uid]
        if len(u["rows"]) < min_unit:
            wide = unit("department", u["fgd"], u["department"]) if (u["department"] and u["fgd"]) else unit("group", u["fgd"])
            wide["rows"] += u["rows"]
            wide["folded_people"] += 1
            del units[uid]
    for uid in sorted(u for u in units if units[u]["level"] == "department"):
        u = units[uid]
        if len(u["rows"]) < min_unit:
            wide = unit("group", u["fgd"])
            wide["rows"] += u["rows"]
            wide["folded_people"] += u["folded_people"]
            wide["folded_departments"] += 1
            del units[uid]
    for u in units.values():
        u["thin"] = (not u["fgd"]) or len(u["rows"]) < min_unit
        u["rows"].sort(key=_et_row_key)               # office43: same rows in any input order -> same profile
    return units


def _et_row_key(q):
    return (_txt(q.get("id")), _txt(q.get("chunk_resolved") or q.get("chunk_file")), _txt(q.get("timestamp")),
            _txt(q.get("speaker")), _txt(q.get("quote")))


def _et_code_ok(codebook, settings):
    dims = code_dimensions(codebook)
    skip = set((settings or {}).get("skip_dimensions") or [])
    return lambda cid: dims.get(cid, "") not in skip


def _et_counts(rows, ok):
    c = {}
    for q in rows:
        for cid in q.get("codes") or []:
            if ok(cid):
                c[cid] = c.get(cid, 0) + 1
    return c


def _et_cos(a, b):
    # office43: summed in code order, so the result does not depend on the order the rows were read in
    num = math.fsum(a[k] * b.get(k, 0.0) for k in sorted(a))
    da = math.fsum(a[k] * a[k] for k in sorted(a)) ** 0.5
    db = math.fsum(b[k] * b[k] for k in sorted(b)) ** 0.5
    return num / (da * db) if da and db else 0.0


def et_propose(units, codebook=None, settings=None):
    """First proposal, Python only. Pure and deterministic.
    Each profile's code mix is compared with the project average (share of its
    quotes that carry a code, minus the share over all profiles). The two
    profile sets whose difference-from-average is most alike are joined, again
    and again: always down to types_max, then on while the closest pair is at
    least 'join_at' alike and more than types_min are left. A set under
    min_type_quotes goes to 'not enough evidence'.
    Returns {"types": [{"id", "name", "definition", "units": [uid]}], "nee": [uid],
             "steps": [{"alike", "a", "b"}]}  (types: most quotes first)."""
    s = et_settings(settings, codebook=codebook)
    ok = _et_code_ok(codebook, s)
    good = sorted(uid for uid, u in units.items() if not u["thin"])
    nee = sorted(uid for uid, u in units.items() if u["thin"])
    all_rows = [q for uid in good for q in units[uid]["rows"]]
    n_all = len(all_rows)
    avg = {c: n / n_all for c, n in _et_counts(all_rows, ok).items()} if n_all else {}

    def vec(members):
        rows = [q for uid in members for q in units[uid]["rows"]]
        cnt = _et_counts(rows, ok)
        return {c: cnt.get(c, 0) / len(rows) - avg[c] for c in avg} if rows else {}

    sets = [[uid] for uid in good]
    steps = []
    while len(sets) > 1:
        best = None
        vs = [vec(m) for m in sets]
        for i in range(len(sets)):
            for j in range(i + 1, len(sets)):
                sim = round(_et_cos(vs[i], vs[j]), 4)
                cand = (-sim, sets[i], sets[j], i, j)     # office43: equal likeness -> the pair first in profile-id order
                if best is None or cand < best:
                    best = cand
        sim, i, j = -best[0], best[3], best[4]
        if len(sets) <= s["types_max"] and (sim < s["join_at"] or len(sets) <= s["types_min"]):
            break
        steps.append({"alike": round(sim, 2), "a": list(sets[i]), "b": list(sets[j])})
        sets[i] = sorted(sets[i] + sets[j])
        del sets[j]
        sets.sort()
    types = []
    for m in sets:
        if sum(len(units[uid]["rows"]) for uid in m) < s["min_type_quotes"]:
            nee += m
        else:
            types.append(sorted(m))
    types.sort(key=lambda m: (-sum(len(units[uid]["rows"]) for uid in m), m))
    return {"types": [{"id": "T%d" % (i + 1), "name": "", "definition": "", "units": m} for i, m in enumerate(types)],
            "nee": sorted(nee), "steps": steps}


ET_LABEL_MAX = 40


def et_label(defining_names, groups=(), limit=ET_LABEL_MAX):
    """office43. Working label for a type, never longer than `limit`: the two codes that set it apart, each cut
    to a few words, plus the groups when they still fit. Full code names stay in the defining-codes table. Pure."""
    names = [n for n in (defining_names or []) if _txt(n)][:2]
    if not names:
        return "No defining code"
    per = max(8, (limit - 3 * (len(names) - 1)) // len(names))
    label = " + ".join(et_short(n, per) for n in names)
    if len(label) > limit:
        label = label[:limit - 1].rstrip(" +/,") + "…"
    groups = [g for g in (groups or []) if g]
    where = (" (%s%s)" % ("/".join(groups[:3]), "…" if len(groups) > 3 else "")) if groups else ""
    return label + where if len(label + where) <= limit else label


def et_short(name, limit=34):
    """A code's long name cut to a few words for a working label. Pure."""
    s = _txt(name)
    m = re.match(r"^([^:]{1,18}):\s*(.+)$", s)
    if m:                                             # 'Driver: learning, …' -> 'learning, …'; 'Speaking up: whether …' -> 'Speaking up'
        s = m.group(1) if (" " in m.group(1).strip() or len(m.group(1).strip()) >= 8) else m.group(2)
    s = re.sub(r"^(Reaction to|Culture value)\s+", "", s, flags=re.IGNORECASE)
    s = re.split(r"\s+[—–-]\s+|\s*[,(;]", s)[0].strip(" '\"‘’“”")
    if len(s) > limit and " / " in s and len(s.split(" / ")[0]) >= 8:     # office43: 'Coordination / communication …' -> 'Coordination'
        s = s.split(" / ")[0]
    if len(s) > limit:
        head = s[:max(1, limit - 1)]
        if s[len(head):len(head) + 1] not in ("", " ") and " " in head:              # cut fell inside a word: drop the broken word
            head = head.rsplit(" ", 1)[0]
        s = head.rstrip(" /&+-,") + "…"                                              # office43: a cut name says so
    return s[:1].upper() + s[1:] if s else _txt(name)[:limit]


def _et_code_names(codebook):
    out = {}
    if isinstance(codebook, dict):
        for c in codebook.get("codes") or []:
            if isinstance(c, dict) and _txt(c.get("id")):
                out[_txt(c["id"])] = (_txt(c.get("name_en")) or _txt(c["id"]), _txt(c.get("name_mm")))
    return out


def et_unit_label(u, group_labels=None):
    """'Person EXE-P3 (Marketing · EXE)' / 'Department CK Warehouse · TM' / 'Group TM — speakers with no department'."""
    g = u["fgd"] or "?"
    if u["level"] == "person":
        return "Person %s (%s)" % (u["participant_id"], " · ".join(x for x in (u["department"], g) if x))
    if u["level"] == "department":
        return "Department %s · %s" % (u["department"], g)
    return ("Group %s — quotes with no department" % g) if u["fgd"] else "No group known"


def et_describe(plan, units, codebook=None, settings=None):
    """Everything the screen and the saved file show for a plan. Pure.
    Returns {"types": [{id, name, definition, suggested_name, suggested_definition,
                        units: [{id, level, fgd, department, participant_id, n_quotes, folded_people, folded_departments}],
                        base: {n_quotes, n_pieces, groups, n_people_sure, people, levels{level: n}, level_text},
                        defining: [{code, name, n, share, share_rest, pos, neg}],
                        examples: [{id, chunk_file, timestamp, speaker, codes, finding, quote}]}],
             "nee": [{unit…, reason}], "n_used", "n_in_types", "n_nee"}"""
    s = et_settings(settings, codebook=codebook)
    ok = _et_code_ok(codebook, s)
    names = _et_code_names(codebook)
    type_rows = {t["id"]: [q for uid in t["units"] if uid in units for q in units[uid]["rows"]] for t in plan.get("types") or []}
    n_typed = sum(len(r) for r in type_rows.values())
    tot = {}
    for rows in type_rows.values():
        for c, n in _et_counts(rows, ok).items():
            tot[c] = tot.get(c, 0) + n
    out_types = []
    for t in plan.get("types") or []:
        rows = type_rows[t["id"]]
        n = len(rows)
        cnt = _et_counts(rows, ok)
        rest_n = n_typed - n
        cand = []
        for c, k in cnt.items():
            share = k / n if n else 0.0
            share_rest = ((tot[c] - k) / rest_n) if rest_n else 0.0
            if k >= 3 and (share > share_rest or not rest_n):
                cand.append((share - share_rest, k, c, share, share_rest))
        cand.sort(key=lambda x: (-x[0], -x[1], x[2]))
        defining = []
        for _d, k, c, share, share_rest in cand[:s["n_defining"]]:
            sent = [_txt(q.get("sentiment")).lower() for q in rows if c in (q.get("codes") or [])]
            defining.append({"code": c, "name": names.get(c, (c, ""))[0], "name_mm": names.get(c, (c, ""))[1], "n": k,
                             "share": round(share, 3), "share_rest": round(share_rest, 3),
                             "pos": sum(1 for x in sent if x in ("pos", "positive", "+")),
                             "neg": sum(1 for x in sent if x in ("neg", "negative", "-"))})
        members = [units[uid] for uid in t["units"] if uid in units]
        levels = {lv: sum(1 for u in members if u["level"] == lv) for lv in ET_LEVELS}
        people = sorted({_txt(q.get("participant_id")) for q in rows if _txt(q.get("participant_id"))})
        groups = sorted({q.get("et_fgd") for q in rows if q.get("et_fgd")})
        pieces = {q.get("chunk_resolved") or _txt(q.get("chunk_file")) or _txt(q.get("source")) for q in rows}
        level_text = ", ".join("%d %s-level" % (levels[lv], lv) for lv in ET_LEVELS if levels[lv]) or "no profile"
        # example quotes: one per defining code first, then fill; never more than 2 from one profile
        examples, used, per_unit = [], set(), {}
        row_unit = {id(q): uid for uid in t["units"] if uid in units for q in units[uid]["rows"]}

        def fit(q):
            return bool(_txt(q.get("timestamp")) or q.get("time_found")) and len(_txt(q.get("quote"))) >= 40

        def take(q):
            uid = row_unit.get(id(q))
            if _txt(q.get("id")) in used or per_unit.get(uid, 0) >= 2 or not fit(q):
                return False
            used.add(_txt(q.get("id")))
            per_unit[uid] = per_unit.get(uid, 0) + 1
            examples.append({"id": _txt(q.get("id")), "chunk_file": q.get("chunk_resolved") or _txt(q.get("chunk_file")),
                             "timestamp": _txt(q.get("timestamp")) or q.get("time_found") or "",
                             "speaker": _txt(q.get("speaker")), "codes": list(q.get("codes") or []),
                             "finding": _txt(q.get("finding")), "quote": _txt(q.get("quote"))})
            return True

        def rank(q):
            top = [d["code"] for d in defining]
            return (-sum(1 for c in (q.get("codes") or []) if c in top), -min(len(_txt(q.get("quote"))), 400), _txt(q.get("id")))

        for d in defining:
            if len(examples) >= s["n_examples"]:
                break
            for q in sorted((q for q in rows if d["code"] in (q.get("codes") or [])), key=rank):
                if take(q):
                    break
        for q in sorted(rows, key=rank):
            if len(examples) >= s["n_examples"]:
                break
            take(q)
        sug_name = et_label([d["name"] for d in defining], groups)
        sug_def = ("Statements that, more than the other types, are about: %s. Rests on %s; %d coded quote(s) in %d piece(s)%s."
                   % ("; ".join(et_short(d["name"], 60) for d in defining) or "—", level_text, n, len(pieces),
                      (", %d person(s) sure" % len(people)) if people else ", no person is sure"))
        out_types.append({"id": t["id"], "name": _txt(t.get("name")), "definition": _txt(t.get("definition")),
                          "suggested_name": sug_name, "suggested_definition": sug_def,
                          "units": [{"id": u["id"], "level": u["level"], "fgd": u["fgd"], "department": u["department"],
                                     "participant_id": u["participant_id"], "n_quotes": len(u["rows"]),
                                     "folded_people": u["folded_people"], "folded_departments": u["folded_departments"]}
                                    for u in members],
                          "base": {"n_quotes": n, "n_pieces": len(pieces), "groups": groups, "n_people_sure": len(people),
                                   "people": people, "levels": levels, "level_text": level_text},
                          "defining": defining, "examples": examples})
    nee = []
    for uid in plan.get("nee") or []:
        u = units.get(uid)
        if not u:
            continue
        reason = ("no group known" if not u["fgd"] else
                  ("under %d quotes" % s["min_unit_quotes"]) if len(u["rows"]) < s["min_unit_quotes"] else
                  "set aside (type too thin, or dropped by the researcher)")
        nee.append({"id": uid, "level": u["level"], "fgd": u["fgd"], "department": u["department"],
                    "participant_id": u["participant_id"], "n_quotes": len(u["rows"]), "reason": reason})
    n_nee = sum(x["n_quotes"] for x in nee)
    seen = {}                                          # office43: two types never share one working label
    for t in out_types:
        seen.setdefault(t["suggested_name"], []).append(t)
    for same in seen.values():
        if len(same) > 1:
            for t in same:
                t["suggested_name"] = (t["suggested_name"][:ET_LABEL_MAX - len(t["id"]) - 3].rstrip() + " · " + t["id"])
    return {"types": out_types, "nee": nee, "n_used": n_typed + n_nee, "n_in_types": n_typed, "n_nee": n_nee}


def et_nee_rule(settings, mm=False):
    """office43. The rule that puts a profile under 'not enough evidence', in words, with this project's numbers. Pure."""
    a, b = int(settings["min_unit_quotes"]), int(settings["min_type_quotes"])
    if mm:
        return ("စည်းမျဉ်း: (၁) အဖွဲ့ မသိတဲ့ quote တွေ; (၂) အဖွဲ့အဆင့်မှာတောင် quote %d ခုအောက်ပဲရှိတဲ့ profile; "
                "(၃) ပေါင်းပြီးတဲ့နောက် quote %d ခုအောက်ပဲရှိတဲ့ အမျိုးအစားရဲ့ profile တွေ; (၄) သုတေသီက ဖယ်လိုက်တဲ့ အမျိုးအစား။" % (a, b))
    return ("Rule: (1) quotes whose group is not known; (2) a profile with fewer than %d quotes even at group level; "
            "(3) the profiles of a type that ends with fewer than %d quotes after joining; (4) a type the researcher drops." % (a, b))


# --- researcher edits (pure: each returns a NEW plan) ---------------------------------------
def _et_copy(plan):
    return {"types": [dict(t, units=list(t["units"])) for t in plan.get("types") or []],
            "nee": list(plan.get("nee") or []), "steps": list(plan.get("steps") or [])}


def et_rename(plan, type_id, name=None, definition=None):
    p = _et_copy(plan)
    for t in p["types"]:
        if t["id"] == type_id:
            if name is not None:
                t["name"] = _txt(name)
            if definition is not None:
                t["definition"] = _txt(definition)
    return p


def et_merge(plan, src_id, dst_id):
    """Put every profile of type src into type dst (dst keeps its name)."""
    p = _et_copy(plan)
    src = next((t for t in p["types"] if t["id"] == src_id), None)
    dst = next((t for t in p["types"] if t["id"] == dst_id), None)
    if src is None or dst is None or src is dst:
        return p
    dst["units"] = sorted(set(dst["units"]) | set(src["units"]))
    p["types"] = [t for t in p["types"] if t is not src]
    return p


def et_drop(plan, type_id):
    """Take a type out: its profiles go to 'not enough evidence'."""
    p = _et_copy(plan)
    src = next((t for t in p["types"] if t["id"] == type_id), None)
    if src is None:
        return p
    p["nee"] = sorted(set(p["nee"]) | set(src["units"]))
    p["types"] = [t for t in p["types"] if t is not src]
    return p


# --- save / read back ----------------------------------------------------------------------------
def clean_personas(raw):
    """notes/personas.json as a dict, or None when it is not that file."""
    if not isinstance(raw, dict) or not isinstance(raw.get("types"), list):
        return None
    types = []
    for t in raw["types"]:
        if not isinstance(t, dict) or not _txt(t.get("id")):
            continue
        us = [(_txt(u.get("id")) if isinstance(u, dict) else _txt(u)) for u in (t.get("units") or [])]
        types.append(dict(t, id=_txt(t["id"]), name=_txt(t.get("name")), definition=_txt(t.get("definition")),
                          units=[u for u in us if u]))
    out = dict(raw, types=types)
    out["not_enough_evidence"] = [x for x in (raw.get("not_enough_evidence") or []) if isinstance(x, dict) and _txt(x.get("id"))]
    out["revision"] = _int_or_none(raw.get("revision")) or 0
    out["history"] = [h for h in (raw.get("history") or []) if isinstance(h, dict)]
    return out


def load_personas(store):
    """(data or None, state) — state 'ok' | 'missing' | 'damaged'. Read-only."""
    raw, state = read_json(store, PERSONAS_FILE)
    clean = clean_personas(raw) if state == "ok" else None
    if state == "ok" and clean is None:
        return None, "damaged"
    return clean, state


def et_plan_from_saved(saved, units):
    """The saved grouping laid over today's profiles. Pure.
    Returns (plan, notes): notes = {"gone": [uid saved but no longer a profile],
    "new": [uid that is a profile now but was not in the saved file]} — new ones
    are put in 'not enough evidence' until the researcher works the types out again."""
    plan = {"types": [], "nee": [], "steps": []}
    seen, gone = set(), []
    for t in (saved or {}).get("types") or []:
        keep = [u for u in t["units"] if u in units and u not in seen]
        gone += [u for u in t["units"] if u not in units]
        seen.update(keep)
        if keep:
            plan["types"].append({"id": t["id"], "name": t["name"], "definition": t["definition"], "units": keep})
    for x in (saved or {}).get("not_enough_evidence") or []:
        uid = _txt(x.get("id"))
        if uid in units and uid not in seen:
            plan["nee"].append(uid)
            seen.add(uid)
        elif uid not in units:
            gone.append(uid)
    new = sorted(u for u in units if u not in seen)
    plan["nee"] = sorted(set(plan["nee"]) | set(new))
    return plan, {"gone": sorted(set(gone)), "new": new}


def et_carry_names(new_plan, old_plan):
    """After 'work out again': a type whose set of profiles is the same as before keeps its name and definition."""
    old = {tuple(sorted(t["units"])): t for t in (old_plan or {}).get("types") or []}
    p = _et_copy(new_plan)
    for t in p["types"]:
        o = old.get(tuple(sorted(t["units"])))
        if o:
            t["name"], t["definition"] = _txt(o.get("name")), _txt(o.get("definition"))
    return p


def et_file(plan, desc, settings, fingerprint, left_out, n_coded, prev=None, now=""):
    """The dict written to notes/personas.json. Pure. Names are the researcher's;
    where a name was left empty the suggested working label is saved and marked."""
    prev = prev if isinstance(prev, dict) else {}
    rev = (_int_or_none(prev.get("revision")) or 0) + 1
    types = []
    for t in desc["types"]:
        types.append({
            "id": t["id"], "name": t["name"] or t["suggested_name"], "name_by": "researcher" if t["name"] else "suggested",
            "definition": t["definition"] or t["suggested_definition"],
            "definition_by": "researcher" if t["definition"] else "suggested",
            "rests_on": t["base"]["level_text"], "units": t["units"],
            "member_participant_ids": t["base"]["people"],
            "base": {k: t["base"][k] for k in ("n_quotes", "n_pieces", "groups", "n_people_sure", "levels")},
            "defining_codes": [{k: d[k] for k in ("code", "n", "share", "share_rest", "pos", "neg")} for d in t["defining"]],
            "evidence_quote_ids": [e["id"] for e in t["examples"]]})
    hist = list(prev.get("history") or [])
    if prev.get("revision"):
        hist.append({"revision": prev.get("revision"), "saved_at": _txt(prev.get("saved_at")),
                     "types": [{"id": _txt(t.get("id")), "name": _txt(t.get("name")),
                                "n_quotes": (t.get("base") or {}).get("n_quotes")} for t in prev.get("types") or [] if isinstance(t, dict)]})
    return {"version": 1, "contract": ET_CONTRACT, "revision": rev, "saved_at": now,
            "method": {"made_by": "Python counts, no AI",
                       "unit": "a type is a pattern of statements, not a head count; people are counted only where the speaker mapping is sure",
                       "steps": "profiles at person / department / group level (thin ones folded into the wider level); "
                                "profiles with a like code mix joined; thin sets set aside as not enough evidence; "
                                "names and definitions by the researcher",
                       "settings": dict(settings)},
            "inputs": {"fingerprint": fingerprint, "n_coded_quotes": n_coded, "n_used": desc["n_used"],
                       "n_in_types": desc["n_in_types"], "n_not_enough_evidence": desc["n_nee"], "left_out": dict(left_out)},
            "types": types, "not_enough_evidence": desc["nee"], "history": hist[-ET_HISTORY_MAX:]}


def et_check_line(desc, rows, settings):
    """office52 (SM.Consultant). One line that lets a reader check the overview by eye: the type
    sizes in the order shown, plus the 'not enough evidence' quotes, must add up
    to the quotes used. key = first 8 hex of sha256 over the sorted quote ids and
    the settings used — the same data and settings always give the same key; a
    different quote set or setting gives another. Pure: reads and writes nothing.
    Returns {sizes, nee, total, sum, ok, key, text}."""
    desc = desc if isinstance(desc, dict) else {}
    sizes = [int(((t.get("base") or {}).get("n_quotes")) or 0) for t in (desc.get("types") or [])]
    nee, total = int(desc.get("n_nee") or 0), int(desc.get("n_used") or 0)
    ids = sorted(_txt(q.get("id")) for q in (rows or []))
    blob = json.dumps({"ids": ids, "settings": settings if isinstance(settings, dict) else {}},
                      ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    key = hashlib.sha256(blob.encode("utf-8")).hexdigest()[:8]
    added = sum(sizes) + nee
    text = "Check: %s = %d \u00b7 key %s" % (
        " + ".join(["%d" % n for n in sizes] + ["%d (not enough evidence)" % nee]), total, key)
    return {"sizes": sizes, "nee": nee, "total": total, "sum": added, "ok": added == total and len(ids) == total,
            "key": key, "text": text}


def employee_types(store, quotes, codebook=None, pieces=None, turns_of=None, settings=None):
    """One call for other parts (report builder, tests): the saved types laid over
    today's data when a file is saved, else a fresh proposal. Read-only.
    Returns {state, saved, settings, plan, notes, desc, units, fingerprint, left_out, n_coded, bundle}."""
    b = read_bundle(store, list(quotes or []), codebook, pieces=pieces, turns_of=turns_of)
    saved, state = load_personas(store)
    s = et_settings(settings if settings is not None else ((saved or {}).get("method") or {}).get("settings"),
                    b["config"], codebook)
    rows, left = et_usable(b["quotes"], b["speaker_map"], s["include_unclear"])
    units = et_units(rows, s["min_unit_quotes"])
    if saved and settings is None:
        plan, notes = et_plan_from_saved(saved, units)
    else:
        plan, notes = et_propose(units, codebook, s), {"gone": [], "new": []}
    return {"state": state, "saved": saved, "settings": s, "plan": plan, "notes": notes,
            "desc": et_describe(plan, units, codebook, s), "units": units, "fingerprint": et_fingerprint(rows),
            "left_out": left, "n_coded": len(quotes or []), "bundle": b}


# --- the screen ----------------------------------------------------------------------------------
_ET_CSS = """<style>
.rfp-et-card{border:1px solid #cfe3d6;border-left:5px solid #185c37;border-radius:4px;background:#f7fbf8;
  padding:8px 12px;margin:14px 0 6px 0;font-size:13.5px;color:#1c1c1c;white-space:normal;overflow-wrap:anywhere}
.rfp-et-card b{color:#185c37}
.rfp-et-card small{display:block;color:#555;font-size:12.5px;margin-top:2px}
table.rfp-grid.rfp-et th{background:#185c37;color:#fff;border-color:#185c37}
table.rfp-grid.rfp-et td.n{text-align:right;white-space:nowrap}
table.rfp-grid.rfp-et td.q{font-size:13px;line-height:1.6}
</style>"""


def _et_table(st, head, rows, widths=None):
    cols = ""
    if widths:
        cols = "<colgroup>" + "".join('<col style="width:%s">' % w for w in widths) + "</colgroup>"
    st.markdown('<table class="rfp-grid rfp-full rfp-et">' + cols + "<tr>" + "".join("<th>%s</th>" % _esc(h) for h in head) + "</tr>"
                + "".join("<tr>" + "".join(c if c.startswith("<td") else "<td>%s</td>" % c for c in r) + "</tr>" for r in rows)
                + "</table>", unsafe_allow_html=True)


def _et_level_word(level, L):
    return {"person": L("person (sure)", "လူ (သေချာ)"), "department": L("department", "ဌာန"),
            "group": L("group", "အဖွဲ့")}.get(level, level)


def render_employee_types(store, L, quotes, codebook=None, pieces=None, read_piece=None, key="rfp_et"):
    """3.3 Coding · Personas sheet, top part: employee types worked out from the
    findings. Python only. Nothing is written until 'Save employee types'."""
    st = _st()
    st.markdown(_CSS + _ET_CSS, unsafe_allow_html=True)
    st.subheader(L("Employee types — worked out from the findings", "ဝန်ထမ်းအမျိုးအစားများ — တွေ့ရှိချက်ကနေ ခွဲထုတ်ထားတာ"))
    st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
        "A type here is a pattern of statements, not a head count. It is built in Python from the saved coded quotes, the speaker mapping "
        "and the codebook — no AI, no list of personas handed in. You name each type. Nothing is saved until you press Save.",
        "ဒီမှာ အမျိုးအစားဆိုတာ ပြောတဲ့စကားတွေရဲ့ ပုံစံပါ၊ လူဦးရေ မဟုတ်ဘူး။ သိမ်းထားတဲ့ code တပ် quote၊ speaker တွဲချက်နဲ့ codebook ကနေ "
        "Python နဲ့ တည်ဆောက်တာ — AI မပါ၊ ကြိုပေးထားတဲ့ persona စာရင်း မပါ။ အမျိုးအစားတစ်ခုစီကို ကိုယ်တိုင် နာမည်တပ်ပါ။ Save မနှိပ်မချင်း ဘာမှ မသိမ်းဘူး။")),
        unsafe_allow_html=True)
    _flash_show(st, key + "_flash")
    turns_of = (lambda p: piece_turns(read_piece(p), p)) if read_piece else None
    b = read_bundle(store, list(quotes or []), codebook, pieces=pieces, turns_of=turns_of)
    saved, state = load_personas(store)
    damaged = _bad(st, L, PERSONAS_FILE, state)
    ss = st.session_state
    work = ss.get(key + "_work")

    def fresh(settings, origin):
        s = et_settings(settings, b["config"], codebook)
        rows, left = et_usable(b["quotes"], b["speaker_map"], s["include_unclear"])
        units = et_units(rows, s["min_unit_quotes"])
        if origin == "saved":
            plan, notes = et_plan_from_saved(saved, units)
        else:
            plan, notes = et_propose(units, codebook, s), {"gone": [], "new": []}
        return {"settings": s, "plan": plan, "notes": notes, "origin": origin, "dirty": False,
                "fp": et_fingerprint(rows), "rev": (saved or {}).get("revision", 0), "nonce": int((work or {}).get("nonce", 0)) + 1}

    def current(settings):
        rows, left = et_usable(b["quotes"], b["speaker_map"], settings["include_unclear"])
        return rows, left, et_units(rows, settings["min_unit_quotes"])

    if work:
        rows, left, units = current(work["settings"])
        if work["fp"] != et_fingerprint(rows) or work["rev"] != (saved or {}).get("revision", 0):
            work = None                                   # the data (or the saved file) changed under the working copy
    if not work:
        if saved and saved["types"]:
            work = fresh(((saved.get("method") or {}).get("settings")), "saved")
        else:
            work = fresh(None, "proposal")
        ss[key + "_work"] = work
        rows, left, units = current(work["settings"])
    s, plan, nonce = work["settings"], work["plan"], work["nonce"]

    # names / definitions typed on the last run are part of the plan
    for t in plan["types"]:
        for fld in ("name", "definition"):
            wk = "%s_%s_%s_%d" % (key, fld, t["id"], nonce)
            if wk in ss and _txt(ss[wk]) != _txt(t.get(fld)):
                t[fld] = _txt(ss[wk])
                work["dirty"] = True
    desc = et_describe(plan, units, codebook, s)
    base = b["base"]

    # --- status + base ---
    if work["origin"] == "saved":
        status = L("Showing the SAVED types (revision %d, saved %s)." % (saved.get("revision", 0), _txt(saved.get("saved_at")) or "—"),
                   "သိမ်းထားတဲ့ အမျိုးအစားတွေကို ပြနေတယ် (revision %d၊ သိမ်းချိန် %s)။" % (saved.get("revision", 0), _txt(saved.get("saved_at")) or "—"))
    else:
        status = L("Showing a PROPOSAL worked out just now from the findings — not saved yet.",
                   "တွေ့ရှိချက်ကနေ အခုပဲ တွက်ထုတ်ထားတဲ့ အဆိုပြုချက်ကို ပြနေတယ် — မသိမ်းရသေးဘူး။")
    if work["dirty"]:
        status += " " + L("You have changes that are not saved.", "မသိမ်းရသေးတဲ့ ပြင်ဆင်ချက် ရှိတယ်။")
    st.markdown('<div class="%s">%s</div>' % ("rfp-stale" if work["dirty"] or work["origin"] != "saved" else "rfp-rev", _esc(status)),
                unsafe_allow_html=True)
    if work["notes"]["new"] or work["notes"]["gone"]:
        st.markdown('<div class="rfp-warn">%s</div>' % _esc(L(
            "The coded quotes or the speaker mapping changed since these types were saved: %d profile(s) are new (kept under “not enough evidence” for now) "
            "and %d saved profile(s) no longer exist. Press “Work out the types again” to regroup; a type whose profiles stay the same keeps its name."
            % (len(work["notes"]["new"]), len(work["notes"]["gone"])),
            "ဒီအမျိုးအစားတွေ သိမ်းပြီးနောက် code တပ် quote သို့မဟုတ် speaker တွဲချက် ပြောင်းသွားတယ်: profile အသစ် %d ခု (လောလောဆယ် “သက်သေ မလုံလောက်” အောက်မှာ) "
            "နဲ့ မရှိတော့တဲ့ profile %d ခု။ “အမျိုးအစားတွေ ပြန်တွက်” ကို နှိပ်ပါ; profile မပြောင်းတဲ့ အမျိုးအစားက နာမည် ဆက်ရှိမယ်။"
            % (len(work["notes"]["new"]), len(work["notes"]["gone"])))), unsafe_allow_html=True)
    n_person = sum(1 for q in rows if _txt(q.get("participant_id")))
    n_dept = sum(1 for q in rows if _txt(q.get("department")))
    st.markdown('<div class="rfp-base">%s</div>' % _esc(L(
        "Base: %d of %d coded quotes are used (in types %d · not enough evidence %d). Left out: moderator %d · held %d · marked Unclear %d · no code %d. "
        "Of the used quotes, a sure person is known for %d and a department for %d — so most types rest on group or department level, and people are counted only where sure (%s)."
        % (desc["n_used"], len(quotes or []), desc["n_in_types"], desc["n_nee"], left["moderator"], left["held"], left["unclear"], left["no_code"],
           n_person, n_dept, base_text(base)),
        "အခြေခံ: code တပ် quote %d ခုအနက် %d ခု သုံးထားတယ် (အမျိုးအစားထဲ %d · သက်သေ မလုံလောက် %d)။ မသုံးတာ: moderator %d · ဆိုင်းထား %d · Unclear မှတ်ထား %d · code မပါ %d။ "
        "သုံးထားတဲ့ quote တွေထဲ လူသေချာတာ %d ခု၊ ဌာနသိတာ %d ခု — ဒါကြောင့် အမျိုးအစားအများစုက အဖွဲ့ သို့မဟုတ် ဌာနအဆင့်ပေါ် မူတည်တယ်၊ လူကို သေချာမှပဲ ရေတယ် (%s)။"
        % (len(quotes or []), desc["n_used"], desc["n_in_types"], desc["n_nee"], left["moderator"], left["held"], left["unclear"], left["no_code"],
           n_person, n_dept, base_text(base)))), unsafe_allow_html=True)

    # --- method + settings ---
    dims = dimension_ids(codebook)
    with st.expander(L("How the types are worked out — and the settings", "အမျိုးအစားတွေကို ဘယ်လို တွက်ထုတ်လဲ — သတ်မှတ်ချက်များ"), expanded=False):
        st.markdown('<div class="rfp-line">%s</div>' % _esc(L(
            "1) Each coded quote goes into one profile at the most exact level the speaker mapping supports: a sure person, else the department, else the group. "
            "2) A profile with fewer quotes than the minimum is folded into the wider level; it is never guessed into a person. "
            "3) For each profile the app counts what share of its quotes carries each code and compares it with the average of all profiles. "
            "4) The two sets of profiles that differ from the average in the most similar way are joined, again and again, until the number of types is inside the range and the closest pair is less alike than the join level. "
            "5) A set with fewer quotes than the type minimum goes to “not enough evidence”. 6) The defining codes of a type are the codes it talks about more than the other types.",
            "၁) Code တပ် quote တစ်ခုစီကို speaker တွဲချက်က ထောက်ခံနိုင်တဲ့ အတိကျဆုံးအဆင့်မှာ profile တစ်ခုထဲ ထည့်တယ်: လူသေချာရင် လူ၊ မဟုတ်ရင် ဌာန၊ မဟုတ်ရင် အဖွဲ့။ "
            "၂) အနည်းဆုံးထက် quote နည်းတဲ့ profile ကို ပိုကျယ်တဲ့အဆင့်ထဲ ပေါင်းတယ်; လူကို ဘယ်တော့မှ မခန့်မှန်းဘူး။ "
            "၃) Profile တစ်ခုစီမှာ code တစ်ခုစီပါတဲ့ quote ရာခိုင်နှုန်းကို ရေပြီး profile အားလုံးရဲ့ ပျမ်းမျှနဲ့ ယှဉ်တယ်။ "
            "၄) ပျမ်းမျှနဲ့ ကွာပုံ အတူဆုံး profile အစု နှစ်ခုကို ထပ်ခါထပ်ခါ ပေါင်းတယ် — အမျိုးအစားအရေအတွက် သတ်မှတ်ဘောင်ထဲရောက်ပြီး အနီးဆုံးအတွဲက ပေါင်းအဆင့်အောက် ရောက်တဲ့အထိ။ "
            "၅) အမျိုးအစားအနည်းဆုံးထက် quote နည်းတဲ့ အစုကို “သက်သေ မလုံလောက်” ထဲ ထားတယ်။ ၆) အမျိုးအစားရဲ့ သတ်မှတ် code ဆိုတာ တခြားအမျိုးအစားတွေထက် ပိုပြောတဲ့ code တွေ။")),
            unsafe_allow_html=True)
        c1, c2, c3 = st.columns(3)
        n_unit = c1.number_input(L("Minimum quotes for a profile", "Profile တစ်ခုအတွက် အနည်းဆုံး quote"), 1, 500, int(s["min_unit_quotes"]), key="%s_s_unit_%d" % (key, nonce))
        n_type = c2.number_input(L("Minimum quotes for a type", "အမျိုးအစားတစ်ခုအတွက် အနည်းဆုံး quote"), 1, 2000, int(s["min_type_quotes"]), key="%s_s_type_%d" % (key, nonce))
        join = c3.number_input(L("Join level (−1 to 1; higher = more types)", "ပေါင်းအဆင့် (−1 မှ 1; မြင့်ရင် အမျိုးအစား ပိုများ)"), -1.0, 1.0, float(s["join_at"]), 0.05, key="%s_s_join_%d" % (key, nonce))
        c4, c5, c6 = st.columns(3)
        t_lo = c4.number_input(L("Types — fewest", "အမျိုးအစား — အနည်းဆုံး"), 1, 20, int(s["types_min"]), key="%s_s_lo_%d" % (key, nonce))
        t_hi = c5.number_input(L("Types — most", "အမျိုးအစား — အများဆုံး"), 1, 20, int(s["types_max"]), key="%s_s_hi_%d" % (key, nonce))
        skip = c6.multiselect(L("Dimensions NOT used to tell types apart", "အမျိုးအစားခွဲရာမှာ မသုံးတဲ့ dimension"), dims,
                              default=[d for d in s["skip_dimensions"] if d in dims], key="%s_s_skip_%d" % (key, nonce))
        unclear = st.checkbox(L("Also count quotes marked Unclear (%d) — off by default: an unclear quote is not clean evidence"
                                % (left["unclear"] + left["unclear_counted"]),
                                "Unclear မှတ်ထားတဲ့ quote (%d) ကိုပါ ရေမယ် — ပုံမှန် ပိတ်ထားတယ်: မရှင်းတဲ့ quote က သန့်ရှင်းတဲ့ သက်သေ မဟုတ်ဘူး"
                                % (left["unclear"] + left["unclear_counted"])),
                              value=bool(s["include_unclear"]), key="%s_s_unc_%d" % (key, nonce))
        if plan.get("steps"):
            ulab = lambda uid: et_unit_label(units[uid]) if uid in units else uid
            st.markdown('<div class="rfp-note">%s</div>' % _esc(L("Joins made, in order (alike: 1 = same mix, 0 = unrelated):",
                                                              "ပေါင်းခဲ့တဲ့ အစဉ် (တူညီမှု: 1 = အတူတူ၊ 0 = မဆိုင်):")), unsafe_allow_html=True)
            _et_table(st, [L("Alike", "တူညီမှု"), L("Joined", "ပေါင်းခဲ့တာ"), L("with", "နဲ့")],
                      [['<td class="n">%.2f</td>' % x["alike"], _esc("; ".join(ulab(u) for u in x["a"])), _esc("; ".join(ulab(u) for u in x["b"]))]
                       for x in plan["steps"]], ["12%", "44%", "44%"])
        if st.button(L("Work out the types again from the findings", "တွေ့ရှိချက်ကနေ အမျိုးအစားတွေ ပြန်တွက်"), key="%s_again_%d" % (key, nonce)):
            new = fresh({"min_unit_quotes": n_unit, "min_type_quotes": n_type, "join_at": join, "types_min": t_lo, "types_max": t_hi,
                         "skip_dimensions": list(skip), "include_unclear": bool(unclear)}, "proposal")
            new["plan"] = et_carry_names(new["plan"], plan)
            new["dirty"] = True
            ss[key + "_work"] = new
            st.rerun()

    # --- overview ---
    names = {t["id"]: (t["name"] or t["suggested_name"]) for t in desc["types"]}
    if not desc["types"]:
        st.markdown('<div class="rfp-warn">%s</div>' % _esc(L(
            "No type has enough evidence with these settings. Nothing is forced: see “not enough evidence” below.",
            "ဒီသတ်မှတ်ချက်နဲ့ သက်သေလုံလောက်တဲ့ အမျိုးအစား မရှိဘူး။ ဘာမှ အတင်း မခွဲဘူး: အောက်က “သက်သေ မလုံလောက်” ကို ကြည့်ပါ။")), unsafe_allow_html=True)
    else:
        if not (s["types_min"] <= len(desc["types"]) <= s["types_max"]):
            st.markdown('<div class="rfp-warn">%s</div>' % _esc(L(
                "%d type(s) — outside the project's range of %d–%d. The data does not support more without guessing."
                % (len(desc["types"]), s["types_min"], s["types_max"]),
                "အမျိုးအစား %d ခု — project ရဲ့ ဘောင် %d–%d အပြင်မှာ။ ခန့်မှန်းမပါဘဲ ဒီထက်ပို ခွဲဖို့ ဒေတာက မထောက်ခံဘူး။"
                % (len(desc["types"]), s["types_min"], s["types_max"]))), unsafe_allow_html=True)
        _et_table(st, [L("Type", "အမျိုးအစား"), L("Rests on", "မူတည်တဲ့အဆင့်"), L("Quotes", "Quote"), L("Pieces", "အပိုင်း"),
                       L("Groups", "အဖွဲ့"), L("People (sure)", "လူ (သေချာ)"), L("Defining codes", "သတ်မှတ် code")],
                  [[_esc(names[t["id"]]) + ("" if t["name"] else " <i>(%s)</i>" % _esc(L("working label", "ယာယီအမည်"))),
                    _esc(t["base"]["level_text"]), '<td class="n">%d</td>' % t["base"]["n_quotes"], '<td class="n">%d</td>' % t["base"]["n_pieces"],
                    _esc(", ".join(t["base"]["groups"])), '<td class="n">%d</td>' % t["base"]["n_people_sure"],
                    _esc("; ".join("%s (%d)" % (et_short(d["name"]), d["n"]) for d in t["defining"]) or "—")] for t in desc["types"]]
                  + [["<i>%s</i>" % _esc(L("Not enough evidence (in no type)", "သက်သေ မလုံလောက် (ဘယ်အမျိုးအစားထဲမှ မပါ)")),
                      _esc(L("%d profile(s)" % len(desc["nee"]), "profile %d ခု" % len(desc["nee"]))), '<td class="n">%d</td>' % desc["n_nee"],
                      '<td class="n">—</td>', "—", '<td class="n">—</td>', _esc(L("see the rule below the types", "အမျိုးအစားတွေအောက်က စည်းမျဉ်းကို ကြည့်ပါ"))]],
                  ["23%", "14%", "9%", "8%", "10%", "8%", "28%"])
    # office52 (SM.Consultant): check line — sizes as shown + not enough evidence = quotes used, with a key for this data + settings
    chk = et_check_line(desc, rows, s)
    st.markdown('<div class="%s" style="font-variant-numeric:tabular-nums">%s</div>' % (
        "rfp-note" if chk["ok"] else "rfp-warn",
        _esc(chk["text"] + ("" if chk["ok"] else " \u2014 " + L(
            "the parts add up to %d over %d quote row(s): do not use these numbers, tell the developer" % (chk["sum"], len(rows)),
            "\u1021\u1005\u102d\u1010\u103a\u1021\u1015\u102d\u102f\u1004\u103a\u1038\u1010\u103d\u1031 \u1015\u1031\u102b\u1004\u103a\u1038\u101c\u1012\u103a %d (quote row %d) \u2014 \u1012\u102e\u1002\u100f\u1014\u103a\u1038\u1010\u103d\u1031 \u1019\u101e\u102f\u1036\u1038\u1015\u102b\u1014\u1032\u1037" % (chk["sum"], len(rows))))),
    ), unsafe_allow_html=True)

    # --- one block per type ---
    for t in desc["types"]:
        st.markdown('<div class="rfp-et-card"><b>%s</b> — %s<small>%s</small></div>' % (
            _esc(t["id"]), _esc(names[t["id"]]),
            _esc(L("Base: %d coded quote(s) · %d piece(s) · group(s) %s · %d person(s) sure · rests on %s"
                   % (t["base"]["n_quotes"], t["base"]["n_pieces"], ", ".join(t["base"]["groups"]) or "—", t["base"]["n_people_sure"], t["base"]["level_text"]),
                   "အခြေခံ: code တပ် quote %d ခု · အပိုင်း %d ခု · အဖွဲ့ %s · လူသေချာ %d ယောက် · မူတည်တဲ့အဆင့် %s"
                   % (t["base"]["n_quotes"], t["base"]["n_pieces"], ", ".join(t["base"]["groups"]) or "—", t["base"]["n_people_sure"], t["base"]["level_text"])))),
            unsafe_allow_html=True)
        c1, c2 = st.columns([1, 2])
        c1.text_input(L("Name — yours to give", "နာမည် — ကိုယ်တိုင်တပ်ရန်"), value=t["name"], placeholder=t["suggested_name"],
                      key="%s_name_%s_%d" % (key, t["id"], nonce),
                      help=L("Left empty, the working label built from the defining codes is used and marked as suggested.",
                             "အလွတ်ထားရင် သတ်မှတ် code တွေကနေ ဆောက်ထားတဲ့ ယာယီအမည်ကို သုံးပြီး 'suggested' လို့ မှတ်မယ်။"))
        c2.text_area(L("Definition — in your words", "အဓိပ္ပာယ် — ကိုယ့်စကားနဲ့"), value=t["definition"], placeholder=t["suggested_definition"],
                     height=80, key="%s_definition_%s_%d" % (key, t["id"], nonce))
        _et_table(st, [L("Defining code", "သတ်မှတ် code"), L("Quotes", "Quote"), L("Share here", "ဒီမှာ ရာခိုင်နှုန်း"),
                       L("Other types", "တခြားအမျိုးအစား"), L("+ / −", "+ / −")],
                  [[_esc(L(d["name"], d["name_mm"] or d["name"])) + " <small>(%s)</small>" % _esc(d["code"]), '<td class="n">%d</td>' % d["n"],
                    '<td class="n">%.0f%%</td>' % (100 * d["share"]), '<td class="n">%.0f%%</td>' % (100 * d["share_rest"]),
                    '<td class="n">%s</td>' % (("+%d / −%d" % (d["pos"], d["neg"])) if (d["pos"] or d["neg"]) else "—")] for d in t["defining"]]
                  or [[_esc(L("No code stands out for this type.", "ဒီအမျိုးအစားအတွက် ထင်ရှားတဲ့ code မရှိဘူး။")), "", "", "", ""]],
                  ["52%", "10%", "13%", "13%", "12%"])
        with st.expander(L("Profiles in this type (%d) and example quotes (%d)" % (len(t["units"]), len(t["examples"])),
                           "ဒီအမျိုးအစားထဲက profile (%d) နဲ့ နမူနာ quote (%d)" % (len(t["units"]), len(t["examples"]))), expanded=False):
            _et_table(st, [L("Profile", "Profile"), L("Level", "အဆင့်"), L("Quotes", "Quote"), L("Folded in", "ပေါင်းထည့်ထားတာ")],
                      [[_esc(et_unit_label(u)), _esc(_et_level_word(u["level"], L)), '<td class="n">%d</td>' % u["n_quotes"],
                        _esc(", ".join(x for x in (
                            (L("%d thin person profile(s)" % u["folded_people"], "quote နည်းတဲ့ လူ profile %d ခု" % u["folded_people"]) if u["folded_people"] else ""),
                            (L("%d thin department profile(s)" % u["folded_departments"], "quote နည်းတဲ့ ဌာန profile %d ခု" % u["folded_departments"]) if u["folded_departments"] else "")) if x) or "—")]
                       for u in t["units"]], ["50%", "16%", "10%", "24%"])
            _et_table(st, [L("Quote id", "Quote id"), L("Piece · time · speaker label", "အပိုင်း · အချိန် · speaker အမှတ်"), L("Codes", "Code"), L("Quote", "Quote")],
                      [[_esc(e["id"]), _esc(" · ".join(x for x in (e["chunk_file"], e["timestamp"], e["speaker"]) if x)),
                        _esc(", ".join(e["codes"])), '<td class="q">“%s”%s</td>' % (_esc(_clip(e["quote"], 260)),
                                                                                  ("<br><small>%s</small>" % _esc(_clip(e["finding"], 200))) if e["finding"] else "")]
                       for e in t["examples"]] or [[_esc(L("No quote with a time found.", "အချိန်ပါတဲ့ quote မတွေ့ဘူး။")), "", "", ""]],
                      ["12%", "26%", "16%", "46%"])
        others = [x for x in desc["types"] if x["id"] != t["id"]]
        a1, a2, a3 = st.columns([2, 1, 1])
        dst = a1.selectbox(L("Merge this type into", "ဒီအမျိုးအစားကို ပေါင်းထည့်မယ့်နေရာ"), [""] + [x["id"] for x in others],
                           format_func=lambda i: ("—" if not i else "%s — %s" % (i, names[i])), key="%s_dst_%s_%d" % (key, t["id"], nonce))
        if a2.button(L("Merge", "ပေါင်း"), key="%s_merge_%s_%d" % (key, t["id"], nonce), disabled=not dst):
            work["plan"] = et_merge(plan, t["id"], dst)
            work["dirty"], work["nonce"] = True, nonce + 1
            st.rerun()
        if a3.button(L("Drop — not enough evidence", "ဖယ် — သက်သေ မလုံလောက်"), key="%s_drop_%s_%d" % (key, t["id"], nonce)):
            work["plan"] = et_drop(plan, t["id"])
            work["dirty"], work["nonce"] = True, nonce + 1
            st.rerun()

    # --- not enough evidence ---
    st.markdown('<div class="rfp-et-card"><b>%s</b><small>%s</small></div>' % (
        _esc(L("Not enough evidence — %d profile(s), %d quote(s)" % (len(desc["nee"]), desc["n_nee"]),
               "သက်သေ မလုံလောက် — profile %d ခု၊ quote %d ခု" % (len(desc["nee"]), desc["n_nee"]))),
        _esc(L("These are not forced into a type. They stay out of every type count. " + et_nee_rule(s),
               "ဒါတွေကို အမျိုးအစားထဲ အတင်းမထည့်ဘူး။ အမျိုးအစားအရေအတွက် ဘယ်ခုထဲမှ မပါဘူး။ " + et_nee_rule(s, mm=True)))), unsafe_allow_html=True)
    if not desc["nee"]:
        st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
            "Nothing is here now: every profile has a known group, at least %d quotes, and sits in a type with at least %d quotes."
            % (s["min_unit_quotes"], s["min_type_quotes"]),
            "အခု ဒီထဲမှာ ဘာမှ မရှိဘူး: profile တိုင်းမှာ အဖွဲ့ သိတယ်၊ quote အနည်းဆုံး %d ခု ရှိတယ်၊ quote အနည်းဆုံး %d ခုရှိတဲ့ အမျိုးအစားထဲမှာ ရှိတယ်။"
            % (s["min_unit_quotes"], s["min_type_quotes"]))), unsafe_allow_html=True)
    if desc["nee"]:
        _et_table(st, [L("Profile", "Profile"), L("Level", "အဆင့်"), L("Quotes", "Quote"), L("Why", "ဘာကြောင့်")],
                  [[_esc(et_unit_label(units[x["id"]])), _esc(_et_level_word(x["level"], L)), '<td class="n">%d</td>' % x["n_quotes"], _esc(x["reason"])]
                   for x in desc["nee"]], ["46%", "14%", "10%", "30%"])

    # --- save ---
    b1, b2 = st.columns([1, 1])
    if b1.button(L("Save employee types", "ဝန်ထမ်းအမျိုးအစားများ သိမ်းမယ်"), type="primary", key="%s_save_%d" % (key, nonce),
                 disabled=damaged or not desc["types"]):
        data = et_file(plan, desc, s, work["fp"], left, len(quotes or []), prev=saved, now=store.now())
        write_json(store, PERSONAS_FILE, data)
        ss.pop(key + "_work", None)
        ss[key + "_flash"] = ("s", L("Saved — %d employee type(s), revision %d (notes/%s)." % (len(data["types"]), data["revision"], PERSONAS_FILE),
                                     "သိမ်းပြီးပြီ — ဝန်ထမ်းအမျိုးအစား %d ခု၊ revision %d (notes/%s)။" % (len(data["types"]), data["revision"], PERSONAS_FILE)))
        st.rerun()
    if b2.button(L("Discard my unsaved changes", "မသိမ်းရသေးတဲ့ ပြင်ဆင်ချက်တွေ ပယ်မယ်"), key="%s_discard_%d" % (key, nonce), disabled=not work["dirty"]):
        ss.pop(key + "_work", None)
        st.rerun()
    st.markdown('<div class="rfp-note">%s</div>' % _esc(L(
        "Saving writes only notes/%s (names, definitions, profiles, base, defining codes, example quote ids, method and date). Quotes, transcripts and the speaker mapping are not changed."
        % PERSONAS_FILE,
        "သိမ်းရင် notes/%s တစ်ခုတည်းကိုပဲ ရေးတယ် (နာမည်၊ အဓိပ္ပာယ်၊ profile၊ အခြေခံ၊ သတ်မှတ် code၊ နမူနာ quote id၊ နည်းလမ်းနဲ့ ရက်စွဲ)။ Quote၊ transcript နဲ့ speaker တွဲချက် မပြောင်းဘူး။"
        % PERSONAS_FILE)), unsafe_allow_html=True)
    return {"desc": desc, "plan": plan, "settings": s, "origin": work["origin"], "dirty": work["dirty"]}
