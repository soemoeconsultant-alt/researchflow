"""rf_usage.py — Item 24 Usage (AI calls used / left today).

Shows how much of each AI engine's free allowance has been used today and
how much is left, per model and per project. Numbers come only from the
usage log — nothing is invented. If no calls are logged yet, the page says
so honestly and shows the limits only.

Usage log format: a JSON list of records, one per AI call:
    {"ts": "2026-12-10T08:15:00", "model": "gemini-3.5-flash-lite",
     "kind": "transcribe", "project": "Office Test",
     "requests": 1, "audio_seconds": 600.0}
- "kind" is one of "transcribe" | "generate" | "analysis".
- "requests" counts API requests (Gemini models).
- "audio_seconds" counts audio length sent (Groq Whisper).
- "cost_usd" (optional) counts money spent (Deepgram / AssemblyAI credit).

Stdlib only. No AI calls. This module never writes a file on its own —
the caller saves the log explicitly (dumps_usage() text through the
app's Drive-backed store_write_text, so it survives restart/redeploy).
"""

import json
import os
from datetime import date, datetime

# ---------------------------------------------------------------------------
# Default limits (free tier, as verified 2026-12-10 — see
# transcription-improvement-options-2026-12-10.md and the helper's [ASK]
# comment: AI Studio Rate Limit page, Office project, Free tier).
# Every limit is overridable by passing a limits dict to summarize_usage()
# or render_usage_page(). Credit limits are None until the owner supplies
# the real remaining credit — never invented here.
# ---------------------------------------------------------------------------
DEFAULT_LIMITS = {
    # Gemini 3.8 / 3.6 / 3 Flash: 5 RPM, 20 requests/day each.
    "gemini-3.5-flash": {
        "unit": "requests", "limit": 20,
        "label": "Gemini 3.5 Flash",
        "counts": "1 request per API call (transcribe chunk / analysis call).",
    },
    "gemini-3.8-flash": {
        "unit": "requests", "limit": 20,
        "label": "Gemini 3.8 Flash",
        "counts": "1 request per API call (transcribe chunk / analysis call).",
    },
    "gemini-3.6-flash": {
        "unit": "requests", "limit": 20,
        "label": "Gemini 3.6 Flash",
        "counts": "1 request per API call (transcribe chunk / analysis call).",
    },
    # Legacy combined name: before office27, 3.8/3.6 calls were logged
    # together as "gemini-3-flash". Kept so old log records still load
    # and summarise; new calls record the real model name above.
    "gemini-3-flash": {
        "unit": "requests", "limit": 20,
        "label": "Gemini 3 Flash (old combined log)",
        "counts": "1 request per API call (transcribe chunk / analysis call).",
    },
    # Gemini 3.5 Flash-Lite / 3.1 Flash-Lite: 15 RPM, 500 requests/day.
    "gemini-3.5-flash-lite": {
        "unit": "requests", "limit": 500,
        "label": "Gemini 3.5 Flash-Lite",
        "counts": "1 request per API call. Use for transcription first.",
    },
    "gemini-3.1-flash-lite": {
        "unit": "requests", "limit": 500,
        "label": "Gemini 3.1 Flash-Lite",
        "counts": "1 request per API call.",
    },
    # Gemini 2.5 Flash-Lite: 20 requests/day.
    "gemini-2.5-flash-lite": {
        "unit": "requests", "limit": 20,
        "label": "Gemini 2.5 Flash-Lite",
        "counts": "1 request per API call.",
    },
    # Groq Whisper free: 20 RPM, 2,000 RPD, 28,800 audio-sec/day (8 h).
    "groq-whisper-large-v3": {
        "unit": "audio_seconds", "limit": 28800,
        "label": "Groq Whisper Large v3",
        "counts": "Audio seconds sent. 28,800/day = 8 hours of audio.",
    },
    "groq-whisper-large-v3-turbo": {
        "unit": "audio_seconds", "limit": 28800,
        "label": "Groq Whisper Large v3 Turbo",
        "counts": "Audio seconds sent. 28,800/day = 8 hours of audio.",
    },
    # Deepgram / AssemblyAI: one-time credit, not a daily limit.
    # limit is None — remaining credit is shown only when the owner
    # supplies credit_total_usd in the limits config.
    "deepgram-nova-3": {
        "unit": "credit_usd", "limit": None,
        "label": "Deepgram Nova-3",
        "counts": "Money spent from the $200 one-time credit (no expiry).",
    },
    "assemblyai-stt-3.7": {
        "unit": "credit_usd", "limit": None,
        "label": "AssemblyAI STT-3.7",
        "counts": "Money spent from the $50 one-time credit.",
    },
}

KINDS = ("transcribe", "generate", "analysis")

LOW_THRESHOLD = 0.20  # less than 20% left -> "low"


# ---------------------------------------------------------------------------
# Log helpers (pure, no Streamlit)
# ---------------------------------------------------------------------------
def load_usage(log_path):
    """Load the usage log. Returns [] when the file is missing, empty or
    broken — never crashes the page."""
    if not log_path or not os.path.exists(log_path):
        return []
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (ValueError, OSError):
        return []
    if not isinstance(data, list):
        return []
    return [r for r in data if isinstance(r, dict) and "model" in r]


def loads_usage(text):
    """Parse usage-log JSON text. Returns [] on empty/broken input —
    same tolerance as load_usage(), for callers that read the synced
    notes copy as text."""
    try:
        data = json.loads(text or "")
    except (ValueError, TypeError):
        return []
    if not isinstance(data, list):
        return []
    return [r for r in data if isinstance(r, dict) and "model" in r]


def dumps_usage(records):
    """Serialise the usage log to JSON text, so the caller can save it
    through the app's Drive-backed store (store_write_text) instead of
    a plain local write that a restart/redeploy would lose."""
    return json.dumps(list(records or []), ensure_ascii=False, indent=2)


def save_usage(records, log_path):
    """Write the usage log. The caller chooses when to call this — nothing
    in this module writes a file on its own."""
    folder = os.path.dirname(log_path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


def record_call(records, model, kind, project, requests=1, audio_seconds=0.0,
                ts=None, cost_usd=None):
    """Return a new list with one call appended. Does not mutate the input
    list and does not write any file."""
    if kind not in KINDS:
        raise ValueError("kind must be one of %s, got %r" % (KINDS, kind))
    entry = {
        "ts": ts or datetime.now().isoformat(timespec="seconds"),
        "model": model,
        "kind": kind,
        "project": project,
        "requests": int(requests),
        "audio_seconds": float(audio_seconds),
    }
    if cost_usd is not None:
        entry["cost_usd"] = float(cost_usd)
    return list(records) + [entry]


def _day_of(ts):
    """Date part of an ISO timestamp, or None when unparsable."""
    try:
        return datetime.fromisoformat(str(ts)).date()
    except (ValueError, TypeError):
        return None


def _used_for(records, model, unit):
    """Total used today for one model, in its limit unit."""
    if unit == "requests":
        return sum(int(r.get("requests", 0)) for r in records
                   if r.get("model") == model)
    if unit == "audio_seconds":
        return sum(float(r.get("audio_seconds", 0.0)) for r in records
                   if r.get("model") == model)
    if unit == "credit_usd":
        return sum(float(r.get("cost_usd", 0.0)) for r in records
                   if r.get("model") == model)
    return 0


def summarize_usage(records, limits=None, day=None):
    """Summarise today's usage. Pure function, no Streamlit, no file IO.

    Returns {"day": "YYYY-MM-DD", "models": {...}, "projects": {...},
    "total_calls": int, "any_low": bool, "any_out": bool}.
    Per model: {"label", "unit", "used", "limit", "left", "pct_used",
    "status"} where status is "ok" | "low" (<20% left) | "out" (0 left)
    | "unknown" (credit limit not supplied). Per project: {"requests",
    "audio_seconds", "calls", "models": [model names]}.
    """
    merged = dict(DEFAULT_LIMITS)
    if limits is not None:
        for name, spec in limits.items():
            merged[name] = dict(DEFAULT_LIMITS.get(name, {}), **spec)
    limits = merged
    if day is None:
        day = date.today()
    if isinstance(day, str):
        day = date.fromisoformat(day)

    today = [r for r in (records or []) if _day_of(r.get("ts")) == day]

    models = {}
    for name, spec in limits.items():
        unit = spec.get("unit", "requests")
        limit = spec.get("limit")
        used = _used_for(today, name, unit)
        if limit is None:
            left = None
            pct = None
            status = "unknown"
        else:
            left = max(0, limit - used)
            pct = (used / limit * 100.0) if limit else 0.0
            if left <= 0:
                status = "out"
            elif left / limit < LOW_THRESHOLD:
                status = "low"
            else:
                status = "ok"
        models[name] = {
            "label": spec.get("label", name),
            "unit": unit,
            "used": used,
            "limit": limit,
            "left": left,
            "pct_used": pct,
            "status": status,
            "counts": spec.get("counts", ""),
        }

    projects = {}
    for r in today:
        proj = r.get("project") or "Unnamed project"
        entry = projects.setdefault(proj, {"requests": 0, "audio_seconds": 0.0,
                                           "calls": 0, "models": []})
        entry["requests"] += int(r.get("requests", 0))
        entry["audio_seconds"] += float(r.get("audio_seconds", 0.0))
        entry["calls"] += 1
        if r.get("model") not in entry["models"]:
            entry["models"].append(r.get("model"))

    return {
        "day": day.isoformat(),
        "models": models,
        "projects": projects,
        "total_calls": len(today),
        "any_low": any(m["status"] == "low" for m in models.values()),
        "any_out": any(m["status"] == "out" for m in models.values()),
    }


# ---------------------------------------------------------------------------
# Render (Streamlit, imported lazily so tests run without it)
# ---------------------------------------------------------------------------
def render_usage_page(st, records=None, limits=None, log_path=None,
                      project_config=None):
    """Render the Usage page (item 24). One render function for the menu.

    records: usage log list, or None to load from log_path. limits: optional
    overrides (same shape as DEFAULT_LIMITS). log_path: JSON log file.
    project_config: project dict (only used for the page title when given).
    Returns the summary dict from summarize_usage().
    """
    import streamlit as _st  # noqa: F401  (lazy import; st is passed in)

    if records is None:
        records = load_usage(log_path) if log_path else []
    summary = summarize_usage(records, limits=limits)

    title = "Usage — AI calls today"
    if project_config and project_config.get("title"):
        title += " · %s" % project_config["title"]
    st.header(title)
    st.caption("Day: %s · %d call(s) logged today" %
               (summary["day"], summary["total_calls"]))

    if summary["any_out"]:
        st.markdown(
            ":orange[⚠️ A model is out of allowance today — "
            "switch to the fallback model or wait until tomorrow.]")
    elif summary["any_low"]:
        st.markdown(
            ":orange[⚠️ A model is low — less than 20% left today.]")

    if summary["total_calls"] == 0:
        st.info("No AI calls logged yet — limits below are the full "
                "allowance, not usage.")

    for name, m in summary["models"].items():
        st.subheader(m["label"])
        if m["unit"] == "credit_usd":
            if m["limit"] is None:
                st.write("Credit remaining: not set — add the remaining "
                         "credit in the project config to track it.")
                st.write("Spent so far: $%.2f" % m["used"])
            else:
                st.write("Used $%.2f of $%.2f credit — $%.2f left"
                         % (m["used"], m["limit"], m["left"]))
                st.progress(min(1.0, (m["pct_used"] or 0.0) / 100.0))
        else:
            unit_word = "requests" if m["unit"] == "requests" \
                else "audio seconds"
            st.write("Used %s of %s %s — %s left (%.0f%% used)"
                     % (_fmt_num(m["used"]), _fmt_num(m["limit"]),
                        unit_word, _fmt_num(m["left"]), m["pct_used"] or 0.0))
            st.progress(min(1.0, (m["pct_used"] or 0.0) / 100.0))
            if m["status"] == "out":
                st.markdown(":orange[⚠️ Out — no allowance left today.]")
            elif m["status"] == "low":
                st.markdown(":orange[⚠️ Low — less than 20% left today.]")
        if m["counts"]:
            st.caption("Counts toward this limit: %s" % m["counts"])

    if summary["projects"]:
        st.subheader("Per project (today)")
        rows = [{
            "Project": proj,
            "Calls": v["calls"],
            "Requests": v["requests"],
            "Audio (min)": round(v["audio_seconds"] / 60.0, 1),
            "Models": ", ".join(v["models"]),
        } for proj, v in sorted(summary["projects"].items())]
        st.table(rows)

    return summary


def _fmt_num(value):
    """Whole numbers without decimals; audio seconds with one decimal."""
    if isinstance(value, float) and not value.is_integer():
        return "%.1f" % value
    return "%d" % int(value)


APP_PY_NEED = (
    "Hook-up for app.py (menu wiring itself lives in rf_office.py, "
    "helper's side):\n"
    "  from rf_usage import render_usage_page\n"
    "  render_usage_page(st, log_path='notes/usage_log.json', "
    "project_config=project_config)\n"
    "  - Call inside the Usage menu tab (item 24) in rf_office.py.\n"
    "  - Suggested log file: notes/usage_log.json under the project "
    "folder (one file per project, JSON list — see module docstring).\n"
    "  - To record a call: after each Gemini/Groq/Deepgram/AssemblyAI "
    "call, do records = record_call(records, model, kind, project, "
    "requests=..., audio_seconds=..., cost_usd=...) then save through "
    "the Drive-backed store so the log survives restart/redeploy: "
    "store_write_text('notes', 'usage_log.json', dumps_usage(records)). "
    "Do NOT save with a plain local write only (save_usage) — the local "
    "copy is lost on redeploy and the counts under-report. Load reads "
    "the synced notes/usage_log.json (Drive sync-down restores it). "
    "Record the real model name (e.g. gemini-3.8-flash, "
    "gemini-3.6-flash — 20/day each); old 'gemini-3-flash' combined "
    "records still load and summarise. The hook point is the engine "
    "call site — implemented in app.py _record_usage() (office23, "
    "Drive-backed since office27).\n"
    "  - Limits: pass limits={...} to override a default (e.g. a higher "
    "paid limit or the real remaining Deepgram/AssemblyAI credit).\n"
    "  - This module never writes a file on its own."
)
