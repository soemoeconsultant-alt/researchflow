"""rf_timeline.py — item 23, Timeline (SM.Consultant, office21).

One deadline per sub-step of the open project, the step the project is on now, and whether it is late.
Saved as notes/timeline.json through the app's own project file writer (store_write_text), so it goes to
the same place as every other project note (local working copy + Drive when Drive is on).

One render function:  render_timeline_page(st, G, L=None, today=None)
    st  the streamlit module
    G   the app's namespace (dict). Needs: substep_status() -> [(id, EN, MM, done), ...],
        NOTES_DIR (pathlib.Path of the open project's notes folder), store_write_text(dir_key, name, text)
    L   optional  L(en, mm) -> text in the display language (defaults to English)

No AI, no network call of its own, no client data. "Done" is never typed here: it is the app's own
substep_status(), counted from saved files. Dates are typed by the user and never invented.
"""
from __future__ import annotations

import datetime as _dt
import json

FILE_NAME = "timeline.json"
SOON_DAYS = 3
APP_PY_NEED = ("None. rf_office.py calls render_timeline_page(st, app_globals, L) from the File screen; "
               "the module reads NOTES_DIR/timeline.json and saves with store_write_text('notes', 'timeline.json', text).")


def parse_date(v):
    """'YYYY-MM-DD' (or a date) -> date, anything else -> None."""
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    try:
        return _dt.date.fromisoformat(str(v).strip()[:10])
    except Exception:  # noqa: BLE001
        return None


def clean(data) -> dict:
    """Any loaded JSON -> {"version": 1, "items": {sid: {"due": "YYYY-MM-DD", "note": str}}}. Bad rows dropped."""
    items = {}
    src = data.get("items") if isinstance(data, dict) else None
    if isinstance(src, dict):
        for sid, row in src.items():
            if not isinstance(row, dict):
                continue
            d = parse_date(row.get("due"))
            note = str(row.get("note") or "").strip()[:200]
            if d or note:
                items[str(sid)] = {"due": d.isoformat() if d else "", "note": note}
    return {"version": 1, "items": items}


def load(path):
    """(data, damaged). Missing file -> (empty, False). Unreadable file -> (empty, True): never overwrite it."""
    try:
        if not path.exists():
            return clean({}), False
        raw = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(raw, dict) or not isinstance(raw.get("items", {}), dict):
            return clean({}), True
        return clean(raw), False
    except Exception:  # noqa: BLE001
        return clean({}), True


def current_step(subs):
    """Id of the first sub-step that is not done (the step the project is on), or None when all are done."""
    for s in subs or []:
        if not s[3]:
            return str(s[0])
    return None


def status_rows(subs, data, today=None) -> list:
    """One row per sub-step: id, en, mm, done, due (date|None), note, state, days.
    state: done / late / soon / on_track / no_date.  days = due - today (negative = days late)."""
    today = today or _dt.date.today()
    items = clean(data)["items"]
    cur = current_step(subs)
    out = []
    for s in subs or []:
        sid = str(s[0])
        row = items.get(sid, {})
        due = parse_date(row.get("due"))
        done = bool(s[3])
        days = (due - today).days if due else None
        if done:
            state = "done"
        elif due is None:
            state = "no_date"
        elif days < 0:
            state = "late"
        elif days <= SOON_DAYS:
            state = "soon"
        else:
            state = "on_track"
        out.append({"id": sid, "en": str(s[1]), "mm": str(s[2]), "done": done, "due": due, "note": row.get("note", ""),
                    "state": state, "days": days, "current": sid == cur})
    return out


def summarize(rows) -> dict:
    late = [r for r in rows if r["state"] == "late"]
    dated = [r for r in rows if r["due"]]
    last = max((r["due"] for r in dated), default=None)
    cur = next((r for r in rows if r["current"]), None)
    return {"total": len(rows), "done": sum(r["done"] for r in rows), "late": len(late), "dated": len(dated),
            "late_ids": [r["id"] for r in late], "current": cur["id"] if cur else None, "end": last,
            "project_late": bool(late)}


def to_json(dues: dict, notes: dict | None = None) -> str:
    """{sid: date|None} (+ notes) -> the text saved in notes/timeline.json."""
    items = {}
    for sid, d in (dues or {}).items():
        d = parse_date(d)
        note = str((notes or {}).get(sid) or "").strip()[:200]
        if d or note:
            items[str(sid)] = {"due": d.isoformat() if d else "", "note": note}
    return json.dumps({"version": 1, "items": items}, ensure_ascii=False, indent=2)


_STATE = {"done": ("Done", "ပြီးပြီ", "#1f7a4d"), "late": ("Late", "နောက်ကျ", "#b3261e"), "soon": ("Due soon", "ရက်နီးပြီ", "#a15c00"),
          "on_track": ("On track", "အချိန်မီ", "#1f7a4d"), "no_date": ("No date", "ရက်မသတ်မှတ်ရသေး", "#6b7280")}


def _esc(s) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def render_timeline_page(st, G, L=None, today=None):
    """Timeline of the open project. Returns the summary dict (or None when the app functions are missing)."""
    L = L or (lambda en, mm: en)
    G = G if isinstance(G, dict) else {}
    if not (callable(G.get("substep_status")) and callable(G.get("store_write_text")) and G.get("NOTES_DIR") is not None):
        st.info(L("Timeline is not available here.", "Timeline ကို ဒီမှာ မသုံးနိုင်သေးပါ။"))
        return None
    today = today or _dt.date.today()
    subs = G["substep_status"]()
    path = G["NOTES_DIR"] / FILE_NAME
    data, damaged = load(path)
    rows = status_rows(subs, data, today)
    summ = summarize(rows)
    cur = next((r for r in rows if r["current"]), None)
    line = L(f"{summ['done']} of {summ['total']} sub-steps done.", f"အဆင့်ခွဲ {summ['total']} ခုမှာ {summ['done']} ခု ပြီး။") + " "
    line += (L(f"Now on {cur['id']} {cur['en']}.", f"အခု {cur['id']} {cur['mm'] or cur['en']} မှာ။") if cur
             else L("All sub-steps are done.", "အဆင့်ခွဲအားလုံး ပြီးပြီ။")) + " "
    if summ["dated"] == 0:
        line += L("No deadline is set yet.", "သတ်မှတ်ရက် မထည့်ရသေးပါ။")
    elif summ["late"]:
        line += L(f"LATE: {summ['late']} sub-step(s) past the deadline ({', '.join(summ['late_ids'])}).",
                  f"နောက်ကျ: အဆင့်ခွဲ {summ['late']} ခု သတ်မှတ်ရက် ကျော်ပြီ ({', '.join(summ['late_ids'])})။")
    else:
        line += L("Not late.", "နောက်မကျပါ။")
    st.markdown('<p class="rfo-bs-note" style="font-size:1rem">' + _esc(line) + "</p>", unsafe_allow_html=True)
    body = ""
    for r in rows:
        en, mm, col = _STATE[r["state"]]
        extra = ""
        if r["state"] == "late":
            extra = L(f" · {-r['days']} day(s) late", f" · {-r['days']} ရက် နောက်ကျ")
        elif r["state"] in ("soon", "on_track"):
            extra = L(f" · {r['days']} day(s) left", f" · {r['days']} ရက် ကျန်")
        body += ("<tr><td>" + ("<b>" if r["current"] else "") + _esc(r["id"] + " " + L(r["en"], r["mm"] or r["en"]))
                 + ("</b> ◀" if r["current"] else "") + "</td><td>" + _esc(r["due"].isoformat() if r["due"] else "—")
                 + '</td><td style="color:' + col + '!important;font-weight:600">' + _esc(L(en, mm) + extra) + "</td></tr>")
    st.markdown('<table class="rfo-bs-tbl"><tr><th>' + _esc(L("Sub-step", "အဆင့်ခွဲ")) + "</th><th>" + _esc(L("Deadline", "သတ်မှတ်ရက်"))
                + "</th><th>" + _esc(L("Status", "အခြေအနေ")) + "</th></tr>" + body + "</table>", unsafe_allow_html=True)
    if damaged:
        st.error(L("timeline.json of this project cannot be read. It is left as it is — nothing is saved over it.",
                   "ဒီ project ရဲ့ timeline.json ကို ဖတ်မရပါ။ အဲဒီအတိုင်း ထားပါတယ် — အပေါ်က ထပ်မသိမ်းပါ။"))
        return summ
    st.markdown('<div class="rfo-bs-h2">' + _esc(L("Set deadlines", "သတ်မှတ်ရက် ထည့်ရန်")) + "</div>", unsafe_allow_html=True)
    st.markdown('<p class="rfo-bs-note">' + _esc(L("Leave a date empty when there is no deadline. 'Done' comes from the saved files of each step, not from this page.",
                                                 "သတ်မှတ်ရက် မရှိရင် ကွက်လပ်ထားပါ။ 'ပြီးပြီ' ဆိုတာ အဆင့်တစ်ခုချင်းရဲ့ သိမ်းထားတဲ့ဖိုင်ကနေ ရေတွက်တာပါ၊ ဒီစာမျက်နှာက မဟုတ်ပါ။")) + "</p>",
                unsafe_allow_html=True)
    with st.form("rf_timeline_form", border=False):
        dues = {}
        cols = st.columns(5)
        for i, r in enumerate(rows):
            with cols[i % 5]:
                dues[r["id"]] = st.date_input(r["id"] + " " + L(r["en"], r["mm"] or r["en"]), value=r["due"], key="rf_tl_due_" + r["id"],
                                              format="YYYY-MM-DD")
        saved = st.form_submit_button(L("Save timeline", "Timeline သိမ်းမယ်"), type="primary")
    if saved:
        notes = {r["id"]: r["note"] for r in rows}
        try:
            G["store_write_text"]("notes", FILE_NAME, to_json(dues, notes))
            st.session_state["rf_timeline_saved"] = True
            st.rerun()
        except Exception as e:  # noqa: BLE001 — st.rerun raises its own control exception; let that one through
            if type(e).__name__ in ("RerunException", "StopException"):
                raise
            st.error(L("Could not save the timeline: ", "Timeline သိမ်းလို့ မရပါ: ") + str(e)[:200])
    if st.session_state.pop("rf_timeline_saved", None):
        st.success(L("Timeline saved.", "Timeline သိမ်းပြီးပါပြီ။"))
    return summ
