"""rf_translate.py — transcript translation at the transcript stage (3.2).

Owner direction (2026-12-12): the transcript is written in Myanmar; it
should be translated at the transcript stage, so the researcher can
check whether the answers make sense and are right or wrong before
coding / analysis.

Rules (never broken here):
- The Myanmar original is the evidence and is NEVER changed. The
  English is a translation of it, marked as a translation everywhere
  it is saved or shown.
- Speaker labels and timestamps are preserved exactly; only the spoken
  body is translated.
- Uncertain words are flagged [unclear] — never guessed, never
  invented. Numbers, names and [unclear] markers in the original are
  carried across unchanged.
- A person can edit every English line before saving. The saved file
  is notes/<stem>_en.txt beside a translation audit; the original
  transcript file is untouched.

Pure Python for parsing / chunking / counting; the caller supplies the
AI ask function (Usage is counted by the caller, inside ask_gemini)
and the store_write persistence function. Streamlit is only touched
inside render_translate_section, via the st object passed in.
"""

import json
import re

HONEST_LIMIT_EN = (
    "The Myanmar transcript stays the evidence — it is never changed. "
    "The English beside it is a translation only, so you can check the "
    "meaning line by line. Uncertain words are marked [unclear], never "
    "guessed. Edit any English line before saving."
)
HONEST_LIMIT_MM = (
    "မြန်မာ transcript က အထောက်အထားပဲ — လုံးဝ မပြောင်းပါ။ "
    "ဘေးက English က ဘာသာပြန်ချက်သက်သက်ပါ၊ အဓိပ္ပါယ် မှန်/မမှန် "
    "တစ်ကြောင်းချင်း စစ်နိုင်ဖို့ပါ။ မသေချာတဲ့ စကားလုံးကို [unclear] "
    "မှတ်ပါတယ်၊ မခန့်မှန်းပါ။ သိမ်းခင် English တစ်ကြောင်းချင်း ပြင်နိုင်ပါတယ်။"
)

MAX_LINES_PER_CALL = 40
MAX_CHARS_PER_CALL = 6000

# Same label styles as rf_cleanse / app.py: optional [MM:SS] timestamp,
# **Speaker 1:** / [Speaker 1]: wrappers, DOCX-table rows.
_TURN_RE = re.compile(
    r"^\s*(?:\[(\d{1,3}):(\d{2})(?::(\d{2}))?\]\s*)?"
    r"(?:\*\*|\[)?(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)"
    r"(?:\*\*|\])?\s*:\s*(?:\*\*)?\s*(.*)$",
    re.IGNORECASE,
)
_TIME_ONLY_RE = re.compile(r"^\s*\[(\d{1,3}):(\d{2})(?::(\d{2}))?\]\s*(.*)$")
_TABLE_TURN_RE = re.compile(
    r"^\s*\[?(\d{1,3}):(\d{2})(?::(\d{2}))?\]?"
    r"(?:\s*[|\t]\s*|\s+)"
    r"(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)"
    r"(?:\s*[|\t]\s*(?:[^\t|]{0,40}?)\s*[|\t]\s*|\s*[|\t]\s*|\s+)"
    r"(.+)$",
    re.IGNORECASE,
)
_MYANMAR_RE = re.compile(r"[က-႟]")
_FORMAT_WORDS = {
    "time", "timestamp", "speaker", "speakers", "name", "text",
    "transcript", "transcription", "content", "turn", "no", "number",
    "role", "department", "group", "piece", "file", "note", "notes",
    "အချိန်", "ပြောသူ", "အမည်", "စာသား",
}


def _fmt_time(t):
    if t is None:
        return ""
    t = int(t)
    if t >= 3600:
        return f"{t // 3600:02d}:{(t % 3600) // 60:02d}:{t % 60:02d}"
    return f"{t // 60:02d}:{t % 60:02d}"


def _ts(a, b, c):
    a, b = int(a), int(b)
    return a * 3600 + b * 60 + int(c) if c is not None else a * 60 + b


def _is_format_line(body):
    norm = re.sub(r"\s+", " ", re.sub(r"[^\wက-႟ ]", "", str(body or "").lower())).strip()
    if not norm or len(norm) >= 40:
        return False
    words = norm.split()
    return bool(words) and all(w in _FORMAT_WORDS for w in words)


def parse_lines(text):
    """Transcript text -> [{no, raw, time_s, time_str, speaker, body}]."""
    out = []
    for i, raw in enumerate(str(text or "").splitlines(), start=1):
        for rx, has_speaker in ((_TURN_RE, True), (_TABLE_TURN_RE, True),
                                (_TIME_ONLY_RE, False)):
            m = rx.match(raw)
            if not m:
                continue
            if rx is _TABLE_TURN_RE and _is_format_line(raw):
                break
            t = _ts(m.group(1), m.group(2), m.group(3)) \
                if m.group(1) is not None else None
            out.append({
                "no": i, "raw": raw, "time_s": t, "time_str": _fmt_time(t),
                "speaker": re.sub(r"\s+", " ", m.group(4)).strip()
                           if has_speaker else "",
                "body": (m.group(5) if has_speaker else m.group(4) or "").strip(),
            })
            break
        else:
            out.append({"no": i, "raw": raw, "time_s": None, "time_str": "",
                        "speaker": "", "body": raw.strip()})
    return out


def line_status(body):
    """blank / format / already_english / to_translate (Python only)."""
    if not str(body or "").strip():
        return "blank"
    if _is_format_line(body):
        return "format"
    if not _MYANMAR_RE.search(body):
        return "already_english"
    return "to_translate"


def chunk_lines(lines, max_lines=MAX_LINES_PER_CALL,
                max_chars=MAX_CHARS_PER_CALL):
    """Group translatable lines into AI-call chunks (line + char caps).

    Only lines needing translation are chunked; blank / format /
    already-English lines never spend quota. Order is preserved.
    """
    todo = [ln for ln in lines if line_status(ln["body"]) == "to_translate"]
    chunks, cur, chars = [], [], 0
    for ln in todo:
        n = len(ln["body"]) + 8
        if cur and (len(cur) >= max_lines or chars + n > max_chars):
            chunks.append(cur)
            cur, chars = [], 0
        cur.append(ln)
        chars += n
    if cur:
        chunks.append(cur)
    return chunks


def estimate_calls(text):
    """AI calls a Translate press will spend — shown before spending."""
    return len(chunk_lines(parse_lines(text)))


def build_prompt(chunk):
    """One chunk -> translation prompt. Numbered lines in, numbered out."""
    numbered = "\n".join(f"{ln['no']}\t{ln['body']}" for ln in chunk)
    return (
        "Translate each numbered Myanmar transcript line into natural, "
        "faithful English. This is research evidence: translate only "
        "what is written, never add, explain, summarise or guess.\n"
        "Rules:\n"
        "- Return ONLY lines in the form: number<TAB>English translation\n"
        "- One output line for every input number, same numbers, no "
        "extra lines, no headings, no markdown.\n"
        "- Keep numbers, brand names and proper names exactly as written.\n"
        "- Keep every [unclear] marker. If a word is uncertain, write "
        "[unclear] in its place instead of guessing.\n"
        "- English words already inside the Myanmar stay as they are.\n"
        "- Keep the speaker's tone and meaning; do not tidy up or "
        "correct what they said.\n\n"
        f"{numbered}"
    )


_OUT_RE = re.compile(r"^\s*(?:[-*]\s*)?(\d{1,5})\s*(?:\t|[.):\-]\s+)\s*(.*)$")


def parse_ai_response(resp, chunk):
    """AI reply -> {line_no: english}. Invented numbers are dropped;
    missing numbers are simply absent (caller flags them [unclear])."""
    wanted = {ln["no"] for ln in chunk}
    out = {}
    for raw in str(resp or "").splitlines():
        m = _OUT_RE.match(raw.strip().strip("*`"))
        if not m:
            continue
        no = int(m.group(1))
        if no not in wanted or no in out:
            continue
        text = re.sub(r"\*\*(.+?)\*\*", r"\1", m.group(2)).strip()
        if text:
            out[no] = text
    return out


def translate_text(text, ask_fn, progress=None):
    """Translate a whole transcript. ask_fn(prompt) -> str or (str, model).

    Returns (rows, audit). rows: one per original line, in order —
    {no, time_str, speaker, myanmar, english, status} where status is
    translated / already_english / blank / format / unclear (AI missed
    or failed that line — flagged, never invented). audit counts are
    Python-computed. A failed chunk does not lose earlier chunks: its
    lines are flagged unclear and the error is recorded in the audit.
    """
    lines = parse_lines(text)
    chunks = chunk_lines(lines)
    english = {}
    errors = []
    for idx, chunk in enumerate(chunks, start=1):
        if progress:
            progress(idx, len(chunks))
        try:
            resp = ask_fn(build_prompt(chunk))
            if isinstance(resp, tuple):
                resp = resp[0]
            if resp is None:
                raise RuntimeError("AI returned no text")
            english.update(parse_ai_response(resp, chunk))
        except Exception as e:  # keep finished chunks; flag the rest
            errors.append(f"chunk {idx}/{len(chunks)}: "
                          f"{type(e).__name__}: {str(e)[:200]}")
    rows = []
    for ln in lines:
        status = line_status(ln["body"])
        if status == "to_translate":
            en = english.get(ln["no"], "")
            if en:
                status = "unclear" if "[unclear]" in en.lower() else "translated"
            else:
                en, status = "[unclear]", "unclear"
        elif status == "already_english":
            en = ln["body"]
        else:
            en = ""
        rows.append({
            "no": ln["no"], "time_str": ln["time_str"],
            "speaker": ln["speaker"], "myanmar": ln["body"],
            "english": en, "status": status,
        })
    audit = {
        "lines_total": len(rows),
        "translated": sum(1 for r in rows if r["status"] == "translated"),
        "unclear": sum(1 for r in rows if r["status"] == "unclear"),
        "already_english": sum(1 for r in rows
                               if r["status"] == "already_english"),
        "blank_or_format": sum(1 for r in rows
                               if r["status"] in ("blank", "format")),
        "ai_calls": len(chunks),
        "errors": errors,
        "unclear_lines": [r["no"] for r in rows if r["status"] == "unclear"],
    }
    return rows, audit


def build_english_text(rows, source_name):
    """Saved English file: marked as a translation, speaker/time kept."""
    out = [
        f"# English translation of {source_name} — TRANSLATION ONLY.",
        "# The Myanmar original is the evidence and is unchanged.",
        "# [unclear] = uncertain word/line, check against the Myanmar "
        "and the audio.",
        "",
    ]
    for r in rows:
        if r["status"] in ("blank", "format"):
            continue
        prefix = f"[{r['time_str']}] " if r["time_str"] else ""
        if r["speaker"]:
            prefix += f"{r['speaker']}: "
        out.append(prefix + str(r["english"] or "[unclear]"))
    return "\n".join(out) + "\n"


def load_saved_english(text, source_text):
    """Align a saved _en.txt back onto the Myanmar lines for editing.

    Alignment is by order of non-blank lines (the save format drops
    blank/format lines); if counts differ, extra English lines are
    ignored and missing ones come back [unclear] — never shifted onto
    the wrong Myanmar line silently: the audit count is the caller's
    to show. Returns rows like translate_text, status 'saved'.
    """
    saved = [ln for ln in parse_lines(text)
             if ln["body"] and not ln["raw"].lstrip().startswith("#")]
    rows, i = [], 0
    for ln in parse_lines(source_text):
        status = line_status(ln["body"])
        if status in ("blank", "format"):
            en = ""
        elif i < len(saved):
            en = saved[i]["body"]
            i += 1
            status = "unclear" if "[unclear]" in en.lower() else "saved"
        else:
            en, status = "[unclear]", "unclear"
        rows.append({
            "no": ln["no"], "time_str": ln["time_str"],
            "speaker": ln["speaker"], "myanmar": ln["body"],
            "english": en, "status": status,
        })
    return rows


def stem_of(selected):
    name = str(selected or "transcript")
    return name[:-4] if name.lower().endswith(".txt") else name


def english_name(selected):
    return f"{stem_of(selected)}_en.txt"


# ---------- Streamlit section (caller passes st / T / callbacks) ----------

def render_translate_section(st, T, selected, path, notes_dir, ask_fn,
                             store_write, flash=None):
    """3.2 expander: Translate button + Myanmar|English edit + save.

    ask_fn(prompt) -> str (raises on failure; Usage counted by caller).
    store_write(dir_key, name, text) persists locally + Drive.
    """
    key = re.sub(r"[^\w]+", "_", str(selected))
    rows_key, audit_key = "translate_rows_" + key, "translate_audit_" + key
    with st.expander(T("Translate transcript — Myanmar | English check",
                       "Transcript ဘာသာပြန်ရန် — မြန်မာ | English စစ်ဆေးရန်")):
        st.caption(T(HONEST_LIMIT_EN, HONEST_LIMIT_MM))
        try:
            text = path.read_text(encoding="utf-8", errors="replace")
        except Exception as e:
            st.error(str(e)[:300])
            return
        calls = estimate_calls(text)
        saved_path = notes_dir / english_name(selected)
        if rows_key not in st.session_state and saved_path.exists():
            try:
                st.session_state[rows_key] = load_saved_english(
                    saved_path.read_text(encoding="utf-8", errors="replace"),
                    text)
                st.caption(T(f"Saved translation loaded: {saved_path.name}",
                             f"သိမ်းထားတဲ့ ဘာသာပြန် ဖွင့်ထားတယ်: {saved_path.name}"))
            except Exception:
                pass
        # Quota warning BEFORE any AI spend (free tier ~20 calls/day/model).
        st.caption(T(
            f"⚠️ Translate uses AI: about {calls} call(s) for this "
            f"transcript. Free quota is limited — translate once, then "
            f"edit and save.",
            f"⚠️ ဘာသာပြန်ရင် AI သုံးရမယ်: ဒီ transcript အတွက် "
            f"{calls} call လောက်။ Free quota ကန့်သတ်ရှိတယ် — "
            f"တစ်ခါပြန်ပြီး ပြင်/သိမ်းပါ။"))
        if st.button(T("Translate to English (AI)",
                       "English လို ဘာသာပြန်မယ် (AI)"),
                     key="translate_run_" + key, type="primary",
                     disabled=calls == 0):
            bar = st.progress(0.0)
            with st.spinner(T("Translating…", "ဘာသာပြန်နေပါတယ်…")):
                rows, audit = translate_text(
                    text, ask_fn,
                    progress=lambda i, n: bar.progress(i / max(n, 1)))
            bar.empty()
            st.session_state[rows_key] = rows
            st.session_state[audit_key] = audit
            st.rerun()
        rows = st.session_state.get(rows_key)
        if not rows:
            if calls == 0:
                st.info(T("Nothing to translate — no Myanmar lines found.",
                          "ဘာသာပြန်စရာ မရှိပါ — မြန်မာစာကြောင်း မတွေ့ပါ။"))
            return
        audit = st.session_state.get(audit_key) or {}
        if audit:
            st.caption(T(
                f"Translated {audit.get('translated', 0)} line(s), "
                f"[unclear] {audit.get('unclear', 0)}, already English "
                f"{audit.get('already_english', 0)} of "
                f"{audit.get('lines_total', len(rows))} lines "
                f"({audit.get('ai_calls', 0)} AI call(s)).",
                f"ဘာသာပြန်ပြီး {audit.get('translated', 0)} ကြောင်း၊ "
                f"[unclear] {audit.get('unclear', 0)}၊ English ဖြစ်ပြီး "
                f"{audit.get('already_english', 0)} / စုစုပေါင်း "
                f"{audit.get('lines_total', len(rows))} ကြောင်း "
                f"(AI {audit.get('ai_calls', 0)} call)။"))
            for err in audit.get("errors") or []:
                st.warning("⚠️ " + err)
        show = [r for r in rows if r["status"] not in ("blank", "format")]
        table = [{
            "Line": r["no"],
            "Time": r["time_str"],
            "Speaker": r["speaker"],
            "Myanmar (evidence)": r["myanmar"],
            "English (translation — editable)": r["english"],
            "Status": r["status"],
        } for r in show]
        edited = st.data_editor(
            table, key="translate_editor_" + key,
            use_container_width=True, hide_index=True,
            disabled=["Line", "Time", "Speaker", "Myanmar (evidence)",
                      "Status"])
        # data_editor may return a DataFrame or list of dicts.
        if hasattr(edited, "to_dict"):
            edited = edited.to_dict("records")
        en_by_line = {}
        for rec in edited or []:
            try:
                en_by_line[int(rec.get("Line"))] = str(
                    rec.get("English (translation — editable)") or "")
            except (TypeError, ValueError):
                continue
        if st.button(T("Save English translation (original untouched)",
                       "English ဘာသာပြန် သိမ်းမယ် (မူရင်း မထိ)"),
                     key="translate_save_" + key, type="primary"):
            final = []
            human_edits = 0
            for r in rows:
                r2 = dict(r)
                if r["no"] in en_by_line:
                    new_en = en_by_line[r["no"]].strip() or "[unclear]"
                    if new_en != r["english"]:
                        human_edits += 1
                    r2["english"] = new_en
                    if r2["status"] in ("translated", "saved", "unclear"):
                        r2["status"] = ("unclear" if "[unclear]" in
                                        new_en.lower() else "translated")
                final.append(r2)
            name = english_name(selected)
            store_write("notes", name, build_english_text(final, selected))
            entry = {
                "file": selected, "english_file": name,
                "lines_total": len(final),
                "translated": sum(1 for r in final
                                  if r["status"] == "translated"),
                "unclear": sum(1 for r in final
                               if r["status"] == "unclear"),
                "unclear_lines": [r["no"] for r in final
                                  if r["status"] == "unclear"],
                "already_english": sum(1 for r in final
                                       if r["status"] == "already_english"),
                "human_edits": human_edits,
                "ai_calls": audit.get("ai_calls", 0),
                "errors": audit.get("errors", []),
            }
            try:
                old = json.loads((notes_dir / "translation_audit.json")
                                 .read_text(encoding="utf-8"))
                if not isinstance(old, list):
                    old = []
            except Exception:
                old = []
            old.append(entry)
            store_write("notes", "translation_audit.json",
                        json.dumps(old, ensure_ascii=False, indent=2))
            st.session_state[rows_key] = final
            msg = T(f"Saved {name} — translated {entry['translated']}, "
                    f"[unclear] {entry['unclear']}, human edits "
                    f"{human_edits}. Myanmar original untouched.",
                    f"{name} သိမ်းပြီးပြီ — ဘာသာပြန် {entry['translated']}၊ "
                    f"[unclear] {entry['unclear']}၊ လူပြင် {human_edits}။ "
                    f"မြန်မာမူရင်း မထိပါ။")
            (flash or st.success)(msg)
            st.rerun()
        st.download_button(
            T("Download English (.txt)", "English ဒေါင်းလုဒ် (.txt)"),
            data=build_english_text(rows, selected),
            file_name=english_name(selected), mime="text/plain",
            key="translate_dl_" + key)
