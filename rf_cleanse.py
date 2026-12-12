"""rf_cleanse.py — transcript data cleansing checks (step 3.2), office35.

Owner direction: the app must clean transcription AI mistakes — made-up
text, wrong text, off-topic text. Helper proposal: board comment 7629324930.

Rules (never broken here):
- The original transcript is NEVER deleted or changed by this module.
- Checks only FLAG suspicious lines with a reason. A person decides
  keep / fix / drop for every flagged line.
- A cleaned copy is produced only from those decisions, saved beside the
  original by the caller; dropped lines go to an audit list.
- The optional AI second pass marks line numbers + reason ONLY. It never
  rewrites text. One call per piece; the caller counts Usage.
- The Gemini meaning pass (office47) SUGGESTS a cleaned body per
  flagged line. A person approves / edits / rejects every line;
  nothing is auto-applied, original untouched.

Pure Python, no Streamlit, no network. The caller supplies the AI ask
function. Counts are computed here in Python, never by AI.
"""

import re
from collections import Counter

HONEST_LIMIT_EN = (
    "Honest limit: the app cannot hear the audio. It only points at lines "
    "that look suspicious — repeated, impossible, wrongly written, or "
    "off-topic. A person must listen / read and confirm every line before "
    "anything is fixed or dropped. Nothing is deleted automatically."
)
HONEST_LIMIT_MM = (
    "အမှန်အတိုင်း ပြောရရင် — app က အသံကို မကြားနိုင်ပါ။ သံသယဖြစ်စရာ "
    "စာကြောင်းတွေကိုပဲ ညွှန်ပြပေးနိုင်ပါတယ်။ တစ်ခုခု ပြင်တာ၊ ဖယ်တာမလုပ်ခင် "
    "လူကိုယ်တိုင် နားထောင်/ဖတ်ပြီး အတည်ပြုရပါမယ်။ အလိုအလျောက် ဘာမှ မဖျက်ပါ။"
)

# Same label styles as app.py _QC_SPEAKER_RE / _EV_TURN_RE (office30):
# optional [MM:SS] / [HH:MM:SS] timestamp, **…:** / […] wrappers.
_TURN_RE = re.compile(
    r"^\s*(?:\[(\d{1,3}):(\d{2})(?::(\d{2}))?\]\s*)?"
    r"(?:\*\*|\[)?(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)"
    r"(?:\*\*|\])?\s*:\s*(.*)$",
    re.IGNORECASE,
)
_TIME_ONLY_RE = re.compile(r"^\s*\[(\d{1,3}):(\d{2})(?::(\d{2}))?\]\s*(.*)$")

# DOCX-table transcripts flattened to text: cells joined by tab / pipe /
# spaces, e.g. "00:12\tSpeaker 1\t\t<body>", "00:12 | Speaker 1 | | <body>",
# "00:12 Speaker 1 <body>". Optional empty/name cell before the body.
_TABLE_TURN_RE = re.compile(
    r"^\s*\[?(\d{1,3}):(\d{2})(?::(\d{2}))?\]?"
    r"(?:\s*[|\t]\s*|\s+)"
    r"(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)"
    r"(?:\s*[|\t]\s*(?:[^\t|]{0,40}?)\s*[|\t]\s*|\s*[|\t]\s*|\s+)"
    r"(.+)$",
    re.IGNORECASE,
)

# Header / format lines (table headings etc.) are not speech. A short line
# made only of format words must never be flagged as repeated speech —
# real test 2026-12-12: one 23-char header line repeated per table caused
# 41 of 61 flags.
_FORMAT_WORDS = {
    "time", "timestamp", "speaker", "speakers", "name", "text",
    "transcript", "transcription", "content", "turn", "no", "number",
    "role", "department", "group", "piece", "file", "note", "notes",
    "အချိန်", "ပြောသူ", "အမည်", "စာသား",
}


def _is_format_line(body):
    """True for short header/format lines, e.g. 'Time Speaker Name Text'."""
    norm = _norm(body)
    if not norm or len(norm) >= 40:
        return False
    words = norm.split()
    return bool(words) and all(w in _FORMAT_WORDS for w in words)

_MODERATOR_LABELS = {"moderator", "interviewer", "မေးသူ"}

# Scripts that should never appear in a Myanmar/English transcript.
_WRONG_SCRIPT_RANGES = (
    ("Cyrillic", "Ѐ-ӿ"), ("Arabic", "؀-ۿ"), ("Devanagari", "ऀ-ॿ"),
    ("CJK", "一-鿿"), ("Hangul", "가-힯"), ("Thai", "฀-๿"),
    ("Hebrew", "֐-׿"), ("Greek", "Ͱ-Ͽ"),
)
_WRONG_SCRIPT_RE = re.compile(
    "[" + "".join(r for _n, r in _WRONG_SCRIPT_RANGES) + "]")

_MYANMAR_RE = re.compile(r"[က-႟]")
_LATIN_RE = re.compile(r"[A-Za-z]")

# Myanmar combining signs that cannot stand alone / follow a space.
_MM_DEPENDENT = "ာိီုူေဲံ့း္်ျွှ"  # vowel signs, medials, asat, virama…
_MM_CONSONANT = re.compile(r"[က-အ]")
# Impossible sequences: virama/asat followed by a vowel sign, doubled
# vowel signs of the same kind, dependent sign after whitespace/start.
_MM_BAD_SEQ = [
    (re.compile(r"[့း]\s*[ာိီုူေ]"), "tone mark before vowel sign"),
    (re.compile(r"်[ာိီုူေဲံ]"), "asat (်) followed by vowel sign"),
    (re.compile(r"္(?![က-အ])"), "virama (္) not stacking a consonant"),
    (re.compile(r"(^|\s)[ာိီုူေဲံ့း]"), "dependent vowel sign with no consonant"),
    (re.compile(r"([ာိီုူေဲံ့း])\1"), "doubled vowel/tone sign"),
    (re.compile(r"[ျြွှ]{3,}"), "three or more medials stacked"),
]

_LATIN_GIBBERISH_RE = re.compile(r"\b(?=[A-Za-z]{6,}\b)[bcdfghjklmnpqrstvwxz]{6,}\b", re.I)
_REPEAT_LETTER_RE = re.compile(r"([A-Za-zက-႟])\1{4,}")


def _ts_to_seconds(a, b, c):
    a, b = int(a), int(b)
    if c is not None:
        return a * 3600 + b * 60 + int(c)
    return a * 60 + b


def parse_lines(text):
    """Split transcript text into line dicts.

    Each: {no (1-based), raw, time_s (float|None), time_str, speaker, body}.
    Lines without a speaker label keep speaker='' and body=raw stripped.
    """
    out = []
    for i, raw in enumerate(str(text or "").splitlines(), start=1):
        m = _TURN_RE.match(raw)
        if m:
            t = None
            if m.group(1) is not None:
                t = _ts_to_seconds(m.group(1), m.group(2), m.group(3))
            out.append({
                "no": i, "raw": raw, "time_s": t,
                "time_str": _fmt_time(t),
                "speaker": re.sub(r"\s+", " ", m.group(4)).strip(),
                "body": (m.group(5) or "").strip(),
            })
            continue
        mt = _TABLE_TURN_RE.match(raw)
        if mt and not _is_format_line(raw):
            t = _ts_to_seconds(mt.group(1), mt.group(2), mt.group(3))
            out.append({
                "no": i, "raw": raw, "time_s": t,
                "time_str": _fmt_time(t),
                "speaker": re.sub(r"\s+", " ", mt.group(4)).strip(),
                "body": (mt.group(5) or "").strip(),
            })
            continue
        m2 = _TIME_ONLY_RE.match(raw)
        if m2:
            t = _ts_to_seconds(m2.group(1), m2.group(2), m2.group(3))
            out.append({"no": i, "raw": raw, "time_s": t,
                        "time_str": _fmt_time(t), "speaker": "",
                        "body": (m2.group(4) or "").strip()})
            continue
        out.append({"no": i, "raw": raw, "time_s": None, "time_str": "",
                    "speaker": "", "body": raw.strip()})
    return out


def rows_to_text(rows):
    """DOCX-table transcript rows -> canonical '[MM:SS] Speaker N: body'.

    rows: iterable of cell-text sequences (e.g. python-docx table rows).
    Header rows (Time/Speaker/…/Text) and empty rows are skipped, so the
    header never enters the transcript as a repeated 'sentence'. A row
    with no recognisable time/speaker keeps its longest cell as body.
    """
    out = []
    for row in rows or []:
        cells = [str(c or "").strip() for c in row]
        if not any(cells) or _is_format_line(" ".join(cells)):
            continue
        time_s, speaker, body = None, "", ""
        rest = []
        for cell in cells:
            m = re.fullmatch(r"\[?(\d{1,3}):(\d{2})(?::(\d{2}))?\]?", cell)
            if m and time_s is None:
                time_s = _ts_to_seconds(m.group(1), m.group(2), m.group(3))
            elif re.fullmatch(
                    r"(Speaker\s*\d+|Moderator|Respondent|Interviewer|"
                    r"ဖြေသူ|မေးသူ)", cell, re.IGNORECASE) and not speaker:
                speaker = re.sub(r"\s+", " ", cell)
            elif cell:
                rest.append(cell)
        if rest:
            body = max(rest, key=len)
        if not body:
            continue
        prefix = f"[{_fmt_time(time_s)}] " if time_s is not None else ""
        if speaker:
            prefix += f"{speaker}: "
        out.append(prefix + body)
    return "\n".join(out)


def _fmt_time(t):
    if t is None:
        return ""
    t = int(t)
    if t >= 3600:
        return f"{t // 3600:02d}:{(t % 3600) // 60:02d}:{t % 60:02d}"
    return f"{t // 60:02d}:{t % 60:02d}"


def _norm(s):
    return re.sub(r"\s+", " ", re.sub(r"[^\wက-႟ ]", "", str(s or "").lower())).strip()


def _flag(flags, line, category, reason, detail=""):
    flags.append({
        "line": line["no"], "time": line["time_str"],
        "speaker": line["speaker"], "category": category,
        "reason": reason, "detail": detail,
        "text": line["body"][:300],
    })


def _edit_distance(a, b, cap=2):
    if abs(len(a) - len(b)) > cap:
        return cap + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1,
                           prev[j - 1] + (ca != cb)))
        prev = cur
        if min(prev) > cap:
            return cap + 1
    return prev[-1]


def check_piece(text, audio_seconds=None, word_list=None, topic_words=None,
                max_chars_per_second=40.0, long_block_lines=8):
    # 40 chars/s: real FGD test 2026-12-12 median 17.6, p90 23.4 chars/s
    # (Myanmar incl. spaces, rounded turn timestamps) — 25 flagged 116
    # genuine turns. 40 is >2x median; invented bursts run far higher.
    """Python checks on one transcript piece. No AI. Returns flag dicts:
    {line, time, speaker, category, reason, detail, text}.
    category: 'made_up' | 'wrong' | 'off_topic'.

    word_list: project words (brand names, numbers as strings) the text
    must match. topic_words: DG/brief/codebook words for off-topic check.
    audio_seconds: real audio length when known.
    """
    lines = parse_lines(text)
    flags = []
    # header/format lines are not speech — never checked, never flagged
    content = [ln for ln in lines
               if ln["body"] and not _is_format_line(ln["body"])]
    if not content:
        return flags

    # ---------- A1 made-up: repetition loops ----------
    norms = [_norm(ln["body"]) for ln in content]
    # same line repeated consecutively (>=2 extra copies = loop)
    run = 1
    for i in range(1, len(content)):
        # Same short line from DIFFERENT speakers in a row is genuine
        # agreement in a group discussion, not a loop. Flag consecutive
        # repeats only from the same speaker, or long lines (>=40 chars)
        # whoever they are attributed to.
        same_speaker = (content[i]["speaker"]
                        and content[i]["speaker"] == content[i - 1]["speaker"])
        if (norms[i] and norms[i] == norms[i - 1] and len(norms[i]) >= 8
                and (same_speaker or len(norms[i]) >= 40
                     or not content[i]["speaker"])):
            run += 1
            if run >= 3:
                _flag(flags, content[i], "made_up", "repeated_loop",
                      f"same line repeated {run} times in a row")
        else:
            run = 1
    # phrase loop inside one line: a 3+ word phrase repeated >=3 times
    for ln in content:
        words = _norm(ln["body"]).split()
        # single word looped consecutively (ကောင်းပါတယ် ကောင်းပါတယ် …)
        _run = 1
        for _i in range(1, len(words)):
            _run = _run + 1 if words[_i] == words[_i - 1] and len(words[_i]) >= 3 else 1
            if _run >= 4:
                _flag(flags, ln, "made_up", "word_loop",
                      f"word repeated {_run} times in a row: {words[_i][:40]}")
                break
        if len(words) < 9:
            continue
        for size in (4, 3):
            grams = [" ".join(words[j:j + size])
                     for j in range(len(words) - size + 1)]
            top, n = Counter(grams).most_common(1)[0]
            if n >= 3:
                _flag(flags, ln, "made_up", "phrase_loop",
                      f"phrase repeated {n} times: {top[:60]}")
                break
    # Same sentence returning many times across the piece (non-consecutive).
    # Only longer content lines (>=40 chars): short repeated lines are
    # usually agreement, moderator prompts, or format/header text — the
    # 2026-12-12 real test false positives were exactly that. Consecutive
    # loops above still catch short-line repetition abuse.
    sent_counts = Counter(n for n in norms if len(n) >= 40)
    seen_count = Counter()
    for ln, nrm in zip(content, norms):
        if len(nrm) >= 40 and sent_counts[nrm] >= 4:
            seen_count[nrm] += 1
            if seen_count[nrm] >= 3:  # first two may be genuine agreement
                _flag(flags, ln, "made_up", "repeated_sentence",
                      f"this sentence appears {sent_counts[nrm]} times in the piece")

    # ---------- A1 made-up: timestamps ----------
    prev_t = None
    prev_line = None
    for ln in content:
        t = ln["time_s"]
        if t is None:
            continue
        if audio_seconds and t > float(audio_seconds) + 1:
            _flag(flags, ln, "made_up", "timestamp_past_audio",
                  f"{ln['time_str']} is past the audio length "
                  f"({_fmt_time(float(audio_seconds))})")
        if prev_t is not None and t < prev_t - 1:
            _flag(flags, ln, "made_up", "timestamp_backwards",
                  f"time goes backwards: {_fmt_time(prev_t)} -> {ln['time_str']}")
        # chars-per-second burst between this line and the previous timed line
        if prev_t is not None and prev_line is not None and t > prev_t:
            chars = len(prev_line["body"])
            cps = chars / (t - prev_t)
            if chars >= 60 and cps > max_chars_per_second:
                _flag(flags, prev_line, "made_up", "speech_too_fast",
                      f"{chars} chars in {int(t - prev_t)}s "
                      f"({cps:.0f} chars/s — faster than speech)")
        prev_t, prev_line = t, ln

    # ---------- A1 made-up: long block, no speaker change, at the end ----
    blocks = []  # (speaker, [lines])
    for ln in content:
        if blocks and ln["speaker"] and ln["speaker"] == blocks[-1][0]:
            blocks[-1][1].append(ln)
        elif ln["speaker"]:
            blocks.append((ln["speaker"], [ln]))
        elif blocks:
            blocks[-1][1].append(ln)
    if blocks:
        spk, blk = blocks[-1]
        total_chars = sum(len(x["body"]) for x in blk)
        # Pieces are cut mid-discussion, so the final speaker simply
        # continuing is normal. Flag only a genuinely long invented-
        # looking ending: many lines AND a lot of text.
        if len(blk) >= long_block_lines and total_chars >= 1500:
            _flag(flags, blk[0], "made_up", "long_end_block",
                  f"final block: {len(blk)} lines / {total_chars} chars from "
                  f"{spk} with no speaker change — check for invented ending")
    for spk, blk in blocks[:-1]:
        if len(blk) >= long_block_lines + 6:
            _flag(flags, blk[0], "made_up", "long_block",
                  f"{len(blk)} lines from {spk} with no speaker change")

    # ---------- A1 made-up: wrong script / language ----------
    mm_total = sum(len(_MYANMAR_RE.findall(ln["body"])) for ln in content)
    latin_total = sum(len(_LATIN_RE.findall(ln["body"])) for ln in content)
    piece_is_myanmar = mm_total >= latin_total
    for ln in content:
        body = ln["body"]
        bad = _WRONG_SCRIPT_RE.search(body)
        if bad:
            _flag(flags, ln, "made_up", "wrong_script",
                  f"character from another script: {bad.group(0)!r}")
            continue
        if piece_is_myanmar and len(body) >= 60:
            mm = len(_MYANMAR_RE.findall(body))
            lat = len(_LATIN_RE.findall(body))
            if lat >= 40 and mm == 0:
                _flag(flags, ln, "made_up", "wrong_language",
                      "long English-only line inside a Myanmar transcript")

    # ---------- A2 wrong: broken Myanmar / Latin gibberish ----------
    for ln in content:
        body = ln["body"]
        for rx, why in _MM_BAD_SEQ:
            if rx.search(body):
                _flag(flags, ln, "wrong", "broken_myanmar", why)
                break
        if _REPEAT_LETTER_RE.search(body):
            _flag(flags, ln, "wrong", "repeated_letters",
                  "same letter repeated 5+ times")
        gib = _LATIN_GIBBERISH_RE.search(body)
        if gib:
            _flag(flags, ln, "wrong", "latin_gibberish",
                  f"unreadable Latin word: {gib.group(0)[:30]}")

    # ---------- A2 wrong: word list contradictions ----------
    words = [str(w).strip() for w in (word_list or []) if str(w).strip()]
    if words:
        correct = {w.lower() for w in words}
        brand_words = [w for w in words if not w.replace(",", "").isdigit()
                       and len(w) >= 4]
        number_words = [w.replace(",", "") for w in words
                        if w.replace(",", "").isdigit()]
        for ln in content:
            body = ln["body"]
            body_ascii = body.translate(str.maketrans("၀၁၂၃၄၅၆၇၈၉", "0123456789"))
            tokens = re.findall(r"[A-Za-z][A-Za-z\-']{2,}|[က-႟]{4,}|\d[\d,]*", body_ascii)
            for tok in tokens:
                low = tok.lower()
                if low in correct:
                    continue
                if tok.replace(",", "").isdigit():
                    num = tok.replace(",", "")
                    for want in number_words:
                        if (len(num) == len(want) and num != want
                                and sum(a != b for a, b in zip(num, want)) == 1):
                            _flag(flags, ln, "wrong", "number_mismatch",
                                  f"number {tok} — project word list has {want}")
                            break
                    continue
                for want in brand_words:
                    if _edit_distance(low, want.lower()) <= (1 if len(want) < 7 else 2):
                        _flag(flags, ln, "wrong", "word_mismatch",
                              f"{tok!r} — project word list has {want!r}")
                        break

    # ---------- A2 wrong: speaker label appearing once ----------
    # Per piece, a quiet participant speaking once is normal (real test:
    # 49 such flags, all noise). Flag only a one-off label that is also
    # out of range — e.g. Speaker 9 in a piece with Speakers 1-3 — which
    # looks like a mislabelled/invented speaker.
    spk_counts = Counter(ln["speaker"] for ln in content if ln["speaker"])
    if len(spk_counts) >= 3:
        nums = [int(m.group(1)) for s in spk_counts
                for m in [re.fullmatch(r"Speaker\s*(\d+)", s, re.I)] if m]
        for ln in content:
            spk = ln["speaker"]
            m = re.fullmatch(r"Speaker\s*(\d+)", spk or "", re.I)
            others = [n for n in nums if m and n != int(m.group(1))]
            if (spk and spk_counts[spk] == 1 and m and others
                    and int(m.group(1)) > max(others) + 2
                    and spk.lower() not in _MODERATOR_LABELS):
                _flag(flags, ln, "wrong", "speaker_once",
                      f"{spk} appears only once and is outside the "
                      f"piece's speaker range")

    # ---------- A3 off-topic ----------
    topics = [str(w).strip().lower() for w in (topic_words or [])
              if len(str(w).strip()) >= 3]
    if topics:
        after_question = False
        for ln in content:
            spk = ln["speaker"].lower()
            if spk in _MODERATOR_LABELS:
                after_question = True
                continue
            if not after_question or not ln["speaker"]:
                continue
            body = ln["body"]
            if len(body) < 60:
                continue
            low = body.lower()
            if not any(t in low for t in topics):
                _flag(flags, ln, "off_topic", "no_topic_overlap",
                      "long answer with no DG/brief/codebook word in it")

    # one flag per (line, reason); sort by line
    seen, out = set(), []
    for f in sorted(flags, key=lambda x: (x["line"], x["category"], x["reason"])):
        key = (f["line"], f["reason"])
        if key not in seen:
            seen.add(key)
            out.append(f)
    return out


# ---------- B. Optional AI second pass (marks only, never rewrites) ----------

def build_ai_prompt(text, topic_hint=""):
    """Prompt for ONE AI call on one piece. Model returns line numbers +
    reason only. It must never rewrite or invent text."""
    lines = parse_lines(text)
    numbered = "\n".join(
        f"{ln['no']}: [{ln['time_str'] or '--:--'}] {ln['speaker'] or '-'}: {ln['body']}"
        for ln in lines if ln["body"])
    hint = f"\nDiscussion topic hint: {topic_hint}\n" if topic_hint else ""
    return (
        "You are checking a machine transcript for transcription mistakes. "
        "You cannot hear the audio.\n"
        "Mark ONLY lines that look like: made-up/invented text, wrongly "
        "heard words, or off-topic text that does not belong in this "
        "discussion.\n"
        "Rules: do NOT rewrite any line. Do NOT invent corrected text. "
        "Return ONLY lines in this exact format, one per suspicious line:\n"
        "LINE <number> | <made_up|wrong|off_topic> | <short reason>\n"
        "If nothing is suspicious, return exactly: NONE\n"
        f"{hint}\nTranscript (numbered):\n{numbered}\n"
    )


_AI_LINE_RE = re.compile(
    r"LINE\s+(\d+)\s*\|\s*(made_up|wrong|off_topic)\s*\|\s*(.+)", re.IGNORECASE)


def parse_ai_response(response, text):
    """Parse the AI marking response into flag dicts. Lines that do not
    exist in the piece are dropped — the model cannot invent lines."""
    by_no = {ln["no"]: ln for ln in parse_lines(text)}
    flags = []
    for m in _AI_LINE_RE.finditer(str(response or "")):
        no = int(m.group(1))
        if no not in by_no:
            continue
        ln = by_no[no]
        flags.append({
            "line": no, "time": ln["time_str"], "speaker": ln["speaker"],
            "category": m.group(2).lower(), "reason": "ai_marked",
            "detail": m.group(3).strip()[:200], "text": ln["body"][:300],
        })
    return flags


def run_ai_pass(text, ask_fn, topic_hint=""):
    """One AI call for one piece. ask_fn(prompt) -> str (or (str, model)).
    Caller counts Usage. Returns flag dicts; [] when model says NONE.
    Raises whatever ask_fn raises — caller shows the error."""
    resp = ask_fn(build_ai_prompt(text, topic_hint=topic_hint))
    if isinstance(resp, tuple):
        resp = resp[0]
    if not resp or str(resp).strip().upper() == "NONE":
        return []
    return parse_ai_response(resp, text)


# ---------- C. Review table + decisions ----------

def build_review_rows(flags, text):
    """Merge flags into one review row per flagged line:
    {line, time, speaker, categories, reasons, text, action:'keep'}.
    The researcher changes action to 'fix' or 'drop' per row."""
    by_line = {}
    for f in flags or []:
        row = by_line.setdefault(f["line"], {
            "line": f["line"], "time": f.get("time", ""),
            "speaker": f.get("speaker", ""), "categories": [],
            "reasons": [], "text": f.get("text", ""), "action": "keep",
            "fix_text": "",
        })
        if f["category"] not in row["categories"]:
            row["categories"].append(f["category"])
        reason = f["reason"] + (f" — {f['detail']}" if f.get("detail") else "")
        if reason not in row["reasons"]:
            row["reasons"].append(reason)
    return [by_line[k] for k in sorted(by_line)]


def _rebuild_line(orig, new_body):
    """Keep the original [time] Speaker: prefix, replace only the body."""
    m = _TURN_RE.match(orig["raw"])
    if m:
        prefix = orig["raw"][:len(orig["raw"]) - len(m.group(5) or "")]
        return prefix + new_body
    m2 = _TIME_ONLY_RE.match(orig["raw"])
    if m2:
        prefix = orig["raw"][:len(orig["raw"]) - len(m2.group(4) or "")]
        return prefix + new_body
    mt = _TABLE_TURN_RE.match(orig["raw"])
    if mt:
        prefix = orig["raw"][:len(orig["raw"]) - len(mt.group(5) or "")]
        return prefix + new_body
    return new_body


def apply_decisions(text, decisions):
    """Apply researcher decisions to a COPY. Original text is untouched.

    decisions: {line_no: {'action': 'keep'|'fix'|'drop', 'text': fixed_body}}
               or {line_no: 'keep'|'fix'|'drop'} ('fix' needs text, so a
               bare 'fix' without text keeps the line and is counted kept).
    Returns (cleaned_text, audit_list, counts).
    audit_list: dropped/fixed entries {line, time, speaker, action,
    before, after}. counts: {flagged, kept, fixed, dropped} — Python.
    """
    lines = parse_lines(text)
    by_no = {ln["no"]: ln for ln in lines}
    decisions = decisions or {}
    out, audit = [], []
    counts = {"flagged": len(decisions), "kept": 0, "fixed": 0, "dropped": 0}
    for ln in lines:
        dec = decisions.get(ln["no"], decisions.get(str(ln["no"])))
        if dec is None:
            out.append(ln["raw"])
            continue
        if isinstance(dec, str):
            dec = {"action": dec, "text": ""}
        action = str(dec.get("action", "keep")).lower()
        fix_text = str(dec.get("text", "") or "").strip()
        if action == "drop":
            counts["dropped"] += 1
            audit.append({"line": ln["no"], "time": ln["time_str"],
                          "speaker": ln["speaker"], "action": "drop",
                          "before": ln["raw"], "after": ""})
            continue
        if action == "fix" and fix_text:
            new_raw = _rebuild_line(ln, fix_text)
            counts["fixed"] += 1
            audit.append({"line": ln["no"], "time": ln["time_str"],
                          "speaker": ln["speaker"], "action": "fix",
                          "before": ln["raw"], "after": new_raw})
            out.append(new_raw)
            continue
        counts["kept"] += 1
        out.append(ln["raw"])
    # lines in decisions that do not exist are ignored, never invented
    counts["flagged"] = sum(1 for k in decisions
                            if int(k) in by_no) if decisions else 0
    return "\n".join(out), audit, counts


def summarize_flags(flags):
    """Python counts by category: {total, made_up, wrong, off_topic, lines}."""
    c = Counter(f["category"] for f in flags or [])
    return {
        "total": len(flags or []),
        "made_up": c.get("made_up", 0),
        "wrong": c.get("wrong", 0),
        "off_topic": c.get("off_topic", 0),
        "lines": len({f["line"] for f in flags or []}),
    }


# ---------- D. Gemini meaning pass (suggestions only, human decides) ----------
# Owner direction 2026-12-12: in the cleanse step Gemini can make
# speech-form text meaning-correct better. It SUGGESTS a cleaned body
# per flagged line; a person approves / edits / rejects every line.
# Nothing is auto-applied and the original is never touched — the
# cleaned copy is built by apply_decisions() from approved lines only.

MEANING_MAX_LINES = 20      # flagged lines per AI call
MEANING_MAX_CHARS = 6000    # prompt body budget per AI call


def _flagged_line_nos(flags):
    return sorted({int(f["line"]) for f in flags or []
                   if str(f.get("line", "")).isdigit()})


def chunk_flagged_lines(text, flags, max_lines=MEANING_MAX_LINES,
                        max_chars=MEANING_MAX_CHARS):
    """Group flagged lines into AI-call chunks (line dicts + reasons).
    Returns list of lists of {line,time,speaker,body,reasons}."""
    by_no = {ln["no"]: ln for ln in parse_lines(text)}
    reasons = {}
    for f in flags or []:
        reasons.setdefault(int(f["line"]), []).append(
            f["reason"] + (f" — {f['detail']}" if f.get("detail") else ""))
    items = []
    for no in _flagged_line_nos(flags):
        ln = by_no.get(no)
        if ln is None or not ln["body"]:
            continue
        items.append({"line": no, "time": ln["time_str"],
                      "speaker": ln["speaker"], "body": ln["body"],
                      "reasons": reasons.get(no, [])})
    chunks, cur, cur_chars = [], [], 0
    for it in items:
        size = len(it["body"]) + 80
        if cur and (len(cur) >= max_lines or cur_chars + size > max_chars):
            chunks.append(cur)
            cur, cur_chars = [], 0
        cur.append(it)
        cur_chars += size
    if cur:
        chunks.append(cur)
    return chunks


def estimate_meaning_calls(text, flags):
    """AI calls the meaning pass will spend (Python count, for the
    quota warning shown BEFORE the button spends anything)."""
    return len(chunk_flagged_lines(text, flags))


def build_meaning_prompt(chunk, topic_hint="", word_list=None):
    """Prompt for ONE chunk. Model returns a suggested clean body per
    line, or KEEP. It must never invent content, speaker or time."""
    rows = "\n".join(
        f"LINE {it['line']} [{it['time'] or '--:--'}] "
        f"{it['speaker'] or '-'} (flagged: {'; '.join(it['reasons']) or '-'})"
        f"\n  {it['body']}"
        for it in chunk)
    hint = f"\nDiscussion topic hint: {topic_hint}\n" if topic_hint else ""
    words = [str(w).strip() for w in (word_list or []) if str(w).strip()]
    word_hint = (f"\nProject words (use these exact spellings): "
                 f"{', '.join(words)}\n" if words else "")
    return (
        "You are helping clean a machine transcript of spoken Myanmar "
        "(with some English). You cannot hear the audio.\n"
        "For EACH numbered line below, suggest the most likely correct "
        "speech-form text: fix transcription errors, broken Myanmar "
        "spelling/syllables, wrongly heard words and garbled English, "
        "so the MEANING is correct and natural as spoken.\n"
        "Rules — never break these:\n"
        "- Keep the speaker's meaning. Do NOT add new content, facts, "
        "names, numbers or sentences that are not in the line.\n"
        "- Do NOT change numbers, names or brand words unless the line "
        "itself clearly garbles them; then use the project word list.\n"
        "- If a word is too uncertain to fix, write [unclear] in its "
        "place — never guess.\n"
        "- Keep the same language mix (Myanmar stays Myanmar, English "
        "words stay English). Do not translate.\n"
        "- Body text only: no speaker label, no timestamp.\n"
        "- If the line is already correct, answer KEEP.\n"
        "Return ONLY one line per input line, exact format:\n"
        "LINE <number> | <suggested clean body, or KEEP> | <short reason>\n"
        f"{hint}{word_hint}\nFlagged lines:\n{rows}\n"
    )


_MEANING_LINE_RE = re.compile(r"^LINE\s+(\d+)\s*\|\s*(.*?)\s*(?:\|\s*(.*))?$",
                              re.IGNORECASE | re.MULTILINE)


def _strip_speaker_prefix(body):
    """Drop a speaker/time prefix if the model added one anyway."""
    body = str(body or "").strip().strip('"').strip()
    m = _TURN_RE.match(body)
    if m:
        return (m.group(5) or "").strip()
    m2 = _TIME_ONLY_RE.match(body)
    if m2:
        return (m2.group(4) or "").strip()
    return body


def parse_meaning_response(response, chunk):
    """Parse suggestions for one chunk. Invented line numbers and
    empty suggestions are dropped; KEEP means no change suggested.
    Returns {line_no: {suggested, reason, keep}}."""
    wanted = {it["line"]: it for it in chunk}
    out = {}
    for m in _MEANING_LINE_RE.finditer(str(response or "")):
        no = int(m.group(1))
        if no not in wanted or no in out:
            continue  # invented / duplicate line — never accepted
        suggested = _strip_speaker_prefix(m.group(2))
        reason = str(m.group(3) or "").strip()[:200]
        if not suggested:
            continue
        if suggested.upper() == "KEEP":
            out[no] = {"suggested": wanted[no]["body"], "reason": reason,
                       "keep": True}
        else:
            out[no] = {"suggested": suggested, "reason": reason,
                       "keep": suggested == wanted[no]["body"]}
    return out


def run_meaning_pass(text, flags, ask_fn, topic_hint="", word_list=None,
                     progress_fn=None):
    """Gemini meaning suggestions for flagged lines, chunked.

    ask_fn(prompt) -> str (or (str, model)); caller counts Usage.
    Returns (suggestions, meta):
      suggestions {line_no: {original, suggested, reason, keep,
                             time, speaker}}
      meta {calls, chunks, flagged, suggested, keep, missing, errors}
    A failed chunk is recorded in meta['errors'] and its lines stay
    without a suggestion — nothing is invented to fill the gap.
    Suggestions are NEVER applied here; see decisions_from_suggestions.
    """
    chunks = chunk_flagged_lines(text, flags)
    suggestions, errors, calls = {}, [], 0
    for idx, chunk in enumerate(chunks, start=1):
        if progress_fn:
            progress_fn(idx, len(chunks))
        try:
            resp = ask_fn(build_meaning_prompt(
                chunk, topic_hint=topic_hint, word_list=word_list))
            calls += 1
            if isinstance(resp, tuple):
                resp = resp[0]
        except Exception as exc:  # quota etc. — keep finished chunks
            calls += 1
            errors.append(f"chunk {idx}/{len(chunks)}: "
                          f"{type(exc).__name__}: {str(exc)[:160]}")
            continue
        parsed = parse_meaning_response(resp, chunk)
        for it in chunk:
            got = parsed.get(it["line"])
            if got is None:
                continue
            suggestions[it["line"]] = {
                "original": it["body"], "suggested": got["suggested"],
                "reason": got["reason"], "keep": got["keep"],
                "time": it["time"], "speaker": it["speaker"]}
    flagged = sum(len(c) for c in chunks)
    meta = {"calls": calls, "chunks": len(chunks), "flagged": flagged,
            "suggested": sum(1 for s in suggestions.values()
                             if not s["keep"]),
            "keep": sum(1 for s in suggestions.values() if s["keep"]),
            "missing": flagged - len(suggestions), "errors": errors}
    return suggestions, meta


def decisions_from_suggestions(suggestions, choices):
    """Human choices -> apply_decisions() input. Never auto-apply:
    a line changes ONLY when the person chose approve or edit.

    choices: {line_no: {'action': 'approve'|'edit'|'reject'|'drop',
                        'text': edited_body}}
    approve -> fix with the Gemini suggestion; edit -> fix with the
    person's text (falls back to suggestion if blank); reject / no
    choice -> keep original; drop -> drop line.
    """
    decisions = {}
    for no, sug in (suggestions or {}).items():
        choice = (choices or {}).get(no, (choices or {}).get(str(no))) or {}
        if isinstance(choice, str):
            choice = {"action": choice, "text": ""}
        action = str(choice.get("action", "reject")).lower()
        if action == "approve" and not sug.get("keep"):
            decisions[int(no)] = {"action": "fix",
                                  "text": sug["suggested"]}
        elif action == "edit":
            edited = str(choice.get("text", "") or "").strip()
            decisions[int(no)] = {"action": "fix",
                                  "text": edited or sug["suggested"]}
        elif action == "drop":
            decisions[int(no)] = {"action": "drop", "text": ""}
        else:  # reject / approve-KEEP / anything else: original stays
            decisions[int(no)] = {"action": "keep", "text": ""}
    return decisions
