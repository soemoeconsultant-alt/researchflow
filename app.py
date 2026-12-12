import os
import re
import time
import csv
import json
import html
import datetime
import hashlib
import shutil
import subprocess
import unicodedata
from zoneinfo import ZoneInfo
from html.parser import HTMLParser
import pandas as pd
import streamlit as st
import rf_design as rf  # design copy: look only
# A running server keeps the rf_design it imported first; after a release only app.py was re-read,
# so the new look did not arrive (v3.61 — the 80% shrink never went live). Re-read the module
# whenever its file is not the one in memory. KEPT in v3.64 (not removed): the v3.61 failure is
# evidence the server can keep a stale design file, and this block is the only fix for that.
try:
    import hashlib as _rf_hl, importlib as _rf_il
    with open(rf.__file__, "rb") as _rf_f:
        _rf_h = _rf_hl.md5(_rf_f.read()).hexdigest()
    if getattr(rf, "_rf_src_hash", None) != _rf_h:
        rf = _rf_il.reload(rf)
        rf._rf_src_hash = _rf_h
except Exception:
    pass
# office-ui start
import rf_office as rfo  # Office look + analysis helpers (new file, look/helpers only)
try:
    with open(rfo.__file__, "rb") as _rfo_f:
        _rfo_h = _rf_hl.md5(_rfo_f.read()).hexdigest()
    if getattr(rfo, "_rf_src_hash", None) != _rfo_h:
        rfo = _rf_il.reload(rfo)
        rfo._rf_src_hash = _rfo_h
except Exception:
    pass
# office11: Part B (rf_persona) + the helper's Parts C (rf_audit) and D (rf_infographic).
# Each import is guarded on its own: a fault in one of these files never stops the rest of the app.
rfp = rfc = rfd = rfu = rft = rfteam = rfde = rfpr = rfcl = rfch = rftr = rfth = None
_rf_side_err = {}
for _rf_side in ("rf_persona", "rf_audit", "rf_infographic", "rf_usage", "rf_templates", "rf_team", "rf_design_export", "rf_persona_report", "rf_cleanse", "rf_charts_page", "rf_slide_picker", "rf_translate", "rf_themes_extract"):
    try:
        _rf_side_mod = _rf_il.import_module(_rf_side)
        with open(_rf_side_mod.__file__, "rb") as _rf_side_f:
            _rf_side_h = _rf_hl.md5(_rf_side_f.read()).hexdigest()
        if getattr(_rf_side_mod, "_rf_src_hash", None) != _rf_side_h:
            _rf_side_mod = _rf_il.reload(_rf_side_mod)
            _rf_side_mod._rf_src_hash = _rf_side_h
        if _rf_side == "rf_persona":
            rfp = _rf_side_mod
        elif _rf_side == "rf_audit":
            rfc = _rf_side_mod
        elif _rf_side == "rf_infographic":
            rfd = _rf_side_mod
        elif _rf_side == "rf_usage":
            rfu = _rf_side_mod  # office23: Usage hook (item 24)
        elif _rf_side == "rf_templates":
            rft = _rf_side_mod  # office24: Templates apply caller (item 20)
        elif _rf_side == "rf_team":
            rfteam = _rf_side_mod  # office25: Team save caller (item 22)
        elif _rf_side == "rf_design_export":
            rfde = _rf_side_mod  # office31: design-system report export
        elif _rf_side == "rf_persona_report":
            rfpr = _rf_side_mod  # office33: persona deck/docx + clean exports (blockers 3-6)
        elif _rf_side == "rf_cleanse":
            rfcl = _rf_side_mod  # office35: transcript mistake checks (3.2)
        elif _rf_side == "rf_charts_page":
            rfch = _rf_side_mod  # office40: Charts from saved survey files
        elif _rf_side == "rf_translate":
            rftr = _rf_side_mod  # office44: transcript translation (3.2)
        elif _rf_side == "rf_themes_extract":
            rfth = _rf_side_mod  # office45: theme picker/highlight/selection (3.3)
    except Exception as _rf_side_e:
        _rf_side_err[_rf_side] = f"{type(_rf_side_e).__name__}: {str(_rf_side_e)[:200]}"
# office-ui end
from pathlib import Path
from google import genai
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION,
                             XL_LEGEND_POSITION, XL_TICK_MARK)
from pptx.oxml.ns import qn
from docx import Document
from docx.shared import RGBColor as DocxRGBColor

def _rf_page_icon():
    """App icon (gold brain on dark green), kept as base64 text beside app.py; falls back to the emoji."""
    try:
        import base64 as _b64, io as _io
        from PIL import Image as _Img
        _p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rf_icon_b64.txt")
        with open(_p, "r", encoding="ascii") as _f:
            return _Img.open(_io.BytesIO(_b64.b64decode(_f.read().strip())))
    except Exception:
        return "🔮"

st.set_page_config(
    page_title="ResearchFlow Master | AI Market Research",
    page_icon=_rf_page_icon(),
    layout="wide"
)
# office6: one (usually empty) style element; after a page change it hides the previous page's leftovers
try:
    rfo.nav_veil()
    rfo.act_begin()  # office7: a ribbon action lives for one run only
except Exception:
    pass

# App version — shown in the sidebar and written into backup manifests, so the
# running version can always be verified from the code itself (v3.15 had none).
APP_VERSION = "4.18-office49"

# --- v3.18 language switch (EN / MM) ---
# T("English", "မြန်မာ") returns the text for the language chosen in the sidebar.
# If no Myanmar text is given it falls back to English. Page ids stay English.
if "lang" not in st.session_state:
    st.session_state["lang"] = "EN"


def T(en, mm=None):
    if mm is not None and st.session_state.get("lang") == "MM":
        return mm
    return en

APP_DIR = Path(__file__).resolve().parent
# Localhost layout: app.py lives in <BASE>/website/, data in <BASE>/.
# Online layout: app.py at the repo root, data in the repo root.
if (APP_DIR.parent / "audio").is_dir() or (APP_DIR.parent / "output").is_dir():
    BASE_DIR = APP_DIR.parent
else:
    BASE_DIR = APP_DIR
AUDIO_DIR = BASE_DIR / "audio"
OUTPUT_DIR = BASE_DIR / "output"
MERGED_DIR = OUTPUT_DIR / "merged"
ANALYSIS_DIR = BASE_DIR / "analysis"
REPORTS_DIR = BASE_DIR / "reports"
NOTES_DIR = BASE_DIR / "notes"

AUDIO_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)
MERGED_DIR.mkdir(exist_ok=True)
ANALYSIS_DIR.mkdir(exist_ok=True)
REPORTS_DIR.mkdir(exist_ok=True)
NOTES_DIR.mkdir(exist_ok=True)


# --- v3.24 UI preferences: theme + language remembered between sessions.
# Stored in .ui_prefs.json next to the app (a runtime file, not in the repo;
# no secrets, no personal data — just theme/lang/font-size/project).
# On Streamlit Cloud the file lives in the deployed app folder, so it resets
# on a redeploy/reboot; the in-session choice always works.
UI_PREFS_PATH = BASE_DIR / ".ui_prefs.json"


def _load_ui_prefs():
    try:
        data = json.loads(UI_PREFS_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_ui_prefs(prefs):
    try:
        _atomic_write_bytes(UI_PREFS_PATH, json.dumps(prefs, ensure_ascii=False).encode("utf-8"))
    except Exception:
        pass


def _update_ui_prefs(**kw):
    """v3.29: merge keys into the saved prefs instead of replacing the file,
    so saving theme/lang never wipes the persisted active project (and
    vice versa). No secrets, no personal data — theme/lang/font_size/project."""
    _p = _load_ui_prefs()
    _p.update(kw)
    _save_ui_prefs(_p)


def _flash(msg, kind="success"):
    """v3.29: queue a one-shot confirmation to show once after the next
    st.rerun(). A plain st.success() before st.rerun() is wiped by the rerun
    (trial FAIL: "Brief saved." never appeared), so save handlers call this
    instead and the message is rendered once on the next run, then cleared.
    kind is "success", "error", "warning" or "info"."""
    st.session_state["_flash_msg"] = (kind, msg)


# --- v3.60 fix F5/F6: damaged-file guard -------------------------------
# Before: a notes file that exists but cannot be read (broken JSON, wrong
# encoding) was loaded as "no data", with no warning, and the next save wrote
# over it. JSON and CSV files have no .versions backup (only .txt/.md do).
# Now: the loaders still return an empty value so pages can open, but (1) a
# red banner names the damaged file on every page, and (2) the matching save
# keeps a copy of the damaged file and stops instead of overwriting it.
def _json_file_state(path, want=dict):
    """'missing' | 'ok' | 'damaged' for a JSON notes file."""
    path = Path(path)
    if not path.exists():
        return "missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return "damaged"
    return "ok" if isinstance(data, want) else "damaged"


def _keep_damaged_copy(path):
    """Copy a damaged file to <name>.damaged-<time> next to it (once per
    content). Never deletes or changes the original. Returns the copy path,
    or None when no copy could be made."""
    path = Path(path)
    try:
        _sha = _file_sha256(path)
        for old in path.parent.glob(path.name + ".damaged-*"):
            if _file_sha256(old) == _sha:
                return old
        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        bak = path.with_name(f"{path.name}.damaged-{stamp}")
        shutil.copy2(path, bak)
    except Exception:
        return None
    # On the hosted app the local disk is temporary, so also send the copy to
    # Google Drive (best effort; a failure here must not lose the local copy).
    try:
        store_upload_existing("notes", bak.name)
    except Exception:
        pass
    return bak


def _damaged_copy_note(bak):
    """(English, Myanmar) sentence about the kept copy — true in both cases."""
    if bak is not None:
        return (f"A copy was kept as '{bak.name}'.",
                f"မိတ္တူကို '{bak.name}' နာမည်နဲ့ သိမ်းထားတယ်။")
    return ("A copy could not be made.", "မိတ္တူ မကူးနိုင်ခဲ့ပါ။")


def _damaged_repair_hint(name):
    """(English, Myanmar) how to repair a damaged notes file — worded so it
    can be followed on the hosted app, where the user has no file access."""
    _tool_en = "restore a backup ZIP (Dashboard > Activity & tools > Backup & restore)"
    _tool_mm = "Backup ZIP ကနေ ပြန်ထည့်ပါ (Dashboard > လုပ်ဆောင်ချက်နဲ့ Project tools > Backup နဲ့ Restore)"
    try:
        _on_drive = bool(drive_available())
    except Exception:
        _on_drive = False
    if _on_drive:
        return (f"To repair: put a good copy of '{name}' in this project's notes folder in Google Drive and reload this page, or {_tool_en}.",
                f"ပြန်ပြင်ဖို့: Google Drive ထဲက ဒီ project ရဲ့ notes folder မှာ '{name}' ဖိုင်အကောင်းကို ထည့်ပြီး ဒီစာမျက်နှာကို reload လုပ်ပါ၊ သို့မဟုတ် {_tool_mm}။")
    return (f"To repair: replace '{name}' in this project's notes folder with a good copy, or {_tool_en}.",
            f"ပြန်ပြင်ဖို့: ဒီ project ရဲ့ notes folder ထဲက '{name}' ကို ဖိုင်အကောင်းနဲ့ အစားထိုးပါ၊ သို့မဟုတ် {_tool_mm}။")


def _stop_if_damaged(name, want=dict):
    """Call at the top of a save: if the file on disk is damaged, keep a copy
    and stop this run with a clear message instead of overwriting it."""
    path = NOTES_DIR / name
    if _json_file_state(path, want) != "damaged":
        return
    _copy_en, _copy_mm = _damaged_copy_note(_keep_damaged_copy(path))
    _fix_en, _fix_mm = _damaged_repair_hint(name)
    st.error(T(
        f"Not saved. The existing file '{name}' is damaged and cannot be read, so it was NOT overwritten. "
        f"{_copy_en} {_fix_en} Then save again.",
        f"မသိမ်းလိုက်ပါ။ ရှိပြီးသား '{name}' ဖိုင် ပျက်နေပြီး ဖတ်လို့မရလို့ အပေါ်ကနေ ထပ်မရေးလိုက်ပါ။ "
        f"{_copy_mm} {_fix_mm} ပြီးမှ ပြန်သိမ်းပါ။"))
    st.stop()


def _damaged_notes_files():
    """Names of this project's notes files that exist but cannot be read."""
    out = []
    for name, want in (("brief.json", dict), ("design.json", dict), (FW_FIELDWORK_FILE, dict),
                       (INSIGHTS_FILE, dict), (QC_FILE, dict)):
        if _json_file_state(NOTES_DIR / name, want) == "damaged":
            out.append(name)
    if _responses_file_damaged():
        out.append(FW_RESPONSES_FILE)
    return out


# Seed theme + language + active project once per session from the saved
# prefs (a fresh browser session starts with empty session state, so this is
# the only moment the file can be read). Later reruns keep the in-session
# choice. v3.29: the active project is persisted too — a full page reload
# used to forget it and reopen on "Default" (trial FAIL, revised: the
# step-1 Dashboard checkmarks were Default's data, not a leak). The
# persisted name is validated against the project list at the selector
# below; a name that no longer exists falls back to "Default".
if "_ui_prefs_loaded" not in st.session_state:
    _prefs = _load_ui_prefs()
    if _prefs.get("theme") in ("light", "dark"):
        st.session_state["theme"] = _prefs["theme"]
    if _prefs.get("lang") in ("EN", "MM"):
        st.session_state["lang"] = _prefs["lang"]
    if _prefs.get("font_size") in ("small", "normal", "large"):
        st.session_state["font_size"] = _prefs["font_size"]
    if isinstance(_prefs.get("active_project"), str) and _prefs["active_project"].strip():
        st.session_state["active_project"] = _prefs["active_project"].strip()
        st.session_state["_active_from_prefs"] = True
    st.session_state["_ui_prefs_loaded"] = True
if "theme" not in st.session_state:
    st.session_state["theme"] = "light"
if "font_size" not in st.session_state:
    st.session_state["font_size"] = "normal"


def get_transcript_files():
    files = [f for f in OUTPUT_DIR.glob("*.txt")
             if f.name != "failed_files.txt" and "_conflict_" not in f.name]
    return sorted(files, key=lambda f: f.name)


# --- Merge chunks into full transcripts ---
def chunk_group_key(name):
    stem = name[:-4] if name.endswith(".txt") else name
    stem = re.sub(r"\(\d+\)$", "", stem)
    return stem


def chunk_order(name):
    # v4.06: any extension, not just .txt — split_audio sorts audio chunks
    # with this too, and the old .txt-only pattern gave every audio chunk
    # order 1, so chunk 10 could land before chunk 2 on a 12-chunk file.
    m = re.search(r"\((\d+)\)\.[^.]+$", name)
    return int(m.group(1)) if m else 1


def get_chunk_groups():
    groups = {}
    for f in get_transcript_files():
        if f.name.endswith("_full.txt"):
            continue
        groups.setdefault(chunk_group_key(f.name), []).append(f)
    for key in groups:
        groups[key] = sorted(groups[key], key=lambda f: chunk_order(f.name))
    return groups


def get_full_transcripts():
    """Merged full files + single-chunk files.
    Returns (full_files, pending_groups)."""
    groups = get_chunk_groups()
    fulls = []
    pending = []
    for key, files in sorted(groups.items()):
        merged = MERGED_DIR / f"{key}_full.txt"
        if merged.exists():
            fulls.append(merged)
        elif len(files) == 1:
            fulls.append(files[0])
        else:
            pending.append((key, len(files)))
    return fulls, pending


# --- v4.07: direct transcript upload / paste ---
# A researcher who already has a transcript (typed elsewhere, from another
# tool) can bring it in without transcribing audio. The text is saved
# VERBATIM as a normal transcript file, so it appears in the Transcripts
# list, counts for 3.1, and is selectable in Market Analysis.
_UPLOADED_TRANSCRIPT_MAX_BYTES = 5_000_000  # 5 MB — a 2 h FGD transcript is ~100–200 KB
_UPLOADED_TRANSCRIPT_SOURCES_FILE = "transcript_sources.json"


def _sanitize_transcript_name(name):
    """A safe transcript file stem: no path parts, no control chars, no
    trailing .txt, no trailing (N) — chunk_group_key() strips a trailing
    (N), so 'FGD1 (2).txt' would group with 'FGD1.txt' and hide both from
    analysis as an unmerged chunk group. Returns "" when nothing usable
    remains."""
    if not isinstance(name, str):
        return ""
    stem = name.strip().replace("/", " ").replace("\\", " ")
    stem = "".join(ch for ch in stem if ord(ch) >= 32)
    stem = stem.strip(" .")
    if stem.lower().endswith(".txt"):
        stem = stem[:-4].rstrip(" .")
    stem = re.sub(r"\(\d+\)$", "", stem).strip(" .")
    return stem


def _upload_name_prefill(current, prev_auto, file_name):
    """The "Save as" value for an uploaded transcript (office30).

    A keyed text_input ignores a changing value= after its first render,
    so the caller writes this into session state instead. A newly chosen
    file prefills from its name (extension stripped) only while the box
    is empty or still holds the previous file's auto name — a name the
    user typed is never overwritten, and re-runs with the same file
    (auto == prev_auto) leave the box exactly as the user left it."""
    auto = _sanitize_transcript_name(file_name)
    if not auto or auto == prev_auto:
        return current
    if not str(current or "").strip() or current == prev_auto:
        return auto
    return current


def _unique_transcript_name(stem):
    """A free <stem>.txt name in the transcripts folder — never overwrites.
    Uses _2, _3 suffixes (never ' (2)', see _sanitize_transcript_name)."""
    stem = _sanitize_transcript_name(stem) or "transcript"
    candidate = f"{stem}.txt"
    if not (OUTPUT_DIR / candidate).exists():
        return candidate
    n = 2
    while (OUTPUT_DIR / f"{stem}_{n}.txt").exists():
        n += 1
    return f"{stem}_{n}.txt"


def _load_transcript_sources():
    """Provenance map {file name: {source, mode, uploaded_at}} from
    notes/transcript_sources.json. {} when missing or unreadable."""
    try:
        data = json.loads((NOTES_DIR / _UPLOADED_TRANSCRIPT_SOURCES_FILE).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _record_uploaded_transcript(name, mode):
    """Mark a transcript file as uploaded (not app-transcribed). Stored in
    notes/transcript_sources.json (Drive-synced, like codebook.json)."""
    sources = _load_transcript_sources()
    sources[name] = {"source": "uploaded", "mode": mode,
                     "uploaded_at": datetime.datetime.now(ZoneInfo("Asia/Rangoon")).isoformat()}
    store_write_text("notes", _UPLOADED_TRANSCRIPT_SOURCES_FILE,
                     json.dumps(sources, ensure_ascii=False, indent=1))


def _transcript_source(name):
    """'uploaded' for a file brought in via v4.07, else 'transcribed'."""
    return _load_transcript_sources().get(name, {}).get("source", "transcribed")


def save_uploaded_transcript(text, base_name, mode):
    """Save pasted/uploaded transcript text VERBATIM as a normal transcript
    file in the transcripts folder. Returns (file_name, error or None);
    error is 'empty' | 'too_big' | 'bad_name'. The text is never edited,
    cleaned up, reformatted, or summarised — Speaker labels and [MM:SS]
    timestamps stay exactly as given."""
    if not isinstance(text, str) or not text.strip():
        return None, "empty"
    if len(text.encode("utf-8")) > _UPLOADED_TRANSCRIPT_MAX_BYTES:
        return None, "too_big"
    if not _sanitize_transcript_name(base_name):
        return None, "bad_name"
    name = _unique_transcript_name(base_name)
    store_write_text("transcripts", name, text)
    _record_uploaded_transcript(name, mode)
    return name, None


def short_ids_for(names):
    ids = []
    for name in names:
        stem = name[:-4] if name.endswith(".txt") else name
        stem = stem.replace("_full", "").replace("interview_", "")
        ids.append(stem)
    return ids


# --- Storage: local folders, or Google Drive when credentials exist ---
# Drive is the source of truth when credentials are configured:
#   ResearchFlow / <Project> / {audio, transcripts, notes, reports}
# ("Default" keeps the legacy flat folders on the local PC.)
# Auth order (v3): OAuth user credentials first — the consultant account
# itself, so uploaded files belong to him and count against his storage.
# A service account owns the files it uploads and has no storage quota of
# its own, so its uploads are rejected by Google; it stays only as fallback.
# Local folders are always the working cache, so every page works the same
# with or without Drive. Without credentials the app runs on localhost
# exactly as before.
DRIVE_SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/documents",
]
DRIVE_ROOT_NAME = "ResearchFlow Office"  # Office version keeps its own data, separate from the main app (owner, 2026-12-09)
# The ResearchFlow folder in the consultant's Drive (created 2026-11-14, shared
# with the service account as Editor). A service account cannot find a shared
# folder via "'root' in parents" — shared items are not in its own root — so
# use this folder id directly when it resolves; otherwise fall back to lookup.
DRIVE_ROOT_ID = ""  # not pinned: the Office version must never open the main app's folder

# dir_key -> Drive folder name (analysis txt + plan txt live in "reports",
# merged full transcripts live in "transcripts" alongside chunk txt).
DIR_TO_DRIVE = {
    "audio": "audio",
    "transcripts": "transcripts",
    "merged": "transcripts",
    "analysis": "reports",
    "reports": "reports",
    "notes": "notes",
}
LOCAL_DIR = {
    "audio": AUDIO_DIR,
    "transcripts": OUTPUT_DIR,
    "merged": MERGED_DIR,
    "analysis": ANALYSIS_DIR,
    "reports": REPORTS_DIR,
    "notes": NOTES_DIR,
}


# --- Projects (v3.4 shell): one Project = one container. "Default" keeps the
# legacy flat folders; any other project keeps its own folders under
# projects/<name>/ locally and ResearchFlow/<name>/ on Drive.
def current_project():
    """Working project name from session state (default 'Default')."""
    return st.session_state.get("active_project", "Default")


def refresh_project_dirs(project):
    """Point the local working folders at the project (rebinds the module
    globals; every page reads them at runtime, so the switch applies
    immediately). Creates the folders if missing."""
    global AUDIO_DIR, OUTPUT_DIR, MERGED_DIR, ANALYSIS_DIR, REPORTS_DIR, NOTES_DIR, LOCAL_DIR
    base = BASE_DIR if project == "Default" else BASE_DIR / "projects" / project
    AUDIO_DIR = base / "audio"
    OUTPUT_DIR = base / "output"
    MERGED_DIR = OUTPUT_DIR / "merged"
    ANALYSIS_DIR = base / "analysis"
    REPORTS_DIR = base / "reports"
    NOTES_DIR = base / "notes"
    for d in (AUDIO_DIR, OUTPUT_DIR, MERGED_DIR, ANALYSIS_DIR, REPORTS_DIR, NOTES_DIR):
        d.mkdir(parents=True, exist_ok=True)
    LOCAL_DIR = {
        "audio": AUDIO_DIR,
        "transcripts": OUTPUT_DIR,
        "merged": MERGED_DIR,
        "analysis": ANALYSIS_DIR,
        "reports": REPORTS_DIR,
        "notes": NOTES_DIR,
    }


def _drive_root_id():
    """The Office version's own root folder ("ResearchFlow Office" in the
    signed-in Drive's My Drive; created on first use). DRIVE_ROOT_ID is empty
    on purpose, so the main app's folder is never opened from here."""
    if DRIVE_ROOT_ID:
        try:
            info = _drive_service().files().get(fileId=DRIVE_ROOT_ID, fields="id,mimeType").execute()
            if info.get("mimeType") == "application/vnd.google-apps.folder":
                return DRIVE_ROOT_ID
        except Exception:
            pass
    return _drive_ensure_folder(DRIVE_ROOT_NAME, "root")


def list_drive_projects():
    """Project folder names under the ResearchFlow root (Drive) that the
    signed-in user may open (v3.98 per-user isolation)."""
    if not drive_available():
        return []
    try:
        svc = _drive_service()
        root = _drive_root_id()
        names, token = [], None
        while True:
            res = svc.files().list(
                q=f"'{root}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false",
                fields="files(name),nextPageToken", pageSize=100, pageToken=token,
            ).execute()
            names += [f["name"] for f in res.get("files", [])]
            token = res.get("nextPageToken")
            if not token:
                break
        return sorted(n for n in names if can_open_project(n))
    except Exception:
        return []


def list_projects():
    """Projects the signed-in user may open: 'Default' first (owner only,
    v3.98), then Drive folders + local project dirs. v3.96: names in the
    local hidden list are left out (hide, not delete). The personal
    placeholder name (a user with no projects yet) is never listed."""
    _hidden = _load_hidden_projects()
    names = ["Default"] if can_open_project("Default") else []
    for n in list_drive_projects():
        if n not in names and n not in _hidden and not _is_placeholder_name(n):
            names.append(n)
    local_root = BASE_DIR / "projects"
    if local_root.exists():
        for d in sorted(local_root.iterdir()):
            if (d.is_dir() and d.name not in names and d.name not in _hidden
                    and can_open_project(d.name) and not _is_placeholder_name(d.name)):
                names.append(d.name)
    return names


# v3.96: hide a project from the app list (NOT a delete). The project stays in
# Drive exactly as it is and its local files stay too — only its name is
# recorded in this local JSON file, and list_projects() leaves it out.
# Same limit as .ui_prefs.json: on Streamlit Cloud the file lives in the
# deployed app folder, so a redeploy/reboot resets it and a hidden project
# may reappear in the list (harmless — hide it again). Nothing is ever
# written to Drive for hiding. Re-creating a project with the same name
# un-hides it (see ensure_project).
HIDDEN_PROJECTS_PATH = BASE_DIR / ".hidden_projects.json"


def _load_hidden_projects():
    """Set of project names hidden from the app list (local file only)."""
    try:
        data = json.loads(HIDDEN_PROJECTS_PATH.read_text(encoding="utf-8"))
        return {str(n) for n in data} if isinstance(data, list) else set()
    except Exception:
        return set()


def _save_hidden_projects(names):
    """Save the hidden set. Returns True on success."""
    try:
        _atomic_write_bytes(HIDDEN_PROJECTS_PATH, json.dumps(sorted(names), ensure_ascii=False).encode("utf-8"))
        return True
    except Exception:
        return False


def hide_project(name):
    """Hide one project from the app list. Drive and local files are never
    touched — only the name is recorded locally. Never hides 'Default'.
    Returns (ok, message)."""
    clean = (name or "").strip()
    if not clean or clean == "Default":
        return False, T("The Default project cannot be hidden.", "Default project ကို ဖျောက်လို့မရပါ။")
    hidden = _load_hidden_projects()
    if clean in hidden:
        return True, T(f"'{clean}' is already hidden from the app list.", f"'{clean}' ကို app စာရင်းထဲက ဖျောက်ထားပြီးသားပါ။")
    hidden.add(clean)
    if not _save_hidden_projects(hidden):
        return False, T("Could not save the hidden list — try again.", "ဖျောက်ထားတဲ့ စာရင်း မသိမ်းနိုင်ဘူး — ထပ်ကြိုးစားကြည့်ပါ။")
    return True, T(f"'{clean}' is hidden from the app list. Its Drive files stay exactly as they are.",
                   f"'{clean}' ကို app စာရင်းထဲက ဖျောက်ပြီးပြီ — Drive ထဲက ဖိုင်တွေ အတိုင်းပဲ ကျန်တယ်။")


# --- v3.98: per-user project isolation (pilot scope) -------------------
# Before this version list_drive_projects() returned EVERY project in the
# owner's single shared Drive folder, so any allowed user saw all of his
# client projects. Now ownership comes from the signed-in user's email
# (Google sign-in; see current_user_email()):
#   * folder "<tag> -- <name>" belongs to the user whose email local part
#     sanitizes to <tag> (e.g. soemoe.consultant@gmail.com -> soemoe_consultant);
#   * a folder with no " -- " prefix is legacy and belongs to the owner —
#     only he sees it;
#   * "Default" is the owner's legacy flat project — only he sees it.
# PILOT SCOPE, stated plainly: this is prefix isolation, NOT full
# user-owned data. Every project still lives in the owner's single shared
# Drive folder; a user who guesses another user's folder name still cannot
# open it (can_open_project is enforced at the selector), but the data is
# not in the user's own Drive. The long-term answer is per-user Drive auth
# (as in the new MVP app).
ISOLATION_SEP = " -- "


def _owner_tag(email):
    """Sanitized tag from an email's local part, e.g. soemoe.consultant ->
    soemoe_consultant. Same character set ensure_project() allows, so the
    tag survives the project-name sanitizer. Falls back to a short hash
    when the local part has no usable characters."""
    local = (email or "").strip().lower().split("@", 1)[0]
    tag = re.sub(r"[^A-Za-z0-9_]+", "_", local).strip("_")
    if tag:
        return tag
    if email:
        return "u_" + hashlib.sha1(email.strip().lower().encode("utf-8")).hexdigest()[:8]
    return ""


def _project_owner_tag(name):
    """Owner tag of a folder name, or None for a legacy unprefixed name."""
    if ISOLATION_SEP in (name or ""):
        return name.split(ISOLATION_SEP, 1)[0].strip()
    return None


def _is_owner_email(email):
    """True when this email is in secrets [access] owners."""
    owners, _ = _allowed_emails()
    return (email or "").strip().lower() in owners


def _is_placeholder_name(name):
    """True when this name is the signed-in user's personal placeholder —
    their own tag followed by the separator with no project name yet
    ("<tag> -- "). It is never listed as a project and never synced to
    Drive. No real project can have this name: ensure_project() always
    appends a non-empty name after the separator. For any other user the
    name parses as a project owned by its tag, so it never leaks into
    their list either."""
    email = current_user_email()
    return bool(email) and (name or "") == _owner_tag(email) + ISOLATION_SEP


def _isolation_placeholder():
    """Active-project name for a user with no projects yet: their own tag
    plus the separator ("<tag> -- "). Only ever used when the filtered
    project list is empty."""
    return _owner_tag(current_user_email()) + ISOLATION_SEP


def can_open_project(name, email=None):
    """True when this user may open the project with this folder name.
    Local open access (localhost, no signed-in user) is the owner running
    locally, so it may open everything. Called with an explicit email in
    tests; in the app it uses the signed-in user."""
    email = (email if email is not None else current_user_email() or "").strip().lower()
    if not email:
        return True
    if (name or "") == "Default":
        return _is_owner_email(email)
    tag = _project_owner_tag(name)
    if tag is None:
        return _is_owner_email(email)  # legacy unprefixed folder: owner only
    return tag == _owner_tag(email)


def _project_folder_exists(name):
    """True when a Drive folder or a local dir with this exact name exists."""
    try:
        if drive_available() and _drive_find_folder(name, _drive_root_id()):
            return True
    except Exception:
        pass
    return (BASE_DIR / "projects" / name).is_dir()


def ensure_project(name):
    """Create a project's folders (Drive + local). Returns the cleaned name, or None."""
    clean = re.sub(r"\s+", " ", re.sub(r"[^A-Za-z0-9 _\-\u1000-\u109F]+", "", (name or "").strip())).strip()
    if not clean or clean == "Default":
        return None
    # v3.98: a genuinely new project belongs to its creator — the folder
    # name gets the owner's tag prefix ("<tag> -- <name>"). A name that
    # already exists as a folder is used as-is (re-create / un-hide path,
    # v3.96), never re-prefixed; the New Project page refuses to open it
    # when this user cannot open it (see can_open_project).
    if not _project_folder_exists(clean):
        _tag = _owner_tag(current_user_email())
        if _tag and not clean.startswith(_tag + ISOLATION_SEP):
            clean = f"{_tag}{ISOLATION_SEP}{clean}"
    if drive_available():
        try:
            root = _drive_root_id()
            proj = _drive_ensure_folder(clean, root)
            for sub in ("audio", "transcripts", "notes", "reports"):
                _drive_ensure_folder(sub, proj)
        except Exception:
            pass
    base = BASE_DIR / "projects" / clean
    for sub in ("audio", "output", "output/merged", "analysis", "reports", "notes"):
        (base / sub).mkdir(parents=True, exist_ok=True)
    # v3.96: re-creating a project with the same name un-hides it — but
    # only when this user can open it, so one user cannot un-hide
    # another user's project.
    if can_open_project(clean):
        _hidden = _load_hidden_projects()
        if clean in _hidden:
            _hidden.discard(clean)
            _save_hidden_projects(_hidden)
    return clean


# --- office21: rename the OPEN project (File > Info). A project is its folder name: the Drive folder
# "<root>/<name>" and the local working copy projects/<name>/. Renaming = renaming those two, nothing is
# copied, moved or deleted, no file inside the project is touched, and no other project is opened.
# RENAME_ON_DRIVE is the guard for Drive storage: the Drive step was tested against a stand-in Drive
# service only (never against the real Drive), so it stays off until one live test on a made-up project.
RENAME_ON_DRIVE = False
RENAME_MAX_LEN = 80


def rename_project_check(new_name, old=None):
    """Validate a new name for the open project. Returns (ok, message, full_new_name).
    The owner prefix ("<tag> -- ") of the old name is kept; the user types only the part after it."""
    old = old if old is not None else current_project()
    if not old or old == "Default" or _is_placeholder_name(old):
        return False, T("This project cannot be renamed.", "ဒီ project ကို နာမည်ပြောင်းလို့ မရပါ။"), None
    if not can_open_project(old):
        return False, T("You do not have access to this project.", "ဒီ project ကို အသုံးပြုခွင့် မရှိပါ။"), None
    raw = (new_name or "").strip()
    _tag = _project_owner_tag(old)
    _prefix = f"{_tag}{ISOLATION_SEP}" if _tag is not None else ""
    if ISOLATION_SEP in raw:
        return False, T("The name cannot contain ' -- '.", "နာမည်ထဲမှာ ' -- ' မပါရပါ။"), None
    clean = re.sub(r"\s+", " ", re.sub(r"[^A-Za-z0-9 _\-\u1000-\u109F]+", "", raw)).strip()
    if not clean:
        return False, T("Type a name (letters, numbers, spaces, - and _).", "နာမည် ရိုက်ထည့်ပါ (စာလုံး၊ ဂဏန်း၊ space၊ - နဲ့ _)။"), None
    if clean != re.sub(r"\s+", " ", raw):
        return False, T("Only letters, numbers, spaces, - and _ are allowed.", "စာလုံး၊ ဂဏန်း၊ space၊ - နဲ့ _ ပဲ သုံးလို့ရပါတယ်။"), None
    if clean == "Default" or len(clean) > RENAME_MAX_LEN:
        return False, T(f"Use another name (at most {RENAME_MAX_LEN} characters, not 'Default').",
                        f"နာမည် တခြားတစ်ခု သုံးပါ (အများဆုံး {RENAME_MAX_LEN} လုံး၊ 'Default' မရပါ)။"), None
    full = _prefix + clean
    if full == old:
        return False, T("That is already the name.", "အဲဒါက လက်ရှိနာမည်ပါပဲ။"), None
    _taken = {str(n).casefold() for n in (st.session_state.get("project_list") or [])} | {n.casefold() for n in _load_hidden_projects()}
    _local_root = BASE_DIR / "projects"
    if _local_root.exists():
        _taken |= {d.name.casefold() for d in _local_root.iterdir() if d.is_dir()}
    if full.casefold() in _taken - {old.casefold()} or (full.casefold() != old.casefold() and _project_folder_exists(full)):
        return False, T("A project with that name already exists.", "အဲဒီနာမည်နဲ့ project ရှိပြီးသားပါ။"), None
    return True, "", full


def rename_project(new_name):
    """Rename the OPEN project. Returns (ok, message). Order: check -> Drive folder name -> local folder
    name -> session/prefs. If the local step fails the Drive name is put back. Refuses while uploads for
    this project wait in the retry queue or a transcription queue item is in progress."""
    old = current_project()
    ok, msg, new = rename_project_check(new_name, old)
    if not ok:
        return False, msg
    if any(i.get("project", "Default") == old for i in _load_sync_queue()):
        return False, T("Files of this project are still waiting to upload. Retry the upload first.",
                        "ဒီ project ရဲ့ ဖိုင်တွေ Drive ကို တင်ဖို့ စောင့်နေသေးတယ်။ အရင် ပြန်တင်ပါ။")
    try:
        if any(i.get("status") in ("downloading", "transcribing") for i in (load_batch_queue().get("items") or [])):
            return False, T("A transcription is in progress. Rename after it finishes.",
                            "Transcribe လုပ်နေတုန်းပါ။ ပြီးမှ နာမည်ပြောင်းပါ။")
    except Exception:
        pass
    _drive_fid = None
    if drive_available():
        if not RENAME_ON_DRIVE:
            return False, T("Rename is not switched on for Google Drive storage yet.",
                            "Google Drive သိမ်းဆည်းမှုအတွက် နာမည်ပြောင်းတာ မဖွင့်ရသေးပါ။")
        try:
            _root = _drive_root_id()
            _found = _drive_find_folders(old, _root)
            if len(_found) > 1:
                return False, T("Drive holds more than one folder with this project's name. Not renamed.",
                                "Drive ထဲမှာ ဒီ project နာမည်နဲ့ folder တစ်ခုထက်ပိုရှိနေတယ်။ မပြောင်းပါ။")
            if _drive_find_folders(new, _root):
                return False, T("A project with that name already exists.", "အဲဒီနာမည်နဲ့ project ရှိပြီးသားပါ။")
            if _found:
                _drive_fid = _found[0]["id"]
                _drive_service().files().update(fileId=_drive_fid, body={"name": new}, fields="id,name").execute()
                _back = _drive_service().files().get(fileId=_drive_fid, fields="id,name").execute()
                if _back.get("name") != new:
                    raise RuntimeError("Drive did not keep the new name")
        except Exception as e:
            if _drive_fid:
                try:
                    _drive_service().files().update(fileId=_drive_fid, body={"name": old}, fields="id").execute()
                except Exception:
                    pass
            return False, T(f"Drive rename failed — nothing was changed. ({str(e)[:120]})",
                            f"Drive မှာ နာမည်ပြောင်းလို့ မရပါ — ဘာမှ မပြောင်းပါ။ ({str(e)[:120]})")
    _src, _dst = BASE_DIR / "projects" / old, BASE_DIR / "projects" / new
    try:
        if _src.is_dir():
            if _dst.exists():
                raise FileExistsError(str(_dst.name))
            os.rename(_src, _dst)
    except Exception as e:
        if _drive_fid:
            try:
                _drive_service().files().update(fileId=_drive_fid, body={"name": old}, fields="id").execute()
            except Exception:
                pass
        return False, T(f"Rename failed — nothing was changed. ({str(e)[:120]})",
                        f"နာမည်ပြောင်းလို့ မရပါ — ဘာမှ မပြောင်းပါ။ ({str(e)[:120]})")
    # caches keyed by the old name: drop them so nothing re-creates a folder with the old name
    for _k in [k for k in _FOLDER_IDS if k[0] == old]:
        _FOLDER_IDS.pop(_k, None)
    for _cache in (st.session_state.get("_drive_folder_ids"), _drive_folder_state()["ids"]):
        if isinstance(_cache, dict):
            for _k in [k for k in _cache if str(k).endswith("/" + old)]:
                _cache.pop(_k, None)
    _pl = [new if n == old else n for n in (st.session_state.get("project_list") or [])]
    st.session_state["project_list"] = _pl if new in _pl else _pl + [new]
    st.session_state["active_project"] = new
    _cc = st.session_state.get("_ui_custom_cache")
    if isinstance(_cc, dict) and _cc.get("project") == old:
        _cc["project"] = new
    _update_ui_prefs(active_project=new)
    refresh_project_dirs(new)
    return True, T(f"Project renamed to '{new}'.", f"Project နာမည်ကို '{new}' လို့ ပြောင်းပြီးပါပြီ။")

# --- Client Brief (v3.21, Stage 1; v3.59 Prompt 2 fields): one brief.json
# per project, in notes/ (Drive notes folder + local). Fields: client info
# (incl. industry), project info, objectives + research questions, target
# audience + geographic coverage, scope, methodology + sample size, client
# need + expected outcome, timeline, deliverables, requirements, notes,
# approval (Draft → Approved). Discussion Guide lives here too (moved from
# the Market Analysis planner — no duplicate input there). Required vs
# optional: BRIEF_REQUIRED_FIELDS / BRIEF_OPTIONAL_FIELDS below; missing
# required fields are shown as questions to resolve, never invented.
BRIEF_APPROVALS = ["Draft", "Pending", "Approved", "Revision"]
BRIEF_DELIVERABLES = ["PPTX Report", "DOCX Report", "Presentation"]

# v3.59 (Prompt 2): required vs optional Brief fields.
# v3.95: only 4 things are required — the project title (the project
# itself; a project always has a name once it is open), objectives,
# target audience and methodology. Everything else is optional and never
# blocks saving or a later stage. The completeness indicator counts those
# 4; missing optional fields stay missing and are never invented.
# v3.95: "paste a brief, AI fills the form" fills these fields from pasted
# text only (see brief_ai_fill below) — same evidence rule.
BRIEF_REQUIRED_FIELDS = [
    "objectives", "target_audience", "methodology",
]
BRIEF_OPTIONAL_FIELDS = [
    "client_name", "client_contact", "client_email", "industry",
    "project_code", "background", "research_questions",
    "geographic_coverage", "sample_size", "client_need",
    "scope", "timeline_start", "timeline_end", "deliverables",
    "requirements", "notes", "discussion_guide",
]


def _brief_value_filled(value):
    """True when a Brief field counts as filled (non-empty text, or a non-empty list)."""
    if isinstance(value, (list, tuple, set)):
        return len(value) > 0
    return bool(str(value or "").strip())


def brief_completeness(brief):
    """(filled_count, total, missing_keys) for the required Brief fields.

    v3.95: 4 required items — project title, objectives, target audience,
    methodology. The title is the project itself (always present once a
    project is open), so it counts as filled; `missing` lists only the
    brief fields still empty.
    """
    brief = brief or {}
    missing = [k for k in BRIEF_REQUIRED_FIELDS if not _brief_value_filled(brief.get(k))]
    total = len(BRIEF_REQUIRED_FIELDS) + 1  # + project title
    done = len(BRIEF_REQUIRED_FIELDS) - len(missing) + 1
    return done, total, missing


def load_brief():
    """Saved brief for the current project, or {} when none exists."""
    try:
        data = json.loads((NOTES_DIR / "brief.json").read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_brief(data):
    """Save the brief (Drive + local, via the notes folder)."""
    _stop_if_damaged("brief.json")  # v3.60 F5: never overwrite a damaged file
    return store_write_text("notes", "brief.json", json.dumps(data, ensure_ascii=False, indent=2))


def _quotation_versions():
    """Versioned, user-entered quotation records for the current project."""
    out = []
    for path in NOTES_DIR.glob("quotation_v*.json"):
        try:
            version = int(path.stem.rsplit("v", 1)[1])
            out.append((version, path))
        except (ValueError, IndexError):
            continue
    return sorted(out)


def load_quotation():
    versions = _quotation_versions()
    if not versions:
        return {"currency": "", "items": []}
    try:
        data = json.loads(versions[-1][1].read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {"currency": "", "items": []}
    except Exception:
        return {"currency": "", "items": []}


def _quotation_items_from_rows(rows):
    """office8 (A1): the quotation grid's rows -> the items that get saved
    (exactly the rule the page already used: a row counts when its cost
    item OR its amount has text). An empty list means there is nothing to
    save — the page then refuses the save, for the page button and for the
    ribbon tool alike."""
    return [{"item": _ed_str(row.get("Cost item")), "amount": _ed_str(row.get("Amount (manual)"))}
            for row in (rows or [])
            if _ed_str(row.get("Cost item")) or _ed_str(row.get("Amount (manual)"))]


def save_quotation(data):
    versions = _quotation_versions()
    version = (versions[-1][0] + 1) if versions else 1
    filename = f"quotation_v{version:02d}.json"
    return store_write_text("notes", filename, json.dumps(data, ensure_ascii=False, indent=2))


# --- Research Design (v3.25, Stage 2): one design.json per project, in
# notes/ (Drive notes folder + local, same path as brief.json). The design is
# the feed-forward contract for later stages: the Market Analysis planner
# reads brief.json + notes/discussion_guide.txt + this file's questionnaire
# structure; Stage 3's form page will render design["questionnaire"].
# NO SAMPLE CONTENT RULE (user, 2026-11-17): the real project samples he
# shared are REFERENCE DATA for the website's STRUCTURE only — their format,
# section shapes, tables, and ordering. NO sample content may appear in this
# app: no findings, quotes, prices, dates, venues, client names, contacts,
# interviewer names, product codes, brand lists, township lists, MMK bands,
# or respondent data — not as defaults, not as placeholders, not as examples,
# not in help text, not in prompts. The design page starts EMPTY for every
# new project; the only prefill allowed is from the project's OWN saved Brief.
# The RESULT side (DG DOCX, questionnaire XLSForm, reports in v3.27) follows
# the sample FORMATS but is filled with the CURRENT project's own data only.
# Keys (all optional — empty means unset, never invented):
#   approach: "Qualitative" | "Quantitative" | "Mixed" | ""
#   methods: ["FGD"] etc. (subset of DESIGN_METHODS)
#   target_audience: copied from the brief when the design is saved
#   goal: the research goal in one short text (prefilled from the brief's
#     objectives when the design is first saved; empty when no brief).
#   target: the target in one short text (prefilled from the brief's
#     target audience the same way). Goal + target + method + N + personas
#     + sessions are the report's front matter in Stage 5 (v3.27) — that is
#     why they live here as structured fields, not free text only.
#   sample_size: int, 0 = unset (total respondents, e.g. survey n)
#   sessions_count: int, 0 = unset (number of IDI/FGD sessions)
#   participants_per_session: int, 0 = unset (respondents in one session)
#   personas: [{"name": ..., "description": ..., "value_framing": ...}] —
#     from the brief's respondent criteria; the DG draft turns these into
#     persona-specific probe blocks; "value_framing" is the segment's short
#     value label. The personas are the report's organizing spine in Stage 5,
#     so keep them structured, not free text.
#   quotas: [{"segment": ..., "share": ..., "notes": ...}] — channel /
#     segment splits (each quota is a segment name plus its share).
#   screening_criteria: text — who qualifies / who is screened out
#     (user type, behaviour, non-rejector rules from the brief).
#   recruitment_criteria: text — extra recruitment notes.
#   rationale: text — why this method was chosen, in the user's own words.
#     The proposal is drafted from the agreed brief and design (Stage 1).
#   dg_language: "English" | "Myanmar" (moderator-script language)
#   dg_text: the Discussion Guide draft (markup, see DG_DRAFT_TEMPLATE)
#   dg_file: "discussion_guide.txt" in notes/ (same text, as a file)
#   questionnaire_language: "Myanmar" | "English" (respondent language)
#   questionnaire: {"intro_en": ..., "intro_mm": ..., "closing_en": ...,
#     "closing_mm": ..., "header_fields": ["FGD date", "Interviewer",
#     "Respondent ID", "Confirmation"], "questions": [{"code": "Q1",
#     "name": "q1", "section": "Screening", "question_en": ...,
#     "question_mm": ..., "type": ..., "options_en": ..., "options_mm": ...,
#     "outcome": ..., "hint_en": ..., "hint_mm": ..., "required": false,
#     "appearance": ..., "relevant": ..., "constraint": ...,
#     "constraint_message": ...}]}
#     — the screener instrument, stored ONCE with EN + MM text in parallel
#     (same Q numbers/codes render both versions; the MM version keeps
#     English food-category labels where the instrument uses English category
#     names). "type" is in QUESTION_TYPES (single_select, multi_select,
#     ranking_top3, likert_1_5, rating, open_text, numeric, date, note,
#     observed = observe and record, do not ask; contact = name + phone).
#     "options_en"/"options_mm" are " | " separated (options contain commas).
#     "outcome" is the per-question rule in plain words: Terminate /
#     Continue / group assignment ("<answer> → Group <n>") / quota tag
#     ("<segment>"). Screening is a section + outcome rule, not a type. "name" is the XLSForm field name, derived from the code
#     ("Q1" → "q1") when empty. "hint_en"/"hint_mm" are recruiter hints;
#     "required" is a bool; "relevant" is an XLSForm expression
#     (e.g. "${q11} = 'other'"); "constraint" an XPath check; "appearance"
#     is usually derived at export (likert for Likert/rating, field-list
#     for groups). "intro" is the recruiter script read to the respondent;
#     "closing" the thank-you. This structure maps cleanly to a Kobo
#     XLSForm (questionnaire_to_xlsform) and is what Stage 3's form page
#     will render.
#   fieldwork_plan: [{"session": 1, "group": ..., "method": ..., "date":
#     "YYYY-MM-DD", "time": ..., "seats": 0, "recruited": 0, "confirmed": 0,
#     "moderator": ..., "moderator_seat": "Seat 1", "venue": ...}] — one
#     session per persona segment; "seats" is the number of respondents who
#     sit in the session and "recruited" the over-recruited count (extra
#     recruits cover no-shows);
#     "confirmed" is how many confirmed to attend. The moderator sits at
#     Seat 1 by the seating-plan template convention (filled in on save when
#     a moderator is set and the seat is empty). Dates/times are plain text,
#     never pickers (an unset date must never invent today's date, same rule
#     as the Brief timeline).
#     Participant rows (names/phones) are NOT stored here — that is Stage 3
#     interview management; the future import shape is one sheet per group
#     with screener answers + contact columns. A seating-plan DOCX export
#     (one card per confirmed participant: name, age, gender, education,
#     occupation, SEC, food type, frequency, outlet; moderator at the top)
#     belongs to Stage 3, not v3.25.
DESIGN_APPROACHES = ["Qualitative", "Quantitative", "Mixed"]
DESIGN_METHODS = ["IDI", "FGD", "Survey"]
DESIGN_DG_LANGUAGES = ["English", "Myanmar"]
DESIGN_Q_LANGUAGES = ["Myanmar", "English"]
QUESTION_TYPES = ["single_select", "multi_select", "ranking_top3", "likert_1_5", "rating", "open_text", "numeric", "date", "note", "observed", "contact"]
QUESTION_TYPE_LABELS = {
    "single_select": "Single-select",
    "multi_select": "Multi-select",
    "ranking_top3": "Top-3 ranking",
    "likert_1_5": "Likert 1–5",
    "rating": "Rating",
    "open_text": "Open text",
    "numeric": "Numeric",
    "date": "Date",
    "note": "Note (display text)",
    "observed": "Observed (do not ask)",
    "contact": "Contact capture",
}


def load_design():
    """Saved design for the current project, or {} when none exists."""
    try:
        data = json.loads((NOTES_DIR / "design.json").read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_design(data):
    """Save the design (Drive + local, via the notes folder)."""
    _stop_if_damaged("design.json")  # v3.60 F5: never overwrite a damaged file
    return store_write_text("notes", "design.json", json.dumps(data, ensure_ascii=False, indent=2))


# --- v3.26 Stage 3 Fieldworks helpers ---
# NO SAMPLE CONTENT RULE (user, 2026-11-17): the samples he sent (brief,
# proposal, DG, recruitment list/forms, report, Kobo form, seating plan) are
# STRUCTURE reference only — zero sample content (no findings, quotes,
# prices, dates, venues, client/interviewer names, product codes,
# brand/township lists, MMK bands, respondent data) anywhere in this file,
# not as defaults, placeholders, examples, help text, or prompts. Every value
# below comes from the project's OWN design.json, the user's own input, or a
# file he uploads. The Fieldworks page starts EMPTY for a new project.
# Fieldwork state lives in notes/fieldwork.json (Drive + local, same pattern
# as design.json): participants per session, field notes, survey-file
# registry, per-session tracking status. Form responses live in
# notes/responses.csv (one row per submitted form). Participant rows
# (names/phones) are stored here in Stage 3 — they were explicitly NOT in
# design.json. A public link-only respondent route needs an auth exception
# and is NOT built in v3.26 (open decision for him); the form runs here
# behind the login gate.
FW_FIELDWORK_FILE = "fieldwork.json"
FW_RESPONSES_FILE = "responses.csv"
FW_SESSION_STATUSES = ["Not started", "Recruiting", "Confirmed", "Completed"]
FW_PARTICIPANT_FIELDS = ["name", "phone", "age_band", "gender", "marital",
                         "education", "occupation", "income_band", "township",
                         "sec", "food_type", "frequency", "outlet", "confirmed"]
FW_PARTICIPANT_LABELS = {"name": "Name", "phone": "Phone", "age_band": "Age band",
                         "gender": "Gender", "marital": "Marital",
                         "education": "Education", "occupation": "Occupation",
                         "income_band": "Income band", "township": "Township",
                         "sec": "SEC", "food_type": "Food type",
                         "frequency": "Frequency", "outlet": "Outlet",
                         "confirmed": "Confirmed"}
# Normalised import header -> participant field (recruitment-list XLSX:
# one sheet per group; any column not listed here is kept as a screener
# answer under its original header).
FW_IMPORT_HEADER_MAP = {
    "name": "name", "respondentname": "name", "respondent": "name",
    "phone": "phone", "phonenumber": "phone", "contact": "phone", "mobile": "phone",
    "gender": "gender", "sex": "gender",
    "age": "age_band", "ageband": "age_band",
    "marital": "marital", "maritalstatus": "marital",
    "education": "education",
    "occupation": "occupation", "job": "occupation", "jobtitle": "occupation",
    "position": "occupation",
    "income": "income_band", "householdincome": "income_band",
    "householdmonthlyincome": "income_band", "incomeband": "income_band",
    "township": "township", "sec": "sec",
    "foodtype": "food_type", "retfoodtype": "food_type",
    "foodtypetheyeat": "food_type",
    "frequency": "frequency", "outlet": "outlet", "outlettheygo": "outlet",
}


def load_fieldwork():
    """Saved fieldwork state for the current project, or a fresh empty one."""
    try:
        data = json.loads((NOTES_DIR / FW_FIELDWORK_FILE).read_text(encoding="utf-8"))
        if isinstance(data, dict):
            data.setdefault("participants", {})
            data.setdefault("notes", [])
            data.setdefault("survey_files", [])
            data.setdefault("session_status", {})
            return data
    except Exception:
        pass
    return {"participants": {}, "notes": [], "survey_files": [], "session_status": {}}


def save_fieldwork(data):
    """Save the fieldwork state (Drive + local, via the notes folder)."""
    _stop_if_damaged(FW_FIELDWORK_FILE)  # v3.60 F5: never overwrite a damaged file
    return store_write_text("notes", FW_FIELDWORK_FILE, json.dumps(data, ensure_ascii=False, indent=2))


# --- office24: Templates apply caller (item 20) ---
# File > Templates (rf_office backstage) sets session_state["template_chosen"]
# to the chosen template id. _apply_template_choice() below consumes it once
# per run (after the ribbon/backstage has rendered, before the page body),
# fills the starter structure into its step via rf_templates.apply_template
# (fill-empty-only — never overwrites researcher data) and saves with that
# step's own save helper. Checklist kinds render on their step page via
# _render_template_checklist(); the guide kind writes the native dg_text.
def _template_report_state():
    """Saved report-starter structure for the current project, or {}."""
    try:
        data = json.loads((NOTES_DIR / "report_structure.json").read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _template_step_io(kind):
    """(load_fn, save_fn) for a template kind's step dict (see rf_templates
    STEP_TARGETS): recruitment -> fieldwork dict, report -> the caller-owned
    notes/report_structure.json, every other kind -> the design dict."""
    if kind == "recruitment":
        return load_fieldwork, save_fieldwork
    if kind == "report":
        return _template_report_state, lambda d: store_write_text(
            "notes", "report_structure.json",
            json.dumps(d, ensure_ascii=False, indent=2))
    return load_design, save_design


def _apply_template_choice():
    """Consume a "Use this starter" choice once and apply it to its step.

    The choice is popped first, so it can never apply twice — not on the
    rerun this handler itself triggers, and not after a project switch.
    changed=False saves nothing and shows the skipped reasons; changed=True
    saves with the step's save helper and shows filled vs skipped. Any
    failure is reported, never raised into the page (Streamlit's own
    stop/rerun control flow is re-raised untouched)."""
    chosen = st.session_state.pop("template_chosen", None)
    if not chosen:
        return
    template_id = chosen[0] if isinstance(chosen, (list, tuple)) else chosen
    if rft is None:
        _flash(T("Templates are unavailable right now — nothing was applied.",
                 "Templates အခု သုံးလို့မရသေးပါ — ဘာမှ မထည့်လိုက်ပါ။"), kind="warning")
        st.rerun()
    try:
        target = rft.apply_target(template_id)
        _load, _save = _template_step_io(target["kind"])
        new_state, report = rft.apply_template(template_id, _load())
        st.session_state["template_apply_report"] = report
        if report["changed"]:
            _save(new_state)
            if target["kind"] == "guide":
                st.session_state["dg_editor"] = new_state["dg_text"]
    except Exception as e:
        if type(e).__name__ in ("StopException", "RerunException"):
            raise
        _flash(T(f"Template not applied: {str(e)[:200]}",
                 f"Template မထည့်လိုက်ပါ: {str(e)[:200]}"), kind="error")
        st.rerun()
    if report["changed"]:
        _skipped = len(report["skipped"])
        _flash(T(
            f"Template applied to {report['step']}: {len(report['filled'])} section(s) filled"
            + (f", {_skipped} skipped." if _skipped else "."),
            f"Template ကို {report['step']} ထဲ ထည့်ပြီးပြီ: အပိုင်း {len(report['filled'])} ခု ဖြည့်ပြီး"
            + (f"၊ {_skipped} ခု ကျော်သွားတယ်။" if _skipped else "။")))
    else:
        _reasons = []
        for _sk in report["skipped"]:
            if _sk.get("reason") and _sk["reason"] not in _reasons:
                _reasons.append(_sk["reason"])
        _flash(T("Template not applied — " + ("; ".join(_reasons) or "nothing to fill."),
                 "Template မထည့်လိုက်ပါ — " + ("; ".join(_reasons) or "ဖြည့်စရာ မရှိပါ။")),
               kind="warning")
    st.rerun()


def _render_template_checklist(kind):
    """Applied-template checklist for one step page (no-op when none applied).

    One content field per section; guidance stays as a caption, never as
    content. Save writes the fields back into the same namespaced key with
    the step's own save helper, re-loading first so other saved data in the
    dict is never clobbered. Widget keys carry project + template id, so
    another project's text never shows here."""
    if rft is None:
        return
    try:
        target = rft.STEP_TARGETS[kind]
        _load, _save = _template_step_io(kind)
        entry = _load().get(target["key"])
    except Exception:
        return
    if not isinstance(entry, dict) or not entry.get("sections"):
        return
    _tid = str(entry.get("template_id") or "")
    with st.expander(T(f"Template: {entry.get('template_name') or _tid}",
                       f"Template: {entry.get('template_name') or _tid}")):
        st.caption(T("Starter structure only — write your own content in each section, then Save.",
                     "အစပုံစံပဲ — အပိုင်းတိုင်းမှာ ကိုယ့်အကြောင်းအရာ ရေးပြီး Save နှိပ်ပါ။"))
        _keys = []
        for _i, _sec in enumerate(entry["sections"]):
            if not isinstance(_sec, dict):
                continue
            _k = f"tpl_{kind}_{current_project()}_{_tid}_{_i}"
            _keys.append((_i, _k))
            if _k not in st.session_state:
                st.session_state[_k] = str(_sec.get("content") or "")
            st.markdown(f"**{_sec.get('title') or ''}**")
            if _sec.get("guidance"):
                st.caption(str(_sec["guidance"]))
            st.text_area(T("Your content", "ကိုယ့်အကြောင်းအရာ"), key=_k,
                         label_visibility="collapsed", height=90)
        if st.button(T("Save template sections", "Template အပိုင်းများ သိမ်းမယ်"),
                     key=f"tpl_save_{kind}", type="primary"):
            _state = _load()
            _cur = _state.get(target["key"])
            if not isinstance(_cur, dict) or _cur.get("template_id") != _tid:
                _flash(T("Template changed since this page loaded — nothing saved. Reopen the step and try again.",
                         "စာမျက်နှာ ဖွင့်ပြီးနောက် Template ပြောင်းသွားတယ် — ဘာမှ မသိမ်းလိုက်ပါ။ Step ကို ပြန်ဖွင့်ပြီး ထပ်ကြိုးစားပါ။"),
                       kind="warning")
            else:
                for _i, _k in _keys:
                    if _i < len(_cur.get("sections") or []) and isinstance(_cur["sections"][_i], dict):
                        _cur["sections"][_i]["content"] = st.session_state.get(_k, "")
                _save(_state)
                _flash(T("Template sections saved.", "Template အပိုင်းများ သိမ်းပြီးပြီ။"))
            st.rerun()


# office25: Team (item 22) — rf_team renders the page and returns the
# member list; _render_team_section() below is the save caller. It loads
# notes/team.json, passes the signed-in email, and saves once when the
# list changed (add sets session_state["team_member_added"]; remove only
# returns the shorter list, so change is detected by comparison).
# office28: the save goes through store_write_text (local atomic write
# + Drive upload + retry queue, same as usage_log.json in office27) so
# the team list survives a restart/redeploy; load reads the synced
# local notes copy (sync_from_drive restores notes/ files).
# Permissions are list-only — can() is shown, not enforced (owner has
# not decided). The rf_office.py menu entry can replace the Dashboard
# expander later; the two must never render together (fixed widget keys
# in rf_team would clash).
def _render_team_section():
    """Team page + save caller for the current project (no-op when the
    rf_team module failed to import). Load/save faults flash and never
    crash the Dashboard; Streamlit stop/rerun flow is re-raised."""
    if rfteam is None:
        return
    _team_path = NOTES_DIR / "team.json"
    _members = rfteam.load_team(str(_team_path))
    try:
        _updated = rfteam.render_team_page(
            st, members=_members,
            current_user_email=current_user_email(),
            team_path=str(_team_path), project_config=None)
    except Exception as e:
        if type(e).__name__ in ("StopException", "RerunException"):
            raise
        st.warning(T("Team page unavailable right now.",
                     "Team စာမျက်နှာ အခု မရသေးပါ။"))
        return
    # The add signal is consumed here so it can never save twice; the
    # returned list is the source of truth for both add and remove.
    st.session_state.pop("team_member_added", None)
    if _updated is not None and _updated != _members:
        try:
            store_write_text("notes", "team.json",
                             rfteam.dumps_team(_updated))
        except Exception as e:
            if type(e).__name__ in ("StopException", "RerunException"):
                raise
            _flash(T(f"Team not saved: {str(e)[:200]}",
                     f"Team မသိမ်းလိုက်ပါ: {str(e)[:200]}"), kind="error")
            st.rerun()
        _flash(T("Team saved.", "Team သိမ်းပြီးပြီ။"))
        st.rerun()


def _fw_plan_sessions(design):
    """Fieldwork-plan sessions from design.json, normalised (never invented:
    an empty plan returns an empty list)."""
    plan = (design or {}).get("fieldwork_plan") or []
    out = []
    for i, r in enumerate(plan):
        if not isinstance(r, dict):
            continue
        out.append({"session": int(r.get("session") or i + 1),
                    "group": str(r.get("group") or "").strip(),
                    "method": str(r.get("method") or "").strip(),
                    "date": str(r.get("date") or "").strip(),
                    "time": str(r.get("time") or "").strip(),
                    "seats": int(r.get("seats") or 0),
                    "recruited": int(r.get("recruited") or 0),
                    "confirmed": int(r.get("confirmed") or 0),
                    "moderator": str(r.get("moderator") or "").strip(),
                    "moderator_seat": str(r.get("moderator_seat") or "").strip(),
                    "venue": str(r.get("venue") or "").strip()})
    return out


def _fw_session_key(sess):
    """Stable key for a plan session: 'session|group' (group may be empty)."""
    return f"{sess.get('session', '')}|{sess.get('group', '')}"


def _fw_session_label(sess):
    """Short human label for a plan session, from its own fields only."""
    parts = [f"Session {sess.get('session', '')}"]
    if sess.get("group"):
        parts.append(f"— {sess['group']}")
    if sess.get("date"):
        parts.append(f"({sess['date']}" + (f" {sess['time']}" if sess.get("time") else "") + ")")
    return " ".join(parts)


def _fw_question_label(q, lang):
    """Question text in the questionnaire language (fallback: the other one)."""
    if lang == "Myanmar":
        return (q.get("question_mm") or q.get("question_en") or "").strip()
    return (q.get("question_en") or q.get("question_mm") or "").strip()


def _fw_question_options(q, lang):
    """Option list in the questionnaire language (' | '-separated in storage)."""
    raw = q.get("options_mm") if lang == "Myanmar" else q.get("options_en")
    if not raw:
        raw = q.get("options_en") or q.get("options_mm") or ""
    return [o.strip() for o in str(raw).split(" | ") if o.strip()]


def _fw_matches(needle, sel_en, sel_mm):
    """Does the outcome-rule trigger name the selected answer? Substring
    match either way, against the English and Myanmar labels."""
    n = (needle or "").strip().lower()
    if not n:
        return False
    for sel in (sel_en, sel_mm):
        s = (sel or "").strip().lower()
        if s and (n in s or s in n):
            return True
    return False


def _resolve_outcome(outcome, sel_en, sel_mm):
    """Resolve one question's outcome rule against the selected answer.
    Outcome rules come from the v3.25 questionnaire draft format, e.g.
    'Yes → Terminate; No → Continue' or '<answer> → Group <n>' or a bare
    quota tag. Returns {'terminates': bool, 'group': str, 'quota': str}.
    A bare 'Terminate' (no answer named) ends the interview on any answer —
    drafters should write 'X → Terminate' instead (the v3.25 template asks
    for that form); ambiguous rules never invent a group or quota."""
    res = {"terminates": False, "group": "", "quota": ""}
    if not outcome:
        return res
    for seg in str(outcome).split(";"):
        seg = seg.strip()
        if not seg:
            continue
        low = seg.lower()
        if "terminate" in low:
            trigger = None
            if "→" in seg:
                trigger = seg.split("→", 1)[0].strip()
            else:
                m = re.search(r"terminat\w*\s*(?:if|when|on|:)\s*(.+)$", seg, re.IGNORECASE)
                if m:
                    trigger = m.group(1).strip()
            if trigger is None or trigger == "":
                res["terminates"] = True
            elif _fw_matches(trigger, sel_en, sel_mm):
                res["terminates"] = True
            continue
        if "→" in seg:
            left, right = seg.split("→", 1)
            if _fw_matches(left.strip(), sel_en, sel_mm):
                right = right.strip()
                if "group" in right.lower():
                    res["group"] = right
                elif "continue" not in right.lower():
                    res["quota"] = right
            continue
        if low != "continue":
            res["quota"] = seg
    return res


def _responses_header(qdata):
    """CSV header for the responses file: fixed columns, header-field
    columns, then one column per question (contact expands to two)."""
    header = ["submitted_at", "session", "terminated", "terminate_reason",
              "group_assignment", "quota_tag"]
    for h in (qdata or {}).get("header_fields") or []:
        header.append("header_" + _xlsform_slug(h))
    for q in (qdata or {}).get("questions") or []:
        if not isinstance(q, dict):
            continue
        name = (q.get("name") or _xlsform_slug(q.get("code", "")) or "q").strip()
        if q.get("type") == "contact":
            header.append(name + "_name")
            header.append(name + "_phone")
        elif q.get("type") == "note":
            continue
        else:
            header.append(name)
    return header


def _parse_responses_csv(existing_text):
    """(old_header, rows) of an existing responses file. Raises ValueError
    when the text cannot be read as a responses CSV (v3.60 fix F6: this used
    to be swallowed, and a file holding only the new row was written)."""
    import io
    rows = []
    old_header = []
    if existing_text:
        try:
            parsed = list(csv.reader(io.StringIO(existing_text)))
        except Exception as e:
            raise ValueError(f"existing responses file cannot be parsed: {e}") from e
        if parsed:
            old_header = [c.strip() for c in parsed[0]]
            for r in parsed[1:]:
                if any(str(c).strip() for c in r):
                    rows.append(r)
        if existing_text.strip() and not any(old_header):
            raise ValueError("existing responses file has no header row")
    return old_header, rows


def _responses_append_csv(existing_text, header, row):
    """Pure CSV append: parse existing text, merge the header (new columns
    are added, old rows backfilled with ''), append the row. Returns the
    new CSV text. Never drops an existing row."""
    import io
    old_header, rows = _parse_responses_csv(existing_text)
    new_header = list(old_header)
    for c in header:
        if c not in new_header:
            new_header.append(c)
    out_rows = []
    for r in rows:
        d = dict(zip(old_header, [str(c) for c in r]))
        out_rows.append([d.get(c, "") for c in new_header])
    out_rows.append([str(row.get(c, "")) for c in new_header])
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(new_header)
    w.writerows(out_rows)
    return buf.getvalue()


def read_responses():
    """(header, rows) from notes/responses.csv, or ([], []) when none yet."""
    import io
    path = NOTES_DIR / FW_RESPONSES_FILE
    if not path.exists():
        return [], []
    try:
        reader = csv.DictReader(io.StringIO(path.read_text(encoding="utf-8")))
        header = reader.fieldnames or []
        return header, [dict(r) for r in reader]
    except Exception:
        return [], []


def _responses_file_damaged():
    """True when notes/responses.csv exists but cannot be read as CSV text.
    Only reads and parses the file; it never runs the append code."""
    path = NOTES_DIR / FW_RESPONSES_FILE
    if not path.exists():
        return False
    try:
        _parse_responses_csv(path.read_text(encoding="utf-8"))
        return False
    except Exception:
        return True


def append_response_row(header, row):
    """Append one response row to notes/responses.csv (Drive + local).
    Returns the saved path. v3.60 fix F6: if the existing file cannot be
    read, keep a copy of it and stop — never write a file without the old rows."""
    existing = ""
    path = NOTES_DIR / FW_RESPONSES_FILE
    try:
        if path.exists():
            existing = path.read_text(encoding="utf-8")
        _parse_responses_csv(existing)
    except Exception:
        _copy_en, _copy_mm = _damaged_copy_note(_keep_damaged_copy(path))
        _fix_en, _fix_mm = _damaged_repair_hint(FW_RESPONSES_FILE)
        st.error(T(
            f"Response NOT saved. The existing '{FW_RESPONSES_FILE}' is damaged and cannot be read, so it was not overwritten. "
            f"{_copy_en} Write this answer down. {_fix_en}",
            f"Response မသိမ်းလိုက်ပါ။ ရှိပြီးသား '{FW_RESPONSES_FILE}' ပျက်နေပြီး ဖတ်လို့မရလို့ အပေါ်ကနေ ထပ်မရေးလိုက်ပါ။ "
            f"{_copy_mm} ဒီအဖြေကို မှတ်ထားပါ။ {_fix_mm}"))
        st.stop()
    # Outside the try on purpose: the old file is healthy here, so an error in
    # the merge below is a code problem and must not be reported as file damage.
    return store_write_text("notes", FW_RESPONSES_FILE, _responses_append_csv(existing, header, row))


def fieldwork_counts(design=None, fw=None):
    """Real Stage 3 counts for stage_status(): responses, participants,
    field notes, survey files, sessions with confirmed > 0."""
    if design is None:
        design = load_design()
    if fw is None:
        fw = load_fieldwork()
    _h, _rows = read_responses()
    participants = fw.get("participants") or {}
    total_part = sum(len(v) for v in participants.values() if isinstance(v, list))
    confirmed_part = sum(1 for v in participants.values() if isinstance(v, list)
                         for p in v if isinstance(p, dict) and p.get("confirmed"))
    plan = _fw_plan_sessions(design)
    return {"responses": len(_rows),
            "responses_terminated": sum(1 for r in _rows if str(r.get("terminated")) == "1"),
            "participants": total_part,
            "participants_confirmed": confirmed_part,
            "notes": len(fw.get("notes") or []),
            "survey_files": len(fw.get("survey_files") or []),
            "sessions": len(plan),
            "sessions_confirmed": sum(1 for s in plan if s["confirmed"] > 0)}


def import_recruitment_xlsx(data_bytes):
    """Import a recruitment-list XLSX (one sheet per group) into participant
    rows. Returns (groups, stats): groups maps sheet name -> [participant
    dicts]; stats counts sheets/imported/skipped. Only rows present in the
    file are imported — nothing is invented; a row needs a name or a phone,
    and a (name, phone) pair already present in its sheet is skipped.
    Columns not in FW_IMPORT_HEADER_MAP are kept as screener answers under
    their original header."""
    import io
    try:
        import openpyxl
    except ImportError as e:
        return {}, {"sheets": [], "imported": 0, "skipped": 0, "error": str(e)}
    groups = {}
    imported = 0
    skipped = 0
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data_bytes), data_only=True)
    except Exception as e:
        return {}, {"sheets": [], "imported": 0, "skipped": 0, "error": str(e)}
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header_row = None
        for r in rows:
            if r and any(c is not None and str(c).strip() for c in r):
                header_row = r
                break
        if header_row is None:
            continue
        headers = [(str(c).strip() if c is not None else "") for c in header_row]
        norm = [re.sub(r"[\s_]+", "", h.lower()) for h in headers]
        start = rows.index(header_row) + 1
        sheet_parts = []
        seen = set()
        for r in rows[start:]:
            if not r or not any(c is not None and str(c).strip() for c in r):
                skipped += 1
                continue
            part = {f: "" for f in FW_PARTICIPANT_FIELDS if f != "confirmed"}
            part["confirmed"] = False
            part["screener"] = {}
            for idx, val in enumerate(r):
                if idx >= len(headers) or val is None:
                    continue
                v = str(val).strip()
                if not v:
                    continue
                field = FW_IMPORT_HEADER_MAP.get(norm[idx])
                if field:
                    part[field] = v
                else:
                    part["screener"][headers[idx]] = v
            if not part["name"] and not part["phone"]:
                skipped += 1
                continue
            key = (part["name"].lower(), part["phone"])
            if key in seen:
                skipped += 1
                continue
            seen.add(key)
            sheet_parts.append(part)
            imported += 1
        if sheet_parts:
            groups[ws.title] = sheet_parts
    return groups, {"sheets": list(groups.keys()), "imported": imported,
                    "skipped": skipped, "error": ""}


def seating_plan_to_docx(title_text, session, participants, out_path):
    """Seating-plan DOCX for one session, following the sample's layout
    (structure only): title, group line, date line, room line, then one
    2-column table — a merged moderator row on top, then 4 pairs of
    (Respondent NO. header row, detail-card row) = 8 seats. Confirmed
    participants fill the seats in order (seats 1–6, spares 7–8); empty
    seats stay blank. Card fields: Name, Age, Gender, Education,
    Occupation, SEC, Food type, Frequency, Outlet."""
    doc = Document()
    doc.add_paragraph(title_text).runs[0].bold = True
    _s_no = session.get("session", "")
    doc.add_paragraph(f"Group{_s_no}: {session.get('group', '')}")
    _date_line = f"FGD Date: {session.get('date', '')}"
    if session.get("time"):
        _date_line += f", {session['time']}"
    doc.add_paragraph(_date_line)
    doc.add_paragraph(f"FGD Room: {session.get('venue', '')}")
    table = doc.add_table(rows=9, cols=2)
    table.style = "Table Grid"
    _mod = session.get("moderator", "")
    _seat = session.get("moderator_seat", "") or "Seat 1"
    _mcell = table.cell(0, 0).merge(table.cell(0, 1))
    _mcell.text = f"Moderator | {_mod} | {_seat}" if _mod else "Moderator"
    _confirmed = [p for p in (participants or []) if isinstance(p, dict) and p.get("confirmed")]
    _seats = _confirmed[:8]
    _card_fields = [("Name", "name"), ("Age", "age_band"), ("Gender", "gender"),
                    ("Education", "education"), ("Occupation", "occupation"),
                    ("SEC", "sec"), ("Food type", "food_type"),
                    ("Frequency", "frequency"), ("Outlet", "outlet")]
    for _pair in range(4):
        _r = 1 + _pair * 2
        for _c in range(2):
            _n = _pair * 2 + _c + 1
            table.cell(_r, _c).text = f"Respondent NO. {_n}"
            _p = _seats[_n - 1] if _n - 1 < len(_seats) else None
            _cell = table.cell(_r + 1, _c)
            _cell.text = ""
            for _i, (_label, _field) in enumerate(_card_fields):
                _val = str(_p.get(_field, "")) if _p else ""
                _line = f"{_label}: {_val}" if _val else f"{_label}:"
                if _i == 0:
                    _cell.paragraphs[0].text = _line
                else:
                    _cell.add_paragraph(_line)
    doc.save(str(out_path))
    return out_path


# --- v3.27 AI Research Intelligence helpers ---
# NO SAMPLE CONTENT RULE (user, 2026-11-17): the samples he sent (brief,
# proposal, DG, recruitment list/forms, report, Kobo form, seating plan) are
# STRUCTURE reference only — zero sample content (no findings, quotes,
# prices, dates, venues, client/interviewer names, product codes,
# brand/township lists, MMK bands, respondent data) anywhere in this file,
# not as defaults, placeholders, examples, help text, or prompts. Every
# value below comes from the project's OWN saved files or the user's own
# input. Every new page/section starts EMPTY for a new project.
# Evidence verification is deterministic pure-Python matching (no Gemini
# call, no quota): a finding is VERIFIED only when its verbatim quote is
# found word-for-word in a transcript and its claimed n matches what the
# transcripts actually contain. A failed finding stays flagged — nothing is
# auto-fixed or invented. QC corrections never overwrite an original: the
# corrected copy is saved alongside and every correction is audit-logged.
QC_FILE = "qc.json"
QC_AUDIT_FILE = "qc_audit.json"
SURVEY_CLEAN_AUDIT_FILE = "survey_clean_audit.json"
INSIGHTS_FILE = "insights.json"
QC_STATUSES = ["Unchecked", "Checked", "Needs correction", "Corrected"]


def _ev_normalise(text):
    """Lowercase, drop punctuation/symbols, collapse whitespace — for
    matching only. The words themselves are never changed. Punctuation is
    dropped by Unicode category (not [^\\w\\s]) so Myanmar combining marks
    — which are part of the word — survive intact."""
    t = str(text or "").lower()
    t = "".join(ch if unicodedata.category(ch)[0] not in ("P", "S", "C") else " "
                for ch in t)
    return re.sub(r"\s+", " ", t).strip()


def _ev_quote_match(quote, transcript_text):
    """("exact" | "near" | "none", coverage). Exact = the normalised quote
    is a substring of the normalised transcript. Near = at least 80% of the
    quote's tokens appear in the transcript (a quote trimmed at the edges
    or with a word changed). Near never counts as verified."""
    q = _ev_normalise(quote)
    if not q:
        return "none", 0.0
    t = _ev_normalise(transcript_text)
    if q in t:
        return "exact", 1.0
    qt = q.split()
    if not qt:
        return "none", 0.0
    tset = set(t.split())
    hit = sum(1 for w in qt if w in tset)
    cov = hit / len(qt)
    return ("near", cov) if cov >= 0.8 else ("none", cov)


# office30: FGD turns start with a [MM:SS] timestamp (minutes may pass 59
# in a merged file; [HH:MM:SS] accepted too) and labels may be wrapped
# (**Speaker 1:** / [Speaker 1]:) — all still one speaker turn.
_EV_TURN_RE = re.compile(r"(?m)^(?:\[\d{1,3}:\d{2}(?::\d{2})?\]\s*)?(?:\*\*|\[)?(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)(?:\*\*|\])?\s*:", re.IGNORECASE)


def _ev_speakers_with(transcript_text, quote):
    """Speaker labels whose turns contain the quote (exact or near match).
    Turns are 'Speaker N:' blocks; text before the first label is checked
    as its own turn ('Unlabelled')."""
    text = str(transcript_text or "")
    parts = _EV_TURN_RE.split(text)
    speakers = set()
    if parts and _ev_quote_match(quote, parts[0])[0] in ("exact", "near"):
        speakers.add("Unlabelled")
    for i in range(1, len(parts) - 1, 2):
        label = re.sub(r"\s+", " ", parts[i].strip())
        if _ev_quote_match(quote, parts[i + 1])[0] in ("exact", "near"):
            speakers.add(label)
    return speakers


_EV_QUOTE_RE = re.compile(r'>\s*"([^"]+)"\s*(?:—|-)\s*Speaker\s*(\d+)?\s*,?\s*(.*)$')
_EV_INLINE_QUOTE_RE = re.compile(r'"([^"]+)"\s*(?:—|-)\s*Speaker\s*(\d+)?\s*,?\s*(.*)$')
_EV_N_RE = re.compile(r"n\s*=\s*(\d+)\s*(?:of|/)\s*(\d+)", re.IGNORECASE)


def _ev_parse_findings(analysis_text):
    """One entry per finding line: {section, text, claimed_n, claimed_y,
    quotes: [{quote, speaker, source}], no_evidence}. A quote line
    ('> "..." — Speaker N, <file>') attaches to the finding directly above
    it in the same section. A line that is exactly 'No evidence in
    transcripts' is kept with no_evidence=True — an honest empty statement,
    not a claim."""
    out = []
    for sec in parse_sections(analysis_text or ""):
        current = None
        for line in sec["lines"]:
            if not line:
                continue
            if line.strip() == "No evidence in transcripts":
                out.append({"section": sec["title"], "text": line.strip(),
                            "claimed_n": None, "claimed_y": None,
                            "quotes": [], "no_evidence": True})
                current = None
                continue
            m = _EV_QUOTE_RE.match(line)
            if m:
                quote = {"quote": m.group(1).strip(),
                         "speaker": m.group(2) or "",
                         "source": (m.group(3) or "").strip()}
                if current is not None:
                    current["quotes"].append(quote)
                else:
                    out.append({"section": sec["title"], "text": "",
                                "claimed_n": None, "claimed_y": None,
                                "quotes": [quote], "no_evidence": False})
                continue
            nm = _EV_N_RE.search(line)
            entry = {"section": sec["title"], "text": line,
                     "claimed_n": int(nm.group(1)) if nm else None,
                     "claimed_y": int(nm.group(2)) if nm else None,
                     "quotes": [], "no_evidence": False}
            im = _EV_INLINE_QUOTE_RE.search(line)
            if im:
                entry["quotes"].append({"quote": im.group(1).strip(),
                                       "speaker": im.group(2) or "",
                                       "source": (im.group(3) or "").strip()})
            out.append(entry)
            current = entry
    return out


def verify_analysis(analysis_text, transcript_texts):
    """Verify every finding in a saved analysis against the project's
    transcripts ({filename: text}). Returns (results, (verified, total)).
    VERIFIED only on a word-for-word quote + a claimed n the transcripts
    support; anything else is UNVERIFIED with the reason."""
    findings = _ev_parse_findings(analysis_text)
    results = []
    verified = 0
    for f in findings:
        row = {"section": f["section"], "finding": f["text"],
               "quote": "", "speaker": "", "source": "",
               "claimed_n": f["claimed_n"], "claimed_y": f["claimed_y"],
               "found_n": 0, "found_files": [], "status": "UNVERIFIED",
               "reason": ""}
        if f.get("no_evidence"):
            row["status"] = "VERIFIED"
            row["reason"] = "States no evidence — nothing to check"
            results.append(row)
            verified += 1
            continue
        if not f["quotes"]:
            row["reason"] = "No verbatim quote given"
            results.append(row)
            continue
        q = f["quotes"][0]
        row["quote"] = q["quote"]
        row["speaker"] = q["speaker"]
        row["source"] = q["source"]
        best = "none"
        best_cov = 0.0
        files_hit = []
        speakers = set()
        for fname, ttext in (transcript_texts or {}).items():
            m, cov = _ev_quote_match(q["quote"], ttext)
            if m in ("exact", "near"):
                files_hit.append(fname)
                # (file, speaker) pairs: the same "Speaker 1" label in two
                # files is two different respondents.
                speakers |= {(fname, s) for s in _ev_speakers_with(ttext, q["quote"])}
                if m == "exact":
                    best = "exact"
                elif best != "exact":
                    best = "near"
                best_cov = max(best_cov, cov)
        row["found_files"] = files_hit
        row["found_n"] = len(speakers) if speakers else len(files_hit)
        if best == "none":
            row["reason"] = "Quote not found in any transcript"
            if q["source"] and q["source"] not in (transcript_texts or {}):
                row["reason"] += " (cited source file is not in this project)"
        elif best == "near":
            row["reason"] = (f"Quote is a near match only ({best_cov:.0%} of words) "
                             "— not word-for-word")
        else:
            if f["claimed_n"] is None:
                row["status"] = "VERIFIED"
                row["reason"] = "Quote found word-for-word"
            elif row["found_n"] >= f["claimed_n"]:
                row["status"] = "VERIFIED"
                row["reason"] = (f"Quote found; {row['found_n']} speaker(s) "
                                 f"vs claimed n={f['claimed_n']}")
            else:
                row["reason"] = (f"Claimed n={f['claimed_n']}, only "
                                 f"{row['found_n']} speaker(s) found saying it")
        if row["status"] == "VERIFIED":
            verified += 1
        results.append(row)
    return results, (verified, len(results))


def evidence_report_text(analysis_name, results, score):
    """Plain-text evidence-check report, saved to notes/."""
    lines = [f"Evidence check — {analysis_name}",
             f"Verified: {score[0]} of {score[1]} findings", ""]
    for r in results:
        lines.append(f"[{r['status']}] {r['section']} — {r['finding'][:160]}")
        if r["quote"]:
            lines.append(f"  Quote: \"{r['quote']}\"")
            if r["speaker"]:
                lines.append(f"  Cited: Speaker {r['speaker']}, {r['source']}")
            else:
                lines.append(f"  Cited: {r['source']}")
        if r["claimed_n"] is not None:
            lines.append(f"  Claimed: n={r['claimed_n']} of {r['claimed_y']}")
        lines.append(f"  Found: {r['found_n']} speaker(s) in {len(r['found_files'])} file(s) — {r['reason']}")
        lines.append("")
    return "\n".join(lines)


def run_evidence_check(analysis_name):
    """Load a saved analysis + all full transcripts, verify, save the
    report to notes/evidence_check_<stem>.txt (Drive + local). Returns
    (results, score, report_path)."""
    text = (ANALYSIS_DIR / analysis_name).read_text(encoding="utf-8", errors="replace")
    if looks_like_html(text):
        text = html_to_text(text)
    full_files, _pending = get_full_transcripts()
    ttexts = {f.name: f.read_text(encoding="utf-8", errors="replace") for f in full_files}
    results, score = verify_analysis(text, ttexts)
    stem = analysis_name[:-4] if analysis_name.endswith(".txt") else analysis_name
    report = evidence_report_text(analysis_name, results, score)
    path = store_write_text("notes", f"evidence_check_{stem}.txt", report)
    return results, score, path


# --- Stage 4 QC helpers (v3.27) ---
# office30: same label styles as _EV_TURN_RE (optional [MM:SS] timestamp,
# **…:** / […] wrappers) so timestamped FGD lines are not flagged.
_QC_SPEAKER_RE = re.compile(r"^(?:\[\d{1,3}:\d{2}(?::\d{2})?\]\s*)?(?:\*\*|\[)?(Speaker\s*\d+|Moderator|Respondent|Interviewer|ဖြေသူ|မေးသူ)(?:\*\*|\])?\s*:", re.IGNORECASE)
_QC_UNCLEAR_RE = re.compile(r"\[unclear\]", re.IGNORECASE)


def qc_check_text(name, text):
    """Checks on one transcript's text. Returns a list of issue dicts
    {type, count, detail}. Pure counts — the text is never edited here."""
    lines = str(text or "").splitlines()
    issues = []
    unclear = sum(len(_QC_UNCLEAR_RE.findall(ln)) for ln in lines)
    if unclear:
        issues.append({"type": "unclear", "count": unclear,
                       "detail": f"{unclear} [unclear] marker(s)"})
    no_spk = 0
    short = 0
    for ln in lines:
        s = ln.strip()
        if not s or s.startswith("===") or s.startswith("---"):
            continue
        if _QC_SPEAKER_RE.match(s):
            continue
        no_spk += 1
        if len(s) < 10:
            short += 1
    if no_spk:
        issues.append({"type": "no_speaker", "count": no_spk,
                       "detail": f"{no_spk} line(s) without a speaker label"})
    if short:
        issues.append({"type": "short_line", "count": short,
                       "detail": f"{short} very short line(s) — possible truncation"})
    return issues


def load_qc():
    """Saved QC state for the current project, or a fresh empty one."""
    try:
        data = json.loads((NOTES_DIR / QC_FILE).read_text(encoding="utf-8"))
        if isinstance(data, dict):
            data.setdefault("files", {})
            return data
    except Exception:
        pass
    return {"files": {}}


def save_qc(data):
    """Save the QC state (Drive + local, via the notes folder)."""
    _stop_if_damaged(QC_FILE)  # v3.60 F5: never overwrite a damaged file
    return store_write_text("notes", QC_FILE, json.dumps(data, ensure_ascii=False, indent=2))


def qc_run_all():
    """Run checks over each full transcript (merged files or single files);
    keep existing statuses, add 'Unchecked' for new files; return the qc dict."""
    qc = load_qc()
    files = qc.setdefault("files", {})
    full_files, _pending = get_full_transcripts()
    for f in full_files:
        entry = files.setdefault(f.name, {"status": "Unchecked", "checked_at": "", "issues": []})
        entry["issues"] = qc_check_text(f.name, f.read_text(encoding="utf-8", errors="replace"))
        entry["checked_at"] = datetime.datetime.now(ZoneInfo("Asia/Rangoon")).strftime("%Y-%m-%d %H:%M")
    save_qc(qc)
    return qc


def qc_load_audit():
    """Audit trail entries (newest last), or [] when none exist."""
    try:
        data = json.loads((NOTES_DIR / QC_AUDIT_FILE).read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def qc_log_audit(entry):
    """Append one entry to the audit trail (Drive + local)."""
    audit = qc_load_audit()
    audit.append(entry)
    store_write_text("notes", QC_AUDIT_FILE, json.dumps(audit, ensure_ascii=False, indent=2))
    return audit


def _qc_first_diff(before_text, after_text):
    """First differing line (before, after), truncated — for the audit trail."""
    b_lines = str(before_text or "").splitlines()
    a_lines = str(after_text or "").splitlines()
    for i in range(max(len(b_lines), len(a_lines))):
        b = b_lines[i] if i < len(b_lines) else ""
        a = a_lines[i] if i < len(a_lines) else ""
        if b != a:
            return b[:160], a[:160]
    return "", ""


def qc_save_correction(name, corrected_text, note=""):
    """Save a corrected copy — the ORIGINAL file is never overwritten.
    Corrected copy: <stem>_corrected.txt in the transcripts folder, so it
    can be picked for analysis like any full transcript. Every correction
    is logged to the audit trail and the file's status becomes Corrected.
    Returns (path_or_None, message)."""
    orig = None
    for d in (OUTPUT_DIR, MERGED_DIR):
        p = d / name
        if p.exists():
            orig = p
            break
    if orig is None:
        return None, "Original file not found."
    original_text = orig.read_text(encoding="utf-8", errors="replace")
    if original_text == corrected_text:
        return None, "No changes — nothing saved."
    stem = name[:-4] if name.endswith(".txt") else name
    corr_name = f"{stem}_corrected.txt"
    out_path = store_write_text("transcripts", corr_name, corrected_text)
    before, after = _qc_first_diff(original_text, corrected_text)
    qc_log_audit({
        "timestamp": datetime.datetime.now(ZoneInfo("Asia/Rangoon")).strftime("%Y-%m-%d %H:%M"),
        "file": name, "corrected_file": corr_name,
        "action": "correction",
        "before": before, "after": after, "note": note or "",
    })
    qc = load_qc()
    entry = qc.setdefault("files", {}).setdefault(name, {"status": "Unchecked", "checked_at": "", "issues": []})
    entry["status"] = "Corrected"
    save_qc(qc)
    return out_path, f"Saved corrected copy: {corr_name} (original untouched)."


def _qc_summary():
    """(checked, corrected, needs_correction, total_files, audit_entries)
    for stage_status() — from notes/qc.json + notes/qc_audit.json."""
    qc = load_qc()
    files = qc.get("files", {})
    checked = sum(1 for e in files.values()
                  if isinstance(e, dict) and e.get("status") in ("Checked", "Needs correction", "Corrected"))
    corrected = sum(1 for e in files.values()
                    if isinstance(e, dict) and e.get("status") == "Corrected")
    needs = sum(1 for e in files.values()
                if isinstance(e, dict) and e.get("status") == "Needs correction")
    return checked, corrected, needs, len(files), len(qc_load_audit())


# --- office35 start: transcript mistake checks (rf_cleanse, step 3.2) ---
# Owner direction: clean transcription AI mistakes — made-up, wrong,
# off-topic text. Checks FLAG lines only; original never changed; cleaned
# copy saved beside original only after researcher keep/fix/drop decisions.
def _cleanse_topic_words():
    """DG + brief + codebook words for the off-topic check (best effort)."""
    words = set()
    try:
        dg = str(load_design().get("dg_text") or "")
        words.update(re.findall(r"[A-Za-z]{4,}|[\u1000-\u109f]{3,}", dg))
    except Exception:
        pass
    try:
        for v in (load_brief() or {}).values():
            if isinstance(v, str):
                words.update(re.findall(r"[A-Za-z]{4,}|[\u1000-\u109f]{3,}", v))
    except Exception:
        pass
    try:
        cb, _corrupt = load_codebook()
        for c in cb.get("codes") or []:
            for k in ("name_en", "name_mm"):
                words.update(re.findall(r"[A-Za-z]{4,}|[\u1000-\u109f]{3,}",
                                        str(c.get(k) or "")))
    except Exception:
        pass
    return sorted(words)


def _render_cleanse_section(selected, path):
    """office35: run checks button + review table + save cleaned copy."""
    if rfcl is None:
        return
    _key = re.sub(r"[^\w]+", "_", selected)
    with st.expander(T("Transcript mistake check — made-up / wrong / off-topic",
                       "Transcript အမှားစစ်ဆေးခြင်း — ဖန်တီး / မှား / အကြောင်းအရာလွဲ")):
        st.caption(T(rfcl.HONEST_LIMIT_EN, rfcl.HONEST_LIMIT_MM))
        _words = st.text_input(
            T("Project word list (brand names, numbers — comma separated)",
              "Project စကားလုံးစာရင်း (brand နာမည်၊ ဂဏန်း — ကော်မာခွဲ)"),
            key="cleanse_words_" + _key)
        _audio_min = st.number_input(
            T("Audio length in minutes (0 = unknown)",
              "အသံဖိုင် အရှည် မိနစ် (0 = မသိ)"),
            min_value=0.0, value=0.0, step=1.0, key="cleanse_audio_" + _key)
        _c1, _c2 = st.columns(2)
        if _c1.button(T("Run mistake checks (no AI)", "အမှားစစ်မယ် (AI မပါ)"),
                      key="cleanse_run_" + _key, type="primary"):
            _text = path.read_text(encoding="utf-8", errors="replace")
            _flags = rfcl.check_piece(
                _text,
                audio_seconds=(_audio_min * 60) or None,
                word_list=[w.strip() for w in _words.split(",") if w.strip()],
                topic_words=_cleanse_topic_words())
            st.session_state["cleanse_flags_" + _key] = _flags
            st.rerun()
        if _c2.button(T("AI second pass (1 call, marks only)",
                        "AI ဒုတိယအကြိမ် စစ်မယ် (1 call၊ အမှတ်အသားပဲ)"),
                      key="cleanse_ai_" + _key):
            _text = path.read_text(encoding="utf-8", errors="replace")
            with st.spinner(T("AI checking…", "AI စစ်နေပါတယ်…")):
                try:
                    def _cleanse_ask(_p):
                        _t, _m = ask_gemini(_p)  # Usage counted inside
                        if _t is None:
                            raise RuntimeError(_m)
                        return _t
                    _ai_flags = rfcl.run_ai_pass(_text, _cleanse_ask)
                except Exception as _e:
                    _ai_flags = []
                    st.error(str(_e)[:300])
            _flags = st.session_state.get("cleanse_flags_" + _key, [])
            _seen = {(f["line"], f["reason"]) for f in _flags}
            st.session_state["cleanse_flags_" + _key] = _flags + [
                f for f in _ai_flags if (f["line"], f["reason"]) not in _seen]
            st.rerun()
        _flags = st.session_state.get("cleanse_flags_" + _key)
        if _flags is None:
            return
        _sum = rfcl.summarize_flags(_flags)
        st.caption(T(
            f"Flagged {_sum['lines']} line(s): made-up {_sum['made_up']}, "
            f"wrong {_sum['wrong']}, off-topic {_sum['off_topic']}.",
            f"အမှတ်အသားပြ စာကြောင်း {_sum['lines']} ကြောင်း: ဖန်တီး "
            f"{_sum['made_up']}၊ မှား {_sum['wrong']}၊ အကြောင်းအရာလွဲ "
            f"{_sum['off_topic']}။"))
        if not _flags:
            st.success(T("No suspicious lines found by the checks.",
                         "စစ်ဆေးမှုမှာ သံသယဖြစ်စရာ စာကြောင်း မတွေ့ပါ။"))
            return
        _text = path.read_text(encoding="utf-8", errors="replace")
        # office47: Gemini meaning suggestions — suggest only, the
        # researcher approves / edits / rejects every line. Original
        # untouched; cleaned copy comes from approved lines only.
        _sugs = st.session_state.get("cleanse_sugs_" + _key, {})
        if hasattr(rfcl, "run_meaning_pass"):
            _calls = rfcl.estimate_meaning_calls(_text, _flags)
            st.caption(T(
                f"⚠️ Gemini meaning suggestions use AI: about {_calls} "
                "call(s) for the flagged lines. Free quota is limited — "
                "suggestions are never applied automatically; you "
                "approve / edit / reject each line.",
                f"⚠️ Gemini အဓိပ္ပါယ် အကြံပြုချက်က AI သုံးရမယ်: "
                f"အမှတ်အသားပြ စာကြောင်းတွေအတွက် {_calls} call လောက်။ "
                "Free quota ကန့်သတ်ရှိတယ် — အကြံပြုချက်ကို အလိုအလျောက် "
                "မသုံးပါ၊ စာကြောင်းတိုင်းကို ကိုယ်တိုင် အတည်ပြု/ပြင်/ပယ်ရမယ်။"))
            if st.button(T("Gemini meaning suggestions",
                           "Gemini အဓိပ္ပါယ် အကြံပြုချက်"),
                         key="cleanse_meaning_" + _key):
                def _meaning_ask(_p):
                    _t, _m = ask_gemini(_p)  # Usage counted inside
                    if _t is None:
                        raise RuntimeError(_m)
                    return _t
                with st.spinner(T("Gemini suggesting…",
                                  "Gemini အကြံပြုနေပါတယ်…")):
                    _sugs, _meta = rfcl.run_meaning_pass(
                        _text, _flags, _meaning_ask,
                        word_list=[w.strip() for w in _words.split(",")
                                   if w.strip()])
                st.session_state["cleanse_sugs_" + _key] = _sugs
                for _err in _meta["errors"]:
                    st.warning("⚠️ " + _err)
                _flash(T(
                    f"Gemini suggested {_meta['suggested']} fix(es), "
                    f"keep {_meta['keep']}, no suggestion "
                    f"{_meta['missing']} ({_meta['calls']} call(s)). "
                    "Nothing applied yet — decide per line below.",
                    f"Gemini က ပြင်ရန် {_meta['suggested']} ခု၊ ထား "
                    f"{_meta['keep']} ခု အကြံပြုတယ် ({_meta['calls']} call)။ "
                    "ဘာမှ မသုံးရသေးပါ — အောက်မှာ တစ်ခုချင်း ဆုံးဖြတ်ပါ။"))
                st.rerun()
        # Row table: one row per flagged transcript line —
        # original | Gemini suggestion | take original / take
        # suggestion / edit own text / drop row. Human decides
        # every row; choices are saved in cleanse_audit.json.
        _decisions = {}
        _row_choices = {}
        _hc = st.columns([1, 4, 4, 3])
        _hc[0].caption(T("Line", "ကြောင်း"))
        _hc[1].caption(T("Original", "မူရင်း"))
        _hc[2].caption(T("Gemini suggestion", "Gemini အကြံပြုချက်"))
        _hc[3].caption(T("Take / edit", "ယူ / ပြင်"))
        _opt_labels = {
            "original": T("Take original", "မူရင်း ယူမယ်"),
            "suggestion": T("Take suggestion", "အကြံပြုချက် ယူမယ်"),
            "edit": T("Edit own text", "ကိုယ်တိုင် ပြင်မယ်"),
            "drop": T("Drop row", "ဒီကြောင်း ဖယ်မယ်"),
        }
        for _row in rfcl.build_review_rows(_flags, _text):
            _sug = _sugs.get(_row["line"]) or _sugs.get(str(_row["line"]))
            _has_sug = bool(_sug and not _sug.get("keep"))
            _rc = st.columns([1, 4, 4, 3])
            _rc[0].markdown(f"**{_row['line']}**")
            _rc[0].caption(f"{_row['time']} {_row['speaker']}")
            _rc[0].caption(", ".join(_row["categories"]))
            _rc[1].text(_row["text"])
            if _has_sug:
                _rc[2].text(_sug["suggested"])
                if _sug.get("reason"):
                    _rc[2].caption("Gemini: " + _sug["reason"])
            elif _sug:
                _rc[2].caption(T("Gemini: keep as is.",
                                 "Gemini: ဒီအတိုင်း ထားပါ။"))
            else:
                _rc[2].caption("—")
            _opts = (["original", "suggestion", "edit", "drop"]
                     if _has_sug else ["original", "edit", "drop"])
            _choice = _rc[3].selectbox(
                T("Decision", "ဆုံးဖြတ်ချက်"), _opts,
                format_func=lambda _o: _opt_labels[_o],
                key=f"cleanse_row_act_{_key}_{_row['line']}",
                label_visibility="collapsed")
            _fix = ""
            if _choice == "edit":
                _fix = _rc[3].text_input(
                    T("Own text (body only)", "ကိုယ်ပိုင်စာသား"),
                    value=(_sug["suggested"] if _has_sug
                           else _row["text"]),
                    key=f"cleanse_row_fix_{_key}_{_row['line']}")
            _row_choices[str(_row["line"])] = {
                "choice": _choice, "text": _fix,
                "original": _row["text"],
                "suggestion": (_sug["suggested"] if _has_sug else "")}
            if _choice == "suggestion":
                _decisions[_row["line"]] = {
                    "action": "fix", "text": _sug["suggested"]}
            elif _choice == "edit":
                _decisions[_row["line"]] = {
                    "action": "fix",
                    "text": _fix.strip() or _row["text"]}
            elif _choice == "drop":
                _decisions[_row["line"]] = {"action": "drop", "text": ""}
            else:  # take original
                _decisions[_row["line"]] = {"action": "keep", "text": ""}
            st.caption("; ".join(_row["reasons"]))
            st.divider()
        if st.button(T("Save cleaned copy (original untouched)",
                       "သန့်စင်ထားတဲ့ မိတ္တူသိမ်းမယ် (မူရင်း မထိ)"),
                     key="cleanse_save_" + _key, type="primary"):
            _cleaned, _audit, _counts = rfcl.apply_decisions(_text, _decisions)
            _stem = selected[:-4] if selected.endswith(".txt") else selected
            _name = f"{_stem}_cleaned.txt"
            store_write_text("transcripts", _name, _cleaned)
            try:
                _old = json.loads((NOTES_DIR / "cleanse_audit.json")
                                  .read_text(encoding="utf-8"))
                if not isinstance(_old, list):
                    _old = []
            except Exception:
                _old = []
            _old.append({
                "timestamp": datetime.datetime.now(
                    ZoneInfo("Asia/Rangoon")).strftime("%Y-%m-%d %H:%M"),
                "file": selected, "cleaned_file": _name,
                "counts": _counts, "audit": _audit,
                "row_choices": _row_choices})
            store_write_text("notes", "cleanse_audit.json",
                             json.dumps(_old, ensure_ascii=False, indent=2))
            _flash(T(
                f"Saved {_name} — flagged {_counts['flagged']}, "
                f"kept {_counts['kept']}, fixed {_counts['fixed']}, "
                f"dropped {_counts['dropped']}. Original untouched.",
                f"{_name} သိမ်းပြီးပြီ — အမှတ်အသားပြ {_counts['flagged']}၊ "
                f"ထား {_counts['kept']}၊ ပြင် {_counts['fixed']}၊ "
                f"ဖယ် {_counts['dropped']}။ မူရင်း မထိပါ။"))
            st.rerun()
# --- office35 end ---

# --- office44 start: transcript translation (rf_translate, step 3.2) ---
# Owner direction: translate at the transcript stage so meaning can be
# checked. Myanmar original is evidence, never changed; English saved
# to notes/<stem>_en.txt + translation_audit.json.
def _render_translate_section(selected, path):
    if rftr is None:
        return
    def _translate_ask(_p):
        _t, _m = ask_gemini(_p)  # Usage counted inside
        if _t is None:
            raise RuntimeError(_m)
        return _t
    rftr.render_translate_section(
        st, T, selected, path, NOTES_DIR, _translate_ask,
        store_write_text, flash=_flash)
# --- office44 end ---

# --- office45 start: theme extraction/selection (rf_themes_extract, 3.3) ---
def _render_themes_section():
    if rfth is None:
        return
    _th_data, _th_bad = load_coded_quotes()
    _th_cb, _th_cb_bad = load_codebook()
    def _theme_ask(_p):
        _t, _m = ask_gemini(_p)  # Usage counted inside
        if _t is None:
            raise RuntimeError(_m)
        return _t
    rfth.render_themes_section(
        st, T, _th_data.get("quotes", []), _th_cb, NOTES_DIR,
        store_write_text, flash=_flash, ask_ai=_theme_ask,
        objectives=str(load_brief().get("objectives") or ""))
# --- office45 end ---

# --- office46: selected themes only feed analysis/report ---
def _theme_selection():
    return rfth.load_selected(NOTES_DIR) if rfth is not None else None

def _theme_scope_block():
    return rfth.scope_block(_theme_selection()) if rfth is not None else ""

def _theme_base_caption():
    _cap = rfth.base_caption(_theme_selection()) if rfth is not None else None
    if _cap:
        st.caption(T(_cap[0], _cap[1]))
# --- office46 end ---



# --- Insights builder helpers (v3.27) ---
def load_insights():
    """Saved insights for the current project, or a fresh empty list."""
    try:
        data = json.loads((NOTES_DIR / INSIGHTS_FILE).read_text(encoding="utf-8"))
        if isinstance(data, dict):
            data.setdefault("insights", [])
            return data
    except Exception:
        pass
    return {"insights": []}


def save_insights(data):
    """Save the insights (Drive + local, via the notes folder)."""
    _stop_if_damaged(INSIGHTS_FILE)  # v3.60 F5: never overwrite a damaged file
    return store_write_text("notes", INSIGHTS_FILE, json.dumps(data, ensure_ascii=False, indent=2))


def _ins_qual_findings():
    """Qual findings from SAVED analysis files: each entry {statement,
    quotes: [{quote, speaker, source}], section, analysis_file}. Only from
    saved files — nothing is generated here."""
    out = []
    for f in sorted(ANALYSIS_DIR.glob("*_analysis.txt")):
        text = f.read_text(encoding="utf-8", errors="replace")
        if looks_like_html(text):
            text = html_to_text(text)
        for entry in _ev_parse_findings(text):
            if entry.get("no_evidence") or not entry.get("text"):
                continue
            out.append({"statement": entry["text"], "quotes": entry.get("quotes", []),
                        "section": entry.get("section", ""), "analysis_file": f.name})
    return out


def _ins_quant_numbers():
    """Quant numbers from saved quant summaries (quant_*.txt): each entry
    {label, value, source}. Numbers come from the Quant page's computed
    tables — never invented here. Interpretation files are skipped."""
    out = []
    for f in sorted(ANALYSIS_DIR.glob("quant_*.txt")):
        if f.name.endswith("_interpretation.txt"):
            continue
        text = f.read_text(encoding="utf-8", errors="replace")
        for sec in parse_sections(text):
            for line in sec["lines"]:
                m = re.match(r"(.+?):\s*(\d+)\s*\(([\d.]+)%\)", line)
                if m:
                    out.append({"label": f"{sec['title']} — {m.group(1).strip()}",
                                "value": f"{m.group(2)} ({m.group(3)}%)",
                                "source": f.name})
    return out


def _ins_dg_sections():
    """Section titles from the saved Discussion Guide
    (notes/discussion_guide.txt) — what an insight can answer."""
    titles = []
    dg_path = NOTES_DIR / "discussion_guide.txt"
    if dg_path.exists():
        for b in _dg_parse(dg_path.read_text(encoding="utf-8", errors="replace")):
            if b.get("kind") in ("h2", "h3") and b.get("text"):
                titles.append(b["text"])
            elif b.get("kind") == "para" and re.match(r"^Section \d+\s*:", b.get("text", "")):
                titles.append(b["text"])
    return titles


def cross_interview_themes():
    """Theme x transcript presence from saved SINGLE-transcript analyses.
    Returns (themes, files): themes[title][filename] = finding count.
    Multi-interview analyses are excluded — they already combine
    interviews."""
    files = [f for f in sorted(ANALYSIS_DIR.glob("*_analysis.txt"))
             if not f.name.startswith("multi_")]
    themes = {}
    for f in files:
        text = f.read_text(encoding="utf-8", errors="replace")
        if looks_like_html(text):
            text = html_to_text(text)
        for sec in parse_sections(text):
            n = len([ln for ln in sec["lines"]
                     if ln and ln != "No evidence in transcripts"
                     and not ln.startswith("> ")])
            themes.setdefault(sec["title"], {})[f.name] = n
    return themes, [f.name for f in files]


_SA_INFO = None
_SA_TRIED = False
_OAUTH_INFO = None
_OAUTH_TRIED = False
_DRIVE_SERVICE = None
_DOCS_SERVICE = None
_FOLDER_IDS = {}


def _load_sa_info():
    """Service-account credentials, from (in order):
    st.secrets["gcp_service_account"] (dict), env GOOGLE_SERVICE_ACCOUNT_JSON
    (JSON string), or drive-service-account.json next to app.py."""
    try:
        sa = st.secrets.get("gcp_service_account")
        if sa:
            return dict(sa)
    except Exception:
        pass
    try:
        raw_secret = st.secrets.get("GOOGLE_SERVICE_ACCOUNT_JSON")
        if isinstance(raw_secret, dict):
            return dict(raw_secret)
        if raw_secret:
            return json.loads(raw_secret)
    except Exception:
        pass
    raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")
    if raw:
        try:
            return json.loads(raw)
        except Exception:
            pass
    p = APP_DIR / "drive-service-account.json"
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            pass
    return None


def _load_oauth_info():
    """OAuth user credentials (the consultant account itself), from (in order):
    st.secrets["google_oauth"] (dict with client_id, client_secret,
    refresh_token, optional token_uri) or env GOOGLE_OAUTH_JSON (JSON string
    with the same keys). The refresh token is obtained once on the user's PC
    (get_refresh_token.py) and pasted into Streamlit secrets — the app never
    asks the user to sign in. Returns the dict, or None."""
    try:
        o = st.secrets.get("google_oauth")
        # NOTE (v3.1 fix): st.secrets sections are AttrDict, NOT plain dict,
        # so isinstance(o, dict) is False and OAuth was silently skipped.
        # Duck-type instead: any mapping with a refresh_token counts.
        if o is not None and o.get("refresh_token"):
            return dict(o)
    except Exception:
        pass
    raw = os.environ.get("GOOGLE_OAUTH_JSON")
    if raw:
        try:
            o = json.loads(raw)
            if isinstance(o, dict) and o.get("refresh_token"):
                return dict(o)
        except Exception:
            pass
    return None


def _load_all_auth():
    """Load both credential sources once (OAuth first, service account second)."""
    global _SA_INFO, _SA_TRIED, _OAUTH_INFO, _OAUTH_TRIED
    if not _SA_TRIED:
        _SA_TRIED = True
        _SA_INFO = _load_sa_info()
    if not _OAUTH_TRIED:
        _OAUTH_TRIED = True
        _OAUTH_INFO = _load_oauth_info()


def drive_available():
    """True when Drive credentials exist AND the Google API packages are installed."""
    _load_all_auth()
    if not (_OAUTH_INFO or _SA_INFO):
        return False
    try:
        import googleapiclient.discovery  # noqa: F401
        from google.oauth2 import service_account  # noqa: F401
        from google.oauth2 import credentials  # noqa: F401
        return True
    except Exception:
        return False


def drive_auth_mode():
    """Which credentials Drive uses: "oauth", "service", or None."""
    _load_all_auth()
    if _OAUTH_INFO:
        return "oauth"
    if _SA_INFO:
        return "service"
    return None


def docs_available():
    return drive_available()


# --- Login (v3.3): Google sign-in + allowlist ---
# Config lives in Streamlit secrets (never in the repo):
#   [auth]
#   redirect_uri = "https://researchflowmaster.streamlit.app/oauth2callback"
#   cookie_secret = "<random string>"
#   client_id = "<Web OAuth client id>"
#   client_secret = "<Web OAuth client secret>"
#   server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"
#   [access]
#   owners = ["soemoe.consultant@gmail.com"]
#   allowed = ["soemoekyawww@gmail.com"]
# Production fails closed if [auth] is missing. Localhost can be opened explicitly
# with RESEARCHFLOW_ALLOW_LOCAL_OPEN_ACCESS=1.
# NOTE: the consent screen is in Testing mode, so Google only lets test users
# sign in — add every allowed email as a test user (or switch to Production).

def _auth_configured():
    try:
        return bool(st.secrets.get("auth"))
    except Exception:
        return False


# Owner's two emails are always owners (office36, owner order 2026-12-12),
# merged with secrets [access] so a secrets edit can never lock the owner out.
_BUILTIN_OWNER_EMAILS = ("soemoe.consultant@gmail.com", "soemoekyawww@gmail.com")


def _allowed_emails():
    """(owners, allowed) email lists: built-in owners + secrets [access]."""
    owners, allowed = list(_BUILTIN_OWNER_EMAILS), []
    try:
        acc = st.secrets.get("access")
        if acc is not None:
            owners += [str(e).strip().lower() for e in (acc.get("owners") or [])]
            allowed = [str(e).strip().lower() for e in (acc.get("allowed") or [])]
    except Exception:
        pass
    owners = list(dict.fromkeys(e for e in owners if e))
    allowed = list(dict.fromkeys(e for e in allowed if e and e not in owners))
    return owners, allowed


def current_user_email():
    try:
        return (st.user.email or "").strip().lower()
    except Exception:
        return ""


def current_user_is_owner():
    return _is_owner_email(current_user_email())


def _is_local_request():
    """Return True only for loopback hostnames; unknown hosts are not local."""
    try:
        host = str(st.context.headers.get("host", "")).split(":", 1)[0].strip().lower()
        return host in {"localhost", "127.0.0.1", "::1"}
    except Exception:
        return False


# --- Landing page (v3.21): signed-out visitors see ResearchFlow itself, not
# a bare login form. Presentation only — the gate, [auth] requirement,
# redirect_uri and allowlist below are unchanged. This style block is separate
# from CUSTOM_CSS because login_gate() runs before CUSTOM_CSS is injected.
LOGIN_CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=Noto+Sans+Myanmar:wght@400;500;600;700;800&display=swap');
.rf-land { font-family: 'Inter', 'Noto Sans Myanmar', 'Myanmar Text', -apple-system, 'Segoe UI', sans-serif; text-align: center; padding: 2.5rem 0 0.5rem; }
.rf-land img { width: 96px; height: 96px; border-radius: 50%; }
.rf-land h1 { color: #1C1E20; font-size: 1.9rem; font-weight: 800; margin: 0.9rem 0 2px; padding: 0; line-height: 1.4; }
.rf-land .sub { color: #5C6165; font-size: 1.05rem; font-weight: 600; margin-bottom: 0.9rem; line-height: 1.6; }
.rf-land-note { text-align: center; color: #5C6165; font-size: 0.875rem; margin-top: 0.75rem; line-height: 1.6; }
div.stButton > button[kind="primary"], button[data-testid="stBaseButton-primary"] { background: #063C31 !important; border-color: #063C31 !important; color: #FFFFFF !important; font-weight: 700 !important; border-radius: 0.625rem !important; min-height: 3rem; }
div.stButton > button[kind="primary"] p, button[data-testid="stBaseButton-primary"] p { color: #FFFFFF !important; font-weight: 700 !important; }
[data-testid="stToolbarActions"], [data-testid="stAppDeployButton"], [data-testid="stMainMenu"], #MainMenu { display: none !important; }
@media (min-width: 769px) { html { font-size: 14px !important; } }
</style>
"""


def _landing_header():
    """Simple landing shown before login: logo, name, one line (v3.93)."""
    st.markdown(LOGIN_CSS, unsafe_allow_html=True)
    _l, _c, _r = st.columns([1.4, 1.2, 1.4])
    with _c:
        st.markdown(
            '<div class="rf-land">'
            '<img src="' + rf._LOGO_ICON + '" width="96" height="96" alt=""/>'
            '<h1>ResearchFlow Master</h1>'
            '<div class="sub">Market Research AI</div></div>',
            unsafe_allow_html=True,
        )


def login_gate():
    """Require Google sign-in + allowlist. Open access is opt-in on localhost only.
    Auth behaviour is unchanged in v3.21 — only the signed-out view is a
    branded landing page instead of a bare login form."""
    if not _auth_configured():
        local_open = os.environ.get("RESEARCHFLOW_ALLOW_LOCAL_OPEN_ACCESS", "").strip() == "1"
        if local_open and _is_local_request():
            return ""
        _landing_header()
        st.error(T("[auth] configuration is missing. Online deployment is closed for security.", "[auth] configuration မရှိပါ။ Online deployment ကို လုံခြုံရေးအတွက် ပိတ်ထားပါတယ်။"))
        st.info(T("For local development, set RESEARCHFLOW_ALLOW_LOCAL_OPEN_ACCESS=1 on localhost. For online use, add [auth] and [access] to the Streamlit secrets.", "Local development အတွက် localhost မှာ RESEARCHFLOW_ALLOW_LOCAL_OPEN_ACCESS=1 ကို သတ်မှတ်ပါ။ Online အသုံးပြုရန် Streamlit secrets ထဲတွင် [auth] နှင့် [access] ကို ထည့်ပါ။"))
        st.stop()
    if not st.user.is_logged_in:
        _landing_header()
        _l, _c, _r = st.columns([1.4, 1.2, 1.4])
        with _c:
            if st.button(
                T("Sign in with Google", "Google နဲ့ sign in ဝင်ပါ"),
                type="primary",
                use_container_width=True,
                key="rf_login_btn",
            ):
                st.login()
            st.markdown(
                '<div class="rf-land-note">'
                + T("Only accounts approved by the owner can enter.",
                    "Owner က ခွင့်ပြုထားတဲ့ account ပဲ ဝင်ရတယ်။")
                + '</div>',
                unsafe_allow_html=True,
            )
        st.stop()
    email = current_user_email()
    owners, allowed = _allowed_emails()
    if email not in owners + allowed:
        _landing_header()
        st.error(T("This account cannot sign in — only accounts approved by the owner can.", "ဒီ account နဲ့ ဝင်လို့ မရဘူး — owner က ခွင့်ပြုထားတဲ့ account ပဲ ဝင်ရတယ်။"))
        st.write(T(f"Signed in as: {email}", f"ဝင်ထားတဲ့ account: {email}"))
        if st.button(T("Log out", "Log out ထွက်မယ်")):
            st.logout()
        st.stop()
    return email


def _sa_credentials():
    _load_all_auth()
    if not _SA_INFO:
        return None
    try:
        from google.oauth2 import service_account
        return service_account.Credentials.from_service_account_info(_SA_INFO, scopes=DRIVE_SCOPES)
    except Exception:
        return None


def _drive_credentials():
    """OAuth user credentials first (files belong to the user, whose storage
    quota applies); service account only as fallback. The google-auth
    library refreshes the OAuth access token automatically on first use."""
    _load_all_auth()
    if _OAUTH_INFO:
        try:
            from google.oauth2.credentials import Credentials
            return Credentials(
                token=None,
                refresh_token=_OAUTH_INFO.get("refresh_token"),
                client_id=_OAUTH_INFO.get("client_id"),
                client_secret=_OAUTH_INFO.get("client_secret"),
                token_uri=_OAUTH_INFO.get("token_uri") or "https://oauth2.googleapis.com/token",
                scopes=DRIVE_SCOPES,
            )
        except Exception:
            pass
    return _sa_credentials()


def _drive_service():
    global _DRIVE_SERVICE
    if _DRIVE_SERVICE is None:
        try:
            from googleapiclient.discovery import build
            _DRIVE_SERVICE = build("drive", "v3", credentials=_drive_credentials())
        except Exception:
            _DRIVE_SERVICE = False
    return _DRIVE_SERVICE or None


def _docs_service():
    global _DOCS_SERVICE
    if _DOCS_SERVICE is None:
        try:
            from googleapiclient.discovery import build
            _DOCS_SERVICE = build("docs", "v1", credentials=_drive_credentials())
        except Exception:
            _DOCS_SERVICE = False
    return _DOCS_SERVICE or None


def _drive_find_folders(name, parent_id):
    """office8 (A1): ALL non-trashed folders with this exact name directly
    under this parent, sorted OLDEST first (createdTime, then id). When Drive
    holds two folders with the same name (a double create), every caller
    therefore lands on the same one — the first-created — every time.
    Read-only: nothing in Drive is deleted, renamed or moved."""
    svc = _drive_service()
    q = (
        f"name = '{name}' and mimeType = 'application/vnd.google-apps.folder' "
        f"and '{parent_id}' in parents and trashed = false"
    )
    files, token = [], None
    while True:
        res = svc.files().list(q=q, fields="files(id,name,createdTime),nextPageToken",
                               pageSize=100, pageToken=token).execute()
        files += res.get("files", [])
        token = res.get("nextPageToken")
        if not token:
            break
    # no createdTime (should not happen) sorts last, so a dated folder wins
    files.sort(key=lambda f: (str(f.get("createdTime") or "9999"), str(f.get("id") or "")))
    return files


def _drive_find_folder(name, parent_id):
    """Id of <parent>/<name>, or None. office8 (A1): with duplicates, the oldest."""
    files = _drive_find_folders(name, parent_id)
    return files[0]["id"] if files else None


# office8 (A1): a resolved folder id is remembered for this long. Streamlit
# re-runs app.py from the top on every click, so the module globals above
# (_FOLDER_IDS) are EMPTY again in each run — before office8 every run (and
# every one of the 4-6 lookups inside a run) searched Drive again, and a
# folder created a moment earlier is not always in Drive's search results
# yet. Short on purpose: a folder the user trashes in Drive is looked up
# again after at most this many seconds.
_DRIVE_FOLDER_TTL_S = 120


def _drive_folder_state():
    """office8 (A1): ONE lock + id cache for the whole server process. It
    is kept on the `sys` module because app.py's own globals are rebuilt on
    every Streamlit run; dict.setdefault is atomic, so two sessions starting
    at the same moment still get the same lock."""
    import sys as _sys
    import threading as _threading
    return _sys.__dict__.setdefault("_rfo_drive_folder_state",
                                    {"lock": _threading.RLock(), "ids": {}})


def _drive_ensure_folder(name, parent_id):
    """Folder id for <parent>/<name>, created only when Drive has none.
    office8 (A1) — idempotent:
      1. session cache, then process cache (both keyed by parent id + name);
      2. under ONE process-wide lock: list Drive again, use the OLDEST match;
      3. only when the list is empty: create, then list once more and keep
         the oldest of (what Drive shows + the folder just created), so two
         racing creators settle on the same folder.
    Two separate server processes can still both create (no code here can
    lock across processes); the oldest-first rule then makes every later
    lookup use the first-created folder. Nothing is ever deleted or moved."""
    key = f"{parent_id}/{name}"
    now = time.time()
    try:
        _ss = st.session_state.setdefault("_drive_folder_ids", {})
        hit = _ss.get(key)
    except Exception:  # called from a worker thread: no session state there
        _ss, hit = None, None
    if hit and now - hit[1] < _DRIVE_FOLDER_TTL_S:
        return hit[0]
    state = _drive_folder_state()
    with state["lock"]:
        now = time.time()
        hit = state["ids"].get(key)
        if hit and now - hit[1] < _DRIVE_FOLDER_TTL_S:
            fid = hit[0]
        else:
            files = _drive_find_folders(name, parent_id)  # re-list inside the lock
            if files:
                fid = files[0]["id"]
            else:
                svc = _drive_service()
                meta = {"name": name, "mimeType": "application/vnd.google-apps.folder", "parents": [parent_id]}
                made = svc.files().create(body=meta, fields="id,createdTime").execute()
                fid = made["id"]
                try:
                    seen = _drive_find_folders(name, parent_id)
                    if seen:
                        if not any(f.get("id") == fid for f in seen):
                            seen.append({"id": fid, "createdTime": made.get("createdTime")})
                            seen.sort(key=lambda f: (str(f.get("createdTime") or "9999"), str(f.get("id") or "")))
                        fid = seen[0]["id"]
                except Exception:
                    pass  # the folder exists; the check is only a bonus
            state["ids"][key] = (fid, time.time())
    if _ss is not None:
        try:
            _ss[key] = (fid, time.time())
        except Exception:
            pass
    return fid


def _drive_folder_id(folder_name):
    """Folder id for ResearchFlow / <project> / <folder_name> (created if missing).
    Cache is keyed by (project, folder) so switching projects never returns
    another project's folder."""
    project = current_project()
    key = (project, folder_name)
    if key in _FOLDER_IDS:
        return _FOLDER_IDS[key]
    root = _drive_root_id()
    proj = _drive_ensure_folder(project, root)
    fid = _drive_ensure_folder(folder_name, proj)
    _FOLDER_IDS[key] = fid
    return fid


def drive_list_files(folder_name):
    """List non-trashed files directly inside a Drive folder."""
    svc = _drive_service()
    fid = _drive_folder_id(folder_name)
    items, token = [], None
    while True:
        res = svc.files().list(
            q=f"'{fid}' in parents and trashed = false",
            fields="files(id,name,mimeType,modifiedTime),nextPageToken",
            pageSize=100, pageToken=token,
        ).execute()
        items += res.get("files", [])
        token = res.get("nextPageToken")
        if not token:
            break
    return items


def _drive_find_file(folder_name, name):
    for f in drive_list_files(folder_name):
        if f["name"] == name and f.get("mimeType") != "application/vnd.google-apps.folder":
            return f
    return None


def drive_download(file_id, dest_path):
    from googleapiclient.http import MediaIoBaseDownload
    svc = _drive_service()
    req = svc.files().get_media(fileId=file_id)
    with open(dest_path, "wb") as fh:
        downloader = MediaIoBaseDownload(fh, req)
        done = False
        while not done:
            _, done = downloader.next_chunk()


def drive_upload(local_path, folder_name, name=None):
    """Upload a local file to a Drive folder (updates it if the name exists). Returns file id."""
    from googleapiclient.http import MediaFileUpload
    svc = _drive_service()
    name = name or Path(local_path).name
    media = MediaFileUpload(str(local_path), resumable=True)
    existing = _drive_find_file(folder_name, name)
    if existing:
        return svc.files().update(fileId=existing["id"], media_body=media, fields="id").execute()["id"]
    meta = {"name": name, "parents": [_drive_folder_id(folder_name)]}
    return svc.files().create(body=meta, media_body=media, fields="id").execute()["id"]


def drive_move_to_originals(name):
    """Move an audio file in Drive to audio/originals (kept safe, out of the Batch queue)."""
    if not drive_available():
        return
    try:
        svc = _drive_service()
        audio_id = _drive_folder_id("audio")
        orig_id = _drive_ensure_folder("originals", audio_id)
        f = _drive_find_file("audio", name)
        if f:
            svc.files().update(fileId=f["id"], addParents=orig_id, removeParents=audio_id, fields="id").execute()
    except Exception:
        pass


def _drive_name_belongs(dir_key, name):
    """Which local dir a file from a Drive folder belongs to."""
    if dir_key == "merged":
        return name.endswith("_full.txt")
    if dir_key == "transcripts":
        return name.endswith(".txt") and not name.endswith("_full.txt")
    if dir_key == "analysis":
        return name.endswith(".txt")
    if dir_key == "reports":
        return name.endswith((".pptx", ".docx"))
    return True


# --- v3.16 data safety: atomic save, versioned backup, retry queue, backup/restore ---
SYNC_QUEUE_PATH = BASE_DIR / "sync_queue.json"
VERSIONS_KEEP = 5
BACKUP_DIRS = ("audio", "transcripts", "merged", "analysis", "reports", "notes")


def _file_sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _atomic_write_bytes(path, data):
    """Write via a temp file in the same folder + os.replace, so a crash or a
    closed app mid-write can never leave a half-written file behind."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    with open(tmp, "wb") as fh:
        fh.write(data)
        fh.flush()
        os.fsync(fh.fileno())
    os.replace(tmp, path)
    return path


def _atomic_write_text(path, text):
    return _atomic_write_bytes(path, text.encode("utf-8"))


def _backup_version(path):
    """Before overwriting a text file, keep a timestamped copy in a `.versions`
    subfolder (newest 5 kept). Audio/binary files are NOT versioned (too big)
    — atomic write only. Returns the backup path or None."""
    path = Path(path)
    if not path.exists() or path.suffix.lower() not in (".txt", ".md"):
        return None
    vdir = path.parent / ".versions"
    vdir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    bak = vdir / f"{path.stem}.{stamp}.bak"
    n = 1
    while bak.exists():  # two saves in the same microsecond must not collide
        n += 1
        bak = vdir / f"{path.stem}.{stamp}-{n}.bak"
    try:
        shutil.copy2(path, bak)
    except Exception:
        return None
    olds = sorted(vdir.glob(f"{path.stem}.*.bak"), key=lambda f: f.name)
    for old in olds[:-VERSIONS_KEEP]:
        try:
            old.unlink()
        except Exception:
            pass
    return bak


def _load_sync_queue():
    try:
        items = json.loads(SYNC_QUEUE_PATH.read_text(encoding="utf-8"))
        return items if isinstance(items, list) else []
    except Exception:
        return []


def _save_sync_queue(items):
    try:
        _atomic_write_text(SYNC_QUEUE_PATH, json.dumps(items, ensure_ascii=False, indent=1))
    except Exception:
        pass


def queue_upload(dir_key, name, error=""):
    """Remember a failed Drive upload so it is retried automatically.
    De-duplicated by (project, dir_key, name). Returns True if newly queued."""
    items = _load_sync_queue()
    project = st.session_state.get("active_project", "Default")
    path = str(LOCAL_DIR[dir_key] / name)
    if any(i.get("project") == project and i.get("dir_key") == dir_key
           and i.get("name") == name for i in items):
        return False
    items.append({
        "project": project, "dir_key": dir_key, "name": name, "path": path,
        "queued_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "attempts": 0, "error": str(error)[:200],
    })
    _save_sync_queue(items)
    return True


def retry_sync_queue():
    """Re-upload every queued file for the current project.
    Returns (uploaded, still_pending). Entries whose local file is gone are dropped."""
    if not drive_available():
        return 0, len(_load_sync_queue())
    items = _load_sync_queue()
    project = st.session_state.get("active_project", "Default")
    remaining, done = [], 0
    for it in items:
        if it.get("project", "Default") != project:
            remaining.append(it)
            continue
        path = Path(it.get("path") or (LOCAL_DIR[it["dir_key"]] / it["name"]))
        try:
            if path.exists():
                drive_upload(path, DIR_TO_DRIVE[it["dir_key"]], it["name"])
                done += 1
            # local file gone: drop the entry silently
        except Exception as e:
            it["error"] = str(e)[:200]
            it["attempts"] = it.get("attempts", 0) + 1
            remaining.append(it)
    _save_sync_queue(remaining)
    return done, len(remaining)


def build_backup_zip():
    """Zip the current project's local folders + a manifest (version, project,
    time, file list with sha256). Skips .versions history and temp files.
    Returns (filename, bytes)."""
    import io
    import zipfile
    project = current_project()
    buf = io.BytesIO()
    manifest_files = []
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for dir_key in BACKUP_DIRS:
            d = LOCAL_DIR[dir_key]
            if not d.exists():
                continue
            for p in sorted(d.rglob("*")):
                if not p.is_file():
                    continue
                if ".versions" in p.parts or p.name.startswith("."):
                    continue
                arc = f"{dir_key}/{p.relative_to(d).as_posix()}"
                zf.write(p, arc)
                manifest_files.append({"path": arc, "sha256": _file_sha256(p),
                                       "size": p.stat().st_size})
    manifest = {
        "app": "ResearchFlow", "app_version": APP_VERSION, "project": project,
        "created_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "files": manifest_files,
    }
    with zipfile.ZipFile(buf, "a", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=1))
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"researchflow-backup-{project}-{stamp}.zip", buf.getvalue()


# --- v3.17 restore safety limits (zip-bomb + traversal protection) ---
RESTORE_MAX_COMPRESSED = 1024 * 1024 * 1024      # 1 GB uploaded ZIP
RESTORE_MAX_TOTAL = 4 * 1024 * 1024 * 1024        # 4 GB uncompressed total
RESTORE_MAX_FILE = 1024 * 1024 * 1024             # 1 GB single file
RESTORE_MAX_ENTRIES = 10000


def read_backup_manifest(data):
    """Read just the manifest from a backup ZIP. Returns (manifest, error)."""
    import io
    import zipfile
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except Exception as e:
        return None, T(f"Cannot open ZIP: {e}", f"ZIP ဖွင့်လို့ မရဘူး: {e}")
    try:
        return json.loads(zf.read("manifest.json").decode("utf-8")), None
    except Exception:
        return None, T("manifest.json not found — this may not be a ResearchFlow backup.", "manifest.json မတွေ့ဘူး — ResearchFlow backup မဟုတ်နိုင်ဘူး။")


def _restore_report(rep):
    if rep.get("restored"):
        st.success(T(f"Restored {len(rep['restored'])} file(s) ✓", f"Restored {len(rep['restored'])} ဖိုင် ✓"))
    if rep.get("skipped"):
        st.warning(T("Skipped: ", "ကျော်သွားတာ: ") + "; ".join(rep["skipped"][:5]))
    if rep.get("errors"):
        st.error("; ".join(rep["errors"]))


def restore_backup_zip(data, force=False):
    """Restore a validated ResearchFlow backup into the active project."""
    import io
    import zipfile
    report = {"restored": [], "skipped": [], "errors": []}
    if len(data) > RESTORE_MAX_COMPRESSED:
        report["errors"].append(T("Backup ZIP is too large (over 1 GB).", "Backup ZIP ကြီးလွန်းတယ် (1 GB ထက် ကြီးတယ်)။"))
        return report
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
        infos = zf.infolist()
    except Exception as e:
        report["errors"].append(T(f"Cannot open ZIP: {e}", f"ZIP ဖွင့်လို့ မရဘူး: {e}"))
        return report
    if len(infos) > RESTORE_MAX_ENTRIES:
        report["errors"].append(T("Too many files in the backup.", "Backup ထဲမှာ ဖိုင်များလွန်းတယ်။"))
        return report
    if sum(i.file_size for i in infos) > RESTORE_MAX_TOTAL:
        report["errors"].append(T("Backup would expand to over 4 GB — not accepted.", "Backup ဖြည်ရင် 4 GB ထက် ကြီးမယ် — လက်မခံဘူး။"))
        return report
    names = [i.filename for i in infos]
    if len(names) != len(set(names)):
        report["errors"].append(T("Duplicate file name in the ZIP.", "ZIP ထဲတွင် ဖိုင်အမည် ထပ်နေသည်။"))
        return report
    manifest_info = next((i for i in infos if i.filename == "manifest.json"), None)
    if not manifest_info or manifest_info.file_size > 5 * 1024 * 1024:
        report["errors"].append(T("manifest.json is missing or has an invalid size.", "manifest.json မတွေ့ဘူး သို့မဟုတ် အရွယ်အစား မမှန်ပါ။"))
        return report
    try:
        manifest = json.loads(zf.read(manifest_info).decode("utf-8"))
    except Exception:
        report["errors"].append(T("Cannot read manifest.json.", "manifest.json ကို ဖတ်မရပါ။"))
        return report
    if not isinstance(manifest, dict) or manifest.get("app") != "ResearchFlow":
        report["errors"].append(T("Not a ResearchFlow backup manifest.", "ResearchFlow backup manifest မဟုတ်ပါ။"))
        return report
    if not isinstance(manifest.get("project"), str) or not isinstance(manifest.get("files"), list):
        report["errors"].append(T("Backup manifest structure is invalid.", "Backup manifest structure မမှန်ပါ။"))
        return report
    backup_project = manifest["project"]
    if backup_project != current_project() and not force:
        report["project_mismatch"] = (backup_project, current_project())
        return report
    manifest_files = {}
    for entry in manifest["files"]:
        if not isinstance(entry, dict):
            report["errors"].append(T("Invalid manifest file entry.", "Manifest file entry မမှန်ပါ။"))
            return report
        path, digest, size = entry.get("path"), entry.get("sha256"), entry.get("size")
        if (not isinstance(path, str) or not isinstance(digest, str)
                or not re.fullmatch(r"[0-9a-fA-F]{64}", digest)
                or not isinstance(size, int) or size < 0 or size > RESTORE_MAX_FILE
                or path in manifest_files):
            report["errors"].append(T("Invalid file path/hash/size in the manifest.", "Manifest ထဲက file path/hash/size မမှန်ပါ။"))
            return report
        manifest_files[path] = entry
    zip_files = {n for n in names if n != "manifest.json" and not n.endswith("/")}
    if zip_files != set(manifest_files):
        report["errors"].append(T("ZIP file list does not match the manifest file list.", "ZIP ဖိုင်စာရင်းနှင့် manifest ဖိုင်စာရင်း မကိုက်ညီပါ။"))
        return report
    for info in infos:
        name = info.filename
        if name == "manifest.json" or name.endswith("/"):
            continue
        entry = manifest_files[name]
        # ZIP paths must be canonical POSIX relative paths; reject Windows and POSIX traversal.
        if "\\" in name or name.startswith("/") or re.match(r"^[A-Za-z]:", name):
            report["skipped"].append(f"{name} (unsafe path)")
            continue
        parts = name.split("/")
        if len(parts) < 2 or parts[0] not in BACKUP_DIRS or any(x in ("", ".", "..") for x in parts):
            report["skipped"].append(f"{name} (unsafe or unknown folder)")
            continue
        dir_key, rel = parts[0], "/".join(parts[1:])
        if info.file_size > RESTORE_MAX_FILE or info.file_size != entry["size"]:
            report["skipped"].append(T(f"{name} (file size mismatch)", f"{name} (file size မကိုက်)"))
            continue
        dest = LOCAL_DIR[dir_key] / rel
        try:
            if not dest.resolve().is_relative_to(LOCAL_DIR[dir_key].resolve()):
                report["skipped"].append(f"{name} (unsafe path)")
                continue
            raw = zf.read(info)
        except Exception:
            report["skipped"].append(T(f"{name} (cannot read)", f"{name} (ဖတ်မရပါ)"))
            continue
        if hashlib.sha256(raw).hexdigest().lower() != entry["sha256"].lower():
            report["skipped"].append(T(f"{name} (checksum mismatch)", f"{name} (checksum မကိုက်)"))
            continue
        dest.parent.mkdir(parents=True, exist_ok=True)
        _backup_version(dest)
        _atomic_write_bytes(dest, raw)
        report["restored"].append(name)
        if drive_available():
            try:
                drive_upload(dest, DIR_TO_DRIVE[dir_key], dest.name)
            except Exception as e:
                queue_upload(dir_key, dest.name, e)
    return report


def sync_from_drive():
    """Drive -> local sync that NEVER silently overwrites a newer local file.
    - Same content: skip.
    - Local newer: keep local, queue it for upload, save Drive's copy aside as
      <stem>_conflict_<timestamp><suffix> so nothing is lost.
    - Drive newer: back up the local file first, then replace it.
    - Audio: download only when missing or Drive is newer (big files)."""
    if not drive_available():
        return
    import datetime
    for dir_key, drive_folder in DIR_TO_DRIVE.items():
        local_dir = LOCAL_DIR[dir_key]
        try:
            items = drive_list_files(drive_folder)
        except Exception:
            continue
        for f in items:
            name = f["name"]
            if f.get("mimeType") == "application/vnd.google-apps.folder":
                continue
            if not _drive_name_belongs(dir_key, name):
                continue
            dest = local_dir / name
            try:
                drv_ts = 0
                dt = f.get("modifiedTime", "")
                if dt:
                    drv_ts = datetime.datetime.fromisoformat(dt.replace("Z", "+00:00")).timestamp()
                is_audio = name.endswith((".mp3", ".wav", ".m4a"))
                if dest.exists() and is_audio and drv_ts and drv_ts <= dest.stat().st_mtime:
                    continue  # local audio is newer — keep it, no download
                tmp = dest.with_name(f".{dest.name}.{os.getpid()}.dl")
                try:
                    drive_download(f["id"], tmp)
                except Exception:
                    try:
                        tmp.unlink()
                    except Exception:
                        pass
                    continue
                if dest.exists():
                    if _file_sha256(tmp) == _file_sha256(dest):
                        tmp.unlink()
                        continue
                    if is_audio:
                        os.replace(tmp, dest)  # Drive audio newer; no versioning (big)
                        continue
                    if dest.stat().st_mtime >= drv_ts:
                        # Local is newer: keep local, queue upload, keep Drive copy aside.
                        # If an identical conflict copy already exists, don't pile up another.
                        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
                        conflict = dest.with_name(f"{dest.stem}_conflict_{stamp}{dest.suffix}")
                        _existing = [c for c in dest.parent.glob(f"{dest.stem}_conflict_*{dest.suffix}")]
                        if any(_file_sha256(c) == _file_sha256(tmp) for c in _existing):
                            tmp.unlink()
                        else:
                            os.replace(tmp, conflict)
                        queue_upload(dir_key, name, "local newer than Drive — kept local")
                    else:
                        # Drive is newer: back up local first, then replace.
                        _backup_version(dest)
                        os.replace(tmp, dest)
                else:
                    os.replace(tmp, dest)
            except Exception:
                continue


# --- v3.33 (P12): orphan local-file reconciliation — LIST-ONLY ---
# The live trial proved local server copies survive Drive deletion AND
# redeploys (Default's fgd_test4 ghost files): sync_from_drive() never
# deletes local files, so a file trashed in Drive stays listed in the
# app. This layer only LISTS such files ("on this server only") and
# deletes one file at a time, only after the owner confirms that file.
# It never auto-deletes, never bulk-deletes, and never touches Drive.
# The Drive copy is the source of truth, but a local file absent from
# Drive may still be the only copy of something — deletion is his
# explicit choice per file (owner's standing rule).
_ORPHAN_SCAN_KEY = "orphan_scan"
_ORPHAN_ARMED_KEY = "orphan_armed"


def _orphan_scan_excluded(name):
    """Local files the orphan scan must ignore: hidden/temp files, and
    the conflict copies sync_from_drive() keeps aside (those are safety
    copies of a Drive file, not ghosts)."""
    if name.startswith("."):
        return True
    if "_conflict_" in name:
        return True
    if name.endswith((".dl", ".tmp")):
        return True
    return False


def _find_orphan_files(drive_list_fn=None, local_dirs=None):
    """Local files with no counterpart in Google Drive. Returns a list of
    dicts (project, dir_key, name, path, size, modified, type) — or None
    when Drive is not available (without Drive there is nothing to
    compare against, so every local file would falsely look orphaned).
    drive_list_fn / local_dirs are test hooks; the app calls it with
    defaults (real drive_list_files and LOCAL_DIR)."""
    if not drive_available():
        return None
    _list = drive_list_fn or drive_list_files
    _dirs = local_dirs or LOCAL_DIR
    _project = current_project()
    orphans = []
    for dir_key, drive_folder in DIR_TO_DRIVE.items():
        try:
            _drive_names = {f["name"] for f in _list(drive_folder)
                            if f.get("mimeType") != "application/vnd.google-apps.folder"}
        except Exception:
            continue
        _local = _dirs.get(dir_key)
        if _local is None:
            continue
        _local = Path(_local)
        if not _local.is_dir():
            continue
        for _p in sorted(_local.iterdir()):
            if not _p.is_file():
                continue
            _name = _p.name
            if _orphan_scan_excluded(_name):
                continue
            if not _drive_name_belongs(dir_key, _name):
                continue
            if _name in _drive_names:
                continue
            try:
                _st = _p.stat()
            except Exception:
                continue
            orphans.append({
                "project": _project, "dir_key": dir_key, "name": _name,
                "path": str(_p), "size": _st.st_size,
                "modified": datetime.datetime.fromtimestamp(_st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                "type": _p.suffix.lstrip(".").lower() or "file",
            })
    return orphans


def _delete_orphan_file(dir_key, name):
    """Delete ONE local orphan copy (local only — Drive is never touched).
    Resolves through _safe_storage_path so the path can never escape the
    project folder. Returns True when a file was removed."""
    try:
        _path = _safe_storage_path(dir_key, name)
    except Exception:
        return False
    try:
        if _path.exists():
            _path.unlink()
            return True
    except Exception:
        return False
    return False


# --- v3.99: per-file delete (REAL delete, one file at a time) ---
# The owner's workshop rule: when the work is done it is saved to Drive or
# downloaded first, then the working file can be removed from the app. This
# is NOT the v3.96 hide (hide tucks a project away, Drive untouched). A
# per-file delete removes the file from the project for real: local copy
# AND its Drive project copy, so sync never brings it back. One file at a
# time, only after the owner confirms that file — never bulk, never
# automatic. Copies the owner saved outside the project folder (a
# finished-work Drive folder, a download) are never touched.
# The Drive copy is TRASHED (recoverable in Drive trash), never
# permanently deleted — the Drive API trash call also works for files the
# service account does not own, which a permanent delete does not. The
# confirm warning says the file leaves the project; the trash safety net
# is documented here, not hidden.
_DELETE_FILE_TARGET_KEY = "del_file_target"


def _drive_trash_file(folder_name, name):
    """Move one file in a Drive project folder to Drive trash (recoverable).
    Returns True when the Drive copy is gone (or was never there). Raises on
    Drive errors so the caller can keep the local file and report failure."""
    svc = _drive_service()
    if svc is None:
        raise RuntimeError("Drive is not available")
    found = _drive_find_file(folder_name, name)
    if not found:
        return True
    svc.files().update(fileId=found["id"], body={"trashed": True}, fields="id").execute()
    return True


def _drop_sync_queue_entry(dir_key, name):
    """Remove pending upload retries for one file, so a deleted file is
    never re-uploaded by the retry queue. (retry_sync_queue also drops
    entries whose local file is gone; this is the explicit cleanup.)"""
    items = _load_sync_queue()
    project = st.session_state.get("active_project", "Default")
    kept = [i for i in items
            if not (i.get("project", "Default") == project
                    and i.get("dir_key") == dir_key and i.get("name") == name)]
    if len(kept) != len(items):
        _save_sync_queue(kept)


def _drop_batch_queue_items(name):
    """Remove batch queue items for one audio file, so deleting its audio
    never leaves the queue pointing at a file that is gone. The queue item
    is dropped; the transcript (a separate file) is untouched."""
    try:
        queue = load_batch_queue()
    except Exception:
        return
    items = queue.get("items", [])
    kept = [it for it in items if it.get("name") != name]
    if len(kept) != len(items):
        queue["items"] = kept
        try:
            save_batch_queue(queue)
        except Exception:
            pass


def _delete_project_file(dir_key, name):
    """Delete ONE project file for real: local copy AND its Drive project
    copy, so it stays deleted (sync never brings it back). Returns
    (ok, message). Fail-safe: if the Drive copy cannot be trashed, the
    local file is kept and the delete is reported as failed — nothing
    half-deleted. With no Drive configured (local-only mode) the local
    delete alone is complete."""
    try:
        path = _safe_storage_path(dir_key, name)
    except Exception as e:
        return False, T(f"Cannot delete {name}: {e}", f"{name} ကို ဖျက်လို့မရဘူး: {e}")
    if drive_available():
        try:
            _drive_trash_file(DIR_TO_DRIVE[dir_key], name)
        except Exception as e:
            return False, T(f"Could not remove the Drive copy of {name} — nothing was deleted: {e}",
                            f"{name} ရဲ့ Drive မိတ္တူကို ဖယ်လို့မရဘူး — ဘာမှ မဖျက်လိုက်ဘူး: {e}")
    try:
        if path.exists():
            path.unlink()
    except Exception as e:
        return False, T(f"Could not remove the local copy of {name}: {e}",
                        f"{name} ရဲ့ local မိတ္တူကို ဖယ်လို့မရဘူး: {e}")
    try:
        _drop_sync_queue_entry(dir_key, name)
    except Exception:
        pass
    return True, T(f"Deleted {name} from this project.", f"{name} ကို ဒီ project ကနေ ဖျက်ပြီးပြီ။")


def _render_delete_file_confirm(page_tag):
    """Confirm area for a pending per-file delete on this page. Renders
    nothing unless the pending target belongs to this page. The confirm
    states the owner's rule: save to Drive / download first — otherwise
    the file is gone everywhere. Delete happens only on the explicit
    confirm click; Cancel writes nothing."""
    _t = st.session_state.get(_DELETE_FILE_TARGET_KEY) or {}
    if not isinstance(_t, dict) or _t.get("page") != page_tag:
        return False
    _dk, _name = _t.get("dir_key"), _t.get("name")
    if not _dk or not _name:
        st.session_state.pop(_DELETE_FILE_TARGET_KEY, None)
        return False
    st.warning(T(f"Delete **{_name}** from this project? If you have not saved it to Drive or downloaded it first, this file will be gone everywhere.",
                 f"**{_name}** ကို ဒီ project ကနေ ဖျက်မလား — Drive မှာ သိမ်းပြီးပြီလား / download လုပ်ပြီးပြီလား — ဖျက်ရင် ဒီဖိုင် ဘယ်နေရာမှ မကျန်ဘူး။"))
    _dc1, _dc2 = st.columns(2)
    if _dc1.button(T("Yes, delete it", "သေချာ ဖျက်မယ်"), key=f"del_file_confirm_{page_tag}", type="primary"):
        _ok, _msg = _delete_project_file(_dk, _name)
        if _ok and _dk == "audio":
            try:
                _drop_batch_queue_items(_name)
            except Exception:
                pass
        st.session_state.pop(_DELETE_FILE_TARGET_KEY, None)
        _flash(_msg, kind="success" if _ok else "error")
        st.rerun()
        return True
    if _dc2.button(T("Cancel", "မဖျက်တော့ဘူး"), key=f"del_file_cancel_{page_tag}"):
        st.session_state.pop(_DELETE_FILE_TARGET_KEY, None)
        st.rerun()
        return True
    return False


def _safe_storage_path(dir_key, name):
    """Resolve a single safe filename inside an approved project storage folder."""
    if dir_key not in LOCAL_DIR:
        raise ValueError("Unknown storage folder")
    if not isinstance(name, str) or not name or name in {".", ".."}:
        raise ValueError("Invalid filename")
    if Path(name).name != name or "/" in name or "\\" in name or "\x00" in name:
        raise ValueError("Filename must not contain path components")
    if any(ord(ch) < 32 for ch in name):
        raise ValueError("Filename contains control characters")
    base = LOCAL_DIR[dir_key].resolve()
    path = (base / name).resolve()
    if not path.is_relative_to(base):
        raise ValueError("Storage path escapes project folder")
    return path


def store_write_text(dir_key, name, text):
    """Write a text file locally (atomic + versioned backup), then upload it to
    Drive when Drive mode is on. A failed upload goes into the retry queue.
    Unchanged content is skipped entirely (stops rerun duplicate uploads)."""
    path = _safe_storage_path(dir_key, name)
    data = text.encode("utf-8")
    if path.exists() and _file_sha256(path) == hashlib.sha256(data).hexdigest():
        return path  # same content: nothing to write or upload
    _backup_version(path)
    _atomic_write_bytes(path, data)
    if drive_available():
        try:
            with st.spinner(T("Saving to Google Drive...", "Google Drive မှာ သိမ်းနေပါတယ်...")):
                drive_upload(path, DIR_TO_DRIVE[dir_key], name)
        except Exception as e:
            queue_upload(dir_key, name, e)
            st.warning(f"Drive upload မအောင်မြင်ဘူး: {name} — {str(e)[:200]} (local မှာ သိမ်းပြီးပြီ။ Queue ထဲထည့်ထားတယ်၊ internet ပြန်ရရင် အလိုအလျောက် ပြန်တင်မယ်။)")
    return path


def store_write_bytes(dir_key, name, data):
    """Write a binary file locally (atomic), then upload it to Drive when Drive
    mode is on. A failed upload goes into the retry queue.
    Unchanged content is skipped entirely (stops rerun duplicate uploads)."""
    path = _safe_storage_path(dir_key, name)
    if path.exists() and _file_sha256(path) == hashlib.sha256(data).hexdigest():
        return path  # same content: nothing to write or upload
    _backup_version(path)
    _atomic_write_bytes(path, data)
    if drive_available():
        try:
            with st.spinner(T("Saving to Google Drive...", "Google Drive မှာ သိမ်းနေပါတယ်...")):
                drive_upload(path, DIR_TO_DRIVE[dir_key], name)
        except Exception as e:
            queue_upload(dir_key, name, e)
            st.warning(f"Drive upload မအောင်မြင်ဘူး: {name} — {str(e)[:200]} (local မှာ သိမ်းပြီးပြီ။ Queue ထဲထည့်ထားတယ်၊ internet ပြန်ရရင် အလိုအလျောက် ပြန်တင်မယ်။)")
    return path


def store_upload_existing(dir_key, name):
    """Upload a local file created by another tool (ffmpeg split, PPTX/DOCX export).
    A failed upload goes into the retry queue."""
    if not drive_available():
        return
    path = _safe_storage_path(dir_key, name)
    if path.exists():
        try:
            with st.spinner(T("Saving to Google Drive...", "Google Drive မှာ သိမ်းနေပါတယ်...")):
                drive_upload(path, DIR_TO_DRIVE[dir_key], name)
        except Exception as e:
            queue_upload(dir_key, name, e)
            st.warning(f"Drive upload မအောင်မြင်ဘူး: {name} — {str(e)[:200]} (local မှာ သိမ်းပြီးပြီ။ Queue ထဲထည့်ထားတယ်၊ internet ပြန်ရရင် အလိုအလျောက် ပြန်တင်မယ်။)")

def next_version_number(stem):
    _version_match = re.match(r"^(.*)_v\d+$", str(stem))
    if _version_match and (ANALYSIS_DIR / f"{_version_match.group(1)}_analysis.txt").exists():
        stem = _version_match.group(1)
    existing = sorted((f for f in ANALYSIS_DIR.glob("*_analysis.txt")
                       if re.fullmatch(re.escape(str(stem)) + r"_v\d+_analysis\.txt", f.name)),
                      key=lambda f: f.name)
    nums = []
    for f in existing:
        m = re.search(r"_v(\d+)_analysis\.txt$", f.name)
        if m:
            nums.append(int(m.group(1)))
    return (max(nums) + 1) if nums else 1


def next_analysis_output_name(source_name):
    """Keep the first analysis at its familiar name, then save reruns as
    sibling versions so a new AI result never replaces an earlier analysis."""
    _source_stem = source_name[:-4] if str(source_name).endswith(".txt") else str(source_name)
    _base_name = f"{_source_stem}_analysis.txt"
    _has_versions = any(re.fullmatch(re.escape(_source_stem) + r"_v\d+_analysis\.txt", f.name)
                        for f in ANALYSIS_DIR.glob("*_analysis.txt"))
    if not (ANALYSIS_DIR / _base_name).exists() and not _has_versions:
        return _base_name
    return f"{_source_stem}_v{next_version_number(_source_stem)}_analysis.txt"


# --- Google Docs (Report Editor) ---
def _doc_id_from_input(value):
    value = (value or "").strip()
    if not value:
        return None
    m = re.search(r"/d/([A-Za-z0-9_-]+)", value)
    return m.group(1) if m else value


def drive_create_doc(title, text):
    """Create a Google Doc in the Drive reports folder from analysis text.
    '## ' lines become headings. Returns (doc_id, url)."""
    svc = _drive_service()
    docs = _docs_service()
    meta = {
        "name": title,
        "mimeType": "application/vnd.google-apps.document",
        "parents": [_drive_folder_id("reports")],
    }
    doc_id = svc.files().create(body=meta, fields="id").execute()["id"]
    lines = text.splitlines() or [""]
    plain_parts = []
    headings = []
    idx = 1
    for line in lines:
        if line.startswith("## "):
            clean = line[3:].strip()
            start = idx
            plain_parts.append(clean)
            idx += len(clean)
            if clean:
                headings.append((start, idx))
        else:
            plain_parts.append(line)
            idx += len(line)
        plain_parts.append("\n")
        idx += 1
    plain = "".join(plain_parts) or " "
    requests = [{"insertText": {"location": {"index": 1}, "text": plain}}]
    for start, end in headings:
        requests.append({
            "updateParagraphStyle": {
                "range": {"startIndex": start, "endIndex": end},
                "paragraphStyle": {"namedStyleType": "HEADING_1"},
                "fields": "namedStyleType",
            }
        })
    docs.documents().batchUpdate(documentId=doc_id, body={"requests": requests}).execute()
    return doc_id, f"https://docs.google.com/document/d/{doc_id}/edit"


def docs_read_text(doc_id):
    """Read a Google Doc's text. Heading paragraphs come back as '## ' lines,
    so the analysis structure survives the round trip."""
    docs = _docs_service()
    doc = docs.documents().get(documentId=doc_id).execute()
    out = []
    for el in doc.get("body", {}).get("content", []):
        para = el.get("paragraph")
        if not para:
            continue
        style = para.get("paragraphStyle", {}).get("namedStyleType", "")
        text = "".join(e.get("textRun", {}).get("content", "") for e in para.get("elements", []))
        text = text.rstrip("\n")
        if not text.strip():
            continue
        if style in ("HEADING_1", "HEADING_2", "TITLE"):
            out.append("## " + text.strip())
        else:
            out.append(text)
    return "\n".join(out).strip() + "\n"


DRIVE_MODE = drive_available()
DRIVE_AUTH = drive_auth_mode()  # "oauth" | "service" | None


# --- Gemini setup (Phase 2) ---
MODELS = ["gemini-3.5-flash", "gemini-3.8-flash"]


def get_gemini_client():
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        try:
            api_key = st.secrets.get("GEMINI_API_KEY")
        except Exception:
            api_key = None
    if not api_key:
        return None
    return genai.Client(api_key=api_key)


GEMINI_TIMEOUT_S = 180  # office11: longest wait for ONE model's answer in ask_gemini (not used by transcription)


def _record_usage(model, kind, requests=1, audio_seconds=0.0, audio_path=None):
    """office23: Usage hook (item 24) — log one answered AI call to
    notes/usage_log.json so the Usage page can show used/left today.
    Only successful generate_content answers are logged (failed/429
    attempts are not — "used" is a lower bound of answered requests).
    office27: the log is saved through store_write_text (local atomic
    write + Drive upload + retry queue), the same path as every other
    notes file, so it survives restart/redeploy; the load reads the
    local notes copy that sync_from_drive() restores from Drive. The
    real model name is recorded (gemini-3.8-flash / gemini-3.6-flash
    are separate 20/day allowances — no longer folded into the old
    combined "gemini-3-flash"). Never raises: any fault here must not
    break the AI call itself."""
    try:
        if rfu is None:
            return
        if audio_path is not None and not audio_seconds:
            try:
                audio_seconds = audio_duration(audio_path) or 0.0
            except Exception:
                audio_seconds = 0.0
        _log = NOTES_DIR / "usage_log.json"
        _recs = rfu.load_usage(str(_log))
        _recs = rfu.record_call(_recs, model=model, kind=kind,
                                project=current_project(),
                                requests=requests,
                                audio_seconds=audio_seconds)
        store_write_text("notes", "usage_log.json", rfu.dumps_usage(_recs))
    except Exception:
        pass


def _gemini_timeout_config():
    """office11: the per-request setting that ends one ask_gemini call after
    GEMINI_TIMEOUT_S seconds. Built from the SDK's own types, with no network
    call. None when the installed google-genai cannot build it — the call
    then runs without a limit, exactly as before office11."""
    try:
        from google.genai import types as _gt
        return _gt.GenerateContentConfig(
            http_options=_gt.HttpOptions(timeout=GEMINI_TIMEOUT_S * 1000))  # the SDK counts milliseconds
    except Exception:
        return None


def ask_gemini(prompt):
    """Try each model in order; return (text, model_used), or (None, message).
    office11: each model gets at most GEMINI_TIMEOUT_S seconds, and the
    message lists EVERY model's error (type, first 200 characters, seconds
    waited) instead of only the last one."""
    client = get_gemini_client()
    if client is None:
        return None, "GEMINI_API_KEY not set"
    _cfg = _gemini_timeout_config()
    _errors = []
    for model in MODELS:
        _t0 = time.time()
        try:
            if _cfg is None:
                response = client.models.generate_content(model=model, contents=prompt)
            else:
                try:
                    response = client.models.generate_content(model=model, contents=prompt, config=_cfg)
                except (TypeError, ValueError) as _opt_err:
                    # Only an SDK that refuses the timeout setting itself lands here: that is a
                    # TypeError / ValueError (pydantic's validation error is a ValueError) raised at
                    # once, before anything is sent. API errors (quota, key, server) and timeouts are
                    # other error types and are never tried again; a broken-JSON answer or anything
                    # that took longer than 2 s is not treated as a refused setting either.
                    if isinstance(_opt_err, json.JSONDecodeError) or time.time() - _t0 > 2:
                        raise
                    _cfg = None  # this SDK does not take the setting: call without it, once, from here on
                    response = client.models.generate_content(model=model, contents=prompt)
            _record_usage(model, "generate")  # office23: Usage hook
            return response.text, model
        except Exception as e:
            _errors.append(f"{model}: {type(e).__name__}: {str(e)[:200]} (after {int(time.time() - _t0)} s)")
    return None, "All models failed — " + " | ".join(_errors)


# --- Brief AI fill (v3.95) ---
# Paste a client brief / proposal / email; Gemini maps it onto the Brief
# fields. Evidence rule: only what is written in the pasted text may be
# used — the model must never invent a value; anything not stated comes
# back empty.
_BRIEF_AI_FILL_FIELDS = {
    "client_name": "Client name",
    "client_contact": "Contact person",
    "client_email": "Contact email",
    "project_code": "Project code",
    "industry": "Industry",
    "background": "Background",
    "objectives": "Objectives (each on its own line)",
    "research_questions": "Research questions (each on its own line)",
    "target_audience": "Target audience / respondents",
    "geographic_coverage": "Geographic coverage",
    "methodology": "Proposed methodology",
    "sample_size": "Expected sample size",
    "client_need": "Need & expected outcome",
    "scope": "In scope / out of scope",
    "timeline_start": "Start date (YYYY-MM-DD)",
    "timeline_end": "End date (YYYY-MM-DD)",
    "deliverables": "Deliverables — only these values allowed: PPTX Report, DOCX Report, Presentation",
    "requirements": "Client requirements",
    "notes": "Notes",
    "discussion_guide": "Reference notes for the Discussion Guide",
}

_BRIEF_FIELD_LABELS = {
    "client_name": ("Client name", "Client နာမည်"),
    "client_contact": ("Contact person", "ဆက်သွယ်ရမည့်သူ"),
    "client_email": ("Contact email", "ဆက်သွယ်ရန် email"),
    "project_code": ("Project code", "Project code"),
    "industry": ("Industry", "Industry"),
    "background": ("Background", "နောက်ခံ"),
    "objectives": ("Objectives", "ရည်ရွယ်ချက်"),
    "research_questions": ("Research questions", "Research question များ"),
    "target_audience": ("Target audience", "ပစ်မှတ်အုပ်စု"),
    "geographic_coverage": ("Geographic coverage", "ဒေသ"),
    "methodology": ("Methodology", "Methodology"),
    "sample_size": ("Sample size", "Sample size"),
    "client_need": ("Need & outcome", "လိုအပ်ချက် & ရလဒ်"),
    "scope": ("Scope", "Scope"),
    "timeline_start": ("Start date", "စမည့်ရက်"),
    "timeline_end": ("End date", "ပြီးမည့်ရက်"),
    "deliverables": ("Deliverables", "ထုတ်ပေးမည့်အရာများ"),
    "requirements": ("Client requirements", "Client လိုအပ်ချက်များ"),
    "notes": ("Notes", "မှတ်စု"),
    "discussion_guide": ("Reference notes", "ကိုးကားမှတ်စု"),
}

_BRIEF_WIDGET_KEYS = {
    "client_name": "brief_client_name",
    "client_contact": "brief_client_contact",
    "client_email": "brief_client_email",
    "industry": "brief_industry",
    "project_code": "brief_project_code",
    "background": "brief_background",
    "objectives": "brief_objectives",
    "research_questions": "brief_research_questions",
    "target_audience": "brief_target_audience",
    "geographic_coverage": "brief_geographic_coverage",
    "scope": "brief_scope",
    "methodology": "brief_methodology",
    "sample_size": "brief_sample_size",
    "client_need": "brief_client_need",
    "timeline_start": "brief_start",
    "timeline_end": "brief_end",
    "deliverables": "brief_deliverables",
    "requirements": "brief_requirements",
    "notes": "brief_notes",
    "discussion_guide": "brief_dg",
}


def brief_ai_fill(pasted_text):
    """Map pasted brief text onto Brief fields with Gemini.

    Returns (filled, empty_keys, error): `filled` maps brief keys to the
    values found in the text (deliverables as a list, restricted to
    BRIEF_DELIVERABLES); `empty_keys` are the fields with nothing stated
    in the text; `error` is a plain-language message or None. The prompt
    forbids inventing values — anything not in the text stays empty.
    """
    _field_lines = "\n".join(
        f'- "{k}": {v}' for k, v in _BRIEF_AI_FILL_FIELDS.items()
    )
    prompt = (
        "Extract a market-research client brief into JSON. "
        "Use ONLY information written in the pasted text below. "
        "Never invent, guess or infer a value. If a field is not stated, "
        "return an empty string for it (an empty list for deliverables). "
        "Reply with JSON ONLY — no other text — using exactly these keys:\n"
        + _field_lines
        + "\n\nPasted brief text:\n"
        + pasted_text.strip()
    )
    text, _model = ask_gemini(prompt)
    if text is None:
        return {}, [], T("AI could not fill the form: ", "AI က form မဖြည့်နိုင်ဘူး: ") + str(_model)
    try:
        _start, _end = text.index("{"), text.rindex("}") + 1
        data = json.loads(text[_start:_end])
    except Exception:
        return {}, [], T("AI reply was not clear JSON — try again.",
                        "AI ရဲ့ အဖြေ JSON မဟုတ်ဘူး — ထပ်လုပ်ကြည့်ပါ။")
    if not isinstance(data, dict):
        return {}, [], T("AI reply was not clear JSON — try again.",
                        "AI ရဲ့ အဖြေ JSON မဟုတ်ဘူး — ထပ်လုပ်ကြည့်ပါ။")
    filled, empty = {}, []
    for key in _BRIEF_AI_FILL_FIELDS:
        val = data.get(key, "")
        if key == "deliverables":
            vals = [str(v).strip() for v in val] if isinstance(val, (list, tuple)) else []
            vals = [v for v in vals if v in BRIEF_DELIVERABLES]
            if vals:
                filled[key] = vals
            else:
                empty.append(key)
            continue
        val = str(val or "").strip()
        if val:
            filled[key] = val
        else:
            empty.append(key)
    return filled, empty, None


def check_gemini_models():
    """List the models this API key can use. Listing is not a generation
    request, so it does not use the daily request quota.
    Returns (sorted model names, error)."""
    client = get_gemini_client()
    if client is None:
        return None, "GEMINI_API_KEY not set"
    try:
        names = []
        for m in client.models.list():
            actions = getattr(m, "supported_actions", None) or []
            if actions and "generateContent" not in actions:
                continue
            n = str(getattr(m, "name", ""))
            names.append(n[len("models/"):] if n.startswith("models/") else n)
        return sorted(set(names)), None
    except Exception as e:
        return None, str(e)[:300]


def run_system_check():
    """Setup checks only (no Gemini generation). Returns a list of
    (ok, label, detail) where ok is True / False / None (= warning)."""
    import importlib.util
    rows = []
    key_ok = get_gemini_client() is not None
    rows.append((key_ok, "Gemini API key", "set" if key_ok else "GEMINI_API_KEY not found (env or secrets)"))
    names, err = check_gemini_models()
    if err:
        rows.append((False, "Gemini model list", err))
    else:
        for m in MODELS:
            rows.append((m in names, f"Model {m}",
                         "available" if m in names else "NOT in this key's model list — change MODELS in the app"))
        flash = [n for n in names if "flash" in n][:15]
        rows.append((None, "Flash models this key can use", ", ".join(flash) if flash else "none found"))
    ff = shutil.which("ffmpeg")
    rows.append((bool(ff), "ffmpeg", "found" if ff else "missing — mp3/m4a splitting will not work (WAV still works)"))
    fp = shutil.which("ffprobe")
    rows.append((bool(fp), "ffprobe", "found" if fp else "missing — audio duration cannot be read"))
    ox = importlib.util.find_spec("openpyxl") is not None
    rows.append((ox, "openpyxl", "installed" if ox else "missing — Quantitative Analysis cannot read XLSX"))
    rows.append((True if DRIVE_MODE else None, "Storage",
                 f"Google Drive ({DRIVE_AUTH})" if DRIVE_MODE else "Local folders only"))
    rows.append((_auth_configured(), "Login ([auth] secrets)", "configured" if _auth_configured() else "not configured"))
    return rows


def is_rate_limit_error(e):
    error_text = str(e).lower()
    status = getattr(getattr(e, "response", None), "status_code", None)
    if status is None:
        status = getattr(e, "code", None)
    if status is None:
        status = getattr(e, "status_code", None)
    return (
        status == 429
        or "429" in error_text
        or "resource_exhausted" in error_text
        or "too many requests" in error_text
    )


def transcribe_audio(audio_path, mode="idi"):
    """Upload audio to Gemini and transcribe with generate_content
    (same call as the working analysis). Returns (text, model_used).
    mode 'idi' (default) uses the 2-speaker template; mode 'fgd' uses the
    FGD variant (Speakers 1-8 + [MM:SS] timestamps, moderator name
    call-outs kept verbatim)."""
    client = get_gemini_client()
    if client is None:
        return None, "GEMINI_API_KEY not set"
    try:
        audio_file = client.files.upload(file=str(audio_path))
    except Exception as e:
        return None, f"Upload failed: {e}"
    prompt = PROMPT_LIBRARY["transcription"]["template"]
    if mode == "fgd":
        prompt = PROMPT_LIBRARY["transcription"]["variants"]["FGD (up to 8 speakers + timestamps)"]
    last_error = None
    for model in MODELS:
        try:
            result = client.models.generate_content(
                model=model,
                contents=[prompt, audio_file],
            )
            _record_usage(model, "transcribe", audio_path=audio_path)  # office23: Usage hook
            return result.text, model
        except Exception as e:
            last_error = e
            if is_rate_limit_error(e):
                return None, "429 — quota ပြည့်နေတယ်, နောက်မှ ပြန်လုပ်"
    return None, f"All models failed: {last_error}"


def audio_duration(path):
    """Duration in seconds via ffprobe, or None if unavailable."""
    ffprobe = shutil.which("ffprobe")
    if not ffprobe:
        return None
    try:
        r = subprocess.run(
            [ffprobe, "-v", "error", "-show_entries", "format=duration",
             "-of", "csv=p=0", str(path)],
            capture_output=True, text=True, timeout=60,
        )
        return float(r.stdout.strip())
    except Exception:
        return None


def split_audio(src_path, chunk_min):
    """Split a long audio file into chunk_min-minute pieces named base(N).ext.
    Returns (chunk_paths, error). Uses ffmpeg; WAV fallback via the wave module."""
    import contextlib
    import wave
    base = src_path.stem
    ext = src_path.suffix.lower().lstrip(".")
    chunk_sec = chunk_min * 60
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg:
        out_pattern = str(AUDIO_DIR / f"{base}(%d).{ext}")
        r = subprocess.run(
            [ffmpeg, "-y", "-i", str(src_path), "-f", "segment",
             "-segment_time", str(chunk_sec), "-c", "copy",
             "-segment_start_number", "1", out_pattern],
            capture_output=True, text=True, timeout=600,
        )
        if r.returncode != 0:
            return None, r.stderr[-500:] or "ffmpeg failed"
        chunks = sorted(
            AUDIO_DIR.glob(f"{base}(*).{ext}"),
            key=lambda f: chunk_order(f.name),
        )
        return chunks, None
    if ext == "wav":
        with contextlib.closing(wave.open(str(src_path), "rb")) as w:
            params = w.getparams()
            framerate = w.getframerate()
            n_frames = w.getnframes()
            chunk_frames = chunk_sec * framerate
            chunks = []
            idx = 1
            while (idx - 1) * chunk_frames < n_frames:
                w.setpos((idx - 1) * chunk_frames)
                frames = w.readframes(min(chunk_frames, n_frames - (idx - 1) * chunk_frames))
                out = AUDIO_DIR / f"{base}({idx}).wav"
                with contextlib.closing(wave.open(str(out), "wb")) as o:
                    o.setparams(params)
                    o.writeframes(frames)
                chunks.append(out)
                idx += 1
        return chunks, None
    return None, "ffmpeg မရှိသေးဘူး — mp3/m4a ခွဲဖို့ ffmpeg လိုတယ်"


# --- Parallel chunk transcription (v4.06) ---
# A 2-hour FGD sent to Gemini as one whole-file call takes 12–36 min.
# Splitting it into 10-min chunks and transcribing the chunks in parallel
# cuts the wall clock to roughly one chunk's latency plus the stagger
# (~4–6 min for a 2 h file). Free tier is the binding constraint: 12
# chunks started in the same minute ≈ 230k audio tokens vs a ~250k TPM
# cap (Dec 2025 snapshot; Google no longer publishes per-model limits),
# so chunk starts are staggered and concurrency is capped — 4 in flight
# at most, ~77k tokens in the busiest minute (~31% of the cap), leaving
# headroom for prompt text, retries, and other calls in the same minute.
# Paid Gemini 3.5 Transcribe is NOT used (owner is free-only, no spend).
# Speaker labels are per-chunk: Gemini may label the same voice
# differently in different chunks, so cross-chunk speaker mapping still
# needs the owner's human check against the intro / moderator name
# call-outs — the merge never renumbers speakers silently.
_PARALLEL_CHUNK_MIN = 10            # minutes per chunk (12 chunks for a 2 h FGD)
_PARALLEL_MAX_WORKERS = 4           # concurrent Gemini calls
_PARALLEL_STAGGER_S = 15            # seconds between chunk starts
_PARALLEL_MIN_DURATION_S = 15 * 60  # only parallelise files longer than this
_PARALLEL_QUOTA_RETRY_SLEEP_S = 60  # one quick retry per chunk on 429 (v3.97 rule)


def _parallel_state_name(stem):
    safe = re.sub(r"[^\w\-]+", "_", stem)
    return f"parallel_{safe}.json"


def _parallel_state_path(stem):
    return _safe_storage_path("notes", _parallel_state_name(stem))


def _load_parallel_state(stem, expect_n, expect_size):
    """Finished chunk transcripts for this file: {chunk_no: text}.
    Lives in notes/ (Drive, like batch_queue.json), so a closed tab or a
    redeploy loses nothing already done — Resume skips finished chunks.
    A state file from a different chunk count or file size is ignored."""
    try:
        data = json.loads(_parallel_state_path(stem).read_text(encoding="utf-8"))
        if (isinstance(data, dict) and data.get("n") == expect_n
                and data.get("size") == expect_size
                and isinstance(data.get("texts"), dict)):
            return {int(k): v for k, v in data["texts"].items()
                    if isinstance(v, str) and v.strip()}
    except Exception:
        pass
    return {}


def _save_parallel_state(stem, total_n, size, texts):
    try:
        store_write_text("notes", _parallel_state_name(stem),
                         json.dumps({"n": total_n, "size": size,
                                     "texts": {str(k): v for k, v in sorted(texts.items())}},
                                    ensure_ascii=False, indent=1))
    except Exception:
        pass


def _clear_parallel_state(stem):
    try:
        _parallel_state_path(stem).unlink(missing_ok=True)
    except Exception:
        pass
    if drive_available():
        try:
            _drive_trash_file(DIR_TO_DRIVE["notes"], _parallel_state_name(stem))
        except Exception:
            pass


_TS_RE = re.compile(r"\[(\d{1,3}):(\d{2})\]")


def _offset_timestamps(text, offset_s):
    """Shift every [MM:SS] timestamp by offset_s seconds (this chunk's
    start in the original audio). Minutes may grow past 59 in the merged
    file (e.g. [113:25]) — the [MM:SS] shape is kept, with a larger
    minute count. Chunk 1 (offset 0) is unchanged."""
    if not offset_s:
        return text

    def _shift(m):
        total = int(m.group(1)) * 60 + int(m.group(2)) + int(offset_s)
        return f"[{total // 60:02d}:{total % 60:02d}]"

    return _TS_RE.sub(_shift, text)


def _merge_chunk_texts(chunk_texts, chunk_min=_PARALLEL_CHUNK_MIN, offsets_s=None):
    """chunk_texts: {chunk_no (1-based): text}. Concatenate in chunk
    order, shifting each chunk's [MM:SS] timestamps by its start offset
    in the original audio. `offsets_s` (optional) maps chunk_no to its
    measured start in seconds — used when available, because ffmpeg cuts
    mp3 chunks at frame boundaries, so a chunk can be a few ms off the
    nominal grid (and a 12-min mp3 can yield a 13th sliver chunk). Without
    it, offsets fall back to the nominal (n-1) * chunk_min grid."""
    parts = []
    for n in sorted(chunk_texts):
        if offsets_s is not None and n in offsets_s:
            offset = offsets_s[n]
        else:
            offset = (n - 1) * chunk_min * 60
        parts.append(_offset_timestamps(chunk_texts[n].strip(), offset))
    return "\n\n".join(p for p in parts if p)


def _chunk_no_from_name(name):
    """Chunk number from a split file name like base(3).mp3 / base(3).txt."""
    m = re.search(r"\((\d+)\)\.[^.]+$", name)
    return int(m.group(1)) if m else 0


def _transcribe_one_chunk(chunk_path, mode):
    """One chunk, with the v3.97 rule: one quick retry after 60 s on 429.
    Returns (text, model, is_quota_error)."""
    text, model = transcribe_audio(chunk_path, mode=mode)
    if not text and "429" in str(model):
        time.sleep(_PARALLEL_QUOTA_RETRY_SLEEP_S)
        text, model = transcribe_audio(chunk_path, mode=mode)
    return text, model, (not text and "429" in str(model))


def transcribe_audio_fast(audio_path, mode="idi", status_fn=None):
    """Transcribe, using parallel chunks for long audio. Returns
    (text, model, retried_429): `retried_429` is True when a 429 retry
    already happened inside, so the caller must not retry again.
    Short files, unknown duration, or a split failure fall back to the
    existing whole-file transcribe_audio — the file is never failed
    for that. `status_fn` (optional) gets one short progress line at a
    time, e.g. 'chunk 3/12 done'."""
    import concurrent.futures
    audio_path = Path(audio_path)
    dur = audio_duration(audio_path)
    if dur is None or dur <= _PARALLEL_MIN_DURATION_S:
        text, model = transcribe_audio(audio_path, mode=mode)
        return text, model, False
    chunks, err = split_audio(audio_path, _PARALLEL_CHUNK_MIN)
    if not chunks:
        if status_fn is not None:
            status_fn(T(f"Split failed ({err}) — transcribing whole file instead.",
                        f"ခွဲမရဘူး ({err}) — တစ်ဖိုင်လုံး တစ်ခါတည်း transcribe လုပ်မယ်။"))
        text, model = transcribe_audio(audio_path, mode=mode)
        return text, model, False
    # split_audio's sort key only understands .txt names (chunk_order) —
    # re-sort audio chunks by their (N) number so chunk 10 never lands
    # before chunk 2.
    by_no = {}
    for cp in chunks:
        by_no.setdefault(_chunk_no_from_name(cp.name), cp)
    ordered = [by_no[n] for n in sorted(by_no)]
    total = len(ordered)
    # Measured chunk starts (ffprobe) beat the nominal grid: ffmpeg cuts
    # mp3 at frame boundaries, so a chunk can be a few ms off — and a
    # 12-min mp3 can yield a 13th sliver chunk whose nominal offset would
    # be a whole chunk too far. Fall back to the nominal grid when any
    # duration cannot be read.
    _durs = [audio_duration(cp) for cp in ordered]
    if all(d is not None and d > 0 for d in _durs):
        _offsets = {}
        _run = 0.0
        for _i, _d in enumerate(_durs, start=1):
            _offsets[_i] = int(round(_run))
            _run += _d
    else:
        _offsets = None
    stem = audio_path.stem
    try:
        size = audio_path.stat().st_size
    except Exception:
        size = -1
    results = _load_parallel_state(stem, total, size)
    model_used = ""
    quota_hit = False
    first_error = ""
    retried_429 = False
    pending = [(i + 1, cp) for i, cp in enumerate(ordered) if (i + 1) not in results]
    with concurrent.futures.ThreadPoolExecutor(max_workers=_PARALLEL_MAX_WORKERS) as pool:
        futures = {}
        for idx, (n, cp) in enumerate(pending):
            if idx:
                time.sleep(_PARALLEL_STAGGER_S)
            futures[pool.submit(_transcribe_one_chunk, cp, mode)] = n
        for fut in concurrent.futures.as_completed(futures):
            n = futures[fut]
            try:
                text, model, is_quota = fut.result()
            except Exception as e:
                text, model, is_quota = None, str(e), False
            if text:
                results[n] = text
                model_used = model or model_used
                _save_parallel_state(stem, total, size, results)
                if status_fn is not None:
                    status_fn(T(f"Transcribing {audio_path.name}… chunk {len(results)}/{total} done",
                                f"{audio_path.name} ကို transcribe လုပ်နေတယ်… chunk {len(results)}/{total} ပြီးပြီ"))
            elif is_quota:
                quota_hit = True
                retried_429 = True
                if not first_error:
                    first_error = str(model)
            else:
                if not first_error:
                    first_error = str(model)
    if quota_hit:
        # Finished chunks are already saved in notes/; Resume skips them.
        return None, "429 — quota ပြည့်နေတယ်, နောက်မှ ပြန်လုပ်", True
    if len(results) < total:
        return None, first_error or "Some chunks failed", retried_429
    merged = _merge_chunk_texts(results, offsets_s=_offsets)
    if not merged.strip():
        return None, "Empty merged transcript", retried_429
    _clear_parallel_state(stem)
    return merged, model_used or "gemini-3.5-flash", retried_429


# --- ResearchFlow AI Prompt Library (v3.11) ---
# One source of truth for every prompt Gemini is given. Pages call the
# library, never inline prompt text. The 7 engines:
#   1 Transcription, 2 Research Planning, 3 Qualitative Analysis,
#   4 Quantitative Analysis, 5 Cross-Interview Intelligence,
#   6 Report Generation, 7 Executive Summary.
# Fix 1 (evidence): every finding needs n= count + a verbatim quote with
# speaker + source file; no evidence -> "No evidence in transcripts".
# Fix 2 (plan structure): plan_based_prompt() uses the plan's sections exactly.
# Fix 3 (report format): all analysis output uses "## " headings + "- " bullets
# so parse_sections() can turn it into PPTX/DOCX automatically.

EVIDENCE_RULES = (
    "Evidence rules (apply to every finding):\n"
    "- Write BUSINESS-LEVEL analysis on findings, not rewritten talk. "
    "Quotes are proof only — never the headline, never bulk content.\n"
    "- Every finding is one bullet in exactly this shape:\n"
    "  - <Finding: headline conclusion, one sentence> (n=X of Y)\n"
    "    Evidence summary: <pattern in one line — who/how many, "
    "where it differs>\n"
    "    Interpretation: <why this happens / what it means>\n"
    "    Business implication: <so what for the client business>\n"
    "    Recommendation: <one concrete action>\n"
    '    > "<ONE short verbatim quote, max 25 words>" — Speaker N, '
    "<source file>\n"
    "- State how many respondents said it: n=X of Y (single interview: n=1 of 1).\n"
    "- At most ONE short verbatim quote per finding, as proof only. "
    "Do not list quotes, do not retell conversations.\n"
    "- A finding with no evidence in the transcripts must NOT be written. "
    "If a planned section has no evidence, write exactly this under it:\n"
    "  No evidence in transcripts\n"
    "- Mark anything you could not hear or read clearly as [unclear]. "
    "Never guess a name, number, or brand.\n"
)

OUTPUT_FORMAT = (
    "Output format (so the report export can read it automatically):\n"
    "- Section headings exactly as: ## <Section name> — on their own line, no other heading levels.\n"
    "- Findings as \"- \" bullets (one finding per bullet) with the "
    "indented Evidence summary / Interpretation / Business "
    "implication / Recommendation lines under each.\n"
    "- Counts exactly as n=X/Y. One short quote per finding exactly "
    "as: > \"...\" — Speaker N, <source file>\n"
    "- No tables, no bold headings, no extra sections.\n"
)

CROSS_INTERVIEW_RULES = (
    "Cross-respondent rules (more than one interview together):\n"
    "- For each theme, state how many respondents mentioned it: n=X of Y.\n"
    "- Each theme follows the finding shape above (Evidence summary / "
    "Interpretation / Business implication / Recommendation) with at "
    "most ONE short verbatim quote as proof.\n"
    "- Note divergent or contradictory views where they exist — do not hide disagreement.\n"
    "- A pattern needs at least 2 respondents; one respondent's view is a single view, not a pattern.\n"
    "- If interviews disagree on a fact (price, brand, place), say so and name the sources.\n"
)

TRANSCRIPTION_TEMPLATE = (
    "Transcribe this audio in Burmese. Separate speakers clearly: "
    "Speaker 1 = Respondent, Speaker 2 = Moderator. "
    "Do not summarize. Preserve the original spoken meaning. "
    "Medicine, brand, and disease names in English. "
    "Mark unclear parts as [unclear]."
)

# v4.00: FGD variant — up to 8 speakers + timestamps. The IDI template
# above is unchanged (2 speakers). The moderator calls each speaker by an
# abbreviated name when they speak: those call-outs are the speaker tags,
# so the prompt keeps them verbatim.
TRANSCRIPTION_FGD_TEMPLATE = (
    "Transcribe this audio in Burmese. This is a focus group discussion "
    "with up to 8 speakers. Separate speakers clearly: give each distinct "
    "voice its own label, Speaker 1 to Speaker 8, and keep the same label "
    "for the same voice throughout. Put a timestamp in [MM:SS] format at "
    "the start of every speaker turn. "
    "The moderator calls each speaker by an abbreviated name when they "
    "speak — keep those name call-outs EXACTLY as spoken, word for word. "
    "Never drop, clean up, or normalise them: they are the speaker tags. "
    "Do not summarize. Preserve the original spoken meaning. "
    "Medicine, brand, and disease names in English. "
    "Mark unclear parts as [unclear]."
)

PLANNING_TEMPLATE = (
    "You are a senior market research analyst. Propose an analysis plan for this project. "
    "Read the client brief, discussion guide, questionnaire, and interview transcripts together. "
    "Do NOT write findings yet — only the plan.\n"
    "Rules: Base everything ONLY on the brief, guide, questionnaire, and transcripts. Do not invent objectives or questions. "
    "Use the questionnaire to know what was asked and how the data was collected, and match analysis sections to both the guide topics and the survey questions. "
    "Write in English.\n\n"
    "Structure your answer exactly like this:\n"
    "## Project Type\n"
    "(e.g. IDI consumer, FGD persona, survey, marketing)\n"
    "## Objective\n"
    "(restate what the client wants to know, from the brief)\n"
    "## Recommended Framework\n"
    "(framework name + WHY it fits this brief and guide)\n"
    "## Questionnaire\n"
    "(what survey questions were asked, which tool collected the data, and how the survey data links to the analysis)\n"
    "## Analysis Sections\n"
    "(each section: title + what question it answers)\n"
    "## Report Outline\n"
    "(what goes in the PPTX/DOCX report, in order)\n"
    "## Gaps & Notes\n"
    "(guide or questionnaire topics with no or little evidence in the transcripts; anything missing)\n\n"
)

PLAN_APPLY_TEMPLATE = (
    "You are a senior market research analyst. Follow this approved analysis plan exactly. "
    "Use ONLY information from the transcripts. Do not invent findings, numbers, or quotes. "
    "Write in English. Medicine, brand, and disease names in English. Findings in short paragraphs.\n\n"
    "Structure control (follow strictly):\n"
    "- Use the plan's \"## Analysis Sections\" headings EXACTLY, in the plan's order, word for word. "
    "Do not add, rename, merge, or drop a section.\n"
    "- The plan's \"## Report Outline\" is a report plan, not an analysis section — do not write findings under it.\n"
    "- If a section has no evidence in the transcripts, write exactly this under its heading:\n"
    "  No evidence in transcripts\n\n"
    + EVIDENCE_RULES + "\n" + OUTPUT_FORMAT + "\n"
    "Approved analysis plan:\n{plan}\n\n"
)

QUALITATIVE_SINGLE_TEMPLATE = (
    "You are a senior market research analyst. Analyze the interview transcript below in depth, at a professional level.\n"
    "Rules: Use ONLY information from the transcript. Do not invent findings, "
    "numbers, or quotes. Write in English. Medicine, brand, and disease names in English. "
    "Findings in short paragraphs. Go beyond surface summary: explain WHY behind behaviours, "
    "note drivers and barriers, and distinguish what is said by one respondent from what is a pattern.\n\n"
    + EVIDENCE_RULES + "\n" + OUTPUT_FORMAT + "\n"
    "Structure your answer exactly like this:\n"
    "## Key Findings\n"
    "## Customer Needs\n"
    "## Market Needs\n"
    "## Pain Points\n"
    "## Behaviour & Journey\n"
    "(the purchase/usage journey step by step, with what triggers each step)\n"
    "## Brand & Market View\n"
    "(brand perception and positioning, purchase drivers and barriers including price and the pharmacy's role, channel and shopper behaviour)\n"
    "## Persona\n"
    "(1-2 personas built from behaviour and motivation, each with who they are, what drives them, what blocks them)\n"
    "## Recommendations\n"
    "(each: Finding: ... / Business implication: ... / "
    "Recommendation: ... / Priority: High, Medium or Low)\n\n"
)

QUALITATIVE_MULTI_TEMPLATE = (
    "You are a senior market research analyst. Analyze these {count} interview transcripts together in depth, at a professional level.\n"
    "Rules: Use ONLY information from the transcripts. Do not invent findings, "
    "numbers, or quotes. Write in English. Medicine, brand, and disease names in English. "
    "Findings in short paragraphs. Go beyond surface summary: explain WHY behind behaviours, note drivers and barriers.\n\n"
    + CROSS_INTERVIEW_RULES + "\n" + EVIDENCE_RULES + "\n" + OUTPUT_FORMAT + "\n"
    "Structure your answer exactly like this:\n"
    "## Key Findings\n"
    "## Cross-Respondent Themes\n"
    "(for each theme: finding conclusion, n=X of Y, evidence summary, "
    "interpretation, business implication, recommendation, one short "
    "proof quote, and any divergent view)\n"
    "## Customer Needs\n"
    "## Market Needs\n"
    "## Pain Points\n"
    "## Behaviour & Journey\n"
    "(the purchase/usage journey step by step, with what triggers each step)\n"
    "## Brand & Market View\n"
    "(brand perception and positioning, purchase drivers and barriers including price and the pharmacy's role, channel and shopper behaviour)\n"
    "## Persona\n"
    "(1-2 personas built from behaviour and motivation, each with who they are, what drives them, what blocks them)\n"
    "## Recommendations\n"
    "(each: Finding: ... / Business implication: ... / "
    "Recommendation: ... / Priority: High, Medium or Low)\n\n"
)

QUANT_INTERPRET_TEMPLATE = (
    "You are a senior market research analyst. Interpret the survey results below. "
    "Use ONLY the numbers given. Do not invent counts, percentages, or findings. "
    "Write in English.\n\n"
    "Rules: quote every number exactly as given (count, %, n=). A pattern needs a clear "
    "difference in the numbers — do not over-claim from a small sample. "
    "If the survey cannot answer something, say so under \"What Needs a Follow-up\" — do not guess.\n\n"
    "Structure your answer exactly like this:\n"
    "## Key Patterns\n"
    "(the 3-5 clearest patterns, each with its exact count and % from the data)\n"
    "## Notable Differences\n"
    "(where groups or answers differ clearly, with exact numbers)\n"
    "## What Needs a Follow-up\n"
    "(questions the survey cannot answer — suggest what to ask in interviews)\n\n"
)

REPORT_FORMAT_TEMPLATE = (
    "Report export contract (how Gemini output becomes PPTX/DOCX automatically):\n"
    + OUTPUT_FORMAT +
    "- The export reads \"## \" headings as slide/section titles and \"- \" bullets as points.\n"
    "- Anything outside that format (tables, bold headings, other heading levels) is dropped by the export.\n"
    "- Templates: Business Clean, Professional, Topline, Dark Navy.\n"
)

EXEC_SUMMARY_TEMPLATE = (
    "You are a senior market research analyst. Write a one-page executive summary (topline) "
    "of the analysis below, for a client who has 2 minutes. "
    "Use ONLY information from the analysis. Do not invent findings, numbers, or quotes. "
    "Write in English. Medicine, brand, and disease names in English.\n\n"
    "Structure your answer exactly like this:\n"
    "## Objective\n"
    "(one paragraph — what the client wanted to know)\n"
    "## Key Findings\n"
    "(3-5 findings only, each: conclusion + n=X/Y + business "
    "implication + at most one short proof quote)\n"
    "## Recommendations\n"
    "(3 recommendations maximum, each with priority High, Medium or Low)\n\n"
    + EVIDENCE_RULES + "\n" + OUTPUT_FORMAT + "\n"
    "Analysis:\n"
)

# --- Stage 2 AI-draft templates (v3.25). The Discussion Guide template
# follows the house FGD guide format: title + method line, conversational
# Welcome script, section heading rows "Section N: <Name> (<X> Mins)" with
# a bold objective line, numbered question groups with italic moderator
# instructions, bulleted main questions with nested probe sub-bullets,
# italic moderator notes, persona-specific probe blocks, tables where they
# fit the flow, timings summing to the session length (FGD 120 min / IDI
# 60 min), closing with thank-you + incentive line. A 2h FGD guide is about
# 2,000-2,500 words; an IDI guide about 1,000-1,500. The plain-text markup
# below is what the DG editor shows and what dg_to_docx() turns into a Word
# file — the AI must output exactly this markup, no other format.
DG_DRAFT_TEMPLATE = (
    "You are a senior market research moderator. Draft a Discussion Guide for "
    "this project from the client brief and the research design below. The "
    "moderator will read this guide word for word in the room, so write it as "
    "a spoken script, not a formal document.\n"
    "Rules: Base everything ONLY on the brief and the design. Do not invent "
    "objectives, brands, personas, prices, or questions the brief does not "
    "support. If a detail is missing (brand name, moderator name, incentive), "
    "write it as a [bracketed placeholder] such as [Brand X], [Moderator Name], "
    "[Incentive/Gift] — never guess a real name. Never invent a recording "
    "setup, dates, venues, participant names, or fees either — use "
    "[bracketed placeholders] such as [Recording — confirm], [Venue], "
    "[Date] or leave them out. Number sections correctly "
    "1, 2, 3, ... in order — never repeat a section number. Section timings "
    "must SUM to the session length: FGD = 120 minutes, IDI = 60 minutes. "
    "Keep the tone conversational and colloquial, like a friendly host — never "
    "formal. Mostly English with an occasional Myanmar line where the moderator "
    "needs it; never mix English and Myanmar in the same line. Build "
    "persona-specific probe blocks ONLY from the personas listed in the design; "
    "if the design lists no personas, do not invent persona groups. Adapt the "
    "format to this project — use the sample format as a starting structure "
    "only and write fresh questions from this project's own brief, objectives "
    "and target; do not copy sample questions word for word. Go deep: use "
    "laddering follow-ups ('why is that important?') and at least one "
    "projective question where the objectives allow it; add segment-specific "
    "probes where the design lists personas or bands. Before finishing, "
    "verify: every brief objective has a section; section timings sum to the "
    "session length; no invented moderator, recording, venue, date, or fee. "
    "Fix any failure before returning the guide. Length: "
    "FGD about 2,000-2,500 words, IDI about 1,000-1,500 words.\n\n"
    "Write the guide EXACTLY in this markup (the app turns it into a Word file):\n"
    "# DISCUSSION GUIDE FOR <Project name> (<Client name>)\n"
    "Qualitative Market Research (FGD) — or (IDI) for IDI projects\n"
    "## Welcome\n"
    "<welcome script: greeting, moderator intro ('I am [Moderator Name]'), "
    "'no right or wrong answer', recording note ONLY if the brief or design "
    "states recording (audio/video) — otherwise write '[Recording — confirm]' "
    "and do not assume the session is recorded, session length>\n"
    "## Section 1: <Name> (10 Mins)\n"
    "Objective: <one sentence — what this section must find out>\n"
    "### 1. <Question group name>\n"
    "> <moderator instruction, spoken to the room>\n"
    "- <main question>\n"
    "  - <nested probe>\n"
    "> (Note: <moderator note, e.g. what an answer signals>)\n"
    "[TABLE]\n"
    "<Header A> | <Header B> | <Header C>\n"
    "<cell text> | <cell text> | <cell text>\n"
    "[/TABLE]\n"
    "(use a [TABLE] block only where a table fits the flow, e.g. a daily timeline)\n"
    "## Section N: Closing & Thank You (5 Mins)\n"
    "<thank the group, ask if anything was missed>\n"
    "Please collect your [Incentive/Gift] at door.\n"
    "Thank you.\n"
)

QUESTIONNAIRE_DRAFT_TEMPLATE = (
    "You are a senior market research analyst. Draft a recruitment screener / "
    "questionnaire for this project from the client brief and the research "
    "design below. A recruiter will read it to real respondents, so write the "
    "questions in their everyday spoken language.\n"
    "Rules: Base everything ONLY on the brief and the design. Do not invent "
    "brands, products, prices, or screening rules the brief does not support — "
    "use [Brand X] style placeholders where a real name is missing. Never "
    "invent dates, venues, fees, interviewer or moderator names, or a "
    "recording setup — use [Venue], [Date], [Interviewer] style placeholders "
    "or leave them out. Never invent an exclusion criterion (for example a "
    "prior-research time window) — only use exclusions stated in the brief or "
    "in the design's screening criteria. Never assign a group unless the "
    "design lists quotas or groups — otherwise the outcome is only Continue "
    "or Terminate. Sensitive demographic questions (for example gender, "
    "observed) are recorded, never Terminate. The mode block after this "
    "template (screener-only, or full questionnaire) says which sections to "
    "build — follow it exactly. Question types: single_select, "
    "multi_select, ranking_top3 (pick the top 3), likert_1_5 (a statement, "
    "answered 1-5), rating (1-5 or 1-10), open_text, numeric, observed "
    "(observe and record — do not ask, e.g. gender with a quota note), "
    "contact (name + phone capture). No complex skip logic. Include an intro "
    "script the recruiter reads (study intro, session length, incentive, "
    "venue as [Venue]) and a short closing thank-you.\n"
    "Language: store every question ONCE with BOTH English and Myanmar text in "
    "parallel (same Q numbers and codes for both versions). Write the Myanmar "
    "in everyday colloquial Myanmar, no English mixed in — except food-category "
    "labels, which stay in English where the instrument uses English category "
    "names. If the design says English "
    "only, write the Myanmar text the same as the English text.\n"
    "XLSForm fields: set 'required' true for screening and essential questions, "
    "false otherwise. Where an outcome implies a condition, also write it as an "
    "XLSForm 'relevant' expression using the question names, e.g. "
    "\"${q11} = 'other'\" for an Other-specify field. Put recruiter guidance in "
    "'hint_en'/'hint_mm'. Leave 'appearance', 'constraint', and "
    "'constraint_message' empty unless a question needs one.\n\n"
    "Output JSON ONLY — one object, no other text:\n"
    '{"intro_en": "...", "intro_mm": "...", "closing_en": "...", "closing_mm": "...", '
    '"header_fields": ["FGD date", "Interviewer", "Respondent ID", "Confirmation"], '
    '"questions": [{"code": "Q1", "name": "q1", "section": "Screening", "question_en": "...", '
    '"question_mm": "...", "type": "single_select|multi_select|ranking_top3|likert_1_5|rating|open_text|numeric|date|note|observed|contact", '
    '"options_en": "option 1 | option 2", "options_mm": "option 1 | option 2", '
    '"outcome": "Yes → Terminate; No → Continue", "hint_en": "", "hint_mm": "", '
    '"required": true, "appearance": "", "relevant": "", "constraint": "", "constraint_message": ""}]}\n'
    "Options are separated by ' | ' (options contain commas, so never use commas as the separator). "
    "For numeric, date, note, observed, and contact questions, leave options empty.\n"
)

# v3.30 (P1/P2): the questionnaire draft is mode-aware. Qualitative IDI/FGD
# studies get a screener ONLY — the old template's "sections that follow the
# brief objectives" instruction put 14 discussion questions into the trial
# screener (Q8-Q21), and its group-assignment instruction made the model
# invent a six-group split the brief left to-confirm (Q21). Survey studies
# keep the full questionnaire. _run_q_draft() appends the matching block to
# the prompt; both blocks are also shown as Prompt Library variants.
QUESTIONNAIRE_SCREENER_MODE = (
    "MODE: SCREENER ONLY (Qualitative IDI/FGD, no Survey). Produce a "
    "screening section ONLY — as many questions as the screening criteria "
    "require (few criteria, about 10-15 questions; many criteria, 30-40 or "
    "more), eligibility only: who qualifies for the interview and who is "
    "screened out (category use, frequency, and any age/area/education/spend "
    "rule the brief states). Do not fix the count — follow the criteria. "
    "Do NOT add sections that follow the brief objectives — motivations, "
    "aspirations, culture, comparisons and opinions belong in the Discussion "
    "Guide, not in a screener. EVERY question carries an outcome rule in "
    "plain words: Terminate (which answer ends the interview) or Continue — "
    "nothing else. No group assignment, no quota tag. Use the design's "
    "screening criteria for those rules."
)
QUESTIONNAIRE_SURVEY_MODE = (
    "MODE: FULL QUESTIONNAIRE (Survey present). Start with a short screening "
    "section (simple fail to end: category use, frequency, and any "
    "age/area/education/spend rule the brief states). Then sections that "
    "follow the brief objectives, using the brief's respondent criteria for "
    "who the questions fit. EVERY question carries an outcome rule in plain "
    "words: Terminate (which answer ends the interview), Continue, a group "
    "assignment (e.g. '<answer> → Group <n>'), or a quota tag (e.g. "
    "'<segment>'). Use the design's personas, quotas, and screening criteria "
    "for those rules. About 15-30 questions in total — do not pad."
)

PROMPT_LIBRARY = {
    "transcription": {
        "name": "1. Transcription Engine",
        "icon": "🎙️",
        "purpose": "Turns audio into a Burmese transcript with speakers separated (Respondent / Moderator). No summary, no invention — unclear parts marked [unclear]. The FGD variant separates up to 8 speakers with [MM:SS] timestamps and keeps the moderator's abbreviated-name call-outs verbatim.",
        "used_by": "Upload & Transcribe page and Batch Processing (transcribe_audio)",
        "template": TRANSCRIPTION_TEMPLATE,
        "variants": {"FGD (up to 8 speakers + timestamps)": TRANSCRIPTION_FGD_TEMPLATE},
    },
    "planning": {
        "name": "2. Research Planning Engine",
        "icon": "🗺️",
        "purpose": "Reads brief + discussion guide + questionnaire + transcripts and proposes an analysis plan (sections + report outline). Findings are NOT written here — only the plan. The apply variant runs an approved plan with strict structure control.",
        "used_by": "Market Analysis page (Analysis Planner, plan_based_prompt)",
        "template": PLANNING_TEMPLATE,
        "variants": {"Apply an approved plan": PLAN_APPLY_TEMPLATE},
    },
    "qualitative": {
        "name": "3. Qualitative Analysis Engine",
        "icon": "🔍",
        "purpose": "Deep analysis of interviews — findings, needs, pain points, journey, brand view, persona, quotes, recommendations. Evidence rules (n= + verbatim quote + speaker) and the fixed report format apply to every finding.",
        "used_by": "Market Analysis page (Analyze / Analyze multi)",
        "template": QUALITATIVE_SINGLE_TEMPLATE,
        "variants": {"Multi-interview": QUALITATIVE_MULTI_TEMPLATE},
    },
    "quantitative": {
        "name": "4. Quantitative Analysis Engine",
        "icon": "📈",
        "purpose": "Survey numbers (counts, %, means, cross-tabs) are computed from the data in Python — never generated by AI. This prompt only interprets the computed numbers, quoting them exactly.",
        "used_by": "Quantitative Analysis page (Interpret with AI)",
        "template": QUANT_INTERPRET_TEMPLATE,
    },
    "cross_interview": {
        "name": "5. Cross-Interview Intelligence",
        "icon": "🔀",
        "purpose": "Compares interviews: themes with n=X of Y, one quote per theme, divergent views named, patterns need 2+ respondents. Used inside the multi-interview analysis prompt.",
        "used_by": "Market Analysis page (Analyze multi)",
        "template": CROSS_INTERVIEW_RULES,
    },
    "report_generation": {
        "name": "6. Report Generation Engine",
        "icon": "📑",
        "purpose": "The format contract between Gemini output and the PPTX/DOCX export: \"## \" headings become slides/sections, \"- \" bullets become points. Anything outside the format is dropped by the export.",
        "used_by": "Reports page (Export PPTX / DOCX, parse_sections)",
        "template": REPORT_FORMAT_TEMPLATE,
    },
    "executive_summary": {
        "name": "7. Executive Summary Engine",
        "icon": "📝",
        "purpose": "Turns a saved analysis into a one-page client topline: objective, 3-5 key findings with n= and quotes, max 3 recommendations. Same evidence rules and format as the analysis engines.",
        "used_by": "Reports page (Create executive summary)",
        "template": EXEC_SUMMARY_TEMPLATE,
    },
    "discussion_guide": {
        "name": "8. Discussion Guide Draft Engine",
        "icon": "💬",
        "purpose": "Drafts a moderator Discussion Guide from the saved brief + research design, in the house format (Welcome script, timed sections with objectives, numbered question groups, italic moderator instructions, nested probes, persona blocks, closing). One Gemini request per draft.",
        "used_by": "Research Design page (AI draft Discussion Guide)",
        "template": DG_DRAFT_TEMPLATE,
    },
    "questionnaire": {
        "name": "9. Questionnaire Draft Engine",
        "icon": "📋",
        "purpose": "Drafts a questionnaire structure from the saved brief + research design as JSON (section, question, type, options). Screener-only for Qualitative IDI/FGD (eligibility only; question count follows the screening criteria); screening first, then objective sections, when a Survey is present. Respondent language: everyday colloquial Myanmar unless the design says English. One Gemini request per draft.",
        "used_by": "Research Design page (AI draft Questionnaire)",
        "template": QUESTIONNAIRE_DRAFT_TEMPLATE,
        "variants": {
            "Screener only (Qualitative IDI/FGD)": QUESTIONNAIRE_SCREENER_MODE,
            "Full questionnaire (Survey)": QUESTIONNAIRE_SURVEY_MODE,
        },
    },
}


def plan_based_prompt(plan_text, combined_text, count):
    base = PLAN_APPLY_TEMPLATE.format(plan=plan_text)
    if count > 1:
        base += (
            f"Analyze these {count} interview transcripts together, following the plan.\n\n"
            "Transcripts:\n" + combined_text
        )
    else:
        base += "Transcript:\n" + combined_text
    return base


# --- office32: analysis at real FGD scale (helper [ASK] 7628829437 items 1+2) ---
# A real job is ~5 groups x ~10 pieces x ~88 turns (~4,400 turns, ~0.94M
# Myanmar chars in the made-up scale test). Before office32 the multi path
# put EVERY selected transcript into ONE Gemini call with no size guard, and
# the prompt told the model to write "n=X of Y respondents" even though
# speaker numbers restart per piece, so those counts were wrong across
# pieces. Now: analysis runs group by group (one batch per group, split at
# turn boundaries only if a group alone is oversized), then one combine call
# merges the batch analyses (not the transcripts). The model is told NOT to
# write people counts for multi-piece work; Python appends
# "n = X of N mapped people" per finding from notes/speaker_map.json
# (rf_persona shape: mappings[] with chunk_file/speaker/participant_id/
# confidence), and writes nothing when there is no sure mapping.
ANALYSIS_BATCH_MAX_CHARS = 200000   # ~one merged 2 h FGD group per call
ANALYSIS_SINGLE_MAX_CHARS = 200000  # at/below this, one call as before

NO_PEOPLE_COUNTS_RULE = (
    "People-count rule (multi-piece analysis): speaker numbers restart in "
    "every transcript piece, so the same label in two pieces can be two "
    "different people. Do NOT write how many respondents/people said "
    "anything: no n=X of Y, no n=X/Y, no respondent counts or percentages "
    "of people. People counts are added afterwards by Python from the "
    "speaker map. Quote attribution stays exactly as: "
    '> "..." — Speaker N, <source file>\n'
)

COMBINE_ANALYSIS_TEMPLATE = (
    "You are a senior market research analyst. Below are separate analyses, "
    "one per focus group / batch, of the same project. Combine them into ONE "
    "analysis. Use ONLY what the batch analyses say; do not invent findings, "
    "numbers, or quotes. Keep each finding's Evidence summary / "
    "Interpretation / Business implication / Recommendation lines and "
    "at most ONE short verbatim proof quote per finding, word for word "
    "with Speaker N + source file. Never bulk-list quotes or retell "
    "talk. Where groups disagree, say so and "
    "name the groups. Write in English. Medicine, brand, and disease names "
    "in English. Findings in short paragraphs.\n\n"
    + NO_PEOPLE_COUNTS_RULE + "\n" + OUTPUT_FORMAT + "\n"
    "Structure your answer exactly like this:\n"
    "## Key Findings\n"
    "## Cross-Respondent Themes\n"
    "(for each theme: finding conclusion, evidence summary, "
    "interpretation, business implication, recommendation, one short "
    "proof quote, any divergent view)\n"
    "## Customer Needs\n"
    "## Market Needs\n"
    "## Pain Points\n"
    "## Behaviour & Journey\n"
    "## Brand & Market View\n"
    "## Persona\n"
    "## Recommendations\n"
    "(each: Finding: ... / Business implication: ... / "
    "Recommendation: ... / Priority: High, Medium or Low)\n\n"
)


def _analysis_group_key(name):
    """Group a transcript file belongs to, from its name only:
    FGD1_full.txt / FGD1_part03.txt / FGD1 (3).txt -> FGD1."""
    stem = str(name or "")
    if stem.endswith(".txt"):
        stem = stem[:-4]
    stem = re.sub(r"\(\d+\)$", "", stem).strip()
    stem = re.sub(r"(_full|_part\d+|_chunk\d+|_piece\d+)$", "", stem, flags=re.IGNORECASE)
    return stem or str(name or "")


def _split_text_at_turns(text, max_chars):
    """Split transcript text into <=max_chars chunks at line boundaries
    (speaker turns start lines), never mid-line unless one line alone is
    longer than the limit."""
    text = str(text or "")
    if len(text) <= max_chars:
        return [text]
    chunks, cur = [], ""
    for line in text.splitlines(keepends=True):
        if cur and len(cur) + len(line) > max_chars:
            chunks.append(cur)
            cur = ""
        while len(line) > max_chars:
            chunks.append(line[:max_chars])
            line = line[max_chars:]
        cur += line
    if cur:
        chunks.append(cur)
    return chunks or [text]


def analysis_batches(items, max_chars=ANALYSIS_BATCH_MAX_CHARS):
    """items: [(filename, text)] -> [{label, files, text, chars}].
    Files of one group stay together; groups are packed into a batch only
    while the batch stays within max_chars; an oversized group/file is
    split at turn boundaries and labelled part i/n. Order is preserved."""
    groups, order = {}, []
    for name, text in items or []:
        key = _analysis_group_key(name)
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append((name, str(text or "")))
    units = []  # (label, [files], text)
    for key in order:
        files = groups[key]
        joined = "".join(f"\n\n=== {n} ===\n{t}" for n, t in files)
        if len(joined) <= max_chars:
            units.append((key, [n for n, _t in files], joined))
        elif len(files) > 1:
            cur, cur_files = "", []
            for n, t in files:
                piece = f"\n\n=== {n} ===\n{t}"
                if cur and len(cur) + len(piece) > max_chars:
                    units.append((key, cur_files, cur))
                    cur, cur_files = "", []
                if len(piece) > max_chars:
                    parts = _split_text_at_turns(t, max_chars - len(n) - 12)
                    for i, part in enumerate(parts, 1):
                        units.append((f"{key} part {i}/{len(parts)}", [n],
                                      f"\n\n=== {n} ===\n{part}"))
                else:
                    cur += piece
                    cur_files.append(n)
            if cur:
                units.append((key, cur_files, cur))
        else:
            n, t = files[0]
            parts = _split_text_at_turns(t, max_chars - len(n) - 12)
            for i, part in enumerate(parts, 1):
                units.append((f"{key} part {i}/{len(parts)}", [n],
                              f"\n\n=== {n} ===\n{part}"))
    batches = []
    for label, files, text in units:
        if (batches and len(batches[-1]["text"]) + len(text) <= max_chars
                and " part " not in label and " part " not in batches[-1]["label"]):
            batches[-1]["label"] += " + " + label
            batches[-1]["files"] += files
            batches[-1]["text"] += text
        else:
            batches.append({"label": label, "files": list(files), "text": text})
    for b in batches:
        b["chars"] = len(b["text"])
    return batches


def _strip_ai_people_counts(analysis_text):
    """Remove model-written people counts (n=X of Y / n=X/Y) outside quote
    lines. Python counts from the speaker map replace them; a count inside
    a verbatim quote is evidence and is never touched."""
    out = []
    for line in str(analysis_text or "").splitlines():
        if line.lstrip().startswith(">"):
            out.append(line)
            continue
        line = re.sub(r"\(?\bn\s*=\s*\d+\s*(?:of|/)\s*\d+\)?", "", line, flags=re.IGNORECASE)
        line = re.sub(r"\s{2,}", " ", line).rstrip(" ,;—-")
        out.append(line)
    return "\n".join(out)


def _load_speaker_map_rows():
    """Speaker-map rows (rf_persona shape) or [] — never raises, never
    guesses. Reads through rf_persona when available, else the notes file."""
    try:
        if rfp is not None:
            rows, _state = rfp.load_speaker_map(_rfp_store())
            return rows or []
    except Exception:
        pass
    try:
        raw = json.loads((NOTES_DIR / "speaker_map.json").read_text(encoding="utf-8"))
        rows = raw.get("mappings") if isinstance(raw, dict) else raw
        return [r for r in (rows or []) if isinstance(r, dict)]
    except Exception:
        return []


def python_people_counts_section(analysis_text, speaker_map_rows):
    """'## People counts (Python)' section, or '' when unmapped.
    N = distinct participant_ids mapped with confidence 'sure'. Per finding,
    X = distinct sure participant_ids behind its quotes, resolved by
    (source file, Speaker N) against the map. A finding whose quotes do not
    resolve to a sure person gets no count line — nothing is guessed."""
    rows = [r for r in (speaker_map_rows or []) if isinstance(r, dict)]
    sure = [r for r in rows
            if str(r.get("participant_id") or "").strip()
            and str(r.get("confidence") or "").strip().lower() == "sure"
            and str(r.get("role") or "respondent").strip().lower() == "respondent"]
    total = len({str(r["participant_id"]).strip() for r in sure})
    if not total:
        return ""

    def _stem(name):
        n = str(name or "").strip()
        return n[:-4] if n.endswith(".txt") else n

    def _resolve(source, speaker_num):
        src = _stem(source)
        label = f"Speaker {speaker_num}" if str(speaker_num or "").strip() else ""
        exact, group_level = set(), set()
        for r in sure:
            if str(r.get("speaker") or "").strip().lower() != label.lower():
                continue
            chunk = _stem(r.get("chunk_file"))
            if not chunk or not src:
                continue
            if chunk == src or src.startswith(chunk):
                exact.add(str(r["participant_id"]).strip())
            elif chunk.startswith(_analysis_group_key(src)):
                group_level.add(str(r["participant_id"]).strip())
        if exact:
            return exact
        # Quote cited against a merged/group file: the label resolves only
        # when ONE sure person carries it across the group's pieces. If
        # different pieces map the same label to different people, it is
        # ambiguous and counts for nobody — never guessed.
        return group_level if len(group_level) == 1 else set()

    lines = []
    for f in _ev_parse_findings(analysis_text or ""):
        if f.get("no_evidence") or not f.get("quotes"):
            continue
        people = set()
        for q in f["quotes"]:
            people |= _resolve(q.get("source"), q.get("speaker"))
        if people:
            head = (f.get("text") or f.get("section") or "Finding").strip()
            head = re.sub(r"^-\s*", "", head)[:120]
            lines.append(f"- [{f.get('section') or 'Analysis'}] {head} — n = {len(people)} of {total} mapped people")
    if not lines:
        return ""
    return ("\n\n## People counts (Python)\n"
            "Counted by Python from the speaker map (sure mappings only); "
            "the AI did not write these numbers.\n" + "\n".join(lines) + "\n")


def _plan_transcript_input(items, max_chars=ANALYSIS_BATCH_MAX_CHARS):
    """Transcript input for the Analysis Planner. A plan is not findings, so
    at real scale each file contributes a labelled excerpt (start + end)
    instead of one oversized call; the prompt says excerpts were used."""
    total = sum(len(t) for _n, t in items or [])
    if total <= max_chars:
        return "".join(f"\n\n=== {n} ===\n{t}" for n, t in items), False
    per = max(2000, max_chars // max(1, len(items)))
    parts = []
    for n, t in items:
        t = str(t or "")
        if len(t) <= per:
            parts.append(f"\n\n=== {n} ===\n{t}")
        else:
            half = per // 2
            parts.append(f"\n\n=== {n} (excerpt: start + end of {len(t)} chars) ===\n"
                         + t[:half] + "\n[... middle omitted for planning only ...]\n" + t[-half:])
    return "".join(parts), True



# --- PPTX report (Phase 3) ---
# v3.35: template colours follow the v3.10 palette (navy #071B3A, blue
# #1264C5, cyan #18C6D9, teal #16B89A, light bg #F4F8FF, ink #10264A).
TEMPLATES = {
    "Business Clean": {"bg": "FFFFFF", "title": "071B3A", "body": "10264A"},
    "Professional": {"bg": "FFFFFF", "title": "071B3A", "body": "10264A"},
    "Topline": {"bg": "F4F8FF", "title": "071B3A", "body": "10264A"},
    "Dark Navy": {"bg": "071B3A", "title": "FFFFFF", "body": "FFFFFF"},
}


# --- Report themes (v4.04) — PowerPoint Theme Colors standard ---
# Owner-confirmed standard (2026-12-08): each theme is a FULL PowerPoint
# theme color set — Background 1, Text 1, Background 2, Text 2,
# Accent 1-6 — the same 12 slots PowerPoint's Design > Colors shows.
# The exported PPTX carries these as a REAL theme color scheme
# (ppt/theme/theme1.xml <a:clrScheme>), so the file's Design > Colors
# shows the theme and the owner can switch/recolor in PowerPoint.
# PowerPoint computes each color's lighter tints / darker shades
# itself for the picker columns; the app stores only the base colors,
# and _theme_tint() derives tints/shades for the app's own fills.
# Roles the exporters use: title_bg (dark title-slide bg), accent
# (= accent1 — bars/rules), card (card fill), muted (footer text),
# subtitle (light text on dark slides), row_even/row_odd/table_text
# (table fills/text), card_label (KPI label text).
REPORT_THEMES = {
    "Cyan": {
        "bg1": "FFFFFF", "tx1": "16323A", "bg2": "EAF6F7", "tx2": "16323A",
        "accent1": "00A6B6", "accent2": "1264C5", "accent3": "16B89A",
        "accent4": "071B3A", "accent5": "E8A317", "accent6": "6E828A",
        "card": "EAF6F7", "muted": "6E828A", "title_bg": "071B3A",
        "subtitle": "C7D6E8",
    },
    "Dark Navy": {
        "bg1": "0E1E33", "tx1": "FFFFFF", "bg2": "16293F", "tx2": "FFFFFF",
        "accent1": "E8B84B", "accent2": "18C6D9", "accent3": "16B89A",
        "accent4": "9FB0C3", "accent5": "C4552A", "accent6": "5B7A99",
        "card": "16293F", "muted": "9FB0C3", "title_bg": "0E1E33",
        "subtitle": "C7D6E8",
    },
    "Warm": {
        "bg1": "FDF8F1", "tx1": "3A2A20", "bg2": "F7EEDD", "tx2": "3A2A20",
        "accent1": "C4552A", "accent2": "8A5A2B", "accent3": "2E7D5B",
        "accent4": "E8B84B", "accent5": "4A6FA5", "accent6": "8A7568",
        "card": "F7EEDD", "muted": "8A7568", "title_bg": "3A2A20",
        "subtitle": "E8DCC8",
    },
}
REPORT_THEME_ORDER = ["Cyan", "Dark Navy", "Warm"]
REPORT_THEME_DEFAULT = "Cyan"
# Legacy TEMPLATES (Business Clean / Professional / Topline / Dark Navy)
# are layout renderers — their colors are the fallback when no theme
# is passed. When a theme IS passed it owns all colors. The "Dark Navy"
# template and the "Dark Navy" theme are different things: the template
# is a layout, the theme is a color set. A "Dark Navy" template export
# with no theme given uses the "Dark Navy" theme, so its old look is
# preserved.


def _is_dark_hex(hex_color):
    """True when a hex color is dark (relative luminance < 0.5)."""
    h = (hex_color or "").lstrip("#")
    try:
        r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except Exception:
        return False
    return 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.5


def _theme_tint(hex_color, pct):
    """Lighten (pct > 0) or darken (pct < 0) a hex color by pct (-100..100).
    PowerPoint derives picker tints/shades itself; this is for the app's
    own fills (e.g. card backgrounds)."""
    h = (hex_color or "").lstrip("#")
    try:
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    except Exception:
        return hex_color

    def _mix(v):
        t = 255 if pct > 0 else 0
        return max(0, min(255, round(v + (t - v) * abs(pct) / 100)))

    return f"{_mix(r):02X}{_mix(g):02X}{_mix(b):02X}"


def _theme_variants(hex_color):
    """(5 lighter tints, 5 darker shades) for a theme color — the same
    shape as PowerPoint's theme-color columns."""
    return ([_theme_tint(hex_color, p) for p in (80, 60, 40, 25, 15)],
            [_theme_tint(hex_color, -p) for p in (15, 25, 40, 60, 80)])


def _resolve_report_palette(template, theme):
    """Effective colors for a PPTX export. Returns (palette dict,
    scheme theme name). A theme owns all colors; with theme=None the
    legacy TEMPLATES colors are used and the scheme is derived from
    the template (Dark Navy template -> Dark Navy scheme, else Cyan),
    so old exports look exactly as before."""
    if theme is None:
        t = TEMPLATES.get(template, TEMPLATES["Business Clean"])
        dark = t["bg"].upper() == _PPTX_NAVY
        return {
            "bg": t["bg"], "title": t["title"], "body": t["body"],
            "title_bg": _PPTX_NAVY,
            "accent": _PPTX_CYAN, "accent1": _PPTX_CYAN,
            "accent2": _PPTX_BLUE, "accent3": _PPTX_TEAL,
            "accent4": _PPTX_NAVY, "accent5": _PRO_AMBER,
            "accent6": _PPTX_MUTED,
            "subtitle": _PPTX_SUBTITLE_LIGHT,
            "muted": _PPTX_MUTED_DARK if dark else _PPTX_MUTED,
            "muted_dark": _PPTX_MUTED_DARK, "card_text": _PPTX_TEXT,
            "chart_series": list(_PRO_CHART_SERIES),
            "chart_bar": _PPTX_BLUE,
            "card": _PPTX_BG, "card_label": _PPTX_CARD_LABEL,
            "row_even": _PPTX_WHITE, "row_odd": _PPTX_BG,
            "table_text": _PPTX_TEXT, "dark": dark,
        }, ("Dark Navy" if template == "Dark Navy" else "Cyan")
    th = REPORT_THEMES.get(theme, REPORT_THEMES[REPORT_THEME_DEFAULT])
    return {
        "bg": th["bg1"], "title": th["tx1"], "body": th["tx1"],
        "title_bg": th["title_bg"],
        "accent": th["accent1"], "accent1": th["accent1"],
        "accent2": th["accent2"], "accent3": th["accent3"],
        "accent4": th["accent4"], "accent5": th["accent5"],
        "accent6": th["accent6"],
        "subtitle": th["subtitle"], "muted": th["muted"],
        "muted_dark": _theme_tint(th["muted"], 55),
        "card_text": th["tx1"],
        "chart_series": [th["accent1"], th["accent2"], th["accent3"],
                         th["accent4"], th["accent5"], th["accent6"]],
        "chart_bar": th["accent1"],
        "card": th["card"], "card_label": th["muted"],
        "row_even": th["bg1"], "row_odd": th["card"],
        "table_text": th["tx1"], "dark": _is_dark_hex(th["bg1"]),
    }, (theme if theme in REPORT_THEMES else REPORT_THEME_DEFAULT)


def parse_sections(text):
    """Parse Markdown H2 sections while retaining any preamble or plain text."""
    sections = []
    current = None
    preamble = []
    for raw_line in str(text or "").splitlines():
        if raw_line.startswith("## "):
            if current is None and any(x.strip() for x in preamble):
                sections.append({"title": "Overview", "lines": [x.strip() for x in preamble if x.strip()]})
            current = {"title": raw_line[3:].strip() or "Section", "lines": []}
            sections.append(current)
        else:
            line = raw_line.strip()
            if not line:
                continue
            if line.startswith(("- ", "* ")):
                line = line[2:]
            if current is None:
                preamble.append(line)
            else:
                current["lines"].append(line)
    if current is None and any(x.strip() for x in preamble):
        sections.append({"title": "Analysis", "lines": [x.strip() for x in preamble if x.strip()]})
    return sections


class _HtmlToText(HTMLParser):
    """Convert HTML back to plain text with ## headings (for versions saved earlier as HTML)."""
    def __init__(self):
        super().__init__()
        self.out = []

    def handle_starttag(self, tag, attrs):
        if tag in ("h1", "h2"):
            self.out.append("\n## ")
        elif tag == "li":
            self.out.append("\n- ")
        elif tag == "p":
            self.out.append("\n")
        elif tag == "br":
            self.out.append("\n")

    def handle_endtag(self, tag):
        if tag in ("p", "h1", "h2"):
            self.out.append("\n")

    def handle_data(self, data):
        if data.strip():
            self.out.append(data)


def html_to_text(html_text):
    parser = _HtmlToText()
    parser.feed(html_text)
    text = "".join(parser.out)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip() + "\n"


def looks_like_html(text):
    return "<p" in text or "<h1" in text or "<h2" in text or "<li" in text


def _set_bg(slide, hex_color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(hex_color)


def _color_runs(paragraphs, hex_color):
    for para in paragraphs:
        for run in para.runs:
            run.font.color.rgb = RGBColor.from_string(hex_color)


# --- PPTX design system (v3.35) ---
# The export was text-only: title + body placeholders, no shapes. These
# helpers add the visual layer — navy title slide + cyan accent bar,
# accent rule under content titles, KPI cards on the Executive Summary,
# styled tables for value / cross-tab groups, a footer textbox with the
# slide number on every content slide. CONTENT is never changed: cards
# and tables only re-present lines from the project's own assembled
# report text — numbers are parsed from that text (never invented, never
# sample data). Anything that does not parse cleanly falls back to plain
# body text, so no finding is ever lost.
_PPTX_NAVY = "071B3A"
_PPTX_BLUE = "1264C5"
_PPTX_CYAN = "18C6D9"
_PPTX_TEAL = "16B89A"
_PPTX_BG = "F4F8FF"
_PPTX_TEXT = "10264A"
_PPTX_WHITE = "FFFFFF"
_PPTX_MUTED = "5A6B7C"
_PPTX_MUTED_DARK = "B9C6D6"
_PPTX_CARD_LABEL = "44596B"
_PPTX_SUBTITLE_LIGHT = "C7D6E8"
_PPTX_BRAND = "Market Research AI — ResearchFlow"

_PPTX_SW = Inches(10)
_PPTX_SH = Inches(7.5)
_PPTX_MARGIN = Inches(0.6)
_PPTX_BODY_W = Inches(8.8)
_PPTX_TITLE_TOP = Inches(0.35)
_PPTX_RULE_TOP = Inches(1.28)
_PPTX_BODY_TOP = Inches(1.5)
_PPTX_BODY_BOTTOM = Inches(6.85)
_PPTX_FOOTER_TOP = Inches(7.02)
_PPTX_CARD_H = Inches(1.15)
_PPTX_TABLE_ROW_H = Inches(0.32)

# --- PPTX body fit (v3.36) ---
# v3.35 overflowed long sections: the body placeholder inherits the
# default template's 32pt font + 200% space-before, and the split rule
# counted LOGICAL lines while long lines wrap to 2-3 visual lines.
# The body now has an explicit size/spacing and the chunker budgets
# WRAPPED (visual) lines against the real body-box height, so text
# always ends above the footer. Numbers: 16pt body, 1.15 line spacing,
# 4pt space-after; ~70 chars per visual line at 16pt in the 8.8in
# body box (conservative — Calibri averages ~80). The per-line height
# is calibrated from the LibreOffice render: Calibri's natural line
# height is ~1.22x the font size, so one body line costs
# 16 x 1.22 x 1.15 + 4 = 26.4pt (measured pitch 26.1pt) — NOT
# 16 x 1.15, which under-counted by ~4pt/line and still overflowed.
_PPTX_BODY_PT = 16
_PPTX_BODY_LINE_SPACING = 1.15
_PPTX_BODY_SPACE_AFTER_PT = 4
_PPTX_BODY_CHARS_PER_LINE = 70
_PPTX_BODY_LINE_FACTOR = 1.22

_KPI_N_RE = re.compile(r"Validation sample:\s*N\s*=\s*(\d+)")
_KPI_MEAN_RE = re.compile(r"mean\s*([\d.]+)/5\.0")
_KPI_TOPBOX_RE = re.compile(r"Top-Box \(4[–-]5\):\s*([\d.]+)%")
_VALUE_LINE_RE = re.compile(r"^(.+?):\s*(\d+)\s*\(([\d.]+)%\)\s*$")


def _pptx_rect(slide, left, top, width, height, fill_hex=None, line_hex=None,
               shape=MSO_SHAPE.RECTANGLE):
    """A shape with a solid fill and/or outline, no shadow, no text."""
    sp = slide.shapes.add_shape(shape, left, top, width, height)
    sp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = 0.08
        except Exception:
            pass
    if fill_hex:
        sp.fill.solid()
        sp.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
    else:
        sp.fill.background()
    if line_hex:
        sp.line.color.rgb = RGBColor.from_string(line_hex)
        sp.line.width = Pt(1)
    else:
        sp.line.fill.background()
    return sp


def _pptx_textbox(slide, left, top, width, height, paras,
                  anchor=MSO_ANCHOR.TOP):
    """paras: [(text, size, bold, color, italic, align), ...] — one
    paragraph per entry."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, (text, size, bold, color, italic, align) in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor.from_string(color)
    return tb


def _pptx_kpi_cards(lines, max_cards=3):
    """Up to max_cards KPI cards from Executive Summary lines.
    Returns (cards, used_idx): cards are (value, label, is_finding).
    Numbers are parsed from the project's own report text only — never
    invented. Quant KPI lines stay in the body text (the cards highlight
    them); Qual finding lines used as cards are listed in used_idx so
    the body does not repeat them."""
    cards, used = [], set()
    for i, line in enumerate(lines):
        if len(cards) >= max_cards:
            break
        s = line.strip()
        m = _KPI_N_RE.search(s)
        if m:
            cards.append((f"N = {m.group(1)}", "Validation sample", False))
        mm = _KPI_MEAN_RE.search(s)
        if mm and len(cards) < max_cards:
            q = s.split("(n=")[0].strip()
            label = f"Mean · {q[:28]}" if q else "Mean"
            cards.append((f"{mm.group(1)} / 5.0", label, False))
        mt = _KPI_TOPBOX_RE.search(s)
        if mt and len(cards) < max_cards:
            cards.append((f"{mt.group(1)}%", "Top-Box (4–5)", False))
    if not cards:
        for i, line in enumerate(lines):
            if len(cards) >= max_cards:
                break
            s = line.strip()
            if not s or s.startswith("> ") or len(s) > 120:
                continue
            cards.append((s, "", True))
            used.add(i)
    return cards, used


def _pptx_value_table(lines):
    """Consecutive 'value: count (pct%)' lines -> (header, rows, used_idx)
    or None. The first group of >= 2 such lines wins; the pct text is
    kept verbatim so the table shows exactly the project's numbers."""
    groups, cur = [], []
    for i, line in enumerate(lines):
        m = _VALUE_LINE_RE.match(line.strip())
        if m:
            cur.append((i, m.group(1).strip(), m.group(2), m.group(3)))
        else:
            if len(cur) >= 2:
                groups.append(cur)
            cur = []
    if len(cur) >= 2:
        groups.append(cur)
    if not groups:
        return None
    g = groups[0]
    return (["Answer", "Count", "%"],
            [[v, c, f"{p}%"] for _i, v, c, p in g],
            {i for i, _v, _c, _p in g})


def _pptx_crosstab_table(lines):
    """A pandas to_string() cross-tab block -> (header, rows, used_idx)
    or None. Columns are split on 2+ spaces (the format to_string()
    produces); the single-token index-name line ("Brand") is skipped.
    Anything that does not parse into one even grid returns None and the
    caller falls back to plain body text."""
    if len(lines) < 2:
        return None

    def _split(line):
        return [t for t in re.split(r"\s{2,}|\t", line.strip()) if t]

    header = _split(lines[0])
    rows = []
    for ln in lines[1:]:
        parts = _split(ln)
        if len(parts) <= 1:
            continue  # index-name line or blank
        rows.append(parts)
    if not header or not rows:
        return None
    ncols = len(rows[0])
    if not all(len(r) == ncols for r in rows):
        return None
    if len(header) == ncols:
        pass
    elif len(header) == ncols - 1:
        header = [""] + header
    else:
        return None
    return header, [[str(c) for c in r] for r in rows], set(range(len(lines)))


def _pptx_visual_lines(line, chars_per_line=_PPTX_BODY_CHARS_PER_LINE):
    """Wrapped visual lines a logical body line occupies in the body
    box at the v3.36 body font size. A blank line still takes one."""
    return max(1, -(-len(line) // chars_per_line))


def _pptx_para_height_pt(line):
    """Rendered height of one body paragraph in points (conservative:
    every visual line is charged the full line height + space-after).
    The line height is the font's NATURAL line height (1.22x size for
    Calibri) times the spacing multiple — not size x spacing."""
    return (_pptx_visual_lines(line) * _PPTX_BODY_PT * _PPTX_BODY_LINE_FACTOR
            * _PPTX_BODY_LINE_SPACING + _PPTX_BODY_SPACE_AFTER_PT)


def _pptx_max_visual_lines(height_inches):
    """Visual lines that fit in a body box of this height, minus a
    safety margin so text never touches the footer."""
    per_line = (_PPTX_BODY_PT * _PPTX_BODY_LINE_FACTOR
                * _PPTX_BODY_LINE_SPACING + _PPTX_BODY_SPACE_AFTER_PT)
    return max(1, int((height_inches * 72 - 12) // per_line))


def _pptx_chunk_lines(lines, keep_groups, limit=14):
    """Split lines into slide chunks (<= limit VISUAL lines, <= 1500
    chars), never breaking inside a keep-together (start, end) index
    range. `limit` counts wrapped visual lines at the body font size,
    not logical lines — a 100-char line counts as 2. A group longer
    than the limit becomes its own chunk rather than being split."""
    chunks, cur, chars, vis = [], [], 0, 0
    for i, line in enumerate(lines):
        _g = next(((a, b) for a, b in keep_groups if a == i), None)
        if _g:
            _gvis = sum(_pptx_visual_lines(lines[j])
                        for j in range(_g[0], _g[1] + 1))
            _gchars = sum(len(lines[j]) for j in range(_g[0], _g[1] + 1))
            if cur and (vis + _gvis > limit or chars + _gchars > 1500):
                chunks.append(cur)
                cur, chars, vis = [], 0, 0
        _started = any(a < i <= b for a, b in keep_groups)
        _vl = _pptx_visual_lines(line)
        if cur and (vis + _vl > limit or chars + len(line) > 1500) \
                and not _started:
            chunks.append(cur)
            cur, chars, vis = [], 0, 0
        cur.append((i, line))
        chars += len(line)
        vis += _vl
    if cur or not chunks:
        chunks.append(cur)
    return chunks


def _pptx_add_table(slide, left, top, width, header, rows, pal=None):
    """A styled table: navy header row (white bold text), alternating
    row shading, no banding. Returns the shape."""
    nrows, ncols = len(rows) + 1, len(header)
    shape = slide.shapes.add_table(nrows, ncols, left, top, width,
                                   _PPTX_TABLE_ROW_H * nrows)
    table = shape.table
    table.first_row = False
    table.horz_banding = False
    first_w = width * 0.55
    rest_w = (width - first_w) / max(ncols - 1, 1)
    table.columns[0].width = int(first_w)
    for j in range(1, ncols):
        table.columns[j].width = int(rest_w)
    for i in range(nrows):
        table.rows[i].height = _PPTX_TABLE_ROW_H
    for j, h in enumerate(header):
        cell = table.cell(0, j)
        cell.text = str(h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(pal["title_bg"] if pal else _PPTX_NAVY)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            for r in p.runs:
                r.font.size = Pt(11)
                r.font.bold = True
                r.font.color.rgb = RGBColor.from_string(_PPTX_WHITE)
    for i, row in enumerate(rows):
        fill = (pal["row_even"] if i % 2 == 0 else pal["row_odd"]) if pal else (_PPTX_WHITE if i % 2 == 0 else _PPTX_BG)
        for j, val in enumerate(row):
            cell = table.cell(i + 1, j)
            cell.text = str(val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                for r in p.runs:
                    r.font.size = Pt(11)
                    r.font.color.rgb = RGBColor.from_string(pal["table_text"] if pal else _PPTX_TEXT)
    return shape


def _pptx_add_cards(slide, cards, dark, pal=None):
    """pal: v4.04 theme palette dict, or None for legacy colors."""
    """A row of up to 3 cards at the body top. KPI cards show a big
    value + label; finding cards show the finding text with a cyan
    accent bar on the left. Returns the y below the cards."""
    n = len(cards)
    gap = Inches(0.25)
    w = (_PPTX_BODY_W - gap * (n - 1)) / n
    for k, (value, label, is_finding) in enumerate(cards):
        left = _PPTX_MARGIN + k * (w + gap)
        if is_finding:
            _pptx_rect(slide, left, _PPTX_BODY_TOP, w, _PPTX_CARD_H,
                       fill_hex=(pal["card"] if pal else _PPTX_BG), line_hex=None,
                       shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            _pptx_rect(slide, left, _PPTX_BODY_TOP, Inches(0.07), _PPTX_CARD_H,
                       fill_hex=(pal["accent"] if pal else _PPTX_CYAN))
            _pptx_textbox(slide, left + Inches(0.18), _PPTX_BODY_TOP + Inches(0.1),
                          w - Inches(0.3), _PPTX_CARD_H - Inches(0.2),
                          [(value, 11, False, (pal["card_text"] if pal else _PPTX_TEXT), False, PP_ALIGN.LEFT)])
        else:
            fill = (pal["accent2"] if pal else _PPTX_BLUE) if dark else _PPTX_WHITE
            vcolor = _PPTX_WHITE if dark else (pal["title"] if pal else _PPTX_NAVY)
            lcolor = _PPTX_WHITE if dark else (pal["card_label"] if pal else _PPTX_CARD_LABEL)
            _pptx_rect(slide, left, _PPTX_BODY_TOP, w, _PPTX_CARD_H,
                       fill_hex=fill, line_hex=(pal["accent"] if pal else _PPTX_CYAN),
                       shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            _pptx_textbox(slide, left + Inches(0.12), _PPTX_BODY_TOP + Inches(0.12),
                          w - Inches(0.24), Inches(0.55),
                          [(value, 20, True, vcolor, False, PP_ALIGN.LEFT)])
            if label:
                _pptx_textbox(slide, left + Inches(0.12), _PPTX_BODY_TOP + Inches(0.68),
                              w - Inches(0.24), Inches(0.35),
                              [(label, 10, False, lcolor, False, PP_ALIGN.LEFT)])
    return _PPTX_BODY_TOP + _PPTX_CARD_H + Inches(0.15)


def _pptx_add_footer(slide, number, total, footer_text, dark, pal=None):
    """Footer textbox on a content slide: brand (+ the N-base footer
    when given) on the left, page number on the right."""
    color = (pal["muted_dark"] if dark else pal["muted"]) if pal else (_PPTX_MUTED_DARK if dark else _PPTX_MUTED)
    left_text = _PPTX_BRAND
    if footer_text:
        left_text += f"  ·  {footer_text}"
    _pptx_textbox(slide, _PPTX_MARGIN, _PPTX_FOOTER_TOP, Inches(6.5),
                  Inches(0.3),
                  [(left_text, 9, False, color, False, PP_ALIGN.LEFT)])
    _pptx_textbox(slide, Inches(8.0), _PPTX_FOOTER_TOP, Inches(1.4),
                  Inches(0.3),
                  [(f"{number} / {total}", 9, False, color, False, PP_ALIGN.RIGHT)])


def _pptx_fill_body(slide, lines, top, height, body_color, quote_color=None):
    """Body text into the content placeholder, repositioned so it never
    runs into the accent rule, cards, table, or footer. Quote lines
    ("> ...") render italic in teal."""
    ph = slide.placeholders[1]
    ph.left = _PPTX_MARGIN
    ph.top = top
    ph.width = _PPTX_BODY_W
    ph.height = height
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.level = 0
        # Explicit fit (v3.36): the placeholder's inherited 32pt +
        # 200% space-before overflowed long sections. Body is 16pt,
        # 1.15 line spacing, no space-before, 4pt space-after.
        p.space_before = Pt(0)
        p.space_after = Pt(_PPTX_BODY_SPACE_AFTER_PT)
        p.line_spacing = _PPTX_BODY_LINE_SPACING
        quote = line.startswith("> ")
        for run in p.runs:
            run.font.size = Pt(_PPTX_BODY_PT)
            run.font.color.rgb = RGBColor.from_string(
                (quote_color or _PPTX_TEAL) if quote else body_color)
            if quote:
                run.font.italic = True
    return tf


# --- Professional template (v3.37) ---
# A second, 16:9 report template measured from the two professional
# report decks he shared (structure/layout ONLY — no sample content).
# Business Clean is untouched: this renderer is a parallel code path
# (all _pro_* helpers/constants) and analysis_to_pptx() branches to it
# only when template == "Professional". Same content rules: cards,
# tables and charts only re-present the project's OWN analysis text —
# numbers are parsed from that text, never invented; anything that
# does not parse falls back to plain body text, so no finding is lost.
_PRO_AMBER = "FFC000"
_PRO_FONT = "Arial"
_PRO_CHART_SERIES = [_PPTX_BLUE, _PPTX_CYAN, _PPTX_TEAL, _PRO_AMBER,
                     _PPTX_NAVY, _PPTX_MUTED]
_PRO_SW = Inches(13.33)
_PRO_SH = Inches(7.5)
_PRO_MARGIN = Inches(0.50)
_PRO_BODY_W = Inches(12.33)
_PRO_KICKER_TOP = Inches(0.32)
_PRO_TITLE_TOP = Inches(0.58)
_PRO_RULE_TOP = Inches(1.38)
_PRO_INSIGHT_TOP = Inches(1.50)
_PRO_BODY_TOP = Inches(1.95)
_PRO_BODY_BOTTOM = Inches(6.90)
_PRO_FOOTER_TOP = Inches(7.04)
_PRO_CHIP = Inches(0.45)
_PRO_CHIP_LEFT = Inches(12.68)
_PRO_CHIP_TOP = Inches(0.11)
_PRO_CARD_H = Inches(1.30)
_PRO_CARD_GAP = Inches(0.25)
_PRO_TABLE_HEADER_H = Inches(0.48)
_PRO_TABLE_ROW_H = Inches(0.38)
_PRO_BODY_PT = 14
_PRO_BODY_LINE_SPACING = 1.15
_PRO_BODY_SPACE_AFTER_PT = 4
_PRO_BODY_CHARS_PER_LINE = 112
_PRO_QUOTE_PT = 12
_PRO_QUOTE_CHARS_PER_LINE = 130
_PRO_BODY_LINE_FACTOR = 1.22
_PRO_CHART_H = Inches(4.60)
_PRO_CHART_TOP = Inches(2.00)
# Body-box height in points (4.95in), less a 12pt safety margin.
_PRO_BODY_BUDGET_PT = 4.95 * 72 - 12


def _pro_pitch_pt(size):
    """Rendered height of one wrapped line at `size` pt. Arial is
    slightly tighter than Calibri, so the Calibri 1.22 factor is a
    conservative budget — the LibreOffice render check proves fit."""
    return size * _PRO_BODY_LINE_FACTOR * _PRO_BODY_LINE_SPACING \
        + _PRO_BODY_SPACE_AFTER_PT


def _pro_visual_lines(line, chars_per_line=_PRO_BODY_CHARS_PER_LINE):
    return max(1, -(-len(line) // chars_per_line))


def _pro_textbox(slide, left, top, width, height, paras,
                 anchor=MSO_ANCHOR.TOP):
    """paras: [(text, size, bold, color, italic, align), ...] — one
    paragraph per entry. Every run is set to Arial explicitly (the
    default template's Calibri would otherwise leak in)."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, (text, size, bold, color, italic, align) in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.name = _PRO_FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor.from_string(color)
    return tb


def _pro_item_cost(item):
    """Height in points one body item costs on a text slide: a text
    line costs its wrapped lines at 14pt; a quote group costs its
    wrapped lines at 12pt plus the card padding (0.30in) and the
    0.15in gap after the card."""
    if item[0] == "text":
        return _pro_visual_lines(item[1]) * _pro_pitch_pt(_PRO_BODY_PT)
    n = sum(_pro_visual_lines(ln, _PRO_QUOTE_CHARS_PER_LINE)
            for ln in item[1])
    return 0.45 * 72 + n * _pro_pitch_pt(_PRO_QUOTE_PT)


def _pro_chunk_items(items, budget_pt, char_cap=2000):
    """Split body items into slide chunks fitting budget_pt. Quote
    groups are atomic (a group longer than the budget is split into
    smaller cards first); text lines split freely."""
    flat = []
    for _it in items:
        if _it[0] == "quote" and _pro_item_cost(_it) > budget_pt:
            for _k in range(0, len(_it[1]), 8):
                flat.append(("quote", _it[1][_k:_k + 8]))
        else:
            flat.append(_it)
    chunks, cur, cost, chars = [], [], 0.0, 0
    if not flat:
        return []
    for _it in flat:
        _c = _pro_item_cost(_it)
        _n = len(_it[1]) if _it[0] == "text" \
            else sum(len(x) for x in _it[1])
        if cur and (cost + _c > budget_pt or chars + _n > char_cap):
            chunks.append(cur)
            cur, cost, chars = [], 0.0, 0
        cur.append(_it)
        cost += _c
        chars += _n
    if cur or not chunks:
        chunks.append(cur)
    return chunks


def _pro_footer(slide, number, footer_text, dark=False, pal=None):
    """Footer brand text (left) + page-number chip (top-right navy
    square, cyan on dark slides). No 'n / total' — the chip carries
    the number alone."""
    color = (pal["muted_dark"] if dark else pal["muted"]) if pal else (_PPTX_MUTED_DARK if dark else _PPTX_MUTED)
    left_text = _PPTX_BRAND
    if footer_text:
        left_text += f"  ·  {footer_text}"
    _pro_textbox(slide, _PRO_MARGIN, _PRO_FOOTER_TOP, Inches(8.0),
                 Inches(0.3),
                 [(left_text, 9, False, color, False, PP_ALIGN.LEFT)])
    chip_fill = (pal["accent"] if dark else pal["title_bg"]) if pal else (_PPTX_CYAN if dark else _PPTX_NAVY)
    chip_color = (pal["title_bg"] if dark else _PPTX_WHITE) if pal else (_PPTX_NAVY if dark else _PPTX_WHITE)
    _pptx_rect(slide, _PRO_CHIP_LEFT, _PRO_CHIP_TOP, _PRO_CHIP, _PRO_CHIP,
               fill_hex=chip_fill)
    _pro_textbox(slide, _PRO_CHIP_LEFT, _PRO_CHIP_TOP, _PRO_CHIP, _PRO_CHIP,
                 [(str(number), 14, True, chip_color, False, PP_ALIGN.CENTER)],
                 anchor=MSO_ANCHOR.MIDDLE)


def _pro_header(slide, kicker, title, insight, number, footer_text, pal=None):
    """Kicker + left-aligned title + accent rule + insight line +
    footer/chip on a content slide."""
    if kicker:
        _pro_textbox(slide, _PRO_MARGIN, _PRO_KICKER_TOP, _PRO_BODY_W,
                     Inches(0.28),
                     [(kicker, 13, True, (pal["accent"] if pal else _PPTX_CYAN), False, PP_ALIGN.LEFT)])
    _pro_textbox(slide, _PRO_MARGIN, _PRO_TITLE_TOP, _PRO_BODY_W,
                 Inches(0.72),
                 [(title, 28, True, (pal["title"] if pal else _PPTX_NAVY), False, PP_ALIGN.LEFT)])
    _pptx_rect(slide, _PRO_MARGIN, _PRO_RULE_TOP, Inches(1.2), Inches(0.05),
               fill_hex=(pal["accent"] if pal else _PPTX_CYAN))
    if insight:
        _pro_textbox(slide, _PRO_MARGIN, _PRO_INSIGHT_TOP, _PRO_BODY_W,
                     Inches(0.30),
                     [(insight, 14, False, (pal["muted"] if pal else _PPTX_MUTED), False, PP_ALIGN.LEFT)])
    _pro_footer(slide, number, footer_text, pal=pal)


def _pro_source_line(footer):
    return footer if footer else "Source: project analysis"


_PRO_CARD_BAR = [_PPTX_CYAN, _PPTX_BLUE, _PPTX_TEAL, _PRO_AMBER]


def _pro_add_cards(slide, cards, top, pal=None):
    """KPI/finding card row at `top`. KPI cards: 20pt bold value +
    11pt caps label; finding cards: 12pt text. Left accent bar in
    palette order (cyan/blue/teal/amber); finding cards use teal.
    Returns the y below the cards."""
    n = len(cards)
    gap = _PRO_CARD_GAP
    w = (_PRO_BODY_W - gap * (n - 1)) / n
    for k, (value, label, is_finding) in enumerate(cards):
        left = _PRO_MARGIN + k * (w + gap)
        if pal:
            _bars = [pal["accent"], pal["accent2"], pal["accent3"], pal["accent5"]]
            bar = pal["accent3"] if is_finding else _bars[k % len(_bars)]
        else:
            bar = _PPTX_TEAL if is_finding else _PRO_CARD_BAR[k % len(_PRO_CARD_BAR)]
        _pptx_rect(slide, left, top, w, _PRO_CARD_H, fill_hex=(pal["card"] if pal else _PPTX_BG),
                   shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _pptx_rect(slide, left, top, Inches(0.07), _PRO_CARD_H, fill_hex=bar)
        if is_finding:
            _pro_textbox(slide, left + Inches(0.18), top + Inches(0.12),
                         w - Inches(0.30), _PRO_CARD_H - Inches(0.24),
                         [(value, 12, False, (pal["card_text"] if pal else _PPTX_TEXT), False, PP_ALIGN.LEFT)])
        else:
            _pro_textbox(slide, left + Inches(0.18), top + Inches(0.12),
                         w - Inches(0.30), Inches(0.55),
                         [(value, 20, True, (pal["title"] if pal else _PPTX_NAVY), False, PP_ALIGN.LEFT)])
            if label:
                _pro_textbox(slide, left + Inches(0.18), top + Inches(0.72),
                             w - Inches(0.30), Inches(0.35),
                             [(label.upper(), 11, True, (pal["card_label"] if pal else _PPTX_CARD_LABEL),
                               False, PP_ALIGN.LEFT)])
    return top + _PRO_CARD_H + Inches(0.15)


def _pro_set_cell_border(cell, color="E2E8F0", width_pt=0.75):
    """Hairline bottom border on a table cell (python-pptx has no
    border API — this edits the a:tcPr XML directly). The lnB element
    is inserted first in tcPr so it precedes the fill element, per
    the DrawingML schema order."""
    tcPr = cell._tc.get_or_add_tcPr()
    for _el in tcPr.findall(qn("a:lnB")):
        tcPr.remove(_el)
    ln = tcPr.makeelement(qn("a:lnB"), {"w": str(int(width_pt * 12700)),
                                        "cap": "flat", "cmpd": "sng",
                                        "algn": "ctr"})
    fill = ln.makeelement(qn("a:solidFill"), {})
    clr = fill.makeelement(qn("a:srgbClr"), {"val": color})
    fill.append(clr)
    ln.append(fill)
    tcPr.insert(0, ln)


def _pro_add_table(slide, left, top, width, header, rows, first_col_frac=0.55, pal=None):
    """Full-width styled table: navy header (12pt bold white, 0.48in),
    12pt body rows (0.38in min), alternating fills, hairline bottom
    border on every cell. Returns the table height in inches."""
    nrows, ncols = len(rows) + 1, len(header)
    shape = slide.shapes.add_table(nrows, ncols, left, top, width,
                                   _PRO_TABLE_ROW_H * nrows)
    table = shape.table
    table.first_row = False
    table.horz_banding = False
    first_w = width * first_col_frac
    rest_w = (width - first_w) / max(ncols - 1, 1)
    table.columns[0].width = int(first_w)
    for j in range(1, ncols):
        table.columns[j].width = int(rest_w)
    table.rows[0].height = _PRO_TABLE_HEADER_H
    for i in range(1, nrows):
        table.rows[i].height = _PRO_TABLE_ROW_H
    for j, h in enumerate(header):
        cell = table.cell(0, j)
        cell.text = str(h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(pal["title_bg"] if pal else _PPTX_NAVY)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.text_frame.word_wrap = True
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            for r in p.runs:
                r.font.name = _PRO_FONT
                r.font.size = Pt(12)
                r.font.bold = True
                r.font.color.rgb = RGBColor.from_string(_PPTX_WHITE)
        _pro_set_cell_border(cell)
    for i, row in enumerate(rows):
        fill = (pal["row_even"] if i % 2 == 0 else pal["row_odd"]) if pal else (_PPTX_WHITE if i % 2 == 0 else _PPTX_BG)
        for j, val in enumerate(row):
            cell = table.cell(i + 1, j)
            cell.text = str(val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                for r in p.runs:
                    r.font.name = _PRO_FONT
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor.from_string(pal["table_text"] if pal else _PPTX_TEXT)
            _pro_set_cell_border(cell)
    return (_PRO_TABLE_HEADER_H + _PRO_TABLE_ROW_H * len(rows)) / 914400


def _pro_chart_data(value_table):
    """A value-table group -> (kind, cats, vals) for a native chart,
    or None. Only the project's own parsed numbers: categories are
    the answer labels, values are the parsed percentages. Pie when
    the shares sum to ~100% (2-5 slices); otherwise a bar chart.
    More than 8 categories is too crowded to chart — table only."""
    _hdr, rows, _used = value_table
    if len(rows) < 2 or len(rows) > 8:
        return None
    try:
        vals = [float(r[2].rstrip("%")) for r in rows]
    except (ValueError, IndexError):
        return None
    cats = [str(r[0]) for r in rows]
    total = sum(vals)
    if 2 <= len(rows) <= 5 and 99.0 <= total <= 101.0:
        kind = "pie"
        cats = [c[:31] + "…" if len(c) > 32 else c for c in cats]
    else:
        kind = "bar"
        cats = [c[:27] + "…" if len(c) > 28 else c for c in cats]
    return kind, cats, vals


def _pro_add_chart(slide, kind, cats, vals, pal=None):
    """Native chart frame at (0.50, 2.00, 12.33, 4.60) per spec §5:
    single-series bars in brand blue with data labels and a hidden
    value axis, no legend, no in-chart title; pie with a right legend
    and palette-ordered slices."""
    data = CategoryChartData()
    data.categories = cats
    data.add_series("Share", vals)
    chart_type = (XL_CHART_TYPE.PIE if kind == "pie"
                  else XL_CHART_TYPE.COLUMN_CLUSTERED)
    gframe = slide.shapes.add_chart(chart_type, _PRO_MARGIN, _PRO_CHART_TOP,
                                    _PRO_BODY_W, _PRO_CHART_H, data)
    chart = gframe.chart
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.show_value = True
    dl.number_format = '0"%"'
    dl.number_format_is_linked = False
    dl.font.name = _PRO_FONT
    dl.font.bold = True
    # Chart text stays dark: the chart frame is white in every theme.
    dl.font.color.rgb = RGBColor.from_string(_PPTX_TEXT)
    if kind == "pie":
        dl.font.size = Pt(10)
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        chart.legend.font.name = _PRO_FONT
        chart.legend.font.size = Pt(10)
        _series = pal["chart_series"] if pal else _PRO_CHART_SERIES
        for _pt, _hex in zip(plot.series[0].points, _series):
            _pt.format.fill.solid()
            _pt.format.fill.fore_color.rgb = RGBColor.from_string(_hex)
    else:
        dl.font.size = Pt(11)
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        chart.has_legend = False
        plot.gap_width = 100
        ser = plot.series[0]
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = RGBColor.from_string(pal["chart_bar"] if pal else _PPTX_BLUE)
        va = chart.value_axis
        va.visible = False
        va.has_major_gridlines = False
        va.major_tick_mark = XL_TICK_MARK.NONE
        ca = chart.category_axis
        ca.has_major_gridlines = False
        ca.major_tick_mark = XL_TICK_MARK.OUTSIDE
        ca.tick_labels.font.name = _PRO_FONT
        ca.tick_labels.font.size = Pt(10)
        ca.tick_labels.font.color.rgb = RGBColor.from_string(_PPTX_TEXT)
    return gframe


def _pro_pick_insight(lines, table_idx, card_used):
    """The section's one-line takeaway for the insight line: the
    first body line that is a real sentence (longer than 25 chars,
    fits one 14pt line, not a heading, quote, or table line). The
    line is then shown ONLY as the insight line, not repeated in the
    body. Returns (insight_text, index) or ("", None)."""
    n_body = sum(1 for i in range(len(lines))
                 if i not in table_idx and i not in card_used)
    if n_body < 2:
        return "", None
    for i, line in enumerate(lines):
        if i in table_idx or i in card_used:
            continue
        s = line.strip()
        if len(s) <= 25 or len(s) > _PRO_BODY_CHARS_PER_LINE:
            continue
        if s.endswith(":") or s.startswith("> "):
            continue
        return s, i
    return "", None


def _pro_render_items(slide, items, top, pal=None):
    """Lay out text/quote items top-down from `top` (an EMU Length).
    Consecutive text lines share one textbox; each quote group is a
    callout card (light fill, teal left bar, 12pt italic)."""
    y = top
    run = []

    def _flush_run():
        nonlocal y, run
        if not run:
            return
        h_pt = sum(_pro_visual_lines(ln) * _pro_pitch_pt(_PRO_BODY_PT)
                   for ln in run)
        tb = _pro_textbox(slide, _PRO_MARGIN, y, _PRO_BODY_W,
                          Inches(h_pt / 72),
                          [(ln, _PRO_BODY_PT, False, (pal["body"] if pal else _PPTX_TEXT), False,
                            PP_ALIGN.LEFT) for ln in run])
        for _p in tb.text_frame.paragraphs:
            _p.space_before = Pt(0)
            _p.space_after = Pt(_PRO_BODY_SPACE_AFTER_PT)
            _p.line_spacing = _PRO_BODY_LINE_SPACING
        y = y + int(h_pt * 12700)
        run = []

    for _it in items:
        if _it[0] == "text":
            run.append(_it[1])
        else:
            _flush_run()
            _n = sum(_pro_visual_lines(ln, _PRO_QUOTE_CHARS_PER_LINE)
                     for ln in _it[1])
            _card_h = Inches(0.30 + 0.29 * _n)
            _pptx_rect(slide, _PRO_MARGIN, y, _PRO_BODY_W, _card_h,
                       fill_hex=(pal["card"] if pal else _PPTX_BG), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            _pptx_rect(slide, _PRO_MARGIN, y, Inches(0.07), _card_h,
                       fill_hex=(pal["accent3"] if pal else _PPTX_TEAL))
            _qtb = _pro_textbox(slide, _PRO_MARGIN + Inches(0.18),
                                y + Inches(0.15),
                                _PRO_BODY_W - Inches(0.36),
                                Inches(0.29 * _n),
                                [(ln, _PRO_QUOTE_PT, False, (pal["card_text"] if pal else _PPTX_TEXT), True,
                                  PP_ALIGN.LEFT) for ln in _it[1]])
            for _p in _qtb.text_frame.paragraphs:
                _p.space_before = Pt(0)
                _p.space_after = Pt(_PRO_BODY_SPACE_AFTER_PT)
                _p.line_spacing = _PRO_BODY_LINE_SPACING
            y = y + _card_h + Inches(0.15)
    _flush_run()
    return y


def _pro_analysis_to_pptx(analysis_text, title_text, out_path,
                          subtitle=None, footer=None, theme=None):
    """Professional template (v3.37): 16:9, left-aligned titles,
    kicker + insight line, KPI cards, native charts, full-width
    tables, quote callout cards, agenda / divider / closing slides.
    Content logic mirrors analysis_to_pptx (same sections, same
    order); only the visual layer differs.
    v4.04: theme colors come from _resolve_report_palette; with
    theme=None the legacy navy/cyan look is preserved."""
    _pal, _scheme = _resolve_report_palette("Professional", theme)
    prs = Presentation()
    prs.slide_width = _PRO_SW
    prs.slide_height = _PRO_SH
    blank = prs.slide_layouts[6]
    sections = parse_sections(analysis_text)
    page = 0  # non-title slides, for the page chip

    def _new_slide(dark=False):
        nonlocal page
        page += 1
        slide = prs.slides.add_slide(blank)
        _set_bg(slide, _pal["title_bg"] if dark else _pal["bg"])
        return slide, page

    # --- title slide: navy, cyan bar, 44pt title, 16pt subtitle ---
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, _pal["title_bg"])
    _pptx_rect(slide, _PRO_MARGIN, Inches(1.95), Inches(1.6), Inches(0.08),
               fill_hex=_pal["accent"])
    _pro_textbox(slide, _PRO_MARGIN, Inches(2.15), _PRO_BODY_W, Inches(1.6),
                 [(title_text, 44, True, _PPTX_WHITE, False, PP_ALIGN.LEFT)])
    _pro_textbox(slide, _PRO_MARGIN, Inches(4.0), _PRO_BODY_W, Inches(0.9),
                 [(subtitle or _PPTX_BRAND, 16, False, _pal["subtitle"],
                   False, PP_ALIGN.LEFT)])
    _pptx_rect(slide, Inches(0), Inches(7.38), _PRO_SW, Inches(0.12),
               fill_hex=_pal["accent3"])

    # --- agenda ---
    slide, _n = _new_slide()
    _pro_textbox(slide, _PRO_MARGIN, _PRO_TITLE_TOP, _PRO_BODY_W, Inches(0.72),
                 [("Agenda", 32, True, _pal["title"], False, PP_ALIGN.LEFT)])
    _pptx_rect(slide, _PRO_MARGIN, _PRO_RULE_TOP, Inches(1.2), Inches(0.05),
               fill_hex=_pal["accent"])
    _row_h = min(0.42, 4.95 / max(len(sections), 1))
    for _i, _sec in enumerate(sections, start=1):
        _y = _PRO_BODY_TOP + Inches(_row_h * (_i - 1))
        _pro_textbox(slide, _PRO_MARGIN, _y, Inches(0.5), Inches(_row_h),
                     [(f"{_i}", 14, True, _pal["accent"], False, PP_ALIGN.LEFT)])
        _pro_textbox(slide, _PRO_MARGIN + Inches(0.6), _y, Inches(7.5),
                     Inches(_row_h),
                     [(_sec["title"], 14, False, _pal["body"], False,
                       PP_ALIGN.LEFT)])
    _pro_footer(slide, _n, footer, pal=_pal)

    # --- sections ---
    for si, section in enumerate(sections, start=1):
        lines = section["lines"]
        is_exec = "executive summary" in section["title"].lower()
        is_xtab = section["title"].lower().startswith("cross-tab")
        table_kind, table_info, table_idx = None, None, set()
        if is_xtab:
            _ct = _pptx_crosstab_table(lines)
            if _ct and len(_ct[1]) <= 10:
                table_kind, table_info = "xtab", _ct
                table_idx = set(range(len(lines)))
        else:
            _vt = _pptx_value_table(lines)
            if _vt and len(_vt[1]) <= 10:
                table_kind, table_info = "value", _vt
                table_idx = set(_vt[2])
        cards, card_used = (_pptx_kpi_cards(lines, max_cards=4)
                            if is_exec else ([], set()))
        insight, insight_idx = _pro_pick_insight(lines, table_idx, card_used)
        indexed = []
        for i, line in enumerate(lines):
            if i == insight_idx or i in card_used or i in table_idx:
                continue
            if line.startswith("> "):
                if indexed and indexed[-1][1][0] == "quote":
                    indexed[-1][1][1].append(line[2:])
                else:
                    indexed.append((i, ("quote", [line[2:]])))
            else:
                indexed.append((i, ("text", line)))
        if table_idx:
            _ga, _gb = min(table_idx), max(table_idx)
            before = [it for idx, it in indexed if idx < _ga]
            after = [it for idx, it in indexed if idx > _gb]
        else:
            before, after = [it for _idx, it in indexed], []
        part = 0  # per-section slide counter for "(continued N)"

        def _content_slide():
            nonlocal part
            part += 1
            slide, _n = _new_slide()
            _title = section["title"] if part == 1 \
                else f"{section['title']} (continued {part})"
            _pro_header(slide, f"SECTION {si:02d}", _title, insight, _n,
                        footer, pal=_pal)
            return slide, _n

        # Divider before every section except the Executive Summary.
        if not is_exec:
            slide, _n = _new_slide(dark=True)
            _pro_textbox(slide, _PRO_MARGIN, Inches(2.20), _PRO_BODY_W,
                         Inches(1.0),
                         [(f"{si:02d}", 48, True, _pal["accent"], False,
                           PP_ALIGN.LEFT)])
            _pro_textbox(slide, _PRO_MARGIN, Inches(3.00), _PRO_BODY_W,
                         Inches(0.8),
                         [(section["title"], 32, True, _PPTX_WHITE, False,
                           PP_ALIGN.LEFT)])
            _pptx_rect(slide, _PRO_MARGIN, Inches(3.90), Inches(1.2),
                       Inches(0.05), fill_hex=_pal["accent"])
            _pro_footer(slide, _n, footer, dark=True, pal=_pal)
        # Text slides for the lines before the table group.
        budget = _PRO_BODY_BUDGET_PT
        if is_exec and cards:
            budget -= (_PRO_CARD_H + Inches(0.15)) / 12700
        chunks = _pro_chunk_items(before, budget)
        if not chunks and cards:
            chunks = [[]]
        for _ci, chunk in enumerate(chunks):
            slide, _n = _content_slide()
            _y = _PRO_BODY_TOP
            if is_exec and _ci == 0 and cards:
                _y = _pro_add_cards(slide, cards, _PRO_BODY_TOP, pal=_pal)
            _pro_render_items(slide, chunk, _y, pal=_pal)
        # Chart + table slides for the table group.
        if table_info:
            _hdr, _rows, _used = table_info
            if table_kind == "value":
                _chart = _pro_chart_data(table_info)
                if _chart:
                    slide, _n = _content_slide()
                    _pro_add_chart(slide, _chart[0], _chart[1], _chart[2], pal=_pal)
                    _pro_textbox(slide, _PRO_MARGIN,
                                 _PRO_CHART_TOP + _PRO_CHART_H + Inches(0.10),
                                 _PRO_BODY_W, Inches(0.25),
                                 [(_pro_source_line(footer), 9, False,
                                   _pal["muted"], False, PP_ALIGN.LEFT)])
            slide, _n = _content_slide()
            _frac = 0.55 if table_kind == "value" else 0.30
            _th = _pro_add_table(slide, _PRO_MARGIN, _PRO_BODY_TOP,
                                 _PRO_BODY_W, _hdr, _rows, _frac, pal=_pal)
            _pro_textbox(slide, _PRO_MARGIN,
                         _PRO_BODY_TOP + Inches(_th + 0.10),
                         _PRO_BODY_W, Inches(0.25),
                         [(_pro_source_line(footer), 9, False, _pal["muted"],
                           False, PP_ALIGN.LEFT)])
        # Text slides for the lines after the table group.
        for chunk in _pro_chunk_items(after, _PRO_BODY_BUDGET_PT):
            slide, _n = _content_slide()
            _pro_render_items(slide, chunk, _PRO_BODY_TOP, pal=_pal)

    # --- closing slide ---
    slide, _n = _new_slide(dark=True)
    _pro_textbox(slide, Inches(0.67), Inches(2.66), Inches(12.16), Inches(0.8),
                 [("Thank You", 33, True, _PPTX_WHITE, False, PP_ALIGN.LEFT)])
    _pro_textbox(slide, Inches(0.67), Inches(3.21), Inches(12.16), Inches(0.5),
                 [(subtitle or _PPTX_BRAND, 15, False, _pal["subtitle"],
                   False, PP_ALIGN.LEFT)])
    _pptx_rect(slide, Inches(0.64), Inches(3.91), Inches(12.00), Inches(0.05),
               fill_hex=_pal["accent"])
    _pro_textbox(slide, Inches(0.67), Inches(4.10), Inches(12.16), Inches(0.5),
                 [(_PPTX_BRAND, 14, True, _PPTX_WHITE, False, PP_ALIGN.LEFT)])
    _pro_footer(slide, _n, footer, dark=True, pal=_pal)
    prs.save(out_path)
    return out_path


def _pptx_apply_theme_scheme(out_path, theme_name):
    """Rewrite the PPTX theme color scheme (ppt/theme/theme1.xml
    <a:clrScheme>) with the theme's colors, so PowerPoint's Design >
    Colors shows the theme and the owner can switch/recolor in
    PowerPoint itself. python-pptx has no API for the theme scheme,
    so this edits the theme XML inside the .pptx zip directly.
    Returns True when the scheme was written, False otherwise (the
    file is left untouched)."""
    th = REPORT_THEMES.get(theme_name, REPORT_THEMES[REPORT_THEME_DEFAULT])
    scheme = [
        ("dk1", th["tx1"]), ("lt1", th["bg1"]),
        ("dk2", th["tx2"]), ("lt2", th["bg2"]),
        ("accent1", th["accent1"]), ("accent2", th["accent2"]),
        ("accent3", th["accent3"]), ("accent4", th["accent4"]),
        ("accent5", th["accent5"]), ("accent6", th["accent6"]),
        ("hlink", th["accent1"]), ("folHlink", th["accent3"]),
    ]
    try:
        from lxml import etree
        import zipfile
        import shutil
        import tempfile
        import os
        _ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        _tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
        _tmp.close()
        try:
            with zipfile.ZipFile(out_path) as _zin, \
                    zipfile.ZipFile(_tmp.name, "w", zipfile.ZIP_DEFLATED) as _zout:
                if "ppt/theme/theme1.xml" not in _zin.namelist():
                    return False
                for _item in _zin.infolist():
                    _data = _zin.read(_item.filename)
                    if _item.filename == "ppt/theme/theme1.xml":
                        _root = etree.fromstring(_data)
                        _clr = _root.find(f".//{{{_ns}}}clrScheme")
                        if _clr is None:
                            return False
                        _clr.set("name", theme_name if theme_name in REPORT_THEMES else REPORT_THEME_DEFAULT)
                        for _name, _hexv in scheme:
                            _el = _clr.find(f"{{{_ns}}}{_name}")
                            if _el is None:
                                continue
                            _srgb = _el.find(f"{{{_ns}}}srgbClr")
                            if _srgb is None:
                                for _c in _el.findall(f"{{{_ns}}}sysClr"):
                                    _el.remove(_c)
                                _srgb = etree.SubElement(_el, f"{{{_ns}}}srgbClr")
                            _srgb.set("val", _hexv.upper())
                        _data = etree.tostring(_root, xml_declaration=True,
                                               encoding="UTF-8", standalone=True)
                    _zout.writestr(_item, _data)
            shutil.move(_tmp.name, out_path)
            return True
        except Exception:
            try:
                os.unlink(_tmp.name)
            except Exception:
                pass
            return False
    except Exception:
        return False


def analysis_to_pptx(analysis_text, title_text, out_path, template="Business Clean",
                    subtitle=None, footer=None, theme=None):
    """PPTX export — the main report deliverable (his rule: reports are
    mostly PowerPoint). v3.35 adds the visual layer: navy title slide
    with a cyan accent bar, an accent rule under every content title,
    KPI cards on the Executive Summary, styled tables for value /
    cross-tab groups, and a footer with the slide number on every
    content slide. CONTENT logic is unchanged: same sections, same
    order, same file names/paths. v3.36 fit fix: body text is 16pt with
    1.15 line spacing (the placeholder's inherited 32pt overflowed
    long sections) and the split now budgets wrapped visual lines
    against the real body-box height, so text always ends above the
    footer. subtitle goes on
    the title slide (client + month); footer (e.g. 'Base: N=82' for
    Quant reports) is printed in the footer of every content slide, so
    the N base is stated on every slide. v3.37 adds the Professional
    template (16:9, left titles, kicker + insight line, native charts,
    agenda/divider/closing) as a parallel renderer — Business Clean's
    code path below is untouched."""
    if template == "Professional":
        _pro_analysis_to_pptx(analysis_text, title_text, out_path,
                              subtitle=subtitle, footer=footer, theme=theme)
        _pal, _scheme = _resolve_report_palette(template, theme)
        _pptx_apply_theme_scheme(out_path, _scheme)
        return out_path
    # v4.04: the theme owns all colors; with theme=None the legacy
    # TEMPLATES colors are used (see _resolve_report_palette).
    _pal, _scheme = _resolve_report_palette(template, theme)
    t = _pal
    dark = _pal["dark"]
    prs = Presentation()
    # --- title slide: navy background, white title, cyan accent bar ---
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    _set_bg(slide, _pal["title_bg"])
    _pptx_rect(slide, _PPTX_MARGIN, Inches(1.95), Inches(1.6), Inches(0.08),
               fill_hex=_pal["accent"])
    _title = slide.shapes.title
    _title.left = _PPTX_MARGIN
    _title.top = Inches(2.15)
    _title.width = _PPTX_BODY_W
    _title.height = Inches(1.6)
    _title.text = title_text
    for _p in _title.text_frame.paragraphs:
        _p.alignment = PP_ALIGN.LEFT
        for _r in _p.runs:
            _r.font.size = Pt(40)
            _r.font.bold = True
            _r.font.color.rgb = RGBColor.from_string(_PPTX_WHITE)
    _sub = slide.placeholders[1]
    _sub.left = _PPTX_MARGIN
    _sub.top = Inches(4.0)
    _sub.width = _PPTX_BODY_W
    _sub.height = Inches(0.9)
    _sub.text = subtitle or _PPTX_BRAND
    for _p in _sub.text_frame.paragraphs:
        for _r in _p.runs:
            _r.font.size = Pt(14)
            _r.font.color.rgb = RGBColor.from_string(_pal["subtitle"])
    _pptx_rect(slide, Inches(0), Inches(7.38), _PPTX_SW, Inches(0.12),
               fill_hex=_pal["accent3"])
    # --- content slides ---
    content = []  # (slide, dark) for the footer pass
    for section in parse_sections(analysis_text):
        lines = section["lines"]
        is_exec = "executive summary" in section["title"].lower()
        is_xtab = section["title"].lower().startswith("cross-tab")
        table_info, keep = None, []
        if is_xtab:
            _ct = _pptx_crosstab_table(lines)
            if _ct and len(_ct[1]) <= 10:
                table_info = _ct
                keep = [(0, len(lines) - 1)]
        else:
            _vt = _pptx_value_table(lines)
            if _vt and len(_vt[1]) <= 10:
                table_info = _vt
                _idx = sorted(_vt[2])
                keep = [(_idx[0], _idx[-1])]
        cards, card_used = _pptx_kpi_cards(lines) if is_exec else ([], set())
        # v3.36 fit budget: visual lines that fit in the body box that
        # remains after the cards row and/or the styled table are
        # reserved. Conservative — later chunks of the same section
        # reuse the first chunk's budget, so they can only under-fill.
        _avail_top = _PPTX_BODY_TOP
        if is_exec and cards:
            _avail_top += _PPTX_CARD_H + Inches(0.15)
        if table_info and not (is_exec and cards):
            _avail_top += (_PPTX_TABLE_ROW_H * (len(table_info[1]) + 1)
                           + Inches(0.15))
        _limit = _pptx_max_visual_lines(
            (_PPTX_BODY_BOTTOM - _avail_top) / 914400)
        chunks = _pptx_chunk_lines(lines, keep, limit=_limit)
        for part_index, chunk in enumerate(chunks, start=1):
            chunk_lines = [ln for _i, ln in chunk]
            chunk_idx = {_i for _i, _ln in chunk}
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            _set_bg(slide, t["bg"])
            content.append((slide, dark))
            _title = slide.shapes.title
            _title.left = _PPTX_MARGIN
            _title.top = _PPTX_TITLE_TOP
            _title.width = _PPTX_BODY_W
            _title.height = Inches(0.85)
            _title.text = section["title"] if part_index == 1 else f"{section['title']} (continued {part_index})"
            for _p in _title.text_frame.paragraphs:
                for _r in _p.runs:
                    _r.font.size = Pt(28)
                    _r.font.bold = True
                    _r.font.color.rgb = RGBColor.from_string(t["title"])
            _pptx_rect(slide, _PPTX_MARGIN, _PPTX_RULE_TOP, Inches(1.2),
                       Inches(0.05), fill_hex=_pal["accent"])
            body_top = _PPTX_BODY_TOP
            body_lines = chunk_lines
            # KPI / finding cards on the first Executive Summary slide.
            _has_cards = bool(is_exec and part_index == 1 and cards)
            if _has_cards:
                body_top = _pptx_add_cards(slide, cards, dark, _pal)
                if card_used:
                    body_lines = [ln for _i, ln in chunk if _i not in card_used]
            # Styled table for a complete value / cross-tab group in this chunk.
            table = None
            if table_info and not _has_cards:
                _hdr, _rows, _used = table_info
                if _used and _used.issubset(chunk_idx):
                    _rest = [ln for _i, ln in chunk if _i not in _used]
                    if len(_rows) <= 10 and len(_rest) <= 5:
                        table = (_hdr, _rows)
                        body_lines = _rest
            if table is not None:
                _hdr, _rows = table
                _pptx_add_table(slide, _PPTX_MARGIN, body_top, _PPTX_BODY_W,
                                _hdr, _rows, _pal)
                body_top = body_top + _PPTX_TABLE_ROW_H * (len(_rows) + 1) + Inches(0.15)
            if body_lines:
                _pptx_fill_body(slide, body_lines, body_top,
                                _PPTX_BODY_BOTTOM - body_top, t["body"], _pal["accent3"])
            else:
                _ph = slide.placeholders[1]
                _ph.left = _PPTX_MARGIN
                _ph.top = body_top
                _ph.width = _PPTX_BODY_W
                _ph.height = _PPTX_BODY_BOTTOM - body_top
                _ph.text_frame.clear()
    # --- footers with page numbers (content slides only) ---
    total = len(content)
    for _n, (_s, _dark) in enumerate(content, start=1):
        _pptx_add_footer(_s, _n, total, footer, _dark, _pal)
    prs.save(out_path)
    _pptx_apply_theme_scheme(out_path, _scheme)
    return out_path


def analysis_to_docx(analysis_text, title_text, out_path):
    # office33 (blocker 4): markdown stripped + Myanmar font via
    # rf_persona_report; old renderer below stays as fallback.
    if rfpr is not None:
        try:
            return rfpr.analysis_to_docx_clean(analysis_text, title_text, out_path)
        except Exception:
            pass
    doc = Document()
    doc.add_heading(title_text, level=0)
    doc.add_paragraph("Market Research AI — ResearchFlow")
    for section in parse_sections(analysis_text):
        heading = doc.add_heading(section["title"], level=1)
        for run in heading.runs:
            run.font.color.rgb = DocxRGBColor(0x00, 0x70, 0xC0)
        for line in section["lines"]:
            doc.add_paragraph(line)
    doc.save(out_path)
    return out_path


# --- Professional Reporting (v3.28, Phase 3 Report Quality) ---
# NO SAMPLE CONTENT RULE (user, 2026-11-17): the real project samples he
# shared are REFERENCE DATA for the website's STRUCTURE only — their format,
# section shapes, tables, and ordering. NO sample content may appear in this
# app: no findings, quotes, prices, dates, venues, client names, contacts,
# interviewer names, product codes, brand lists, township lists, MMK bands,
# or respondent data — not as defaults, not as placeholders, not as examples,
# not in help text, not in prompts. Every value below comes from the
# project's OWN brief.json / design.json / saved analysis, or from text the
# user writes on the page. New sections start EMPTY for a new project.


def _exec_summary_sections(stem, analysis_text):
    """Executive Summary for a report export. Returns (sections, source):
    'topline' — from the saved <stem>_topline.txt (Reports page 'Create
    executive summary'); 'key_findings' — from the analysis's own Key
    Findings section (first 5 lines); None — no summary available. The
    ORIGINAL analysis file is never changed — the summary is prepended only
    in the exported file."""
    topline_path = ANALYSIS_DIR / f"{stem}_topline.txt"
    if topline_path.exists():
        try:
            ttext = topline_path.read_text(encoding="utf-8", errors="replace")
            if looks_like_html(ttext):
                ttext = html_to_text(ttext)
            lines = []
            for sec in parse_sections(ttext):
                lines.extend(sec["lines"])
            if lines:
                return [{"title": "Executive Summary", "lines": lines}], "topline"
        except Exception:
            pass
    for sec in parse_sections(analysis_text):
        if "key finding" in sec["title"].lower() and sec["lines"]:
            return [{"title": "Executive Summary", "lines": sec["lines"][:5]}], "key_findings"
    return [], None


def _summary_key_findings(analysis_text, stem):
    """Key Findings lines for the v3.39 Summary report: the analysis's own
    Key Findings section first; else the saved <stem>_topline.txt; else [].
    Nothing is invented — when neither source exists the section is left
    out of the summary."""
    for sec in parse_sections(analysis_text):
        if "key finding" in sec["title"].lower() and sec["lines"]:
            return list(sec["lines"])
    topline_path = ANALYSIS_DIR / f"{stem}_topline.txt"
    if topline_path.exists():
        try:
            ttext = topline_path.read_text(encoding="utf-8", errors="replace")
            if looks_like_html(ttext):
                ttext = html_to_text(ttext)
            tlines = []
            for sec in parse_sections(ttext):
                tlines.extend(sec["lines"])
            return tlines
        except Exception:
            return []
    return []


def _summary_conclusion(analysis_text):
    """Conclusion lines for the v3.39 Summary report, only when the
    analysis has a Conclusion section; else [] (section omitted)."""
    for sec in parse_sections(analysis_text):
        if "conclusion" in sec["title"].lower() and sec["lines"]:
            return list(sec["lines"])
    return []


def _build_summary_text(brief, analysis_text, stem, source_name):
    """Compose the v3.39 Summary report text — deterministic, NO AI call.
    Order: client name (from the brief, if present) + export date
    (preamble), Research Objectives (from the brief), Key Findings (from
    the analysis's Key Findings section, else the saved topline, else
    omitted), Conclusion (only when the analysis has one), and a footer
    line naming the source analysis file. A section with no source is
    left out — never invented. The text is in parse_sections format, so
    the existing analysis_to_docx() renders it."""
    lines = []
    if (brief or {}).get("client_name"):
        lines.append(f"Client: {brief['client_name']}")
    lines.append(f"Export date: {datetime.date.today().isoformat()}")
    lines.append("")
    if (brief or {}).get("objectives"):
        lines.append("## Research Objectives")
        for _ol in str(brief["objectives"]).splitlines():
            if _ol.strip():
                lines.append(_ol.strip())
        lines.append("")
    _kf = _summary_key_findings(analysis_text, stem)
    if _kf:
        lines.append("## Key Findings")
        lines.extend(_kf)
        lines.append("")
    _con = _summary_conclusion(analysis_text)
    if _con:
        lines.append("## Conclusion")
        lines.extend(_con)
        lines.append("")
    lines.append(f"Source analysis: {source_name}")
    return "\n".join(lines)


def _topline_source(analysis_text, stem):
    """Headline-findings source for the v3.40 Topline report. Returns
    (lines, source) in this priority: (a) 'topline' — the saved
    <stem>_topline.txt (Reports page 'Create executive summary'); (b)
    'existing' — the analysis's own Executive Summary section; (c)
    'key_findings' — the analysis's Key Findings section. ([], None)
    when none of those exist — the caller then shows 'create the
    topline first' instead of exporting. Nothing is invented."""
    topline_path = ANALYSIS_DIR / f"{stem}_topline.txt"
    if topline_path.exists():
        try:
            ttext = topline_path.read_text(encoding="utf-8", errors="replace")
            if looks_like_html(ttext):
                ttext = html_to_text(ttext)
            tlines = []
            for sec in parse_sections(ttext):
                tlines.extend(sec["lines"])
            if tlines:
                return tlines, "topline"
        except Exception:
            pass
    for sec in parse_sections(analysis_text):
        if "executive summary" in sec["title"].lower() and sec["lines"]:
            return list(sec["lines"]), "existing"
    for sec in parse_sections(analysis_text):
        if "key finding" in sec["title"].lower() and sec["lines"]:
            return list(sec["lines"]), "key_findings"
    return [], None


def _build_topline_text(brief, analysis_text, stem, source_name):
    """Compose the v3.40 Topline report text — deterministic, NO AI call.
    Order: client name (from the brief, if present) + export date
    (preamble), Executive Summary / headline findings (from
    _topline_source: saved topline first, then the analysis's Executive
    Summary section, then its Key Findings), Key numbers (a survey-base
    line ONLY when the project has quant data — N from the saved quant
    summaries, never invented), and a footer line naming the source
    analysis file. The text is in parse_sections format, so the existing
    analysis_to_docx() renders it."""
    lines = []
    if (brief or {}).get("client_name"):
        lines.append(f"Client: {brief['client_name']}")
    lines.append(f"Export date: {datetime.date.today().isoformat()}")
    lines.append("")
    _tl, _src = _topline_source(analysis_text, stem)
    if _tl:
        lines.append("## Executive Summary")
        lines.extend(_tl)
        lines.append("")
    _qn = _quant_total_n(_load_quant_texts())
    if _qn is not None:
        lines.append("## Key numbers")
        lines.append(f"Survey base: N={_qn}")
        lines.append("")
    lines.append(f"Source analysis: {source_name}")
    return "\n".join(lines)


def _data_only_files():
    """Raw-data files for the v3.43 Data only report: the survey
    responses CSV (notes/responses.csv), the saved quant summary files
    (analysis/quant_*.txt, interpretation files excluded — those are
    analysis, not data), and the cleaned transcript files (the
    transcripts folder, via get_transcript_files()). Returns a list of
    (zip_name, path) in deterministic order: responses first, then quant
    files, then transcripts. [] when the project has no raw data."""
    out = []
    _resp = NOTES_DIR / FW_RESPONSES_FILE
    if _resp.exists():
        out.append((_resp.name, _resp))
    for _f in sorted(ANALYSIS_DIR.glob("quant_*.txt"), key=lambda f: f.name):
        if _f.name.endswith("_interpretation.txt"):
            continue
        out.append((_f.name, _f))
    for _f in get_transcript_files():
        out.append((_f.name, _f))
    return out


def _write_data_zip(out_path):
    """Write the v3.43 Data only ZIP: raw data files only, NO analysis
    or report text. Returns the list of file names written. [] when
    there is nothing to write."""
    import zipfile
    _files = _data_only_files()
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as _zf:
        for _name, _path in _files:
            _zf.write(_path, arcname=_name)
    return [n for n, _p in _files]


def _tabulation_crosstab_lines():
    """Cross-tab lines saved in the quant summaries (the Quant page
    writes a '## Cross-tab' section with the question pair + the
    crosstab table as text). Returns (lines, source_name); ([], None)
    when no saved cross-tab exists. Lines are used verbatim — never
    recomputed or invented."""
    for _name, _text in _load_quant_texts():
        for _sec in parse_sections(_text):
            if _sec["title"].strip().lower() == "cross-tab" and _sec["lines"]:
                return list(_sec["lines"]), _name
    return [], None


def _build_tabulation_xlsx(out_path):
    """Build the v3.44 Tabulation workbook from the saved quant
    summaries — one table per question (Value / Count / % rows, then
    Mean, Top-Box and Base (N) when the saved data has them), plus a
    Cross-tab sheet when the saved data has one. Returns
    (out_path, n_questions, has_crosstab); (None, error, False) when
    openpyxl is missing. Deterministic, NO AI call; every number comes
    from the saved quant summaries."""
    try:
        import openpyxl
    except ImportError:
        return None, "openpyxl is not installed — run this in PowerShell: .\\.venv\\Scripts\\python.exe -m pip install openpyxl", False
    _stats = _quant_question_stats(_load_quant_texts())
    _wb = openpyxl.Workbook()
    _ws = _wb.active
    _ws.title = "Tabulation"
    for _st in _stats:
        _ws.append([_st["question"]])
        _ws.append(["Value", "Count", "%"])
        for _val, _cnt in _st["counts"].items():
            _ws.append([_val, _cnt, _st["percents"].get(_val)])
        if _st["mean"] is not None:
            _ws.append(["Mean", _st["mean"], ""])
        if _st["top_box"] is not None:
            _ws.append(["Top-Box (4-5) %", _st["top_box"], ""])
        _ws.append(["Base (N)", _st["n"], ""])
        _ws.append([])
    _xt_lines, _xt_src = _tabulation_crosstab_lines()
    if _xt_lines:
        _xc = _wb.create_sheet("Cross-tab")
        _xc.append([f"Cross-tab — {_xt_src}"])
        for _line in _xt_lines:
            _xc.append([_line])
    _wb.save(out_path)
    return out_path, len(_stats), bool(_xt_lines)


def _build_transcripts_text():
    """Compose the v3.45 Transcripts report text — deterministic, NO AI
    call. Each cleaned transcript (the merged full files + single-chunk
    files, via get_full_transcripts()) becomes one section headed by
    its source filename. Unmerged multi-chunk groups are NOT included
    (they have no single cleaned text yet). Returns (text, [names]);
    ("", []) when the project has no transcripts. The text is in
    parse_sections format, so the existing analysis_to_docx() renders
    it."""
    _fulls, _pending = get_full_transcripts()
    if not _fulls:
        return "", []
    _lines = []
    _names = []
    for _f in _fulls:
        try:
            _text = _f.read_text(encoding="utf-8", errors="replace")
        except Exception:
            continue
        _names.append(_f.name)
        _lines.append(f"## {_f.name}")
        _lines.extend(_text.splitlines())
        _lines.append("")
    if not _names:
        return "", []
    return "\n".join(_lines), _names


def _report_text_with_summary(analysis_text, stem, fallback_text=None):
    """Compose the export text: an Executive Summary section first, then the
    full analysis. Returns (text, source). When the analysis already has an
    Executive Summary section, nothing is prepended (source 'existing').
    fallback_text (the ORIGINAL analysis, when analysis_text is an assembled
    report) is where the Key Findings fallback looks — the assembled text
    may not have a Key Findings section any more."""
    if any("executive summary" in s["title"].lower() for s in parse_sections(analysis_text)):
        return str(analysis_text or ""), "existing"
    summary, source = _exec_summary_sections(stem, fallback_text if fallback_text is not None else analysis_text)
    if not summary:
        return str(analysis_text or ""), None
    parts = []
    for sec in summary:
        parts.append(f"## {sec['title']}")
        for line in sec["lines"]:
            parts.append(line if line.startswith("> ") else f"- {line}")
        parts.append("")
    parts.append(str(analysis_text or "").strip())
    return "\n".join(parts), source


_NON_EN_RE = re.compile(r"[\u1000-\u109F\u0400-\u04FF\u4E00-\u9FFF\u3040-\u30FF\u0600-\u06FF\u0E00-\u0E7F]")


def report_english_check(text):
    """Lines containing non-Latin script (Myanmar, Cyrillic, CJK, Arabic,
    Thai). Reports are English-only — typographic punctuation (—, –, “ ”)
    is fine and is NOT flagged. Returns [(line_no, line)]."""
    out = []
    for i, line in enumerate(str(text or "").splitlines(), start=1):
        if _NON_EN_RE.search(line):
            out.append((i, line.strip()[:160]))
    return out


def report_evidence_warnings(analysis_text):
    """Run the v3.27 verifier on the ORIGINAL analysis text (not the
    summary-prepended export, so findings are not double-counted). Returns
    (unverified_rows, total, note). note is set when there are no
    transcripts in the project to check against."""
    full_files, _pending = get_full_transcripts()
    if not full_files:
        return [], 0, "No transcripts in this project to check against"
    ttexts = {f.name: f.read_text(encoding="utf-8", errors="replace") for f in full_files}
    results, score = verify_analysis(analysis_text, ttexts)
    unverified = [r for r in results if r["status"] != "VERIFIED"]
    return unverified, len(results), ""


# Report structure template (v3.28, Phase 3 Report Quality): the section
# order of the house Qual report, from the sample report's structure —
# Agenda → Goal → Segment Introduction → Competitive Landscape & Strategy →
# Targeting Strategy → Summary of Segments' Insight → Deep Dive per segment
# → Winning Menu → Action Plan. _assemble_report() reorders the project's
# OWN analysis/brief/design/insights data into this shape for the PPTX/DOCX
# exports; report_template_coverage() shows which sections have source
# data and which are left out. NOTHING is invented: a template section with
# no source data is omitted from the export and listed as missing.
# What the template does NOT do (honest limit): the sample's strategic
# synthesis, archetype framing, images, and visual layout are the user's
# craft — the exporter produces the STRUCTURE with the project's real
# findings; he refines the synthesis/design in Google Docs/PowerPoint.
REPORT_TEMPLATE_SECTIONS = ["Agenda", "Goal", "Segment Introduction",
                            "Competitive Landscape & Strategy",
                            "Targeting Strategy",
                            "Summary of Segments' Insight",
                            "Deep Dive per segment", "Winning Menu",
                            "Action Plan"]

# Keyword buckets for deep-dive lines (heuristic — the exporter groups the
# project's OWN lines; it never writes new findings). Quote lines default
# to Motivations; anything else unmatched is Findings.
def _has_word(text, word):
    """Word match with a boundary at the START of the word, so 'action'
    matches 'Actions' but NOT 'satisfaction', and 'want' matches 'wanted'.
    Plain substring matching misfiled 'Satisfaction' sections under
    Action Plan (v3.28 fix)."""
    return re.search(r"\b" + re.escape(word), text or "") is not None


_DIVE_BUCKETS = [
    ("Occasions", ("breakfast", "lunch", "dinner", "morning", "noon",
                    "afternoon", "evening", "night", "midnight", "occasion",
                    "meal", "takeaway", "on-the-go")),
    ("Wishlist", ("want", "wish", "would like", "hope", "wishlist", "future")),
    ("Landscape & Channels", ("shop", "store", "competitor", "street",
                              "vendor", "channel", "outlet", "brand",
                              "market", "price", "location", "visit")),
    ("Need to Action", ("gap", "need", "action", "dream", "bridge",
                        "missing", "problem", "pain", "barrier")),
    ("Ranked Favorites", ("favorite", "favourite", "menu", "ranked",
                          "top 3", "most consumed", "most often")),
    ("Motivations", ("because", "motivation", "reason", "feel", "i want",
                     "love", "enjoy", "prefer", "makes me")),
]


def _dive_bucket(line):
    """Keyword bucket for one deep-dive line. Quote lines default to
    Motivations; anything else unmatched is Findings."""
    text = line[2:].strip().lower() if line.startswith("> ") else line.lower()
    for label, words in _DIVE_BUCKETS:
        if any(_has_word(text, w) for w in words):
            return label
    return "Motivations" if line.startswith("> ") else "Findings"


def _report_slots(analysis_text, brief, design, insights):
    """Map the project's OWN data onto the house Qual report template.
    Returns {"slots": {slot: {"lines": [...], "source": str}},
             "unmatched": [{"title": ..., "lines": [...]}]}.
    Each analysis section is placed in exactly ONE slot (no duplication, no
    loss). insights is the dict from load_insights() (or a plain list).
    Slot lines are already rendered as export markdown ('- ' bullets,
    '> ' quotes, plain label lines)."""
    brief = brief or {}
    design = design or {}
    if isinstance(insights, dict):
        insights = insights.get("insights", []) or []
    insights = insights or []
    sections = parse_sections(analysis_text or "")
    personas = [str((p or {}).get("name") or "").strip()
                for p in (design.get("personas") or [])]
    personas = [n for n in personas if n]
    slots = {}
    unmatched = []

    def _put(slot, lines, source):
        if not lines:
            return
        s = slots.setdefault(slot, {"lines": [], "source": source})
        s["lines"].extend(lines)
        if s["source"] != source:
            s["source"] = s["source"] + " + " + source

    def _bullet(line):
        return line if line.startswith("> ") else f"- {line}"

    # --- Goal: brief objectives + design method/N + the UNDERSTAND / DEFINE /
    # OPPORTUNITY framing (structure from the sample, content from his data).
    goal_lines = []
    if brief.get("background"):
        goal_lines.append(brief["background"])
    if brief.get("objectives"):
        goal_lines.append(f"UNDERSTAND — {brief['objectives']}")
    if personas:
        goal_lines.append(f"DEFINE — Personas: {', '.join(personas)}")
    _rat = (design.get("rationale") or design.get("goal") or "").strip()
    if _rat:
        goal_lines.append(f"OPPORTUNITY — {_rat}")
    _methods = design.get("methods") or []
    _approach = design.get("approach") or ""
    if _approach or _methods:
        goal_lines.append(f"Method: {(_approach + ' — ') if _approach else ''}{', '.join(_methods) if _methods else '—'}")
    _sessions = design.get("sessions_count") or 0
    _per = design.get("participants_per_session") or 0
    _sample = design.get("sample_size") or 0
    if _sessions and _per:
        goal_lines.append(f"Target: {_sessions * _per} respondents ({_sessions} groups × {_per})")
    elif _sample:
        goal_lines.append(f"Target: {_sample} respondents")
    elif (design.get("target") or "").strip():
        goal_lines.append(f"Target: {design['target'].strip()}")
    elif (brief.get("target_audience") or "").strip():
        goal_lines.append(f"Target: {brief['target_audience'].strip()}")
    _put("goal", goal_lines, "Client Brief + Research Design")

    # --- Segment Introduction + Targeting Strategy: from the design personas.
    _intro_lines = []
    if (brief.get("target_audience") or "").strip():
        _intro_lines.append(brief["target_audience"].strip())
    _target_lines = []
    for p in (design.get("personas") or []):
        _nm = str((p or {}).get("name") or "").strip()
        if not _nm:
            continue
        _ds = str((p or {}).get("description") or "").strip()
        _vf = str((p or {}).get("value_framing") or "").strip()
        _intro_lines.append(f"{_nm}: {_ds}" if _ds else _nm)
        _target_lines.append(f"{_nm} — {_ds if _ds else '—'} (Value: {_vf if _vf else '—'})")
    for q in (design.get("quotas") or []):
        _sg = str((q or {}).get("segment") or "").strip()
        _sh = str((q or {}).get("share") or "").strip()
        if _sg or _sh:
            _intro_lines.append(f"Quota: {_sg} — {_sh}")
            _target_lines.append(f"Quota: {_sg} — {_sh}")
    _put("segment_intro", _intro_lines, "Research Design personas + Brief")
    _put("targeting", _target_lines, "Research Design")

    # --- Summary: saved insights first, then summary-classified sections.
    _sum_lines = []
    for ins in insights:
        _st = str((ins or {}).get("statement") or "").strip()
        if not _st:
            continue
        _sum_lines.append(f"- {_st}")
        for _q in ((ins or {}).get("qual_evidence") or [])[:1]:
            _qt = str((_q or {}).get("quote") or "").strip()
            if _qt:
                _sum_lines.append(f"> \"{_qt}\"")
    if _sum_lines:
        _put("summary", _sum_lines, f"{len(_sum_lines)} saved insight(s)")

    # --- Classify the analysis sections (title keywords; persona-name match
    # takes priority over every keyword slot).
    def _classify(title):
        t = title.lower()
        if "executive summary" in t:
            return "executive_summary"
        for n in personas:
            if n.lower() in t:
                return ("deep_dive", n)
        if any(_has_word(t, w) for w in ("goal", "objective")):
            return "goal"
        if any(_has_word(t, w) for w in ("summary", "insight")):
            return "summary"
        if any(_has_word(t, w) for w in ("landscape", "competitive", "competitor", "positioning", "gap", "price")):
            return "landscape"
        if any(_has_word(t, w) for w in ("winning", "menu")):
            return "winning_menu"
        if _has_word(t, "strategy"):
            return "landscape"
        if any(_has_word(t, w) for w in ("action", "recommendation", "next step")):
            return "action_plan"
        if any(_has_word(t, w) for w in ("deep dive", "segment")):
            return "deep_dive_generic"
        return None

    for sec in sections:
        _title = sec["title"]
        _lines = [_bullet(x) for x in sec["lines"]]
        _slot = _classify(_title)
        if _slot == "executive_summary":
            _put("executive_summary", _lines, "Analysis")
        elif isinstance(_slot, tuple):
            _put(f"deep_dive:{_slot[1]}", _lines, f"Analysis: {_title}")
        elif _slot == "goal":
            _put("goal", _lines, f"Analysis: {_title}")
        elif _slot == "summary":
            _put("summary", _lines, f"Analysis: {_title}")
        elif _slot == "landscape":
            _put("landscape", _lines, f"Analysis: {_title}")
        elif _slot == "winning_menu":
            _put("winning_menu", _lines, f"Analysis: {_title}")
        elif _slot == "action_plan":
            _put("action_plan", _lines, f"Analysis: {_title}")
        elif _slot == "deep_dive_generic":
            _mentioned = [n for n in personas
                          if n.lower() in " ".join(sec["lines"]).lower()]
            if len(_mentioned) == 1:
                _put(f"deep_dive:{_mentioned[0]}", _lines, f"Analysis: {_title}")
            else:
                _put("deep_dive_generic", _lines, f"Analysis: {_title}")
        else:
            # Unmatched section: if its lines mention exactly one persona,
            # the whole section belongs to that persona's deep dive.
            _mentioned = [n for n in personas
                          if n.lower() in " ".join(sec["lines"]).lower()]
            if len(_mentioned) == 1:
                _put(f"deep_dive:{_mentioned[0]}", _lines, f"Analysis: {_title}")
            else:
                unmatched.append({"title": _title, "lines": sec["lines"]})

    # --- Deep dives: profile lines first, then the persona's lines bucketed
    # (Occasions → Motivations → Need to Action → Landscape & Channels →
    # Wishlist → Ranked Favorites → Findings). Insights for the persona join.
    _bucket_order = ["Occasions", "Motivations", "Need to Action",
                     "Landscape & Channels", "Wishlist", "Ranked Favorites",
                     "Findings"]
    for p in (design.get("personas") or []):
        _nm = str((p or {}).get("name") or "").strip()
        if not _nm:
            continue
        _key = f"deep_dive:{_nm}"
        _raw = list(slots.get(_key, {}).get("lines", []))
        for ins in insights:
            if str((ins or {}).get("persona") or "").strip() == _nm:
                _st = str((ins or {}).get("statement") or "").strip()
                if _st:
                    _raw.append(f"- {_st}")
        if not _raw and not str((p or {}).get("description") or "").strip():
            continue
        _buckets = {b: [] for b in _bucket_order}
        for _ln in _raw:
            _buckets[_dive_bucket(_ln)].append(_ln)
        _dlines = []
        _ds = str((p or {}).get("description") or "").strip()
        _vf = str((p or {}).get("value_framing") or "").strip()
        if _ds:
            _dlines.append(f"Profile: {_ds}" + (f" (Value: {_vf})" if _vf else ""))
        for _b in _bucket_order:
            if _buckets[_b]:
                _dlines.append(f"{_b}:")
                _dlines.extend(_buckets[_b])
        slots[_key] = {"lines": _dlines, "source": "Research Design + Analysis"}
    return {"slots": slots, "unmatched": unmatched}


def _assemble_report(analysis_text, brief, design, insights):
    """Assemble the project's data into the house Qual report structure.
    Returns (text, included, missing): text is the report in template order
    (Executive Summary first when the analysis has one, then Agenda, Goal →
    ... → Action Plan, then Additional Findings for sections that fit no
    slot); included/missing are template section labels. Sections with no
    source data are omitted (never invented). When nothing maps at all, the
    original analysis text is returned unchanged (safe fallback)."""
    data = _report_slots(analysis_text, brief, design, insights)
    slots = data["slots"]
    unmatched = data["unmatched"]
    labels = {"goal": "Goal", "segment_intro": "Segment Introduction",
              "landscape": "Competitive Landscape & Strategy",
              "targeting": "Targeting Strategy",
              "summary": "Summary of Segments' Insight",
              "winning_menu": "Winning Menu", "action_plan": "Action Plan"}
    order = ["goal", "segment_intro", "landscape", "targeting", "summary",
             "winning_menu", "action_plan"]
    personas = [str((p or {}).get("name") or "").strip()
                for p in ((design or {}).get("personas") or [])]
    personas = [n for n in personas if n]
    parts = []
    included = []
    missing = []
    if "executive_summary" in slots:
        parts.append("## Executive Summary")
        parts.extend(slots["executive_summary"]["lines"])
        parts.append("")
    # Agenda lists only the sections actually included.
    _agenda = []
    for _key in order:
        if _key in slots:
            _agenda.append(labels[_key])
    for _n in personas:
        if f"deep_dive:{_n}" in slots:
            _agenda.append(f"Deep Dive: {_n}")
    if "deep_dive_generic" in slots:
        _agenda.append("Deep Dive per segment")
    if unmatched:
        _agenda.append("Additional Findings")
    if _agenda:
        parts.append("## Agenda")
        parts.extend(f"{i}. {_item}" for i, _item in enumerate(_agenda, start=1))
        parts.append("")
        included.append("Agenda")
    for _key in order:
        if _key in slots:
            parts.append(f"## {labels[_key]}")
            parts.extend(slots[_key]["lines"])
            parts.append("")
            included.append(labels[_key])
        else:
            missing.append(labels[_key])
    for _n in personas:
        _key = f"deep_dive:{_n}"
        if _key in slots:
            parts.append(f"## Deep Dive: {_n}")
            parts.extend(slots[_key]["lines"])
            parts.append("")
            included.append(f"Deep Dive: {_n}")
        else:
            missing.append(f"Deep Dive: {_n}")
    if "deep_dive_generic" in slots:
        parts.append("## Deep Dive per segment")
        parts.extend(slots["deep_dive_generic"]["lines"])
        parts.append("")
        included.append("Deep Dive per segment")
    if unmatched:
        parts.append("## Additional Findings")
        for _sec in unmatched:
            parts.append(f"{_sec['title']}:")
            parts.extend(f"- {x}" if not x.startswith("> ") else x for x in _sec["lines"])
        parts.append("")
        included.append("Additional Findings")
    if not included:
        return str(analysis_text or ""), [], [l for l in REPORT_TEMPLATE_SECTIONS if l != "Agenda"]
    if not personas and "Deep Dive per segment" not in included:
        missing.append("Deep Dive per segment")
    return "\n".join(parts).strip() + "\n", included, missing


def report_template_coverage(analysis_text, brief, design, insights=None):
    """Coverage of the Qual report template in one analysis. Returns a list
    of {label, present, detail}. Returns [] when the design says
    Quantitative. Detail names the source, or where the data would come
    from when the section is missing."""
    if (design or {}).get("approach") == "Quantitative":
        return []
    _text, included, missing = _assemble_report(analysis_text, brief, design, insights)
    data = _report_slots(analysis_text, brief, design, insights)
    slots = data["slots"]
    _hints = {
        "Goal": "Add objectives in the Client Brief, or a Goal/Objective section in the analysis.",
        "Segment Introduction": "Add personas in the Research Design, or target audience in the Brief.",
        "Competitive Landscape & Strategy": "Add a Competitive Landscape / Strategy section in the analysis.",
        "Targeting Strategy": "Add personas in the Research Design.",
        "Summary of Segments' Insight": "Save insights on the Insights page, or add a Summary section in the analysis.",
        "Winning Menu": "Add a Winning Menu / Strategy section in the analysis.",
        "Action Plan": "Add an Action Plan / Recommendations section in the analysis.",
        "Deep Dive per segment": "Add findings for this segment in the analysis.",
    }
    rows = []
    for _label in REPORT_TEMPLATE_SECTIONS:
        if _label == "Agenda":
            rows.append({"label": "Agenda", "present": bool(included),
                         "detail": "Lists the sections included in this export"})
            continue
        if _label == "Deep Dive per segment":
            _personas = [str((p or {}).get("name") or "").strip()
                         for p in ((design or {}).get("personas") or [])]
            _personas = [n for n in _personas if n]
            if _personas:
                for _n in _personas:
                    _key = f"deep_dive:{_n}"
                    _present = f"Deep Dive: {_n}" in included
                    rows.append({"label": f"Deep Dive: {_n}", "present": _present,
                                 "detail": slots.get(_key, {}).get("source", "") or "Add findings for this persona in the analysis."})
            else:
                _present = "Deep Dive per segment" in included
                rows.append({"label": "Deep Dive per segment", "present": _present,
                             "detail": slots.get("deep_dive_generic", {}).get("source", "") or _hints["Deep Dive per segment"]})
            continue
        _present = _label in included
        _src = ""
        _slot_key = {"Goal": "goal", "Segment Introduction": "segment_intro",
                     "Competitive Landscape & Strategy": "landscape",
                     "Targeting Strategy": "targeting",
                     "Summary of Segments' Insight": "summary",
                     "Winning Menu": "winning_menu",
                     "Action Plan": "action_plan"}.get(_label, "")
        if _present and _slot_key:
            _src = slots.get(_slot_key, {}).get("source", "")
        rows.append({"label": _label, "present": _present,
                     "detail": _src or _hints.get(_label, "")})
    if "Additional Findings" in included:
        rows.append({"label": "Additional Findings", "present": True,
                     "detail": "Sections that fit no template slot — kept verbatim at the end"})
    return rows


# Quant report template (v3.28, Phase 3 Report Quality): the section order
# of the house Quant report, from the Quant sample's STRUCTURE only —
# Actionable Insights → Project Timeline → Program Overview → Executive
# Summary → Question Analysis → VOC Feedback → Overall Satisfaction → Tier
# Evaluation → Customer Sentiment & Feedback → Recommendations / Action
# Plan → Closing. Numbers come ONLY from the saved quant summaries
# (quant_*.txt, computed in Python on the Quant page) and the project's own
# analysis/brief/design — never AI-generated, never sample content. Top-Box
# = share rating 4–5 on a 1–5 scale, computed here from the saved counts.
# QUANT CONVENTIONS followed: N base stated on every PPTX slide (the page
# passes it as the exporter's footer); cross-tabs split Total + segments;
# every finding keeps its question code [Q: ...] when the question name is
# a code; VOC direct quotes stay verbatim; counts + % together.
# What the template does NOT do (honest limit): the per-tier comparison
# table, VOC theme shares, and archetype framing need the project's tier
# structure and coded open text — the exporter produces the STRUCTURE with
# the project's real numbers; he builds those tables in PowerPoint.
QUANT_TEMPLATE_SECTIONS = ["Actionable Insights", "Project Timeline",
    "Program Overview", "Executive Summary", "Question Analysis",
    "VOC Feedback", "Overall Satisfaction", "Tier Evaluation",
    "Customer Sentiment & Feedback", "Recommendations / Action Plan", "Closing"]


def _load_quant_texts():
    """Saved quant summaries (quant_*.txt, interpretation files excluded):
    [(name, text)]. Empty when the project has no survey data."""
    out = []
    for f in sorted(ANALYSIS_DIR.glob("quant_*.txt")):
        if f.name.endswith("_interpretation.txt"):
            continue
        try:
            out.append((f.name, f.read_text(encoding="utf-8", errors="replace")))
        except Exception:
            pass
    return out


def _quant_total_n(quant_texts):
    """Total survey base N from the quant files' 'Rows: N' line (the first
    one found). None when there is no quant data."""
    for _name, text in (quant_texts or []):
        for line in str(text or "").splitlines():
            m = re.match(r"\s*Rows:\s*(\d+)\s*$", line)
            if m:
                return int(m.group(1))
    return None


def _quant_question_stats(quant_texts):
    """Per-question stats from the saved quant summaries. Returns a list of
    {question, n, counts, percents, mean, top_box, source} for each
    '## <question> (n=N)' section. Counts come from the 'val: count (pct%)'
    lines (parse_sections() already stripped the '- ' bullets); mean from
    the 'Mean: X.XX' line when present, else the weighted mean of numeric
    values; top_box = share of values 4–5 on a 1–5 scale (None when the
    question is not a 1–5 numeric scale)."""
    out = []
    for _name, text in (quant_texts or []):
        for sec in parse_sections(text):
            m = re.match(r"(.+?)\s*\(n=(\d+)\)\s*$", sec["title"])
            if not m:
                continue
            counts, percents, mean = {}, {}, None
            for line in sec["lines"]:
                mm = re.match(r"(.+?):\s*(\d+)\s*\(([\d.]+)%\)\s*$", line)
                if mm:
                    try:
                        counts[mm.group(1).strip()] = int(mm.group(2))
                        percents[mm.group(1).strip()] = float(mm.group(3))
                    except ValueError:
                        pass
                mn = re.match(r"Mean:\s*([\d.]+)\s*$", line)
                if mn:
                    try:
                        mean = float(mn.group(1))
                    except ValueError:
                        pass
            if not counts and mean is None:
                continue
            if mean is None:
                try:
                    vals = [(float(v), c) for v, c in counts.items()]
                    tot = sum(c for _v, c in vals)
                    if tot:
                        mean = round(sum(v * c for v, c in vals) / tot, 2)
                except ValueError:
                    pass
            top_box = None
            try:
                vals = {float(v): c for v, c in counts.items()}
                if vals and set(vals) <= {1.0, 2.0, 3.0, 4.0, 5.0}:
                    tot = sum(vals.values())
                    if tot:
                        top_box = round((vals.get(4.0, 0) + vals.get(5.0, 0)) / tot * 100, 1)
            except ValueError:
                pass
            out.append({"question": m.group(1).strip(), "n": int(m.group(2)),
                        "counts": counts, "percents": percents,
                        "mean": mean, "top_box": top_box, "source": _name})
    return out


def _quant_interpretation_text():
    """Text of the saved quant interpretation files
    (quant_*_interpretation.txt), joined. Empty string when there is none."""
    parts = []
    for f in sorted(ANALYSIS_DIR.glob("quant_*_interpretation.txt")):
        try:
            t = f.read_text(encoding="utf-8", errors="replace")
            if looks_like_html(t):
                t = html_to_text(t)
            parts.append(t)
        except Exception:
            pass
    return "\n".join(parts)


def _pick_report_template(design):
    """Which report structure template the PPTX export uses: 'quant' when
    the design says Quantitative; 'qual' otherwise. Mixed uses the methods:
    a survey-only Mixed project gets the Quant template, anything with
    FGD/IDI gets Qual (its Quant numbers still reach the Summary through
    saved insights). Returns 'qual' or 'quant'."""
    design = design or {}
    if design.get("approach") == "Quantitative":
        return "quant"
    if design.get("approach") == "Mixed":
        methods = [str(m) for m in (design.get("methods") or [])]
        if methods and all(m == "Survey" for m in methods):
            return "quant"
    return "qual"


def _assemble_quant_report(analysis_text, brief, design, insights=None, stem=""):
    """Assemble the project's data into the house Quant report structure.
    Returns (text, included, missing): text is the report in template order
    (Actionable Insights → ... → Closing); included/missing are template
    section labels. Sections with no source data are omitted (never
    invented). When nothing maps at all, the original analysis text is
    returned unchanged (safe fallback). Each analysis section is used at
    most once across the VOC / Sentiment / Tier / Recommendations slots."""
    brief = brief or {}
    design = design or {}
    quant_texts = _load_quant_texts()
    total_n = _quant_total_n(quant_texts)
    stats = _quant_question_stats(quant_texts)
    interp = _quant_interpretation_text()
    _secs = parse_sections(analysis_text)
    _used = set()

    def _match(*words, skip_used=True):
        found = []
        for _i, _s in enumerate(_secs):
            if skip_used and _i in _used:
                continue
            if any(_has_word(_s["title"].lower(), w) for w in words):
                found.append((_i, _s))
        return found

    def _take(pairs):
        lines = []
        for _i, _s in pairs:
            _used.add(_i)
            lines.extend(_s["lines"])
        return lines

    def _dedupe(lines):
        seen, out = set(), []
        for ln in lines:
            if ln not in seen:
                seen.add(ln)
                out.append(ln)
        return out

    slots = {}
    # Key Findings section index — its lines feed Actionable Insights and
    # the Executive Summary fallback; mark it used so those lines are not
    # repeated again under Additional Findings below.
    _kf_idx = None
    for _i, _s in enumerate(_secs):
        if "key finding" in _s["title"].lower() and _s["lines"]:
            _kf_idx = _i
            break
    # 1. Actionable Insights — headline from the quant interpretation, else
    # the analysis Key Findings; the validation sample N first.
    _ai = []
    if interp:
        for _s in parse_sections(interp):
            if _s["lines"]:
                _ai = _s["lines"][:5]
                break
    if not _ai and _kf_idx is not None:
        _ai = _secs[_kf_idx]["lines"][:5]
        _used.add(_kf_idx)
    if total_n:
        _ai = [f"Validation sample: N = {total_n}"] + _ai
    if _ai:
        slots["insights"] = _dedupe(_ai)
    # 2. Project Timeline — brief dates + fieldwork plan session dates ONLY.
    _tl = []
    if brief.get("timeline_start") or brief.get("timeline_end"):
        _tl.append(f"Project timeline: {brief.get('timeline_start') or '—'} to {brief.get('timeline_end') or '—'}")
    for _s in (design.get("fieldwork_plan") or []):
        _d = str((_s or {}).get("date") or "").strip()
        if _d:
            _tl.append(f"{_d} — {str((_s or {}).get('session') or (_s or {}).get('group') or 'Session').strip()}")
    if _tl:
        slots["timeline"] = _tl
    # 3. Program Overview — brief background/scope + design goal + analysis
    # overview sections.
    _ov = []
    if brief.get("background"):
        _ov.append(brief["background"])
    if brief.get("scope"):
        _ov.append(f"Scope: {brief['scope']}")
    if design.get("goal"):
        _ov.append(f"Goal: {design['goal']}")
    _ov_pairs = []
    for _i, _s in _match("overview", "current"):
        _t = _s["title"].lower()
        # A "Current ... Feedback" section is feedback, not overview — leave
        # it for the VOC slot below. ("program" is deliberately NOT a match
        # word here: it would eat "New Program Sentiment".)
        if "current" in _t and any(_has_word(_t, w) for w in ("feedback", "voc", "pain", "friction", "sentiment", "satisfaction")):
            continue
        _ov_pairs.append((_i, _s))
    _ov.extend(_take(_ov_pairs))
    if _dedupe(_ov):
        slots["overview"] = _dedupe(_ov)
    # 4. Executive Summary — KPI lines from the quant stats (N, mean/5.0,
    # Top-Box) + the topline / Key Findings narrative.
    _es = []
    if total_n:
        _es.append(f"Validation sample: N = {total_n}")
    for _q in stats:
        if _q["mean"] is not None:
            _line = f"{_q['question']} (n={_q['n']}): mean {_q['mean']:.2f}/5.0"
            if _q["top_box"] is not None:
                _line += f" · Top-Box (4–5): {_q['top_box']}%"
            _es.append(_line)
    _sum_secs, _sum_src = _exec_summary_sections(stem, analysis_text)
    if _sum_src == "key_findings" and _kf_idx is not None:
        _used.add(_kf_idx)
    for _sec in _sum_secs:
        _es.extend(_sec["lines"])
    if _dedupe(_es):
        slots["exec_summary"] = _dedupe(_es)
    # 5. Question Analysis — one section per survey question (counts + %,
    # mean, Top-Box) plus the saved cross-tab tables verbatim.
    _qa = []
    for _q in stats:
        _lines = [f"Base: n={_q['n']}"]
        for _v, _c in _q["counts"].items():
            _pct = _q["percents"].get(_v)
            if _pct is None and _q["n"]:
                _pct = round(_c / _q["n"] * 100, 1)
            _lines.append(f"{_v}: {_c} ({_pct}%)")
        if _q["mean"] is not None:
            _lines.append(f"Mean: {_q['mean']:.2f}")
        if _q["top_box"] is not None:
            _lines.append(f"Top-Box (4–5): {_q['top_box']}%")
        _qn = _q["question"]
        # Question codes stay cited: a code-like question name gets [Q: ...].
        _title = f"{_qn} [Q: {_qn}]" if re.match(r"^[A-Za-z]{1,3}\d+[A-Za-z0-9]*$", _qn) else _qn
        _qa.append((_title, _lines))
    for _name, _text in quant_texts:
        for _s in parse_sections(_text):
            if _s["title"].strip().lower() == "cross-tab" and _s["lines"]:
                _qa.append((f"Cross-tab: {_s['lines'][0]}", _s["lines"][1:]))
    if _qa:
        slots["questions"] = _qa
    # 6. VOC Feedback — analysis feedback sections + open-text counts.
    _voc = _take(_match("voc", "voice of customer", "feedback", "friction",
                        "pain", "complaint", "inconvenient"))
    for _name, _text in quant_texts:
        for _s in parse_sections(_text):
            for _ln in _s["lines"]:
                if _ln.startswith("Open text"):
                    _voc.append(f"{_s['title']}: {_ln}")
    if _dedupe(_voc):
        slots["voc"] = _dedupe(_voc)
    # 7. Overall Satisfaction — satisfaction-titled questions (mean +
    # Top-Box + most common answer, which is the prefer-% when the question
    # asks what respondents prefer).
    _sat = []
    for _q in stats:
        if any(w in _q["question"].lower() for w in ("satisf", "prefer", "overall", "value", "rating")):
            _line = f"{_q['question']} (n={_q['n']})"
            if _q["mean"] is not None:
                _line += f": mean {_q['mean']:.2f}/5.0"
            if _q["top_box"] is not None:
                _line += f" · Top-Box (4–5): {_q['top_box']}%"
            if _q["counts"]:
                _top_v = max(_q["counts"], key=lambda v: _q["counts"][v])
                _top_pct = _q["percents"].get(_top_v)
                if _top_pct is None and _q["n"]:
                    _top_pct = round(_q["counts"][_top_v] / _q["n"] * 100, 1)
                _line += f" · Most common: {_top_v} — {_q['counts'][_top_v]} ({_top_pct}%)"
            _sat.append(_line)
    if _sat:
        slots["satisfaction"] = _sat
    # 8. Tier Evaluation — analysis tier/benefit sections + tier-titled
    # survey questions (mean + Top-Box per benefit group).
    _tier = _take(_match("tier", "benefit"))
    for _q in stats:
        if any(w in _q["question"].lower() for w in ("tier", "benefit", "feature", "reward")):
            _line = f"{_q['question']} (n={_q['n']})"
            if _q["mean"] is not None:
                _line += f": mean {_q['mean']:.2f}/5.0"
            if _q["top_box"] is not None:
                _line += f" · Top-Box (4–5): {_q['top_box']}%"
            _tier.append(_line)
    if _dedupe(_tier):
        slots["tier"] = _dedupe(_tier)
    # 9. Customer Sentiment & Feedback — analysis sentiment sections +
    # saved insights (statement + first verbatim quote).
    _sent = _take(_match("sentiment", "new program", "improve", "change", "suggest"))
    for _ins in ((insights or {}).get("insights") or []):
        _st = str((_ins or {}).get("statement") or "").strip()
        if _st:
            _sent.append(_st)
        for _ev in ((_ins or {}).get("qual_evidence") or [])[:1]:
            _qt = str((_ev or {}).get("quote") or "").strip()
            if _qt:
                _sent.append(f"> \"{_qt}\"")
    if _dedupe(_sent):
        slots["sentiment"] = _dedupe(_sent)
    # 10. Recommendations / Action Plan.
    _rec = _take(_match("recommendation", "action plan", "action", "next step"))
    if _dedupe(_rec):
        slots["action_plan"] = _dedupe(_rec)
    # 11. Closing — client contact from the brief.
    _close = []
    if brief.get("client_name"):
        _close.append(f"Prepared for: {brief['client_name']}")
    if brief.get("client_contact"):
        _close.append(f"Contact: {brief['client_contact']}")
    if brief.get("client_email"):
        _close.append(f"Email: {brief['client_email']}")
    if _close:
        slots["closing"] = _close

    labels = {"insights": "Actionable Insights", "timeline": "Project Timeline",
              "overview": "Program Overview", "exec_summary": "Executive Summary",
              "questions": "Question Analysis", "voc": "VOC Feedback",
              "satisfaction": "Overall Satisfaction", "tier": "Tier Evaluation",
              "sentiment": "Customer Sentiment & Feedback",
              "action_plan": "Recommendations / Action Plan", "closing": "Closing"}
    order = ["insights", "timeline", "overview", "exec_summary", "questions",
             "voc", "satisfaction", "tier", "sentiment", "action_plan", "closing"]
    parts, included, missing = [], [], []
    for _key in order:
        if _key == "closing":
            continue  # emitted last, after Additional Findings
        if _key not in slots:
            missing.append(labels[_key])
            continue
        included.append(labels[_key])
        if _key == "questions":
            for _title, _lines in slots["questions"]:
                parts.append(f"## {_title}")
                parts.extend(_lines)
                parts.append("")
        else:
            parts.append(f"## {labels[_key]}")
            parts.extend(f"- {x}" if not x.startswith("> ") else x for x in slots[_key])
            parts.append("")
    # Unmatched analysis sections are kept verbatim (no loss) under
    # Additional Findings — like the Qual assembler.
    _extra = [(_i, _s) for _i, _s in enumerate(_secs) if _i not in _used]
    if _extra:
        parts.append("## Additional Findings")
        for _i, _s in _extra:
            parts.append(f"{_s['title']}:")
            parts.extend(f"- {x}" if not x.startswith("> ") else x for x in _s["lines"])
        parts.append("")
        included.append("Additional Findings")
    if "closing" in slots:
        parts.append("## Closing")
        parts.extend(f"- {x}" if not x.startswith("> ") else x for x in slots["closing"])
        parts.append("")
        included.append("Closing")
    else:
        missing.append("Closing")
    if not included:
        return str(analysis_text or ""), [], list(QUANT_TEMPLATE_SECTIONS)
    return "\n".join(parts).strip() + "\n", included, missing


def report_template_coverage_quant(analysis_text, brief, design, insights=None, stem=""):
    """Coverage of the Quant report template in one analysis. Returns a list
    of {label, present, detail}. Returns [] when the design says
    Qualitative. Detail names the source, or where the data would come from
    when the section is missing."""
    if (design or {}).get("approach") == "Qualitative":
        return []
    _text, included, missing = _assemble_quant_report(analysis_text, brief, design, insights, stem)
    _qtexts = _load_quant_texts()
    _qn = _quant_total_n(_qtexts)
    _stats = _quant_question_stats(_qtexts)
    _interp = _quant_interpretation_text()
    _hints = {
        "Actionable Insights": "Save a quant interpretation, or add a Key Findings section in the analysis.",
        "Project Timeline": "Add timeline dates in the Client Brief, or session dates in the Stage 1 fieldwork plan.",
        "Program Overview": "Add background / scope in the Client Brief.",
        "Executive Summary": "Create a topline on the Reports page, or add a Key Findings section.",
        "Question Analysis": "Upload survey data and save a quant summary on the Quantitative Analysis page.",
        "VOC Feedback": "Add a Feedback / VOC section in the analysis.",
        "Overall Satisfaction": "Add a satisfaction question to the survey, or a Satisfaction section in the analysis.",
        "Tier Evaluation": "Add a tier / benefit evaluation section in the analysis — per-tier comparison tables are built in PowerPoint.",
        "Customer Sentiment & Feedback": "Add a Sentiment / Feedback section in the analysis, or save insights with quotes.",
        "Recommendations / Action Plan": "Add a Recommendations / Action Plan section in the analysis.",
        "Closing": "Add client contact in the Client Brief.",
    }
    _src = {
        "Actionable Insights": ("Headline from the quant interpretation" if _interp else "Headline from the analysis Key Findings") + (f" · N = {_qn}" if _qn else ""),
        "Project Timeline": "Dates from the Client Brief / fieldwork plan",
        "Program Overview": "Background / scope from the Client Brief",
        "Executive Summary": "KPI cards from the saved quant summaries" + (" + topline" if _sum_src_topline(stem) else ""),
        "Question Analysis": f"{len(_stats)} question(s) from the saved quant summaries",
        "VOC Feedback": "Feedback sections from the analysis",
        "Overall Satisfaction": "Mean + Top-Box from the saved quant summaries",
        "Tier Evaluation": "Tier / benefit sections from the analysis",
        "Customer Sentiment & Feedback": "Sentiment sections from the analysis / saved insights",
        "Recommendations / Action Plan": "Recommendations from the analysis",
        "Closing": "Contact from the Client Brief",
    }
    rows = []
    for _label in QUANT_TEMPLATE_SECTIONS:
        _present = _label in included
        rows.append({"label": _label, "present": _present,
                     "detail": (_src.get(_label, "") if _present else _hints.get(_label, ""))})
    if "Additional Findings" in included:
        rows.append({"label": "Additional Findings", "present": True,
                     "detail": "Sections that fit no template slot — kept verbatim at the end"})
    return rows


def _sum_src_topline(stem):
    """True when a saved topline exists for this analysis stem."""
    return bool(stem) and (ANALYSIS_DIR / f"{stem}_topline.txt").exists()


# Proposal (v3.28, draft only): sections follow the house proposal's shape —
# Goal → Research Design → Target → Rationale → Timeline → Deliverables →
# Costs → Terms. Content comes ONLY from the project's own brief.json +
# design.json. The Costs section is EMPTY on purpose: fee/tax/payment fields
# are blank for him to fill — NEVER prefill sample fees or terms.
PROPOSAL_COST_ROWS = 4  # blank fee lines in the Costs table


def _proposal_session_minutes(methods):
    """Session length in minutes from the design's methods (house convention:
    FGD 120 min, IDI 60 min). Returns a list of (method, minutes) pairs."""
    out = []
    for m in (methods or []):
        if m == "FGD":
            out.append(("FGD", 120))
        elif m == "IDI":
            out.append(("IDI", 60))
    return out


def proposal_build(brief, design):
    """Build the proposal content from the project's own brief + design.
    Returns (blocks, missing): blocks = [{"kind": "title"/"h1"/"para"/
    "table", "text": ..., "rows": [[...]]}], missing = list of inputs that
    are absent (brief/design). When brief AND design are both empty, blocks
    is [] and missing names them — the page then points to Stage 1/2 and
    never invents a proposal. Unset values show as '—' or an explicit
    '[fill in]' line, never a guessed number, date, or fee."""
    brief = brief or {}
    design = design or {}
    missing = []
    if not brief:
        missing.append("Client Brief")
    if not design:
        missing.append("Research Design")
    if missing:
        return [], missing
    blocks = []
    title = (brief.get("project_code") or brief.get("client_name") or "Research Proposal").strip()
    blocks.append({"kind": "title", "text": f"Proposal — {title}"})
    blocks.append({"kind": "para", "text": "Market Research Proposal"})
    if brief.get("client_name"):
        blocks.append({"kind": "para", "text": f"Prepared for: {brief['client_name']}"})
    if brief.get("client_contact"):
        blocks.append({"kind": "para", "text": f"Contact: {brief['client_contact']}"})
    blocks.append({"kind": "para", "text": "Prepared by: [Your name]"})
    # 1. Goal
    blocks.append({"kind": "h1", "text": "1. Goal"})
    if brief.get("objectives"):
        blocks.append({"kind": "para", "text": brief["objectives"]})
    if brief.get("background"):
        blocks.append({"kind": "para", "text": brief["background"]})
    if not brief.get("objectives") and not brief.get("background"):
        blocks.append({"kind": "para", "text": "[Add the goal — fill in the Client Brief objectives.]"})
    # 2. Research Design
    blocks.append({"kind": "h1", "text": "2. Research Design"})
    methods = design.get("methods") or []
    approach = design.get("approach") or ""
    sessions = design.get("sessions_count") or 0
    per = design.get("participants_per_session") or 0
    sample = design.get("sample_size") or 0
    rows = [["Item", "Detail"]]
    rows.append(["Approach", approach or "—"])
    rows.append(["Method", ", ".join(methods) if methods else "—"])
    rows.append(["Sessions", str(sessions) if sessions else "—"])
    rows.append(["Respondents per session", str(per) if per else "—"])
    if sessions and per:
        rows.append(["Total respondents", str(sessions * per)])
    elif sample:
        rows.append(["Total respondents", str(sample)])
    else:
        rows.append(["Total respondents", "—"])
    minutes = _proposal_session_minutes(methods)
    if minutes:
        rows.append(["Session length", ", ".join(f"{m}: {n} min" for m, n in minutes)])
    else:
        rows.append(["Session length", "—"])
    blocks.append({"kind": "table", "rows": rows})
    if design.get("rationale"):
        blocks.append({"kind": "para", "text": design["rationale"]})
    # 3. Target
    blocks.append({"kind": "h1", "text": "3. Target"})
    if brief.get("target_audience"):
        blocks.append({"kind": "para", "text": brief["target_audience"]})
    personas = design.get("personas") or []
    if personas:
        prows = [["Persona", "Description", "Value framing"]]
        for p in personas:
            prows.append([str((p or {}).get("name") or "—"),
                          str((p or {}).get("description") or "—"),
                          str((p or {}).get("value_framing") or "—")])
        blocks.append({"kind": "table", "rows": prows})
    quotas = design.get("quotas") or []
    if quotas:
        qrows = [["Segment", "Share", "Notes"]]
        for q in quotas:
            qrows.append([str((q or {}).get("segment") or "—"),
                          str((q or {}).get("share") or "—"),
                          str((q or {}).get("notes") or "—")])
        blocks.append({"kind": "table", "rows": qrows})
    if design.get("screening_criteria"):
        blocks.append({"kind": "para", "text": f"Screening: {design['screening_criteria']}"})
    if not brief.get("target_audience") and not personas and not quotas and not design.get("screening_criteria"):
        blocks.append({"kind": "para", "text": "[Add the target — fill in the Research Design sampling.]"})
    # 4. Rationale
    blocks.append({"kind": "h1", "text": "4. Rationale"})
    blocks.append({"kind": "para", "text": (design.get("rationale") or "").strip()
                   or "[Add rationale — write why this method was chosen.]"})
    # 5. Timeline — brief dates + fieldwork plan session dates ONLY.
    blocks.append({"kind": "h1", "text": "5. Timeline"})
    if brief.get("timeline_start") or brief.get("timeline_end"):
        blocks.append({"kind": "para", "text": f"Project timeline: {brief.get('timeline_start') or '—'} to {brief.get('timeline_end') or '—'}"})
    plan = design.get("fieldwork_plan") or []
    dated = [s for s in plan if str((s or {}).get("date") or "").strip()]
    if dated:
        trows = [["Session", "Group", "Date"]]
        for s in dated:
            trows.append([str(s.get("session") or "—"), str(s.get("group") or "—"),
                          str(s.get("date") or "—")])
        blocks.append({"kind": "table", "rows": trows})
    if not brief.get("timeline_start") and not brief.get("timeline_end") and not dated:
        blocks.append({"kind": "para", "text": "Timeline to be confirmed — add dates in the Brief and Fieldwork Plan."})
    # 6. Deliverables
    blocks.append({"kind": "h1", "text": "6. Deliverables"})
    deliverables = brief.get("deliverables") or []
    if deliverables:
        for d in deliverables:
            blocks.append({"kind": "para", "text": f"- {d}"})
    else:
        blocks.append({"kind": "para", "text": "To be confirmed."})
    # 7. Costs — EMPTY on purpose. No fees, tax, or terms are ever prefilled.
    blocks.append({"kind": "h1", "text": "7. Costs"})
    crows = [["Item", "Amount (MMK)"]]
    for _ in range(PROPOSAL_COST_ROWS):
        crows.append(["", ""])
    crows.append(["Total (excl. tax)", ""])
    blocks.append({"kind": "table", "rows": crows})
    blocks.append({"kind": "para", "text": "Tax: [fill in]"})
    blocks.append({"kind": "para", "text": "Fill in before sending — no fees are prefilled."})
    # 8. Terms — blank for him to fill.
    blocks.append({"kind": "h1", "text": "8. Terms"})
    blocks.append({"kind": "para", "text": "Payment terms: [fill in]"})
    blocks.append({"kind": "para", "text": "Valid until: [fill in]"})
    return blocks, []


def proposal_to_docx(blocks):
    """Render proposal blocks to DOCX bytes (python-docx). Tables get the
    'Table Grid' style with a bold header row; Costs rows stay blank."""
    doc = Document()
    for b in blocks:
        kind = b.get("kind")
        if kind == "title":
            doc.add_heading(b["text"], level=0)
        elif kind == "h1":
            doc.add_heading(b["text"], level=1)
        elif kind == "para":
            doc.add_paragraph(b["text"])
        elif kind == "table":
            rows = b.get("rows") or []
            if not rows:
                continue
            table = doc.add_table(rows=1, cols=len(rows[0]))
            table.style = "Table Grid"
            for ri, row in enumerate(rows):
                cells = table.rows[0].cells if ri == 0 else table.add_row().cells
                for ci, val in enumerate(row):
                    cells[ci].text = str(val or "")
                    if ri == 0:
                        for p in cells[ci].paragraphs:
                            for run in p.runs:
                                run.bold = True
    import io
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# --- Discussion Guide (v3.25, Stage 2) ---
# The DG lives as plain-text markup (what the AI draft produces and what the
# editor shows) and is rendered to Word by dg_to_docx(). The markup mirrors
# the house FGD guide format:
#   "# DISCUSSION GUIDE FOR <Project> (<Client>)" — title line
#   "Qualitative Market Research (FGD)" — method line (or (IDI))
#   "## Welcome" — welcome script heading
#   "## Section N: <Name> (<X> Mins)" — section heading row (amber table)
#   "Objective: <one sentence>" — bold objective line under the heading
#   "### N. <Group name>" — bold numbered question-group heading
#   "> <text>" — moderator instruction (bold+italic), or "(Note: ...)"
#     moderator note (italic only)
#   "- <question>" — bulleted main question
#   "  - <probe>" — nested probe sub-bullet
#   "[TABLE]" ... "[/TABLE]" — pipe-separated table (header row + rows)
#   closing lines as plain paragraphs, ending with
#   "Please collect your [Incentive/Gift] at door." + "Thank you."
DG_SECTION_FILL = "FFC000"  # amber section-heading fill (house format)


# --- Stage 2 self-checks (v3.31, P6–P8) ---
# Deterministic programmatic checks on AI drafts and saved instruments.
# No Gemini is used here. Every result is a dict with id / severity /
# status / description / evidence / recommendation. Results are warnings
# and recommendations only — they NEVER block saving or exporting. The
# researcher is the final judge. Results are computed fresh on every
# render from the current text; nothing is stored, so a verdict can never
# go stale.
_DG_SECTION_TIMING_RE = re.compile(r"^##\s*Section\s+(\d+)\s*:.*?\((\d+)\s*mins?\)\s*$", re.IGNORECASE)
_DG_SECTION_HEAD_RE = re.compile(r"^##\s*Section\s+(\d+)\s*:", re.IGNORECASE)
_DG_DATE_RE = re.compile(r"\b\d{4}-\d{2}-\d{2}\b")
_DG_CURRENCY_RE = re.compile(r"(?i)(?:\$\s*\d|\b\d[\d,]*\s*(?:mmk|kyats?|usd|dollars?)\b)")
_DG_RECORDING_RE = re.compile(r"(?i)\b(recorded|recording|audio|video)\b")
_Q_DURATION_RE = re.compile(r"\b(\d+)\s*[- ]?\s*(months?|years?|weeks?|days?)\b", re.IGNORECASE)
_Q_GROUP_RE = re.compile(r"(?i)(?:\bgroup\s*\d+\b|→\s*group|->\s*group)")

_STOPWORDS = {
    "what", "which", "when", "where", "who", "whom", "whose", "why", "how",
    "is", "are", "was", "were", "be", "been", "being", "do", "does", "did",
    "have", "has", "had", "you", "your", "yours", "we", "our", "ours",
    "they", "their", "theirs", "he", "she", "his", "her", "hers", "it", "its",
    "the", "and", "for", "with", "from", "about", "this", "that", "these",
    "those", "there", "here", "will", "would", "can", "could", "should",
    "please", "per", "each", "every", "any", "some", "all", "more", "most",
    "other", "another", "often", "usually", "currently", "still", "ever",
    "never", "before", "after", "during", "over", "under", "into", "onto",
    "upon", "between", "among", "within", "without", "through", "across",
    "along", "toward", "towards", "against", "whether", "either", "neither",
    "both", "just", "only", "also", "very", "really", "much", "many", "few",
    "less", "least", "first", "last", "next", "own", "same", "different",
    "not", "no", "yes", "one", "two", "three", "four", "five", "six",
    "seven", "eight", "nine", "ten", "a", "an", "by", "of", "to", "in",
    "on", "at", "as", "or", "if", "but", "so", "than", "then", "once",
    "twice", "via", "understand", "explore", "identify", "assess", "examine",
    "determine", "learn", "research", "study", "project", "employee",
    "employees", "respondent", "respondents", "client",
}
_GENERIC_FIRST_WORDS = {"use", "like", "want", "need", "think", "feel",
                        "work", "buy", "get", "take", "make", "give"}


def _self_check_result(check_id, severity, status, description, evidence, recommendation):
    """One self-check result. severity/status are 'fail' or 'warning' for
    issues; only issues are returned (an empty list means all checks
    passed)."""
    return {"id": check_id, "severity": severity, "status": status,
            "description": description, "evidence": evidence,
            "recommendation": recommendation}


def _collect_reference_text(brief, design):
    """All brief + design free text, lowercased — the only place an AI draft
    may take facts from. A value found here is approved; anything else the
    draft states is possibly invented."""
    parts = []
    for src in (brief or {}, design or {}):
        if not isinstance(src, dict):
            continue
        for key in ("client_name", "project_code", "background", "objectives",
                    "target_audience", "scope", "discussion_guide",
                    "timeline_start", "timeline_end", "goal", "target",
                    "approach", "rationale", "screening_criteria",
                    "recruitment_criteria", "deliverables"):
            v = src.get(key)
            if isinstance(v, str) and v.strip():
                parts.append(v)
            elif isinstance(v, (list, tuple)):
                parts.extend(str(x) for x in v if str(x).strip())
        for coll in ("personas", "quotas"):
            for item in src.get(coll) or []:
                if isinstance(item, dict):
                    parts.extend(str(x) for x in item.values() if str(x).strip())
    return " ".join(parts).lower()


def _content_words(text, min_len=3):
    """Lowercase content words (English) — function words removed. Used for
    the weak keyword-overlap checks only; a match is a signal, never proof
    of semantic correctness."""
    words = re.findall(r"[a-z0-9]+", str(text or "").lower())
    return [w for w in words if len(w) >= min_len and w not in _STOPWORDS]


def _objective_items(objectives):
    """Brief objectives as a list of strings (string with newlines or a
    list both work); leading numbering stripped."""
    if isinstance(objectives, str):
        items = [x.strip() for x in re.split(r"[\n;]+", objectives) if x.strip()]
    elif isinstance(objectives, (list, tuple)):
        items = [str(x).strip() for x in objectives if str(x).strip()]
    else:
        items = []
    out = []
    for it in items:
        it = re.sub(r"^\s*(?:\d+[.)]|[-•])\s*", "", it)
        if it:
            out.append(it)
    return out


def _parse_ymd(value):
    """YYYY-MM-DD text → datetime.date, or None when empty/unparseable."""
    try:
        return datetime.date.fromisoformat(str(value or "").strip()[:10])
    except Exception:
        return None


def _show_self_check_results(results, label_en, label_mm):
    """Render self-check results under an editor (warnings only — never
    blocks saving). Mirrors the pre-export checks pattern: issues as
    warnings, a success line when everything passed. v3.32 (Fix 1):
    fail-level items also render as warnings (amber), never as red
    errors — a red box looks like saving is blocked, but these checks
    are recommendations only and saving is never blocked. The severity
    data and the counts in the header are unchanged; display only."""
    if not results:
        st.success(T(f"{label_en}: all checks passed.", f"{label_mm}: စစ်ဆေးမှု အားလုံး အောင်တယ်။"))
        return
    _fails = [r for r in results if r.get("severity") == "fail"]
    _warns = [r for r in results if r.get("severity") == "warning"]
    st.caption(T(f"{label_en}: {len(_fails)} failed · {len(_warns)} warning(s) — checks are recommendations only; saving is never blocked.",
                 f"{label_mm}: {len(_fails)} ခု မအောင်ဘူး · {len(_warns)} ခု သတိပေးချက် — စစ်ဆေးမှုက အကြံပြုချက်ပဲ၊ သိမ်းတာကို ဘယ်တော့မှ မတားဘူး။"))
    for r in results:
        _msg = f"{r.get('id', '')}: {r.get('description', '')} Evidence: {r.get('evidence', '')} Fix: {r.get('recommendation', '')}"
        st.warning(_msg)


def _design_check_verdict(results):
    """Verdict for one instrument's self-check results: PASS = no issues,
    IMPROVE = warnings only, FAIL = at least one fail-level issue.
    Returns (verdict, n_fail, n_warn). Pure function — nothing stored."""
    _fails = [r for r in (results or []) if r.get("severity") == "fail"]
    _warns = [r for r in (results or []) if r.get("severity") == "warning"]
    if _fails:
        return "FAIL", len(_fails), len(_warns)
    if _warns:
        return "IMPROVE", 0, len(_warns)
    return "PASS", 0, 0


def _show_design_checks_summary(dg_text, qdata, design, brief, session_minutes):
    """v3.32 (P13): one 'Design checks' summary on the Research Design
    page, aggregating the three self-check engines. Verdicts are
    recomputed fresh from the current text on every render — never
    stored. Warnings only: the summary never blocks saving or exporting;
    the researcher keeps the final say. An instrument that has not been
    started yet shows 'not started yet' instead of a verdict."""
    _dg_started = bool(str(dg_text or "").strip())
    _q_list = []
    if isinstance(qdata, dict):
        _q_list = [q for q in (qdata.get("questions") or []) if isinstance(q, dict)]
    elif isinstance(qdata, list):
        _q_list = [q for q in qdata if isinstance(q, dict)]
    _fw_started = bool((design or {}).get("fieldwork_plan"))
    with st.expander(T("Design checks", "ဒီဇိုင်း စစ်ဆေးချက်")):
        st.caption(T("Checks are recommendations only — the researcher keeps the final say; saving is never blocked.",
                     "စစ်ဆေးမှုက အကြံပြုချက်ပဲ — ဆုံးဖြတ်ချက်က သုတေသီလက်ထဲမှာပဲ၊ သိမ်းတာကို ဘယ်တော့မှ မတားဘူး။"))
        _sections = [
            ("Questionnaire", "Questionnaire",
             _q_self_check({"questions": _q_list}, brief, design) if _q_list else None),
            ("Discussion Guide", "Discussion Guide",
             _dg_self_check(dg_text, brief, design, session_minutes) if _dg_started else None),
            ("Fieldwork Plan", "Fieldwork Plan",
             _fieldwork_self_check(design, brief) if _fw_started else None),
        ]
        for _en, _mm, _res in _sections:
            if _res is None:
                st.write("○ " + T(f"{_en}: not started yet — nothing to check.",
                                   f"{_mm}: မစရသေးဘူး — စစ်စရာ မရှိသေးဘူး။"))
                continue
            _verdict, _nf, _nw = _design_check_verdict(_res)
            if _verdict == "PASS":
                st.write("✓ " + T(f"{_en}: PASS — all checks passed.",
                                    f"{_mm}: အောင်တယ် — စစ်ဆေးမှု အားလုံး အောင်တယ်။"))
            elif _verdict == "IMPROVE":
                st.write("! " + T(f"{_en}: IMPROVE — 0 failed · {_nw} warning(s).",
                                    f"{_mm}: ပြင်ရန် — 0 ခု မအောင်ဘူး · {_nw} ခု သတိပေးချက်။"))
            else:
                st.write("✗ " + T(f"{_en}: FAIL — {_nf} failed · {_nw} warning(s).",
                                    f"{_mm}: မအောင်ဘူး — {_nf} ခု မအောင်ဘူး · {_nw} ခု သတိပေးချက်။"))


def _dg_self_check(dg_text, brief, design, session_minutes):
    """Deterministic checks on a Discussion Guide draft / saved guide.
    Returns a list of issue dicts (fail/warning); an empty list means all
    checks passed. Never uses Gemini."""
    results = []
    text = str(dg_text or "")
    low = text.lower()
    ref = _collect_reference_text(brief, design)
    # (a) section timings sum to the session length; (b) sequential numbers
    timed = []
    untimed = []
    for line in text.splitlines():
        line = line.strip()
        m = _DG_SECTION_TIMING_RE.match(line)
        if m:
            timed.append((int(m.group(1)), int(m.group(2))))
            continue
        m2 = _DG_SECTION_HEAD_RE.match(line)
        if m2:
            untimed.append(int(m2.group(1)))
    if not timed and not untimed:
        results.append(_self_check_result("DG-SECTIONS", "warning", "warning",
            "No numbered sections found — the guide has no '## Section N: ... (X Mins)' headings, so timings cannot be verified.",
            "No '## Section' headings in the guide.",
            "Write the guide in numbered sections with a timing in each heading, e.g. '## Section 1: Welcome (10 Mins)'."))
    else:
        all_nums = sorted([n for n, _ in timed] + untimed)
        if all_nums != list(range(1, len(all_nums) + 1)):
            results.append(_self_check_result("DG-SECTIONS", "fail", "fail",
                "Section numbers are not sequential.",
                f"Section numbers found: {all_nums}.",
                "Renumber the sections 1, 2, 3 … with no gaps or repeats."))
        if untimed:
            results.append(_self_check_result("DG-TIMING", "warning", "warning",
                "Some sections have no timing in the heading.",
                f"Sections without a timing: {sorted(untimed)}.",
                "Add a timing to every section heading, e.g. '(15 Mins)'."))
        if timed:
            total = sum(m for _, m in timed)
            if session_minutes and total != session_minutes:
                results.append(_self_check_result("DG-TIMING", "fail", "fail",
                    f"Section timings sum to {total} minutes, not the session length of {session_minutes} minutes.",
                    f"Timed sections: {timed}; sum = {total}.",
                    "Adjust the section timings so they sum exactly to the session length."))
    # (c) objective coverage — weak keyword overlap, warning only. A match
    # is a signal, not proof the objective is really covered.
    for obj in _objective_items((brief or {}).get("objectives")):
        keys = _content_words(obj, min_len=5)
        if not keys:
            continue
        if not any(k in low for k in keys):
            results.append(_self_check_result("DG-OBJECTIVES", "warning", "warning",
                "A brief objective is not reflected in the guide (keyword check — verify by reading).",
                f"Objective: {obj[:120]}",
                "Add a section or probes that cover this objective, or check that the wording differs."))
    # (d) invented dates / currency — a value the brief/design never states
    for d in sorted(set(_DG_DATE_RE.findall(text))):
        if d.lower() not in ref:
            results.append(_self_check_result("DG-INVENTED-DATE", "fail", "fail",
                "A date appears in the guide that the brief/design does not state.",
                f"Date found: {d}.",
                "Remove the date or replace it with a [Date] placeholder."))
    for cur in sorted(set(m.group(0) for m in _DG_CURRENCY_RE.finditer(text))):
        if cur.lower() not in ref:
            results.append(_self_check_result("DG-INVENTED-CURRENCY", "fail", "fail",
                "An amount appears in the guide that the brief/design does not state.",
                f"Amount found: {cur}.",
                "Remove the amount or replace it with a placeholder."))
    if _DG_RECORDING_RE.search(text):
        if not _DG_RECORDING_RE.search(ref) and "[Recording — confirm]" not in text:
            results.append(_self_check_result("DG-RECORDING", "warning", "warning",
                "The guide mentions recording, but the brief/design does not state recording and there is no [Recording — confirm] placeholder.",
                f"First match: {_DG_RECORDING_RE.search(text).group(0)}.",
                "Confirm whether the session is recorded; if unknown, use the [Recording — confirm] placeholder."))
    # (e) same-line EN+MM mixing. House placeholders [..] are English by
    # design, so they are stripped before counting; headings are structural.
    for i, line in enumerate(text.splitlines(), start=1):
        stripped = re.sub(r"\[[^\]]*\]", "", line)
        if stripped.strip().startswith("#"):
            continue
        mm = len(re.findall(r"[\u1000-\u109F]", stripped))
        lat = len(re.findall(r"[A-Za-z]", stripped))
        if mm >= 5 and lat >= 5:
            results.append(_self_check_result("DG-LANGUAGE", "warning", "warning",
                "One line mixes English and Myanmar — keep one language per line.",
                f"Line {i}: {line.strip()[:120]}",
                "Split the line or rewrite it in one language."))
    # (f) venue / date placeholders (v3.30 live re-test: the guide had none)
    if "[Venue]" not in text and "venue" not in ref:
        results.append(_self_check_result("DG-PLACEHOLDER-VENUE", "warning", "warning",
            "Venue not stated — the guide has no [Venue] placeholder.",
            "No [Venue] in the guide and no venue in the brief/design.",
            "Add a [Venue] placeholder to the guide."))
    if "[Date]" not in text and not ((brief or {}).get("timeline_start") or (brief or {}).get("timeline_end")):
        results.append(_self_check_result("DG-PLACEHOLDER-DATE", "warning", "warning",
            "Date not stated — the guide has no [Date] placeholder.",
            "No [Date] in the guide and no timeline dates in the brief.",
            "Add a [Date] placeholder to the guide."))
    return results


def _dg_parse(dg_text):
    """Parse DG markup into a list of blocks. Unknown lines become plain
    paragraphs — the parser never drops text."""
    blocks = []
    lines = str(dg_text or "").splitlines()
    i = 0
    while i < len(lines):
        raw = lines[i]
        line = raw.strip()
        i += 1
        if not line:
            continue
        if line == "[TABLE]":
            rows = []
            while i < len(lines):
                tline = lines[i].strip()
                i += 1
                if tline == "[/TABLE]":
                    break
                if tline:
                    rows.append([c.strip() for c in tline.split("|")])
            if rows:
                blocks.append({"kind": "table", "rows": rows})
            continue
        if line.startswith("# "):
            blocks.append({"kind": "title", "text": line[2:].strip()})
        elif line.startswith("## "):
            blocks.append({"kind": "h2", "text": line[3:].strip()})
        elif line.startswith("### "):
            blocks.append({"kind": "h3", "text": line[4:].strip()})
        elif line.lower().startswith("objective:"):
            blocks.append({"kind": "objective", "text": line[len("Objective:"):].strip()})
        elif line.startswith("> "):
            blocks.append({"kind": "instruction", "text": line[2:].strip()})
        elif raw.startswith("  - ") or raw.startswith("\t- "):
            blocks.append({"kind": "bullet", "text": line[2:].strip(), "level": 1})
        elif line.startswith("- "):
            blocks.append({"kind": "bullet", "text": line[2:].strip(), "level": 0})
        else:
            blocks.append({"kind": "para", "text": line})
    return blocks


def _dg_shade_cell(cell, fill):
    """Fill a table cell (amber section heading, as in the sample guide)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def dg_to_docx(dg_text, title_text, out_path):
    """Render DG markup to a Word file in the house format: title, method
    line, Welcome script, amber section-heading table rows with bold
    objectives, bold group headings, bold+italic instructions, italic
    notes, bulleted questions with nested probes, tables, closing."""
    doc = Document()
    blocks = _dg_parse(dg_text)
    seen_title = False
    for b in blocks:
        kind = b["kind"]
        if kind == "title":
            doc.add_heading(b["text"], level=0)
            seen_title = True
        elif kind == "h2":
            text = b["text"]
            if text.lower().startswith("section "):
                table = doc.add_table(rows=1, cols=1)
                table.style = "Table Grid"
                cell = table.rows[0].cells[0]
                cell.text = ""
                p = cell.paragraphs[0]
                run = p.add_run(text)
                run.bold = True
                _dg_shade_cell(cell, DG_SECTION_FILL)
            else:
                p = doc.add_paragraph()
                run = p.add_run(text)
                run.bold = True
        elif kind == "objective":
            p = doc.add_paragraph()
            run = p.add_run(b["text"])
            run.bold = True
        elif kind == "h3":
            p = doc.add_paragraph()
            run = p.add_run(b["text"])
            run.bold = True
        elif kind == "instruction":
            p = doc.add_paragraph()
            run = p.add_run(b["text"])
            run.italic = True
            if not b["text"].lstrip().startswith("(Note:"):
                run.bold = True
        elif kind == "bullet":
            style = "List Bullet 2" if b.get("level") == 1 else "List Bullet"
            try:
                doc.add_paragraph(b["text"], style=style)
            except Exception:
                doc.add_paragraph(("  " if b.get("level") == 1 else "") + "• " + b["text"])
        elif kind == "table":
            rows = b["rows"]
            table = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            table.style = "Table Grid"
            for ri, row in enumerate(rows):
                for ci, val in enumerate(row):
                    cell = table.rows[ri].cells[ci]
                    cell.text = ""
                    p = cell.paragraphs[0]
                    run = p.add_run(val)
                    if ri == 0:
                        run.bold = True
        else:  # para
            doc.add_paragraph(b["text"])
    if not seen_title:
        doc.add_heading(title_text, level=0)
        doc.add_paragraph("Market Research AI — ResearchFlow")
    doc.save(out_path)
    return out_path


def _dg_to_markdown(dg_text):
    """Light conversion of DG markup to Markdown for the in-app preview.
    Section headings become ### headings, objectives bold, instructions
    quotes, tables become Markdown tables."""
    out = []
    in_table = False
    for b in _dg_parse(dg_text):
        kind = b["kind"]
        if kind == "title":
            out.append(f"# {b['text']}")
        elif kind == "h2":
            out.append(f"### {b['text']}")
        elif kind == "objective":
            out.append(f"**{b['text']}**")
        elif kind == "h3":
            out.append(f"**{b['text']}**")
        elif kind == "instruction":
            out.append(f"> *{b['text']}*")
        elif kind == "bullet":
            out.append(("  - " if b.get("level") == 1 else "- ") + b["text"])
        elif kind == "table":
            rows = b["rows"]
            if rows:
                out.append("| " + " | ".join(rows[0]) + " |")
                out.append("| " + " | ".join(["---"] * len(rows[0])) + " |")
                for row in rows[1:]:
                    out.append("| " + " | ".join(row) + " |")
            in_table = False
        else:
            out.append(b["text"])
    return "\n\n".join(out)


def _xlsform_slug(text):
    """Slug for XLSForm names: lowercase, non-alphanumeric → underscore."""
    return re.sub(r"[^a-z0-9]+", "_", str(text or "").strip().lower()).strip("_")


def _q_normalize_text(s):
    """Lowercased question text with punctuation/whitespace stripped — for
    duplicate detection."""
    s = str(s or "").lower()
    s = re.sub(r"[^\w\s]", " ", s, flags=re.UNICODE)
    return " ".join(s.split())


def _q_content_stem(text):
    """First 3 content words of a question — the 'stem' used for the
    duplicate-topic check. A stem match is a heuristic signal, not proof
    two questions are the same."""
    return _content_words(text, min_len=3)[:3]


# v3.32 (Fix 2): screener topics, so differently-worded questions about
# the same concept still flag as possible duplicates. The stem check
# matches shared words only ('old' vs 'age' share no stem, so the live
# TEST screener's Q2 'How old are you?' + Q3 'Which age bracket…?' was
# missed). Trigger words are matched as whole words in the normalized
# question text; phrases are matched as substrings. Deliberately narrow:
# 'years' alone is NOT an age trigger ('years at a company' is tenure, not
# age) — only 'years old' / 'date of birth' phrases count.
_Q_TOPIC_MAP = {
    "age": {"age", "old", "bracket", "brackets", "born", "birth", "dob"},
    "gender": {"gender", "male", "female"},
}
_Q_TOPIC_PHRASES = {
    "age": {"years old", "date of birth"},
}


def _q_topics(text):
    """Topics a question asks about (e.g. 'age', 'gender') from the
    synonym map above. Returns a set of topic names (empty when none)."""
    _norm = _q_normalize_text(text)
    _words = set(_norm.split())
    _topics = set()
    for _topic, _triggers in _Q_TOPIC_MAP.items():
        if _words & _triggers:
            _topics.add(_topic)
    for _topic, _phrases in _Q_TOPIC_PHRASES.items():
        if any(_ph in _norm for _ph in _phrases):
            _topics.add(_topic)
    return _topics


def _q_self_check(qdata, brief, design):
    """Deterministic checks on a questionnaire / screener draft or saved
    questionnaire. Returns a list of issue dicts (fail/warning); an empty
    list means all checks passed. Never uses Gemini."""
    results = []
    if isinstance(qdata, list):
        questions = [q for q in qdata if isinstance(q, dict)]
    elif isinstance(qdata, dict):
        questions = [q for q in (qdata.get("questions") or []) if isinstance(q, dict)]
    else:
        questions = []
    methods = (design or {}).get("methods") or []
    screener_mode = "Survey" not in methods
    has_groups = bool((design or {}).get("quotas"))
    ref = _collect_reference_text(brief, design)
    q_lang = str((design or {}).get("questionnaire_language", "Myanmar") or "Myanmar")
    for idx, q in enumerate(questions):
        code = str(q.get("code") or f"Q{idx + 1}").strip() or f"Q{idx + 1}"
        section = str(q.get("section") or "").strip()
        q_en = str(q.get("question_en") or "").strip()
        q_mm = str(q.get("question_mm") or "").strip()
        outcome = str(q.get("outcome") or "").strip()
        qtype = str(q.get("type") or "").strip()
        # (a) discussion question in a screener (Qual/FGD without Survey)
        if screener_mode:
            if not section:
                results.append(_self_check_result("Q-SECTION-MISSING", "warning", "warning",
                    "A question has no section — in a screener every question belongs to the Screening section.",
                    f"{code}: {q_en[:100]}",
                    "Set the section to Screening, or move the question to the Discussion Guide."))
            elif section.lower() != "screening":
                results.append(_self_check_result("Q-SCREENER-SECTION", "fail", "fail",
                    "A discussion question is in the screener — it belongs in the Discussion Guide, not the screener.",
                    f"{code} (section: {section}): {q_en[:100]}",
                    "Move this question to the Discussion Guide."))
        # (b) missing outcome rule
        if not outcome:
            results.append(_self_check_result("Q-OUTCOME-MISSING", "fail", "fail",
                "A question has no outcome rule — every question must say Continue or Terminate.",
                f"{code}: {q_en[:100]}",
                "Add an outcome rule (Continue / Terminate) to this question."))
        # (c) group assignment without approved quotas/groups
        if outcome and _Q_GROUP_RE.search(outcome) and not has_groups:
            results.append(_self_check_result("Q-GROUP-ASSIGNMENT", "fail", "fail",
                "A group assignment appears in an outcome, but the design lists no quotas or groups.",
                f"{code}: outcome '{outcome[:120]}'",
                "Remove the group assignment (outcome Continue / Terminate only) or add the approved groups to the design."))
        # (d) possibly invented duration criterion — a number + time unit
        # (e.g. '6 months') that the brief/design never states
        _dur_text = " ".join([q_en, str(q.get("options_en") or ""), outcome,
                              str(q.get("hint_en") or "")])
        for m in _Q_DURATION_RE.finditer(_dur_text):
            _dur = f"{m.group(1)} {m.group(2).lower()}"
            _dur_sing = f"{m.group(1)} {m.group(2).lower().rstrip('s')}"
            _dur_hyp = f"{m.group(1)}-{m.group(2).lower()}"
            if _dur not in ref and _dur_sing not in ref and _dur_hyp not in ref:
                results.append(_self_check_result("Q-INVENTED-CRITERION", "warning", "warning",
                    "A time window in this question is not stated in the brief/design — it may be invented.",
                    f"{code}: '{m.group(0)}' in '{_dur_text[:120]}'",
                    "Remove the time window, or confirm it with the brief and add it to the design's screening criteria."))
                break
        # (e) sensitive demographic question terminating respondents
        _sensitive = (qtype == "observed") or ("gender" in q_en.lower()) or ("gender" in q_mm.lower())
        if _sensitive and "terminate" in outcome.lower():
            results.append(_self_check_result("Q-SENSITIVE-TERMINATE", "fail", "fail",
                "A sensitive demographic question disqualifies respondents.",
                f"{code} (type: {qtype or '—'}): outcome '{outcome[:100]}'",
                "Record sensitive demographics (gender, observed) — never Terminate on them unless the brief says so."))
        # (f) Myanmar text (Myanmar language only — in English mode the
        # Myanmar text is expected to be the same as the English text)
        if q_lang == "Myanmar" and (q_en or q_mm):
            if not q_mm:
                results.append(_self_check_result("Q-LANGUAGE-MM", "warning", "warning",
                    "A question has no Myanmar text.",
                    f"{code}: {q_en[:100]}",
                    "Add the Myanmar translation of this question."))
            elif q_mm == q_en:
                results.append(_self_check_result("Q-LANGUAGE-MM", "warning", "warning",
                    "The Myanmar text is identical to the English text.",
                    f"{code}: {q_en[:100]}",
                    "Translate this question into Myanmar."))
            elif not _NON_EN_RE.search(q_mm):
                results.append(_self_check_result("Q-LANGUAGE-MM", "warning", "warning",
                    "The Myanmar text contains no Myanmar script.",
                    f"{code}: {q_mm[:100]}",
                    "Translate this question into Myanmar."))
    # (g) duplicate questions — identical normalized text, the same
    # first content word with highly overlapping stems (e.g. numeric age +
    # age bracket), or the same screener topic via the synonym map
    # (v3.32: 'How old are you?' vs 'Which age bracket…?' share the
    # 'age' topic though they share no stem word). Warning only: stems
    # and topics are heuristics.
    _norms = []
    for idx, q in enumerate(questions):
        code = str(q.get("code") or f"Q{idx + 1}").strip() or f"Q{idx + 1}"
        _t = _q_normalize_text(q.get("question_en") or q.get("question_mm"))
        _norms.append((code, _t, _q_content_stem(q.get("question_en") or q.get("question_mm")),
                       _q_topics(q.get("question_en") or q.get("question_mm"))))
    for i in range(len(_norms)):
        for j in range(i + 1, len(_norms)):
            _ci, _ti, _si, _topi = _norms[i]
            _cj, _tj, _sj, _topj = _norms[j]
            if _ti and _ti == _tj:
                results.append(_self_check_result("Q-DUPLICATE", "warning", "warning",
                    "Two questions have identical text.",
                    f"{_ci} and {_cj}: '{_ti[:100]}'",
                    "Keep one question and remove the duplicate."))
            elif (_si and _sj and _si[0] == _sj[0]
                    and _si[0] not in _GENERIC_FIRST_WORDS
                    and len(set(_si) | set(_sj)) <= 4):
                results.append(_self_check_result("Q-DUPLICATE", "warning", "warning",
                    "Two questions may ask the same thing (same topic stem).",
                    f"{_ci} and {_cj} both ask about '{_si[0]}'.",
                    "Check whether both are needed; merge them if they ask the same thing."))
            elif _topi and _topi & _topj:
                _shared = sorted(_topi & _topj)[0]
                results.append(_self_check_result("Q-DUPLICATE", "warning", "warning",
                    "Two questions may ask the same thing (same topic).",
                    f"{_ci} and {_cj} both ask about '{_shared}'.",
                    "Check whether both are needed; merge them if they ask the same thing."))
    return results


def _questionnaire_empty_save_guard(new_questions, pending_draft, saved_questionnaire):
    """Mirror the DG empty-save guard (v3.29): never destroy a draft or a
    saved questionnaire with an empty save. Returns (allow_save, en_text,
    mm_text): allow_save False means warn and keep everything."""
    if new_questions:
        return True, None, None
    _pending_qs = []
    if isinstance(pending_draft, dict):
        _pending_qs = pending_draft.get("questions") or []
    if _pending_qs:
        return False, ("The grid is empty but a new AI draft exists — it was NOT saved. "
                       "Click “AI Draft Questionnaire” again, or put the questions back in the grid, then Save."), (
                       "Grid ဗလာဖြစ်နေတယ်၊ ဒါပေမယ့် AI draft အသစ် ရှိတယ် — မသိမ်းလိုက်ဘူး။ "
                       "“AI Draft Questionnaire” ကို ပြန်နှိပ်ပါ၊ ဒါမှမဟုတ် မေးခွန်းတွေ grid ထဲ ပြန်ထည့်ပြီး Save နှိပ်ပါ။")
    _saved_qs = []
    if isinstance(saved_questionnaire, dict):
        _saved_qs = saved_questionnaire.get("questions") or []
    elif isinstance(saved_questionnaire, list):
        _saved_qs = saved_questionnaire
    if _saved_qs:
        return False, "The grid is empty — the saved questionnaire was kept, not erased.", \
            "Grid ဗလာဖြစ်နေတယ် — သိမ်းပြီးသား questionnaire ကို ဖျက်မပစ်ဘူး၊ ထားထားတယ်။"
    return False, "Nothing to save — the questionnaire is empty.", \
        "သိမ်းစရာ မရှိဘူး — questionnaire ဗလာဖြစ်နေတယ်။"


def _fieldwork_self_check(design, brief):
    """Deterministic checks on a saved Fieldwork Plan against Sampling and
    the Brief timeline. Returns a list of issue dicts (fail/warning); an
    empty list means all checks passed. Never uses Gemini."""
    results = []
    plan = [r for r in ((design or {}).get("fieldwork_plan") or []) if isinstance(r, dict)]
    sessions = 0
    try:
        sessions = int((design or {}).get("sessions_count") or 0)
    except Exception:
        sessions = 0
    methods = (design or {}).get("methods") or []
    # (a) planned rows vs approved session count
    if sessions > 0 and len(plan) != sessions:
        results.append(_self_check_result("FW-SESSION-COUNT", "warning", "warning",
            "The plan has a different number of sessions than Sampling approved.",
            f"Plan rows: {len(plan)}; sessions in Sampling: {sessions}.",
            "Add or remove plan rows so the count matches Sampling."))
    _start = _parse_ymd((brief or {}).get("timeline_start"))
    _end = _parse_ymd((brief or {}).get("timeline_end"))
    for row in plan:
        _sess = row.get("session")
        _label = f"Session {_sess}" if _sess not in (None, "") else "A plan row"
        # (b) method matches the approved methods
        _m = str(row.get("method") or "").strip()
        if _m and methods and _m not in methods:
            results.append(_self_check_result("FW-METHOD", "warning", "warning",
                "A plan row uses a method the design does not list.",
                f"{_label}: method '{_m}'; approved methods: {methods}.",
                "Change the row method to an approved one, or update the design methods."))
        # (c) date inside the brief timeline
        _d = _parse_ymd(row.get("date"))
        if _d:
            if _start and _d < _start:
                results.append(_self_check_result("FW-DATE-RANGE", "warning", "warning",
                    "A plan date is before the project timeline starts.",
                    f"{_label}: date {row.get('date')}; timeline starts {(brief or {}).get('timeline_start')}.",
                    "Move the session inside the timeline, or fix the timeline in the Brief."))
            elif _end and _d > _end:
                results.append(_self_check_result("FW-DATE-RANGE", "warning", "warning",
                    "A plan date is after the project timeline ends.",
                    f"{_label}: date {row.get('date')}; timeline ends {(brief or {}).get('timeline_end')}.",
                    "Move the session inside the timeline, or fix the timeline in the Brief."))
        # (d) moderator set without a seat (the save handler defaults new
        # rows to Seat 1; this catches stored rows from before that rule)
        if str(row.get("moderator") or "").strip() and not str(row.get("moderator_seat") or "").strip():
            results.append(_self_check_result("FW-MODERATOR-SEAT", "warning", "warning",
                "A moderator is set but no seat is given.",
                f"{_label}: moderator '{str(row.get('moderator')).strip()}'.",
                "Set the moderator seat to Seat 1."))
    return results


def _parse_questionnaire_json(text):
    """Parse the AI questionnaire draft (JSON object) into the stored
    structure. Returns (data, error): data is a dict with intro_en/intro_mm/
    closing_en/closing_mm/header_fields/questions, error is "" on success.
    Tolerates a bare list (old format) and JSON wrapped in other text."""
    raw = str(text or "").strip()
    data = None
    try:
        data = json.loads(raw)
    except Exception:
        start = raw.find("{")
        end = raw.rfind("}")
        if start >= 0 and end > start:
            try:
                data = json.loads(raw[start:end + 1])
            except Exception:
                data = None
    if data is None:
        start = raw.find("[")
        end = raw.rfind("]")
        if start >= 0 and end > start:
            try:
                data = {"questions": json.loads(raw[start:end + 1])}
            except Exception:
                data = None
    if not isinstance(data, dict):
        return None, "Could not read the questionnaire JSON — the draft is shown below; fix it and save."
    questions = data.get("questions")
    if not isinstance(questions, list):
        return None, "The questionnaire has no questions list — the draft is shown below; fix it and save."
    clean = []
    for q in questions:
        if not isinstance(q, dict):
            continue
        qtext_en = str(q.get("question_en", q.get("question", "")) or "").strip()
        qtext_mm = str(q.get("question_mm", "") or "").strip()
        if not qtext_en and not qtext_mm:
            continue
        qtype = str(q.get("type", "open_text") or "open_text").strip()
        if qtype not in QUESTION_TYPES:
            qtype = "open_text"
        _req = q.get("required", False)
        if isinstance(_req, str):
            _req = _req.strip().lower() in {"true", "yes", "1"}
        clean.append({
            "code": str(q.get("code", "") or "").strip(),
            "name": _xlsform_slug(q.get("name", "") or q.get("code", "")),
            "section": str(q.get("section", "") or "").strip(),
            "question_en": qtext_en,
            "question_mm": qtext_mm,
            "type": qtype,
            "options_en": str(q.get("options_en", q.get("options", "")) or "").strip(),
            "options_mm": str(q.get("options_mm", "") or "").strip(),
            "outcome": str(q.get("outcome", "") or "").strip(),
            "hint_en": str(q.get("hint_en", "") or "").strip(),
            "hint_mm": str(q.get("hint_mm", "") or "").strip(),
            "required": bool(_req),
            "appearance": str(q.get("appearance", "") or "").strip(),
            "relevant": str(q.get("relevant", "") or "").strip(),
            "constraint": str(q.get("constraint", "") or "").strip(),
            "constraint_message": str(q.get("constraint_message", "") or "").strip(),
        })
    header = data.get("header_fields")
    if not isinstance(header, list):
        header = []
    header = [str(h).strip() for h in header if str(h).strip()]
    return {
        "intro_en": str(data.get("intro_en", "") or ""),
        "intro_mm": str(data.get("intro_mm", "") or ""),
        "closing_en": str(data.get("closing_en", "") or ""),
        "closing_mm": str(data.get("closing_mm", "") or ""),
        "header_fields": header,
        "questions": clean,
    }, ""


def _ed_bool(v):
    """data_editor checkbox cell → bool (NaN/None become False — note that
    bool(float('nan')) is True, so NaN must be caught first)."""
    try:
        if pd.isna(v):
            return False
    except Exception:
        pass
    return bool(v)


def _ed_str(v):
    """data_editor cell → clean string (NaN/None become '')."""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    return str(v).strip() if v is not None else ""


def _ed_int(v, default=0):
    """data_editor cell → int (NaN/None/'' become default)."""
    try:
        if pd.isna(v):
            return default
    except Exception:
        pass
    try:
        return int(float(v))
    except Exception:
        return default


# --- Kobo XLSForm export (v3.25, Stage 2) ---
# The questionnaire maps to a KoboToolbox XLSForm workbook (survey +
# choices + settings) in the format of the CLT sample form: survey columns
# type / name / label::English (en) / label::Myanmar (my) / hint::English
# (en) / hint::Myanmar (my) / required / appearance / relevant /
# repeat_count / constraint / constraint_message; choices columns
# list_name / name / label::English (en) / label::Myanmar (my) / order;
# settings id_string / version / default language. Sections become
# begin_group/end_group (field-list); a section named "Repeat: ..." becomes
# begin_repeat/end_repeat with a blank repeat_count (set the count in Kobo).
XLSFORM_SURVEY_HEADER = ["type", "name", "label::English (en)", "label::Myanmar (my)",
                         "hint::English (en)", "hint::Myanmar (my)", "required", "appearance",
                         "relevant", "repeat_count", "constraint", "constraint_message"]
XLSFORM_CHOICES_HEADER = ["list_name", "name", "label::English (en)", "label::Myanmar (my)", "order"]


def _design_prompt_context(brief, design):
    """Shared brief + design context block for the Stage 2 AI drafts.
    Only non-empty fields are included — nothing is invented."""
    b = []
    for key, label in [("client_name", "Client"), ("project_code", "Project code"),
                       ("background", "Background"), ("objectives", "Objectives"),
                       ("target_audience", "Target audience"), ("scope", "Scope"),
                       ("discussion_guide", "Discussion Guide outline from the brief")]:
        v = str(brief.get(key, "") or "").strip()
        if v:
            b.append(f"{label}: {v}")
    _tl = [str(brief.get("timeline_start", "") or "").strip(),
           str(brief.get("timeline_end", "") or "").strip()]
    _tl = [x for x in _tl if x]
    if _tl:
        b.append("Timeline: " + " – ".join(_tl))
    if brief.get("deliverables"):
        b.append("Deliverables: " + ", ".join(brief["deliverables"]))
    d = []
    if str(design.get("goal", "") or "").strip():
        d.append("Research goal: " + str(design["goal"]).strip())
    if str(design.get("target", "") or "").strip():
        d.append("Target: " + str(design["target"]).strip())
    if design.get("approach"):
        d.append("Approach: " + str(design["approach"]))
    if design.get("methods"):
        d.append("Methods: " + ", ".join(design["methods"]))
    if str(design.get("rationale", "") or "").strip():
        d.append("Why this approach: " + str(design["rationale"]).strip())
    if (design.get("sample_size") or 0) > 0:
        d.append(f"Sample size: {int(design['sample_size'])}")
    if (design.get("sessions_count") or 0) > 0:
        d.append(f"Sessions: {int(design['sessions_count'])}")
    if (design.get("participants_per_session") or 0) > 0:
        d.append(f"Participants per session: {int(design['participants_per_session'])}")
    for p in design.get("personas") or []:
        if isinstance(p, dict) and str(p.get("name", "") or "").strip():
            _pd = f"Persona: {p['name'].strip()}"
            if str(p.get("description", "") or "").strip():
                _pd += f" — {p['description'].strip()}"
            if str(p.get("value_framing", "") or "").strip():
                _pd += f" (value framing: {p['value_framing'].strip()})"
            d.append(_pd)
    for qq in design.get("quotas") or []:
        if isinstance(qq, dict) and str(qq.get("segment", "") or "").strip():
            _qd = f"Quota: {qq['segment'].strip()}"
            if str(qq.get("share", "") or "").strip():
                _qd += f" — {qq['share'].strip()}"
            if str(qq.get("notes", "") or "").strip():
                _qd += f" ({qq['notes'].strip()})"
            d.append(_qd)
    if str(design.get("screening_criteria", "") or "").strip():
        d.append("Screening criteria: " + str(design["screening_criteria"]).strip())
    if str(design.get("recruitment_criteria", "") or "").strip():
        d.append("Recruitment notes: " + str(design["recruitment_criteria"]).strip())
    out = ["Client brief:\n" + ("\n".join(b) if b else "(no brief saved yet)"),
           "Research design:\n" + ("\n".join(d) if d else "(no design saved yet)")]
    return "\n\n".join(out)


# --- v3.33 (P14): AI second-pass review — OPTIONAL, user-triggered ONLY ---
# The deterministic checks (P6–P8) catch exact, checkable problems. This
# review covers the semantic judgements they cannot make: whether the
# questions really cover each objective in depth, whether probes follow
# logically, whether the wording fits the target audience, and whether
# the DG and the screener agree with each other. One Gemini request per
# click, only when the researcher clicks the button — never on render,
# never on save, never automatically. Results are recommendations only:
# nothing is auto-applied, the saved draft is never overwritten, and
# saving is never blocked. A provider failure (e.g. 503) shows one plain
# line and never crashes the page.
AI_REVIEW_UNAVAILABLE_EN = "AI review unavailable right now — try again later."
AI_REVIEW_UNAVAILABLE_MM = "AI review အခု မရသေးဘူး — ခဏနေမှ ပြန်စစ်ပါ။"


def _q_compact_text(qdata):
    """One line per question: code + section + English text + outcome.
    Compact on purpose — the review needs the shape of the screener,
    not a full re-print. Accepts the saved dict or a plain list."""
    if isinstance(qdata, list):
        _qs = qdata
    elif isinstance(qdata, dict):
        _qs = qdata.get("questions") or []
    else:
        _qs = []
    _lines = []
    for _q in _qs:
        if not isinstance(_q, dict):
            continue
        _code = str(_q.get("code") or "").strip()
        _sec = str(_q.get("section") or "").strip()
        _txt = str(_q.get("question_en") or _q.get("question_mm") or "").strip()
        _out = str(_q.get("outcome") or "").strip()
        if not _txt and not _code:
            continue
        _lines.append(f"{_code} [{_sec}] {_txt}" + (f" (Outcome: {_out})" if _out else ""))
    return "\n".join(_lines)


def _dg_section_titles(dg_text):
    """Section header lines of a Discussion Guide ("## Section N: ...")."""
    _titles = []
    for _line in str(dg_text or "").splitlines():
        _m = re.match(r"\s*##\s+(Section\s+\d+.*)", _line)
        if _m:
            _titles.append(_m.group(1).strip())
    return "\n".join(_titles)


def _ai_review_prompt(kind, brief, design, draft_text, other_text=""):
    """Review prompt: the project's own brief + design + the saved draft
    (+ a compact summary of the other instrument for consistency). The
    model is told to judge only what is in front of it and to reply in
    a fixed Issue/Why/Fix format."""
    _label = "Discussion Guide" if kind == "dg" else "Questionnaire / Screener"
    _other_label = ("Questionnaire / Screener (compact summary, for consistency only)"
                    if kind == "dg" else "Discussion Guide section titles (for consistency only)")
    _parts = [
        "You are a senior market-research consultant reviewing a draft instrument before fieldwork.",
        "Judge ONLY what is in the brief, the design and the draft below. Do not invent facts, people, dates, venues or fees.",
        "Check these semantic points (the programmatic checks already cover timings, counts and routing — do NOT repeat them):",
        "1. Does every brief objective get covered IN DEPTH, not just mentioned once?",
        "2. Do the probes/questions follow logically from the objective they serve?",
        "3. Is the wording right for the stated target audience (plain, everyday language)?",
        "4. Does this draft agree with the other instrument (no contradictions, no question that belongs in the other one)?",
        _design_prompt_context(brief, design),
        f"Draft to review ({_label}):\n" + (str(draft_text or "").strip()[:12000] or "(empty)"),
    ]
    if str(other_text or "").strip():
        _parts.append(f"Other instrument — {_other_label}:\n" + str(other_text).strip()[:4000])
    _parts.append("Reply as a numbered list. Each item exactly in this format, one item per block:\nIssue: <what is wrong>\nWhy: <why it matters>\nFix: <what to change>\nIf nothing is wrong, reply exactly: No issues found.\nNo other text.")
    return "\n\n".join(_parts)


def _parse_ai_review(text):
    """Parse the Issue/Why/Fix list into [{issue, why, fix}]. An empty
    list means the model found no issues. Unparseable text is returned
    as one item so nothing the model said is silently dropped."""
    _text = str(text or "").strip()
    if not _text:
        return []
    if _text.lower().startswith("no issues found"):
        return []
    _items = []
    for _m in re.finditer(r"Issue:\s*(.*?)\n\s*Why:\s*(.*?)\n\s*Fix:\s*(.*?)(?=\n\s*\d+[.)]\s*Issue:|\n\s*Issue:|\Z)",
                          _text, re.DOTALL):
        _items.append({"issue": _m.group(1).strip(), "why": _m.group(2).strip(), "fix": _m.group(3).strip()})
    if not _items:
        # Fallback: numbered items without the exact labels, or plain text.
        _chunks = [c.strip() for c in re.split(r"\n\s*\d+[.)]\s+", _text) if c.strip()]
        if len(_chunks) > 1:
            for _c in _chunks:
                _items.append({"issue": _c[:1000], "why": "", "fix": ""})
        else:
            _items.append({"issue": _text[:2000], "why": "", "fix": ""})
    return _items


def _run_ai_review(kind, brief, design, draft_text, other_text=""):
    """One Gemini call for a semantic review. Returns (items, error):
    items is the parsed recommendation list, error is a plain one-line
    message when the provider is unavailable (never raises)."""
    try:
        _prompt = _ai_review_prompt(kind, brief, design, draft_text, other_text)
        _text, _model_used = ask_gemini(_prompt)
    except Exception:
        return [], AI_REVIEW_UNAVAILABLE_EN
    if not _text:
        return [], AI_REVIEW_UNAVAILABLE_EN
    return _parse_ai_review(_text), ""


def questionnaire_to_xlsform(qdata, title_text, out_path):
    """Export the saved questionnaire as a Kobo XLSForm workbook.
    Returns (out_path, stats) or (None, error) when openpyxl is missing.
    Type mapping: single_select → select_one; multi_select → select_multiple;
    ranking_top3 → select_multiple + constraint count-selected(.) = 3;
    likert_1_5 / rating → select_one + appearance likert (choices 1-5 unless
    options given); open_text → text; numeric → integer; date → date;
    note → note; observed → text (or select_one when options exist — the
    recruiter records what they see); contact → two text rows (<name>_name,
    <name>_phone). The screener's Terminate outcome has no XLSForm
    equivalent — it stays in the question's outcome text and in the relevant
    expression when one is given; no skip logic is invented. Header fields
    export as date (FGD date), select_one Yes/No (Confirmation), else text.
    Intro/closing export as note rows."""
    try:
        import openpyxl
    except ImportError:
        return None, "openpyxl is not installed — run this in PowerShell: .\\.venv\\Scripts\\python.exe -m pip install openpyxl"
    if isinstance(qdata, list):
        qdata = {"questions": qdata}
    if not isinstance(qdata, dict):
        qdata = {}
    questions = qdata.get("questions") or []
    if not isinstance(questions, list):
        questions = []
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "survey"
    ws.append(XLSFORM_SURVEY_HEADER)
    ch = wb.create_sheet("choices")
    ch.append(XLSFORM_CHOICES_HEADER)
    st_ = wb.create_sheet("settings")
    st_.append(["form_title", "id_string", "version", "default_language"])
    st_.append([title_text or "ResearchFlow Questionnaire",
                _xlsform_slug(title_text) or "researchflow", "1", "English (en)"])
    used_names = set()
    choice_rows = 0
    notes = []

    def _unique_name(base, fallback):
        name = _xlsform_slug(base) or fallback
        if name not in used_names:
            used_names.add(name)
            return name
        i = 2
        while f"{name}_{i}" in used_names:
            i += 1
        used_names.add(f"{name}_{i}")
        return f"{name}_{i}"

    def _add_choices(list_name, opts_en, opts_mm):
        nonlocal choice_rows
        for i, en in enumerate(opts_en):
            mm = opts_mm[i] if i < len(opts_mm) else en
            ch.append([list_name, str(i + 1), en, mm, ""])
            choice_rows += 1

    def _row(qtype, name, en="", mm="", hint_en="", hint_mm="", required="false",
             appearance="", relevant="", repeat_count="", constraint="", constraint_message=""):
        ws.append([qtype, name, en, mm, hint_en, hint_mm, required, appearance,
                   relevant, repeat_count, constraint, constraint_message])

    _row("start", "start")
    _row("end", "end")
    _row("start-geopoint", "start-geopoint")
    # Header / operational fields.
    for field in qdata.get("header_fields") or []:
        slug = _xlsform_slug(field)
        if not slug:
            continue
        if "date" in slug:
            _row("date", _unique_name(slug, "field"), field, field, required="false")
        elif "confirm" in slug:
            lname = _unique_name(slug, "field")
            _row(f"select_one {lname}", lname, field, field, required="false")
            _add_choices(lname, ["Yes", "No"], ["ဟုတ်ကဲ့", "မဟုတ်ဘူး"])
        else:
            _row("text", _unique_name(slug, "field"), field, field, required="false")
    # Intro script as a note row.
    if (qdata.get("intro_en") or "").strip() or (qdata.get("intro_mm") or "").strip():
        _row("note", _unique_name("intro", "intro"),
             qdata.get("intro_en", ""), qdata.get("intro_mm", ""), required="false")
    # Questions, grouped by section in first-appearance order.
    sections = []
    for q in questions:
        if not isinstance(q, dict):
            continue
        sec = str(q.get("section", "") or "").strip()
        if sec not in sections:
            sections.append(sec)
    has_terminate = False
    has_repeat = False
    has_contact = False
    has_observed = False
    for sec in sections:
        sec_questions = [q for q in questions if isinstance(q, dict)
                         and str(q.get("section", "") or "").strip() == sec]
        if not sec_questions:
            continue
        gname = _unique_name(_xlsform_slug(sec) or "section", "section")
        is_repeat = sec.lower().startswith("repeat:")
        if is_repeat:
            has_repeat = True
            _row("begin_repeat", gname, sec, sec, required="false", appearance="field-list")
        else:
            _row("begin_group", gname, sec, sec, required="false", appearance="field-list")
        for qi, q in enumerate(sec_questions):
            qname = _unique_name(q.get("name") or q.get("code") or f"q{qi + 1}", f"q{qi + 1}")
            q_en = str(q.get("question_en", "") or "")
            q_mm = str(q.get("question_mm", "") or "")
            qtype = str(q.get("type", "open_text") or "open_text")
            if qtype not in QUESTION_TYPES:
                qtype = "open_text"
            opts_en = [o.strip() for o in str(q.get("options_en", "") or "").split("|") if o.strip()]
            opts_mm = [o.strip() for o in str(q.get("options_mm", "") or "").split("|") if o.strip()]
            if not opts_mm:
                opts_mm = list(opts_en)
            hint_en = str(q.get("hint_en", "") or "")
            hint_mm = str(q.get("hint_mm", "") or "")
            required = "true" if q.get("required") else "false"
            appearance = str(q.get("appearance", "") or "")
            relevant = str(q.get("relevant", "") or "")
            constraint = str(q.get("constraint", "") or "")
            constraint_message = str(q.get("constraint_message", "") or "")
            outcome = str(q.get("outcome", "") or "")
            if "terminate" in outcome.lower():
                has_terminate = True
            if qtype == "single_select":
                _row(f"select_one {qname}", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
                _add_choices(qname, opts_en, opts_mm)
            elif qtype == "multi_select":
                _row(f"select_multiple {qname}", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
                _add_choices(qname, opts_en, opts_mm)
            elif qtype == "ranking_top3":
                if not constraint:
                    constraint = "count-selected(.) = 3"
                if not constraint_message:
                    constraint_message = "Please select exactly 3."
                _row(f"select_multiple {qname}", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
                _add_choices(qname, opts_en, opts_mm)
            elif qtype in ("likert_1_5", "rating"):
                if not appearance:
                    appearance = "likert"
                if not opts_en:
                    opts_en = ["1", "2", "3", "4", "5"]
                    opts_mm = list(opts_en)
                _row(f"select_one {qname}", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
                _add_choices(qname, opts_en, opts_mm)
            elif qtype == "open_text":
                _row("text", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
            elif qtype == "numeric":
                _row("integer", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
            elif qtype == "date":
                _row("date", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
            elif qtype == "note":
                _row("note", qname, q_en, q_mm, hint_en, hint_mm,
                     "false", appearance, relevant, "", "", "")
            elif qtype == "observed":
                has_observed = True
                if opts_en:
                    _row(f"select_one {qname}", qname, q_en, q_mm, hint_en, hint_mm,
                         required, appearance, relevant, "", constraint, constraint_message)
                    _add_choices(qname, opts_en, opts_mm)
                else:
                    _row("text", qname, q_en, q_mm, hint_en, hint_mm,
                         required, appearance, relevant, "", constraint, constraint_message)
            elif qtype == "contact":
                has_contact = True
                _row("text", f"{qname}_name", q_en + " — Name", (q_mm + " — နာမည်") if q_mm else q_en + " — Name",
                     hint_en, hint_mm, required, appearance, relevant, "", constraint, constraint_message)
                _row("text", f"{qname}_phone", q_en + " — Phone", (q_mm + " — ဖုန်း") if q_mm else q_en + " — Phone",
                     hint_en, hint_mm, required, appearance, relevant, "", constraint, constraint_message)
            else:
                _row("text", qname, q_en, q_mm, hint_en, hint_mm,
                     required, appearance, relevant, "", constraint, constraint_message)
        if is_repeat:
            _row("end_repeat", "", "", "", "", "", "", "", "", "", "", "")
        else:
            _row("end_group", "", "", "", "", "", "", "", "", "", "", "")
    # Closing thank-you as a note row.
    if (qdata.get("closing_en") or "").strip() or (qdata.get("closing_mm") or "").strip():
        _row("note", _unique_name("closing", "closing"),
             qdata.get("closing_en", ""), qdata.get("closing_mm", ""), required="false")
    if has_terminate:
        notes.append("Terminate outcomes are kept as text in the outcome column — "
                     "no skip logic was invented. Add relevant expressions in Kobo where a "
                     "Terminate must hide the rest of the form.")
    if has_repeat:
        notes.append("Repeat sections export with a blank repeat_count — set the count in Kobo.")
    if has_contact:
        notes.append("Contact questions export as two text rows (<name>_name, <name>_phone).")
    if has_observed:
        notes.append("Observed questions export as text (or select_one when options exist) — "
                     "the recruiter records what they see; nothing is asked.")
    wb.save(out_path)
    stats = {"questions": len(questions), "choice_rows": choice_rows,
             "groups": len(sections), "notes": notes}
    return out_path, stats


# Login gate: authentication is mandatory unless explicit local-only opt-in is set.
_MY_EMAIL = login_gate()

# --- v3.5 look: dark navy sidebar, white cards, blue accent (design reference) ---
# Design copy: the old CUSTOM_CSS / DARK_CSS blocks (blue theme) are removed.
# rf_design.apply_theme() draws the look. This small block keeps only
# (a) the functional rules the old CSS carried and (b) the few component
# classes the page bodies still print, recoloured to the black & white variables.
LEGACY_CSS = """<style>
/* --- functional rules kept from the old CSS ------------------------------ */
.stApp { font-synthesis: none; }
span[data-testid="stIconMaterial"], [data-testid="stIconMaterial"],
span[role="img"][translate="no"] { font-family: 'Material Symbols Rounded', sans-serif !important; }
[data-testid="stColumn"], [data-testid="stVerticalBlock"], [data-testid="stVerticalBlockBorderWrapper"] { min-width: 0; }
[data-testid="stLogoSpacer"] { display: none !important; }
[data-testid="stSidebarCollapseButton"] { visibility: visible !important; opacity: 1 !important; }
h1, h2, h3, [data-testid="stRadio"] { scroll-margin-top: 6rem; }
html, [data-testid="stMain"] { scroll-padding-top: 6rem; }
/* Myanmar script needs open line height (same values as before). */
[data-testid="stMarkdownContainer"] p, [data-testid="stMarkdownContainer"] li { line-height: 1.7; }
[data-testid="stWidgetLabel"] p, [data-testid="stWidgetLabel"] label { line-height: 1.7; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4 { line-height: 1.6; }
.stApp button, .stApp label { line-height: 1.8; }
/* wide pages (tables, reports) may use the full width */
.block-container { max-width: 82.5rem; }
/* --- stage line above a stage page ---------------------------------------- */
.rf-stage-line { display: flex; flex-wrap: wrap; align-items: center; gap: .5rem .8rem; margin: .6rem 0 .4rem;
  color: var(--rfd-text2); font-size: var(--rf-body); line-height: 1.7; }
.rf-stage-line b { color: var(--rfd-text); font-weight: 700; }
.rf-stage-line .rf-pill { background: var(--rfd-chip); color: var(--rfd-text); border-radius: 999px;
  padding: .1rem .75rem; font-size: var(--rf-small); font-weight: 600; }
.rf-stage-line .rf-pill.done { background: var(--rfd-ink); color: var(--rfd-on-ink); }
.st-key-rf_stagebar .rf-steps { margin: .2rem 0 .6rem; }
.st-key-rf_stagebar .rf-step-label { font-size: var(--rf-body); }
/* --- v4.12 (Phase 5): narrow-screen stage lines + phone-only note -------- */
/* Hidden on desktop; the @media (max-width: 640px) block below shows them. */
.rf-mobile-stagebar { display: none; }
.rf-mseg-row { display: flex; gap: .4rem; margin: .2rem 0 .5rem; }
.rf-mseg { flex: 1; height: 4px; border-radius: 999px; background: var(--rfd-line2); }
.rf-mseg.done { background: var(--rfd-ink2); }
.rf-mseg.current { background: var(--rfd-warn); }
[class*="st-key-rf_mstage_"] { display: none; }
.rf-mobile-note { display: none; }
/* --- dashboard stage cards (inside the "Stages" expander) ----------------- */
/* v3.81: the card IS the button now — no separate "Open stage" pill (Ko Soe
   picked cards-only). The button is styled as the card; the active stage's
   cyan border comes from a small <style> injected in the Dashboard branch,
   keyed by stage number. */
[class*="st-key-home_stage_"] button {
  min-height: 6rem !important; display: flex !important; align-items: flex-start !important;
  background: var(--rfd-card) !important; border: 1px solid var(--rfd-line) !important;
  border-radius: 0.875rem !important; padding: 0.75rem 1rem !important; box-shadow: none !important;
  text-align: left !important; justify-content: flex-start !important; white-space: normal !important;
  transition: border-color .2s ease, box-shadow .2s ease, transform .12s ease !important;
}
/* v3.84: cards lift on hover and press in on click, so the Dashboard feels tactile. */
[class*="st-key-home_stage_"] button:hover { border-color: var(--rfd-ink) !important; transform: translateY(-2px) !important; box-shadow: 0 4px 12px rgba(0,0,0,.06) !important; }
[class*="st-key-home_stage_"] button:active { transform: translateY(0) scale(.98) !important; box-shadow: none !important; }
[class*="st-key-home_stage_"] button p {
  text-align: left !important; color: var(--rfd-text) !important;
  font-size: var(--rf-body) !important; line-height: 1.6 !important; white-space: normal !important;
}
/* --- recent-activity table and badge -------------------------------------- */
.rf-table-wrap { overflow-x: auto; }
.rf-table { width: 100%; border-collapse: collapse; font-size: var(--rf-body); table-layout: fixed; }
.rf-table th:nth-child(1), .rf-table td:nth-child(1) { width: 26%; }
.rf-table th:nth-child(2), .rf-table td:nth-child(2) { width: 30%; }
.rf-table th:nth-child(3), .rf-table td:nth-child(3) { width: 24%; }
.rf-table th:nth-child(4), .rf-table td:nth-child(4) { width: 20%; }
.rf-table th { text-align: left; color: var(--rfd-text2); font-size: var(--rf-small); font-weight: 700; padding: 0.625rem 0.5rem;
  border-bottom: 1px solid var(--rfd-line2); line-height: 1.6; overflow: hidden; }
.rf-table td { padding: 0.5rem; border-bottom: 1px solid var(--rfd-line); color: var(--rfd-text); vertical-align: middle;
  line-height: 1.6; overflow: hidden; }
.rf-table td:nth-child(2) { white-space: nowrap; text-overflow: ellipsis; }
.rf-table tr:last-child td { border-bottom: none; }
.rf-badge { display: inline-block; padding: 2px 0.625rem; border-radius: 999px; font-size: var(--rf-small); font-weight: 700;
  background: var(--rfd-chip); color: var(--rfd-text); white-space: nowrap; }
.rf-side-user { color: var(--rfd-text2); font-size: var(--rf-body); line-height: 1.7; margin: .2rem 0 .4rem; }
@media (max-width: 900px) {
  div[data-testid="stHorizontalBlock"]:has([class*="st-key-home_stage_"]) { flex-wrap: wrap !important; }
  div[data-testid="stHorizontalBlock"]:has([class*="st-key-home_stage_"]) > [data-testid="stColumn"] { flex: 1 1 30% !important; min-width: 9.0625rem !important; }
  [data-testid="stHorizontalBlock"]:has(.rf-table-wrap) { flex-wrap: wrap !important; }
}
@media (max-width: 640px) {
  .st-key-rf_stagebar .rf-step-label { font-size: var(--rf-small); }
  /* v4.12 (Phase 5): desktop 3-box stage bar off, 3 short lines on. */
  div[data-testid="stHorizontalBlock"]:has([class*="st-key-rf_stagebar_"]) { display: none !important; }
  .rf-stagebar-pct { display: none !important; }
  .rf-mobile-stagebar { display: block; }
  [class*="st-key-rf_mstage_"] { display: block; }
  [class*="st-key-rf_mstage_"] button { min-height: 44px !important; white-space: normal !important; text-align: left; }
  /* accordion rows: touch target at least 44px (already 2.75rem; restated). */
  [class*="st-key-s2_row_"] button, [class*="st-key-s3_row_"] button { min-height: 44px !important; }
  /* sticky save-and-next: full-bleed at the bottom, thumb-height buttons. */
  [class*="st-key-rf_s2_nav"], [class*="st-key-rf_s3_nav"] { margin-left: -1rem !important; margin-right: -1rem !important; padding-left: 1rem !important; padding-right: 1rem !important; padding-bottom: calc(.6rem + env(safe-area-inset-bottom, 0px)) !important; }
  [class*="st-key-rf_s2_nav"] button, [class*="st-key-rf_s3_nav"] button { min-height: 3rem !important; }
  /* wide tables / editors scroll sideways inside their own box; media never overflows. */
  [data-testid="stDataFrame"], [data-testid="stDataEditor"] { max-width: 100%; }
  .rf-table-wrap { overflow-x: auto; }
  img, video { max-width: 100% !important; height: auto; }
  /* phone-only note (audio upload / report edit). */
  .rf-mobile-note { display: block; color: var(--rfd-text2); font-size: var(--rf-small); line-height: 1.7; margin: .2rem 0 .6rem; }
}
</style>
"""
# --- v3.24 theme system: centralized config, CSS variables, one UI.
# Light is the default. The sidebar buttons change st.session_state["theme"]
# and rerun; this block re-injects the matching variables before any page
# content renders, so the whole app switches at once. The sidebar colour is
# decided by the theme (Light = white, Dark = #0F172A) — the redesign brief's
# "dark navy sidebar" is the Dark-theme look, not a fixed colour.
THEMES = {
    "light": {
        "ground": "#F4F7FC", "surface": "#FFFFFF", "text": "#172B4D",
        "ink": "#172B4D", "muted": "#64748B", "line": "#E2E8F0",
        "border": "#E2E8F0", "accent": "#2563EB", "accent-soft": "#E8EEFB",
        "blue": "#2563EB", "cyan": "#0891B2", "teal": "#0D9488",
        "attn": "#C26A00",
    },
    "dark": {
        "ground": "#0B1220", "surface": "#111827", "text": "#F8FAFC",
        "ink": "#F8FAFC", "muted": "#CBD5E1", "line": "#334155",
        "border": "#334155", "accent": "#3B82F6", "accent-soft": "#1E293B",
        "blue": "#60A5FA", "cyan": "#22D3EE", "teal": "#2DD4BF",
        "attn": "#F59E0B",
    },
}
_THEME_NAME = st.session_state.get("theme", "light")
_THEME = THEMES.get(_THEME_NAME, THEMES["light"])

# v3.64 font-size setting (Ko Soe: adjust big/small). Saved in .ui_prefs.json
# like theme/lang; multiplies the root size in rf_design (desktop and phone).
_FONT_SCALES = {"small": 0.9, "normal": 1.0, "large": 1.15}
_FONT_SIZE_LABELS = {"small": ("Small", "သေး"), "normal": ("Normal", "ပုံမှန်"),
                    "large": ("Large", "ကြီး")}

# Design copy: one call draws the whole look; the app's own Light/Dark choice
# (st.session_state["theme"], unchanged) picks the mode.
rf.apply_theme(mode=_THEME_NAME,
               font_scale=_FONT_SCALES.get(st.session_state.get("font_size", "normal"), 1.0))
st.markdown(LEGACY_CSS, unsafe_allow_html=True)
rfo.apply_office_theme(mode=_THEME_NAME)  # office-ui
rfo.apply_office_shell(mode=_THEME_NAME)  # office-ui: full Office shell, injected last

# v3.24.5 (#2): Myanmar diacritics — full diagnosis, verified 2026-11-16.
# What was RULED OUT (with evidence):
# (a) Font weights: Google Fonts serves Noto Sans Myanmar as a VARIABLE font
#     (fvar wght 100-900, GPOS/GSUB present) — one woff2 per subset covers
#     ALL weights 400-800, each with the Myanmar subset (U+1000-109F).
#     Verified with curl: HTTP 200, 39 @font-face blocks, all five weights
#     of the Myanmar subset point at the same file. Bold faces are REAL,
#     not synthesised — weights are NOT the problem.
# (b) Shaping: HarfBuzz shaping of the three problem strings ("မြန်မာ",
#     "တင်ပြမှု", "ခွဲခြမ်းစိတ်ဖြာမှု") with the real variable font gives
#     IDENTICAL glyph sequences, offsets and advances at wght 400 and 700
#     — the shaper positions marks identically at both weights, so Noto
#     itself shapes correctly.
# (c) Loader gating: the v3.24.4 loader sets _font_link_loaded before
#     emitting st.html, guards duplicates via link[data-rf-font], uses the
#     exact @import URL, and unsafe_allow_javascript=True is set. Scripts
#     DO execute (the scroll-to-top script on the same mechanism works
#     live). No gating bug found.
# (d) Font stack: the .stApp stack covers buttons/headings/labels; the only
#     font-family rules without Noto are the Material Symbols icon rules
#     (correct). No stack bug found.
# CONCLUSION: the code-side font pipeline is correct, yet the v3.24.4 loader
# produced NO visible change — so the font almost certainly never reaches
# the user's browser (fonts.googleapis.com / fonts.gstatic.com unreachable
# or blocked from his browser/network) and the fallback font renders bold
# Myanmar marks tight. The fix is to stop depending on Google Fonts:
# BUNDLED FONT. The Noto Sans Myanmar variable woff2 files are served from
# the project's own GitHub Pages (same host as the privacy page, already
# proven reachable) via @font-face rules injected by this script as a
# script-created <style> (never sanitised). The Google Fonts <link> stays
# as well: the bundled face is appended first, so CSS font matching tries
# it first and falls through to Google's face if the bundled file 404s —
# the app works before AND after the files are uploaded.
# *** FILES THE USER MUST UPLOAD TO THE REPO (GitHub web UI, Add file): ***
#   static/fonts/noto-sans-myanmar-myanmar.woff2  (153,980 bytes, Myanmar subset, wght 100-900)
#   static/fonts/noto-sans-myanmar-latin.woff2    (31,596 bytes, latin subset, wght 100-900)
#   Staging copies are in the workspace at files/static/fonts/ (same names).
#   Until they are uploaded, the @font-face rules 404 harmlessly and the
#   Google Fonts link remains the only source (current behaviour).
# If the marks are STILL tight after the files are uploaded and the app is
# reloaded, the cause is NOT the font at all — then check live in the
# browser: getComputedStyle(el).fontFamily on the "မြန်မာ" button and
# document.fonts.check('700 16px "Noto Sans Myanmar"', 'မြ') — that tells
# whether Noto is actually the used font.
# v3.24.5 also adds font-synthesis:none on .stApp (see CUSTOM_CSS): if a
# bold face is ever missing, the browser must not fake bold by stroking
# glyphs — faux bold is what crushes stacked marks.
if "_font_link_loaded" not in st.session_state:
    st.session_state["_font_link_loaded"] = True
    st.html(
        """<script>(function(){if(!document.querySelector('style[data-rf-font-face]')){var s=document.createElement('style');s.setAttribute('data-rf-font-face','1');s.textContent="@font-face{font-family:'Noto Sans Myanmar';font-style:normal;font-weight:100 900;font-display:swap;src:url('https://soemoeconsultant-alt.github.io/researchflow/static/fonts/noto-sans-myanmar-myanmar.woff2') format('woff2');unicode-range:U+1000-109F,U+200C-200D,U+25CC,U+A92E,U+A9E0-A9FE,U+AA60-AA7F,U+116D0-116E3;}"+"@font-face{font-family:'Noto Sans Myanmar';font-style:normal;font-weight:100 900;font-display:swap;src:url('https://soemoeconsultant-alt.github.io/researchflow/static/fonts/noto-sans-myanmar-latin.woff2') format('woff2');unicode-range:U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD;}";document.head.appendChild(s);}if(!document.querySelector('link[data-rf-font]')){var l=document.createElement('link');l.rel='stylesheet';l.setAttribute('data-rf-font','1');l.href='https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=Noto+Sans+Myanmar:wght@400;500;600;700;800&display=swap';document.head.appendChild(l);}})();</script>""",
        unsafe_allow_javascript=True,
    )

# --- Shell (v3.4): 5-stage nav, one Project = one container. Modern, professional,
# minimalist: white, one blue accent, generous spacing, no extra decoration.
STAGES = [
    ("1 · Brief & Proposal", "Client Brief"),
    ("2 · Research Design", "Research Design"),
    ("3 · Fieldwork", "Fieldworks"),
    ("4 · Transcripts & Cleansing", "Data Cleansing"),
    ("5 · Analysis & Reports", "Market Analysis"),
]
# v4.08 (Phase 1 of the 3-stage redesign): 5 stages -> 3. Page ids are
# UNCHANGED (saved data + navigation use them); only the grouping changed.
# "Presentation" keeps its id (old links still resolve) but is out of the
# menu — its route redirects to Reports (3.5).
PAGE_STAGE = {
    "Client Brief": 1, "Proposal & Quotation": 1,
    "Research Design": 2, "Fieldworks": 2,
    "Upload & Transcribe": 3, "Batch Processing": 3, "Upload & Split": 3,
    "Transcripts": 3, "Data Cleansing": 3,
    "Market Analysis": 3, "Quantitative Analysis": 3, "Reports": 3, "Report Editor": 3,
    "Presentation": 3, "Insights": 3,
}

if "page" not in st.session_state:
    st.session_state["page"] = rfo.nav_last("Dashboard")  # office8-A2

# v3.18 language switch. The value is kept in session_state["lang"] (a plain key,
# not a widget key) so it survives the login screen and page changes.
# v3.24: language is chosen with two segmented buttons below (the old radio
# rendered the "မြန်မာ" label with overlapping/stacked glyphs in the sidebar).
_LANG_CODES = ["EN", "MM"]
_LANG_NAMES = {"EN": "English", "MM": "မြန်မာ"}

# v3.29: per-project editor/widget state lives in session state keyed by
# widget name, NOT per project — switching projects without clearing it
# would show the old project's text in the new project's editors (brief
# form, design editors, DG/questionnaire editors). Clear it on every
# project change; the editors re-seed from the new project's saved files.
def _clear_project_editor_state():
    for _k in ("dg_editor", "dg_pending_draft", "dg_confirm_overwrite",
               "q_pending_draft", "q_confirm_overwrite", "q_editor_version",
               "q_intro_en", "q_intro_mm", "q_closing_en", "q_closing_mm",
               "q_header", "q_json_editor", "q_lang", "dg_lang",
               "brief_client_name", "brief_client_contact", "brief_client_email",
               "brief_project_code", "brief_background", "brief_objectives",
               "brief_target_audience", "brief_scope", "brief_start", "brief_end",
               "brief_deliverables", "brief_dg", "brief_approval",
               "design_approach", "design_methods", "design_rationale",
               "design_goal", "design_target", "design_sample_size",
               "design_sessions", "design_pps", "design_personas",
               "design_quotas", "design_screening", "design_recruitment",
               # v3.34: AI review results are per-project — never show
               # another project's review after a switch.
               "dg_ai_review", "q_ai_review"):
        st.session_state.pop(_k, None)
    for _k in [k for k in list(st.session_state.keys()) if k.startswith("q_editor_v")]:
        st.session_state.pop(_k, None)
    # v4.13: customization state is per-project — never show another
    # project's layout, view-mode widget value, open custom step, or
    # pending delete/reset confirm after a switch. The cache itself is
    # keyed by project name, but the widget keys below are not.
    for _k in [k for k in list(st.session_state.keys())
               if k.startswith(("uic_", "ui_view_mode_seg", "ui_del_",
                                "ui_custom_reset_ask", "rf_customize",
                                "s2_open_custom", "s3_open_custom"))
               or k == "_ui_custom_cache"]:
        st.session_state.pop(_k, None)


# Project selector: list once per session (Drive call), refresh after creating one.
if "project_list" not in st.session_state:
    st.session_state["project_list"] = list_projects()
projects = st.session_state["project_list"]
current = st.session_state.get("active_project", "Default")
if not can_open_project(current):
    # v3.98: the persisted/selected project is not this user's — refuse it
    # plainly (even when the name came from persisted prefs or a guessed
    # link) and fall back to the first project they can open. With none
    # yet, use their personal placeholder (never listed, never synced).
    _denied = current
    st.session_state.pop("_active_from_prefs", None)
    current = projects[0] if projects else _isolation_placeholder()
    st.session_state["active_project"] = current
    st.session_state["drive_synced"] = False
    _clear_project_editor_state()
    _update_ui_prefs(active_project=current)
    _flash(T(f"You do not have access to project '{_denied}'.",
             f"Project '{_denied}' ကို အသုံးပြုခွင့် မရှိပါ။"), kind="warning")
elif current not in projects and st.session_state.pop("_active_from_prefs", None):
    # v3.29: the persisted project no longer exists — fall back to Default
    # instead of opening a project with no folder.
    current = "Default" if can_open_project("Default") else (projects[0] if projects else _isolation_placeholder())
    st.session_state["active_project"] = current
if current not in projects and can_open_project(current):
    projects = [current] + projects
# Design copy: the project picker sits in the top bar (rf.render_topbar) instead
# of the sidebar. The switch itself (the block right below) is unchanged.
selected = current
_ps_target = st.session_state.pop("project_select_target", None)
if _ps_target in projects:
    selected = _ps_target
_rfo_chrome = st.container(key="rfo_chrome")  # office5: one joined Office window top
with _rfo_chrome:
    rfo.shell_title(current, "Soe Moe · Research Team", APP_VERSION)
_tb_picked = rf.render_topbar(
    projects, current, initials="SM", key="main",
    search_placeholder=T("Search projects, pages, or files...", "Project, စာမျက်နှာ၊ ဖိုင် ရှာပါ..."),
)
if selected == current and _tb_picked in projects:
    selected = _tb_picked
if selected != current:
    st.session_state["active_project"] = selected
    st.session_state["drive_synced"] = False
    _clear_project_editor_state()
    _update_ui_prefs(active_project=selected)
    st.rerun()
refresh_project_dirs(selected)

# Design copy: "New project" is a sidebar menu item; language, theme and
# font size live on the Profile page (v3.77 — moved out of the sidebar).
_PAGE_ICONS = {
    "Dashboard": ":material/home:", "Client Brief": ":material/description:",
    "Proposal & Quotation": ":material/request_quote:",
    "Research Design": ":material/design_services:",
    "Upload & Transcribe": ":material/database:", "Batch Processing": ":material/layers:",
    "Upload & Split": ":material/content_cut:",
    "Fieldworks": ":material/groups:", "Transcripts": ":material/article:",
    "Data Cleansing": ":material/cleaning_services:",
    "Market Analysis": ":material/bar_chart:", "Quantitative Analysis": ":material/pie_chart:",
    "Reports": ":material/assignment:",
    "Report Editor": ":material/edit:", "Presentation": ":material/slideshow:",
    "Insights": ":material/lightbulb:",
    "Prompt Library": ":material/library_books:",
    "Profile": ":material/person:",
}
_PAGE_ORDER = [
    "Dashboard", "Client Brief", "Proposal & Quotation", "Research Design",
    "Fieldworks",
    "Upload & Transcribe", "Batch Processing", "Upload & Split",
    "Transcripts", "Data Cleansing",
    "Market Analysis", "Quantitative Analysis", "Reports", "Report Editor",
    "Insights", "Prompt Library",
]

_PAGE_MM = {
    "Dashboard": "ပင်မစာမျက်နှာ", "FGD Path": "FGD လမ်းကြောင်း", "Client Brief": "Client Brief",
    "Proposal & Quotation": "Proposal နဲ့ Quotation",
    "Research Design": "သုတေသန ဒီဇိုင်း",
    "Upload & Transcribe": "Upload နဲ့ Transcript လုပ်ခြင်း", "Batch Processing": "Batch လုပ်ဆောင်ခြင်း",
    "Upload & Split": "Upload နဲ့ ခွဲခြင်း", "Fieldworks": "ကွင်းဆင်းလုပ်ငန်း",
    "Transcripts": "Transcript များ", "Data Cleansing": "ဒေတာ သန့်စင်ခြင်း",
    "Market Analysis": "ဈေးကွက် ခွဲခြမ်းစိတ်ဖြာမှု",
    "Quantitative Analysis": "ပမာဏ ခွဲခြမ်းစိတ်ဖြာမှု",
    "Reports": "Report များ", "Report Editor": "Report ပြင်ဆင်ရန်",
    "Presentation": "တင်ပြမှု", "Prompt Library": "Prompt Library",
    "Insights": "Insights", "Profile": "Profile",
}
_STAGE_MM = {
    "Client Brief": "Client Brief", "Research Design": "သုတေသန ဒီဇိုင်း",
    "Fieldworks": "ကွင်းဆင်းလုပ်ငန်း", "Data Cleansing": "ဒေတာ သန့်စင်ခြင်း",
    "Analysis & Reports": "ခွဲခြမ်းစိတ်ဖြာမှုနဲ့ Report", "Presentation": "တင်ပြမှု",
    # v3.63 dashboard mockup stage names (display only; page ids unchanged).
    "Brief & Proposal": "Brief နဲ့ Proposal", "Fieldwork": "ကွင်းဆင်းလုပ်ငန်း",
    "Transcripts & Cleansing": "Transcript နဲ့ ဒေတာ သန့်စင်ခြင်း",
    # v4.08: the 3 new stage names (display only; page ids unchanged).
    "Brief": "Brief", "Analysis + Report": "ခွဲခြမ်းစိတ်ဖြာမှုနဲ့ Report",
}


# v3.86: English display name where it differs from the page id (ids never
# change — saved state and navigation use them).
_PAGE_EN = {"Fieldworks": "Fieldwork"}


def page_label(page_id):
    return T(_PAGE_EN.get(page_id, page_id), _PAGE_MM.get(page_id))


def _sl(label):
    """Translate a stage label like '1 · Client Brief' (number kept)."""
    num, nm = label.split(" · ", 1)
    return f"{num} · {T(nm, _STAGE_MM.get(nm))}"


# v3.23 nav: the sidebar is Dashboard + 3 stage entries + Prompt Library.
# The old pages are kept (same internal page ids, same code); each stage groups
# them into sections / steps shown at the top of the stage page.
# v4.08 (Phase 1): 5 stages -> 3. Names match the owner's 3-stage mockup.
_STAGE_NAME_EN = {1: "Brief", 2: "Fieldwork", 3: "Analysis + Report"}
# v3.66: sidebar-only short labels — the icon + number already say which stage
# it is, so one short word is enough (same word in EN and MM; the app already
# shows English words in MM mode). Full names stay on page headers, the
# tracker and the Dashboard. Long stage/page names wrapped and got cut in the
# 224px sidebar, e.g. "Transcripts & Cleansing" and "Transcript နဲ့ ဒေတာ သန့်စင်ခြင်း".
# v4.08: stage 3 keeps its full mockup name "Analysis + Report" (not one
# word) — the name must match the owner's mockup; the button wraps if needed.
_STAGE_SHORT = {1: "Brief", 2: "Fieldwork", 3: "Analysis + Report"}
_PAGE_SHORT = {
    "Proposal & Quotation": "Proposal", "Upload & Transcribe": "Upload",
    "Batch Processing": "Batch", "Upload & Split": "Split",
    "Data Cleansing": "Cleansing", "Quantitative Analysis": "Quantitative",
    "Market Analysis": "Qualitative", "Report Editor": "Editor",
}
# v3.63: short "Go to ..." destination per stage for the Dashboard next-step
# button. Page ids in _STAGE_HOME below are unchanged — only these display
# labels changed. v4.08: destinations are the stage home pages.
_NEXT_STEP_GO = {1: "Client Brief", 2: "Research Design", 3: "Upload & Transcribe"}
# v3.86: the same destinations in Myanmar, through the existing name maps.
_NEXT_STEP_GO_MM = {_n: _PAGE_MM.get(_d) or _STAGE_MM.get(_d) or _d for _n, _d in _NEXT_STEP_GO.items()}
# v3.86: sidebar stage labels in the Myanmar view — one short word each so the
# row still fits the 224px sidebar on one line; Brief / Transcript / Report
# stay English, as everywhere else in the MM view. v4.08: 3 stages; stage 3
# keeps the full mockup name "Analysis + Report".
_STAGE_SHORT_MM = {1: "Brief", 2: "ကွင်းဆင်း", 3: "Analysis + Report"}
_STAGE_HOME = {1: "Client Brief", 2: "Research Design", 3: "Upload & Transcribe"}
# stage -> [(sub-step EN, sub-step MM, [(page id, step EN, step MM), ...]), ...]
# v4.08 (Phase 1): the 10 sub-steps of the 3-stage redesign (script §2).
# Order correction (review of the script): Coding (3.3) comes BEFORE Analysis
# (3.4) — the script listed them the other way round; code first, then analyse
# (persona methodology + the owner's own mockup: Coding 3, Analysis 4).
# Two sub-steps share a page: 2.3 shares Research Design (DG tab) +
# Fieldworks (Survey tab); 3.2/3.3 share Data Cleansing — 3.3 opens
# straight on the Codebook tab via dc_tab_request (Phase 3 tab deep-link;
# st.tabs cannot be set programmatically, so Data Cleansing uses a radio).
# _rf_stage_pages lists each page once.
_STAGE_SECTIONS = {
    1: [
        ("1.1 Client Brief", "1.1 Client Brief", [
            ("Client Brief", "Client Brief", "Client Brief"),
        ]),
        ("1.2 Proposal", "1.2 Proposal", [
            ("Proposal & Quotation", "Proposal & Quotation", "Proposal နဲ့ Quotation"),
        ]),
    ],
    2: [
        ("2.1 Screener", "2.1 Screener", [
            ("Research Design", "Screener", "Screener"),
        ]),
        ("2.2 Recruitment Form", "2.2 Recruitment Form", [
            ("Fieldworks", "Recruitment Form", "Recruitment Form"),
        ]),
        ("2.3 Survey / Discussion Guide", "2.3 Survey / Discussion Guide", [
            ("Research Design", "Discussion Guide", "Discussion Guide"),
            ("Fieldworks", "Survey data", "Survey ဒေတာ"),
        ]),
    ],
    3: [
        ("3.1 Transcript", "3.1 Transcript", [
            ("Upload & Transcribe", "Upload & Transcribe", "Upload နဲ့ Transcript"),
            ("Batch Processing", "Batch", "Batch"),
            ("Upload & Split", "Split", "ခွဲခြင်း"),
            ("Transcripts", "Transcripts & Merge", "Transcript နဲ့ Merge"),
        ]),
        ("3.2 Data cleansing", "3.2 Data cleansing", [
            ("Data Cleansing", "Data cleansing", "ဒေတာ သန့်စင်ခြင်း"),
        ]),
        ("3.3 Coding", "3.3 Coding", [
            ("Data Cleansing", "Codebook", "Codebook"),
        ]),
        ("3.4 Analysis", "3.4 Analysis", [
            ("Market Analysis", "Qualitative", "Qualitative"),
            ("Quantitative Analysis", "Quantitative", "Quantitative"),
            ("Insights", "Insights", "Insights"),
        ]),
        ("3.5 Report", "3.5 Report", [
            ("Reports", "Reports", "Report များ"),
            ("Report Editor", "Editor", "ပြင်ဆင်ရန်"),
        ]),
    ],
}
assert all(p in PAGE_STAGE or p in ("Dashboard", "Prompt Library") for p in _PAGE_ORDER)
assert all(PAGE_STAGE[p] == _n for _n, _secs in _STAGE_SECTIONS.items()
           for _sec in _secs for p, _a, _b in _sec[2])


# --- Per-project customization (v4.13, Phase 6 of the 3-stage redesign) ---
# The guided flow felt constraining, so each project can now change how its
# steps LOOK — reorder, rename, hide/show sub-steps, add its own note steps,
# rename stages, and switch between three view modes — without touching
# the work itself. TRUTHFULNESS (decided for this phase, not negotiable):
#   (a) the "X of 10" % and the stage-bar counts ALWAYS come from the 10
#       real sub-steps (substep_status(), script §6) — hiding, reordering,
#       renaming, or adding custom steps never changes the count, so the %
#       never lies; custom steps do NOT count in the 10;
#   (b) hiding only hides from view — a hidden sub-step's pages stay
#       directly reachable (sidebar, stage bar, direct navigation), no locks;
#   (c) renaming changes display names ONLY — page ids, stage numbers and
#       sub-step ids never change;
#   (d) deleting a custom sub-step deletes only its own notes entry in
#       ui_custom.json — never project data;
#   (e) a project with NO customization file behaves exactly as v4.12
#       (standard order/names, everything shown, guided view);
#   (f) a corrupt customization file falls back to the default layout with
#       no error banner — it is display prefs only, regenerable, and the
#       next save overwrites it with clean data (the damaged-file guard is
#       for research data, not for prefs).
# Storage: notes/ui_custom.json, written by store_write_text so it is
# uploaded to the project's Drive notes folder and pulled back by
# sync_from_drive — it survives a redeploy/reboot, like codebook.json.
# Never writes into any existing data file; saved-data formats unchanged.
_UI_CUSTOM_FILE = "ui_custom.json"
_UI_CUSTOM_VIEW_MODES = ("guided", "all", "board")
_UI_CUSTOM_MAX_NAME = 120
_UI_CUSTOM_MAX_NOTES = 20000
_UI_CUSTOM_MAX_CUSTOM = 20
_UI_CUSTOM_SUBSTEP_IDS = {
    _sec[0].split(" ", 1)[0]
    for _secs in _STAGE_SECTIONS.values() for _sec in _secs
}
_UI_CUSTOM_SUBSTEP_STAGE = {
    _sec[0].split(" ", 1)[0]: _n
    for _n, _secs in _STAGE_SECTIONS.items() for _sec in _secs
}


def _ui_custom_default():
    """Standard layout: canonical order, no renames, nothing hidden,
    guided view — exactly what v4.12 shows."""
    return {"version": 1, "view_mode": "guided",
            "stage_names": {}, "substep_names": {},
            "order": {str(_n): [_sec[0].split(" ", 1)[0] for _sec in _secs]
                      for _n, _secs in _STAGE_SECTIONS.items()},
            "hidden": [], "custom": []}


def _ui_custom_clean(data):
    """Cleaned copy of a customization dict, or None when it is not a
    dict at all. Unknown ids are dropped, missing real sub-steps are
    appended in canonical order, and every field is clamped — so a
    hand-edited or half-written file can never break the layout."""
    if not isinstance(data, dict):
        return None
    _out = _ui_custom_default()
    _mode = data.get("view_mode")
    if _mode in _UI_CUSTOM_VIEW_MODES:
        _out["view_mode"] = _mode
    _sn = data.get("stage_names")
    if isinstance(_sn, dict):
        for _k, _v in _sn.items():
            if str(_k) in ("1", "2", "3") and isinstance(_v, str) and _v.strip():
                _out["stage_names"][str(_k)] = _v.strip()[:_UI_CUSTOM_MAX_NAME]
    _ssn = data.get("substep_names")
    if isinstance(_ssn, dict):
        for _k, _v in _ssn.items():
            if str(_k) in _UI_CUSTOM_SUBSTEP_IDS and isinstance(_v, str) and _v.strip():
                _out["substep_names"][str(_k)] = _v.strip()[:_UI_CUSTOM_MAX_NAME]
    _customs = []
    _raw_custom = data.get("custom")
    if isinstance(_raw_custom, list):
        _seen_ids = set()
        for _c in _raw_custom[:_UI_CUSTOM_MAX_CUSTOM]:
            if not isinstance(_c, dict):
                continue
            _cid = str(_c.get("id") or "")
            _stage = _c.get("stage")
            if isinstance(_stage, str) and _stage.isdigit():
                _stage = int(_stage)
            _name = str(_c.get("name") or "").strip()
            if (not re.fullmatch(r"c\d+", _cid) or _cid in _seen_ids
                    or _stage not in (1, 2, 3) or not _name):
                continue
            _seen_ids.add(_cid)
            _customs.append({"id": _cid, "stage": _stage,
                             "name": _name[:_UI_CUSTOM_MAX_NAME],
                             "notes": str(_c.get("notes") or "")[:_UI_CUSTOM_MAX_NOTES]})
    _out["custom"] = _customs
    _custom_ids = {_c["id"] for _c in _customs}
    _hidden = data.get("hidden")
    if isinstance(_hidden, list):
        for _h in _hidden:
            if str(_h) in _UI_CUSTOM_SUBSTEP_IDS or str(_h) in _custom_ids:
                if str(_h) not in _out["hidden"]:
                    _out["hidden"].append(str(_h))
    _raw_order = data.get("order") if isinstance(data.get("order"), dict) else {}
    for _n in (1, 2, 3):
        _kept = []
        _ord_n = _raw_order.get(str(_n))
        if not isinstance(_ord_n, list):
            _ord_n = []
        for _rid in _ord_n:
            _rid = str(_rid)
            if ((_rid in _UI_CUSTOM_SUBSTEP_IDS
                 and _UI_CUSTOM_SUBSTEP_STAGE[_rid] == _n)
                    or any(_c["id"] == _rid and _c["stage"] == _n for _c in _customs)):
                if _rid not in _kept:
                    _kept.append(_rid)
        for _sec in _STAGE_SECTIONS[_n]:
            _sid = _sec[0].split(" ", 1)[0]
            if _sid not in _kept:
                _kept.append(_sid)
        for _c in _customs:
            if _c["stage"] == _n and _c["id"] not in _kept:
                _kept.append(_c["id"])
        _out["order"][str(_n)] = _kept
    return _out


def _ui_custom_path():
    return _safe_storage_path("notes", _UI_CUSTOM_FILE)


def load_ui_custom():
    """This project's customization: local file first; if it is missing
    and Drive is on, try the Drive copy (so it survives a redeploy).
    Missing or corrupt -> the default layout (exactly v4.12). Cached
    per project in session state; the cache key is the project name, so
    switching projects never shows another project's layout."""
    _proj = current_project()
    _cached = st.session_state.get("_ui_custom_cache")
    if (isinstance(_cached, dict) and _cached.get("project") == _proj
            and isinstance(_cached.get("data"), dict)):
        return _cached["data"]
    _data = None
    try:
        _data = _ui_custom_clean(json.loads(_ui_custom_path().read_text(encoding="utf-8")))
    except FileNotFoundError:
        pass
    except Exception:
        _data = None
    if _data is None and drive_available():
        try:
            _found = _drive_find_file("notes", _UI_CUSTOM_FILE)
            if _found:
                _tmp = _ui_custom_path().with_name(f".{_UI_CUSTOM_FILE}.dl")
                drive_download(_found["id"], _tmp)
                _data = _ui_custom_clean(json.loads(_tmp.read_text(encoding="utf-8")))
                _tmp.unlink()
                if _data is not None:
                    _atomic_write_text(_ui_custom_path(),
                                       json.dumps(_data, ensure_ascii=False, indent=1))
        except Exception:
            _data = None
    if _data is None:
        _data = _ui_custom_default()
    st.session_state["_ui_custom_cache"] = {"project": _proj, "data": _data}
    return _data


def save_ui_custom(data):
    """Save customization locally AND to Drive (project notes folder) via
    store_write_text. A failed Drive upload goes into the app's retry
    queue; the local file is the working copy either way. Never touches
    transcripts, audio, or any other project data."""
    _cleaned = _ui_custom_clean(data)
    if _cleaned is None:
        raise ValueError("Invalid customization data")
    st.session_state["_ui_custom_cache"] = {"project": current_project(), "data": _cleaned}
    return store_write_text("notes", _UI_CUSTOM_FILE,
                            json.dumps(_cleaned, ensure_ascii=False, indent=1))


def _ui_custom():
    return load_ui_custom()


def _ui_stage_display(n, short=False):
    """Display name of stage n: the rename override when set (same text
    in EN and MM — the user typed it), else the standard name. `short`
    is the sidebar / stage-bar form; the long form is the page header."""
    _ov = (_ui_custom().get("stage_names") or {}).get(str(n))
    if _ov:
        return _ov
    if short:
        return T(_STAGE_SHORT[n], _STAGE_SHORT_MM[n])
    return T(_STAGE_NAME_EN[n], _STAGE_MM.get(_STAGE_NAME_EN[n]))


def _ui_stage_label(n, default_en):
    """Stage label for stage_status() ('1 · Brief'): the rename override
    when set, else the standard translated label. The % behind it never
    changes — this is display only."""
    _ov = (_ui_custom().get("stage_names") or {}).get(str(n))
    if _ov:
        return f"{n} · {_ov}"
    return _sl(f"{n} · {default_en}")


def _ui_apply_order(custom, stage_no):
    """Display rows for one stage, in the saved order: real sub-steps
    (with rename overrides applied, hidden flag kept) plus this stage's
    custom steps. Rows missing from the saved order are appended in
    canonical order, so a stale order can never lose a step. Pure given
    (custom, stage_no) — no file or session reads, so it is unit-testable."""
    _secs = _STAGE_SECTIONS.get(stage_no, [])
    _canon = {}
    for _ci, (_sec_en, _sec_mm, _pages) in enumerate(_secs):
        _sid = _sec_en.split(" ", 1)[0]
        _num, _name = _sec_en.split(" ", 1)
        _mm_name = _sec_mm.split(" ", 1)[1] if " " in _sec_mm else _sec_mm
        _ov = (custom.get("substep_names") or {}).get(_sid)
        _canon[_sid] = {"id": _sid, "num": _num,
                        "name_en": _ov or _name, "name_mm": _ov or _mm_name,
                        "pages": [p for p, _a, _b in _pages],
                        "custom": False, "hidden": _sid in (custom.get("hidden") or []),
                        "canon": _ci, "notes": ""}
    _customs = {}
    for _c in (custom.get("custom") or []):
        if _c.get("stage") == stage_no:
            _customs[_c["id"]] = {"id": _c["id"], "num": "",
                                  "name_en": _c["name"], "name_mm": _c["name"],
                                  "pages": [], "custom": True,
                                  "hidden": _c["id"] in (custom.get("hidden") or []),
                                  "canon": None, "notes": _c.get("notes") or ""}
    _order = (custom.get("order") or {}).get(str(stage_no)) or []
    _rows, _seen = [], set()
    for _rid in _order:
        _row = _canon.get(_rid) or _customs.get(_rid)
        if _row is not None and _rid not in _seen:
            _rows.append(_row)
            _seen.add(_rid)
    for _sid in _canon:
        if _sid not in _seen:
            _rows.append(_canon[_sid])
            _seen.add(_sid)
    for _cid in _customs:
        if _cid not in _seen:
            _rows.append(_customs[_cid])
            _seen.add(_cid)
    return _rows


def _ui_display_rows(stage_no):
    return _ui_apply_order(_ui_custom(), stage_no)


_UI_CUSTOM_OFFICE_VIEW_MODES = False  # office-merge: accordion view modes not used


def _ui_view_mode():
    if not _UI_CUSTOM_OFFICE_VIEW_MODES:
        return "guided"
    _m = _ui_custom().get("view_mode") or "guided"
    return _m if _m in _UI_CUSTOM_VIEW_MODES else "guided"


def _ui_view_mode_changed():
    """Segmented-control callback: persist the picked view mode for this
    project. Switching modes never loses work — it only changes how the
    steps are shown."""
    _v = st.session_state.get("ui_view_mode_seg")
    if _v in _UI_CUSTOM_VIEW_MODES:
        _c = _ui_custom()
        _c["view_mode"] = _v
        save_ui_custom(_c)


def _ui_next_visible(stage_no, canon_i):
    """Canonical index of the next VISIBLE real sub-step after canon_i in
    display order, or None when canon_i is the last visible one. Custom
    steps are notes, not steps — the guided next-button skips them.
    A canon_i that is hidden (or -1) yields the first visible step."""
    _vis = [r["canon"] for r in _ui_display_rows(stage_no)
            if not r["custom"] and not r["hidden"]]
    if canon_i not in _vis:
        return _vis[0] if _vis else None
    _pos = _vis.index(canon_i)
    return _vis[_pos + 1] if _pos + 1 < len(_vis) else None


def _ui_prev_visible(stage_no, canon_i):
    """Mirror of _ui_next_visible (v4.15, Back button): canonical index
    of the previous VISIBLE real sub-step before canon_i, or None when
    canon_i is the first visible one. A canon_i that is hidden yields
    the last visible step."""
    _vis = [r["canon"] for r in _ui_display_rows(stage_no)
            if not r["custom"] and not r["hidden"]]
    if canon_i not in _vis:
        return _vis[-1] if _vis else None
    _pos = _vis.index(canon_i)
    return _vis[_pos - 1] if _pos > 0 else None


def _ui_last_visible(stage_no):
    """Canonical index of the last VISIBLE real sub-step in display
    order, or None when the stage has none visible (v4.15, Back button)."""
    _vis = [r["canon"] for r in _ui_display_rows(stage_no)
            if not r["custom"] and not r["hidden"]]
    return _vis[-1] if _vis else None


# --- Customization mutators: load, change one thing, save. ---
def _ui_move(stage_no, rid, delta):
    _c = _ui_custom()
    _order = list((_c.get("order") or {}).get(str(stage_no)) or [])
    if rid not in _order:
        return False
    _i = _order.index(rid)
    _j = _i + delta
    if _j < 0 or _j >= len(_order):
        return False
    _order[_i], _order[_j] = _order[_j], _order[_i]
    _c.setdefault("order", {})[str(stage_no)] = _order
    save_ui_custom(_c)
    return True


def _ui_rename_substep(rid, name):
    if rid not in _UI_CUSTOM_SUBSTEP_IDS:
        return False
    _c = _ui_custom()
    _name = str(name or "").strip()
    if _name:
        _c.setdefault("substep_names", {})[rid] = _name[:_UI_CUSTOM_MAX_NAME]
    else:
        _c.get("substep_names", {}).pop(rid, None)
    save_ui_custom(_c)
    return True


def _ui_rename_stage(n, name):
    _c = _ui_custom()
    _name = str(name or "").strip()
    if _name:
        _c.setdefault("stage_names", {})[str(n)] = _name[:_UI_CUSTOM_MAX_NAME]
    else:
        _c.get("stage_names", {}).pop(str(n), None)
    save_ui_custom(_c)
    return True


def _ui_toggle_hidden(rid):
    _c = _ui_custom()
    _hidden = list(_c.get("hidden") or [])
    if rid in _hidden:
        _hidden.remove(rid)
    else:
        _hidden.append(rid)
    _c["hidden"] = _hidden
    save_ui_custom(_c)
    return rid not in _hidden


def _ui_add_custom(stage_no, name):
    _c = _ui_custom()
    _name = str(name or "").strip()
    if not _name or len(_c.get("custom") or []) >= _UI_CUSTOM_MAX_CUSTOM:
        return None
    _nums = [int(_cc["id"][1:]) for _cc in _c["custom"]
             if re.fullmatch(r"c\d+", str(_cc.get("id") or ""))]
    _cid = f"c{(max(_nums) + 1) if _nums else 1}"
    _c.setdefault("custom", []).append({"id": _cid, "stage": stage_no,
                                        "name": _name[:_UI_CUSTOM_MAX_NAME], "notes": ""})
    _c.setdefault("order", {}).setdefault(str(stage_no), []).append(_cid)
    save_ui_custom(_c)
    return _cid


def _ui_delete_custom(cid):
    """Delete a custom step: only its own entry (name + notes) in
    ui_custom.json goes — project data is never touched."""
    _c = _ui_custom()
    _c["custom"] = [_cc for _cc in (_c.get("custom") or []) if _cc.get("id") != cid]
    for _n in ("1", "2", "3"):
        _c.setdefault("order", {}).setdefault(_n, [])
        if cid in _c["order"][_n]:
            _c["order"][_n].remove(cid)
    if cid in (_c.get("hidden") or []):
        _c["hidden"].remove(cid)
    save_ui_custom(_c)
    return True


def _ui_reset():
    """Back to the standard layout: canonical order, standard names,
    everything shown, custom steps (and their notes) removed. Project
    data is never touched."""
    save_ui_custom(_ui_custom_default())


def _render_ui_custom_notes(row, prefix):
    """Notes editor for one custom sub-step. Labelled plainly: this is
    the user's own notes/tasks — not a research page, and nothing here
    counts toward progress."""
    _cid = row["id"]
    st.caption(T("Your own notes — a place for your own notes and tasks. Not a research page; nothing here counts toward progress.",
                 "ကိုယ့်မှတ်စု — ကိုယ့်မှတ်စု / လုပ်စရာတွေ ထားတဲ့နေရာ။ သုတေသန စာမျက်နှာ မဟုတ်ဘူး — တိုးတက်မှု ရာခိုင်နှုန်းမှာ ဘာမှ မပါဘူး။"))
    _key = f"{prefix}_notes_{_cid}"
    st.text_area(T("Notes", "မှတ်စု"), value=row["notes"], key=_key, height=150)
    if st.button(T("Save notes", "မှတ်စု သိမ်းမယ်"), key=f"{prefix}_notes_save_{_cid}"):
        _c = _ui_custom()
        for _cc in _c.get("custom") or []:
            if _cc.get("id") == _cid:
                _cc["notes"] = str(st.session_state.get(_key) or "")[:_UI_CUSTOM_MAX_NOTES]
        save_ui_custom(_c)
        _flash(T("Notes saved.", "မှတ်စု သိမ်းပြီးပြီ။"))
        st.rerun()


def _render_ui_row_controls(stage_no, row, prefix):
    """Move ↑↓ / rename / hide-show for one display row (and delete for a
    custom row). Shown only while Customize is on. Display only: renaming
    never changes a page id, hiding never changes the X-of-10 count."""
    _rid = row["id"]
    _c1, _c2, _c3 = st.columns(3)
    with _c1:
        if st.button("↑", key=f"{prefix}_mvup_{_rid}", use_container_width=True):
            _ui_move(stage_no, _rid, -1)
            st.rerun()
    with _c2:
        if st.button("↓", key=f"{prefix}_mvdn_{_rid}", use_container_width=True):
            _ui_move(stage_no, _rid, 1)
            st.rerun()
    with _c3:
        if st.button(T("Show", "ပြမယ်") if row["hidden"] else T("Hide", "ဖျောက်မယ်"),
                     key=f"{prefix}_hide_{_rid}", use_container_width=True):
            _ui_toggle_hidden(_rid)
            st.rerun()
    _rc1, _rc2 = st.columns([4, 1])
    with _rc1:
        st.text_input(T("Name", "နာမည်"), value=T(row["name_en"], row["name_mm"]),
                      key=f"{prefix}_rename_{_rid}", label_visibility="collapsed")
    with _rc2:
        if st.button("✓", key=f"{prefix}_rename_go_{_rid}", use_container_width=True):
            _v = str(st.session_state.get(f"{prefix}_rename_{_rid}") or "").strip()
            if row["custom"]:
                if _v:
                    _c = _ui_custom()
                    for _cc in _c.get("custom") or []:
                        if _cc.get("id") == _rid:
                            _cc["name"] = _v[:_UI_CUSTOM_MAX_NAME]
                    save_ui_custom(_c)
            else:
                _ui_rename_substep(_rid, _v)
            st.rerun()
    if row["custom"]:
        if st.session_state.get(f"uic_del_{_rid}"):
            st.warning(T("Delete this note? Only its own notes are deleted — project data is never touched.",
                         "ဒီမှတ်စု ဖျက်မလား — သူ့မှတ်စုပဲ ပျက်မယ်၊ project data ဘာမှ မထိဘူး။"))
            _dc1, _dc2 = st.columns(2)
            if _dc1.button(T("Yes, delete", "သေချာ ဖျက်မယ်"), key=f"{prefix}_del_yes_{_rid}", type="primary"):
                _ui_delete_custom(_rid)
                st.session_state.pop(f"uic_del_{_rid}", None)
                st.session_state.pop("s2_open_custom", None)
                st.session_state.pop("s3_open_custom", None)
                st.rerun()
            if _dc2.button(T("Cancel", "မဖျက်တော့ဘူး"), key=f"{prefix}_del_no_{_rid}"):
                st.session_state.pop(f"uic_del_{_rid}", None)
                st.rerun()
        elif st.button(T("Delete this note", "ဒီမှတ်စု ဖျက်မယ်"), key=f"{prefix}_del_{_rid}"):
            st.session_state[f"uic_del_{_rid}"] = True
            st.rerun()


def _render_customize_bar(stage_no):
    """'✎ Customize' toggle + view-mode switcher. Always visible, on the
    Dashboard (stage_no None) and on every stage page; the editing
    controls below appear only while Customize is on. The view mode is
    per-project and persisted; the Customize toggle itself is session-only
    (an editing mode, not a project setting)."""
    _customizing = bool(st.session_state.get("rf_customize"))
    _tc1, _tc2 = st.columns([1, 2])
    with _tc1:
        if st.button(T("✎ Customize", "✎ စိတ်ကြိုက် ပြင်မယ်") if not _customizing
                     else T("✓ Done", "✓ ပြီးပြီ"),
                     key=f"uic_toggle_{stage_no or 'dash'}", use_container_width=True):
            st.session_state["rf_customize"] = not _customizing
            st.rerun()
    if _UI_CUSTOM_OFFICE_VIEW_MODES:
        with _tc2:
            st.segmented_control(
                T("View", "ပုံစံ"),
                options=list(_UI_CUSTOM_VIEW_MODES), selection_mode="single",
                format_func=lambda _v: {"guided": T("One at a time", "တစ်ဆင့်ချင်း"),
                                        "all": T("All open", "အကုန်ဖွင့်"),
                                        "board": T("Board", "Board")}[_v],
                default=_ui_view_mode(), key="ui_view_mode_seg",
                on_change=_ui_view_mode_changed)
    if not _customizing:
        return
    st.caption(T("Custom layout for this project only. Order, names and hiding change how the steps look — never the work, the pages, or the progress count.",
                 "ဒီ project အတွက်ပဲ စိတ်ကြိုက် ပြင်တာပါ။ အစဉ်၊ နာမည်၊ ဖျောက်တာတွေက အဆင့်တွေ ပြပုံပဲ ပြောင်းတယ် — အလုပ်၊ စာမျက်နှာ၊ တိုးတက်မှု ရာခိုင်နှုန်းကို ဘာမှ မထိဘူး။"))
    _stages = (1, 2, 3) if stage_no is None else (stage_no,)
    for _n in _stages:
        _sc1, _sc2 = st.columns([4, 1])
        with _sc1:
            st.text_input(T(f"Stage {_n} name", f"အဆင့် {_n} နာမည်"),
                          value=_ui_stage_display(_n),
                          key=f"uic_stage_{stage_no or 'dash'}_{_n}")
        with _sc2:
            if st.button("✓", key=f"uic_stage_go_{stage_no or 'dash'}_{_n}", use_container_width=True):
                _ui_rename_stage(_n, st.session_state.get(f"uic_stage_{stage_no or 'dash'}_{_n}"))
                st.rerun()
    _add_stage = stage_no
    if stage_no is None:
        _add_stage = int(st.selectbox(T("Add to stage", "ဘယ်အဆင့်မှာ ထည့်မလဲ"),
                                      options=[1, 2, 3],
                                      format_func=lambda _n: f"{_n} · {_ui_stage_display(_n)}",
                                      key="uic_add_stage"))
    _ac1, _ac2 = st.columns([4, 1])
    with _ac1:
        st.text_input(T("New step name", "အဆင့်သစ် နာမည်"), value="",
                      key=f"uic_add_name_{stage_no or 'dash'}", label_visibility="collapsed",
                      placeholder=T("e.g. My checklist", "ဥပမာ — ကိုယ့် checklist"))
    with _ac2:
        if st.button(T("Add", "ထည့်မယ်"), key=f"uic_add_go_{stage_no or 'dash'}", use_container_width=True):
            _nm = str(st.session_state.get(f"uic_add_name_{stage_no or 'dash'}") or "").strip()
            if _nm and _ui_add_custom(_add_stage, _nm):
                _flash(T("Step added — it is your own notes space; it never counts toward progress.",
                         "အဆင့်သစ် ထည့်ပြီးပြီ — ကိုယ့်မှတ်စု ထားတဲ့နေရာပါ၊ တိုးတက်မှု ရာခိုင်နှုန်းမှာ ဘာမှ မပါဘူး။"))
            elif not _nm:
                _flash(T("Type a name first.", "နာမည် အရင် ရိုက်ပါ။"), kind="warning")
            st.rerun()
    if st.session_state.get("ui_custom_reset_ask"):
        st.warning(T("Reset to the standard layout? Your custom order, names, hidden steps and custom notes are removed. Project data is never touched.",
                     "ပုံမှန် ပုံစံကို ပြန်ထားမလား — စိတ်ကြိုက် အစဉ်၊ နာမည်၊ ဖျောက်ထားတာနဲ့ ကိုယ့်မှတ်စုတွေ ပျက်မယ်။ Project data ဘာမှ မထိဘူး။"))
        _rc1, _rc2 = st.columns(2)
        if _rc1.button(T("Yes, reset", "သေချာ ပြန်ထားမယ်"), key="uic_reset_yes", type="primary"):
            _ui_reset()
            st.session_state.pop("ui_custom_reset_ask", None)
            st.session_state.pop("rf_customize", None)
            _flash(T("Standard layout restored.", "ပုံမှန် ပုံစံအတိုင်း ပြန်ဖြစ်ပြီ။"))
            st.rerun()
        if _rc2.button(T("Cancel", "မလုပ်တော့ဘူး"), key="uic_reset_no"):
            st.session_state.pop("ui_custom_reset_ask", None)
            st.rerun()
    elif st.button(T("Reset to default", "ပုံမှန်အတိုင်း ပြန်ထားမယ်"), key="uic_reset"):
        st.session_state["ui_custom_reset_ask"] = True
        st.rerun()


def _render_ui_custom_row_list(stage_no, prefix):
    """Compact list of one stage's rows with their controls — used on the
    Dashboard (all 3 stages) and on Stage 1 pages (no accordion there).
    Stages 2/3 show the same controls inside their accordion rows."""
    for _row in _ui_display_rows(stage_no):
        _nm = T(_row["name_en"], _row["name_mm"])
        _tag = T(" · hidden", " · ဖျောက်ထားတယ်") if _row["hidden"] else ""
        _tag += T(" · your notes", " · ကိုယ့်မှတ်စု") if _row["custom"] else ""
        st.markdown(f"**{(_row['num'] + ' · ') if _row['num'] else ''}{_nm}**{_tag}")
        _render_ui_row_controls(stage_no, _row, f"{prefix}_{stage_no}")
        if _row["custom"]:
            _render_ui_custom_notes(_row, f"{prefix}_{stage_no}")
        st.divider()


def _section_index(stage_no, page_id):
    for _i, _sec in enumerate(_STAGE_SECTIONS.get(stage_no, [])):
        if any(p == page_id for p, _a, _b in _sec[2]):
            return _i
    return 0


def _go_section(stage_no):
    """Section bar clicked: open the last page used in that section (or its first)."""
    _i = st.session_state.get(f"sec_radio_{stage_no}", 0)
    _ids = [p for p, _a, _b in _STAGE_SECTIONS[stage_no][_i][2]]
    _last = st.session_state.get(f"sec_last_{stage_no}_{_i}")
    st.session_state["page"] = _last if _last in _ids else _ids[0]


def _go_step(stage_no, sec_i):
    """Step bar clicked: open that step's page."""
    _ids = [p for p, _a, _b in _STAGE_SECTIONS[stage_no][sec_i][2]]
    st.session_state["page"] = _ids[st.session_state.get(f"step_radio_{stage_no}_{sec_i}", 0)]


def _nav_btn(label, key, active, target):
    if st.sidebar.button(
        label, key=key, use_container_width=True,
        type="primary" if active else "secondary",
    ):
        st.session_state["page"] = target
        st.rerun()


# Design copy: line icons (rf_design) per page — sidebar, page titles, cards.
_RF_ICONS = {
    "Dashboard": "home", "FGD Path": "mic", "New Project": "plus", "Prompt Library": "book",
    "Client Brief": "brief", "Proposal & Quotation": "quote",
    "Research Design": "checklist", "Fieldworks": "mic",
    "Upload & Transcribe": "folder-up", "Batch Processing": "layers", "Upload & Split": "scissors",
    "Transcripts": "transcript", "Data Cleansing": "shield-check",
    "Market Analysis": "magnifier-chart", "Quantitative Analysis": "pie", "Insights": "bulb",
    "Reports": "report", "Report Editor": "edit", "Presentation": "slides",
    "Profile": "people",
}
_RF_STAGE_ICONS = {1: "brief", 2: "mic", 3: "magnifier-chart"}


def _rf_stage_pages(stage_no):
    """Pages of a stage in menu order (from _STAGE_SECTIONS; one-page stages: their home).
    v4.08: a page can back two sub-steps (Research Design: Screener + DG;
    Fieldworks: Recruitment + Survey; Data Cleansing: cleansing + Codebook),
    so each page is listed once, in first-appearance order."""
    _secs = _STAGE_SECTIONS.get(stage_no)
    if not _secs:
        return [_STAGE_HOME[stage_no]]
    _seen = []
    for _sec in _secs:
        for p, _a, _b in _sec[2]:
            if p not in _seen:
                _seen.append(p)
    return _seen


_cur_stage = PAGE_STAGE.get(st.session_state["page"])
# office-ui start — the left sidebar is replaced by the ribbon tab row (same
# destinations, same click rule as rf.render_sidebar; language / theme
# buttons call the same prefs the Profile page uses).
def _rfo_toggle_lang():
    _v = "EN" if st.session_state.get("lang", "EN") == "MM" else "MM"
    st.session_state["lang"] = _v
    st.session_state["lang_seg"] = _v
    _update_ui_prefs(theme=st.session_state.get("theme", "light"), lang=_v)


def _rfo_toggle_theme():
    _v = "light" if st.session_state.get("theme", "light") == "dark" else "dark"
    st.session_state["theme"] = _v
    st.session_state["theme_seg"] = _v
    _update_ui_prefs(theme=_v, lang=st.session_state.get("lang", "EN"))


with _rfo_chrome:
    st.session_state["page"] = rfo.render_top_nav(
        [{"label": _ui_stage_display(_n, short=True), "pages": _rf_stage_pages(_n)} for _n in range(1, 4)],
        st.session_state["page"],
        top_items=[("Dashboard", page_label("Dashboard"))],
        bottom_items=[("New Project", T("New project", "Project အသစ်")),
                      ("Prompt Library", page_label("Prompt Library")),
                      ("Profile", page_label("Profile"))],
        stage_targets=[st.session_state.get(f"stage_last_{_n}", _STAGE_HOME[_n]) for _n in range(1, 4)],
        tools=[("မြန်မာ" if st.session_state.get("lang", "EN") == "EN" else "English", _rfo_toggle_lang),
               (T("Dark", "အမှောင်") if st.session_state.get("theme", "light") == "light" else T("Light", "အလင်း"),
                _rfo_toggle_theme)],
    )
    _rfo_ribslot = st.container(key="rfo_ribslot")
# office-ui end

_storage_label = (
    T("Storage: Google Drive (OAuth)", "သိမ်းဆည်းမှု: Google Drive (OAuth)") if DRIVE_AUTH == "oauth"
    else T("Storage: Google Drive", "သိမ်းဆည်းမှု: Google Drive") if DRIVE_AUTH == "service"
    else T("Storage: Local (PC)", "သိမ်းဆည်းမှု: Local (PC)")
)
# v3.77: Settings moved to the Profile page — the sidebar keeps only the
# user line and the short footer.
# v3.71 font size: drag slider, full width, same as v3.69/v3.70.
# v3.80: Settings rows are segmented controls now (the two-button pills could
# never be both narrow and joined in a wide column, and the font slider's end
# labels were invisible). Each callback syncs the widget value into the
# session state the rest of the app reads, then saves the pref.
def _lang_seg_changed():
    _v = st.session_state.get("lang_seg", "EN")
    if _v in ("EN", "MM"):
        st.session_state["lang"] = _v
        _update_ui_prefs(theme=st.session_state.get("theme", "light"), lang=_v)


def _theme_seg_changed():
    _v = st.session_state.get("theme_seg", "light")
    if _v in ("light", "dark"):
        st.session_state["theme"] = _v
        _update_ui_prefs(theme=_v, lang=st.session_state.get("lang", "EN"))


def _font_seg_changed():
    _v = st.session_state.get("font_seg", "normal")
    if _v in ("small", "normal", "large"):
        st.session_state["font_size"] = _v
        _update_ui_prefs(font_size=_v)
# office-ui: user line + version are in the title bar, storage in the status bar.

_pending_q = [i for i in _load_sync_queue()
              if i.get("project", "Default") == st.session_state.get("active_project", "Default")]
if _pending_q:
    st.warning(T(f"Sync queue: {len(_pending_q)} file(s) waiting to upload to Drive", f"Sync queue: {len(_pending_q)} ဖိုင် Drive ကို တင်ဖို့ စောင့်နေတယ်"))
    if st.button(T("↻ Retry upload", "↻ ပြန်တင်မယ်"), key="retry_queue"):
        _done, _left = retry_sync_queue()
        if _left:
            st.warning(T(f"{_done} file(s) uploaded, {_left} left", f"{_done} ဖိုင် တင်ပြီးပြီ၊ {_left} ဖိုင် ကျန်သေးတယ်"))
        else:
            st.success(T(f"{_done} file(s) uploaded ✓", f"{_done} ဖိုင် တင်ပြီးပြီ ✓"))
        st.rerun()

st.session_state["page"] = rfo.nav_guard(st.session_state["page"], set(_RF_ICONS))  # office8-A2
page = st.session_state["page"]
# office30: the 1.1 "AI filled" banner is for reviewing the fill on 1.1
# only — leaving the page unsaved discards it (saving already clears it),
# so it does not greet the user again on a later visit.
if page != "Client Brief":
    st.session_state.pop("brief_ai_fill_report", None)

# Design copy: the top bar is drawn above (rf.render_topbar). The search text it
# holds feeds the app's own search below, unchanged.
_search_q = ""  # office4: search row removed
if page in _RF_ICONS:
    rf.title_icon(_RF_ICONS[page])
if _search_q:
    _q = _search_q.strip().lower()
    _hits = []
    for _p in st.session_state.get("project_list", ["Default"]):
        if _q in _p.lower():
            _hits.append((f"Project: {_p}", _p, "project"))
    for _pg in _RF_ICONS:
        _pg_lab = T("New project", "Project အသစ်") if _pg == "New Project" else page_label(_pg)
        if _q in _pg.lower() or _q in str(_pg_lab).lower() or _q in str(_PAGE_MM.get(_pg, "")).lower():
            _hits.append((T("Page", "စာမျက်နှာ") + f": {_pg_lab}", _pg, "page"))
    _scan = ((AUDIO_DIR, "Upload & Transcribe"), (OUTPUT_DIR, "Transcripts"),
             (ANALYSIS_DIR, "Market Analysis"), (REPORTS_DIR, "Reports"))
    for _folder, _target in _scan:
        for _f in _folder.glob("*"):
            if _f.is_file() and _q in _f.name.lower():
                _hits.append((f"{_f.name}", _target, "file"))
    if _hits:
        for _i, (_label, _target, _kind) in enumerate(_hits[:6]):
            if st.button(_label, key=f"search_hit_{_i}"):
                if _kind == "project":
                    st.session_state["project_select_target"] = _target
                else:
                    st.session_state["page"] = _target
                st.rerun()
    else:
        st.caption(T("No matches in this project.", "ဒီ project ထဲမှာ မတွေ့ဘူး။"))

# Navigation lives in the sidebar only (the top stepper row was removed in v3.9).

def _data_prep_counts():
    """Real counts behind Stage 4 (Data Preparation): audio, transcripts,
    merged full transcripts, split chunks, still-untranscribed audio."""
    audio_files = [f for f in AUDIO_DIR.glob("*") if f.is_file()]
    audio_n = len(audio_files)
    tr_n = len(get_transcript_files())
    merged_n = len(list(MERGED_DIR.glob("*_full.txt")))
    chunk_n = len([f for f in AUDIO_DIR.glob("*(*).wav")]
                  + [f for f in AUDIO_DIR.glob("*(*).mp3")]
                  + [f for f in AUDIO_DIR.glob("*(*).m4a")])
    pending_n = len([f for f in audio_files
                     if f.suffix.lower() in {".mp3", ".wav", ".m4a"}
                     and not (OUTPUT_DIR / (f.stem + ".txt")).exists()])
    return audio_n, tr_n, merged_n, chunk_n, pending_n


def _stage_item(en, mm, state):
    """One workflow sub-item: (English, Myanmar, state) with state 'done',
    'todo' (feature exists, no data yet) or 'coming' (not built yet)."""
    return (en, mm, state)


# v4.09: this whole codebook block moved up here from below the batch
# section — no logic changed. The stage-page header calls stage_status()
# (and its 3.3 codebook check) before the old location in the file, so
# load_codebook() / _codebook_path() must already be defined by then.
# --- Persona codebook (v4.01, Step 1 of the persona analysis pipeline) ---
# The codebook is the list of codes used to tag transcript quotes in the
# coding step (a later version). It lives WITH the project:
# notes/codebook.json, written by store_write_text so it is uploaded to
# the project's Drive notes folder and pulled back by sync_from_drive —
# it survives a redeploy/reboot, like notes/batch_queue.json (v3.97).
# The default codebook is a starting point for the owner to review and
# edit, not final. Codes never contain respondent quotes — definitions
# describe what to look for; counts are computed in Python in a later
# step, never by AI. The three 1-5 ratings are NOT codes (they are
# numbers) and are kept as separate rating tags.
_CODEBOOK_FILE = "codebook.json"
_CODEBOOK_DIMENSIONS = [
    {"id": "context", "name_en": "Context & Profile", "name_mm": "အခြေအနေ နှင့် ကိုယ်ရေးအကျဉ်း"},
    {"id": "motivations", "name_en": "Core Motivations", "name_mm": "အဓိက လိုလားချက် နှင့် တွန်းအား"},
    {"id": "behaviors", "name_en": "Behaviors & Habits", "name_mm": "လုပ်ကိုင်နေကျ အလေ့အထ"},
    {"id": "pain", "name_en": "Pain Points & Barriers", "name_mm": "အခက်အခဲ နှင့် အတားအဆီး"},
    {"id": "triggers", "name_en": "Triggers & Decision Drivers", "name_mm": "အပြောင်းအလဲ ဖြစ်စေမည့် အချက်"},
]
_CODEBOOK_DIM_IDS = tuple(d["id"] for d in _CODEBOOK_DIMENSIONS)
_CODEBOOK_DIM_SHORT = {"context": "ctx", "motivations": "mot", "behaviors": "beh", "pain": "pain", "triggers": "trg"}
# Default codes, derived from the YKKO discussion guide's 9 sections
# mapped onto the 5 persona dimensions, plus the EVP promises as codes
# (Card A: 4 promises; Card B: 3 values). No invented respondent quotes
# anywhere — definitions and include/exclude describe what to look for.
_CODEBOOK_DEFAULT_CODES = [
    {"id": "ctx_daily_rhythm", "dimension": "context",
     "name_en": "Daily routine & work rhythm", "name_mm": "နေ့စဉ် အလုပ်လည်ပတ်ပုံ",
     "definition": "How a normal workday runs from start to finish — shifts, peak hours, handover and going home.",
     "definition_mm": "ပုံမှန် အလုပ်တစ်နေ့တာ မနက်ကနေ ညအိမ်ပြန်တဲ့အထိ ဘယ်လို လည်ပတ်လဲ။",
     "include": "Descriptions of a typical day, shift times, busy hours, daily tasks in order.",
     "exclude": "Feelings about whether the day is good or bad (use pain/motivations); what they wish would change (use pain_magic_wand)."},
    {"id": "ctx_role_clarity", "dimension": "context",
     "name_en": "Role clarity & JD fit", "name_mm": "ရာထူး ရှင်းလင်းမှုနှင့် JD ကိုက်ညီမှု",
     "definition": "What the job description says versus what the person actually does, and whether the role fits their interests.",
     "definition_mm": "JD ထဲက တာဝန်နဲ့ လက်တွေ့လုပ်နေရတာ ကိုက်လား, ကိုယ်စိတ်ဝင်စားတဲ့ အလုပ်နဲ့ ကိုက်လား။",
     "include": "JD tasks, extra tasks outside the JD, fit between role, department and personal interest.",
     "exclude": "Training wishes (mot_skills_training); promotion hopes (mot_growth)."},
    {"id": "ctx_tenure_background", "dimension": "context",
     "name_en": "Tenure & background", "name_mm": "လုပ်သက်နှင့် နောက်ခံ",
     "definition": "How long the person has been at YKKO and how they arrived here.",
     "definition_mm": "YKKO မှာ လုပ်သက် ဘယ်လောက်ရှိပြီလဲ, ဘယ်လိုရောက်လာလဲ။",
     "include": "Length of service, previous jobs, how they first came to YKKO.",
     "exclude": "Why they chose YKKO over other offers (mot_join_attraction)."},
    {"id": "ctx_onboarding", "dimension": "context",
     "name_en": "Onboarding & expectation vs reality", "name_mm": "အလုပ်စဝင်ခြင်းနှင့် မျှော်လင့်ချက် vs လက်တွေ့",
     "definition": "The first month at YKKO — what matched expectations and what was different from what they imagined.",
     "definition_mm": "အလုပ်စဝင်တဲ့ ပထမတစ်လ — ထင်ထားတာနဲ့ တူတာက ဘာလဲ, ကွာတာက ဘာလဲ။",
     "include": "First-week and first-month experience, surprises, what was as expected.",
     "exclude": "Current daily routine (ctx_daily_rhythm); current pain points (pain_operational)."},
    {"id": "ctx_culture_image", "dimension": "context",
     "name_en": "Culture image (YKKO as a person)", "name_mm": "ယဉ်ကျေးမှု ပုံရိပ် (YKKO ကို လူအဖြစ်)",
     "definition": "How employees picture YKKO's culture as a person — its personality, best trait, and what to improve.",
     "definition_mm": "YKKO ကို လူတစ်ယောက်အဖြစ် မြင်ရင် ဘယ်လို စရိုက်လဲ, အားသာချက်က ဘာလဲ, ဘာပြင်စေချင်လဲ။",
     "include": "Personification answers, best trait, area for improvement, best-day and worst-day stories about the culture.",
     "exclude": "Specific operational problems (pain_operational); how leaders support people (beh_team_support)."},
    {"id": "mot_join_attraction", "dimension": "motivations",
     "name_en": "Why they joined (attraction drivers)", "name_mm": "ဘာကြောင့် ဝင်လာရခြင်း (ဆွဲဆောင်မှု)",
     "definition": "What attracted the person to YKKO before joining — how they heard about the job, the brand image as a customer, and the key reason they chose YKKO over other offers.",
     "definition_mm": "အလုပ်မဝင်ခင် YKKO ကို ဘာကြောင့် ရွေးခဲ့လဲ — ဘယ်ကနေ သိခဲ့လဲ, အပြင်ကနေ brand ကို ဘယ်လိုမြင်ခဲ့လဲ။",
     "include": "How they heard about the job, brand image before joining, the deciding attraction.",
     "exclude": "Pay and benefits as a company promise (evp_rewards); first-month experience (ctx_onboarding)."},
    {"id": "mot_pride", "dimension": "motivations",
     "name_en": "Pride & social recognition", "name_mm": "ဂုဏ်ယူမှုနှင့် အသိအမှတ်ပြုမှု",
     "definition": "Feeling proud to work at YKKO and being recognised by family and friends for it.",
     "definition_mm": "YKKO မှာ အလုပ်လုပ်ရတာ ဂုဏ်ယူမိတာ, မိသားစုနဲ့ မိတ်ဆွေတွေက အသိအမှတ်ပြုတာ။",
     "include": "Proud moments, pride rating talk, how family and friends react.",
     "exclude": "The company's legacy promise (evp_legacy); career growth hopes (mot_growth)."},
    {"id": "mot_stay", "dimension": "motivations",
     "name_en": "Why they stay (retention drivers)", "name_mm": "ဘာကြောင့် ဆက်နေခြင်း",
     "definition": "The core reasons the person stays at YKKO until today, including things they will not give up (non-negotiables).",
     "definition_mm": "ဒီနေ့အထိ YKKO မှာ ဆက်နေရတဲ့ အဓိကအကြောင်းရင်း, လုံးဝ အလျှော့မပေးနိုင်တဲ့ အချက်။",
     "include": "Retention-sentence answers, non-negotiable factors, what keeps them here.",
     "exclude": "A single moment that nearly made them leave (trg_decision_moment); push factors driving others away (pain_push_factors)."},
    {"id": "mot_growth", "dimension": "motivations",
     "name_en": "Career growth & promotion", "name_mm": "အလုပ်တိုးတက်မှုနှင့် ရာထူးတက်လမ်း",
     "definition": "What career growth means to the person, their short- and long-term vision, and how open and fair the promotion and appraisal system feels.",
     "definition_mm": "အလုပ်မှာ တိုးတက်တယ်ဆိုတာ ဘာကိုဆိုလိုလဲ, ရေတို/ရေရှည် မျှော်မှန်းချက်, ရာထူးတက်လမ်း ပွင့်လင်းပြီး မျှတလား။",
     "include": "What growth means, 1-year and 3-5-year hopes, promotion transparency and fairness.",
     "exclude": "The company's leadership-development promise (evp_leadership_factory); training courses (mot_skills_training)."},
    {"id": "mot_skills_training", "dimension": "motivations",
     "name_en": "Skills & training", "name_mm": "ကျွမ်းကျင်မှုနှင့် သင်တန်း",
     "definition": "Useful skills gained at YKKO, training attended and how useful it was, and practical training the person still wants.",
     "definition_mm": "YKKO မှာ ရလာတဲ့ အသုံးဝင်တဲ့ အရည်အချင်း, တက်ခဲ့တဲ့ သင်တန်း, နောက်ထပ် လိုချင်တဲ့ သင်တန်း။",
     "include": "Transferable skills, training attended, training wanted.",
     "exclude": "Promotion hopes (mot_growth); the leadership promise (evp_leadership_factory)."},
    {"id": "evp_rewards", "dimension": "motivations",
     "name_en": "EVP: Industry-Competitive Rewards", "name_mm": "EVP: ဈေးကွက်နဲ့ကိုက်ညီတဲ့ လစာနှင့် ခံစားခွင့်",
     "definition": "Talk about YKKO's promise of fair pay and benefits matching market standards — whether real experience matches the promise.",
     "definition_mm": "ဈေးကွက်စံနှုန်းနဲ့ ကိုက်ညီတဲ့ လစာနဲ့ ခံစားခွင့် ပေးမယ်ဆိုတဲ့ ကတိ — လက်တွေ့နဲ့ ကိုက်လား။",
     "include": "Pay and benefits fairness versus the market, whether the promise feels true or has a gap.",
     "exclude": "Personal reasons for joining (mot_join_attraction); general career growth (mot_growth). Use ONLY when the speaker talks about the promise itself."},
    {"id": "evp_leadership_factory", "dimension": "motivations",
     "name_en": "EVP: Leadership Factory", "name_mm": "EVP: ခေါင်းဆောင်ဖြစ်စေခြင်း",
     "definition": "Talk about YKKO's promise to grow skills and bring out leadership ability — whether real experience matches the promise.",
     "definition_mm": "ကျွမ်းကျင်မှု တိုးတက်စေပြီး ခေါင်းဆောင်နိုင်စွမ်း ဖော်ထုတ်ပေးမယ်ဆိုတဲ့ ကတိ — လက်တွေ့နဲ့ ကိုက်လား။",
     "include": "Leadership development the company provides, whether the promise feels true or has a gap.",
     "exclude": "Personal growth hopes (mot_growth); training courses (mot_skills_training). Use ONLY when the speaker talks about the promise itself."},
    {"id": "evp_legacy", "dimension": "motivations",
     "name_en": "EVP: A Trusted Legacy", "name_mm": "EVP: ဂုဏ်ယူစရာ အစဉ်အလာ",
     "definition": "Talk about YKKO's promise of being part of a proud legacy and shaping the future — whether real experience matches the promise.",
     "definition_mm": "ဂုဏ်ယူစရာ အစဉ်အလာရဲ့ တစ်စိတ်တစ်ပိုင်း ဖြစ်ပြီး အနာဂတ်ကို ပုံဖော်ခွင့်ရမယ်ဆိုတဲ့ ကတိ — လက်တွေ့နဲ့ ကိုက်လား။",
     "include": "Being part of the legacy, shaping the future, whether the promise feels true or has a gap.",
     "exclude": "Personal pride moments (mot_pride). Use ONLY when the speaker talks about the promise itself."},
    {"id": "evp_impact", "dimension": "motivations",
     "name_en": "EVP: Meaningful Impact", "name_mm": "EVP: အဓိပ္ပာယ်ရှိတဲ့ အလုပ်",
     "definition": "Talk about YKKO's promise of creating meaningful work beyond one's own duties — whether real experience matches the promise.",
     "definition_mm": "ကိုယ့်တာဝန်ထက် ကျော်ပြီး အဓိပ္ပာယ်ရှိတဲ့ အလုပ်ကို ဖန်တီးခွင့်ရမယ်ဆိုတဲ့ ကတိ — လက်တွေ့နဲ့ ကိုက်လား။",
     "include": "Meaningful work beyond the job, whether the promise feels true or has a gap.",
     "exclude": "Daily tasks (ctx_daily_rhythm). Use ONLY when the speaker talks about the promise itself."},
    {"id": "beh_team_support", "dimension": "behaviors",
     "name_en": "Team & leadership support", "name_mm": "အဖွဲ့နှင့် အထက်လူကြီး ပံ့ပိုးမှု",
     "definition": "How the person gets help from peers and line managers when things get hard, and how freely they can speak up with ideas.",
     "definition_mm": "အခက်အခဲ ကြုံရင် လုပ်ဖော်ကိုင်ဖက်နဲ့ အထက်လူကြီးဆီက ဘယ်လို ပံ့ပိုးမှု ရလဲ, အကြံကို ပွင့်ပွင့်လင်းလင်း တင်ပြလို့ရလား။",
     "include": "Peer support, manager support, speaking up, psychological safety.",
     "exclude": "Specific operational problems (pain_operational); culture image (ctx_culture_image)."},
    {"id": "beh_media_habits", "dimension": "behaviors",
     "name_en": "Media & job-search habits", "name_mm": "မီဒီယာ အသုံးပြုမှုနှင့် အလုပ်ရှာပုံ",
     "definition": "Which digital platforms the person uses in free time, what content they watch, and what they look at first in a job advertisement.",
     "definition_mm": "အားလပ်ချိန်မှာ ဘယ် platform တွေ သုံးလဲ, ဘာတွေ ကြည့်လဲ, အလုပ်ခေါ်စာမှာ ဘာကို အရင် ကြည့်လဲ။",
     "include": "Facebook, TikTok, Viber, Telegram, LinkedIn and YouTube use; job-ad behaviour; best channel for internal updates.",
     "exclude": "Recruitment messages they suggest (trg_ideal_persona)."},
    {"id": "evp_own_it", "dimension": "behaviors",
     "name_en": "EVP value: Own It", "name_mm": "EVP တန်ဖိုး: Own It",
     "definition": "Talk about the value of owning traditions, being honest and taking responsibility — whether it is lived daily in their team or branch.",
     "definition_mm": "အစဉ်အလာကို တန်ဖိုးထားပြီး ရိုးသားဖြောင့်မတ်စွာ တာဝန်ယူတယ်ဆိုတဲ့ တန်ဖိုး — နေ့စဉ် အသက်ဝင်လား။",
     "include": "Responsibility, honesty, whether the value is lived or hard to practise.",
     "exclude": "General culture image (ctx_culture_image). Use ONLY when the speaker talks about this value."},
    {"id": "evp_be_bold", "dimension": "behaviors",
     "name_en": "EVP value: Be Bold", "name_mm": "EVP တန်ဖိုး: Be Bold",
     "definition": "Talk about the value of being curious, questioning routines and turning ideas into action — whether it is lived daily.",
     "definition_mm": "သိချင်စိတ်ရှိပြီး လုပ်ရိုးလုပ်စဉ်ကို မေးခွန်းထုတ်ရဲကာ အကြံကို လက်တွေ့ ဖော်ဆောင်တယ်ဆိုတဲ့ တန်ဖိုး — နေ့စဉ် အသက်ဝင်လား။",
     "include": "Curiosity, challenging routines, acting on ideas.",
     "exclude": "General culture image (ctx_culture_image). Use ONLY when the speaker talks about this value."},
    {"id": "evp_win_together", "dimension": "behaviors",
     "name_en": "EVP value: Win Together", "name_mm": "EVP တန်ဖိုး: Win Together",
     "definition": "Talk about the value of respecting every voice, helping each other and celebrating success together — whether it is lived daily.",
     "definition_mm": "အသံတိုင်းကို လေးစားပြီး အချင်းချင်း ကူညီကာ အောင်မြင်မှုကို အတူတူ ဂုဏ်ပြုတယ်ဆိုတဲ့ တန်ဖိုး — နေ့စဉ် အသက်ဝင်လား။",
     "include": "Respect, helping each other, shared success.",
     "exclude": "Peer support in hard times (beh_team_support). Use ONLY when the speaker talks about this value."},
    {"id": "pain_operational", "dimension": "pain",
     "name_en": "Operational pain points", "name_mm": "လုပ်ငန်းလည်ပတ်မှု အခက်အခဲ",
     "definition": "Day-to-day operational problems — shift schedules, peak-hour pressure and physical strain (shop and kitchen), or workload, coordination and system bottlenecks (office).",
     "definition_mm": "နေ့စဉ် လုပ်ငန်းလည်ပတ်မှုမှာ ကြုံရတဲ့ အခက်အခဲ — shift, peak hour ဖိအား, workload, ဌာနအချင်းချင်း ချိတ်ဆက်မှု, system အတားအဆီး။",
     "include": "Shift problems, peak pressure, workload sharing, cross-team coordination, process bottlenecks, worst-day stories.",
     "exclude": "Reasons people leave (pain_push_factors); the one change they want most (pain_magic_wand)."},
    {"id": "pain_push_factors", "dimension": "pain",
     "name_en": "Push factors & why people leave", "name_mm": "ထွက်သွားစေသော အကြောင်းရင်း",
     "definition": "Reasons colleagues left YKKO and what pushes people away — and which industries or companies they moved to.",
     "definition_mm": "လုပ်ဖော်ကိုင်ဖက်တွေ ဘာကြောင့် ထွက်သွားလဲ, ဘယ်လို အကြောင်းရင်းတွေက တွန်းပို့လဲ, ထွက်ပြီး ဘယ်ကို ပြောင်းသွားလဲ။",
     "include": "Push factors seen in others, where leavers went, what would push the speaker away.",
     "exclude": "A single tipping-point moment (trg_decision_moment); the one change they want most (pain_magic_wand)."},
    {"id": "pain_magic_wand", "dimension": "pain",
     "name_en": "Magic Wand: the one change", "name_mm": "Magic Wand: အပြောင်းလဲချင်ဆုံး တစ်ခု",
     "definition": "The single thing in YKKO's work system the person would change immediately if they could.",
     "definition_mm": "YKKO ရဲ့ လုပ်ငန်းခွင်စနစ်ထဲက တစ်ခုတည်းကို ချက်ချင်းပြောင်းလဲခွင့်ရရင် ဘာကို အရင် ပြောင်းချင်လဲ။",
     "include": "The one change named, why it matters most.",
     "exclude": "General complaints (pain_operational); reasons people leave (pain_push_factors)."},
    {"id": "trg_decision_moment", "dimension": "triggers",
     "name_en": "Decision moment (tipping point)", "name_mm": "ဆုံးဖြတ်ချက် အခိုက်အတန့်",
     "definition": "A moment the person thought about leaving — why they considered it, and what made them stay in the end.",
     "definition_mm": "အလုပ်ထွက်ဖို့ စဉ်းစားမိတဲ့ အခိုက်အတန့် — ဘာကြောင့် စဉ်းစားမိပြီး, နောက်ဆုံး ဘာကြောင့် ပြန်ဆက်နေဖြစ်လဲ။",
     "include": "Tipping-point moments, what stopped them leaving.",
     "exclude": "General push factors (pain_push_factors); reasons they stay (mot_stay)."},
    {"id": "trg_benchmark", "dimension": "triggers",
     "name_en": "Employer benchmarking", "name_mm": "တခြား အလုပ်ရှင်များနှင့် နှိုင်းယှဉ်ခြင်း",
     "definition": "How YKKO compares with other employers — where YKKO is better, what only YKKO offers, and where others are ahead.",
     "definition_mm": "တခြား ကုမ္ပဏီတွေနဲ့ ယှဉ်ရင် YKKO က ဘာသာလဲ, YKKO မှာပဲ ရနိုင်တာ ဘာလဲ, တခြားက သာတာ ဘာလဲ။",
     "include": "Competitor strengths, YKKO's unique benefits, areas to catch up, where similar jobs exist.",
     "exclude": "The EVP promises themselves (evp_* codes)."},
    {"id": "trg_ideal_persona", "dimension": "triggers",
     "name_en": "Ideal employee & recruitment message", "name_mm": "အကိုက်ညီဆုံး ဝန်ထမ်းပုံရိပ်နှင့် ခေါ်ယူရေး စကား",
     "definition": "What kind of person fits and thrives at YKKO, who would not fit, what they would tell a friend applying, and the key message and visuals recruitment should show.",
     "definition_mm": "YKKO နဲ့ အကိုက်ညီဆုံး လူမျိုး ဘယ်လိုလဲ, ဘယ်လိုလူနဲ့ အဆင်မပြေနိုင်လဲ, သူငယ်ချင်းကို ဘာကြိုပြောမလဲ, ခေါ်ယူရေးမှာ ဘာ message ပြသင့်လဲ။",
     "include": "Ideal employee traits, who does not fit, advice to a friend, campaign message and visuals.",
     "exclude": "Media habits (beh_media_habits)."},
    {"id": "trg_message_leadership", "dimension": "triggers",
     "name_en": "Message to leadership", "name_mm": "ဦးဆောင်သူများထံ စကား",
     "definition": "The one direct message the person would give YKKO's top management.",
     "definition_mm": "YKKO ရဲ့ ဦးဆောင်သူများဆီကို တိုက်ရိုက် ပြောချင်တဲ့ အကြံပြုစကား တစ်ခွန်း။",
     "include": "The direct message, what leadership should hear.",
     "exclude": "General complaints (pain_operational); the one change (pain_magic_wand)."},
]
# The three 1-5 ratings from the discussion guide. These are NUMBERS, not
# codes — they are recorded here so they are not mistaken for codes.
# Summarise them in Python (counts and averages from recorded numbers).
_CODEBOOK_DEFAULT_RATINGS = [
    {"id": "rating_pride", "name_en": "Pride (1–5)", "name_mm": "ဂုဏ်ယူမှု (1–5)",
     "definition": "How proud the person feels to be a YKKO employee, rated 1 to 5.",
     "definition_mm": "YKKO ဝန်ထမ်းဖြစ်ရတာ ဂုဏ်ဘယ်လောက်ယူလဲ, 1 ကနေ 5 အထိ။",
     "source": "DG Section 3"},
    {"id": "rating_psych_safety", "name_en": "Psychological safety (1–5)", "name_mm": "ပွင့်လင်းစွာ ပြောဆိုခွင့် (1–5)",
     "definition": "How freely the person can speak up with ideas, rated 1 to 5.",
     "definition_mm": "အကြံဉာဏ်တွေကို ပွင့်ပွင့်လင်းလင်း တင်ပြခွင့် ဘယ်လောက်ရှိလဲ, 1 ကနေ 5 အထိ။",
     "source": "DG Section 4"},
    {"id": "rating_promotion", "name_en": "Promotion transparency & fairness (1–5)", "name_mm": "ရာထူးတက်လမ်း ပွင့်လင်းမှုနှင့် မျှတမှု (1–5)",
     "definition": "How open and fair the promotion path and appraisal system feel, rated 1 to 5.",
     "definition_mm": "ရာထူးတက်လမ်းနဲ့ စွမ်းဆောင်ရည် စစ်ဆေးမှု ပွင့်လင်းပြီး မျှတလား, 1 ကနေ 5 အထိ။",
     "source": "DG Section 5"},
]


# --- Coded quotes (office-merge; per project, notes/coded_quotes.json) ---
# Which codebook codes the researcher attached to which quote. Only rows
# that carry a code, a rating or a note are saved. Each row keeps a copy of
# the quote text + source, so a re-run analysis never silently drops coding:
# a row whose quote is no longer in the saved analysis files stays in the
# file and is counted as "orphan" for the researcher to see.
CODED_QUOTES_FILE = "coded_quotes.json"
_CODED_QUOTES_MAX_CODES = 3


def _coded_quotes_path():
    return _safe_storage_path("notes", CODED_QUOTES_FILE)


_CODED_QUOTES_CORE = ("id", "quote", "speaker", "source", "analysis_file", "finding", "section",
                      "codes", "rating", "note")
_CODED_QUOTES_OPT_STR = ("participant_id", "department", "chunk_file", "timestamp", "evidence",
                         "confidence", "dimension", "evp")  # office11: optional, contract v1


def _coded_quotes_plain(v, depth=0):
    """True when an unknown value is plain JSON data that is safe to keep."""
    if v is None or isinstance(v, (str, int, float, bool)):
        return not (isinstance(v, float) and v != v)
    if depth >= 3:
        return False
    if isinstance(v, list):
        return len(v) <= 200 and all(_coded_quotes_plain(x, depth + 1) for x in v)
    if isinstance(v, dict):
        return len(v) <= 200 and all(isinstance(k, str) and _coded_quotes_plain(x, depth + 1) for k, x in v.items())
    return False


def _coded_quotes_clean(data):
    """Validated copy, or None when the data is not a coded-quotes file."""
    if not isinstance(data, dict) or not isinstance(data.get("quotes"), list):
        return None
    _out, _seen = [], set()
    for _q in data["quotes"]:
        if not isinstance(_q, dict):
            continue
        _id = str(_q.get("id") or "").strip()
        _codes = [str(c).strip() for c in (_q.get("codes") or []) if str(c or "").strip()]
        _codes = list(dict.fromkeys(_codes))[:_CODED_QUOTES_MAX_CODES]
        _rating = str(_q.get("rating") or "").strip()
        _note = str(_q.get("note") or "").strip()
        # office11: the optional persona fields (contract v1) and any other plain unknown key are KEPT,
        # so a save from the Quotes tab never wipes the mapping data. Empty ones are left out.
        _extra = {}
        for _k, _v in _q.items():
            if not isinstance(_k, str) or _k in _CODED_QUOTES_CORE:
                continue
            if _k in _CODED_QUOTES_OPT_STR:
                _v = " ".join(str(_v if _v is not None else "").split())
                if _k == "participant_id" and _v == "Unmapped":
                    _v = ""
                if _v:
                    _extra[_k] = _v
            elif _k == "unclear":
                if _v is True:
                    _extra[_k] = True
            elif _v not in (None, "", [], {}) and _coded_quotes_plain(_v):
                _extra[_k] = _v
        if not _id or _id in _seen or not (_codes or _rating or _note or _extra):
            continue
        _seen.add(_id)
        _row = {"id": _id, "quote": str(_q.get("quote") or ""),
                "speaker": str(_q.get("speaker") or ""), "source": str(_q.get("source") or ""),
                "analysis_file": str(_q.get("analysis_file") or ""),
                "finding": str(_q.get("finding") or ""), "section": str(_q.get("section") or ""),
                "codes": _codes, "rating": _rating, "note": _note}
        _row.update(_extra)
        _out.append(_row)
    return {"version": 1, "quotes": _out}


def load_coded_quotes():
    """(data, corrupt) for this project — local file first, then the Drive
    copy when Drive is on (same rule as load_codebook). Missing -> empty."""
    _corrupt = False
    try:
        _data = _coded_quotes_clean(json.loads(_coded_quotes_path().read_text(encoding="utf-8")))
        if _data is not None:
            return _data, False
        _corrupt = True
    except FileNotFoundError:
        pass
    except Exception:
        _corrupt = True
    # office7: ask Drive at most once per session and project when there is no file (the Dashboard reads this every run)
    _miss_key = "_rfo_cq_miss::" + str(current_project())
    if drive_available() and not st.session_state.get(_miss_key):
        try:
            _found = _drive_find_file("notes", CODED_QUOTES_FILE)
            if not _found:
                st.session_state[_miss_key] = True
            if _found:
                _tmp = _coded_quotes_path().with_name(f".{CODED_QUOTES_FILE}.dl")
                drive_download(_found["id"], _tmp)
                _data = _coded_quotes_clean(json.loads(_tmp.read_text(encoding="utf-8")))
                _tmp.unlink()
                if _data is not None:
                    _atomic_write_text(_coded_quotes_path(), json.dumps(_data, ensure_ascii=False, indent=1))
                    return _data, False
                _corrupt = True
        except Exception:
            pass
    return {"version": 1, "quotes": []}, _corrupt


def save_coded_quotes(data):
    """Save locally AND to Drive (project notes folder) via store_write_text.
    Never overwrites a damaged file; never touches transcripts or analysis."""
    _stop_if_damaged(CODED_QUOTES_FILE)
    _clean = _coded_quotes_clean(data)
    if _clean is None:
        raise ValueError("Invalid coded-quotes data")
    _clean["updated_at"] = _batch_now().isoformat(timespec="seconds")
    return store_write_text("notes", CODED_QUOTES_FILE, json.dumps(_clean, ensure_ascii=False, indent=1))


def coded_quote_counts():
    """[(code name, number of coded quotes), ...] for the Dashboard bars,
    largest first. Counted from the saved file only. A code that is no
    longer in the codebook is shown by its id."""
    _data, _corrupt = load_coded_quotes()
    _cb, _cb_bad = load_codebook()
    _names = {c["id"]: T(c["name_en"], c.get("name_mm") or c["name_en"]) for c in _cb.get("codes", [])}
    _n = {}
    for _q in _data["quotes"]:
        for _c in _q["codes"]:
            _n[_c] = _n.get(_c, 0) + 1
    return sorted(((_names.get(_c, _c), _k) for _c, _k in _n.items()), key=lambda r: (-r[1], r[0]))


def _render_coded_quotes_editor(rows):
    """The Quotes grid on 3.3 Coding. rows = rfo.findings_to_rows() of
    the SAVED analysis files. Quote columns are locked; Code 1–3, Rating
    and Note are editable. Nothing is saved until "Save codes"."""
    _cb, _cb_bad = load_codebook()
    _data, _corrupt = load_coded_quotes()
    if _corrupt:
        st.warning(T("The saved coding file could not be read. It will not be overwritten — see the message when you save.",
                     "သိမ်းထားတဲ့ coding ဖိုင်ကို ဖတ်မရဘူး။ အပေါ်ကနေ ထပ်မရေးပါ — သိမ်းတဲ့အခါ ပြတဲ့စာကို ကြည့်ပါ။"))
    _code_name = {c["id"]: c["name_en"] for c in _cb.get("codes", [])}
    _code_id = {v: k for k, v in _code_name.items()}
    _rate_name = {r["id"]: r["name_en"] for r in _cb.get("rating_tags", [])}
    _rate_id = {v: k for k, v in _rate_name.items()}
    _saved = {q["id"]: q for q in _data["quotes"]}
    _rows = [r for r in rows if r.get("evidence")]
    _live = {r["id"] for r in _rows}
    _orphans = [q for q in _data["quotes"] if q["id"] not in _live]
    _recs = []
    for _r in _rows:
        _s = _saved.get(_r["id"], {})
        _cs = [_code_name.get(c, c) for c in _s.get("codes", [])] + [None] * _CODED_QUOTES_MAX_CODES
        _recs.append({"Quote": _r["quote"], "Speaker": _r["speaker"], "Transcript": _r["source"],
                      "Finding": _r["finding"], "Code 1": _cs[0], "Code 2": _cs[1], "Code 3": _cs[2],
                      "Rating": _rate_name.get(_s.get("rating", ""), _s.get("rating") or None),
                      "Note": _s.get("note", "")})
    if not _recs:
        st.info(T("No quotes in the saved analysis files yet — run and save an analysis first.",
                  "သိမ်းထားတဲ့ analysis ဖိုင်တွေထဲမှာ quote မရှိသေးဘူး — analysis အရင် လုပ်ပြီး သိမ်းပါ။"))
        return
    _locked = ["Quote", "Speaker", "Transcript", "Finding"]
    _opts = sorted(set(_code_name.values()) | {c for r in _recs for c in (r["Code 1"], r["Code 2"], r["Code 3"]) if c})
    _ropts = sorted(set(_rate_name.values()) | {r["Rating"] for r in _recs if r["Rating"]})
    _edited = st.data_editor(
        pd.DataFrame(_recs), key="rfo_coded_quotes_editor", use_container_width=True, hide_index=True,
        num_rows="fixed", disabled=_locked, height=min(520, 74 + 35 * len(_recs)),
        column_config={
            "Quote": st.column_config.TextColumn(T("Quote", "Quote"), width="large"),
            "Code 1": st.column_config.SelectboxColumn(T("Code 1", "Code ၁"), options=_opts),
            "Code 2": st.column_config.SelectboxColumn(T("Code 2", "Code ၂"), options=_opts),
            "Code 3": st.column_config.SelectboxColumn(T("Code 3", "Code ၃"), options=_opts),
            "Rating": st.column_config.SelectboxColumn(T("Rating", "Rating"), options=_ropts),
            "Note": st.column_config.TextColumn(T("Note", "မှတ်စု")),
        })
    _n_coded = sum(1 for q in _data["quotes"] if q["id"] in _live and q["codes"])
    st.caption(T(f"{_n_coded} of {len(_recs)} quotes coded (saved). Codes come from this project's codebook (3.3).",
                 f"Quote {len(_recs)} ခုအနက် {_n_coded} ခု code တပ်ပြီး (သိမ်းပြီးသား)။ Code တွေက ဒီ project ရဲ့ codebook (3.3) ကပါ။"))
    if _orphans:
        st.caption(T(f"{len(_orphans)} coded quote(s) are no longer in the saved analysis files — kept in the file, not shown in the grid.",
                     f"Code တပ်ထားတဲ့ quote {len(_orphans)} ခုက သိမ်းထားတဲ့ analysis ဖိုင်တွေထဲ မရှိတော့ဘူး — ဖိုင်ထဲမှာ ဆက်ထားတယ်၊ ဇယားမှာ မပြဘူး။"))
    if st.button(T("Save codes", "Code တွေ သိမ်းမယ်"), key="rfo_coded_quotes_save", type="primary") or rfo.act_take("rfo_coded_quotes_save"):
        _new = list(_orphans)
        for _r, (_ix, _e) in zip(_rows, _edited.iterrows()):
            _codes = []
            for _col in ("Code 1", "Code 2", "Code 3"):
                _v = _e.get(_col)
                if isinstance(_v, str) and _v.strip():
                    _codes.append(_code_id.get(_v.strip(), _v.strip()))
            _rt = _e.get("Rating")
            _rt = _rate_id.get(_rt.strip(), _rt.strip()) if isinstance(_rt, str) and _rt.strip() else ""
            _nt = _e.get("Note")
            _nt = _nt.strip() if isinstance(_nt, str) else ""
            _old = _saved.get(_r["id"]) or {}  # office11: a saved row keeps its own finding/section + optional fields
            _keep = {_k: _v for _k, _v in _old.items() if _k not in _CODED_QUOTES_CORE}
            if _codes or _rt or _nt or _keep:
                _row = {"id": _r["id"], "quote": _r["quote"], "speaker": _r["speaker"],
                        "source": _r["source"], "analysis_file": _old.get("analysis_file") or _r.get("analysis_file", ""),
                        "finding": _old.get("finding") or _r["finding"],
                        "section": _old.get("section") or _r.get("section", ""),
                        "codes": _codes, "rating": _rt, "note": _nt}
                _row.update(_keep)
                _new.append(_row)
        save_coded_quotes({"version": 1, "quotes": _new})
        _flash(T(f"Codes saved — {sum(1 for q in _new if q['codes'])} quotes coded.",
                 f"Code တွေ သိမ်းပြီးပြီ — quote {sum(1 for q in _new if q['codes'])} ခု code တပ်ပြီး။"))
        st.rerun()


# --- office11: storage + inputs for rf_persona (Part B) and the helper's C/D -----------
def _rfp_store():
    """notes/ files for rf_persona: local first, the Drive copy once per session when the
    local file is missing; writes go through store_write_text (atomic + backup + Drive)."""
    def _read(name):
        _p = _safe_storage_path("notes", name)
        if _p.exists():
            return _p.read_text(encoding="utf-8")
        _miss = f"_rfp_miss::{current_project()}::{name}"
        if drive_available() and not st.session_state.get(_miss):
            try:
                _found = _drive_find_file("notes", name)
                if not _found:
                    st.session_state[_miss] = True
                else:
                    _tmp = _p.with_name(f".{name}.dl")
                    drive_download(_found["id"], _tmp)
                    _text = _tmp.read_text(encoding="utf-8")
                    _tmp.unlink()
                    json.loads(_text)
                    _atomic_write_text(_p, _text)
                    return _text
            except Exception:
                st.session_state[_miss] = True
        return None

    def _write(name, text):
        _stop_if_damaged(name)
        store_write_text("notes", name, text)

    return rfp.Store(_read, _write, guard=_stop_if_damaged,
                     now=lambda: _batch_now().strftime("%Y-%m-%d %H:%M"))


def _rfp_pieces():
    return [f.name for f in get_transcript_files()]


def _rfp_read_piece(name):
    for _f in get_transcript_files():
        if _f.name == name:
            return _f.read_text(encoding="utf-8", errors="replace")
    return ""


def _rfp_save_quotes(rows):
    save_coded_quotes({"version": 1, "quotes": list(rows)})


def _rfp_missing(name):
    st.warning(T(f"This part is not available right now ({name}: {_rf_side_err.get(name, 'not loaded')}). The rest of the app is not affected.",
                 f"ဒီအပိုင်းကို အခု သုံးလို့မရသေးဘူး ({name}: {_rf_side_err.get(name, 'not loaded')})။ App ရဲ့ ကျန်တဲ့အပိုင်းတွေ မထိခိုက်ဘူး။"))


# --- office33: persona report wiring (rf_persona_report, blockers 3-6) ---
def _clean_export(text):
    """Analysis text with literal markdown marks removed (blocker 4);
    unchanged text when rf_persona_report is unavailable."""
    if rfpr is None:
        return text
    try:
        return rfpr.clean_export_text(text)
    except Exception:
        return text


def _persona_report_data(brief=None):
    """Persona deck/docx inputs from project notes, audit-gated.

    Shapes adapted HERE (wiring layer; helper files untouched):
    rf_persona.audit_inputs() -> {audit, personas[{name,members,count,
    shared_codes}], quotes[normalized coded quotes], config, bundle
    {respondents (names stripped), speaker_map}}. Quotes gain fgd /
    position from respondents + speaker_map (normalize_coded_quotes
    drops them). EVP cards resolved with rf_persona_report's resolver
    (blocker 5) instead of rf_audit.resolve_evp_cards. Raises
    ValueError with a clear reason when data is missing / audit has
    not passed — caller falls back to the old exporter."""
    if rfp is None or rfc is None:
        raise ValueError("persona mapping/audit modules unavailable")
    _cb, _cb_bad = load_codebook()
    _data, _bad = load_coded_quotes()
    if _bad:
        raise ValueError("saved coding file could not be read")
    if not (_data.get("quotes") or []):
        raise ValueError("no coded quotes yet — code quotes on 3.3 first")
    _turns_of = lambda _p: rfp.piece_turns(_rfp_read_piece(_p), _p)
    _res = rfp.audit_inputs(_rfp_store(), list(_data.get("quotes") or []),
                            _cb, rfc, _rfp_pieces(), _turns_of)
    _audit = _res.get("audit") or {}
    if _res.get("damaged"):
        raise ValueError("damaged file(s): " + ", ".join(_res["damaged"]))
    if not _audit.get("passed"):
        _fails = "; ".join(str(_c.get("name", "")) for _c in _audit.get("failures", [])[:4])
        raise ValueError("Python audit has not passed yet" + (f" ({_fails})" if _fails else ""))
    if not _res.get("personas"):
        raise ValueError("no personas grouped yet — finish mapping/coding on 3.3")
    _bundle = _res.get("bundle") or {}
    _respondents = _bundle.get("respondents") or []
    _by_id = {str(_r.get("participant_id") or ""): _r for _r in _respondents}
    _fgd_by_chunk = {}
    for _m in _bundle.get("speaker_map") or []:
        if _m.get("chunk_file") and _m.get("fgd"):
            _fgd_by_chunk.setdefault(str(_m["chunk_file"]), str(_m["fgd"]))
    _quotes = []
    for _q in _res.get("quotes") or []:
        _row = dict(_q)
        _person = _by_id.get(str(_row.get("participant_id") or ""), {})
        if not _row.get("fgd"):
            _row["fgd"] = _person.get("fgd") or _fgd_by_chunk.get(str(_row.get("chunk_file") or ""), "")
        if not _row.get("position"):
            _row["position"] = _person.get("position", "")
        if not _row.get("department"):
            _row["department"] = _person.get("department", "")
        _quotes.append(_row)
    _config = dict(_res.get("config") or {})
    if rfpr is not None:
        _card_a, _card_b, _evp_reason = rfpr.resolve_evp_cards(_config, _cb)
    else:
        _card_a, _card_b = rfc.resolve_evp_cards(_config, _cb)
        _evp_reason = "rf_audit resolver (rf_persona_report unavailable)"
    _config["evp_card_a"], _config["evp_card_b"] = _card_a, _card_b
    # office34: real-work shape inputs, only when available in the
    # project (brief / design / notes files). Missing pieces stay
    # missing — the builder skips and reports those sections.
    _brief = brief or {}
    try:
        _design = load_design() or {}
    except Exception:
        _design = {}
    _dg_text = str(_design.get("dg_text") or _brief.get("discussion_guide") or "")
    if not _dg_text:
        try:
            _dg_text = (NOTES_DIR / "discussion_guide.txt").read_text(encoding="utf-8")
        except Exception:
            _dg_text = ""
    _review = []
    try:
        _raw_review = json.loads((NOTES_DIR / "review_list.json").read_text(encoding="utf-8"))
        _review = _raw_review if isinstance(_raw_review, list) else list(_raw_review.get("items") or [])
    except Exception:
        _review = []
    _sources = {}
    for _label, _fname in (("brief", "brief.json"), ("proposal", "proposal.docx"),
                           ("guide", "discussion_guide.txt"),
                           ("transcripts", "transcript_sources.json"),
                           ("participant list", "speaker_map.json")):
        if (NOTES_DIR / _fname).exists():
            _sources[_label] = "notes/" + _fname
    _groups = []
    for _plan in _design.get("fieldwork_plan") or []:
        if isinstance(_plan, dict):
            _groups.append({"group": str(_plan.get("group") or _plan.get("session") or ""),
                            "role": "", "work_stream": str(_plan.get("method") or ""),
                            "date": str(_plan.get("date") or ""),
                            "planned_n": _plan.get("seats") or "",
                            "departments": ""})
    _project_config = dict(_config)
    _project_config.update({
        "background": str(_brief.get("background") or _brief.get("client_need") or ""),
        "method": str(_brief.get("methodology") or ""),
        "objectives": _brief.get("objectives", ""),
        "dg_text": _dg_text, "sources": _sources, "groups": _groups,
        "promises": _brief.get("deliverables", ""),
        "language": str(st.session_state.get("lang") or "EN").lower()})
    if rfth is not None:  # office46: kept themes/quotes only
        _quotes = rfth.filter_quotes_to_kept(_quotes, _theme_selection())
    return {"personas": _res["personas"], "quotes": _quotes, "codebook": _cb,
            "respondents": _respondents, "audit_result": _audit,
            "objectives": (brief or {}).get("objectives", ""),
            "config": _config, "evp_reason": _evp_reason,
            "project_config": _project_config,
            "speaker_map": _bundle.get("speaker_map") or _load_speaker_map_rows(),
            "participants": _respondents, "review_list": _review,
            "brief": _brief}


def _codebook_default():
    """The default codebook (a fresh deep copy every time): the 5
    dimensions, the default codes, and the rating tags."""
    return {"version": 1,
            "dimensions": [dict(d) for d in _CODEBOOK_DIMENSIONS],
            "codes": [dict(c) for c in _CODEBOOK_DEFAULT_CODES],
            "rating_tags": [dict(r) for r in _CODEBOOK_DEFAULT_RATINGS]}


def _codebook_path():
    return _safe_storage_path("notes", _CODEBOOK_FILE)


def _codebook_clean(data):
    """Validate a loaded codebook dict. Returns (cleaned, skipped):
    cleaned is None when the data is not a codebook at all; skipped
    counts codes dropped for a missing id, an unknown dimension, a
    missing English name, or a duplicate id. Optional text defaults to
    empty; extra fields are not kept."""
    if not isinstance(data, dict):
        return None, 0
    codes = data.get("codes")
    if not isinstance(codes, list):
        return None, 0
    kept, skipped = [], 0
    seen = set()
    for c in codes:
        if not isinstance(c, dict):
            skipped += 1
            continue
        _cid = str(c.get("id") or "").strip()
        _dim = str(c.get("dimension") or "").strip()
        _name = str(c.get("name_en") or "").strip()
        if not _cid or _dim not in _CODEBOOK_DIM_IDS or not _name or _cid in seen:
            skipped += 1
            continue
        seen.add(_cid)
        kept.append({"id": _cid, "dimension": _dim, "name_en": _name,
                     "name_mm": str(c.get("name_mm") or ""),
                     "definition": str(c.get("definition") or ""),
                     "definition_mm": str(c.get("definition_mm") or ""),
                     "include": str(c.get("include") or ""),
                     "exclude": str(c.get("exclude") or "")})
    ratings = data.get("rating_tags")
    kept_ratings = []
    if isinstance(ratings, list):
        for r in ratings:
            if isinstance(r, dict) and str(r.get("id") or "").strip() and str(r.get("name_en") or "").strip():
                kept_ratings.append({"id": str(r.get("id")).strip(), "name_en": str(r.get("name_en")).strip(),
                                     "name_mm": str(r.get("name_mm") or ""), "definition": str(r.get("definition") or ""),
                                     "definition_mm": str(r.get("definition_mm") or ""), "source": str(r.get("source") or "")})
    return {"version": 1, "dimensions": [dict(d) for d in _CODEBOOK_DIMENSIONS],
            "codes": kept, "rating_tags": kept_ratings}, skipped


def load_codebook():
    """(codebook, corrupt) for this project. Local file first; if it is
    missing and Drive is on, try the Drive copy (so the codebook survives
    a redeploy). Missing file -> the default codebook. corrupt=True only
    when a saved file exists but cannot be read, so the UI can warn
    instead of silently showing the default."""
    corrupt = False
    try:
        data = json.loads(_codebook_path().read_text(encoding="utf-8"))
        cleaned, _skipped = _codebook_clean(data)
        if cleaned is not None:
            return cleaned, False
        corrupt = True
    except FileNotFoundError:
        pass
    except Exception:
        corrupt = True
    if drive_available():
        try:
            found = _drive_find_file("notes", _CODEBOOK_FILE)
            if found:
                tmp = _codebook_path().with_name(f".{_CODEBOOK_FILE}.dl")
                drive_download(found["id"], tmp)
                data = json.loads(tmp.read_text(encoding="utf-8"))
                tmp.unlink()
                cleaned, _skipped = _codebook_clean(data)
                if cleaned is not None:
                    _atomic_write_text(_codebook_path(), json.dumps(cleaned, ensure_ascii=False, indent=1))
                    return cleaned, False
                corrupt = True
        except Exception:
            pass
    return _codebook_default(), corrupt


def save_codebook(data):
    """Save the codebook locally AND to Drive (project notes folder) via
    store_write_text, so it survives a redeploy/reboot. A failed Drive
    upload goes into the app's retry queue; the local file is the working
    copy either way. Never touches transcripts or audio."""
    _stop_if_damaged(_CODEBOOK_FILE)
    cleaned, _skipped = _codebook_clean(data)
    if cleaned is None:
        raise ValueError("Invalid codebook data")
    cleaned["updated_at"] = _batch_now().isoformat(timespec="seconds")
    return store_write_text("notes", _CODEBOOK_FILE, json.dumps(cleaned, ensure_ascii=False, indent=1))


def _codebook_new_id(dimension, name_en, existing_ids):
    """Stable id for a new code: dimension short code + slug of the
    English name, made unique with a number suffix when needed."""
    slug = re.sub(r"[^a-z0-9]+", "_", str(name_en or "").lower()).strip("_") or "code"
    base = f"{_CODEBOOK_DIM_SHORT.get(dimension, 'code')}_{slug}"
    _cid, _n = base, 2
    while _cid in existing_ids:
        _cid = f"{base}_{_n}"
        _n += 1
    return _cid


# v4.09 (Phase 2 of the 3-stage redesign): the 10 sub-steps (script §6).
# One source of truth for the stage bar AND the Dashboard %: every "done"
# below comes from a saved file, never from a guess. Order: Coding (3.3)
# BEFORE Analysis (3.4) — v4.08 correction, kept.
_SUBSTEP_LABELS = [
    ("1.1", "Client Brief", "Client Brief"),
    ("1.2", "Proposal", "Proposal"),
    ("2.1", "Screener", "Screener"),
    ("2.2", "Recruitment Form", "Recruitment Form"),
    ("2.3", "Survey / Discussion Guide", "Survey / Discussion Guide"),
    ("3.1", "Transcript", "Transcript"),
    ("3.2", "Data cleansing", "Data cleansing"),
    ("3.3", "Coding", "Coding"),
    ("3.4", "Analysis", "Analysis"),
    ("3.5", "Report", "Report"),
]
# Stage -> slice of _SUBSTEP_LABELS (sub-step order above).
_SUBSTEP_STAGE = {1: (0, 2), 2: (2, 5), 3: (5, 10)}


def substep_status():
    """[(sub-step id, EN, MM, done), ...] — 10 items, from real files only.
    Done rules (script §6):
      1.1 Brief saved (at least one brief field filled — an all-empty save
          does not count); 1.2 Proposal saved (notes/proposal.docx exists;
          client approval is shown only, never blocking); 2.1 Screener
          saved (design questionnaire has >= 1 question); 2.2 >= 1
          participant, or a session plan exists; 2.3 Discussion Guide saved
          (dg_text) — for a Survey project the saved questionnaire counts
          instead; 3.1 >= 1 transcript (pasted/uploaded counts — v4.07
          saves it as a normal transcript file); 3.2 QC run once (>= 1 file
          checked); 3.3 Codebook saved (the saved file exists, reads
          cleanly, and has >= 1 code — skipping Coding only means the later
          steps are never blocked; it never counts as done); 3.4 >= 1 saved
          analysis; 3.5 >= 1 saved report (PPTX/DOCX).
    Nothing here writes data and nothing blocks navigation."""
    _brief = load_brief()
    _design = load_design()
    _fw = load_fieldwork()
    _q = _design.get("questionnaire") or {}
    if isinstance(_q, list):
        _q = {"questions": _q}
    _qs = _q.get("questions") or [] if isinstance(_q, dict) else []
    if not isinstance(_qs, list):
        _qs = []
    _fw_counts = fieldwork_counts(_design, _fw)
    _cb_data, _cb_corrupt = load_codebook()
    _cb_n = len(_cb_data.get("codes") or []) if isinstance(_cb_data, dict) else 0
    _qc_checked = _qc_summary()[0]
    _an_n = len(list(ANALYSIS_DIR.glob("*_analysis.txt")))
    _rep_n = len(list(REPORTS_DIR.glob("*.pptx"))) + len(list(REPORTS_DIR.glob("*.docx")))
    _done = {
        "1.1": any(_brief_value_filled(_brief.get(_f))
                   for _f in BRIEF_REQUIRED_FIELDS + BRIEF_OPTIONAL_FIELDS),
        "1.2": (NOTES_DIR / "proposal.docx").exists(),
        "2.1": len(_qs) > 0,
        "2.2": _fw_counts["participants"] >= 1 or _fw_counts["sessions"] >= 1,
        "2.3": bool(str(_design.get("dg_text") or "").strip())
               or (list(_design.get("methods") or []) == ["Survey"] and len(_qs) > 0),
        "3.1": len(get_transcript_files()) > 0,
        "3.2": _qc_checked > 0,
        "3.3": _codebook_path().exists() and not _cb_corrupt and _cb_n > 0,
        "3.4": _an_n > 0,
        "3.5": _rep_n > 0,
    }
    return [(_sid, _en, _mm, bool(_done[_sid])) for _sid, _en, _mm in _SUBSTEP_LABELS]


def stage_status():
    """(label, description, done, sub_items) per stage, from real files only.
    v4.09: the 10 sub-steps (script §6) — the stage bar and the Dashboard %
    both read this, so they can never disagree. A stage counts as done
    when ALL its sub-steps are done (same rule _stage_badge already used).
    Client approval is NOT a gate here: it is shown on the Proposal page
    only and never blocks a stage or the % — the v3.46 gate (Stage 2 forced
    to "todo" until approval) is removed, because it made a saved screener
    count as 0%."""
    _subs = substep_status()
    return [
        (_ui_stage_label(1, "Brief"),
         T("Define objectives & scope", "ရည်ရွယ်ချက်နဲ့ scope သတ်မှတ်ခြင်း"),
         all(_d for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[1][0]:_SUBSTEP_STAGE[1][1]]),
         [_stage_item(_e, _m, "done" if _d else "todo")
          for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[1][0]:_SUBSTEP_STAGE[1][1]]]),
        (_ui_stage_label(2, "Fieldwork"),
         T("Design instruments & collect data", "ဒီဇိုင်းဆွဲပြီး ကွင်းဆင်း ဒေတာ ကောက်ယူခြင်း"),
         all(_d for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[2][0]:_SUBSTEP_STAGE[2][1]]),
         [_stage_item(_e, _m, "done" if _d else "todo")
          for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[2][0]:_SUBSTEP_STAGE[2][1]]]),
        (_ui_stage_label(3, "Analysis + Report"),
         T("Generate insights & reports", "Insight နဲ့ report ထုတ်လုပ်ခြင်း"),
         all(_d for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[3][0]:_SUBSTEP_STAGE[3][1]]),
         [_stage_item(_e, _m, "done" if _d else "todo")
          for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[3][0]:_SUBSTEP_STAGE[3][1]]]),
    ]


def _stage_badge(stage):
    """Honest badge from a stage_status() tuple: Done ONLY when every
    sub-item is done (no 'todo' and no 'coming'); In progress when at least
    one sub-item is done; otherwise Not started. (v3.24 fix: stages 3/4/5
    used to show Done from file counts while sub-items were still coming.)"""
    _label, _desc, _done_flag, _subs = stage
    if _subs and all(_s == "done" for _en, _mm, _s in _subs):
        return (T("✅ Done", "✅ ပြီးပြီ"), "done")
    if any(_s == "done" for _en, _mm, _s in _subs):
        return (T("● In progress", "● လုပ်နေဆဲ"), "wip")
    return (T("○ Not started", "○ မစရသေးဘူး"), "todo")


def _mobile_stage_label(n):
    """'အဆင့် X / 3 · <stage name>' (MM) / 'Stage X / 3 · <name>' (EN) —
    v4.12 (Phase 5, script §4): the narrow-screen stage-lines text."""
    return T(f"Stage {n} / 3 · {_ui_stage_display(n, short=True)}",
             f"အဆင့် {n} / 3 · {_ui_stage_display(n, short=True)}")


def _render_stage_bar(current_stage=None):
    """Clickable 3-box stage bar + real progress (v4.09, Phase 2, script §3(ခ)).
    Each box navigates to its stage — no locks: the last page used in that
    stage, else its home page. States: done = dark green + ✓; current =
    gold border + bold text; not started = grey. Each box also shows its own
    done sub-steps (e.g. "1/2"). The line on the right is the ONLY % in the
    app: done sub-steps ÷ 10, computed here from the same substep_status()
    pass — the Dashboard and this bar can never disagree again (old bug:
    "10% · 0 of 5" while the Brief was complete — the % came from a
    different count than the stages shown).
    `current_stage`: the open stage on a stage page; on the Dashboard the
    first stage that is not fully done (None when all 3 are done).
    Colours use the theme variables (--rfd-ink2 dark green, --rfd-warn gold,
    --rfd-soft grey), so Light / Dark both work. Labels stay short
    (_STAGE_SHORT) so nothing clips at 390px — the box grows taller
    instead of cutting text."""
    _subs = substep_status()
    _done_n = sum(1 for _s in _subs if _s[3])
    _total = len(_subs)
    _pct = round(_done_n / _total * 100) if _total else 0
    if current_stage is None:
        current_stage = next(
            (_n for _n in (1, 2, 3)
             if not all(_d for _i, _e, _m, _d in _subs[_SUBSTEP_STAGE[_n][0]:_SUBSTEP_STAGE[_n][1]])),
            None)
    # Base button shape first (same specificity as the state rules below,
    # so the state rules — written after — win).
    _css = ['[class*="st-key-rf_stagebar_"] button { border-radius: 12px !important; min-height: 3.2rem; line-height: 1.35; white-space: normal; }']
    _labels = {}
    for _n in (1, 2, 3):
        _stage_subs = _subs[_SUBSTEP_STAGE[_n][0]:_SUBSTEP_STAGE[_n][1]]
        _stage_done = all(_d for _i, _e, _m, _d in _stage_subs)
        _state = "done" if _stage_done else ("current" if _n == current_stage else "todo")
        _d_n = sum(1 for _s in _stage_subs if _s[3])
        _t_n = len(_stage_subs)
        _nm = _ui_stage_display(_n, short=True)
        _labels[_n] = (("✓ " if _state == "done" else "") + f"{_n} · {_nm}  \n"
                       f"{_d_n}/{_t_n}" + (f" {T('done', 'ပြီးပြီ')}" if _state == "done" else ""))
        if _state == "done":
            _css.append(
                f'[class*="st-key-rf_stagebar_{_n}"] button {{ background: var(--rfd-ink2) !important; border: 2px solid var(--rfd-ink2) !important; color: var(--rfd-on-ink) !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button p {{ color: var(--rfd-on-ink) !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button:hover {{ background: var(--rfd-ink2) !important; border-color: var(--rfd-ink2) !important; }}')
        elif _state == "current":
            _css.append(
                f'[class*="st-key-rf_stagebar_{_n}"] button {{ background: var(--rfd-card) !important; border: 2px solid var(--rfd-warn) !important; color: var(--rfd-text) !important; font-weight: 700 !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button p {{ color: var(--rfd-text) !important; font-weight: 700 !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button:hover {{ border-color: var(--rfd-warn) !important; }}')
        else:
            _css.append(
                f'[class*="st-key-rf_stagebar_{_n}"] button {{ background: var(--rfd-soft) !important; border: 2px solid var(--rfd-line2) !important; color: var(--rfd-text2) !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button p {{ color: var(--rfd-text2) !important; }}'
                f'[class*="st-key-rf_stagebar_{_n}"] button:hover {{ border-color: var(--rfd-line2) !important; }}')
    st.markdown("<style>" + "".join(_css) + "</style>", unsafe_allow_html=True)
    _cols = st.columns(3)
    for _i, _col in enumerate(_cols):
        _n = _i + 1
        with _col:
            if st.button(_labels[_n], key=f"rf_stagebar_{_n}", use_container_width=True):
                _target = st.session_state.get(f"stage_last_{_n}", _STAGE_HOME[_n])
                if st.session_state.get("page") != _target:
                    st.session_state["page"] = _target
                    st.rerun()
    st.markdown(
        '<div class="rf-stagebar-pct" style="text-align: right;">' + html.escape(
            T(f"{_done_n} of {_total} sub-steps done · {_pct}%",
              f"အဆင့်ငယ် {_total} ခုအနက် {_done_n} ခု ပြီးပြီ · {_pct}%")) + "</div>",
        unsafe_allow_html=True,
    )
    # v4.12 (Phase 5): narrow-screen stage lines (script §4). The desktop
    # 3-box bar is hidden by CSS at <=640px; this block is hidden on
    # desktop instead (.rf-mobile-stagebar / .st-key-rf_mstage_).
    # Three short lines show each stage's state (done / current / not
    # started); the button reads "အဆင့် X / 3 · <stage name>" and tapping
    # it opens the 3-stage list (same destinations as the desktop bar —
    # last page used in that stage, else its home; no locks).
    _m_states = []
    for _n in (1, 2, 3):
        _ss = _subs[_SUBSTEP_STAGE[_n][0]:_SUBSTEP_STAGE[_n][1]]
        _m_states.append("done" if all(_d for _i, _e, _m, _d in _ss)
                         else ("current" if _n == current_stage else "todo"))
    _m_cur = current_stage or 3
    _m_segs = "".join(f'<span class="rf-mseg {_st}"></span>' for _st in _m_states)
    st.markdown(f'<div class="rf-mobile-stagebar"><div class="rf-mseg-row">{_m_segs}</div></div>',
                unsafe_allow_html=True)
    if st.button(_mobile_stage_label(_m_cur), key="rf_mstage_toggle", use_container_width=True):
        st.session_state["rf_mstage_open"] = not st.session_state.get("rf_mstage_open", False)
        st.rerun()
    if st.session_state.get("rf_mstage_open"):
        for _n in (1, 2, 3):
            if st.button(_labels[_n], key=f"rf_mstage_{_n}", use_container_width=True):
                _target = st.session_state.get(f"stage_last_{_n}", _STAGE_HOME[_n])
                st.session_state["rf_mstage_open"] = False
                if st.session_state.get("page") != _target:
                    st.session_state["page"] = _target
                st.rerun()


def _mobile_better_on_computer_note(kind):
    """Phone-only note (v4.12, Phase 5, script §4): the phone is mainly
    for view / check / confirm — uploading audio and editing a report
    still work, but are easier on a computer. Hidden on desktop by CSS
    (.rf-mobile-note { display: none }). `kind`: "audio" or "report"."""
    if kind == "audio":
        _txt = T("On a phone you can look and check — uploading audio is easier on a computer.",
                 "ဖုန်းမှာ ကြည့်၊ စစ်လို့ရတယ် — အသံတင်တာက ကွန်ပျူတာမှာ ပိုအဆင်ပြေတယ်။")
    else:
        _txt = T("On a phone you can look and check — editing a report is easier on a computer.",
                 "ဖုန်းမှာ ကြည့်၊ စစ်လို့ရတယ် — Report ပြင်တာက ကွန်ပျူတာမှာ ပိုအဆင်ပြေတယ်။")
    st.markdown(f'<div class="rf-mobile-note">{html.escape(_txt)}</div>', unsafe_allow_html=True)


# --- Stage 3 accordion (v4.10, Phase 3 of the 3-stage redesign) ---
# The FGD Path page (v4.03) is gone as a separate page — its guided
# pattern (5 steps in order, status from real files, one open at a time)
# is now Stage 3's display. Nothing is deleted, moved, hidden, or
# renamed: every Stage 3 page keeps its id and its code. No locks: any
# sub-step opens directly; an unmet requirement shows a yellow warning
# only (st.warning is yellow text, no background, with a ⚠️).
_FGD_AUDIO_EXTS = {".mp3", ".wav", ".m4a"}


def _fgd_audio_files():
    """Audio files in this project (local audio folder)."""
    return [f for f in AUDIO_DIR.glob("*")
            if f.is_file() and f.suffix.lower() in _FGD_AUDIO_EXTS]


# One line per sub-step: what you do here (shown under the open header).
_S3_WHAT_EN = {
    0: "Bring audio in, transcribe it, or add a transcript you already have — then merge.",
    1: "Check transcript quality, review and correct, and keep an audit trail.",
    2: "Check the codebook before coding — codes tag the quotes the analysis uses.",
    3: "Run the analysis on the saved transcripts — every finding needs a quote + source.",
    4: "Build the report from the saved analysis and export PPTX / DOCX.",
}
_S3_WHAT_MM = {
    0: "အသံထည့်၊ transcribe လုပ်၊ ဒါမှမဟုတ် ရှိပြီးသား transcript ထည့် — ပြီးရင် merge လုပ်မယ်။",
    1: "Transcript အရည်အသွေးစစ်၊ ပြန်စစ်ပြီး ပြင်၊ ပြင်ဆင်မှုမှတ်တမ်း ထားမယ်။",
    2: "Coding မလုပ်ခင် codebook စစ်မယ် — code တွေက analysis သုံးမယ့် စကားတွေကို tag တပ်မယ်။",
    3: "သိမ်းထားတဲ့ transcript တွေပေါ် analysis လုပ်မယ် — finding တိုင်းမှာ quote + source ပါရမယ်။",
    4: "သိမ်းထားတဲ့ analysis ကနေ report တည်ဆောက်ပြီး PPTX / DOCX ထုတ်မယ်။",
}


def _s3_substep_state():
    """[(done, started, summary EN, summary MM), ...] for 3.1–3.5.
    Done rules are substep_status() (§6, unchanged — skipping Coding never
    counts as done). Summaries are one line from real files only."""
    _subs = substep_status()
    _done = {s[0]: s[3] for s in _subs}
    _trs = get_transcript_files()
    _audio = _fgd_audio_files()
    _queue_n = len((load_batch_queue() or {}).get("items") or [])
    _full, _pending = get_full_transcripts()
    _qc_checked = _qc_summary()[0]
    _cb_data, _cb_corrupt = load_codebook()
    _cb_n = len(_cb_data.get("codes") or []) if isinstance(_cb_data, dict) else 0
    _an_n = len(list(ANALYSIS_DIR.glob("*_analysis.txt")))
    _rep_n = len(list(REPORTS_DIR.glob("*.pptx"))) + len(list(REPORTS_DIR.glob("*.docx")))
    # office11: wording only (Done / started rules unchanged) — how many quotes carry a code in the saved coding file
    try:
        _cq_n = sum(1 for _q in ((load_coded_quotes()[0] or {}).get("quotes") or [])
                    if isinstance(_q, dict) and _q.get("codes"))
    except Exception:
        _cq_n = 0
    _cq_en = f" · {_cq_n} quote(s) coded" if _cq_n else ""
    _cq_mm = f" · Quote {_cq_n} ခု code တပ်ပြီး" if _cq_n else ""
    return [
        (_done["3.1"], len(_audio) > 0 or _queue_n > 0 or len(_trs) > 0,
         f"{len(_trs)} transcript(s)" if _trs else
         (f"{len(_audio)} audio file(s) · no transcript yet" if _audio else "No transcript yet"),
         f"Transcript {len(_trs)} ခု" if _trs else
         (f"အသံ {len(_audio)} ဖိုင် · transcript မရှိသေးဘူး" if _audio else "Transcript မရှိသေးဘူး")),
        (_done["3.2"], len(_full) > 0 or _qc_checked > 0,
         f"Checked {_qc_checked}" if _qc_checked else
         (f"{len(_full)} full transcript(s) · 0 checked" if _full else "No full transcript yet"),
         f"စစ်ပြီး {_qc_checked} ခု" if _qc_checked else
         (f"Full transcript {len(_full)} ခု · စစ်ပြီး 0" if _full else "Full transcript မရှိသေးဘူး")),
        (_done["3.3"], _codebook_path().exists() or _cq_n > 0,  # office12: started when quotes are coded
         # load_codebook() returns the DEFAULT (26 codes) when no file is
         # saved — count codes only when a saved file exists.
         (f"{_cb_n} codes · 5 dimensions" + _cq_en) if _codebook_path().exists() and _cb_n else
         (f"No codebook saved yet{_cq_en}" if _cq_n else "No codebook yet"),
         (f"Code {_cb_n} ခု · 5 dimensions" + _cq_mm) if _codebook_path().exists() and _cb_n else
         (f"Codebook မသိမ်းရသေးဘူး{_cq_mm}" if _cq_n else "Codebook မရှိသေးဘူး")),
        (_done["3.4"], len(_trs) > 0 or _an_n > 0,
         f"{_an_n} analysis/analyses saved" if _an_n else "No analysis yet",
         f"Analysis {_an_n} ခု သိမ်းပြီးပြီ" if _an_n else "Analysis မရှိသေးဘူး"),
        (_done["3.5"], _an_n > 0 or _rep_n > 0,
         f"{_rep_n} report(s) ready" if _rep_n else "No report yet",
         f"Report {_rep_n} ခု အဆင်သင့်ဖြစ်ပြီ" if _rep_n else "Report မရှိသေးဘူး"),
    ]


def _s3_warning(open_i):
    """(warning EN, warning MM, target sub-step) when the open sub-step's
    requirement is unmet — warning only, never a lock. None when met.
    Coding (3.3) is never a requirement for 3.4/3.5: skipping it only
    means 3.3 itself never counts as done (§6)."""
    _trs = get_transcript_files()
    _full, _pending = get_full_transcripts()
    _an_n = len(list(ANALYSIS_DIR.glob("*_analysis.txt")))
    if open_i == 1 and not _full:
        return ("Data cleansing needs a full transcript first — go to 3.1.",
                "Data cleansing လုပ်ဖို့ full transcript အရင်လိုတယ် — 3.1 ကိုသွားပါ။", 0)
    if open_i == 2 and not _trs:
        return ("Coding needs a transcript first — go to 3.1.",
                "Coding လုပ်ဖို့ transcript အရင်လိုတယ် — 3.1 ကိုသွားပါ။", 0)
    if open_i == 3 and not _trs:
        return ("Analysis needs a transcript first — go to 3.1.",
                "Analysis လုပ်ဖို့ transcript အရင်လိုတယ် — 3.1 ကိုသွားပါ။", 0)
    if open_i == 4 and not _an_n:
        return ("A report needs a saved analysis first — go to 3.4.",
                "Report ထုတ်ဖို့ analysis အရင်လိုတယ် — 3.4 ကိုသွားပါ။", 3)
    return None


def _s3_go_substep(i):
    """Open sub-step i (0–4): its last-used page, else its first page.
    Data Cleansing opens on the tab that belongs to the sub-step
    (3.2 → Quality checks, 3.3 → Codebook) — st.tabs cannot be set
    programmatically, so the page reads dc_tab_request (see Data Cleansing)."""
    _ids = [p for p, _a, _b in _STAGE_SECTIONS[3][i][2]]
    if i == 3:
        # v4.11 (Phase 4): never land on a page the accordion hides for
        # this project type (a stale sec_last from before the type changed).
        _ids = _s34_visible_pages(_ids)
    _last = st.session_state.get(f"sec_last_3_{i}")
    _target = _last if _last in _ids else _ids[0]
    st.session_state["s3_open"] = i
    if _target == "Data Cleansing":
        st.session_state["dc_tab_request"] = 0 if i == 1 else 4
    st.session_state["page"] = _target


def _s3_open_index():
    """Which Stage 3 sub-step is open. Unambiguous pages set it from the
    page itself; Data Cleansing backs both 3.2 and 3.3, so it keeps the
    last explicit choice (default 3.2). Also records sec_last_3_<i> for
    the open sub-step, so a stage button reopens the right page."""
    _secs = _STAGE_SECTIONS[3]
    _page = st.session_state.get("page")
    _hits = [i for i, _sec in enumerate(_secs)
             if any(p == _page for p, _a, _b in _sec[2])]
    if len(_hits) == 1:
        st.session_state["s3_open"] = _hits[0]
    _open = st.session_state.get("s3_open", _hits[0] if _hits else 0)
    if not isinstance(_open, int) or _open < 0 or _open > 4:
        _open = 0
    if _page in [p for p, _a, _b in _secs[_open][2]]:
        st.session_state[f"sec_last_3_{_open}"] = _page
    return _open


def _render_s3_accordion():
    """Stage 3's 5 sub-steps as an accordion: one open at a time, the rest
    one line each (number · name · status · one-line summary). The open
    sub-step shows its title, one line 'what to do here', its work area
    (the page below), a yellow warning when a requirement is unmet, and —
    where the sub-step has several pages — buttons to pick among them.
    No locks: every row opens directly."""
    _state = _s3_substep_state()
    _open = _s3_open_index()
    _secs = _STAGE_SECTIONS[3]
    st.markdown(
        "<style>"
        '[class*="st-key-s3_row_"] button { white-space: normal !important; text-align: left; min-height: 2.75rem; }'
        '[class*="st-key-s3_way_"] button { white-space: normal !important; }'
        "</style>", unsafe_allow_html=True)
    for _i, (_sec_en, _sec_mm, _pages) in enumerate(_secs):
        _num, _name = _sec_en.split(" ", 1)
        _mm_name = _sec_mm.split(" ", 1)[1]
        _done, _started, _sum_en, _sum_mm = _state[_i]
        _status = (T("✅ Done", "✅ ပြီးပြီ") if _done
                   else (T("● In progress", "● လုပ်နေဆဲ") if _started
                         else T("○ Not started", "○ မစရသေးဘူး")))
        if _i == _open:
            pass  # office5: the canvas header shows the title and status
            _warn = _s3_warning(_i)
            if _warn:
                _w_en, _w_mm, _w_target = _warn
                st.warning(T(_w_en, _w_mm))
                if st.button(T(f"Go to {_STAGE_SECTIONS[3][_w_target][0]}",
                               f"{_STAGE_SECTIONS[3][_w_target][0]} ကိုသွားမယ်"),
                             key=f"s3_warn_go_{_i}"):
                    _s3_go_substep(_w_target)
                    st.rerun()
            _ids = [p for p, _a, _b in _pages]
            if _i == 3:
                # v4.11 (Phase 4): per-type display (script §9) — a qual
                # project shows no Quantitative, a Survey project no
                # Qualitative, mixed shows both. Hidden from the accordion
                # only; the page itself stays in the sidebar.
                _ids = _s34_visible_pages(_ids)
            if len(_ids) > 1:
                _cols = st.columns(len(_ids))
                for _c, _pid in zip(_cols, _ids):
                    with _c:
                        if st.button(_PAGE_SHORT.get(_pid, page_label(_pid)),
                                     key=f"s3_way_{_i}_{re.sub(r'[^\w]+', '_', _pid)}",
                                     use_container_width=True,
                                     type="primary" if st.session_state.get("page") == _pid else "secondary"):
                            st.session_state["page"] = _pid
                            st.rerun()
        else:
            _label = f"{_num} · {T(_name, _mm_name)} · {_status} · {T(_sum_en, _sum_mm)}"
            if st.button(_label, key=f"s3_row_{_i}", use_container_width=True):
                _s3_go_substep(_i)
                st.rerun()


def _rf_s3_export_hint(msg):
    """office11: the 3.5 pane button on the Reports page only explains how to
    export. The text goes to the usual one-shot note at the top of the page
    (_flash) AND is kept for a toast on the next run — a toast drawn right
    before st.rerun() could be lost. Builds nothing, saves nothing."""
    st.session_state["_rf_s3_export_hint"] = msg
    _flash(msg, kind="info")


def _render_s3_nav_buttons():
    """Sticky bottom buttons for Stage 3 (script §3(ဃ)). The main button
    moves to the next sub-step — from a stage's last sub-step it goes to
    the next stage's first; on 3.5 it reads 'Go to Reports →' and goes to
    the Reports page, where the export controls live; when the Reports page
    is already open it reads 'How to export' and only shows the export hint
    (note at the top + toast) — it never builds a report. It saves nothing by
    itself: each sub-step saves through its own controls (upload,
    QC save, codebook save, analysis, report export), so navigating never
    loses saved work and never writes an unconfirmed draft. 'Save only'
    stays put and reports what is actually saved for this sub-step, from
    real files. No locks anywhere: the buttons never block."""
    _open = st.session_state.get("s3_open", 0)
    if not isinstance(_open, int) or _open < 0 or _open > 4:
        _open = 0
    _state = _s3_substep_state()
    _done, _started, _sum_en, _sum_mm = _state[_open]
    _sec_en = _STAGE_SECTIONS[3][_open][0]
    # v4.13: "next" is the next VISIBLE sub-step in display order.
    _next = _ui_next_visible(3, _open)
    _is_last = _next is None
    # office11: honest labels on the last sub-step — this button never builds a report
    _on_reports = _is_last and st.session_state.get("page") == "Reports"
    _rf_hint_now = st.session_state.pop("_rf_s3_export_hint", None)
    if _rf_hint_now and _on_reports:
        st.toast(_rf_hint_now)
    _main_en = ("How to export" if _on_reports else "Go to Reports →") if _is_last else "Save and go to next step →"
    _main_mm = ("Export လုပ်နည်း" if _on_reports else "Reports သို့ →") if _is_last else "သိမ်းပြီး နောက်တစ်ဆင့် →"
    st.markdown(
        "<style>"
        '[class*="st-key-rf_s3_nav"] { position: sticky; bottom: 0; z-index: 999; '
        'background: var(--rfd-card); padding: .6rem 0 .2rem; border-top: 1px solid var(--rfd-line); }'
        '[class*="st-key-rf_s3_next"] button { background: var(--rfd-ink2) !important; '
        'border: 2px solid var(--rfd-ink2) !important; color: var(--rfd-on-ink) !important; font-weight: 700 !important; }'
        '[class*="st-key-rf_s3_next"] button p { color: var(--rfd-on-ink) !important; font-weight: 700 !important; }'
        '[class*="st-key-rf_s3_next"] button:hover { background: var(--rfd-ink2) !important; }'
        "</style>", unsafe_allow_html=True)
    with st.container(key="rf_s3_nav"):
        _c1, _c2 = st.columns([3, 1])
        with _c1:
            if st.button(T(_main_en, _main_mm), key="rf_s3_next", use_container_width=True, type="primary",
                         on_click=(None if (_is_last and st.session_state.get("page") == "Reports") else rfo.nav_flag_hard)):
                if _is_last:
                    if st.session_state.get("page") != "Reports":
                        st.session_state["page"] = "Reports"
                    else:
                        _rf_s3_export_hint(T("Pick an analysis and report type above, then export — the files appear in the deliverables list.",
                                 "အပေါ်မှာ analysis နဲ့ report type ရွေးပြီး export လုပ်ပါ — ဖိုင်တွေ deliverable စာရင်းမှာ ပေါ်မယ်။"))
                    st.rerun()
                else:
                    _s3_go_substep(_next)
                    st.rerun()
        with _c2:
            if st.button(T("Save only", "သိမ်းရုံပဲ"), key="rf_s3_save_only", use_container_width=True):
                if _done:
                    _flash(T(f"Saved — {_sum_en}", f"သိမ်းပြီးသား — {_sum_mm}"))
                elif _started:
                    _flash(T(f"Saved so far — {_sum_en}", f"အခုထိ သိမ်းပြီးသား — {_sum_mm}"), kind="info")
                else:
                    _flash(T(f"Nothing saved in {_sec_en} yet — use the controls above to save your work.",
                             f"{_sec_en} မှာ သိမ်းထားတာ မရှိသေးဘူး — အပေါ်က ခလုတ်တွေနဲ့ အလုပ်ကို သိမ်းပါ။"), kind="info")
                st.rerun()


# --- Stage 2 accordion (v4.11, Phase 4 of the 3-stage redesign) ---
# Same pattern as Stage 3 (v4.10): one sub-step open at a time, the rest
# one line each, yellow warning (never a lock) when a requirement is
# unmet, way-buttons where a sub-step has several pages/tabs, and
# save-and-next / save-only buttons at the bottom. Page ids and saved
# data formats are unchanged; st.tabs cannot be set programmatically, so
# Research Design and Fieldworks use a radio instead (same as Data
# Cleansing in Phase 3), driven by rd_tab_request / fw_tab_request.
def _project_type():
    """'qual' | 'quant' | 'mixed' — what kind of project this is, from
    real saved data only. Two signals, both count (OR):
      * Brief methodology — the Brief's free-text method field
        (brief.json "methodology"): FGD / focus group / IDI / in-depth
        interview / qualitative / discussion guide -> qual; survey /
        questionnaire / quantitative -> quant (word-boundary match, so
        e.g. "validity" never counts as IDI).
      * design methods — design.json "methods", the structured list
        (IDI / FGD / Survey, set on Proposal & Quotation): FGD/IDI ->
        qual, Survey -> quant.
    Both kinds of signal -> 'mixed'. Neither signal (method missing or
    unclear on both sides) -> 'mixed' too: show BOTH Qual and Quant,
    never hide something the user might need, never invent a type."""
    _qual = _quant = False
    _meth = str((load_brief() or {}).get("methodology") or "").lower()
    if re.search(r"\bfgd\b|\bfocus groups?\b|\bidi\b|\bin[ -]?depth interviews?\b|\bqualitative\b|\bdiscussion guide\b", _meth):
        _qual = True
    if re.search(r"\bsurvey\b|\bquestionnaire\b|\bquantitative\b|\bquant\b", _meth):
        _quant = True
    for _dm in (load_design() or {}).get("methods") or []:
        if _dm in ("FGD", "IDI"):
            _qual = True
        elif _dm == "Survey":
            _quant = True
    if _qual and _quant:
        return "mixed"
    if _qual:
        return "qual"
    if _quant:
        return "quant"
    return "mixed"


def _s34_visible_pages(pages):
    """3.4 Analysis pages for this project type (script §9): a qual
    project shows no Quantitative, a Survey project no Qualitative,
    mixed shows both. Insights always applies."""
    _pt = _project_type()
    if _pt == "qual":
        return [p for p in pages if p != "Quantitative Analysis"]
    if _pt == "quant":
        return [p for p in pages if p != "Market Analysis"]
    return list(pages)


# One line per sub-step: what you do here (shown under the open header).
# 2.3's line depends on the project type (see _s2_what).
_S2_WHAT_EN = {
    0: "Pick who can take part — draft the screener with AI, edit it, and save.",
    1: "List participants, import a recruitment list, and plan sessions.",
}
_S2_WHAT_MM = {
    0: "ဘယ်သူ ပါဝင်နိုင်လဲဆိုတာ ရွေးမယ် — AI နဲ့ screener ရေး၊ ပြင်ပြီး သိမ်းမယ်။",
    1: "ပါဝင်သူစာရင်း၊ recruitment list တင်၊ session စီစဉ်မယ်။",
}


def _s2_what(i):
    """'What to do here' line for sub-step i (EN, MM). 2.3 follows the
    project type: DG for qual, questionnaire + collect for quant, both
    for mixed / unknown."""
    if i < 2:
        return _S2_WHAT_EN[i], _S2_WHAT_MM[i]
    _pt = _project_type()
    if _pt == "qual":
        return ("Write the Discussion Guide and keep session notes — then check progress.",
                "Discussion Guide ရေး၊ session မှတ်စုထား — ပြီးရင် တိုးတက်မှု စစ်မယ်။")
    if _pt == "quant":
        return ("Run the questionnaire and collect responses — then check progress.",
                "Questionnaire ကောက်၊ response တွေ စုမယ် — ပြီးရင် တိုးတက်မှု စစ်မယ်။")
    return ("Write the Discussion Guide, or run the questionnaire and collect responses — then check progress.",
            "Discussion Guide ရေး၊ ဒါမှမဟုတ် questionnaire ကောက် response စု — ပြီးရင် တိုးတက်မှု စစ်မယ်။")


def _s2_ways(i):
    """(page id, tab index, label EN, label MM) the accordion offers for
    sub-step i — the 'way' buttons in the open row. 2.1 has one way
    (Screener); 2.2 has two (Participants, Sessions & audio); 2.3 follows
    the project type: qual shows Discussion Guide + Sessions + Progress
    (the survey respondent form does not apply), quant shows Collect +
    Sessions + Progress (no Discussion Guide), mixed shows all four. A
    way NOT offered here is hidden from the guided flow only — the page
    itself still lists every tab in its radio, so nothing is removed."""
    if i == 0:
        return [("Research Design", 0, "Screener", "Screener")]
    if i == 1:
        return [("Fieldworks", 1, "Participants", "ပါဝင်သူများ"),
                ("Fieldworks", 2, "Sessions & audio", "Session နဲ့ အသံ")]
    _pt = _project_type()
    _ways = []
    if _pt in ("qual", "mixed"):
        _ways.append(("Research Design", 1, "Discussion Guide", "Discussion Guide"))
    if _pt in ("quant", "mixed"):
        _ways.append(("Fieldworks", 0, "Collect data", "ဒေတာကောက်ယူရန်"))
    _ways.append(("Fieldworks", 2, "Sessions & audio", "Session နဲ့ အသံ"))
    _ways.append(("Fieldworks", 3, "Progress", "တိုးတက်မှု"))
    return _ways


def _s2_substep_state():
    """[(done, started, summary EN, summary MM), ...] for 2.1–2.3.
    Done rules are substep_status() (§6, unchanged). Summaries are one
    line from real files only; 2.3's follows the project type."""
    _subs = substep_status()
    _done = {s[0]: s[3] for s in _subs}
    _design = load_design()
    _fw = load_fieldwork()
    _q = _design.get("questionnaire") or {}
    if isinstance(_q, list):
        _q = {"questions": _q}
    _qs = _q.get("questions") or [] if isinstance(_q, dict) else []
    _n_q = len(_qs) if isinstance(_qs, list) else 0
    _fw_counts = fieldwork_counts(_design, _fw)
    _p, _s = _fw_counts["participants"], _fw_counts["sessions"]
    _dg = bool(str(_design.get("dg_text") or "").strip())
    _pt = _project_type()
    if _pt == "quant":
        _s23_sum = ((f"Questionnaire saved · {_n_q} question(s)", f"Questionnaire သိမ်းပြီးပြီ · မေးခွန်း {_n_q} ခု") if _n_q
                    else ("No questionnaire yet", "Questionnaire မရှိသေးဘူး"))
    elif _dg:
        _s23_sum = ("Discussion Guide saved", "Discussion Guide သိမ်းပြီးပြီ")
    elif _n_q:
        _s23_sum = (f"Questionnaire saved · {_n_q} question(s)", f"Questionnaire သိမ်းပြီးပြီ · မေးခွန်း {_n_q} ခု")
    else:
        _s23_sum = ("No guide yet", "Guide မရှိသေးဘူး")
    return [
        (_done["2.1"], _n_q > 0,
         f"{_n_q} question(s)" if _n_q else "No screener yet",
         f"Screener မေးခွန်း {_n_q} ခု" if _n_q else "Screener မရှိသေးဘူး"),
        (_done["2.2"], _p >= 1 or _s >= 1,
         f"{_p} participant(s) · {_s} session(s)" if (_p or _s) else "No participants yet",
         f"ပါဝင်သူ {_p} ဦး · Session {_s} ခု" if (_p or _s) else "ပါဝင်သူ မရှိသေးဘူး"),
        (_done["2.3"], _dg or _n_q > 0, _s23_sum[0], _s23_sum[1]),
    ]


def _s2_warning(open_i):
    """(warning EN, warning MM, target page or None, target sub-step or
    None) when the open sub-step's requirement is unmet — warning only,
    never a lock. None when met. The expert rule is screener FIRST, then
    the guide — so 2.2 and 2.3 both point back at 2.1 when no screener
    is saved; 2.1 points back at the Brief (1.1)."""
    _subs = substep_status()
    _brief_done = _subs[0][3]
    _design = load_design()
    _q = _design.get("questionnaire") or {}
    if isinstance(_q, list):
        _q = {"questions": _q}
    _qs = _q.get("questions") or [] if isinstance(_q, dict) else []
    _has_screener = isinstance(_qs, list) and len(_qs) > 0
    if open_i == 0 and not _brief_done:
        return ("Screener needs the Brief first — go to 1.1.",
                "Screener လုပ်ဖို့ Brief အရင်လိုတယ် — 1.1 ကိုသွားပါ။",
                "Client Brief", None)
    if open_i == 1 and not _has_screener:
        return ("Recruitment needs a screener first — go to 2.1.",
                "လူစုဖို့ screener အရင်လိုတယ် — 2.1 ကိုသွားပါ။",
                None, 0)
    if open_i == 2 and not _has_screener:
        if _project_type() == "quant":
            return ("Collecting data needs the questionnaire first — go to 2.1.",
                    "ဒေတာကောက်ဖို့ questionnaire အရင်လိုတယ် — 2.1 ကိုသွားပါ။",
                    None, 0)
        return ("Discussion Guide needs a screener first — go to 2.1.",
                "Discussion Guide လုပ်ဖို့ screener အရင်လိုတယ် — 2.1 ကိုသွားပါ။",
                None, 0)
    return None


def _s2_go_way(page_id, tab):
    """Open one offered 'way': its page, on its tab (Research Design /
    Fieldworks read rd_tab_request / fw_tab_request). The open sub-step
    is left as-is — the caller sets s2_open first."""
    if page_id == "Research Design":
        st.session_state["rd_tab_request"] = tab
    else:
        st.session_state["fw_tab_request"] = tab
    st.session_state["page"] = page_id


def _s2_go_substep(i):
    """Open sub-step i (0–2): its last-used page among the ways it
    offers, else its first way. The tab follows the sub-step: 2.1 ->
    Screener, 2.2 -> the last Participants/Sessions tab used (else
    Participants), 2.3 -> DG on Research Design (qual/mixed) or Collect
    on Fieldworks (quant), else the last tab used in 2.3."""
    _ways = _s2_ways(i)
    _pages = []
    for _p, _t, _e, _m in _ways:
        if _p not in _pages:
            _pages.append(_p)
    _last = st.session_state.get(f"sec_last_2_{i}")
    _target = _last if _last in _pages else _pages[0]
    st.session_state["s2_open"] = i
    _cands = [_t for _p, _t, _e, _m in _ways if _p == _target]
    if _target == "Research Design":
        st.session_state["rd_tab_request"] = _cands[0]
    else:
        _mem = st.session_state.get(f"fw_tab_2_{i + 1}")
        st.session_state["fw_tab_request"] = _mem if _mem in _cands else _cands[0]
    st.session_state["page"] = _target


def _s2_open_index():
    """Which Stage 2 sub-step is open. Both Stage 2 pages back two
    sub-steps (Research Design: 2.1 + 2.3; Fieldworks: 2.2 + 2.3), so an
    ambiguous page keeps the last explicit choice (default 2.1). Also
    records sec_last_2_<i> for the open sub-step, so a stage button
    reopens the right page."""
    _secs = _STAGE_SECTIONS[2]
    _page = st.session_state.get("page")
    _hits = [i for i, _sec in enumerate(_secs)
             if any(p == _page for p, _a, _b in _sec[2])]
    if len(_hits) == 1:
        st.session_state["s2_open"] = _hits[0]
    _open = st.session_state.get("s2_open", _hits[0] if _hits else 0)
    if not isinstance(_open, int) or _open < 0 or _open > 2:
        _open = 0
    if _page not in [p for p, _a, _b in _secs[_open][2]]:
        # The page changed without the accordion (sidebar, Dashboard card,
        # stage button): the kept sub-step does not contain this page, so
        # fall back to the page's first sub-step instead of showing an
        # open row the page below does not belong to.
        _open = _hits[0] if _hits else 0
        st.session_state["s2_open"] = _open
    if _page in [p for p, _a, _b in _secs[_open][2]]:
        st.session_state[f"sec_last_2_{_open}"] = _page
    return _open


def _render_s2_accordion():
    """Stage 2's 3 sub-steps as an accordion: one open at a time, the rest
    one line each (number · name · status · one-line summary). The open
    sub-step shows its title, one line 'what to do here', its work area
    (the page below), a yellow warning when a requirement is unmet, and —
    where the sub-step has several ways — buttons to pick among them.
    No locks: every row opens directly."""
    _state = _s2_substep_state()
    _open = _s2_open_index()
    _secs = _STAGE_SECTIONS[2]
    st.markdown(
        "<style>"
        '[class*="st-key-s2_row_"] button { white-space: normal !important; text-align: left; min-height: 2.75rem; }'
        '[class*="st-key-s2_way_"] button { white-space: normal !important; }'
        "</style>", unsafe_allow_html=True)
    for _i, (_sec_en, _sec_mm, _pages) in enumerate(_secs):
        _num, _name = _sec_en.split(" ", 1)
        _mm_name = _sec_mm.split(" ", 1)[1]
        _done, _started, _sum_en, _sum_mm = _state[_i]
        _status = (T("✅ Done", "✅ ပြီးပြီ") if _done
                   else (T("● In progress", "● လုပ်နေဆဲ") if _started
                         else T("○ Not started", "○ မစရသေးဘူး")))
        if _i == _open:
            pass  # office5: the canvas header shows the title and status
            _what_en, _what_mm = _s2_what(_i)
            _warn = _s2_warning(_i)
            if _warn:
                _w_en, _w_mm, _w_page, _w_target = _warn
                st.warning(T(_w_en, _w_mm))
                if st.button(T(f"Go to {_w_page or _STAGE_SECTIONS[2][_w_target][0]}",
                               f"{_w_page or _STAGE_SECTIONS[2][_w_target][0]} ကိုသွားမယ်"),
                             key=f"s2_warn_go_{_i}"):
                    if _w_page is not None:
                        st.session_state["page"] = _w_page
                    else:
                        _s2_go_substep(_w_target)
                    st.rerun()
            _ways = _s2_ways(_i)
            if len(_ways) > 1:
                _cols = st.columns(len(_ways))
                for _c, (_pid, _tab, _wlen, _wlmm) in zip(_cols, _ways):
                    with _c:
                        if _pid == "Research Design":
                            _cur_tab = st.session_state.get("rd_tab_request", st.session_state.get("rd_tab_radio", 0))
                        else:
                            _cur_tab = st.session_state.get("fw_tab_request", st.session_state.get("fw_tab_radio", 0))
                        if st.button(T(_wlen, _wlmm),
                                     key=f"s2_way_{_i}_{re.sub(r'[^\w]+', '_', _pid)}_{_tab}",
                                     use_container_width=True,
                                     type="primary" if st.session_state.get("page") == _pid and _cur_tab == _tab else "secondary"):
                            st.session_state["s2_open"] = _i
                            _s2_go_way(_pid, _tab)
                            st.rerun()
        else:
            _label = f"{_num} · {T(_name, _mm_name)} · {_status} · {T(_sum_en, _sum_mm)}"
            if st.button(_label, key=f"s2_row_{_i}", use_container_width=True):
                _s2_go_substep(_i)
                st.rerun()


def _stage_nav_back(stage_no, canon_i):
    """Where Back goes (v4.15, owner mockup): the previous visible
    sub-step in this stage; from the first sub-step, the previous stage's
    last visible sub-step; from 1.1, the Dashboard. Returns
    ("dashboard",) or ("stage", n, i). Custom steps are notes, never a
    Back destination."""
    _prev = _ui_prev_visible(stage_no, canon_i)
    if _prev is not None:
        return ("stage", stage_no, _prev)
    if stage_no == 1:
        return ("dashboard",)
    _last = _ui_last_visible(stage_no - 1)
    return ("stage", stage_no - 1, _last if _last is not None else 0)


# --- Stage 1 accordion (v4.15, owner mockup) ---
# Same pattern as Stage 2 (v4.11) and Stage 3 (v4.10): one sub-step open
# at a time, the rest one line each, yellow warning (never a lock) when a
# requirement is unmet, and save-and-next / save-only buttons at the
# bottom. The open row shows its title in a green-bordered card with a
# gold number circle (owner mockup); the page below is the work area.
# Page ids and saved data formats are unchanged.
_S1_WHAT_EN = {
    0: "Fill the client brief — or let AI fill it from pasted text.",
    1: "Draft the proposal and quotation, and record the client's approval.",
}
_S1_WHAT_MM = {
    0: "Client brief ဖြည့် — Brief စာသား ကူးထည့်ပြီး AI နဲ့ ဖြည့်ခိုင်းလို့ရတယ်။",
    1: "Proposal နဲ့ Quotation ရေး၊ Client အတည်ပြုချက် မှတ်မယ်။",
}


def _s1_substep_state():
    """[(done, started, summary EN, summary MM), ...] for 1.1–1.2.
    Done rules are substep_status() (§6, unchanged). Summaries are one
    line from real files only."""
    _subs = substep_status()
    _done = {s[0]: s[3] for s in _subs}
    _brief = load_brief()
    _design = load_design()
    _bf_done, _bf_total, _bf_missing = brief_completeness(_brief)
    _bf_pct = int(round(100 * _bf_done / _bf_total)) if _bf_total else 0
    _prop_saved = (NOTES_DIR / "proposal.docx").exists()
    _quote_saved = bool(_quotation_versions())
    _plan_saved = bool(_design.get("approach") in DESIGN_APPROACHES and _design.get("methods"))
    return [
        (_done["1.1"], _done["1.1"],
         f"Completeness: {_bf_done} of {_bf_total} required fields filled ({_bf_pct}%)",
         f"ပြည့်စုံမှု: မဖြစ်မနေ ဖြည့်ရမယ့် {_bf_total} ခုမှာ {_bf_done} ခု ဖြည့်ပြီး ({_bf_pct}%)"),
        (_done["1.2"], _prop_saved or _quote_saved or _plan_saved,
         "Proposal saved" if _prop_saved else
         ("Quotation saved" if _quote_saved else
          ("Plan saved" if _plan_saved else "No proposal yet")),
         "Proposal သိမ်းပြီးပြီ" if _prop_saved else
         ("Quotation သိမ်းပြီးပြီ" if _quote_saved else
          ("Plan သိမ်းပြီးပြီ" if _plan_saved else "Proposal မရှိသေးဘူး"))),
    ]


def _s1_warning(open_i):
    """(warning EN, warning MM, target page) when the open sub-step's
    requirement is unmet — warning only, never a lock. None when met.
    1.2 points back at 1.1 when no Brief is saved."""
    if open_i == 1 and not substep_status()[0][3]:
        return ("Proposal needs the Brief first — go to 1.1.",
                "Proposal လုပ်ဖို့ Brief အရင်လိုတယ် — 1.1 ကိုသွားပါ။",
                "Client Brief")
    return None


def _s1_go_substep(i):
    """Open sub-step i (0–1): its page. Stage 1 pages map 1:1, so no tab
    or last-used-page logic is needed."""
    _ids = [p for p, _a, _b in _STAGE_SECTIONS[1][i][2]]
    st.session_state["s1_open"] = i
    st.session_state["page"] = _ids[0]


def _s1_open_index():
    """Which Stage 1 sub-step is open. The two pages map 1:1 to the
    sub-steps, so the page itself decides. Also records sec_last_1_<i>."""
    _secs = _STAGE_SECTIONS[1]
    _page = st.session_state.get("page")
    _hits = [i for i, _sec in enumerate(_secs)
             if any(p == _page for p, _a, _b in _sec[2])]
    if len(_hits) == 1:
        st.session_state["s1_open"] = _hits[0]
    _open = st.session_state.get("s1_open", _hits[0] if _hits else 0)
    if not isinstance(_open, int) or _open < 0 or _open > 1:
        _open = 0
    if _page in [p for p, _a, _b in _secs[_open][2]]:
        st.session_state[f"sec_last_1_{_open}"] = _page
    return _open


def _render_s2_nav_buttons():
    """Sticky bottom buttons for Stage 2 (script §3(ဃ)). The main button
    moves to the next sub-step — from 2.3 it goes to 3.1, the next stage's
    first sub-step. It saves nothing by itself: each sub-step saves
    through its own controls (screener save, participant/session save,
    DG save), so navigating never loses saved work and never writes an
    unconfirmed draft. 'Save only' stays put and reports what is actually
    saved for this sub-step, from real files. No locks anywhere: the
    buttons never block."""
    _open = st.session_state.get("s2_open", 0)
    if not isinstance(_open, int) or _open < 0 or _open > 2:
        _open = 0
    _state = _s2_substep_state()
    _done, _started, _sum_en, _sum_mm = _state[_open]
    _sec_en = _STAGE_SECTIONS[2][_open][0]
    # v4.13: "next" is the next VISIBLE sub-step in display order.
    _next = _ui_next_visible(2, _open)
    _is_last = _next is None
    st.markdown(
        "<style>"
        '[class*="st-key-rf_s2_nav"] { position: sticky; bottom: 0; z-index: 999; '
        'background: var(--rfd-card); padding: .6rem 0 .2rem; border-top: 1px solid var(--rfd-line); }'
        '[class*="st-key-rf_s2_next"] button { background: var(--rfd-ink2) !important; '
        'border: 2px solid var(--rfd-ink2) !important; color: var(--rfd-on-ink) !important; font-weight: 700 !important; }'
        '[class*="st-key-rf_s2_next"] button p { color: var(--rfd-on-ink) !important; font-weight: 700 !important; }'
        '[class*="st-key-rf_s2_next"] button:hover { background: var(--rfd-ink2) !important; }'
        "</style>", unsafe_allow_html=True)
    with st.container(key="rf_s2_nav"):
        _c1, _c2 = st.columns([3, 1])
        with _c1:
            if st.button(T("Save and go to next step →", "သိမ်းပြီး နောက်တစ်ဆင့် →"), key="rf_s2_next", use_container_width=True, type="primary", on_click=rfo.nav_flag_hard):
                if _is_last:
                    _first3 = _ui_next_visible(3, -1)
                    _s3_go_substep(_first3 if _first3 is not None else 0)
                else:
                    _s2_go_substep(_next)
                st.rerun()
        with _c2:
            if st.button(T("Save only", "သိမ်းရုံပဲ"), key="rf_s2_save_only", use_container_width=True):
                if _done:
                    _flash(T(f"Saved — {_sum_en}", f"သိမ်းပြီးသား — {_sum_mm}"))
                elif _started:
                    _flash(T(f"Saved so far — {_sum_en}", f"အခုထိ သိမ်းပြီးသား — {_sum_mm}"), kind="info")
                else:
                    _flash(T(f"Nothing saved in {_sec_en} yet — use the controls above to save your work.",
                             f"{_sec_en} မှာ သိမ်းထားတာ မရှိသေးဘူး — အပေါ်က ခလုတ်တွေနဲ့ အလုပ်ကို သိမ်းပါ။"), kind="info")
                st.rerun()


def recent_activity(limit=5):
    """Most recent files across the project folders: (time, file, activity, status)."""
    rows = []
    for folder, kind in ((AUDIO_DIR, "audio"), (OUTPUT_DIR, "transcript"),
                         (ANALYSIS_DIR, "analysis"), (REPORTS_DIR, "report")):
        for f in folder.glob("*"):
            if not f.is_file() or f.name == "failed_files.txt":
                continue
            rows.append((f.stat().st_mtime, f.name, kind))
    rows.sort(key=lambda r: r[0], reverse=True)
    out = []
    for mtime, name, kind in rows[:limit]:
        dt = datetime.datetime.fromtimestamp(mtime, tz=ZoneInfo("Asia/Rangoon"))
        label = {
            "audio": T("Audio file added", "Audio ဖိုင် ထည့်ပြီး"),
            "transcript": T("Transcription completed", "Transcription ပြီးပြီ"),
            "analysis": T("Analysis saved", "Analysis သိမ်းပြီး"),
            "report": T("Report exported", "Report ထုတ်ပြီး"),
        }[kind]
        out.append((dt.strftime("%b %d, %Y %I:%M %p"), name, label, T("Completed", "ပြီးပြီ")))
    return out


# office8 (A1): the Office Dashboard "Files" table. recent_activity() above
# (the main app's list) only looks at audio / transcripts / analysis /
# reports, so a saved brief or quotation never appeared and the table said
# "No files yet". This list adds the saved documents of the notes folder —
# a fixed list of names, local folder only (no Drive call, nothing written,
# file NAMES only, never their content). Internal state files (queues,
# settings, QC state, responses) are deliberately not listed.
_RFO_NOTE_FILES = (
    ("brief.json", "Brief saved", "Brief သိမ်းပြီး"),
    ("quotation_v*.json", "Quotation saved", "Quotation သိမ်းပြီး"),
    ("proposal.docx", "Proposal saved", "Proposal သိမ်းပြီး"),
    ("design.json", "Research design saved", "Research design သိမ်းပြီး"),
    ("discussion_guide.txt", "Discussion guide saved", "Discussion guide သိမ်းပြီး"),
    ("fieldwork.json", "Fieldwork records saved", "Fieldwork မှတ်တမ်း သိမ်းပြီး"),
    ("codebook.json", "Codebook saved", "Codebook သိမ်းပြီး"),
    ("coded_quotes.json", "Coded quotes saved", "Code တပ်ထားတာ သိမ်းပြီး"),
)


def _rfo_recent_files(limit=6):
    """(time, file, activity, status) rows, newest first: recent_activity()'s
    four folders PLUS the saved notes documents above. Same row shape and
    time format as recent_activity(), so the table code is unchanged."""
    rows = []
    for folder, kind in ((AUDIO_DIR, "audio"), (OUTPUT_DIR, "transcript"),
                         (ANALYSIS_DIR, "analysis"), (REPORTS_DIR, "report")):
        for f in folder.glob("*"):
            if not f.is_file() or f.name == "failed_files.txt":
                continue
            rows.append((f.stat().st_mtime, f.name, kind))
    for pattern, _en, _mm in _RFO_NOTE_FILES:
        for f in NOTES_DIR.glob(pattern):
            if f.is_file() and not f.name.startswith(".") and "_conflict_" not in f.name:
                rows.append((f.stat().st_mtime, f.name, (_en, _mm)))
    rows.sort(key=lambda r: (r[0], r[1]), reverse=True)
    labels = {
        "audio": ("Audio file added", "Audio ဖိုင် ထည့်ပြီး"),
        "transcript": ("Transcription completed", "Transcription ပြီးပြီ"),
        "analysis": ("Analysis saved", "Analysis သိမ်းပြီး"),
        "report": ("Report exported", "Report ထုတ်ပြီး"),
    }
    out = []
    for mtime, name, kind in rows[:limit]:
        dt = datetime.datetime.fromtimestamp(mtime, tz=ZoneInfo("Asia/Rangoon"))
        _en, _mm = kind if isinstance(kind, tuple) else labels[kind]
        out.append((dt.strftime("%b %d, %Y %I:%M %p"), name, T(_en, _mm), T("Completed", "ပြီးပြီ")))
    return out


# Drive is the source of truth: sync once per session, then pages work on local files.
# v3.98: never sync the personal placeholder — it has no Drive folder.
if DRIVE_MODE and not st.session_state.get("drive_synced") and not _is_placeholder_name(current_project()):
    with st.spinner(T("Syncing with Google Drive...", "Google Drive နဲ့ sync လုပ်နေပါတယ်...")):
        sync_from_drive()
        retry_sync_queue()
    st.session_state["drive_synced"] = True

# v3.29 one-shot confirmation (see _flash): a save handler queues its
# message here and it is shown once on the run after the rerun, then
# cleared. Rendered here, above every page's content.
if st.session_state.get("_flash_msg"):
    _fm_kind, _fm_text = st.session_state.pop("_flash_msg")
    if _fm_kind == "error":
        st.error(_fm_text)
    elif _fm_kind == "warning":
        st.warning(_fm_text)
    elif _fm_kind == "info":
        st.info(_fm_text)
    else:
        st.success(_fm_text)

# v3.98: a signed-in user with no projects yet — point them at New Project
# once per session. The banner stays until they create their first project.
# v4.02: read the flag with .get(), never .pop() — pop consumed it on the
# next rerun, so the redirect fired again on every other run and bounced
# a new user back to New Project whenever they navigated away.
if not st.session_state.get("project_list"):
    st.info(T("You have no projects yet. Create your first project to begin — it will be visible only to you.",
              "Project မရှိသေးပါ။ ပထမဆုံး Project တစ်ခု ဖွင့်ပါ — အဲဒါကို သင်တစ်ယောက်တည်းပဲ မြင်ရမယ်။"))
    if not st.session_state.get("_sent_to_new_project"):
        st.session_state["page"] = "New Project"
        st.session_state["_sent_to_new_project"] = True

# v3.60 fix F5: name any damaged data file of this project on every page.
_dmg_files = _damaged_notes_files()
if _dmg_files:
    st.error(T(
        "Damaged data file(s) in this project: " + ", ".join(_dmg_files)
        + ". They cannot be read, so the page shows them as empty. Saving over them is blocked. "
        + _damaged_repair_hint(_dmg_files[0])[0],
        "ဒီ project ထဲမှာ ပျက်နေတဲ့ data ဖိုင်: " + ", ".join(_dmg_files)
        + "။ ဖတ်လို့မရလို့ စာမျက်နှာမှာ အလွတ်အဖြစ် ပြနေတာပါ။ အပေါ်ကနေ ထပ်သိမ်းတာကို ပိတ်ထားတယ်။ "
        + _damaged_repair_hint(_dmg_files[0])[1]))

# v3.23 stage header + section / step bars (shown on stage pages only).
_stage_no = PAGE_STAGE.get(page)
if _stage_no:
    st.session_state[f"stage_last_{_stage_no}"] = page
    _stg = stage_status()[_stage_no - 1]
    _sh_txt, _sh_cls = _stage_badge(_stg)
    _sh_nm = _ui_stage_display(_stage_no)
    # Design copy: 3-step tracker (real status) + one quiet line; the page's own
    # title follows. The section / step radio rows are gone — the sidebar lists the
    # pages of the open stage instead.
    with st.container(key="rf_stagebar"):
        # v4.09 (Phase 2): clickable 3-box stage bar + real % (script §3(ခ)).
        # Current = the open stage; done / todo from the 10 sub-steps.
        pass  # office-ui: the shell draws the tabs (rfo.render_top_nav)
    st.markdown(
        '<div class="rf-stage-line"><span>' + T("Stage", "အဆင့်") + f" {_stage_no} / 3</span><b>"
        + html.escape(_sh_nm) + "</b>"
        '<span class="rf-pill ' + _sh_cls + '">' + html.escape(_sh_txt.split(" ", 1)[-1]) + "</span>"
        "<span>" + html.escape(current_project()) + "</span></div>",
        unsafe_allow_html=True,
    )
    _secs = _STAGE_SECTIONS.get(_stage_no)
    if _secs:
        st.session_state[f"sec_last_{_stage_no}_{_section_index(_stage_no, page)}"] = page

# v3.24.4 (#3): scroll the main pane to the top when the page CHANGES.
# Streamlit preserves main's scroll position across reruns, so a page opened
# from a scrolled position used to open half-scrolled (Data Cleansing's
# "Upload & Transcribe" heading below the fold; the Dashboard search box and
# hero heading half-cut under the toolbar on navigation). CSS cannot force a
# scroll-to-top. The v3.24.3 note claimed st.html strips <script> — that is
# WRONG for 1.67: the Python API exposes st.html(body,
# unsafe_allow_javascript=True) (html.py:52) and the frontend Html chunk
# re-creates <script> elements so they execute in the main document (not
# iframed). The script is emitted ONLY on a real page change (tracked in
# session state), never on widget reruns, so interacting with a widget on a
# long page never yanks the user to the top. The 60 ms delay lets Streamlit
# finish committing the new page (and any scroll restoration) first.
# LIMIT: free manual scrolling under the fixed header is normal behaviour —
# content slides behind the opaque toolbar and the user scrolls it back into
# view; that cannot (and should not) be prevented with CSS.
if st.session_state.get("_last_scrolled_page") != page:
    st.session_state["_last_scrolled_page"] = page
    # v3.24.5 (#1): second attempt at 300ms — cheap insurance in case
    # Streamlit restores the old scroll position after the 60ms attempt on a
    # slow rerun. Gated on a real page change only, and it runs within 300ms
    # of the page-change render, so the user cannot have scrolled yet.
    st.html(
        """<script>(function(){function t(){var m=document.querySelector('[data-testid="stMain"]');if(m){m.scrollTop=0;}window.scrollTo(0,0);}setTimeout(t,60);setTimeout(t,300);})();</script>""",
        unsafe_allow_javascript=True,
    )

# --- Report types (v3.39): built one at a time, in this order. ---
# The Reports page offers each type; only the built ones export. NO
# SAMPLE CONTENT: the type names are generic report kinds, not sample
# content — every value in an export comes from the project's OWN brief
# and saved analysis.
REPORT_TYPES = ["Summary", "Topline report", "Full report", "Presentation",
                "Data only", "Tabulation", "Transcripts",
                "Employee Personas"]  # office11: the helper's Part D (rf_infographic), audit-gated, no AI
REPORT_TYPES_BUILT = {"Summary", "Topline report", "Full report", "Presentation", "Data only", "Tabulation", "Transcripts"}

# --- Batch transcription from Drive (v3.97) ---
# Queue of audio files (from the project's Drive audio folder, or local
# files when Drive is off) that transcribe one at a time, automatically.
# Owner's rule: transcribe as much as quota allows, wait when quota runs
# out, resume when quota returns, run analysis ONLY when every queued
# transcript is done. Audio files are never moved, never deleted, never
# renamed — Drive stays exactly as it is; only transcripts are written.
# Queue state lives WITH the project: notes/batch_queue.json, written by
# store_write_text so it is uploaded to the project's Drive notes folder
# and pulled back by sync_from_drive — it survives a redeploy/reboot.
# A Streamlit run cannot outlive the open page, so a long batch only
# advances while this page stays open; closing the tab stops the run, but
# every finished file is already saved and Resume picks up where it left
# off. Quota waits are real waits (minutes), not rapid retries: on 429 the
# file gets ONE quick retry after 60s, then a quota-wait with a growing
# wait (15 → 30 → 60 min). The real 429 wait time is unmeasured (owner
# saw 429 after ~5 quick calls, still 429 after 70s) — this ladder is a
# starting point; the live check should record the actual wait.
_BATCH_QUEUE_FILE = "batch_queue.json"
_BATCH_AUDIO_EXTS = (".mp3", ".wav", ".m4a")
_BATCH_QUOTA_WAITS_MIN = (15, 30, 60)  # minutes to wait, by quota-hit count
_BATCH_BETWEEN_FILES_SLEEP_S = 60  # gentle pause between files (old batch)
_BATCH_QUOTA_SHORT_RETRY_SLEEP_S = 60  # one quick retry before pausing
_BATCH_MAX_FAILED_ATTEMPTS = 3
_BATCH_INCOMPLETE_STATUSES = ("waiting", "downloading", "transcribing", "quota-wait", "failed")


def _batch_now():
    """Timezone-aware now (UTC); stored as ISO, shown in Asia/Rangoon."""
    return datetime.datetime.now(datetime.timezone.utc)


def _batch_queue_path():
    return _safe_storage_path("notes", _BATCH_QUEUE_FILE)


def _batch_new_item(drive_id, name):
    now = _batch_now().isoformat(timespec="seconds")
    return {"drive_id": drive_id or "", "name": name, "status": "waiting",
            "attempts": 0, "quota_hits": 0, "quota_until": None,
            "transcript": None, "error": "", "updated_at": now}


def load_batch_queue():
    """Queue state for this project. Local file first; if it is missing and
    Drive is on, try the Drive copy (so the queue survives a redeploy)."""
    try:
        data = json.loads(_batch_queue_path().read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("items"), list):
            return data
    except Exception:
        pass
    if drive_available():
        try:
            found = _drive_find_file("notes", _BATCH_QUEUE_FILE)
            if found:
                tmp = _batch_queue_path().with_name(f".{_BATCH_QUEUE_FILE}.dl")
                drive_download(found["id"], tmp)
                data = json.loads(tmp.read_text(encoding="utf-8"))
                tmp.unlink()
                if isinstance(data, dict) and isinstance(data.get("items"), list):
                    _atomic_write_text(_batch_queue_path(), json.dumps(data, ensure_ascii=False, indent=1))
                    return data
        except Exception:
            pass
    return {"version": 1, "items": []}


def save_batch_queue(queue):
    """Save queue state locally AND to Drive (project notes folder) via
    store_write_text, so it survives a redeploy/reboot. A failed Drive
    upload goes into the app's retry queue; the local file is the working
    copy either way. Never touches audio or transcript files."""
    queue = dict(queue or {})
    queue["version"] = 1
    queue["updated_at"] = _batch_now().isoformat(timespec="seconds")
    text = json.dumps(queue, ensure_ascii=False, indent=1)
    try:
        store_write_text("notes", _BATCH_QUEUE_FILE, text)
    except Exception:
        _atomic_write_text(_batch_queue_path(), text)
    return True


def batch_queue_status(queue=None):
    """(incomplete, missing_names) — a batch is incomplete while any queued
    file still has no transcript. Projects with no queue are complete, so
    analysis is never blocked for them."""
    queue = queue if queue is not None else load_batch_queue()
    missing = []
    for it in queue.get("items", []):
        if it.get("status") in _BATCH_INCOMPLETE_STATUSES:
            missing.append(it.get("name", "?"))
    return bool(missing), missing


def batch_status_label(item):
    """Plain-language status for one queue item (EN / MM)."""
    status = item.get("status", "waiting")
    if status == "done":
        return T("Done", "ပြီးပြီ")
    if status == "transcribing":
        return T("Transcribing…", "Transcribe လုပ်နေတယ်…")
    if status == "downloading":
        return T("Downloading from Drive…", "Drive ကနေ ယူနေတယ်…")
    if status == "quota-wait":
        when = ""
        try:
            dt = datetime.datetime.fromisoformat(item.get("quota_until") or "")
            when = dt.astimezone(ZoneInfo("Asia/Rangoon")).strftime("%H:%M")
        except Exception:
            when = str(item.get("quota_until") or "")
        return T(f"Waiting for quota — next try {when}", f"quota ကုန်လို့ စောင့်နေတယ် — {when} မှ ပြန်လုပ်မယ်")
    if status == "failed":
        err = (item.get("error") or "")[:120]
        return T(f"Failed: {err}", f"မအောင်မြင်ဘူး: {err}")
    return T("Waiting", "စောင့်နေတယ်")


def batch_drive_audio_files():
    """Audio files in this project's Drive audio folder. [] when Drive is off
    or the folder cannot be listed. Never moves or deletes anything."""
    if not drive_available():
        return []
    try:
        items = drive_list_files("audio")
    except Exception:
        return []
    return [f for f in items
            if f.get("mimeType") != "application/vnd.google-apps.folder"
            and str(f.get("name", "")).lower().endswith(_BATCH_AUDIO_EXTS)]


def batch_add_files(drive_files, local_names):
    """Add Drive files (list of Drive file dicts) and/or local audio names to
    the queue. Skips files already queued or already transcribed. Returns
    (added_names, skipped_names). Audio files are never moved or deleted."""
    queue = load_batch_queue()
    have = {it.get("name") for it in queue.get("items", [])}
    done_stems = {f.stem for f in get_transcript_files()}
    added, skipped = [], []
    for f in drive_files or []:
        name = str(f.get("name", ""))
        if not name or name in have or Path(name).stem in done_stems:
            skipped.append(name)
            continue
        queue["items"].append(_batch_new_item(f.get("id", ""), name))
        have.add(name)
        added.append(name)
    for name in local_names or []:
        if not name or name in have or Path(name).stem in done_stems:
            skipped.append(name)
            continue
        queue["items"].append(_batch_new_item("", name))
        have.add(name)
        added.append(name)
    if added:
        save_batch_queue(queue)
    return added, skipped


def batch_run_queue(queue, status_box=None, mode="fgd"):
    """Process the queue one file at a time, in order. Stops — does not
    fail — when quota runs out; the queue is saved after every file, so a
    closed tab or a redeploy loses nothing already done. mode 'fgd'
    (default — the batch case is 2-hour FGDs) or 'idi'. Returns a summary
    dict: done_now, incomplete, missing, quota_stopped (item or None)."""
    items = queue.get("items", [])
    done_now = 0
    stopped_quota = None
    for item in items:
        if item.get("status") == "done":
            continue
        name = item.get("name", "?")
        if item.get("status") == "failed" and int(item.get("attempts", 0)) >= _BATCH_MAX_FAILED_ATTEMPTS:
            continue  # failed 3 times already — leave it for a manual retry
        if item.get("status") == "quota-wait":
            try:
                due = datetime.datetime.fromisoformat(item.get("quota_until") or "")
            except Exception:
                due = None
            if due is not None and _batch_now() < due:
                stopped_quota = item  # wait is not over yet — later files wait behind it
                break
        # --- download from Drive when the local copy is missing ---
        local_path = AUDIO_DIR / name
        if item.get("drive_id") and not local_path.exists():
            item["status"] = "downloading"
            item["updated_at"] = _batch_now().isoformat(timespec="seconds")
            save_batch_queue(queue)
            if status_box is not None:
                status_box.info(T(f"Downloading {name} from Drive…", f"{name} ကို Drive ကနေ ယူနေတယ်…"))
            try:
                drive_download(item["drive_id"], local_path)
            except Exception as e:
                item["status"] = "failed"
                item["attempts"] = int(item.get("attempts", 0)) + 1
                item["error"] = f"Drive download failed: {str(e)[:200]}"
                item["updated_at"] = _batch_now().isoformat(timespec="seconds")
                save_batch_queue(queue)
                continue
        if not local_path.exists():
            item["status"] = "failed"
            item["attempts"] = int(item.get("attempts", 0)) + 1
            item["error"] = "Audio file not found — upload it to Drive (audio folder) or the app first."
            item["updated_at"] = _batch_now().isoformat(timespec="seconds")
            save_batch_queue(queue)
            continue
        # --- transcribe (one quick retry on 429, then quota-wait) ---
        item["status"] = "transcribing"
        item["updated_at"] = _batch_now().isoformat(timespec="seconds")
        save_batch_queue(queue)
        if status_box is not None:
            status_box.info(T(f"Transcribing {name}… (long audio can take a few minutes)",
                              f"{name} ကို transcribe လုပ်နေတယ်… (audio ကြာရင် မိနစ်အနည်းငယ် ကြာနိုင်တယ်)"))
        # v4.06: long files go through parallel chunks (faster); short
        # files and split failures fall back to the whole-file call.
        # transcribe_audio_fast already retried once on 429 when it used
        # the parallel path — do not retry a second time in that case.
        text, model, _fast_retried = transcribe_audio_fast(
            local_path, mode=mode,
            status_fn=(lambda msg: status_box.info(msg)) if status_box is not None else None)
        if not text and "429" in str(model) and not _fast_retried:
            time.sleep(_BATCH_QUOTA_SHORT_RETRY_SLEEP_S)
            text, model, _fast_retried = transcribe_audio_fast(local_path, mode=mode)
        if text:
            out = store_write_text("transcripts", local_path.stem + ".txt", text)
            item["status"] = "done"
            item["transcript"] = out.name
            item["error"] = ""
            item["updated_at"] = _batch_now().isoformat(timespec="seconds")
            save_batch_queue(queue)
            done_now += 1
            _still_open, _ = batch_queue_status(queue)
            if _still_open:  # gentle pause between files — not after the last one
                time.sleep(_BATCH_BETWEEN_FILES_SLEEP_S)
            continue
        if "429" in str(model):
            hits = int(item.get("quota_hits", 0))
            wait_min = _BATCH_QUOTA_WAITS_MIN[min(hits, len(_BATCH_QUOTA_WAITS_MIN) - 1)]
            item["status"] = "quota-wait"
            item["quota_hits"] = hits + 1
            item["quota_until"] = (_batch_now() + datetime.timedelta(minutes=wait_min)).isoformat(timespec="seconds")
            item["error"] = str(model)[:200]
            item["updated_at"] = _batch_now().isoformat(timespec="seconds")
            save_batch_queue(queue)
            stopped_quota = item
            break
        item["status"] = "failed"
        item["attempts"] = int(item.get("attempts", 0)) + 1
        item["error"] = str(model)[:200]
        item["updated_at"] = _batch_now().isoformat(timespec="seconds")
        save_batch_queue(queue)
    _inc, _missing = batch_queue_status(queue)
    return {"done_now": done_now, "incomplete": _inc, "missing": _missing,
            "quota_stopped": stopped_quota}


# office-ui start
def _rfo_open_substep(sid):
    """Open sub-step "1.1" … "3.5". Button callback: runs before the rerun,
    so setting the page here is enough (same idea as _s3_go_substep)."""
    rfo.nav_flag()  # office6
    _n, _k = (int(_x) for _x in str(sid).split("."))
    if _n == 3:
        _s3_go_substep(_k - 1)
        return
    if _n == 2:
        _s2_go_substep(_k - 1)
        return
    _ids = [_p for _p, _a, _b in _STAGE_SECTIONS[_n][_k - 1][2]]
    _last = st.session_state.get(f"sec_last_{_n}_{_k - 1}")
    st.session_state["page"] = _last if _last in _ids else _ids[0]
# office-ui end

# office-ui start — office5: icon ribbon + formula line (inside the chrome), then the page frame
def _rfo_goto(_p):
    rfo.nav_flag()  # office6
    st.session_state["page"] = _p


def _rfo_go_way2(_i, _pid, _tab):
    rfo.nav_flag()  # office6
    st.session_state["s2_open"] = _i
    _s2_go_way(_pid, _tab)


# office6: sheet tabs that only switch a section inside the open page
def _rfo_set_tab(_key, _val, _page=None):
    if _page:  # office8-A2: the tab says which page it belongs to
        st.session_state["page"] = _page
    st.session_state[_key] = _val


# office7: ribbon "Actions". A tool only opens the page/section that holds the
# button and ARMS its id; the page's own button line then runs its own body
# (rfo.act_take) — no logic is copied here. (id = the page button's key.)
def _rfo_do(_act, _page=None, _tabkey=None, _tab=None):
    if _tabkey:
        st.session_state[_tabkey] = _tab
    if _page and st.session_state.get("page") != _page:
        rfo.nav_flag()
        st.session_state["page"] = _page
    rfo.act_arm(_act)


# sub-step -> [(button key, EN, MM, icon, (page, tab key, tab), spends AI quota)]
_RFO_ACTIONS = {
    "1.1": [("brief_ai_fill_btn", "AI fill", "AI ဖြည့်", ":material/auto_awesome:", ("Client Brief",), True)],
    "1.2": [("proposal_generate", "Proposal DOCX", "Proposal DOCX", ":material/article:", ("Proposal & Quotation", "rfo_p12_tab", 1), False),
            ("quote_save", "Save quotation", "Quotation သိမ်း", ":material/save:", ("Proposal & Quotation", "rfo_p12_tab", 2), False)],
    "2.1": [("q_draft", "AI draft", "AI ရေး", ":material/auto_awesome:", ("Research Design", "rd_tab_request", 0), True),
            ("q_ai_review_btn", "AI review", "AI စစ်", ":material/rate_review:", ("Research Design", "rd_tab_request", 0), True),
            ("q_save", "Save", "သိမ်း", ":material/save:", ("Research Design", "rd_tab_request", 0), False),
            ("q_export_kobo", "Kobo XLSForm", "Kobo XLSForm", ":material/download:", ("Research Design", "rd_tab_request", 0), False)],
    "2.2": [("fw_im_save", "Save participants", "ပါဝင်သူ သိမ်း", ":material/save:", ("Fieldworks", "fw_tab_request", 1), False),
            ("fw_sp_export", "Seating plan", "ထိုင်ခုံစီစဉ်", ":material/event_seat:", ("Fieldworks", "fw_tab_request", 1), False)],
    "2.3": [("dg_draft", "AI draft", "AI ရေး", ":material/auto_awesome:", ("Research Design", "rd_tab_request", 1), True),
            ("dg_ai_review_btn", "AI review", "AI စစ်", ":material/rate_review:", ("Research Design", "rd_tab_request", 1), True),
            ("dg_save", "Save guide", "Guide သိမ်း", ":material/save:", ("Research Design", "rd_tab_request", 1), False),
            ("dg_export", "Export DOCX", "DOCX ထုတ်", ":material/download:", ("Research Design", "rd_tab_request", 1), False)],
    "3.1": [("tr_merge_all", "Merge", "Merge", ":material/merge:", ("Transcripts",), False)],
    "3.2": [("qc_run_all", "Run checks", "စစ်ဆေး", ":material/rule:", ("Data Cleansing", "dc_tab_request", 0), False)],
    "3.3": [("rfo_coded_quotes_save", "Save codes", "Code သိမ်း", ":material/save:", ("Data Cleansing", "rfo_s33_tab", 1), False)],
    "3.4": [("ma_verify_evidence", "Verify evidence", "Evidence စစ်", ":material/verified:", ("Market Analysis",), False)],
    "3.5": [("report_precheck_btn", "Pre-export checks", "ထုတ်ခင် စစ်", ":material/checklist:", ("Reports",), False)],
}


_RFO_P12_TABS = [("1 · Plan & fieldwork", "၁ · Plan နဲ့ Fieldwork"), ("2 · Proposal", "၂ · Proposal"),
                 ("3 · Quotation", "၃ · Quotation"), ("4 · Client approval", "၄ · Client အတည်ပြုချက်")]
_RFO_RD_TABS = [("Screener", "Screener"), ("Discussion Guide", "Discussion Guide")]
_RFO_FW_TABS = [("Collect data", "ဒေတာကောက်ယူရန်"), ("Participants", "ပါဝင်သူများ"),
                ("Sessions & audio", "Session နဲ့ အသံ"), ("Progress", "တိုးတက်မှု")]
_RFO_DC_TABS = [("Quality checks", "အရည်အသွေးစစ်ဆေးရန်"), ("Review & correct", "ပြန်စစ်ပြီး ပြင်ရန်"),
                ("Audit trail", "ပြင်ဆင်မှုမှတ်တမ်း"), ("Survey data", "Survey ဒေတာ")]


# office8-A2 (L4): the sheet tabs of a Stage 2 sub-step are a FIXED set — the ways the sub-step offers for this
# project type first, then the sub-step's own other sections (so nothing of it is unreachable). A section that
# belongs to another sub-step (Screener = 2.1, Participants = 2.2) is no longer added just because it is on the open page.
def _rfo_s2_sheet_defs(_i, _ways):
    _own = {0: [("Research Design", 0)],
            1: [("Fieldworks", 1), ("Fieldworks", 2)],
            2: [("Research Design", 1), ("Fieldworks", 0), ("Fieldworks", 2), ("Fieldworks", 3)]}
    _out = [(_p, _t, _e, _m) for _p, _t, _e, _m in _ways]
    _seen = {(_p, _t) for _p, _t, _e, _m in _out}
    for _p, _t in _own.get(_i, []):
        if (_p, _t) not in _seen:
            _en, _mm = (_RFO_RD_TABS if _p == "Research Design" else _RFO_FW_TABS)[_t]
            _out.append((_p, _t, _en, _mm))
    return _out


_RFO_ICON = {
    "1.1": ":material/description:", "1.2": ":material/request_quote:",
    "2.1": ":material/fact_check:", "2.2": ":material/group_add:", "2.3": ":material/forum:",
    "3.1": ":material/mic:", "3.2": ":material/filter_alt:", "3.3": ":material/sell:",
    "3.4": ":material/bar_chart:", "3.5": ":material/co_present:",
}
_RFO_GROUPS = {
    1: [(T("Brief", "Brief"), ["1.1", "1.2"])],
    2: [(T("People", "လူရွေး"), ["2.1", "2.2"]), (T("Questions", "မေးခွန်း"), ["2.3"])],
    3: [(T("Prepare data", "ဒေတာ ပြင်ဆင်"), ["3.1", "3.2"]), (T("Analyse", "ခွဲခြမ်းစိတ်ဖြာ"), ["3.3", "3.4"]),
        (T("Publish", "ထုတ်ပြန်"), ["3.5"])],
}
_rfo_all_subs = substep_status()
_rfo_done_n = sum(1 for _s in _rfo_all_subs if _s[3])
_rfo_n_txt = T(f"{_rfo_done_n} / {len(_rfo_all_subs)} done", f"{_rfo_done_n} / {len(_rfo_all_subs)} ပြီး")
_rfo_by_sid = {str(_s[0]): _s for _s in _rfo_all_subs}


def _rfo_nm(_sid):
    """office-merge: sub-step display name — this project's rename
    override (main v4.13) when set, else the standard name."""
    _ov = (_ui_custom().get("substep_names") or {}).get(str(_sid))
    return _ov or T(_rfo_by_sid[str(_sid)][1], _rfo_by_sid[str(_sid)][2])


_rfo_order = [str(_s[0]) for _s in _rfo_all_subs]
_rfo_first_open = next((_x for _x in _rfo_order if not _rfo_by_sid[_x][3]), None)
rfo.mark_stage_done([all(_s[3] for _s in _rfo_all_subs if str(_s[0]).startswith(f"{_n}.")) for _n in (1, 2, 3)])
_rfo_frame = None
_rfo_next_sid = None
_rfo_status_left = str(page_label(page))
if _stage_no:
    _rfo_stage_subs = [_s for _s in _rfo_all_subs if str(_s[0]).startswith(f"{_stage_no}.")]
    if _stage_no == 3:
        _rfo_cur_i = _s3_open_index()
    elif _stage_no == 2:
        _rfo_cur_i = _s2_open_index()
    else:
        _rfo_cur_i = _section_index(_stage_no, page)
    if not isinstance(_rfo_cur_i, int) or not 0 <= _rfo_cur_i < len(_rfo_stage_subs):
        _rfo_cur_i = 0
    _rfo_cur_sid = str(_rfo_stage_subs[_rfo_cur_i][0])
    _rfo_cur_nm = _rfo_nm(_rfo_cur_sid)
    _rfo_pos = _rfo_order.index(_rfo_cur_sid)
    # office-merge: next = next VISIBLE sub-step of this project (main v4.13 rule)
    _rfo_nv = _ui_next_visible(_stage_no, _rfo_cur_i)
    _rfo_next_sid = None
    if _rfo_nv is not None:
        _rfo_next_sid = str(_rfo_stage_subs[_rfo_nv][0])
    else:
        for _rfo_nn in range(_stage_no + 1, 4):
            _rfo_fv = _ui_next_visible(_rfo_nn, -1)
            if _rfo_fv is not None:
                _rfo_next_sid = f"{_rfo_nn}.{_rfo_fv + 1}"
                break
    _rfo_hidden = set(_ui_custom().get("hidden") or [])
    _rfo_disp = [_r["id"] for _r in _ui_display_rows(_stage_no) if not _r["custom"]]
    _rfo_gdef = (_RFO_GROUPS[_stage_no] if _rfo_disp == [str(_s[0]) for _s in _rfo_stage_subs]
                 else [(_ui_stage_display(_stage_no, short=True), _rfo_disp)])
    _rfo_groups = [
        {"label": _gl, "tools": [
            {"id": _sid, "label": _rfo_nm(_sid), "icon": _RFO_ICON.get(_sid),
             "on_click": _rfo_open_substep, "args": (_sid,), "on": _sid == _rfo_cur_sid,
             "done": bool(_rfo_by_sid[_sid][3])} for _sid in _gs
            if _sid in _rfo_by_sid and (_sid not in _rfo_hidden or _sid == _rfo_cur_sid)]}
        for _gl, _gs in _rfo_gdef]
    _rfo_groups = [_g for _g in _rfo_groups if _g["tools"]]
    _rfo_go_tools = [{"id": "dash", "label": "Dashboard", "icon": ":material/home:",
                      "on_click": _rfo_goto, "args": ("Dashboard",)}]
    if _rfo_next_sid:
        _rfo_go_tools.append({"id": "next", "label": T("Next step", "နောက်တစ်ဆင့်"), "icon": ":material/arrow_forward:",
                              "on_click": _rfo_open_substep, "args": (_rfo_next_sid,), "go": True})
    # office7: Actions of the open sub-step (only where the page really has that button)
    _rfo_acts = list(_RFO_ACTIONS.get(_rfo_cur_sid, []))
    if _rfo_cur_sid == "2.3" and not any(_w[0] == "Research Design" for _w in _s2_ways(2)):
        _rfo_acts = []  # survey-only project: no Discussion Guide in this sub-step
    if _rfo_cur_sid == "3.4" and "Market Analysis" not in _s34_visible_pages(
            [_p for _p, _a, _b in _STAGE_SECTIONS[3][3][2]]):
        _rfo_acts = []
    if _rfo_acts:
        _rfo_groups.append({"label": T("Actions", "လုပ်ဆောင်ချက်"), "tools": [
            {"id": "a_" + _x[0], "label": T(_x[1], _x[2]), "icon": _x[3], "on_click": _rfo_do,
             "args": (_x[0],) + tuple(_x[4]), "act": True, "ai": _x[5],
             "help": (T("Uses AI quota. Same as the button on the page.", "AI quota သုံးတယ်။ စာမျက်နှာပေါ်က ခလုတ်နဲ့ အတူတူပဲ။") if _x[5]
                      else T("Same as the button on the page.", "စာမျက်နှာပေါ်က ခလုတ်နဲ့ အတူတူပဲ။"))}
            for _x in _rfo_acts]})
    _rfo_groups.append({"label": T("Go to", "သွားရန်"), "tools": _rfo_go_tools})
    # real state of the open sub-step (same functions the accordion uses)
    if _stage_no == 3:
        _rfo_done, _rfo_started, _rfo_sum_en, _rfo_sum_mm = _s3_substep_state()[_rfo_cur_i]
        _rfo_what = T(_S3_WHAT_EN[_rfo_cur_i], _S3_WHAT_MM[_rfo_cur_i])
    elif _stage_no == 2:
        _rfo_done, _rfo_started, _rfo_sum_en, _rfo_sum_mm = _s2_substep_state()[_rfo_cur_i]
        _rfo_what = T(*_s2_what(_rfo_cur_i))
    else:
        # office-merge: real Stage 1 state (main v4.15 _s1_substep_state)
        _rfo_done, _rfo_started, _rfo_sum_en, _rfo_sum_mm = _s1_substep_state()[_rfo_cur_i]
        _rfo_what = T(_S1_WHAT_EN[_rfo_cur_i], _S1_WHAT_MM[_rfo_cur_i])
    _rfo_st = ((T("Done", "ပြီး"), "done") if _rfo_done else
               ((T("In progress", "လုပ်နေဆဲ"), "now") if _rfo_started else (T("Not started", "မစရသေး"), "todo")))
    with _rfo_ribslot:
        rfo.shell_ribbon(_rfo_groups)
        rfo.shell_formula(_rfo_cur_sid, f"{_rfo_cur_nm}" + (f" — {_rfo_what}" if _rfo_what else ""), _rfo_n_txt)
    # sheet tabs = the page choices this sub-step already has
    _rfo_sheets = []
    if _stage_no == 3:
        _rfo_ids = [_p for _p, _a, _b in _STAGE_SECTIONS[3][_rfo_cur_i][2]]
        if _rfo_cur_i == 3:
            _rfo_ids = _s34_visible_pages(_rfo_ids)
        if len(_rfo_ids) > 1:
            _rfo_sheets = [(_PAGE_SHORT.get(_pid, page_label(_pid)), page == _pid, _rfo_goto, (_pid,)) for _pid in _rfo_ids]
        elif page == "Data Cleansing" and _rfo_cur_i == 1:
            # office6: 3.2's four sections (the page's hidden "Section" radio, same key) as sheet tabs
            _rfo_ct = st.session_state.get("dc_tab_request", st.session_state.get("dc_tab_radio", 0))
            _rfo_sheets = [(T(_en, _mm), _rfo_ct == _ti, _rfo_set_tab, ("dc_tab_request", _ti, page))
                           for _ti, (_en, _mm) in enumerate(_RFO_DC_TABS)]
        elif page == "Data Cleansing" and _rfo_cur_i == 2:
            # office7: 3.3's two sheets (clone: Codebook / Quotes)
            _rfo_ct = st.session_state.get("rfo_s33_tab") if st.session_state.get("rfo_s33_tab") in (1, 2, 3, 4, 5, 6) else 0  # office8-B; office11: +4 persona sheets
            _rfo_sheets = [(T(_en, _mm), _rfo_ct == _ti, _rfo_set_tab, ("rfo_s33_tab", _ti, page))
                           for _ti, (_en, _mm) in enumerate([("Codebook", "Codebook"), ("Quotes", "Quote များ"), ("Personas", "Persona များ"),
                                                     ("Setup", "Setup"), ("Speakers", "Speaker များ"),
                                                     ("Tags", "Tag များ"), ("Matrix", "Matrix")])]
    elif _stage_no == 2:
        # office6: the sheet tabs are the only section control now (the page's "Section" radio is hidden):
        # first the ways this sub-step offers, then the open page's other sections, so nothing is unreachable.
        _rfo_ways = _s2_ways(_rfo_cur_i)
        _rfo_seen = set()
        for _pid, _tab, _wlen, _wlmm in _rfo_s2_sheet_defs(_rfo_cur_i, _rfo_ways):  # office8-A2
            if _pid == "Research Design":
                _rfo_ct = st.session_state.get("rd_tab_request", st.session_state.get("rd_tab_radio", 0))
            else:
                _rfo_ct = st.session_state.get("fw_tab_request", st.session_state.get("fw_tab_radio", 0))
            _rfo_seen.add((_pid, _tab))
            _rfo_sheets.append((T(_wlen, _wlmm), page == _pid and _rfo_ct == _tab, _rfo_go_way2,
                                (_rfo_cur_i, _pid, _tab)))
        if False and page in ("Research Design", "Fieldworks"):  # office8-A2: no tab of another sub-step
            _rfo_rk = "rd_tab" if page == "Research Design" else "fw_tab"
            _rfo_ct = st.session_state.get(_rfo_rk + "_request", st.session_state.get(_rfo_rk + "_radio", 0))
            for _ti, (_en, _mm) in enumerate(_RFO_RD_TABS if page == "Research Design" else _RFO_FW_TABS):
                if (page, _ti) not in _rfo_seen:
                    _rfo_sheets.append((T(_en, _mm), _rfo_ct == _ti, _rfo_set_tab, (_rfo_rk + "_request", _ti)))
    elif page == "Proposal & Quotation":
        # office6: 1.2's four sections were st.tabs inside the page; now sheet tabs
        _rfo_ct = st.session_state.get("rfo_p12_tab", 0)
        _rfo_sheets = [(T(_en, _mm), _rfo_ct == _ti, _rfo_set_tab, ("rfo_p12_tab", _ti, page))
                       for _ti, (_en, _mm) in enumerate(_RFO_P12_TABS)]
    _rfo_summary = [(T("Status", "အခြေအနေ"), _rfo_st[0])]
    if _rfo_sum_en:
        _rfo_summary.append((T("Saved so far", "သိမ်းပြီးသား"), T(_rfo_sum_en, _rfo_sum_mm)))
    if _rfo_next_sid:
        _rfo_summary.append((T("Next step", "နောက်တစ်ဆင့်"),
                             f"{_rfo_next_sid} " + _rfo_nm(_rfo_next_sid)))
    # office6: "Overall progress" row not drawn here — the formula line and the status bar already show N / 10
    _rfo_stage_nm = _ui_stage_display(_stage_no, short=True)
    _rfo_status_left = f"{_rfo_cur_sid} {_rfo_cur_nm}"
    _rfo_frame = rfo.frame_begin(
        crumb=f"{_stage_no} · {_rfo_stage_nm} › {_rfo_cur_sid} {_rfo_cur_nm} · {current_project()}",
        title=f"{_rfo_cur_sid} {_rfo_cur_nm}" + (f" — {page_label(page)}" if len(_rfo_sheets) > 1 and _stage_no == 3 else ""),
        desc=_rfo_what, status=_rfo_st, summary=_rfo_summary, sheets=_rfo_sheets)
else:
    _rfo_home_groups = [
        {"label": "Project", "tools": [
            {"id": "dash", "label": "Dashboard", "icon": ":material/home:", "on_click": _rfo_goto,
             "args": ("Dashboard",), "on": page == "Dashboard"},
            {"id": "new", "label": T("New project", "Project အသစ်"), "icon": ":material/add_circle:",
             "on_click": _rfo_goto, "args": ("New Project",), "on": page == "New Project"}]},
        {"label": T("Stages", "အဆင့်များ"), "tools": [
            {"id": f"st{_n}", "label": f"{_n} · " + _ui_stage_display(_n, short=True),
             "icon": {1: ":material/description:", 2: ":material/groups:", 3: ":material/bar_chart:"}[_n],
             "on_click": _rfo_goto, "args": (st.session_state.get(f"stage_last_{_n}", _STAGE_HOME[_n]),)}
            for _n in (1, 2, 3)]},
    ]
    if _rfo_first_open:
        _rfo_home_groups.append({"label": T("Go to", "သွားရန်"), "tools": [
            {"id": "cont", "label": T("Continue", "ဆက်လုပ်ရန်") + f" {_rfo_first_open}", "icon": ":material/arrow_forward:",
             "on_click": _rfo_open_substep, "args": (_rfo_first_open,), "go": True}]})
    with _rfo_ribslot:
        rfo.shell_ribbon(_rfo_home_groups)
        rfo.shell_formula("Home" if page == "Dashboard" else "·",
                          T("New project", "Project အသစ်") if page == "New Project" else str(page_label(page)),
                          _rfo_n_txt)
    if page != "Dashboard":
        _rfo_frame = rfo.frame_begin(
            crumb=current_project(),
            title=T("New project", "Project အသစ်") if page == "New Project" else str(page_label(page)),
            side=False)
# office-ui end

# office24: a template chosen in File > Templates is applied here — the
# ribbon/backstage above has already rendered this run, Drive sync is done,
# and no page body (or the DG editor widget) has been created yet.
_apply_template_choice()

if _stage_no == 2:
    # v4.11 (Phase 4): Stage 2 is a 3-sub-step accordion (script §3(ဂ)).
    # Rendered here, next to the Stage 3 one above.
    _render_s2_accordion()

if _stage_no == 3:
    # v4.10 (Phase 3): Stage 3 is a 5-sub-step accordion (script §3(ဂ)).
    # Rendered here, not in the stage header above: the accordion's
    # summaries read load_batch_queue(), defined in the Batch section
    # above — the header runs before those defs.
    _render_s3_accordion()

if page == "Dashboard":
    _projects = st.session_state.get("project_list", ["Default"])
    _transcripts = get_transcript_files()
    _reports = list(REPORTS_DIR.glob("*.pptx")) + list(REPORTS_DIR.glob("*.docx"))
    _audio = [f for f in AUDIO_DIR.glob("*") if f.is_file()]

    _stages = stage_status()
    _cur_step = next((i + 1 for i, _s in enumerate(_stages) if _stage_badge(_s)[1] != "done"), None)
    # office-ui start — Office dashboard; every number is computed from this project's own files.
    # office4: the project picker lives here now (top project/search row removed).
    _rfo_plist = [str(_p) for _p in projects]
    if len(_rfo_plist) > 1:
        def _rfo_pick_project():
            _t = st.session_state.get("rfo_open_project")
            if _t and _t != current_project():
                st.session_state["project_select_target"] = _t
        if st.session_state.get("rfo_open_project") not in _rfo_plist or "project_select_target" not in st.session_state:
            st.session_state["rfo_open_project"] = current_project() if current_project() in _rfo_plist else _rfo_plist[0]
        st.selectbox(T("Open project", "Project ဖွင့်ရန်"), _rfo_plist, key="rfo_open_project",
                     on_change=_rfo_pick_project)
    _resp_header, _resp_rows = read_responses()
    _rfo_subs = substep_status()
    _rfo_sum = rfo.progress_summary(_rfo_subs)
    _rfo_themes, _rfo_theme_files = cross_interview_themes()
    try:
        _rfo_coded = coded_quote_counts()  # office7: [] until the researcher saves codes
    except Exception:
        _rfo_coded = []
    try:  # office12: wording on the map only — how many saved quotes carry a code (Done rule unchanged)
        _rfo_cq_n = sum(1 for _q in ((load_coded_quotes()[0] or {}).get("quotes") or [])
                        if isinstance(_q, dict) and _q.get("codes"))
    except Exception:
        _rfo_cq_n = 0
    rfo.nav_resume_note(  # office8-A2
        set(_RF_ICONS), lambda _v: _rfo_open_substep(_v) if _v in _rfo_by_sid else _rfo_goto(_v),
        lambda _v: (f"{_v} " + _rfo_nm(_v)) if _v in _rfo_by_sid else page_label(_v))
    rfo.render_dashboard(
        current_project(), _rfo_subs,
        kpis=[
            (len(_resp_rows), T("Interviews done", "အင်တာဗျူး ပြီးစီးမှု")),
            (len(_transcripts), T("Transcripts ready", "Transcript အဆင်သင့်ဖြစ်မှု"), "gold"),
            (len(_reports), T("Reports ready", "Report အဆင်သင့်ဖြစ်မှု"), "blue"),
            (len(_audio), T("Audio files", "အသံဖိုင်"), "orange", "audio"),
        ],
        code_rows=(_rfo_coded or [(_t, sum(_c.values())) for _t, _c in _rfo_themes.items()]),
        file_rows=[{"time": _a[0], "file": _a[1], "what": _a[2], "status": (_a[3], "done")}
                   for _a in _rfo_recent_files(limit=6)],  # office8 (A1): + saved notes documents
        file_columns=[("file", T("File", "ဖိုင်")), ("what", T("Activity", "လုပ်ဆောင်ချက်")),
                      ("time", T("When", "အချိန်")), ("status", T("Status", "အခြေအနေ"))],
        file_status_col="status",
        stage_names={_n: _ui_stage_display(_n, short=True) for _n in (1, 2, 3)},
        on_open=_rfo_open_substep,
        note=f"{_storage_label} · v{APP_VERSION}",
        show_title=False,
        sub=T("Every number below is counted from this project's saved files.",
              "အောက်က ကိန်းဂဏန်းအားလုံး ဒီ project ရဲ့ သိမ်းထားတဲ့ ဖိုင်တွေကနေ ရေတွက်ထားတာပါ။"),
        code_title=(T("Coded quotes by code", "Code အလိုက် quote အရေအတွက်") if _rfo_coded
                    else T("Themes across interviews", "Theme အကျဉ်းချုပ်")),
        sub_notes=({"3.3": T(f"{_rfo_cq_n} quote(s) coded", f"Quote {_rfo_cq_n} ခု code တပ်ပြီး")} if _rfo_cq_n else None),
    )
    # office-ui end

    with st.container(key="rfo_old_stages"):  # office5: the project map above replaces these cards
        # v3.81: the card IS the button — no "Open stage" pill. Active stage
        # keeps its cyan border via this <style> (keyed by stage number).
        st.markdown(
            '<style>[class*="st-key-home_stage_' + str(_cur_step) + '"] button { border-color: var(--rfd-ink) !important; box-shadow: 0 0 0 1px var(--rfd-ink) !important; }</style>',
            unsafe_allow_html=True,
        )
        _stage_cols = st.columns(3)
        for _i, (_stage, _col) in enumerate(zip(_stages, _stage_cols)):
            _label, _desc, _started, _subs = _stage
            _status_text, _status_class = _stage_badge(_stage)
            _stage_no = _i + 1
            _stage_name = _label.split(" · ", 1)[1]
            with _col:
                if st.button(
                    f"{_stage_no:02d} · **{T(_stage_name, _STAGE_MM.get(_stage_name))}**  \n{_status_text.split(' ', 1)[-1]}",
                    key=f"home_stage_{_stage_no}", use_container_width=True,
                ):
                    st.session_state["page"] = _STAGE_HOME[_stage_no]
                    st.rerun()

    # office-merge (main v4.13, Phase 6): per-project customization — rename /
    # reorder / hide sub-steps, rename stages, add own note steps, reset.
    # Main draws these controls inside its accordions; the Office shell has
    # none, so the whole editor lives here.
    with st.expander(T("✎ Customize", "✎ စိတ်ကြိုက် ပြင်မယ်"),
                     expanded=bool(st.session_state.get("rf_customize"))):
        _render_customize_bar(None)
        if st.session_state.get("rf_customize"):
            for _n in (1, 2, 3):
                st.markdown(f"**{_n} · {_ui_stage_display(_n)}**")
                _render_ui_custom_row_list(_n, "uic_dash")

    # v3.96: hide a project from the app list (NOT a delete — Drive files
    # stay exactly as they are). Two clicks: Hide, then confirm.
    with st.expander(T("Manage projects", "Project များ စီမံခန့်ခွဲခြင်း")):
        st.caption(T("Hide a project from this app list. Its Drive files stay exactly as they are — nothing in Drive is changed. To see it again, create a project with the same name.",
                     "Project တစ်ခုကို app စာရင်းထဲက ဖျောက်မယ် — Drive ထဲက ဖိုင်တွေ အတိုင်းပဲ ကျန်မယ်, Drive မှာ ဘာမှ မပြင်ဘူး။ ပြန်မြင်ချင်ရင် ဒီနာမည်နဲ့ Project အသစ် ထပ်ဖွင့်ပါ။"))
        _manageable = [p for p in _projects if p != "Default"]
        if not _manageable:
            st.info(T("No other projects yet.", "တခြား Project မရှိသေးပါ။"))
        for _mp in _manageable:
            _mc1, _mc2 = st.columns([3, 1])
            with _mc1:
                st.write(_mp)
            with _mc2:
                if st.button(T("Hide", "ဖျောက်မယ်"), key=f"proj_hide_{_mp}"):
                    st.session_state["hide_project_target"] = _mp
                    st.rerun()
        _hide_target = st.session_state.get("hide_project_target")
        if _hide_target in _manageable:
            st.warning(T(f"Hide **{_hide_target}** from the app list? Its Drive files stay exactly as they are.",
                         f"**{_hide_target}** ကို app စာရင်းထဲက ဖျောက်မလား — Drive ထဲက ဖိုင်တွေ အတိုင်းပဲ ကျန်မယ်။"))
            _hc1, _hc2 = st.columns(2)
            if _hc1.button(T("Yes, hide it", "သေချာ ဖျောက်မယ်"), key="proj_hide_confirm", type="primary"):
                _ok, _msg = hide_project(_hide_target)
                st.session_state.pop("hide_project_target", None)
                if _ok:
                    if _hide_target in st.session_state.get("project_list", []):
                        st.session_state["project_list"].remove(_hide_target)
                    if current_project() == _hide_target:
                        st.session_state["active_project"] = "Default"
                        st.session_state["drive_synced"] = False
                        _clear_project_editor_state()
                        _update_ui_prefs(active_project="Default")
                    _flash(_msg)
                else:
                    _flash(_msg, kind="error")
                st.rerun()
            if _hc2.button(T("Cancel", "မဖျောက်တော့ဘူး"), key="proj_hide_cancel"):
                st.session_state.pop("hide_project_target", None)
                st.rerun()

    # office25: Team (item 22) — who works on this project. Rendered here
    # (app.py Dashboard body) so it can be proven on Office Test; the
    # rf_office.py menu entry can replace this expander once proven —
    # never render both (fixed widget keys in rf_team would clash).
    if rfteam is not None:
        with st.expander(T("Team", "အဖွဲ့")):
            _render_team_section()

    with st.expander(T("How it works", "ဘယ်လိုအလုပ်လုပ်လဲ။")):
        # v4.16: the 3-stage flow with the 10 sub-steps — the old 5-stage
        # list is gone. Step names come from substep_status(), the same
        # source as the stage bar and the accordions, so both languages
        # always match the UI.
        _hiw_subs = substep_status()
        _hiw_lines = []
        for _n in (1, 2, 3):
            _lo, _hi = _SUBSTEP_STAGE[_n]
            _names = " → ".join(f"{_i} {T(_e, _m)}" for _i, _e, _m, _d in _hiw_subs[_lo:_hi])
            _hiw_lines.append(f"**{_n} · {_ui_stage_display(_n)}** — {_names}")
        st.markdown("  \n".join(_hiw_lines))

    with st.expander(T("Activity & tools", "လုပ်ဆောင်ချက် & tools။"), key="home_tools_box"):
        _activity_tab, _backup_tab, _system_tab = st.tabs([
            T("Recent activity", "နောက်ဆုံးလုပ်ဆောင်ချက်များ"),
            T("Backup & restore", "Backup နဲ့ Restore"),
            T("System status", "စနစ်အခြေအနေ"),
        ], key="home_tools_tabs")
        with _activity_tab:
            _act = recent_activity()
            if _act:
                _rows = "".join(
                    f"<tr><td>{html.escape(_t)}</td><td title=\"{html.escape(_f, quote=True)}\">{html.escape(_f)}</td><td>{html.escape(_a)}</td>"
                    f'<td><span class="rf-badge">{html.escape(_s)}</span></td></tr>'
                    for _t, _f, _a, _s in _act
                )
                st.markdown(
                    '<div class="rf-table-wrap"><table class="rf-table"><tr><th>' + T("Date &amp; Time", "ရက်စွဲနဲ့ အချိန်") + '</th><th>'
                    + T("File / Project", "ဖိုင် / Project") + "</th><th>" + T("Activity", "လုပ်ဆောင်ချက်")
                    + "</th><th>" + T("Status", "အခြေအနေ") + "</th></tr>" + _rows + "</table></div>",
                    unsafe_allow_html=True,
                )
            else:
                st.info(T("No activity recorded yet.", "လုပ်ဆောင်ချက် မှတ်တမ်း မရှိသေးပါ။"))
        with _backup_tab:
            _b1, _b2 = st.columns(2)
            with _b1:
                st.write(T("Save a ZIP copy.", "ZIP copy သိမ်းပါ။"))
                if st.button(T("Create backup ZIP", "Backup ZIP လုပ်မယ်"), key="create_backup"):
                    with st.spinner(T("Creating backup ZIP...", "Backup ZIP လုပ်နေပါတယ်...")):
                        _bname, _bdata = build_backup_zip()
                        st.session_state["backup_zip"] = (_bname, _bdata)
                if "backup_zip" in st.session_state:
                    _bname, _bdata = st.session_state["backup_zip"]
                    st.download_button(T("Download backup", "Backup ဒေါင်းလုတ်"), data=_bdata, file_name=_bname,
                                       mime="application/zip", key="download_backup")
                    st.caption(f"{_bname} — {len(_bdata) / 1024 / 1024:.1f} MB")
            with _b2:
                st.write(T("Restore from a ZIP.", "ZIP ကနေ Restore လုပ်ပါ။"))
                st.caption(T("Existing files are backed up before replacement.", "အစားမထိုးခင် ရှိပြီးသားဖိုင်တွေကို Backup ယူမယ်။"))
                _up = st.file_uploader(T("Choose a backup ZIP", "Backup ZIP ရွေးပါ"), type=["zip"], key="restore_upload")
                if _up is not None:
                    _rdata = _up.getvalue()
                    _rman, _rerr = read_backup_manifest(_rdata)
                    if _rerr:
                        st.error(_rerr)
                    elif _rman.get("project", "Default") != current_project():
                        _bproj = _rman.get("project", "Default")
                        st.warning(T(f"This backup is from **{_bproj}**. Restore it into **{current_project()}**?", f"ဒီ Backup က **{_bproj}** Project ကပါ။ **{current_project()}** ထဲ Restore လုပ်မလား။"))
                        if st.button(T("Restore anyway", "ဆက်ပြီး Restore လုပ်မယ်"), key="confirm_restore"):
                            with st.spinner(T("Restoring...", "Restore လုပ်နေပါတယ်...")):
                                _restore_report(restore_backup_zip(_rdata, force=True))
                    elif st.button(T("Restore backup", "Backup ပြန်ထည့်မယ်"), key="do_restore"):
                        with st.spinner(T("Restoring...", "Restore လုပ်နေပါတယ်...")):
                            _restore_report(restore_backup_zip(_rdata))
        with _system_tab:
            _drive_st = (T("Connected (OAuth)", "ချိတ်ဆက်ထားသည် (OAuth)") if DRIVE_AUTH == "oauth"
                         else T("Connected", "ချိတ်ဆက်ထားသည်") if DRIVE_AUTH == "service"
                         else T("Local only", "Local သာ"))
            _gem_st = (T("Ready", "အဆင်သင့်") if get_gemini_client() is not None
                       else T("No API key", "API key မရှိပါ"))
            st.caption(f"**{T('Google Drive', 'Google Drive')}** — {_drive_st}")
            st.caption(f"**{T('Gemini AI', 'Gemini AI')}** — {_gem_st}")
            st.caption(f"**{T('Local storage', 'Local storage')}** — {T('Healthy', 'ပုံမှန်')}")
            st.caption(f"**{T('Backup', 'Backup')}** — {T('On demand', 'လိုအပ်သလို')}")
            st.caption(T("No Gemini quota used.", "Gemini quota မသုံးပါ။"))
            if st.button(T("Run system check", "စနစ်စစ်မယ်"), key="run_system_check"):
                with st.spinner(T("Checking...", "စစ်ဆေးနေသည်...")):
                    st.session_state["sys_check"] = run_system_check()
            for _ok, _lab, _det in st.session_state.get("sys_check", []):
                _icon = "✓" if _ok else ("!" if _ok is None else "✗")
                st.write(f"{_icon} **{_lab}** — {_det}")

elif page == "FGD Path":
    # v4.10 (Phase 3): FGD Path is out of the menu — the page id is kept
    # (old links still resolve) but every visit redirects to Stage 3,
    # whose accordion is the FGD Path's guided pattern.
    st.session_state["page"] = st.session_state.get("stage_last_3", _STAGE_HOME[3])
    st.rerun()

elif page == "New Project":
    # v3.21: the ONE place to create a project. Reached only from the sidebar
    # "+ New project" button (or the Dashboard hero button) — no sidebar
    # expander, no duplicate form on the Client Brief page.
    st.title(T("New Project", "Project အသစ်"))
    st.caption(T("One project = one container: brief, design, fieldwork, "
                 "cleansing, analysis and reports, saved per project to Drive + local.",
                 "Project တစ်ခုက container တစ်ခု: brief, ဒီဇိုင်း, ကွင်းဆင်း, သန့်စင်, "
                 "ခွဲခြမ်းစိတ်ဖြာမှုနဲ့ report — Drive + local မှာ project အလိုက် သိမ်းတယ်။"))
    _np_name = st.text_input(T("Project name", "Project နာမည်"), key="np_name")
    _np_desc = st.text_area(T("Description", "ဖော်ပြချက်"), height=80, key="np_desc")
    _np_members = st.text_input(T("Add members (names, comma-separated)", "အဖွဲ့ဝင် ထည့်ပါ (နာမည်များ, ကော်မာနဲ့ ခြားပါ)"), key="np_members")
    _np_c1, _np_c2 = st.columns(2)
    if _np_c1.button(T("Create project", "Project ဖွင့်"), key="np_create", type="primary"):
        _created = ensure_project(_np_name)
        if _created and not can_open_project(_created):
            # v3.98: the typed name already exists as someone else's project
            # (legacy or another user's) — refuse plainly, do not open it.
            st.warning(T(f"A project named '{_created}' already exists and belongs to someone else. Please choose a different name.",
                         f"'{_created}' ဆိုတဲ့ Project က ရှိနှင့်ပြီးပြီး တခြားသူရဲ့ Project ဖြစ်နေပါတယ် — နာမည် အသစ် ရွေးပါ။"))
        elif _created:
            st.session_state["active_project"] = _created
            if _created not in st.session_state["project_list"]:
                st.session_state["project_list"].append(_created)
            refresh_project_dirs(_created)
            if _np_desc.strip() or _np_members.strip():
                store_write_text("notes", "project.json", json.dumps({
                    "name": _created,
                    "description": _np_desc.strip(),
                    "members": [m.strip() for m in _np_members.split(",") if m.strip()],
                }, ensure_ascii=False, indent=2))
            # v3.29: clear the old project's editor state, remember this
            # project across reloads, and confirm (a plain st.success here
            # would be wiped by the rerun below).
            _clear_project_editor_state()
            _update_ui_prefs(active_project=_created)
            _flash(T(f"Project created: {_created}.", f"Project ဖွင့်ပြီးပြီ: {_created}။"))
            st.session_state["project_select_target"] = _created
            st.session_state["page"] = "Client Brief"
            st.rerun()
        else:
            st.warning(T("Please type a valid project name.", "Project နာမည် မှန်မှန်ရိုက်ပါ။"))
    if _np_c2.button(T("← Back to Dashboard", "← Dashboard ကို ပြန်သွားမယ်"), key="np_back"):
        st.session_state["page"] = "Dashboard"
        st.rerun()

elif page == "Client Brief":
    # Stage 1 / Step 1: client intake and brief only. Approval is recorded
    # after proposal and quotation on the next Stage 1 step.
    st.title(T("Client Brief", "Client Brief"))
    _brief = load_brief()
    _appr = _brief.get("approval", "Draft")
    st.caption(T("Client request + research brief.", "Client လိုအပ်ချက် + brief။"))
    # v3.59 (Prompt 2): completeness indicator + summary view.
    # v3.76: "Questions to resolve" list removed per Ko Soe ("ဒါမသုံးဘူး ဖြုတ်လို့မရဘူး
    # လား") — the form below already shows every field; the list only repeated it.
    # Nothing is invented — missing fields stay missing.
    _bf_done, _bf_total, _bf_missing = brief_completeness(_brief)
    _bf_pct = int(round(100 * _bf_done / _bf_total)) if _bf_total else 0
    st.subheader(T("Brief summary", "Brief အကျဉ်းချုပ်"))
    if not _brief:
        st.info(T("No brief saved yet. Fill in the form below and save a draft.",
                  "Brief မသိမ်းရသေးပါ။ အောက်က form ဖြည့်ပြီး draft သိမ်းပါ။"))
    st.caption(T(f"Completeness: {_bf_done} of {_bf_total} required fields filled ({_bf_pct}%).",
                f"ပြည့်စုံမှု: မဖြစ်မနေ ဖြည့်ရမယ့် {_bf_total} ခုမှာ {_bf_done} ခု ဖြည့်ပြီး ({_bf_pct}%)။"))
    st.progress(_bf_pct)
    if _brief:
        _bf_rows = []
        for _fk, _fl_en, _fl_mm in [
            ("client_name", "Client name", "Client နာမည်"),
            ("client_contact", "Contact person", "ဆက်သွယ်ရမည့်သူ"),
            ("client_email", "Contact email", "ဆက်သွယ်ရန် email"),
            ("project_code", "Project code", "Project code"),
            ("industry", "Industry", "Industry"),
            ("background", "Background", "နောက်ခံ"),
            ("objectives", "Objectives", "ရည်ရွယ်ချက်များ"),
            ("research_questions", "Research questions", "Research question များ"),
            ("target_audience", "Target audience", "ပစ်မှတ်အုပ်စု"),
            ("geographic_coverage", "Geographic coverage", "ဒေသ"),
            ("methodology", "Methodology", "Methodology"),
            ("sample_size", "Sample size", "Sample size"),
            ("client_need", "Need & outcome", "လိုအပ်ချက် & ရလဒ်"),
            ("scope", "Scope", "Scope"),
            ("timeline_start", "Start date", "စမည့်ရက်"),
            ("timeline_end", "End date", "ပြီးမည့်ရက်"),
            ("deliverables", "Deliverables", "ထုတ်ပေးမည့်အရာများ"),
            ("requirements", "Client requirements", "Client လိုအပ်ချက်များ"),
            ("notes", "Notes", "မှတ်စု"),
            ("discussion_guide", "Reference notes", "ကိုးကားမှတ်စု"),
        ]:
            _fv = _brief.get(_fk, "")
            if isinstance(_fv, (list, tuple)):
                _fv = ", ".join(str(x) for x in _fv)
            _fv = str(_fv or "").strip()
            if len(_fv) > 200:
                _fv = _fv[:200].rstrip() + " …"
            _bf_rows.append({
                "Field": T(_fl_en, _fl_mm),
                "Value": _fv if _fv else T("— not filled yet —", "— မဖြည့်ရသေးပါ —"),
            })
        st.dataframe(pd.DataFrame(_bf_rows), use_container_width=True, hide_index=True)
    st.divider()
    # v3.95: paste a brief, let AI fill the form (automation step 1). The
    # fill button sits OUTSIDE the form below, so the click runs before the
    # form widgets are drawn and the filled values land in the inputs.
    st.subheader(T("Fill from a pasted brief", "Brief ကူးထည့်ပြီး ဖြည့်မယ်"))
    st.caption(T("Paste the client brief, proposal or email. AI fills the form from that text only — it never invents a value. Review and edit below, then save as usual.",
                 "Client brief / proposal / email စာသား ကူးထည့်ပါ။ AI က အဲဒီစာသားထဲက အချက်အလက်နဲ့ပဲ form ဖြည့်ပေးမယ် — မရှိတာကို မထွင်ဘူး။ အောက်မှာ စစ်ပြီး ပြင်လို့ရတယ်၊ ပြီးမှ ပုံမှန် သိမ်းပါ။"))
    st.text_area(T("Brief text", "Brief စာသား"),
                 value=st.session_state.get("brief_paste_text", ""), height=150,
                 key="brief_paste_text",
                 help=T("Paste the client brief, proposal or email text here.",
                        "Client brief / proposal / email စာသား ဒီမှာ ကူးထည့်ပါ။"))
    if st.button(T("Fill with AI", "AI နဲ့ ဖြည့်မယ်"), key="brief_ai_fill_btn") or rfo.act_take("brief_ai_fill_btn"):
        _paste_text = st.session_state.get("brief_paste_text", "")
        if not str(_paste_text or "").strip():
            st.warning(T("Paste some brief text first.", "Brief စာသား အရင် ကူးထည့်ပါ။"))
        else:
            with st.spinner(T("AI is reading the brief… (up to a few minutes)", "AI က brief ကို ဖတ်နေပါတယ်… (မိနစ်အနည်းငယ် ကြာနိုင်)")):
                _filled, _empty, _fill_err = brief_ai_fill(_paste_text)
            if _fill_err:
                st.error(_fill_err)
            else:
                for _fk, _fv in _filled.items():
                    st.session_state[_BRIEF_WIDGET_KEYS[_fk]] = _fv
                st.session_state["brief_ai_fill_report"] = (_filled, _empty)
                st.rerun()
    _fill_report = st.session_state.get("brief_ai_fill_report")
    if _fill_report:
        _rf_filled, _rf_empty = _fill_report
        if _rf_filled:
            st.success(T("AI filled: ", "AI ဖြည့်ပေးလိုက်တာ: ") + ", ".join(
                T(*_BRIEF_FIELD_LABELS[k]) for k in _rf_filled))
        if _rf_empty:
            st.caption(T("Not in the pasted text — left empty: ", "စာသားထဲမှာ မပါလို့ မဖြည့်ထားဘူး: ") + ", ".join(
                T(*_BRIEF_FIELD_LABELS[k]) for k in _rf_empty))
    st.divider()
    with st.form("brief_form"):
        st.subheader(T("Client info", "Client info"))
        _bc1, _bc2 = st.columns(2)
        _client_name = _bc1.text_input(T("Client name", "Client နာမည်"), value=_brief.get("client_name", ""), key="brief_client_name")
        _client_contact = _bc2.text_input(T("Contact person", "ဆက်သွယ်ရမည့်သူ"), value=_brief.get("client_contact", ""), key="brief_client_contact")
        _client_email = st.text_input(T("Contact email", "ဆက်သွယ်ရန် email"), value=_brief.get("client_email", ""), key="brief_client_email")
        _industry = st.text_input(T("Industry", "Industry"), value=_brief.get("industry", ""), key="brief_industry")
        st.subheader(T("Project info", "Project info"))
        _bp1, _bp2 = st.columns(2)
        _project_code = _bp1.text_input(T("Project code (optional)", "Project code (မဖြစ်မနေ မဟုတ်)"), value=_brief.get("project_code", ""), key="brief_project_code")
        _background = st.text_area(T("Background", "နောက်ခံ"), value=_brief.get("background", ""), height=100, key="brief_background")
        st.subheader(T("Objectives", "ရည်ရွယ်ချက်များ"))
        _objectives = st.text_area(T("Objectives*", "ရည်ရွယ်ချက်*"), value=_brief.get("objectives", ""), height=100, key="brief_objectives")
        _research_questions = st.text_area(T("Research questions", "Research question များ"), value=_brief.get("research_questions", ""), height=100, key="brief_research_questions")
        st.subheader(T("Target audience", "ပစ်မှတ်အုပ်စု"))
        _audience = st.text_area(T("Respondents*", "မေးမယ့်သူများ*"), value=_brief.get("target_audience", ""), height=80, key="brief_target_audience")
        _geo = st.text_input(T("Geographic coverage", "ဒေသ"), value=_brief.get("geographic_coverage", ""), key="brief_geographic_coverage")
        st.subheader(T("Scope", "Scope"))
        _scope = st.text_area(T("In scope / out of scope", "ပါတာ / မပါဘူး"), value=_brief.get("scope", ""), height=80, key="brief_scope")
        st.subheader(T("Methodology and sample size", "Methodology နဲ့ Sample size"))
        _methodology = st.text_area(T("Proposed methodology*", "အဆိုပြုတဲ့ methodology*"), value=_brief.get("methodology", ""), height=80, key="brief_methodology")
        _sample_size = st.text_input(T("Expected sample size", "မျှော်လင့်တဲ့ sample size"), value=_brief.get("sample_size", ""), key="brief_sample_size")
        st.subheader(T("Need & outcome", "လိုအပ်ချက် & ရလဒ်"))
        _client_need = st.text_area(T("Need & outcome", "လိုအပ်ချက် & ရလဒ်"), value=_brief.get("client_need", ""), height=100, key="brief_client_need")
        st.subheader(T("Timeline", "အချိန်ဇယား"))
        # v3.72: how-to-write caption removed per Ko Soe — no instruction text
        # in the Brief form; the dates are plain text fields (YYYY-MM-DD).
        _bt1, _bt2 = st.columns(2)
        _start = _bt1.text_input(T("Start date", "စမည့်ရက်"), value=_brief.get("timeline_start", ""), key="brief_start")
        _end = _bt2.text_input(T("End date", "ပြီးမည့်ရက်"), value=_brief.get("timeline_end", ""), key="brief_end")
        st.subheader(T("Deliverables", "ထုတ်ပေးမည့်အရာများ"))
        _delivs = st.multiselect(T("Deliverables", "ထုတ်ပေးမည့်အရာများ"), BRIEF_DELIVERABLES, default=[d for d in _brief.get("deliverables", []) if d in BRIEF_DELIVERABLES], key="brief_deliverables")
        st.subheader(T("Requirements and notes", "လိုအပ်ချက်များနဲ့ မှတ်စု"))
        _requirements = st.text_area(T("Client requirements (optional)", "Client လိုအပ်ချက်များ (မဖြစ်မနေ မဟုတ်)"), value=_brief.get("requirements", ""), height=80, key="brief_requirements")
        _notes = st.text_area(T("Notes (optional)", "မှတ်စု (မဖြစ်မနေ မဟုတ်)"), value=_brief.get("notes", ""), height=80, key="brief_notes")
        st.subheader(T("Client guide / notes", "Client guide / မှတ်စု။"))
        _dg = st.text_area(T("Reference only — Discussion Guide is drafted in Research Design", "ကိုးကားရန်သာ — Discussion Guide က Research Design မှာ ရေးမယ်"), value=_brief.get("discussion_guide", ""), height=120, key="brief_dg")
        if st.form_submit_button(T("Save brief", "Brief သိမ်းမယ်"), type="primary"):
            _data = {
                "client_name": _client_name.strip(), "client_contact": _client_contact.strip(),
                "client_email": _client_email.strip(), "project_code": _project_code.strip(),
                "industry": _industry.strip(),
                "background": _background.strip(), "objectives": _objectives.strip(),
                "research_questions": _research_questions.strip(),
                "target_audience": _audience.strip(),
                "geographic_coverage": _geo.strip(), "scope": _scope.strip(),
                "methodology": _methodology.strip(), "sample_size": _sample_size.strip(),
                "client_need": _client_need.strip(),
                "timeline_start": _start.strip(), "timeline_end": _end.strip(),
                "deliverables": list(_delivs),
                "requirements": _requirements.strip(), "notes": _notes.strip(),
                "discussion_guide": _dg.strip(),
                "approval": _appr,
            }
            st.session_state.pop("brief_ai_fill_report", None)  # v3.95: fill report served its purpose
            save_brief(_data)
            _flash(T("Brief saved.", "Brief သိမ်းပြီးပြီ။"))
            st.rerun()

elif page == "Proposal & Quotation":
    # Stage 1 / Step 2: agree the research approach, sample and fieldwork plan,
    # prepare proposal/quotation, then record the client's approval.
    st.title(T("Proposal & Quotation", "Proposal နဲ့ Quotation"))
    _render_template_checklist("proposal")  # office24
    _brief = load_brief()
    _design = load_design()
    _quote = load_quotation()
    _has_brief = bool(_brief)
    if not _has_brief:
        st.warning(T("Save the Client Brief first. Proposal details use that brief as their source.",
                     "Proposal အချက်အလက်တွေ Brief ကို အခြေခံတာကြောင့် Client Brief ကို အရင်သိမ်းပါ။"))

    _plan_saved = bool(_design.get("approach") in DESIGN_APPROACHES and _design.get("methods"))
    _proposal_saved = (NOTES_DIR / "proposal.docx").exists()
    _quotation_saved = bool(_quotation_versions())
    _approval_status = _brief.get("approval", "Draft")
    _progress_cols = st.columns(4)
    _progress_cols[0].metric(T("Research plan", "သုတေသနအစီအစဉ်"), T("Saved", "သိမ်းပြီး") if _plan_saved else T("Not saved", "မသိမ်းရသေး"))
    _progress_cols[1].metric(T("Proposal", "Proposal"), T("Ready", "ရှိပြီး") if _proposal_saved else T("Not ready", "မရှိသေး"))
    _progress_cols[2].metric(T("Quotation", "Quotation"), T("Saved", "သိမ်းပြီး") if _quotation_saved else T("Not saved", "မသိမ်းရသေး"))
    _progress_cols[3].metric(T("Client approval", "Client အတည်ပြုချက်"), T(_approval_status, _approval_status))
    st.caption(T("Work from left to right: agree the plan, prepare the proposal, enter costs, then record the client's decision.",
                 "ဘယ်မှညာသို့ အစဉ်လိုက်လုပ်ပါ — Plan သဘောတူ၊ Proposal ပြင်ဆင်၊ ကုန်ကျစရိတ်ဖြည့်၊ ပြီးမှ Client ဆုံးဖြတ်ချက် မှတ်ပါ။"))
    # office6: the four sections are chosen by the bottom sheet tabs (rfo_p12_tab); every body still runs, like st.tabs
    _plan_tab, _proposal_tab, _quotation_tab, _approval_tab = rfo.sheet_panels(
        4, st.session_state.get("rfo_p12_tab", 0), key="rfo_p12")
    with _plan_tab:
        st.subheader(T("Agreed research approach", "သဘောတူမယ့် သုတေသနနည်းလမ်း"))
        _approach_idx = DESIGN_APPROACHES.index(_design.get("approach")) if _design.get("approach") in DESIGN_APPROACHES else None
        _approach = st.radio(T("Research approach", "သုတေသန approach"), DESIGN_APPROACHES, index=_approach_idx, key="design_approach")
        _methods = st.multiselect(T("Method", "Method"), DESIGN_METHODS, default=[m for m in _design.get("methods", []) if m in DESIGN_METHODS], key="design_methods")
        if _approach == "Qualitative" and "Survey" in _methods:
            st.warning(T("Qualitative with a survey is unusual — a survey is usually Quantitative or Mixed.", "Qualitative နဲ့ Survey တွဲတာ မများဘူး — Survey က Quantitative ဒါမှမဟုတ် Mixed မှာ ပိုများတယ်။"))
        if _approach == "Quantitative" and ("IDI" in _methods or "FGD" in _methods):
            st.warning(T("Quantitative with IDI / FGD is unusual — interviews and groups are usually Qualitative or Mixed.", "Quantitative နဲ့ IDI / FGD တွဲတာ မများဘူး — IDI / FGD က Qualitative ဒါမှမဟုတ် Mixed မှာ ပိုများတယ်။"))
        if _approach and _approach != "Mixed" and len(_methods) > 1:
            st.info(T("More than one method — consider Mixed.", "Method တစ်ခုထက်ပိုရင် Mixed စဉ်းစားကြည့်ပါ။"))
        _rationale = st.text_area(T("Why this method?", "ဘာလို့ ဒီ method ရွေးတာလဲ။"), value=_design.get("rationale", ""), height=80, key="design_rationale")
        _goal_default = _design.get("goal", "") or _brief.get("objectives", "")
        _goal = st.text_area(T("Research goal", "သုတေသန ရည်ရွယ်ချက်"), value=_goal_default, height=80, key="design_goal")
        _target_default = _design.get("target", "") or _brief.get("target_audience", "")
        _target = st.text_area(T("Target", "Target"), value=_target_default, height=80, key="design_target")
        if st.button(T("Save proposal basis", "Proposal အခြေခံအချက်အလက် သိမ်းမယ်"), key="design_save_method", type="primary"):
            _design.update({"approach": _approach or "", "methods": list(_methods),
                            "rationale": _rationale.strip(), "goal": _goal.strip(),
                            "target": _target.strip(), "target_audience": _brief.get("target_audience", "")})
            save_design(_design)
            _flash(T("Proposal basis saved.", "Proposal အခြေခံအချက်အလက် သိမ်းပြီးပြီ။"))
            st.rerun()

        st.divider()
        st.subheader(T("Agreed sample and fieldwork plan", "သဘောတူမယ့် Sample နဲ့ Fieldwork Plan"))
        if _has_brief:
            st.text_input(T("Target audience (from the brief)", "Target audience (Brief ကနေ)"), value=_brief.get("target_audience", ""), disabled=True, key="design_audience_ro")
        _sc1, _sc2, _sc3 = st.columns(3)
        _sample_size = _sc1.number_input(T("Sample size (total respondents)", "ဖြေဆိုသူ စုစုပေါင်း"), value=_ed_int(_design.get("sample_size"), 0), min_value=0, step=1, key="design_sample_size")
        _sessions = _sc2.number_input(T("Sessions (groups / interviews)", "Session အရေအတွက်"), value=_ed_int(_design.get("sessions_count"), 0), min_value=0, step=1, key="design_sessions")
        _pps = _sc3.number_input(T("Participants per session", "တစ် session မှာ ပါဝင်သူ"), value=_ed_int(_design.get("participants_per_session"), 0), min_value=0, step=1, key="design_pps")
        st.caption(T("0 means unset — empty is empty, never guessed.", "0 ဆိုတာ မသတ်မှတ်ရသေးဘူး — မရှိရင် မရှိဘူး၊ ခန့်မှန်းမထည့်ဘူး။"))
        _personas = _design.get("personas") or []
        _p_df = pd.DataFrame([{"Name": _ed_str(p.get("name")), "Description": _ed_str(p.get("description")), "Value framing": _ed_str(p.get("value_framing"))} for p in _personas if isinstance(p, dict)], columns=["Name", "Description", "Value framing"])
        _p_edited = st.data_editor(_p_df, num_rows="dynamic", use_container_width=True, key="design_personas")
        _quotas = _design.get("quotas") or []
        _qt_df = pd.DataFrame([{"Segment": _ed_str(q.get("segment")), "Share": _ed_str(q.get("share")), "Notes": _ed_str(q.get("notes"))} for q in _quotas if isinstance(q, dict)], columns=["Segment", "Share", "Notes"])
        _qt_edited = st.data_editor(_qt_df, num_rows="dynamic", use_container_width=True, key="design_quotas")
        _screening = st.text_area(T("Respondent eligibility / screening criteria", "ဖြေဆိုသူ ရွေးချယ်ရေး စံနှုန်း"), value=_design.get("screening_criteria", ""), height=80, key="design_screening")
        _recruitment = st.text_area(T("Recruitment criteria / notes", "Recruitment စံနှုန်း / မှတ်စု"), value=_design.get("recruitment_criteria", ""), height=80, key="design_recruitment")
        _new_personas = []
        for _r in _p_edited.to_dict("records"):
            _nm = _ed_str(_r.get("Name"))
            if _nm or _ed_str(_r.get("Description")) or _ed_str(_r.get("Value framing")):
                _new_personas.append({"name": _nm, "description": _ed_str(_r.get("Description")), "value_framing": _ed_str(_r.get("Value framing"))})
        _new_quotas = []
        for _r in _qt_edited.to_dict("records"):
            _sg = _ed_str(_r.get("Segment"))
            if _sg or _ed_str(_r.get("Share")) or _ed_str(_r.get("Notes")):
                _new_quotas.append({"segment": _sg, "share": _ed_str(_r.get("Share")), "notes": _ed_str(_r.get("Notes"))})
        if st.button(T("Save sample", "Sample သိမ်းမယ်"), key="design_save_sampling", type="primary"):
            _design.update({"sample_size": int(_sample_size), "sessions_count": int(_sessions),
                            "participants_per_session": int(_pps), "personas": _new_personas,
                            "quotas": _new_quotas, "screening_criteria": _screening.strip(),
                            "recruitment_criteria": _recruitment.strip(),
                            "target_audience": _brief.get("target_audience", "")})
            save_design(_design)
            _flash(T("Sample saved.", "Sample သိမ်းပြီးပြီ။"))
            st.rerun()

        _fw = _design.get("fieldwork_plan") or []
        _fw_cols = ["Session", "Group", "Method", "Date", "Time", "Seats", "Recruited", "Confirmed", "Moderator", "Moderator seat", "Venue"]
        _fw_rows = []
        for _i, _r in enumerate(_fw):
            if isinstance(_r, dict):
                _fw_rows.append({"Session": _ed_int(_r.get("session"), _i + 1), "Group": _ed_str(_r.get("group")),
                                 "Method": _ed_str(_r.get("method")), "Date": _ed_str(_r.get("date")),
                                 "Time": _ed_str(_r.get("time")), "Seats": _ed_int(_r.get("seats"), 0),
                                 "Recruited": _ed_int(_r.get("recruited"), 0), "Confirmed": _ed_int(_r.get("confirmed"), 0),
                                 "Moderator": _ed_str(_r.get("moderator")), "Moderator seat": _ed_str(_r.get("moderator_seat")),
                                 "Venue": _ed_str(_r.get("venue"))})
        _fw_edited = st.data_editor(pd.DataFrame(_fw_rows, columns=_fw_cols), num_rows="dynamic", use_container_width=True, key="fw_editor", column_config={
            **rfo.fit_columns({"Session": 84, "Group": 74, "Date": 82, "Time": 62, "Seats": 66, "Recruited": 92,
                               "Confirmed": 104, "Moderator": 102, "Moderator seat": 100, "Venue": 68},
                              labels={"Moderator seat": T("Mod. seat", "Mod. seat")}),
            "Method": st.column_config.SelectboxColumn(T("Method", "Method"), options=["", "IDI", "FGD", "Survey"], width=80),
        })
        st.caption(T("Dates are plain text (YYYY-MM-DD). Seats = respondents per session; Recruited covers no-shows.", "ရက်စွဲကို စာသားဖြင့်ထည့်ပါ (YYYY-MM-DD)။ Seats က session တစ်ခုစီအတွက် respondent အရေအတွက်၊ Recruited က မလာသူအစား ခေါ်ထားသူများပါ။"))
        if _fw:
            _plan_check_design = dict(_design)
            _plan_check_design.update({"approach": _approach or "", "methods": list(_methods)})
            _show_self_check_results(_fieldwork_self_check(_plan_check_design, _brief), "Fieldwork Plan checks", "Fieldwork Plan စစ်ဆေးမှု")
        if st.button(T("Save fieldwork plan", "Fieldwork Plan သိမ်းမယ်"), key="fw_save", type="primary"):
            _new_fw = []
            for _i, _r in enumerate(_fw_edited.to_dict("records")):
                _grp, _mth, _mod = _ed_str(_r.get("Group")), _ed_str(_r.get("Method")), _ed_str(_r.get("Moderator"))
                if not _grp and not _mth and not _mod and not _ed_str(_r.get("Date")) and not _ed_str(_r.get("Venue")):
                    continue
                _seat = _ed_str(_r.get("Moderator seat")) or ("Seat 1" if _mod else "")
                _new_fw.append({"session": _ed_int(_r.get("Session"), _i + 1), "group": _grp, "method": _mth,
                                "date": _ed_str(_r.get("Date")), "time": _ed_str(_r.get("Time")),
                                "seats": _ed_int(_r.get("Seats"), 0), "recruited": _ed_int(_r.get("Recruited"), 0),
                                "confirmed": _ed_int(_r.get("Confirmed"), 0), "moderator": _mod,
                                "moderator_seat": _seat, "venue": _ed_str(_r.get("Venue"))})
            _design["fieldwork_plan"] = _new_fw
            save_design(_design)
            _flash(T("Fieldwork plan saved.", "Fieldwork plan သိမ်းပြီးပြီ။"))
            st.rerun()

        _draft_design = dict(_design)
        _draft_design.update({"approach": _approach or "", "methods": list(_methods),
                              "rationale": _rationale.strip(), "goal": _goal.strip(), "target": _target.strip(),
                              "sample_size": int(_sample_size), "sessions_count": int(_sessions),
                              "participants_per_session": int(_pps), "personas": _new_personas, "quotas": _new_quotas,
                              "screening_criteria": _screening.strip(), "recruitment_criteria": _recruitment.strip(),
                              "target_audience": _brief.get("target_audience", "")})

    with _proposal_tab:
        st.subheader(T("Proposal draft", "Proposal မူကြမ်း"))
        st.caption(T("Save the research approach, sample and fieldwork plan in the first tab before generating. Review the proposal before sharing it; AI never fills in costs.", "Proposal မထုတ်ခင် ပထမ tab မှာ Research approach, Sample နဲ့ Fieldwork plan ကို အရင်သိမ်းပါ။ မျှဝေမပို့ခင် Proposal ကိုစစ်ပါ။ AI က ကုန်ကျစရိတ် မဖြည့်ပါ။"))
        _pblocks, _pmissing = proposal_build(_brief, _draft_design)
        if _pmissing:
            st.info(T("To draft a proposal, save first: " + " + ".join(_pmissing) + ".", "Proposal ရေးဖို့ အရင်သိမ်းပါ: " + " + ".join(_pmissing) + "။"))
        else:
            if st.button(T("Generate proposal (DOCX)", "Proposal (DOCX) ထုတ်မယ်"), key="proposal_generate", type="primary") or rfo.act_take("proposal_generate"):
                _design.update(_draft_design)
                save_design(_design)
                _pblocks, _ = proposal_build(_brief, _design)
                _prop_bytes = proposal_to_docx(_pblocks)
                _prop_path = store_write_bytes("notes", "proposal.docx", _prop_bytes)
                st.success(T(f"Proposal draft saved: {_prop_path.name} (costs left blank).", f"Proposal မူကြမ်း သိမ်းပြီးပြီ: {_prop_path.name} (ကုန်ကျစရိတ် ဗလာထားတယ်)။"))
                st.download_button("Download proposal (DOCX)", data=_prop_bytes, file_name=_prop_path.name,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            elif (NOTES_DIR / "proposal.docx").exists():
                st.download_button(T("Download saved proposal", "သိမ်းထားတဲ့ Proposal ဒေါင်းလုပ်ဆွဲမယ်"),
                                   data=(NOTES_DIR / "proposal.docx").read_bytes(), file_name="proposal.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    with _quotation_tab:
        st.subheader(T("Quotation — enter costs manually", "Quotation — ကုန်ကျစရိတ်ကို ကိုယ်တိုင်ဖြည့်ပါ"))
        st.caption(T("These values are user-entered only. No AI-generated prices or automatic estimates.",
                     "ဒီတန်ဖိုးတွေကို ကိုယ်တိုင်ဖြည့်ရမယ်။ AI က ဈေးနှုန်းမထုတ်ပေး၊ ခန့်မှန်းတွက်ချက်မှုလည်း မလုပ်ပါ။"))
        _quote_currency = st.text_input(T("Currency", "ငွေကြေးအမျိုးအစား"), value=_quote.get("currency", ""), key="quote_currency")
        _quote_items = _quote.get("items") if isinstance(_quote.get("items"), list) else []
        _quote_df = pd.DataFrame([{"Cost item": _ed_str(row.get("item")), "Amount (manual)": _ed_str(row.get("amount"))}
                                  for row in _quote_items if isinstance(row, dict)], columns=["Cost item", "Amount (manual)"])
        _quote_edited = st.data_editor(_quote_df, num_rows="dynamic", use_container_width=True, key="quote_items_editor")
        if st.button(T("Save quotation", "Quotation သိမ်းမယ်"), key="quote_save", type="primary") or rfo.act_take("quote_save"):
            _items = _quotation_items_from_rows(_quote_edited.to_dict("records"))
            if not _items:
                # office8 (A1): never write an empty quotation_vNN.json (no rerun, so this stays visible)
                st.warning(T("Nothing to save yet — add at least one cost line.",
                             "သိမ်းစရာ မရှိသေးဘူး — ကုန်ကျစရိတ် အနည်းဆုံး တစ်ကြောင်း ထည့်ပါ။"))
            else:
                _saved_quote = save_quotation({"currency": _quote_currency.strip(), "items": _items})
                _flash(T(f"Quotation saved as {_saved_quote.name}.", f"Quotation ကို {_saved_quote.name} အဖြစ် သိမ်းပြီးပြီ။"))
                st.rerun()

    with _approval_tab:
        st.subheader(T("Client approval", "Client အတည်ပြုချက်"))
        _approval_checks = st.columns(2)
        _approval_checks[0].metric(T("Proposal draft", "Proposal မူကြမ်း"),
                                   T("Ready", "အသင့်ဖြစ်ပြီ") if _proposal_saved else T("Required", "လိုအပ်နေသေးသည်"))
        _approval_checks[1].metric(T("Quotation", "Quotation"),
                                   T("Ready", "အသင့်ဖြစ်ပြီ") if _quotation_saved else T("Required", "လိုအပ်နေသေးသည်"))
        if _proposal_saved and _quotation_saved:
            st.success(T("Proposal and quotation are ready for the client's decision. Approved status unlocks Stage 2.",
                         "Proposal နဲ့ Quotation ကို Client ဆုံးဖြတ်ချက်အတွက် ပြင်ဆင်ပြီးပါပြီ။ Approved ဖြစ်မှ Stage 2 ကို စတင်နိုင်ပါမယ်။"))
        else:
            st.info(T("Prepare and save both the proposal and quotation before recording an approval. Stage 2 starts after approval.",
                      "အတည်ပြုချက် မမှတ်ခင် Proposal နဲ့ Quotation နှစ်ခုလုံးကို ပြင်ဆင်သိမ်းပါ။ Approved ဖြစ်မှ Stage 2 ကို စတင်နိုင်ပါမယ်။"))
        _appr = _brief.get("approval", "Draft")
        _approval = st.selectbox(T("Approval status", "အတည်ပြုမှု အခြေအနေ"), BRIEF_APPROVALS,
                                 index=BRIEF_APPROVALS.index(_appr) if _appr in BRIEF_APPROVALS else 0,
                                 key="brief_approval")
        if st.button(T("Save client approval", "Client အတည်ပြုချက် သိမ်းမယ်"), key="proposal_save_approval"):
            if _approval == "Approved" and not (_proposal_saved and _quotation_saved):
                st.error(T("Approval not saved. Save the proposal and quotation first.",
                            "အတည်ပြုချက်ကို မသိမ်းရသေးပါ။ Proposal နဲ့ Quotation ကို အရင်သိမ်းပါ။"))
            else:
                _brief["approval"] = _approval
                save_brief(_brief)
                _flash(T("Client approval status saved.", "Client အတည်ပြုချက် အခြေအနေ သိမ်းပြီးပြီ။"))
                st.rerun()

elif page == "Research Design":
    # Stage 2: build and review the Screener first, then the Discussion Guide.
    # Method, sampling and fieldwork plan are agreed in Stage 1.
    # v4.16: the old 5-stage name is gone — the heading follows the open
    # sub-step (2.1 Screener / 2.3 Discussion Guide). The radio value is
    # already in session state at this point (widget state applies before
    # the script runs); rd_tab_request covers the navigation run, when the
    # radio below has not popped it yet. Page id unchanged.
    _rd_open = st.session_state.get("rd_tab_request", st.session_state.get("rd_tab_radio", 0))
    _rd_is_dg = (_rd_open == 1)
    _rd_step = "Discussion Guide" if _rd_is_dg else "Screener"
    st.title(T(_rd_step, _rd_step))
    if not _rd_is_dg:  # office24: screener/survey starters live on 2.1; the guide is native dg_text
        _render_template_checklist("screener")
        _render_template_checklist("survey")
    _brief = load_brief()
    _design = load_design()
    _has_brief = bool(_brief)
    # v3.46: workflow gate (display only) — Stage 2 has not started
    # until the client approval recorded on the Brief is "Approved".
    # Nothing is blocked or locked; this only says the state plainly.
    if _brief.get("approval") != "Approved":
        st.warning(
            T(f"Client approval is pending — the {_rd_step} has not started yet. Record the client approval in Proposal & Quotation first.",
              f"Client အတည်ပြုချက် မရသေးဘူး — {_rd_step} မစရသေးဘူး။ အရင် Proposal & Quotation အဆင့်မှာ client အတည်ပြုချက် မှတ်ပါ။")
        )
    else:
        st.caption(T("Client approval recorded — Approved.", "Client အတည်ပြုချက် မှတ်ပြီးပြီ — Approved။"))
    _q_saved_summary = _design.get("questionnaire") or {}
    if isinstance(_q_saved_summary, list):
        _q_saved_summary = {"questions": _q_saved_summary}
    _saved_screener_ready = bool((_q_saved_summary.get("questions") or []) if isinstance(_q_saved_summary, dict) else False)
    _summary_items = [
        ("Screener", "Screener", _saved_screener_ready),
        ("Discussion Guide", "Discussion Guide", bool((_design.get("dg_text") or "").strip()) or list(_design.get("methods") or []) == ["Survey"]),
    ]
    # office6: this line repeated the section choice (now the bottom sheet tabs); not drawn
    st.caption(T("Create and review the Screener first. Draft the Discussion Guide after it.",
                 "Screener ကို အရင်ရေးပြီး စစ်ပါ။ ပြီးမှ Discussion Guide ကို ရေးပါ။"))
    # v4.11 (Phase 4): st.tabs cannot be set programmatically, so the two
    # sections are a radio instead — 2.1 opens Screener, 2.3 opens the
    # Discussion Guide, via rd_tab_request. Same bodies, same order.
    _rd_req = st.session_state.pop("rd_tab_request", None)
    if isinstance(_rd_req, int) and _rd_req in (0, 1):
        st.session_state["rd_tab_radio"] = _rd_req
    _rd_labels = [T("1 · Screener", "၁ · Screener"),
                  T("2 · Discussion Guide", "၂ · Discussion Guide")]
    _rd_tab = st.radio(T("Section", "အပိုင်း"), options=[0, 1],
                       format_func=lambda _i: _rd_labels[_i],
                       horizontal=True, key="rd_tab_radio")
    _methods = list(_design.get("methods") or [])
    _draft_design = dict(_design)
    _draft_design["approach"] = _design.get("approach") or ""

    if _rd_tab == 0:
        # ---- Screener ----
        st.subheader(T("1. Screener", "၁။ Screener"))
        _q_lang = st.selectbox(T("Questionnaire language", "Questionnaire ဘာသာစကား"), DESIGN_Q_LANGUAGES, index=DESIGN_Q_LANGUAGES.index(_design.get("questionnaire_language", "Myanmar")) if _design.get("questionnaire_language") in DESIGN_Q_LANGUAGES else 0, key="q_lang")
        _q_saved = _design.get("questionnaire") or {}
        if isinstance(_q_saved, list):
            _q_saved = {"questions": _q_saved}
        if st.session_state.get("q_pending_draft") is not None:
            _q_saved = st.session_state["q_pending_draft"]
        _qs = _q_saved.get("questions") or []
        if not isinstance(_qs, list):
            _qs = []

        def _run_q_draft():
            _lang_note = (" — write the questions in everyday colloquial Myanmar (respondent language); store both EN and MM text for every question." if _q_lang == "Myanmar" else " — write the questions in English; store the Myanmar text the same as the English text.")
            # v3.30 (P1): the questionnaire draft is mode-aware. Qualitative
            # IDI/FGD studies get a screener ONLY (eligibility; question count
            # follows the screening criteria); a Survey method keeps the full
            # questionnaire (screening + objective sections). No method selected
            # defaults to the narrower screener mode.
            _q_methods = _draft_design.get("methods", []) or []
            _q_mode = QUESTIONNAIRE_SURVEY_MODE if "Survey" in _q_methods else QUESTIONNAIRE_SCREENER_MODE
            _prompt = (PROMPT_LIBRARY["questionnaire"]["template"] + "\n\n" + _q_mode + "\n\n"
                       + _design_prompt_context(_brief, _draft_design)
                       + "\n\nQuestionnaire language: " + _q_lang + _lang_note)
            with st.spinner(T("Drafting the questionnaire…", "Questionnaire ရေးနေတယ်…")):
                _draft, _model_used = ask_gemini(_prompt)
            if not _draft:
                st.error(T(f"AI draft failed: {_model_used}", f"AI draft မရဘူး: {_model_used}"))
                return
            _parsed, _perr = _parse_questionnaire_json(_draft)
            if _parsed is None:
                st.error(T(f"AI draft could not be read as JSON: {_perr}", f"AI draft ကို JSON အဖြစ် ဖတ်မရဘူး: {_perr}"))
                with st.expander(T("Raw AI draft", "AI draft အစိမ်း")):
                    st.code(_draft)
                return
            st.session_state["q_pending_draft"] = _parsed
            # v3.29: same fix as the DG editor — the grid + intro/closing fields
            # are value+key widgets, so a new draft must be pushed into session
            # state directly (and the grid given a fresh key) instead of relying
            # on pop-key + value=, which desyncs on later reruns.
            st.session_state["q_editor_version"] = st.session_state.get("q_editor_version", 0) + 1
            st.session_state["q_intro_en"] = _parsed.get("intro_en", "")
            st.session_state["q_intro_mm"] = _parsed.get("intro_mm", "")
            st.session_state["q_closing_en"] = _parsed.get("closing_en", "")
            st.session_state["q_closing_mm"] = _parsed.get("closing_mm", "")
            st.session_state["q_header"] = ", ".join(_parsed.get("header_fields", []) or [])
            st.session_state["q_json_editor"] = json.dumps(_parsed, ensure_ascii=False, indent=2)
            st.session_state.pop("q_confirm_overwrite", None)
            st.rerun()

        if st.button(T("AI Draft Questionnaire", "AI နဲ့ Questionnaire ရေးခိုင်းမယ်"), key="q_draft", type="primary", disabled=not _has_brief) or rfo.act_take("q_draft", bool(_has_brief)):
            if _qs and not st.session_state.get("q_confirm_overwrite"):
                st.session_state["q_confirm_overwrite"] = True
                st.rerun()
            else:
                _run_q_draft()
        if st.session_state.get("q_confirm_overwrite"):
            st.warning(T("Saved questionnaire exists — drafting again REPLACES it.", "သိမ်းပြီးသား ရှိတယ် — ထပ်ရေးရင် အစားထိုးမယ်။"))
            _qy, _qn = st.columns(2)
            if _qy.button(T("Yes, draft again", "ဟုတ်ကဲ့၊ ထပ်ရေးခိုင်းမယ်"), key="q_confirm_yes", type="primary"):
                _run_q_draft()
            if _qn.button(T("Keep my edits", "ကိုယ့်စာသား ထားမယ်"), key="q_confirm_no"):
                st.session_state.pop("q_confirm_overwrite", None)
                st.rerun()
        if st.session_state.get("q_pending_draft") is not None:
            st.info(T("New AI draft in the editor — check it and edit it, then Save.", "AI draft အသစ် editor ထဲမှာ ရှိတယ် — စစ်ပြီး ပြင်ပါ၊ ပြီးရင် Save နှိပ်ပါ။"))
        # v3.29: seed these fields from the saved/draft questionnaire on first
        # view, then let the widgets own their values (same fix as the DG
        # editor — value= is ignored once the key exists).
        if "q_intro_en" not in st.session_state:
            st.session_state["q_intro_en"] = _q_saved.get("intro_en", "")
        if "q_intro_mm" not in st.session_state:
            st.session_state["q_intro_mm"] = _q_saved.get("intro_mm", "")
        if "q_closing_en" not in st.session_state:
            st.session_state["q_closing_en"] = _q_saved.get("closing_en", "")
        if "q_closing_mm" not in st.session_state:
            st.session_state["q_closing_mm"] = _q_saved.get("closing_mm", "")
        if "q_header" not in st.session_state:
            st.session_state["q_header"] = ", ".join(_q_saved.get("header_fields", []) or [])
        _q_intro_en = st.text_area(T("Intro script (English)", "Intro script (English)"), height=70, key="q_intro_en")
        _q_intro_mm = st.text_area(T("Intro script (Myanmar)", "Intro script (မြန်မာ)"), height=70, key="q_intro_mm")
        _q_closing_en = st.text_area(T("Closing script (English)", "Closing script (English)"), height=60, key="q_closing_en")
        _q_closing_mm = st.text_area(T("Closing script (Myanmar)", "Closing script (မြန်မာ)"), height=60, key="q_closing_mm")
        _q_header = st.text_input(T("Header fields (comma-separated)", "Header fields (ကော်မာနဲ့ ခွဲပါ)"), key="q_header")
        _q_cols = ["Code", "Section", "Question (EN)", "Question (MM)", "Type", "Options (EN)", "Options (MM)", "Outcome", "Required", "Relevant"]
        _q_rows = []
        for _qq in _qs:
            if not isinstance(_qq, dict):
                continue
            _qt = _ed_str(_qq.get("type"))
            _q_rows.append({"Code": _ed_str(_qq.get("code")), "Section": _ed_str(_qq.get("section")),
                            "Question (EN)": _ed_str(_qq.get("question_en")), "Question (MM)": _ed_str(_qq.get("question_mm")),
                            "Type": _qt if _qt in QUESTION_TYPES else "open_text",
                            "Options (EN)": _ed_str(_qq.get("options_en")), "Options (MM)": _ed_str(_qq.get("options_mm")),
                            "Outcome": _ed_str(_qq.get("outcome")), "Required": _ed_bool(_qq.get("required")),
                            "Relevant": _ed_str(_qq.get("relevant"))})
        _q_df = pd.DataFrame(_q_rows, columns=_q_cols)
        # v3.29: the grid key carries a version that bumps on every new draft,
        # so the grid is rebuilt from the draft instead of showing stale rows.
        _q_editor_key = f"q_editor_v{st.session_state.get('q_editor_version', 0)}"
        _q_edited = st.data_editor(_q_df, num_rows="dynamic", use_container_width=True, key=_q_editor_key, column_config={
            "Type": st.column_config.SelectboxColumn(T("Type", "Type"), options=QUESTION_TYPES),
            "Required": st.column_config.CheckboxColumn(T("Required", "Required")),
        })
        # v3.31 (P7): self-check on the questions currently shown (a pending
        # draft replaces the saved list — see _qs above). Warnings only, never
        # blocks saving; recomputed on every render, never stored.
        if _qs:
            _show_self_check_results(_q_self_check({"questions": _qs}, _brief, _draft_design),
                                     "Questionnaire checks", "Questionnaire စစ်ဆေးမှု")
        # v3.33 (P14): AI second-pass review — user-triggered only, same
        # rules as the DG review. Reviews the SAVED questionnaire.
        _q_saved_q = _design.get("questionnaire") or {}
        if isinstance(_q_saved_q, list):
            _q_saved_q = {"questions": _q_saved_q}
        _q_has_saved = bool((_q_saved_q.get("questions") or [])) if isinstance(_q_saved_q, dict) else False
        st.caption(T("AI review: uses 1 AI request. Recommendations only — the saved questionnaire is never changed.",
                     "AI review: AI request 1 ခု သုံးတယ်။ အကြံပြုချက်ပဲ — သိမ်းပြီးသား questionnaire ကို မပြင်ဘူး။"))
        if st.button(T("AI review — Questionnaire", "AI နဲ့ Questionnaire ပြန်စစ်မယ်"), key="q_ai_review_btn", disabled=not _q_has_saved) or rfo.act_take("q_ai_review_btn", bool(_q_has_saved)):
            with st.spinner(T("AI is reviewing the questionnaire…", "AI က questionnaire ပြန်စစ်နေတယ်…")):
                _dg_other = _dg_section_titles(_design.get("dg_text") or "")
                _q_items, _q_err = _run_ai_review("questionnaire", _brief, _draft_design, _q_compact_text(_q_saved_q), _dg_other)
            st.session_state["q_ai_review"] = {"project": current_project(), "items": _q_items, "error": _q_err}
            st.rerun()
        if not _q_has_saved:
            st.caption(T("Save a questionnaire first — the review covers the saved version.",
                         "အရင် questionnaire သိမ်းပါ — review က သိမ်းပြီးသား version ကို စစ်တယ်။"))
        _q_review = st.session_state.get("q_ai_review")
        if _q_review is not None and _q_review.get("project") != current_project():
            # v3.34: a review belongs to the project it ran on — never show
            # another project's review after a switch (a dict without a
            # project, stored by v3.33, is treated as foreign and dropped).
            _q_review = None
            st.session_state.pop("q_ai_review", None)
        if _q_review:
            if _q_review.get("error"):
                st.warning(T(_q_review["error"], AI_REVIEW_UNAVAILABLE_MM))
            elif not _q_review.get("items"):
                st.success(T("AI review: no issues found.", "AI review: ပြဿနာ မတွေ့ဘူး။"))
            else:
                for _rit in _q_review["items"]:
                    _rmsg = f"**Issue:** {_rit.get('issue', '')}"
                    if _rit.get("why"):
                        _rmsg += f"\n\nWhy: {_rit['why']}"
                    if _rit.get("fix"):
                        _rmsg += f"\n\nFix: {_rit['fix']}"
                    st.warning(_rmsg)
            if st.button(T("Clear AI review", "AI review ရှင်းမယ်"), key="q_ai_review_clear"):
                st.session_state.pop("q_ai_review", None)
                st.rerun()
        if st.button(T("Save questionnaire", "Questionnaire သိမ်းမယ်"), key="q_save", type="primary") or rfo.act_take("q_save"):
            _new_qs = []
            for _i, _r in enumerate(_q_edited.to_dict("records")):
                _en = _ed_str(_r.get("Question (EN)"))
                _mm = _ed_str(_r.get("Question (MM)"))
                if not _en and not _mm:
                    continue
                _hidden = _qs[_i] if _i < len(_qs) and isinstance(_qs[_i], dict) else {}
                _code = _ed_str(_r.get("Code")) or _ed_str(_hidden.get("code"))
                _tt = _ed_str(_r.get("Type"))
                _new_qs.append({
                    "code": _code,
                    "name": _ed_str(_hidden.get("name")) or _xlsform_slug(_code) or f"q{_i + 1}",
                    "section": _ed_str(_r.get("Section")),
                    "question_en": _en, "question_mm": _mm,
                    "type": _tt if _tt in QUESTION_TYPES else "open_text",
                    "options_en": _ed_str(_r.get("Options (EN)")),
                    "options_mm": _ed_str(_r.get("Options (MM)")),
                    "outcome": _ed_str(_r.get("Outcome")),
                    "hint_en": _ed_str(_hidden.get("hint_en")),
                    "hint_mm": _ed_str(_hidden.get("hint_mm")),
                    "required": _ed_bool(_r.get("Required")),
                    "appearance": _ed_str(_hidden.get("appearance")),
                    "relevant": _ed_str(_r.get("Relevant")),
                    "constraint": _ed_str(_hidden.get("constraint")),
                    "constraint_message": _ed_str(_hidden.get("constraint_message")),
                })
            # v3.31 (P15): empty-save guard — parity with the DG guard (v3.29).
            _allow_q, _warn_q_en, _warn_q_mm = _questionnaire_empty_save_guard(
                _new_qs, st.session_state.get("q_pending_draft"), _design.get("questionnaire"))
            if not _allow_q:
                # Never destroy a draft or a saved questionnaire with an empty
                # save — warn and keep everything. No rerun here, so the
                # warning stays visible.
                st.warning(T(_warn_q_en, _warn_q_mm))
            else:
                _header_fields = [h.strip() for h in _q_header.split(",") if h.strip()]
                _design["questionnaire"] = {"intro_en": _q_intro_en.strip(), "intro_mm": _q_intro_mm.strip(),
                                            "closing_en": _q_closing_en.strip(), "closing_mm": _q_closing_mm.strip(),
                                            "header_fields": _header_fields, "questions": _new_qs}
                _design["questionnaire_language"] = _q_lang
                save_design(_design)
                st.session_state.pop("q_pending_draft", None)
                # v3.29: the JSON view is derived from the saved questionnaire —
                # drop it so it re-seeds from the just-saved design.
                st.session_state.pop("q_json_editor", None)
                _flash(T("Questionnaire saved.", "Questionnaire သိမ်းပြီးပြီ။"))
                st.rerun()
        if st.button(T("Export Kobo XLSForm (.xlsx)", "Kobo XLSForm (.xlsx) ထုတ်မယ်"), key="q_export_kobo") or rfo.act_take("q_export_kobo"):
            _q_now = _design.get("questionnaire") or {}
            if not isinstance(_q_now, dict) or not (_q_now.get("questions") or []):
                st.warning(T("Nothing to export — save a questionnaire first.", "ထုတ်စရာ မရှိဘူး — အရင် questionnaire သိမ်းပါ။"))
            else:
                _out = NOTES_DIR / "questionnaire_kobo.xlsx"
                _res, _stats = questionnaire_to_xlsform(_q_now, f"Questionnaire — {current_project()}", _out)
                if _res is None:
                    st.error(_stats)
                else:
                    store_upload_existing("notes", "questionnaire_kobo.xlsx")
                    st.success(T(f"Kobo XLSForm exported: {_stats['questions']} questions, {_stats['choice_rows']} choices, {_stats['groups']} groups.", f"Kobo XLSForm ထုတ်ပြီးပြီ: မေးခွန်း {_stats['questions']} ခု၊ choices {_stats['choice_rows']} ခု၊ groups {_stats['groups']} ခု။"))
                    for _n in _stats.get("notes", []):
                        st.caption("• " + _n)
        if (NOTES_DIR / "questionnaire_kobo.xlsx").exists():
            st.download_button(T("Download questionnaire_kobo.xlsx", "questionnaire_kobo.xlsx ဒေါင်းလုပ်ဆွဲမယ်"), data=(NOTES_DIR / "questionnaire_kobo.xlsx").read_bytes(), file_name="questionnaire_kobo.xlsx", key="q_kobo_download")
        with st.expander(T("Questionnaire JSON (advanced — XLSForm fields)", "Questionnaire JSON (အဆင့်မြင့် — XLSForm fields)")):
            st.caption(T("Hint, appearance, relevant, and constraint live here — edit the JSON and save it.", "Hint, appearance, relevant, constraint တို့ ဒီမှာ ရှိတယ် — JSON ပြင်ပြီး သိမ်းပါ။"))
            if "q_json_editor" not in st.session_state:
                st.session_state["q_json_editor"] = json.dumps(_q_saved, ensure_ascii=False, indent=2)
            _q_json = st.text_area(T("Questionnaire JSON", "Questionnaire JSON"), height=200, key="q_json_editor")
            if st.button(T("Save questionnaire JSON", "Questionnaire JSON သိမ်းမယ်"), key="q_json_save"):
                _parsed, _perr = _parse_questionnaire_json(_q_json)
                if _parsed is None:
                    st.error(T(f"Could not read the JSON: {_perr}", f"JSON ဖတ်မရဘူး: {_perr}"))
                else:
                    _design["questionnaire"] = _parsed
                    save_design(_design)
                    st.session_state.pop("q_pending_draft", None)
                    _flash(T("Questionnaire JSON saved.", "Questionnaire JSON သိမ်းပြီးပြီ။"))
                    st.rerun()

    if _rd_tab == 1:
        # ---- Discussion Guide ----
        st.subheader(T("2. Discussion Guide", "၂။ Discussion Guide"))
        _dg_lang = st.selectbox(T("Discussion Guide language", "Discussion Guide ဘာသာစကား"), DESIGN_DG_LANGUAGES, index=DESIGN_DG_LANGUAGES.index(_design.get("dg_language", "English")) if _design.get("dg_language") in DESIGN_DG_LANGUAGES else 0, key="dg_lang")
        _survey_only = list(_methods) == ["Survey"]
        if _survey_only:
            st.info(T("A survey-only project has no Discussion Guide — the questionnaire above is the instrument.", "Survey သီးသန့် project မှာ Discussion Guide မရှိဘူး — အပေါ်က questionnaire ကပဲ instrument ဖြစ်တယ်။"))

        def _run_dg_draft():
            _sess = "120 minutes (FGD)" if "FGD" in _draft_design.get("methods", []) else "60 minutes (IDI)"
            _lang_note = (" — write the whole guide in everyday colloquial Myanmar; never mix English and Myanmar in the same line." if _dg_lang == "Myanmar" else " — mostly English with an occasional Myanmar line where the moderator needs it.")
            _prompt = (PROMPT_LIBRARY["discussion_guide"]["template"] + "\n\n"
                       + _design_prompt_context(_brief, _draft_design)
                       + "\n\nDiscussion Guide language: " + _dg_lang + _lang_note
                       + "\nSession length: " + _sess)
            with st.spinner(T("Drafting the Discussion Guide…", "Discussion Guide ရေးနေတယ်…")):
                _draft, _model_used = ask_gemini(_prompt)
            if _draft:
                st.session_state["dg_pending_draft"] = _draft
                # v3.29: set the editor value directly through the Session State
                # API — the reliable way to set a widget value. The old code
                # popped the widget key and passed the draft as value= to the
                # text_area, but once the key exists value= is ignored on later
                # reruns, so the editor stayed empty while the Preview showed
                # the draft (trial FAIL) and Save stored nothing.
                st.session_state["dg_editor"] = _draft
                st.session_state.pop("dg_confirm_overwrite", None)
                st.rerun()
            else:
                st.error(T(f"AI draft failed: {_model_used}", f"AI draft မရဘူး: {_model_used}"))

        _has_saved_screener = _saved_screener_ready
        if not _has_saved_screener:
            st.info(T("Save the Screener first. The Discussion Guide comes next.", "Discussion Guide မရေးခင် Screener ကို အရင်သိမ်းပါ။"))
        if st.button(T("AI Draft Discussion Guide", "AI နဲ့ Discussion Guide ရေးခိုင်းမယ်"), key="dg_draft", type="primary", disabled=(not _has_brief) or _survey_only or not _has_saved_screener) or rfo.act_take("dg_draft", not ((not _has_brief) or _survey_only or not _has_saved_screener)):
            _has_saved_dg = bool((_design.get("dg_text") or "").strip())
            if _has_saved_dg and not st.session_state.get("dg_confirm_overwrite"):
                st.session_state["dg_confirm_overwrite"] = True
                st.rerun()
            else:
                _run_dg_draft()
        if st.session_state.get("dg_confirm_overwrite"):
            st.warning(T("Saved DG exists — drafting again REPLACES it.", "သိမ်းပြီးသား DG ရှိတယ် — ထပ်ရေးရင် အစားထိုးမယ်။"))
            _cy, _cn = st.columns(2)
            if _cy.button(T("Yes, draft again", "ဟုတ်ကဲ့၊ ထပ်ရေးခိုင်းမယ်"), key="dg_confirm_yes", type="primary"):
                _run_dg_draft()
            if _cn.button(T("Keep my edits", "ကိုယ့်စာသား ထားမယ်"), key="dg_confirm_no"):
                st.session_state.pop("dg_confirm_overwrite", None)
                st.rerun()
        if st.session_state.get("dg_pending_draft"):
            st.info(T("New AI draft in the editor — check it and edit it, then Save.", "AI draft အသစ် editor ထဲမှာ ရှိတယ် — စစ်ပြီး ပြင်ပါ၊ ပြီးရင် Save နှိပ်ပါ။"))
        # v3.29: the editor value lives in session state — seeded once from the
        # saved guide (or empty for a new project) and set directly when a
        # draft arrives. Never pass value= here: it is ignored once the widget
        # key exists, which is what desynced the editor. Project switches clear
        # this key (see _clear_project_editor_state), so a new project re-seeds.
        if "dg_editor" not in st.session_state:
            st.session_state["dg_editor"] = _design.get("dg_text", "")
        st.text_area(T("Discussion Guide (editable)", "Discussion Guide (ပြင်လို့ရတယ်)"), height=400, key="dg_editor")
        # v3.31 (P6): self-check — warnings only, never blocks saving. Runs on
        # the current editor text on every render, so a fresh AI draft is
        # checked as soon as it lands (the draft flow reruns into this render)
        # and a saved guide is checked whenever it is shown. Results are never
        # stored — they are recomputed from the current text.
        _dg_text_now = st.session_state.get("dg_editor", "")
        if str(_dg_text_now or "").strip():
            _dg_minutes = 120 if "FGD" in _draft_design.get("methods", []) else 60
            _show_self_check_results(_dg_self_check(_dg_text_now, _brief, _draft_design, _dg_minutes),
                                     "Discussion Guide checks", "Discussion Guide စစ်ဆေးမှု")
        # v3.33 (P14): AI second-pass review — user-triggered only. Reviews
        # the SAVED guide (save your edits first to review them); one Gemini
        # request per click; recommendations only, nothing is changed.
        _dg_saved = str(_design.get("dg_text") or "").strip()
        _dg_has_saved = bool(_dg_saved)
        st.caption(T("AI review: uses 1 AI request. Recommendations only — the saved guide is never changed.",
                     "AI review: AI request 1 ခု သုံးတယ်။ အကြံပြုချက်ပဲ — သိမ်းပြီးသား guide ကို မပြင်ဘူး။"))
        if st.button(T("AI review — Discussion Guide", "AI နဲ့ Discussion Guide ပြန်စစ်မယ်"), key="dg_ai_review_btn", disabled=not _dg_has_saved) or rfo.act_take("dg_ai_review_btn", bool(_dg_has_saved)):
            with st.spinner(T("AI is reviewing the Discussion Guide…", "AI က Discussion Guide ပြန်စစ်နေတယ်…")):
                _q_other = _q_compact_text(_design.get("questionnaire") or {})
                _dg_items, _dg_err = _run_ai_review("dg", _brief, _draft_design, _dg_saved, _q_other)
            st.session_state["dg_ai_review"] = {"project": current_project(), "items": _dg_items, "error": _dg_err}
            st.rerun()
        if not _dg_has_saved:
            st.caption(T("Save a Discussion Guide first — the review covers the saved version.",
                         "အရင် Discussion Guide သိမ်းပါ — review က သိမ်းပြီးသား version ကို စစ်တယ်။"))
        elif str(_dg_text_now or "").strip() != _dg_saved:
            st.caption(T("Note: the editor has unsaved changes — the review covers the saved version.",
                         "မှတ်ချက်: editor မှာ မသိမ်းရသေးတဲ့ ပြင်ဆင်ချက် ရှိတယ် — review က သိမ်းပြီးသား version ကို စစ်တယ်။"))
        _dg_review = st.session_state.get("dg_ai_review")
        if _dg_review is not None and _dg_review.get("project") != current_project():
            # v3.34: a review belongs to the project it ran on — never show
            # another project's review after a switch (a dict without a
            # project, stored by v3.33, is treated as foreign and dropped).
            _dg_review = None
            st.session_state.pop("dg_ai_review", None)
        if _dg_review:
            if _dg_review.get("error"):
                st.warning(T(_dg_review["error"], AI_REVIEW_UNAVAILABLE_MM))
            elif not _dg_review.get("items"):
                st.success(T("AI review: no issues found.", "AI review: ပြဿနာ မတွေ့ဘူး။"))
            else:
                for _rit in _dg_review["items"]:
                    _rmsg = f"**Issue:** {_rit.get('issue', '')}"
                    if _rit.get("why"):
                        _rmsg += f"\n\nWhy: {_rit['why']}"
                    if _rit.get("fix"):
                        _rmsg += f"\n\nFix: {_rit['fix']}"
                    st.warning(_rmsg)
            if st.button(T("Clear AI review", "AI review ရှင်းမယ်"), key="dg_ai_review_clear"):
                st.session_state.pop("dg_ai_review", None)
                st.rerun()
        _dc1, _dc2 = st.columns(2)
        if _dc1.button(T("Save Discussion Guide", "Discussion Guide သိမ်းမယ်"), key="dg_save", type="primary") or rfo.act_take("dg_save"):
            _dg_final = st.session_state.get("dg_editor", "")
            if not _dg_final.strip():
                # v3.29: never destroy a draft (or a saved guide) with an empty
                # save — warn and keep everything. No rerun on this path, so the
                # warning stays visible.
                if (st.session_state.get("dg_pending_draft") or "").strip():
                    st.warning(T("The editor is empty but a new AI draft exists — it was NOT saved. Click “AI Draft Discussion Guide” again, or paste the draft into the editor, then Save.", "Editor ဗလာဖြစ်နေတယ်၊ ဒါပေမယ့် AI draft အသစ် ရှိတယ် — မသိမ်းလိုက်ဘူး။ “AI Draft Discussion Guide” ကို ပြန်နှိပ်ပါ၊ ဒါမှမဟုတ် draft ကို editor ထဲ paste လုပ်ပြီး Save နှိပ်ပါ။"))
                elif (_design.get("dg_text") or "").strip():
                    st.warning(T("The editor is empty — the saved Discussion Guide was kept, not erased.", "Editor ဗလာဖြစ်နေတယ် — သိမ်းပြီးသား Discussion Guide ကို ဖျက်မပစ်ဘူး၊ ထားထားတယ်။"))
                else:
                    st.warning(T("Nothing to save — the Discussion Guide is empty.", "သိမ်းစရာ မရှိဘူး — Discussion Guide ဗလာဖြစ်နေတယ်။"))
            else:
                _design["dg_text"] = _dg_final
                _design["dg_language"] = _dg_lang
                _design["dg_file"] = "discussion_guide.txt"
                save_design(_design)
                store_write_text("notes", "discussion_guide.txt", _dg_final)
                st.session_state.pop("dg_pending_draft", None)
                _flash(T("Discussion Guide saved.", "Discussion Guide သိမ်းပြီးပြီ။"))
                st.rerun()
        if _dc2.button(T("Export DOCX", "DOCX ထုတ်မယ်"), key="dg_export") or rfo.act_take("dg_export"):
            _dg_final = st.session_state.get("dg_editor", "")
            if not _dg_final.strip():
                st.warning(T("Nothing to export — the Discussion Guide is empty.", "ထုတ်စရာ မရှိဘူး — Discussion Guide ဗလာဖြစ်နေတယ်။"))
            else:
                _out = NOTES_DIR / "discussion_guide.docx"
                dg_to_docx(_dg_final, f"Discussion Guide — {current_project()}", _out)
                store_upload_existing("notes", "discussion_guide.docx")
                st.success(T("DOCX exported.", "DOCX ထုတ်ပြီးပြီ။"))
        if (NOTES_DIR / "discussion_guide.docx").exists():
            st.download_button(T("Download discussion_guide.docx", "discussion_guide.docx ဒေါင်းလုပ်ဆွဲမယ်"), data=(NOTES_DIR / "discussion_guide.docx").read_bytes(), file_name="discussion_guide.docx", key="dg_download")
        with st.expander(T("Preview", "အစမ်းကြည့်မယ်")):
            _dg_prev = st.session_state.get("dg_editor", "")
            if _dg_prev.strip():
                st.markdown(_dg_to_markdown(_dg_prev))
            else:
                st.caption(T("Empty — no Discussion Guide yet.", "ဗလာဖြစ်နေတယ် — Discussion Guide မရှိသေးဘူး။"))


elif page == "Fieldworks":
    # Stage 3 builder (v3.26): respondent form from design["questionnaire"],
    # submit -> notes/responses.csv, interview management + recruitment-list
    # import, seating-plan DOCX, survey data, field notes, F2F discussion,
    # tracking, plus the existing chunk recorder (unchanged, last section).
    # The form runs here behind the login gate; a public link-only route for
    # respondents needs an auth exception and is NOT built in v3.26.
    st.title(T("Fieldwork", "ကွင်းဆင်းလုပ်ငန်း"))
    _render_template_checklist("recruitment")  # office24
    # Workflow status reminder only; this does not block fieldwork actions.
    if load_brief().get("approval") != "Approved":
        st.warning(
            T("Client approval is pending — Fieldwork has not started yet. Record the client approval in Proposal & Quotation first.",
              "Client အတည်ပြုချက် မရသေးဘူး — Fieldwork မစရသေးဘူး။ အရင် Proposal & Quotation အဆင့်မှာ client အတည်ပြုချက် မှတ်ပါ။")
        )
    else:
        st.caption(T("Client approval recorded — Approved.", "Client အတည်ပြုချက် မှတ်ပြီးပြီ — Approved။"))
    _fw_design = load_design()
    _fw = load_fieldwork()
    _fw_counts = fieldwork_counts(_fw_design, _fw)
    _fw_q = _fw_design.get("questionnaire") or {}
    if not isinstance(_fw_q, dict):
        _fw_q = {}
    _fw_qs = _fw_q.get("questions") or []
    if not isinstance(_fw_qs, list):
        _fw_qs = []
    _fw_lang = _fw_design.get("questionnaire_language", "Myanmar")
    _fw_plan = _fw_plan_sessions(_fw_design)
    _fw_sum = [("✓ " if _fw_qs else "○ ") + T("Form", "Form"),
               T(f"Responses: {_fw_counts['responses']}", f"Responses: {_fw_counts['responses']}"),
               T(f"Participants: {_fw_counts['participants']}", f"Participants: {_fw_counts['participants']}"),
               T(f"Notes: {_fw_counts['notes']}", f"Notes: {_fw_counts['notes']}")]
    st.caption(" · ".join(_fw_sum))
    # v3.84: one plan notice at the top of the page — sections 4 and 7 used to
    # repeat the same caption on the same screen when no plan exists.
    if not _fw_plan:
        st.info(T("No fieldwork plan yet — add sessions on the Proposal & Quotation step first.", "Fieldwork Plan မရှိသေးဘူး — အရင် Proposal & Quotation အဆင့်မှာ session တွေ ထည့်ပါ။"))
    st.info(T("Offline: no internet in the field? Record or take notes first, then fill in and upload when you are back online. Responses submitted here are saved live to Drive (CSV).",
              "Offline: ကွင်းမှာ internet မရှိရင် အရင် record လုပ်ပါ / မှတ်စုရေးပါ၊ online ပြန်ရမှ form ဖြည့် / တင်ပါ။ ဒီမှာ တင်လိုက်တဲ့ response တွေ Drive (CSV) ထဲ တိုက်ရိုက် သိမ်းမယ်။"))
    st.caption(T("Choose a fieldwork activity below. Start from data collection, manage participants and sessions, then check progress.",
                 "အောက်က Fieldwork လုပ်ငန်းကို ရွေးပါ။ ဒေတာကောက်ယူခြင်း၊ participant နဲ့ session စီမံခြင်း၊ ပြီးမှ တိုးတက်မှုစစ်ခြင်း အစဉ်လိုက်လုပ်ပါ။"))
    # v4.11 (Phase 4): st.tabs cannot be set programmatically, so the four
    # sections are a radio instead — 2.2 opens Participants / Sessions,
    # 2.3 opens Collect / Progress, via fw_tab_request. Same bodies, same
    # order; the radio always lists all four, so a tab the accordion does
    # not offer stays one click away here — hidden, never removed.
    _fw_req = st.session_state.pop("fw_tab_request", None)
    if isinstance(_fw_req, int) and 0 <= _fw_req < 4:
        st.session_state["fw_tab_radio"] = _fw_req
    _fw_labels = [T("1 · Collect data", "၁ · ဒေတာကောက်ယူရန်"),
                  T("2 · Participants", "၂ · ပါဝင်သူများ"),
                  T("3 · Sessions & audio", "၃ · Session နဲ့ အသံ"),
                  T("4 · Progress", "၄ · တိုးတက်မှု")]
    _fw_tab = st.radio(T("Section", "အပိုင်း"), options=list(range(4)),
                       format_func=lambda _i: _fw_labels[_i],
                       horizontal=True, key="fw_tab_radio")
    # Remember the tab per open sub-step, so reopening 2.2/2.3 returns to it.
    if st.session_state.get("s2_open") == 1 and _fw_tab in (1, 2):
        st.session_state["fw_tab_2_2"] = _fw_tab
    elif st.session_state.get("s2_open") == 2 and _fw_tab in (0, 2, 3):
        st.session_state["fw_tab_2_3"] = _fw_tab

    if _fw_tab == 0:
        # ---- 1. Respondent form ----
        st.subheader(T("1. Respondent form", "၁။ ဖြေဆိုသူ form"))
        st.caption(T("This form runs here while you are logged in. A public link-only form for respondents needs a separate login exception — not built in this version.",
                    "ဒီ form က login ဝင်ပြီးသား ဒီမှာပဲ သုံးရတယ်။ ဖြေဆိုသူ link တစ်ခုတည်းနဲ့ ဝင်လို့ရတဲ့ form ကတော့ login exception သပ်သပ် လိုတယ် — ဒီ version မှာ မပါသေးဘူး။"))
        if not _fw_qs:
            st.warning(T("No questionnaire saved yet — build one on the Research Design page first. Nothing is invented here.",
                        "Questionnaire မသိမ်းရသေးဘူး — အရင် Research Design page မှာ ဆောက်ပါ။ ဒီမှာ ဘာမှ အလိုအလျောက် မထည့်ဘူး။"))
            if st.button(T("Go to Research Design", "Research Design သွားမယ်"), key="fw_goto_design"):
                st.session_state["page"] = "Research Design"
                st.rerun()
        else:
            _fw_run = st.session_state.get("fw_run", 0)
            if st.session_state.pop("fw_just_submitted", False):
                _ls = st.session_state.get("fw_last_submit") or {}
                _closing = _fw_q.get("closing_mm") if _fw_lang == "Myanmar" else _fw_q.get("closing_en")
                if not _closing:
                    _closing = _fw_q.get("closing_en") or _fw_q.get("closing_mm") or ""
                if _ls.get("terminated"):
                    st.info((_closing + " " if _closing else "") + T(f"(Screened out at {_ls.get('reason', '')} — the answer was saved.)", f"({_ls.get('reason', '')} မှာ screening ပြီးသွားတယ် — အဖြေ သိမ်းပြီးပြီ။)"))
                else:
                    st.success((_closing + " " if _closing else "") + T("Response saved.", "Response သိမ်းပြီးပြီ။"))
            _intro = _fw_q.get("intro_mm") if _fw_lang == "Myanmar" else _fw_q.get("intro_en")
            if not _intro:
                _intro = _fw_q.get("intro_en") or _fw_q.get("intro_mm") or ""
            if _intro.strip():
                st.info(_intro)
            _fw_sess_opts = [""] + [_fw_session_key(s) for s in _fw_plan]
            _fw_sess = st.selectbox(T("Session (optional — which session is this response for?)", "Session (မဖြစ်မနေ မဟုတ် — ဒီ response ဘယ် session အတွက်လဲ)"), _fw_sess_opts,
                                    format_func=lambda k: T("(not assigned)", "(မသတ်မှတ်ရသေး)") if not k else next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), k),
                                    key=f"fw_run{_fw_run}_session")
            _fw_header_vals = {}
            for _h in (_fw_q.get("header_fields") or []):
                _hl = str(_h).strip().lower()
                if "confirmation" in _hl:
                    _fw_header_vals[_h] = st.selectbox(str(_h), ["", "Yes", "No"], key=f"fw_run{_fw_run}_hdr_{_xlsform_slug(str(_h))}")
                else:
                    _fw_header_vals[_h] = st.text_input(str(_h), key=f"fw_run{_fw_run}_hdr_{_xlsform_slug(str(_h))}")
            _fw_answers = {}
            _fw_cur_section = None
            for _q in _fw_qs:
                if not isinstance(_q, dict):
                    continue
                _sec = str(_q.get("section") or "").strip()
                if _sec and _sec != _fw_cur_section:
                    _fw_cur_section = _sec
                    st.markdown(f"**{_sec}**")
                _qlabel = _fw_question_label(_q, _fw_lang)
                _qcode = str(_q.get("code") or "")
                _qtype = _q.get("type") or "open_text"
                _qname = str(_q.get("name") or _xlsform_slug(_qcode) or "q").strip()
                _opts = _fw_question_options(_q, _fw_lang)
                _opts_en = _fw_question_options(_q, "English")
                _opts_mm = _fw_question_options(_q, "Myanmar")
                _key = f"fw_run{_fw_run}_q_{_qname}"
                _ql = f"{_qcode}. {_qlabel}" if _qcode else _qlabel
                if _q.get("required"):
                    _ql += " *"
                _val_en = ""
                _val_mm = ""
                _disp = ""
                _name_part = ""
                _phone_part = ""
                if _qtype == "note":
                    st.info(_qlabel)
                    continue
                elif _qtype in ("single_select", "observed"):
                    if _qtype == "observed":
                        st.caption(T("Observe — do not ask.", "ကြည့်မှတ်ပါ — မမေးပါနဲ့။"))
                    if _opts:
                        _sel = st.selectbox(_ql, [""] + _opts, key=_key)
                        if _sel and _sel in _opts:
                            _i = _opts.index(_sel)
                            _val_en = _opts_en[_i] if _i < len(_opts_en) else _sel
                            _val_mm = _opts_mm[_i] if _i < len(_opts_mm) else _sel
                            _disp = _sel
                    else:
                        _sel = st.text_input(_ql, key=_key)
                        _val_en = _val_mm = _disp = _sel.strip()
                elif _qtype == "multi_select":
                    _sel = st.multiselect(_ql, _opts, key=_key)
                    _val_en = "; ".join(_opts_en[_opts.index(o)] if o in _opts and _opts.index(o) < len(_opts_en) else o for o in _sel)
                    _val_mm = "; ".join(_opts_mm[_opts.index(o)] if o in _opts and _opts.index(o) < len(_opts_mm) else o for o in _sel)
                    _disp = "; ".join(_sel)
                elif _qtype == "ranking_top3":
                    _sel = st.multiselect(_ql + T(" (pick the top 3)", " (အကောင်းဆုံး ၃ ခု ရွေးပါ)"), _opts, max_selections=3, key=_key)
                    _val_en = "; ".join(_opts_en[_opts.index(o)] if o in _opts and _opts.index(o) < len(_opts_en) else o for o in _sel)
                    _val_mm = "; ".join(_opts_mm[_opts.index(o)] if o in _opts and _opts.index(o) < len(_opts_mm) else o for o in _sel)
                    _disp = "; ".join(_sel)
                elif _qtype in ("likert_1_5", "rating"):
                    _sel = st.selectbox(_ql, ["", "1", "2", "3", "4", "5"], key=_key)
                    _val_en = _val_mm = _disp = _sel
                elif _qtype == "numeric":
                    _sel = st.text_input(_ql, key=_key)
                    _val_en = _val_mm = _disp = _sel.strip()
                elif _qtype == "date":
                    _sel = st.text_input(_ql + " (YYYY-MM-DD)", key=_key)
                    _val_en = _val_mm = _disp = _sel.strip()
                elif _qtype == "contact":
                    _c1, _c2 = st.columns(2)
                    _name_part = _c1.text_input(T("Name", "နာမည်"), key=_key + "_name").strip()
                    _phone_part = _c2.text_input(T("Phone", "ဖုန်း"), key=_key + "_phone").strip()
                    _val_en = _val_mm = f"{_name_part} | {_phone_part}"
                    _disp = _val_en if (_name_part or _phone_part) else ""
                else:
                    _sel = st.text_area(_ql, key=_key, height=80)
                    _val_en = _val_mm = _disp = _sel.strip()
                _fw_answers[_qname] = {"code": _qcode, "q": _q, "en": _val_en, "mm": _val_mm,
                                       "disp": _disp, "name_part": _name_part, "phone_part": _phone_part}
                if _disp and _q.get("outcome"):
                    _oc = _resolve_outcome(_q.get("outcome"), _val_en, _val_mm)
                    if _oc["terminates"]:
                        st.warning(T(f"This answer ends the screening here ({_qcode}) — submit to finish.", f"ဒီအဖြေနဲ့ screening ဒီမှာပြီးတယ် ({_qcode}) — Submit နှိပ်ပြီး အဆုံးသတ်ပါ။"))
                _hint = _q.get("hint_mm") if _fw_lang == "Myanmar" else _q.get("hint_en")
                if not _hint:
                    _hint = _q.get("hint_en") or _q.get("hint_mm") or ""
                if str(_hint).strip():
                    st.caption(str(_hint))
            if st.button(T("Submit response", "Response တင်မယ်"), key=f"fw_run{_fw_run}_submit", type="primary"):
                _missing = []
                for _qn, _a in _fw_answers.items():
                    if _a["q"].get("required") and not _a["disp"]:
                        _missing.append(_a["code"] or _qn)
                _bad_num = []
                for _qn, _a in _fw_answers.items():
                    if _a["q"].get("type") == "numeric" and _a["disp"]:
                        try:
                            float(_a["disp"])
                        except ValueError:
                            _bad_num.append(_a["code"] or _qn)
                if _missing:
                    st.error(T(f"Please answer the required questions: {', '.join(_missing)}", f"မဖြစ်မနေ ဖြေရမယ့် မေးခွန်းတွေ ကျန်နေတယ်: {', '.join(_missing)}"))
                elif _bad_num:
                    st.error(T(f"Numbers only: {', '.join(_bad_num)}", f"ဂဏန်းပဲ ထည့်ပါ: {', '.join(_bad_num)}"))
                else:
                    _terminated = 0
                    _term_reason = ""
                    _grp = ""
                    _quota = ""
                    for _qn, _a in _fw_answers.items():
                        if not _a["disp"]:
                            continue
                        _oc = _resolve_outcome(_a["q"].get("outcome"), _a["en"], _a["mm"])
                        if _oc["terminates"] and not _terminated:
                            _terminated = 1
                            _term_reason = f"{_a['code']}: {_a['disp']}"
                        if not _grp and _oc["group"]:
                            _grp = _oc["group"]
                        if not _quota and _oc["quota"]:
                            _quota = _oc["quota"]
                    _header = _responses_header(_fw_q)
                    _row = {"submitted_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "session": _fw_sess, "terminated": str(_terminated),
                            "terminate_reason": _term_reason, "group_assignment": _grp, "quota_tag": _quota}
                    for _h in (_fw_q.get("header_fields") or []):
                        _row["header_" + _xlsform_slug(str(_h))] = _fw_header_vals.get(_h, "")
                    for _qn, _a in _fw_answers.items():
                        if _a["q"].get("type") == "contact":
                            _row[_qn + "_name"] = _a.get("name_part", "")
                            _row[_qn + "_phone"] = _a.get("phone_part", "")
                        elif _a["q"].get("type") == "note":
                            continue
                        else:
                            _row[_qn] = _a["en"] if _fw_lang == "English" else _a["mm"]
                    append_response_row(_header, _row)
                    st.session_state["fw_run"] = _fw_run + 1
                    st.session_state["fw_last_submit"] = {"terminated": _terminated, "reason": _term_reason}
                    st.session_state["fw_just_submitted"] = True
                    st.rerun()

        # ---- 2. Responses ----
        st.subheader(T("2. Responses", "၂။ Responses"))
        _resp_header, _resp_rows = read_responses()
        if not _resp_rows:
            st.caption(T("No responses yet — submit the form above and they appear here live.", "Response မရှိသေးဘူး — အပေါ်က form တင်လိုက်ရင် ဒီမှာ တိုက်ရိုက် ပေါ်မယ်။"))
        else:
            _resp_term = sum(1 for _r in _resp_rows if str(_r.get("terminated")) == "1")
            st.write(T(f"Responses: {len(_resp_rows)} (screened out: {_resp_term})", f"Responses: {len(_resp_rows)} ခု (screening ပြီးသွားတာ: {_resp_term} ခု)"))
            st.dataframe(pd.DataFrame(_resp_rows), use_container_width=True)
            st.download_button(T("Download responses.csv", "responses.csv ဒေါင်းလုပ်ဆွဲမယ်"), data=(NOTES_DIR / FW_RESPONSES_FILE).read_bytes(), file_name=FW_RESPONSES_FILE, key="fw_resp_download")

    if _fw_tab == 1:
        # ---- 3. Interview management ----
        st.subheader(T("3. Interview management", "၃။ Interview စီမံခန့်ခွဲခြင်း"))
        if not _fw_plan:
            st.warning(T("No fieldwork plan yet — add sessions on the Proposal & Quotation step first. A recruitment list can still be imported below; its sheets become separate groups until they are linked to a plan.",
                        "Fieldwork Plan မရှိသေးဘူး — အရင် Proposal & Quotation အဆင့်မှာ session တွေ ထည့်ပါ။ Recruitment list ကိုတော့ အောက်မှာ import လုပ်လို့ရတယ်; plan နဲ့ မချိတ်ရသေးတဲ့ sheet တွေက သပ်သပ် group အနေနဲ့ ပေါ်မယ်။"))
        _fw_all_keys = [_fw_session_key(s) for s in _fw_plan]
        _fw_bucket_keys = [k for k in (_fw.get("participants") or {}).keys() if k not in _fw_all_keys]
        _fw_sel_opts = _fw_all_keys + _fw_bucket_keys
        if _fw_sel_opts:
            _fw_sel = st.selectbox(T("Session", "Session"), _fw_sel_opts,
                                   format_func=lambda k: next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), T(f"{k} (not in fieldwork plan)", f"{k} (Fieldwork Plan ထဲမှာ မရှိဘူး)")),
                                   key="fw_im_session")
            _fw_sel_sess = next((s for s in _fw_plan if _fw_session_key(s) == _fw_sel), None)
            _fw_sel_parts = (_fw.get("participants") or {}).get(_fw_sel, [])
            if _fw_sel_sess is not None:
                st.caption(T(f"Seats: {_fw_sel_sess['seats']} · Recruited: {_fw_sel_sess['recruited']} · Confirmed (plan): {_fw_sel_sess['confirmed']} · Moderator: {_fw_sel_sess['moderator'] or '—'} · Venue: {_fw_sel_sess['venue'] or '—'}",
                           f"Seats: {_fw_sel_sess['seats']} · Recruited: {_fw_sel_sess['recruited']} · Confirmed (plan): {_fw_sel_sess['confirmed']} · Moderator: {_fw_sel_sess['moderator'] or '—'} · Venue: {_fw_sel_sess['venue'] or '—'}"))
                _fw_conf_key = "fw_im_confirmed_" + re.sub(r"[^\w]+", "_", _fw_sel)
                _fw_new_conf = st.number_input(T("Confirmed (plan) — how many confirmed to attend", "Confirmed (plan) — လာမယ်လို့ အတည်ပြုသူ အရေအတွက်"), value=int(_fw_sel_sess["confirmed"]), min_value=0, step=1, key=_fw_conf_key)
                if st.button(T("Save confirmed count", "Confirmed အရေအတွက် သိမ်းမယ်"), key="fw_im_conf_save"):
                    _d = load_design()
                    for _s in (_d.get("fieldwork_plan") or []):
                        if isinstance(_s, dict) and _fw_session_key(_s) == _fw_sel:
                            _s["confirmed"] = int(_fw_new_conf)
                    save_design(_d)
                    _flash(T("Confirmed count saved.", "Confirmed အရေအတွက် သိမ်းပြီးပြီ။"))
                    st.rerun()
                _fw_conf_parts = sum(1 for _p in _fw_sel_parts if isinstance(_p, dict) and _p.get("confirmed"))
                st.caption(T(f"Participants in this session: {len(_fw_sel_parts)} (confirmed: {_fw_conf_parts}) — over-recruitment shows when Recruited is above Seats.",
                           f"ဒီ session မှာ participants: {len(_fw_sel_parts)} ယောက် (confirmed: {_fw_conf_parts} ယောက်) — Recruited က Seats ထက် များနေရင် ပိုခေါ်ထားတာ။"))
            _im_rows = []
            for _p in _fw_sel_parts:
                if not isinstance(_p, dict):
                    continue
                _im_rows.append({FW_PARTICIPANT_LABELS[f]: str(_p.get(f, "") or "") for f in FW_PARTICIPANT_FIELDS if f != "confirmed"})
                _im_rows[-1]["Confirmed"] = bool(_p.get("confirmed"))
            _im_df = pd.DataFrame(_im_rows, columns=[FW_PARTICIPANT_LABELS[f] for f in FW_PARTICIPANT_FIELDS])
            _im_key = "fw_im_editor_" + re.sub(r"[^\w]+", "_", _fw_sel)
            _im_edited = st.data_editor(_im_df, num_rows="dynamic", use_container_width=True, key=_im_key,
                                         column_config={"Confirmed": st.column_config.CheckboxColumn(T("Confirmed", "Confirmed"))})
            if st.button(T("Save participants", "Participants သိမ်းမယ်"), key="fw_im_save", type="primary") or rfo.act_take("fw_im_save"):
                _new_parts = []
                for _i, _r in enumerate(_im_edited.to_dict("records")):
                    _old = _fw_sel_parts[_i] if _i < len(_fw_sel_parts) and isinstance(_fw_sel_parts[_i], dict) else {}
                    _nm = str(_r.get("Name") or "").strip()
                    _ph = str(_r.get("Phone") or "").strip()
                    if not _nm and not _ph and not str(_r.get("Age band") or "").strip():
                        continue
                    _np = {"screener": _old.get("screener") or {}}
                    for _f in FW_PARTICIPANT_FIELDS:
                        if _f == "confirmed":
                            _np["confirmed"] = bool(_r.get("Confirmed"))
                        else:
                            _np[_f] = str(_r.get(FW_PARTICIPANT_LABELS[_f]) or "").strip()
                    _new_parts.append(_np)
                _fw.setdefault("participants", {})[_fw_sel] = _new_parts
                save_fieldwork(_fw)
                _flash(T("Participants saved.", "Participants သိမ်းပြီးပြီ။"))
                st.rerun()
            with st.expander(T("Screener answers (from import)", "Screener အဖြေများ (import ကနေ)")):
                _any_scr = False
                for _p in _fw_sel_parts:
                    if isinstance(_p, dict) and _p.get("screener"):
                        _any_scr = True
                        st.write(f"- {_p.get('name') or _p.get('phone') or '?'}: " + "; ".join(f"{k}={v}" for k, v in _p["screener"].items()))
                if not _any_scr:
                    st.caption(T("No screener answers stored for this session.", "ဒီ session အတွက် screener အဖြေ မရှိသေးဘူး။"))
        st.markdown("**" + T("Import recruitment list (.xlsx)", "Recruitment list (.xlsx) import လုပ်မယ်") + "**")
        st.caption(T("One sheet per group. Columns: name, gender, age band, marital, education, occupation / job title, income band, phone, township — plus screener answers. Only rows in the file are imported; a row needs a name or a phone.",
                    "တစ်ဖွဲ့ကို sheet တစ်ခု။ ကော်လံ: name, gender, age band, marital, education, occupation / job title, income band, phone, township — ပြီးတော့ screener အဖြေတွေ။ File ထဲမှာ ရှိတဲ့ row ပဲ import လုပ်တယ်; row တစ်ခုမှာ name ဒါမှမဟုတ် phone ပါရမယ်။"))
        _fw_up = st.file_uploader(T("Upload a recruitment-list XLSX", "Recruitment-list XLSX တင်ပါ"), type=["xlsx"], key="fw_import")
        if _fw_up is not None and st.button(T("Import", "Import လုပ်မယ်"), key="fw_import_go"):
            _groups, _stats = import_recruitment_xlsx(_fw_up.getvalue())
            if _stats.get("error"):
                st.error(T(f"Could not read the file: {_stats['error']}", f"File ဖတ်မရဘူး: {_stats['error']}"))
            elif not _groups:
                st.warning(T("Nothing imported — no participant rows found in the file.", "ဘာမှ import မရဘူး — file ထဲမှာ participant row မတွေ့ဘူး။"))
            else:
                _plan_by_group = {}
                for _s in _fw_plan:
                    _plan_by_group[_s["group"].strip().lower()] = _fw_session_key(_s)
                _added = 0
                _unlinked = []
                for _sheet, _parts in _groups.items():
                    _key = _plan_by_group.get(_sheet.strip().lower())
                    if _key is None:
                        for _g, _k in _plan_by_group.items():
                            if _g and (_g in _sheet.strip().lower() or _sheet.strip().lower() in _g):
                                _key = _k
                                break
                    if _key is None:
                        _key = f"sheet|{_sheet}"
                        _unlinked.append(_sheet)
                    _existing = (_fw.get("participants") or {}).get(_key, [])
                    _seen = {(str(_p.get("name", "")).lower(), str(_p.get("phone", ""))) for _p in _existing if isinstance(_p, dict)}
                    for _p in _parts:
                        _pk = (str(_p.get("name", "")).lower(), str(_p.get("phone", "")))
                        if _pk in _seen:
                            continue
                        _seen.add(_pk)
                        _existing.append(_p)
                        _added += 1
                    _fw.setdefault("participants", {})[_key] = _existing
                save_fieldwork(_fw)
                # v3.29: the success AND the unlinked-sheets note below are both
                # wiped by the rerun — queue them together as one flash message.
                _imp_msg = T(f"Imported {_added} participants from {len(_groups)} sheet(s) ({_stats['skipped']} rows skipped).", f"Sheet {len(_groups)} ခုကနေ participants {_added} ယောက် import ပြီးပြီ (row {_stats['skipped']} ခု ကျော်သွားတယ်)။")
                if _unlinked:
                    _imp_msg += " " + T(f"Sheets not matching any planned group (kept as separate groups): {', '.join(_unlinked)}", f"Plan နဲ့ မကိုက်တဲ့ sheet တွေ (သပ်သပ် group အနေနဲ့ သိမ်းထားတယ်): {', '.join(_unlinked)}")
                _flash(_imp_msg)
                st.rerun()

        # ---- 4. Seating plan ----
        st.subheader(T("4. Seating plan", "၄။ Seating plan"))
        if _fw_plan:
            _sp_sel = st.selectbox(T("Session", "Session"), [_fw_session_key(s) for s in _fw_plan],
                                   format_func=lambda k: next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), k),
                                   key="fw_sp_session")
            _sp_sess = next((s for s in _fw_plan if _fw_session_key(s) == _sp_sel), None)
            _sp_parts = (_fw.get("participants") or {}).get(_sp_sel, [])
            _sp_conf = [p for p in _sp_parts if isinstance(p, dict) and p.get("confirmed")]
            st.caption(T(f"Confirmed participants: {len(_sp_conf)} of {len(_sp_parts)} — seats 1–6, spares 7–8. Empty seats stay blank.",
                        f"Confirmed participants: {len(_sp_parts)} ယောက်ထဲက {len(_sp_conf)} ယောက် — ထိုင်ခုံ ၁–၆, spare ၇–၈။ လွတ်နေတဲ့ ခုံက ဗလာပဲ ထားမယ်။"))
            _sp_name = f"seating_plan_session{_sp_sess['session']}.docx"
            if st.button(T("Export seating plan (.docx)", "Seating plan (.docx) ထုတ်မယ်"), key="fw_sp_export") or rfo.act_take("fw_sp_export"):
                _sp_out = NOTES_DIR / _sp_name
                seating_plan_to_docx(f"{current_project()} — FGD Seating Plan", _sp_sess, _sp_parts, _sp_out)
                store_upload_existing("notes", _sp_name)
                st.success(T("Seating plan exported.", "Seating plan ထုတ်ပြီးပြီ။"))
            if (NOTES_DIR / _sp_name).exists():
                st.download_button(T("Download seating plan (.docx)", "Seating plan (.docx) ဒေါင်းလုပ်ဆွဲမယ်"), data=(NOTES_DIR / _sp_name).read_bytes(), file_name=_sp_name, key="fw_sp_download")

    if _fw_tab == 0:
        # ---- 5. Survey data ----
        st.subheader(T("5. Survey data", "၅။ Survey ဒေတာ"))
        _sv_up = st.file_uploader(T("Upload a survey file (CSV / XLSX)", "Survey file တင်ပါ (CSV / XLSX)"), type=["csv", "xlsx"], key="fw_survey_upload")
        if _sv_up is not None and st.button(T("Save survey file", "Survey file သိမ်းမယ်"), key="fw_survey_save"):
            try:
                _sv_df = pd.read_csv(_sv_up) if _sv_up.name.lower().endswith(".csv") else pd.read_excel(_sv_up)
                _sv_safe = re.sub(r"[^\w\-.]+", "_", _sv_up.name).strip("_") or "survey.xlsx"
                store_write_bytes("notes", _sv_safe, _sv_up.getvalue())
                _fw["survey_files"] = [e for e in (_fw.get("survey_files") or []) if e.get("name") != _sv_safe]
                _fw["survey_files"].append({"name": _sv_safe, "rows": int(len(_sv_df)), "columns": int(len(_sv_df.columns)),
                                            "uploaded": datetime.datetime.now().strftime("%Y-%m-%d %H:%M")})
                save_fieldwork(_fw)
                _flash(T(f"Survey file saved: {_sv_safe} ({len(_sv_df)} rows, {len(_sv_df.columns)} columns).", f"Survey file သိမ်းပြီးပြီ: {_sv_safe} ({len(_sv_df)} rows, {len(_sv_df.columns)} columns)။"))
                st.rerun()
            except Exception as _e:
                st.error(T(f"Could not read the file: {_e}", f"File ဖတ်မရဘူး: {_e}"))
        if _fw.get("survey_files"):
            st.dataframe(pd.DataFrame(_fw["survey_files"]), use_container_width=True)
            for _sf in _fw["survey_files"]:
                _sf_path = NOTES_DIR / str(_sf.get("name", ""))
                if _sf_path.exists():
                    st.download_button(T(f"Download {_sf.get('name')}", f"{_sf.get('name')} ဒေါင်းလုပ်ဆွဲမယ်"), data=_sf_path.read_bytes(), file_name=str(_sf.get("name")), key=f"fw_sv_dl_{_sf.get('name')}")
        else:
            st.caption(T("No survey files saved yet.", "Survey file မရှိသေးဘူး။"))
        if st.button(T("Open Quantitative Analysis", "Quantitative Analysis ဖွင့်မယ်"), key="fw_goto_quant"):
            st.session_state["page"] = "Quantitative Analysis"
            st.rerun()
        st.caption(T("Analysis itself runs on the Quantitative Analysis page — this section only stores the files and their counts.",
                    "ခွဲခြမ်းစိတ်ဖြာမှုက Quantitative Analysis page မှာ လုပ်တယ် — ဒီနေရာက file တွေ သိမ်းပြီး အရေအတွက် ပြပေးရုံပဲ။"))

    if _fw_tab == 2:
        # ---- 6. Field notes ----
        st.subheader(T("6. Field notes", "၆။ ကွင်းဆင်းမှတ်စု"))
        _fn_sess_opts = [""] + [_fw_session_key(s) for s in _fw_plan]
        _fn_sess = st.selectbox(T("Session", "Session"), _fn_sess_opts,
                                format_func=lambda k: T("(whole project)", "(project တစ်ခုလုံး)") if not k else next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), k),
                                key="fw_fn_session")
        _fn_text = st.text_area(T("Note", "မှတ်စု"), key="fw_fn_text", height=120)
        if st.button(T("Save note", "မှတ်စု သိမ်းမယ်"), key="fw_fn_save", type="primary"):
            if not _fn_text.strip():
                st.warning(T("Nothing to save — the note is empty.", "သိမ်းစရာ မရှိဘူး — မှတ်စု ဗလာဖြစ်နေတယ်။"))
            else:
                _fw.setdefault("notes", []).append({"session": _fn_sess, "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"), "text": _fn_text.strip()})
                save_fieldwork(_fw)
                st.session_state.pop("fw_fn_text", None)
                _flash(T("Note saved.", "မှတ်စု သိမ်းပြီးပြီ။"))
                st.rerun()
        _fn_list = [n for n in reversed(_fw.get("notes", [])) if not _fn_sess or n.get("session") == _fn_sess]
        if _fn_list:
            for _n in _fn_list:
                _fn_when = str(_n.get("timestamp", ""))
                _fn_sess_label = next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == _n.get("session", "")), "") if _n.get("session") else ""
                st.write(f"- {_fn_when}" + (f" · {_fn_sess_label}" if _fn_sess_label else "") + f" — {str(_n.get('text', ''))}")
        else:
            st.caption(T("No notes yet.", "မှတ်စု မရှိသေးဘူး။"))

        # ---- 7. F2F discussion ----
        st.subheader(T("7. F2F discussion", "၇။ F2F discussion"))
        if _fw_plan:
            _f2f_sel = st.selectbox(T("Session", "Session"), [_fw_session_key(s) for s in _fw_plan],
                                    format_func=lambda k: next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), k),
                                    key="fw_f2f_session")
            _f2f_sess = next((s for s in _fw_plan if _fw_session_key(s) == _f2f_sel), None)
            _f2f_parts = (_fw.get("participants") or {}).get(_f2f_sel, [])
            _f2f_conf = sum(1 for _p in _f2f_parts if isinstance(_p, dict) and _p.get("confirmed"))
            st.write(T(f"Participants: {len(_f2f_parts)} (confirmed: {_f2f_conf}) · Moderator: {_f2f_sess['moderator'] or '—'} · Venue: {_f2f_sess['venue'] or '—'}",
                       f"Participants: {len(_f2f_parts)} ယောက် (confirmed: {_f2f_conf} ယောက်) · Moderator: {_f2f_sess['moderator'] or '—'} · Venue: {_f2f_sess['venue'] or '—'}"))
            if _f2f_parts:
                st.dataframe(pd.DataFrame([{FW_PARTICIPANT_LABELS[f]: str(_p.get(f, "") or "") for f in FW_PARTICIPANT_FIELDS if f != "confirmed"} for _p in _f2f_parts if isinstance(_p, dict)]), use_container_width=True)
            _dg_path = NOTES_DIR / "discussion_guide.txt"
            with st.expander(T("Discussion Guide", "Discussion Guide")):
                if _dg_path.exists():
                    st.text(_dg_path.read_text(encoding="utf-8"))
                else:
                    st.caption(T("No Discussion Guide saved yet — draft one on the Research Design page.", "Discussion Guide မသိမ်းရသေးဘူး — Research Design page မှာ ရေးပါ။"))
            with st.expander(T("Session notes", "Session မှတ်စုများ")):
                _f2f_notes = [n for n in (_fw.get("notes") or []) if n.get("session") == _f2f_sel]
                if _f2f_notes:
                    for _n in _f2f_notes:
                        st.write(f"- {str(_n.get('timestamp', ''))} — {str(_n.get('text', ''))}")
                else:
                    st.caption(T("No notes for this session yet.", "ဒီ session အတွက် မှတ်စု မရှိသေးဘူး။"))
            if st.button(T("Open Transcripts", "Transcripts ဖွင့်မယ်"), key="fw_goto_transcripts"):
                st.session_state["page"] = "Transcripts"
                st.rerun()

    if _fw_tab == 3:
        # ---- 9. Tracking (v3.86: was 8; shown after Record so each tab counts in order) ----
        st.subheader(T("9. Tracking", "၉။ Tracking"))
        # v4.11: read responses here — the Collect tab used to define
        # _resp_rows, but with `if` blocks (not st.tabs) only the open
        # tab's body runs.
        _resp_header, _resp_rows = read_responses()
        if not _fw_plan:
            st.caption(T("No fieldwork plan yet — tracking appears once sessions exist.", "Fieldwork Plan မရှိသေးဘူး — session ရှိလာရင် tracking ဒီမှာ ပေါ်မယ်။"))
        else:
            _resp_by_sess = {}
            for _r in _resp_rows:
                _resp_by_sess[str(_r.get("session", ""))] = _resp_by_sess.get(str(_r.get("session", "")), 0) + 1
            _trk_rows = []
            for _s in _fw_plan:
                _k = _fw_session_key(_s)
                _parts = (_fw.get("participants") or {}).get(_k, [])
                _trk_rows.append({"Session": _s["session"], "Group": _s["group"], "Date": _s["date"],
                                 "Seats": _s["seats"], "Recruited": _s["recruited"],
                                 "Confirmed (plan)": _s["confirmed"],
                                 "Confirmed participants": sum(1 for _p in _parts if isinstance(_p, dict) and _p.get("confirmed")),
                                 "Responses": _resp_by_sess.get(_k, 0),
                                 "Status": (_fw.get("session_status") or {}).get(_k, "Not started")})
            st.dataframe(pd.DataFrame(_trk_rows), use_container_width=True)
            _trk_sel = st.selectbox(T("Session", "Session"), [_fw_session_key(s) for s in _fw_plan],
                                    format_func=lambda k: next((_fw_session_label(s) for s in _fw_plan if _fw_session_key(s) == k), k),
                                    key="fw_trk_session")
            _trk_cur = (_fw.get("session_status") or {}).get(_trk_sel, "Not started")
            _trk_new = st.selectbox(T("Status", "Status"), FW_SESSION_STATUSES,
                                    index=FW_SESSION_STATUSES.index(_trk_cur) if _trk_cur in FW_SESSION_STATUSES else 0,
                                    key="fw_trk_status")
            if st.button(T("Save status", "Status သိမ်းမယ်"), key="fw_trk_save"):
                _fw.setdefault("session_status", {})[_trk_sel] = _trk_new
                save_fieldwork(_fw)
                _flash(T("Status saved.", "Status သိမ်းပြီးပြီ။"))
                st.rerun()
            st.caption(T(f"Responses: {_fw_counts['responses']} · Participants: {_fw_counts['participants']} · Notes: {_fw_counts['notes']} · Survey files: {_fw_counts['survey_files']}",
                        f"Responses: {_fw_counts['responses']} · Participants: {_fw_counts['participants']} · Notes: {_fw_counts['notes']} · Survey files: {_fw_counts['survey_files']}"))

    if _fw_tab == 2:
        # ---- 8. Record (existing chunk recorder — unchanged; v3.86: was 9) ----
        st.subheader(T("8. Record", "၈။ အသံသွင်းခြင်း"))
        st.caption(T("Record one chunk at a time. 15 min per chunk.", "Chunk တစ်ခုချင်း record လုပ်ပါ။ 15 မိနစ် တစ်ပိုင်း။"))
        st.info(T("Allow mic when asked. Many voices → separation gets worse.", "Mic ခွင့်ပေးပါ။ လူများရင် speaker ခွဲတာ အားနည်းမယ်။"))

        session_name = st.text_input(T("Session name", "Session နာမည်"), value="fgd_01", key="fgd_session")
        session_name = re.sub(r"[^\w\-]+", "_", session_name.strip()) or "fgd_01"

        def session_chunk_files():
            files = []
            for f in AUDIO_DIR.glob(f"{session_name}(*).wav"):
                m = re.search(r"\((\d+)\)\.wav$", f.name)
                if m:
                    files.append((int(m.group(1)), f))
            return sorted(files)

        chunks = session_chunk_files()
        if chunks:
            st.write(f"Chunks: {len(chunks)}")
            for n, f in chunks:
                txt = OUTPUT_DIR / (f.stem + ".txt")
                status = "✓ transcribed" if txt.exists() else "pending"
                st.write(f"- Chunk {n}: {f.name} — {status}")
        else:
            st.info(T("No chunks yet — record one below.", "Chunk မရှိသေးဘူး — အောက်မှာ record လုပ်ပါ။"))

        audio_data = st.audio_input(T("Record a chunk (about 15 min)", "Record a chunk (15 မိနစ် လောက်)"))
        if audio_data is not None:
            audio_bytes = audio_data.read()
            audio_hash = hashlib.sha256(audio_bytes).hexdigest()
            record_key = (current_project(), session_name, audio_hash)
            if st.session_state.get("last_recorded_key") != record_key:
                next_n = (chunks[-1][0] + 1) if chunks else 1
                chunk_path = AUDIO_DIR / f"{session_name}({next_n}).wav"
                store_write_bytes("audio", chunk_path.name, audio_bytes)
                st.session_state["last_recorded_key"] = record_key
                st.session_state["last_chunk"] = (current_project(), session_name, chunk_path.name)
                # v3.29: both messages below are wiped by the rerun — collect
                # them and flash once (the error case flashes as an error).
                _rec_msgs = [f"Saved: {chunk_path.name}"]
                txt_path = OUTPUT_DIR / (chunk_path.stem + ".txt")
                with st.spinner(T(f"Transcribing chunk {next_n}... (long audio can take a few minutes)", f"Chunk {next_n} ကို transcribing... (audio ကြာရင် မိနစ်အနည်းငယ် ကြာနိုင်တယ်)")):
                    text, model = transcribe_audio(chunk_path)
                if text:
                    store_write_text("transcripts", txt_path.name, text)
                    _rec_msgs.append(f"Done — model: {model}")
                    _flash(" ".join(_rec_msgs))
                else:
                    _flash(T(f"Failed: {model} — retry with Transcribe pending below.", f"Failed: {model} — အောက်က Transcribe pending နဲ့ ပြန်လုပ်လို့ရတယ်။"), kind="error")
                st.rerun()
            else:
                st.caption(T(f"This chunk is already saved: {st.session_state.get('last_chunk')}", f"ဒီ chunk က သိမ်းပြီးသား: {st.session_state.get('last_chunk')}"))
                last_info = st.session_state.get("last_chunk", ())
                last_name = last_info[2] if len(last_info) == 3 and last_info[:2] == (current_project(), session_name) else ""
                txt_path = OUTPUT_DIR / (Path(last_name).stem + ".txt") if last_name else None
                if last_name and txt_path.exists():
                    with st.expander(T("View transcript", "Transcript ကြည့်ပါ")):
                        st.text(txt_path.read_text(encoding="utf-8"))

        pending_chunks = [(n, f) for n, f in session_chunk_files() if not (OUTPUT_DIR / (f.stem + ".txt")).exists()]
        if pending_chunks and st.button(T("Transcribe pending chunks", "Transcribe pending chunks")):
            for n, f in pending_chunks:
                with st.spinner(f"Transcribing chunk {n}..."):
                    text, model = transcribe_audio(f)
                if text:
                    store_write_text("transcripts", f.stem + ".txt", text)
                    st.success(f"Done — chunk {n} ({model})")
                else:
                    st.error(f"Failed — chunk {n}: {model}")
                    if "429" in model:
                        st.warning(T("429 — quota is full, try again later.", "429 — quota ပြည့်နေတယ်, နောက်မှ ပြန်လုပ်။"))
                        break

elif page == "Upload & Transcribe":
    # v3.60 fix F1: page body restored from v3.47 (bda6fc7e); it was dropped in 127000c8.
    st.title(T("Upload & Transcribe", "Upload နဲ့ Transcript လုပ်ခြင်း"))
    _mobile_better_on_computer_note("audio")

    uploaded = st.file_uploader(T("Upload an audio file (mp3 / wav / m4a)", "Audio file တင်ပါ (mp3 / wav / m4a)"), type=["mp3", "wav", "m4a"], key="dc_audio_upload")
    audio_path = None
    if uploaded is not None:
        safe_name = Path(uploaded.name).name
        if safe_name != uploaded.name or safe_name in {"", ".", ".."}:
            st.error(T("Invalid file name.", "ဖိုင်အမည် မမှန်ပါ။"))
            st.stop()
        audio_path = _safe_storage_path("audio", safe_name)
        # v3.60: key on the upload itself (file_id), so the bytes are hashed
        # once per upload, not on every rerun.
        upload_key = (current_project(), safe_name, getattr(uploaded, "file_id", None) or uploaded.size)
        if st.session_state.get("last_audio_upload") != upload_key:
            # v3.60: a DIFFERENT recording with the same name is already saved
            # (phone recorders reuse names). Do not replace it silently.
            if audio_path.exists() and _file_sha256(audio_path) != hashlib.sha256(uploaded.getbuffer()).hexdigest():
                st.error(T(f"Not saved. A different audio file named '{safe_name}' already exists in this project. Rename your file and upload it again, so the earlier recording is not replaced.",
                           f"မသိမ်းလိုက်ပါ။ '{safe_name}' နာမည်နဲ့ မတူတဲ့ audio ဖိုင် ဒီ project ထဲမှာ ရှိပြီးသားပါ။ အရင်အသံဖိုင် အစားမထိုးမိအောင် ဖိုင်နာမည်ပြောင်းပြီး ပြန်တင်ပါ။"))
                audio_path = None
            else:
                store_write_bytes("audio", safe_name, uploaded.getbuffer())
                st.session_state["last_audio_upload"] = upload_key
        if audio_path is not None:
            st.caption(T(f"Saved: {uploaded.name}", f"သိမ်းပြီး: {uploaded.name}"))
    else:
        existing = sorted(AUDIO_DIR.glob("*.mp3")) + sorted(AUDIO_DIR.glob("*.wav")) + sorted(AUDIO_DIR.glob("*.m4a"))
        if existing:
            audio_names = [f.name for f in existing]
            audio_selected = st.selectbox(T("Choose an existing audio file", "ရှိပြီးသား audio ရွေးပါ"), audio_names, key="dc_audio_existing")
            audio_path = AUDIO_DIR / audio_selected
        else:
            st.info(T("No audio file yet — upload one first.", "Audio file မရှိသေးပါ — အရင် upload လုပ်ပါ။"))

    # v4.00: transcription mode — IDI (2 speakers, unchanged) or FGD
    # (up to 8 speakers + timestamps). Persists per session via the key.
    _transcribe_mode = st.radio(T("Transcription mode", "Transcribe ပုံစံ"),
                                ["idi", "fgd"],
                                format_func=lambda v: T("IDI — 2 speakers (Respondent / Moderator)", "IDI — ၂ ယောက် (ဖြေသူ / မေးသူ)") if v == "idi" else T("FGD — up to 8 speakers + timestamps", "FGD — ၈ ယောက်ထိ + နာရီမှတ်"),
                                horizontal=True, key="transcribe_mode")
    if audio_path is not None and st.button("Transcribe"):
        with st.spinner(T("Transcribing... (long audio can take a few minutes)", "Transcribing... (audio ကြာရင် မိနစ်အနည်းငယ် ကြာနိုင်တယ်)")):
            # v4.06: long files go through parallel chunks (faster).
            text, model, _ = transcribe_audio_fast(audio_path, mode=_transcribe_mode)
        if text:
            out_file = store_write_text("transcripts", audio_path.stem + ".txt", text)
            st.success(f"Done — model: {model}")
            st.caption(T(f"Saved: {out_file.name} — you can reopen it on the Transcripts page.", f"Saved: {out_file.name} — Transcripts page မှာ ပြန်ဖွင့်လို့ရတယ်။"))
        else:
            st.error(f"Failed: {model}")

    # v3.99: per-file delete for audio, one at a time — same rule as
    # transcripts: confirm first, save to Drive / download first.
    st.divider()
    st.subheader(T("Audio files in this project", "ဒီ project ထဲက audio ဖိုင်များ"))
    _del_audio_files = sorted(AUDIO_DIR.glob("*.mp3")) + sorted(AUDIO_DIR.glob("*.wav")) + sorted(AUDIO_DIR.glob("*.m4a"))
    if not _del_audio_files:
        st.caption(T("No audio files yet.", "Audio ဖိုင် မရှိသေးပါ။"))
    for _af in _del_audio_files:
        _ac1, _ac2 = st.columns([4, 1])
        with _ac1:
            st.write(_af.name)
        with _ac2:
            if st.button(T("Delete", "ဖျက်မယ်"), key=f"del_file_Upload_audio_{re.sub(r'[^\w]+', '_', _af.name)}"):
                st.session_state[_DELETE_FILE_TARGET_KEY] = {"page": "Upload", "dir_key": "audio", "name": _af.name}
                st.rerun()
    _render_delete_file_confirm("Upload")
elif page == "Batch Processing":
    # v3.97: Drive-pull batch queue. Old behaviour (button "Transcribe next
    # 5" on local files, stop on 429, press again) is replaced by a queue
    # that remembers everything in Drive: add Drive audio files, Start/Resume
    # runs them one at a time, quota pauses the batch by itself, analysis
    # waits until every queued transcript is done. Audio files are never
    # moved or deleted; only transcripts are written.
    st.title(T("Batch Processing", "Batch လုပ်ဆောင်ခြင်း"))
    st.caption(T("Drive audio files → transcripts, one at a time, automatically. Quota runs out → the batch waits and resumes later. Analysis runs only when every queued transcript is done.",
                 "Drive က audio တွေ → transcript တွေ, တစ်ပွဲချင်း အလိုအလျောက်။ Quota ကုန်ရင် batch ရပ်စောင့်ပြီး နောက်မှ ဆက်လုပ်မယ်။ Queue ထဲက transcript အားလုံး ပြီးမှ analysis လုပ်လို့ရမယ်။"))
    _mobile_better_on_computer_note("audio")
    _bq = load_batch_queue()
    _bq_items = _bq.get("items", [])
    _bq_incomplete, _bq_missing = batch_queue_status(_bq)
    _bq_done_n = sum(1 for _it in _bq_items if _it.get("status") == "done")
    st.write(T(f"Queue: {len(_bq_items)} file(s) | Done: {_bq_done_n} | Remaining: {len(_bq_items) - _bq_done_n}",
               f"Queue: {len(_bq_items)} file | ပြီးပြီ: {_bq_done_n} | ကျန်သေးတယ်: {len(_bq_items) - _bq_done_n}"))

    # --- 1. Add audio files to the queue (Drive first; local when Drive is off) ---
    st.subheader(T("1 · Add audio files to the queue", "၁ · Queue ထဲ audio ထည့်မယ်"))
    _queued_names = {it.get("name") for it in _bq_items}
    _done_stems = {f.stem for f in get_transcript_files()}
    if drive_available():
        _drive_audio = batch_drive_audio_files()
        _addable = [f for f in _drive_audio
                    if f.get("name") not in _queued_names and Path(f["name"]).stem not in _done_stems]
        if not _drive_audio:
            st.info(T("No audio in this project's Drive audio folder yet — upload the FGD files to Google Drive → ResearchFlow Office → <project> → audio, then come back.",
                      "ဒီ project ရဲ့ Drive audio folder ထဲမှာ audio မရှိသေးဘူး — FGD ဖိုင်တွေကို Google Drive → ResearchFlow Office → <project> → audio ထဲ တင်ပြီးမှ ပြန်လာပါ။"))
        else:
            if not _addable:
                st.caption(T("All Drive audio files are already queued or transcribed.",
                             "Drive က audio အားလုံး queue ထဲရှိပြီးသား / transcribe ပြီးသားပါ။"))
            _pick = st.multiselect(T("Pick audio files from Drive", "Drive ကနေ audio ရွေးပါ"),
                                   [f["name"] for f in _addable], key="batch_drive_pick")
            if _pick and st.button(T("Add to queue", "Queue ထဲ ထည့်မယ်"), key="batch_add_drive"):
                _by_name = {f["name"]: f for f in _drive_audio}
                _added, _skipped = batch_add_files([_by_name[n] for n in _pick], [])
                if _added:
                    st.success(T(f"Added to queue: {', '.join(_added)}", f"Queue ထဲ ထည့်ပြီးပြီ: {', '.join(_added)}"))
                if _skipped:
                    st.caption(T(f"Skipped (already queued or transcribed): {', '.join(_skipped)}",
                                 f"မထည့်ဘူး (queue ထဲရှိပြီးသား / transcribe ပြီးသား): {', '.join(_skipped)}"))
                st.rerun()
            # v3.99: per-file delete for Drive audio, one at a time — same
            # rule as transcripts: confirm first, save to Drive / download
            # first. Deleting an audio file also drops it from the queue.
            st.divider()
            st.caption(T("Drive audio files in this project — delete one at a time from here.",
                         "ဒီ project ရဲ့ Drive audio ဖိုင်များ — ဒီမှာ တစ်ခု ချင်း ဖျက်လို့ရတယ်။"))
            for _df in _drive_audio:
                _dc1, _dc2 = st.columns([4, 1])
                with _dc1:
                    st.write(_df.get("name", "?"))
                with _dc2:
                    _dname = str(_df.get("name", ""))
                    if st.button(T("Delete", "ဖျက်မယ်"), key=f"del_file_Batch_audio_{re.sub(r'[^\w]+', '_', _dname)}"):
                        st.session_state[_DELETE_FILE_TARGET_KEY] = {"page": "Batch", "dir_key": "audio", "name": _dname}
                        st.rerun()
    else:
        _local_audio = sorted(AUDIO_DIR.glob("*.mp3")) + sorted(AUDIO_DIR.glob("*.wav")) + sorted(AUDIO_DIR.glob("*.m4a"))
        _addable_local = [f.name for f in _local_audio
                          if f.name not in _queued_names and f.stem not in _done_stems]
        if not _local_audio:
            st.info(T("No audio file yet — upload one on the Upload & Transcribe page.",
                      "Audio file မရှိသေးပါ — Upload & Transcribe page မှာ upload လုပ်ပါ။"))
        else:
            _pick_local = st.multiselect(T("Pick audio files from this app", "ဒီ app ထဲက audio ရွေးပါ"),
                                         _addable_local, key="batch_local_pick")
            if _pick_local and st.button(T("Add to queue", "Queue ထဲ ထည့်မယ်"), key="batch_add_local"):
                _added, _skipped = batch_add_files([], _pick_local)
                if _added:
                    st.success(T(f"Added to queue: {', '.join(_added)}", f"Queue ထဲ ထည့်ပြီးပြီ: {', '.join(_added)}"))
                if _skipped:
                    st.caption(T(f"Skipped (already queued or transcribed): {', '.join(_skipped)}",
                                 f"မထည့်ဘူး (queue ထဲရှိပြီးသား / transcribe ပြီးသား): {', '.join(_skipped)}"))
                st.rerun()

    _render_delete_file_confirm("Batch")

    # --- 2. Queue status ---
    st.subheader(T("2 · Queue", "၂ · Queue"))
    st.caption(T("Removing a file from the queue only removes it from the queue — the Drive audio file and any transcript stay as they are.",
                 "Queue ထဲက ဖျက်တာက queue ထဲက ပဲ ဖျက်တာ — Drive audio ဖိုင် / transcript တွေ အတိုင်းကျန်တယ်။"))
    if not _bq_items:
        st.info(T("Queue is empty — add audio files above.", "Queue ဗလာဖြစ်နေတယ် — အပေါ်မှာ audio ထည့်ပါ။"))
    else:
        for _it in _bq_items:
            _c1, _c2, _c3 = st.columns([4, 3, 1])
            with _c1:
                _tname = f" → {_it.get('transcript')}" if _it.get("transcript") else ""
                st.write(f"- {_it.get('name', '?')}{_tname}")
            with _c2:
                st.write(batch_status_label(_it))
            with _c3:
                if _it.get("status") in ("waiting", "quota-wait", "failed"):
                    if st.button(T("Remove", "ဖျက်မယ်"), key=f"batch_remove_{_it.get('name', '?')}"):
                        _q2 = load_batch_queue()
                        _q2["items"] = [x for x in _q2.get("items", []) if x.get("name") != _it.get("name")]
                        save_batch_queue(_q2)
                        st.rerun()
        if _bq_done_n:
            if st.button(T("Clear done items from the queue", "ပြီးသား file တွေ queue ထဲက ရှင်းမယ်"), key="batch_clear_done"):
                _q3 = load_batch_queue()
                _q3["items"] = [x for x in _q3.get("items", []) if x.get("status") != "done"]
                save_batch_queue(_q3)
                st.rerun()

    # --- 3. Run the batch ---
    st.subheader(T("3 · Run the batch", "၃ · Batch လုပ်မယ်"))
    # v4.00: transcription mode for the batch — FGD by default (the
    # batch case is 2-hour FGDs); IDI is one tap back. Shown here, above
    # the queue state, so the mode is visible before the batch starts.
    _batch_mode = st.radio(T("Transcription mode", "Transcribe ပုံစံ"),
                           ["fgd", "idi"],
                           format_func=lambda v: T("FGD — up to 8 speakers + timestamps", "FGD — ၈ ယောက်ထိ + နာရီမှတ်") if v == "fgd" else T("IDI — 2 speakers (Respondent / Moderator)", "IDI — ၂ ယောက် (ဖြေသူ / မေးသူ)"),
                           horizontal=True, key="batch_transcribe_mode")
    if not _bq_items:
        st.caption(T("Add audio files first, then start the batch.",
                     "အရင် audio ထည့်ပါ၊ ပြီးမှ batch စလုပ်ပါ။"))
    elif not _bq_incomplete:
        st.success(T("All queued files are transcribed — you can run analysis now.",
                     "Queue ထဲက file အားလုံး transcript ပြီးပြီ — analysis လုပ်လို့ရပြီ။"))
    else:
        st.write(T(f"Still to transcribe ({len(_bq_missing)}): {', '.join(_bq_missing)}",
                   f"Transcribe လုပ်ဖို့ ကျန်သေးတယ် ({len(_bq_missing)}): {', '.join(_bq_missing)}"))
        _resume_label = T("Resume batch", "Batch ဆက်လုပ်မယ်") if _bq_done_n else T("Start batch", "Batch စလုပ်မယ်")
        if st.button(_resume_label, key="batch_run"):
            _box = st.empty()
            _summary = batch_run_queue(load_batch_queue(), _box, mode=_batch_mode)
            if _summary["quota_stopped"]:
                _qitem = _summary["quota_stopped"]
                st.warning(T(f"Quota is full — batch paused at '{_qitem.get('name')}'. {batch_status_label(_qitem)}",
                             f"quota ပြည့်နေတယ် — '{_qitem.get('name')}' မှာ batch ရပ်လိုက်ပြီ။ {batch_status_label(_qitem)}"))
            elif _summary["incomplete"]:
                st.info(T(f"Batch stopped — still to transcribe: {', '.join(_summary['missing'])}",
                          f"Batch ရပ်သွားပြီ — ကျန်သေးတယ်: {', '.join(_summary['missing'])}"))
            else:
                st.success(T("Batch complete — all queued transcripts are done. You can run analysis now.",
                             "Batch ပြီးပြီ — queue ထဲက transcript အားလုံး ပြီးပြီ။ Analysis လုပ်လို့ရပြီ။"))
            st.rerun()
        st.caption(T("Keep this page open while the batch runs — if it closes, reopen and press Resume; nothing already done is lost. Quota runs out → the batch pauses by itself; press Resume when the wait time has passed.",
                     "Batch လုပ်နေတုန်း ဒီ page ကို ဖွင့်ထားပါ — ပိတ်သွားရင် ပြန်ဖွင့်ပြီး Resume နှိပ်ပါ, ပြီးသားတွေ မပျောက်ဘူး။ Quota ကုန်ရင် batch က အလိုအလျောက် ရပ်စောင့်မယ်; စောင့်ချိန် ပြည့်မှ Resume နှိပ်ပါ။"))
elif page == "Upload & Split":
    st.title(T("Upload & Split", "Upload နဲ့ ခွဲခြင်း"))
    _mobile_better_on_computer_note("audio")
    st.caption(T("Split a long audio (recorded on a device) into 15-minute chunks → then transcribe with Batch Processing.", "အရှည်ကြီး audio (device နဲ့ record လုပ်ထားတာ) ကို 15 မိနစ် အပိုင်းတွေ ခွဲ → ပြီးမှ Batch Processing နဲ့ transcribe လုပ်."))
    st.info(T("Needs ffmpeg for mp3/m4a. WAV works without it.", "mp3/m4a ဆို ffmpeg လိုတယ်။ WAV ဆို မလိုဘူး။"))

    src_mode = st.radio(T("Where is the audio from?", "Audio ဘယ်ကယူမလဲ"), ["upload", "existing"], format_func=lambda v: T("Upload", "Upload လုပ်မယ်") if v == "upload" else T("Choose an existing file", "ရှိပြီးသား file ရွေးမယ်"), horizontal=True)
    src_path = None
    if src_mode == "upload":
        up = st.file_uploader(T("Upload an audio file (mp3 / wav / m4a)", "Audio file တင်ပါ (mp3 / wav / m4a)"), type=["mp3", "wav", "m4a"], key="split_upload")
        if up is not None:
            # v3.60 fix F7: after a split the original is moved to
            # audio/originals/, but the uploader still holds the file, so the
            # next rerun saved it into audio/ again. Remember the split upload.
            _split_key = (current_project(), up.name, getattr(up, "file_id", None) or up.size)
            if st.session_state.get("split_done_upload") == _split_key:
                st.caption(T(f"Already split: {up.name} (original kept in audio/originals/). Upload another file to split again.",
                             f"ခွဲပြီးသား: {up.name} (မူရင်းက audio/originals/ ထဲမှာ)။ ထပ်ခွဲချင်ရင် file အသစ် တင်ပါ။"))
            else:
                src_path = AUDIO_DIR / up.name
                if not src_path.exists():
                    store_write_bytes("audio", up.name, up.getbuffer())
                st.caption(f"Saved: {up.name}")
    else:
        existing = sorted(AUDIO_DIR.glob("*.mp3")) + sorted(AUDIO_DIR.glob("*.wav")) + sorted(AUDIO_DIR.glob("*.m4a"))
        if existing:
            sel = st.selectbox(T("Choose audio", "Audio ရွေးပါ"), [f.name for f in existing], key="split_existing")
            src_path = AUDIO_DIR / sel
        else:
            st.info(T("No audio file yet — upload one first.", "Audio file မရှိသေးပါ — အရင် upload လုပ်ပါ။"))

    if src_path is not None:
        dur = audio_duration(src_path)
        if dur:
            st.caption(T(f"Duration: {dur / 60:.1f} min", f"Duration: {dur / 60:.1f} မိနစ်"))
        chunk_min = st.selectbox(T("Minutes per chunk", "တစ်ပိုင်း ဘယ်လောက် မိနစ်"), [10, 15], index=1, key="split_len")
        if st.button(T("Split into chunks", "အပိုင်းတွေ ခွဲမယ်")):
            with st.spinner("Splitting..."):
                chunks, err = split_audio(src_path, chunk_min)
            if err:
                st.error(f"Failed: {err}")
                if "ffmpeg" in err:
                    st.info("PowerShell မှာ ဒါ run လုပ်ပြီး ffmpeg install လုပ်ပါ (ပြီးရင် PowerShell အသစ်ဖွင့်): winget install ffmpeg")
            elif chunks:
                st.success(f"Done — {len(chunks)} chunks:")
                for c in chunks:
                    st.write(f"- {c.name}")
                    store_upload_existing("audio", c.name)
                orig_dir = AUDIO_DIR / "originals"
                orig_dir.mkdir(exist_ok=True)
                shutil.move(str(src_path), str(orig_dir / src_path.name))
                drive_move_to_originals(src_path.name)
                if src_mode == "upload" and up is not None:
                    st.session_state["split_done_upload"] = _split_key  # v3.60 F7
                st.caption(T("Original file moved to audio/originals/ — the chunks are now in Batch Processing.", "မူရင်း file ကို audio/originals/ ထဲ ရွှေ့ပြီးပြီ — Batch Processing မှာ chunks တွေ ပေါ်နေပြီ။"))
            else:
                st.warning(T("No chunks — the file may be shorter than one chunk.", "Chunk မထွက်ဘူး — file က chunk တစ်ပိုင်းထက် တိုနေလို့ဖြစ်နိုင်တယ်။"))

elif page == "Transcripts":
    st.title(T("Transcripts", "Transcript များ"))

    st.subheader(T("Merge chunks — full transcript", "Chunk တွေ ပေါင်း — full transcript"))
    groups = get_chunk_groups()
    multi_groups = {k: v for k, v in groups.items() if len(v) > 1}
    if multi_groups:
        for key, files_in_group in sorted(multi_groups.items()):
            merged = MERGED_DIR / f"{key}_full.txt"
            status = "✓ merged" if merged.exists() else f"{len(files_in_group)} chunks"
            with st.expander(f"{key}: {status}"):
                for i, f in enumerate(files_in_group, start=1):
                    st.write(f"{i}. {f.name}")
        if st.button(T("Merge all into full transcripts", "Full transcript ဖြစ်အောင် အကုန် Merge လုပ်မယ်"), key="tr_merge_all") or rfo.act_take("tr_merge_all"):
            for key, files_in_group in sorted(multi_groups.items()):
                parts = []
                for i, f in enumerate(files_in_group, start=1):
                    parts.append(f"--- chunk {i} ({f.name}) ---\n")
                    parts.append(f.read_text(encoding="utf-8"))
                out = store_write_text("merged", f"{key}_full.txt", "\n\n".join(parts))
            st.success(T("Merged — full transcripts ready in output/merged/", "Merge ပြီးပြီ — full transcript တွေ output/merged/ မှာ အဆင်သင့်ဖြစ်ပြီ။"))
    else:
        st.info(T("No interview with many chunks.", "Chunk အများကြီး ရှိတဲ့ interview မရှိဘူး။"))

    st.divider()

    st.subheader(T("Full transcripts (merged)", "Full transcript များ (merge ပြီးသား)"))
    merged_files = sorted(MERGED_DIR.glob("*_full.txt"), key=lambda f: f.name)
    if merged_files:
        for file in merged_files:
            with st.expander(file.name):
                st.text(file.read_text(encoding="utf-8"))
                if st.button(T("Delete this file", "ဒီဖိုင် ဖျက်မယ်"), key=f"del_file_Transcripts_merged_{re.sub(r'[^\w]+', '_', file.name)}"):
                    st.session_state[_DELETE_FILE_TARGET_KEY] = {"page": "Transcripts", "dir_key": "merged", "name": file.name}
                    st.rerun()
    else:
        # v3.21: the old text told the user to press a Merge button that does
        # not exist when there are no multi-chunk groups — say which case it is.
        if multi_groups:
            st.info(T("No merged transcript yet — press the Merge button above.", "Merge မလုပ်ရသေးဘူး — အပေါ်က Merge ခလုတ် နှိပ်ပါ။"))
        else:
            st.info(T("Nothing to merge — each transcript here is already a full transcript.", "Merge လုပ်စရာ မရှိဘူး — ဒီမှာရှိတဲ့ transcript တစ်ခုချင်းစီက full transcript ဖြစ်ပြီးသား။"))

    st.divider()

    files = get_transcript_files()

    if files:
        _up_sources = _load_transcript_sources()
        for file in files:
            with st.expander(file.name):
                if _up_sources.get(file.name, {}).get("source") == "uploaded":
                    st.caption(T("Uploaded transcript — saved exactly as given, not transcribed in the app.",
                                 "တင်ထားတဲ့ transcript — ပေးတဲ့အတိုင်း သိမ်းထားတာ, app ထဲမှာ transcribe လုပ်ထားတာ မဟုတ်ဘူး။"))
                st.text(file.read_text(encoding="utf-8"))
                if st.button(T("Delete this file", "ဒီဖိုင် ဖျက်မယ်"), key=f"del_file_Transcripts_transcripts_{re.sub(r'[^\w]+', '_', file.name)}"):
                    st.session_state[_DELETE_FILE_TARGET_KEY] = {"page": "Transcripts", "dir_key": "transcripts", "name": file.name}
                    st.rerun()
    else:
        st.warning(T("No transcript file found yet.", "Transcript ဖိုင် မတွေ့ရှိသေးပါ။"))

    st.divider()

    # v4.07: bring a transcript you already have — upload a .txt file or
    # paste the text. Saved verbatim as a normal transcript file, so it
    # appears in the list above and in Market Analysis selection, and counts
    # for 3.1. One transcript per save — no bulk.
    st.subheader(T("Add a transcript you already have", "ရှိပြီးသား transcript ထည့်မယ်"))
    st.caption(T("Upload a .txt file or paste the text — saved exactly as given, never edited. It then works like any transcribed file: analysis, Data Cleansing, and Stage 3 counts it.",
                 "TXT ဖိုင် တင်မယ်, ဒါမှမဟုတ် စာသား ကူးထည့်မယ် — ပေးတဲ့အတိုင်း အတိအကျ သိမ်းမယ်, မပြင်ဘူး။ ပြီးရင် transcribe လုပ်ထားတဲ့ ဖိုင်လိုပဲ သုံးလို့ရမယ်: analysis, Data Cleansing, အဆင့် ၃ မှာ ရေတွက်မယ်။"))
    _up_mode = st.radio(T("Type", "အမျိုးအစား"), ["FGD", "IDI"], index=0, horizontal=True, key="up_tr_mode")
    _up_tab_file, _up_tab_paste = st.tabs([
        T("Upload a .txt file", "TXT ဖိုင် တင်မယ်"),
        T("Paste text", "စာသား ကူးထည့်မယ်"),
    ])
    with _up_tab_file:
        _up_file = st.file_uploader(T("Choose a transcript .txt file", "Transcript TXT ဖိုင် ရွေးပါ"),
                                    type=["txt"], key="up_tr_file")
        if _up_file:
            # office30: prefill "Save as" from the file name via session
            # state (a keyed widget ignores a changing value=).
            st.session_state["up_tr_file_name"] = _upload_name_prefill(
                st.session_state.get("up_tr_file_name", ""),
                st.session_state.get("up_tr_file_name_auto", ""),
                _up_file.name)
            st.session_state["up_tr_file_name_auto"] = _sanitize_transcript_name(_up_file.name)
        _up_file_name = st.text_input(T("Save as", "သိမ်းမယ့် နာမည်"),
                                      placeholder="FGD1", key="up_tr_file_name")
        if st.button(T("Save transcript", "Transcript သိမ်းမယ်"), key="up_tr_file_save"):
            if _up_file is None:
                st.warning(T("Choose a .txt file first.", "အရင် TXT ဖိုင် ရွေးပါ။"))
            elif not str(_up_file.name).lower().endswith(".txt"):
                st.warning(T("Only .txt files — please choose a .txt file.", ".txt ဖိုင်ပဲ လက်ခံပါတယ်။"))
            else:
                _up_text = None
                try:
                    _up_text = _up_file.read().decode("utf-8-sig")
                except UnicodeDecodeError:
                    st.warning(T("Could not read this file as UTF-8 text.", "ဒီဖိုင်ကို UTF-8 စာသားအဖြစ် ဖတ်လို့ မရဘူး။"))
                if _up_text is not None:
                    _up_saved, _up_err = save_uploaded_transcript(_up_text, _up_file_name, _up_mode.lower())
                    if _up_err == "empty":
                        st.warning(T("The file is empty — nothing to save.", "ဖိုင် ဗလာဖြစ်နေတယ် — သိမ်းစရာ မရှိဘူး။"))
                    elif _up_err == "too_big":
                        st.warning(T("The file is too big (max 5 MB).", "ဖိုင် အရမ်းကြီးနေတယ် (အများဆုံး 5 MB)။"))
                    elif _up_err == "bad_name":
                        st.warning(T("Give the transcript a name first.", "အရင် transcript နာမည် ပေးပါ။"))
                    else:
                        st.success(T(f"Saved — {_up_saved}", f"သိမ်းပြီးပြီ — {_up_saved}"))
                        st.rerun()
    with _up_tab_paste:
        _up_paste_name = st.text_input(T("Save as", "သိမ်းမယ့် နာမည်"), value="",
                                       placeholder="FGD1", key="up_tr_paste_name")
        _up_paste_text = st.text_area(T("Paste the transcript text", "Transcript စာသား ကူးထည့်ပါ"),
                                      height=200, key="up_tr_paste_text")
        if st.button(T("Save transcript", "Transcript သိမ်းမယ်"), key="up_tr_paste_save"):
            _up_saved, _up_err = save_uploaded_transcript(_up_paste_text, _up_paste_name, _up_mode.lower())
            if _up_err == "empty":
                st.warning(T("Nothing pasted yet — paste the transcript text first.", "ဘာမှ ကူးမထည့်ရသေးဘူး — အရင် transcript စာသား ကူးထည့်ပါ။"))
            elif _up_err == "too_big":
                st.warning(T("The text is too big (max 5 MB).", "စာသား အရမ်းများနေတယ် (အများဆုံး 5 MB)။"))
            elif _up_err == "bad_name":
                st.warning(T("Give the transcript a name first.", "အရင် transcript နာမည် ပေးပါ။"))
            else:
                st.success(T(f"Saved — {_up_saved}", f"သိမ်းပြီးပြီ — {_up_saved}"))
                st.rerun()

    _render_delete_file_confirm("Transcripts")

elif page == "Data Cleansing":
    st.title(T("Data Cleansing", "ဒေတာ သန့်စင်ခြင်း"))
    _render_template_checklist("codebook")  # office24
    _render_template_checklist("analysis")  # office24
    st.caption(T("Prepare qualitative transcripts and survey data for analysis. Review flagged issues; source files stay unchanged.",
                 "Analysis မလုပ်ခင် qualitative transcript နဲ့ survey data ကို ပြင်ဆင်ပါ။ ပြဿနာပြထားတာတွေကို စစ်ပြီး source ဖိုင်တွေကို မပြင်ဘဲ ထားပါတယ်။"))
    _qc_full_files, _qc_pending_groups = get_full_transcripts()
    _qc_state = load_qc()
    _qc_file_state = _qc_state.setdefault("files", {})
    _qc_checked_n = sum(1 for _f in _qc_full_files if _qc_file_state.get(_f.name, {}).get("status") in ("Checked", "Needs correction", "Corrected"))
    _qc_needs_n = sum(1 for _f in _qc_full_files if _qc_file_state.get(_f.name, {}).get("status") == "Needs correction")
    _qc_corrected_n = sum(1 for _f in _qc_full_files if _qc_file_state.get(_f.name, {}).get("status") == "Corrected")
    # v4.10 (Phase 3): st.tabs cannot be set programmatically, so the five
    # sections are a radio instead — 3.3 opens straight on Codebook via
    # dc_tab_request, 3.2 shows sections 1–4 only. Same bodies, same order.
    _dc_labels = [
        T("1 · Quality checks", "၁ · အရည်အသွေးစစ်ဆေးရန်"),
        T("2 · Review & correct", "၂ · ပြန်စစ်ပြီး ပြင်ရန်"),
        T("3 · Audit trail", "၃ · ပြင်ဆင်မှုမှတ်တမ်း"),
        T("4 · Survey data", "၄ · Survey ဒေတာ"),
        T("5 · Codebook", "၅ · Codebook"),
    ]
    if st.session_state.get("s3_open") == 2:
        # 3.3 Coding: Codebook only — the other sections belong to 3.2.
        # office7: + the "Quotes" sheet (bottom sheet tab, rfo_s33_tab) = section 5
        _dc_tab = {1: 5, 2: 6, 3: 7, 4: 8, 5: 9, 6: 10}.get(st.session_state.get("rfo_s33_tab"), 4)  # office8-B: 6 = Personas (read-only); office11: 7–10 = rf_persona
    else:
        _dc_req = st.session_state.pop("dc_tab_request", None)
        if isinstance(_dc_req, int) and 0 <= _dc_req < 4:
            st.session_state["dc_tab_radio"] = _dc_req
        _dc_tab = st.radio(T("Section", "အပိုင်း"), options=list(range(4)),
                           format_func=lambda _i: _dc_labels[_i],
                           horizontal=True, key="dc_tab_radio")

    if _dc_tab == 0:
        _qc_metrics = st.columns(4)
        _qc_metrics[0].metric(T("Full transcripts", "Full transcript"), len(_qc_full_files))
        _qc_metrics[1].metric(T("Checked", "စစ်ပြီး"), _qc_checked_n)
        _qc_metrics[2].metric(T("Needs correction", "ပြင်ရန်လို"), _qc_needs_n)
        _qc_metrics[3].metric(T("Corrected", "ပြင်ပြီး"), _qc_corrected_n)
        st.caption(T("Checks only flag possible issues such as [unclear] markers, missing speaker labels, and unusually short lines. They never change transcript text.",
                     "[unclear] အမှတ်အသား၊ speaker label မရှိခြင်း၊ အလွန်တိုတဲ့စာကြောင်း စတဲ့ ဖြစ်နိုင်တဲ့ပြဿနာတွေကိုပဲ စစ်ပါတယ်။ Transcript စာသားကို အလိုအလျောက် မပြင်ပါ။"))
        if st.button(T("Run checks on full transcripts", "Full transcript တွေကို စစ်မယ်"), key="qc_run_all", type="primary", disabled=not _qc_full_files) or rfo.act_take("qc_run_all", bool(_qc_full_files)):
            qc_run_all()
            _flash(T("Transcript checks completed.", "Transcript စစ်ဆေးပြီးပါပြီ။"))
            st.rerun()
        # office11: wording only — the checks never set a status
        st.caption(T("Running the checks only flags possible issues. Each transcript stays 'Unchecked' until you set its status yourself in '2 · Review & correct'.",
                     "စစ်ဆေးတာက ဖြစ်နိုင်တဲ့ပြဿနာတွေကို အမှတ်အသားပြရုံပဲ။ '၂ · ပြန်စစ်ပြီး ပြင်ရန်' မှာ ကိုယ်တိုင် status မသတ်မှတ်မချင်း transcript တိုင်း 'Unchecked' အဖြစ် ရှိနေမယ်။"))
        if _qc_pending_groups:
            st.info(T(f"{len(_qc_pending_groups)} interview group(s) still have unmerged chunks. Merge them on the Transcripts page before final quality review.",
                      f"Interview group {len(_qc_pending_groups)} ခုမှာ မပေါင်းရသေးတဲ့ chunk ရှိနေပါတယ်။ နောက်ဆုံး quality review မလုပ်ခင် Transcripts page မှာ merge လုပ်ပါ။"))
        if _qc_full_files:
            _qc_rows = []
            for _f in _qc_full_files:
                _entry = _qc_file_state.get(_f.name, {})
                _issues = _entry.get("issues") or []
                _qc_rows.append({"Transcript": _f.name, "Status": _entry.get("status", "Unchecked"),
                                 "Issues": sum(int(_issue.get("count", 0) or 0) for _issue in _issues),
                                 "Last checked": _entry.get("checked_at", "")})
            st.dataframe(pd.DataFrame(_qc_rows), use_container_width=True, hide_index=True)
        else:
            st.info(T("No full transcript is ready yet. Merge audio chunks or finish a transcript first.",
                      "Full transcript မရှိသေးပါ။ Audio chunk တွေကို merge လုပ်ပါ၊ ဒါမှမဟုတ် transcript အရင်ပြီးအောင်လုပ်ပါ။"))

    elif _dc_tab == 1:
        if not _qc_full_files:
            st.info(T("A full transcript is needed before it can be reviewed or corrected.",
                      "ပြန်စစ်၊ ပြင်ဆင်ဖို့ full transcript အရင်လိုပါတယ်။"))
        else:
            _qc_selected = st.selectbox(T("Choose a transcript", "Transcript ရွေးပါ"),
                                        [f.name for f in _qc_full_files], key="qc_selected_file")
            _qc_path = next(f for f in _qc_full_files if f.name == _qc_selected)
            _qc_entry = _qc_file_state.get(_qc_selected, {"status": "Unchecked", "issues": []})
            _qc_issues = _qc_entry.get("issues") or []
            if _qc_issues:
                for _issue in _qc_issues:
                    st.warning(f"{_issue.get('detail', _issue.get('type', 'Issue'))}")
            else:
                st.success(T("No flagged issues in the last check.", "နောက်ဆုံးစစ်ဆေးမှုမှာ မှတ်သားရမယ့်ပြဿနာ မတွေ့ပါ။"))
            _qc_status_col, _qc_save_col = st.columns([3, 1])
            _qc_new_status = _qc_status_col.selectbox(T("Review status", "စစ်ဆေးမှုအခြေအနေ"), QC_STATUSES,
                                                     index=QC_STATUSES.index(_qc_entry.get("status", "Unchecked")) if _qc_entry.get("status", "Unchecked") in QC_STATUSES else 0,
                                                     key="qc_status_" + re.sub(r"[^\w]+", "_", _qc_selected))
            if _qc_save_col.button(T("Save status", "အခြေအနေသိမ်းမယ်"), key="qc_status_save"):
                _qc_state = load_qc()
                _qc_state.setdefault("files", {}).setdefault(_qc_selected, {"issues": [], "checked_at": ""})["status"] = _qc_new_status
                save_qc(_qc_state)
                _flash(T("Review status saved.", "စစ်ဆေးမှုအခြေအနေ သိမ်းပြီးပါပြီ။"))
                st.rerun()
            _qc_editor_key = "qc_editor_" + re.sub(r"[^\w]+", "_", _qc_selected)
            if _qc_editor_key not in st.session_state:
                st.session_state[_qc_editor_key] = _qc_path.read_text(encoding="utf-8", errors="replace")
            # office-ui start — applied steps; saving stays with the button below (qc_save_correction).
            with st.expander(T("Cleansing steps — add, undo, then send to the editor",
                               "Cleansing အဆင့်များ — ထည့်၊ ပြန်ဖြုတ်၊ ပြီးရင် editor ထဲ ပို့")):
                _rfo_clean, _rfo_log, _rfo_note = rfo.render_cleansing_steps(
                    _qc_path.read_text(encoding="utf-8", errors="replace"), key=_qc_selected)
                if st.button(T("Send result to the editor below", "ရလဒ်ကို အောက်က editor ထဲ ပို့မယ်"),
                             key="rfo_steps_to_editor", disabled=not _rfo_log):
                    st.session_state[_qc_editor_key] = _rfo_clean
                    st.session_state["qc_note_" + re.sub(r"[^\w]+", "_", _qc_selected)] = _rfo_note
                    st.rerun()
            # office-ui end
            _render_cleanse_section(_qc_selected, _qc_path)  # office35
            _render_translate_section(_qc_selected, _qc_path)  # office44
            _qc_corrected_text = st.text_area(T("Transcript text (edit only verified corrections)", "Transcript စာသား (သေချာအတည်ပြုထားတာကိုသာ ပြင်ပါ)"),
                                               height=420, key=_qc_editor_key)
            _qc_note = st.text_input(T("Correction note (optional)", "ပြင်ဆင်ချက်မှတ်စု (မဖြစ်မနေ မဟုတ်)"), key="qc_note_" + re.sub(r"[^\w]+", "_", _qc_selected))
            if st.button(T("Save corrected copy", "ပြင်ဆင်ထားတဲ့ မိတ္တူသိမ်းမယ်"), key="qc_save_correction", type="primary"):
                _qc_corrected_path, _qc_message = qc_save_correction(_qc_selected, _qc_corrected_text, _qc_note.strip())
                if _qc_corrected_path is None:
                    st.error(_qc_message)
                else:
                    _flash(T(_qc_message, _qc_message))
                    st.rerun()
            st.caption(T("The original transcript stays untouched. Each corrected copy is saved separately and listed in the audit trail.",
                         "မူရင်း transcript ကို မပြင်ပါ။ ပြင်ဆင်ထားတဲ့ မိတ္တူကို သီးခြားသိမ်းပြီး audit trail မှာ မှတ်တမ်းတင်ပါတယ်။"))

    elif _dc_tab == 2:
        _qc_audit = list(reversed(qc_load_audit()))
        if _qc_audit:
            st.dataframe(pd.DataFrame([{"Date": e.get("timestamp", ""), "Transcript": e.get("file", ""),
                                        "Corrected copy": e.get("corrected_file", ""), "Action": e.get("action", ""),
                                        "Before": e.get("before", ""), "After": e.get("after", ""),
                                        "Note": e.get("note", "")} for e in _qc_audit]),
                         use_container_width=True, hide_index=True)
        else:
            st.info(T("No transcript corrections have been recorded yet.", "Transcript ပြင်ဆင်မှု မှတ်တမ်း မရှိသေးပါ။"))

    elif _dc_tab == 3:
        st.subheader(T("Survey data quality check", "Survey ဒေတာ အရည်အသွေးစစ်ဆေးရန်"))
        st.caption(T("Checks blank cells, exact duplicate rows and column types. Any selected cleaning saves a separate copy; raw files are never overwritten.",
                     "ဗလာ cell၊ တူညီတဲ့ row အပြည့်အစုံ၊ column type တွေကို စစ်ပေးပါတယ်။ ရွေးထားတဲ့ cleaning ကို သီးခြားမိတ္တူအဖြစ် သိမ်းပြီး raw ဖိုင်ကို ဘယ်တော့မှ အစားမထိုးပါ။"))
        _survey_meta = [f for f in (load_fieldwork().get("survey_files") or [])
                        if isinstance(f, dict) and (NOTES_DIR / str(f.get("name", ""))).exists()]
        if not _survey_meta:
            st.info(T("No saved survey files yet. Add a CSV or XLSX in Fieldwork → Collect data first.",
                      "Survey ဖိုင် မရှိသေးပါ။ Fieldwork → Collect data မှာ CSV သို့မဟုတ် XLSX အရင်တင်ပါ။"))
        else:
            _survey_names = [str(f.get("name")) for f in _survey_meta]
            _survey_name = st.selectbox(T("Choose a survey file", "Survey ဖိုင်ရွေးပါ"), _survey_names, key="survey_qc_file")
            _survey_path = NOTES_DIR / _survey_name
            _survey_sheet_name = "CSV"
            try:
                if _survey_path.suffix.lower() == ".csv":
                    _survey_df = pd.read_csv(_survey_path)
                else:
                    _survey_sheets = pd.ExcelFile(_survey_path).sheet_names
                    _survey_sheet_name = st.selectbox(T("Worksheet", "Worksheet"), _survey_sheets, key="survey_qc_sheet")
                    _survey_df = pd.read_excel(_survey_path, sheet_name=_survey_sheet_name)
                _survey_qc_df = _survey_df.replace(r"^\s*$", pd.NA, regex=True)
                _survey_missing = int(_survey_qc_df.isna().sum().sum())
                _survey_duplicates = int(_survey_qc_df.duplicated(keep="first").sum())
                _survey_blank_rows = int(_survey_qc_df.isna().all(axis=1).sum())
                _survey_metrics = st.columns(4)
                _survey_metrics[0].metric(T("Rows", "Row"), len(_survey_qc_df))
                _survey_metrics[1].metric(T("Columns", "Column"), len(_survey_qc_df.columns))
                _survey_metrics[2].metric(T("Blank cells", "ဗလာ cell"), _survey_missing)
                _survey_metrics[3].metric(T("Exact duplicates", "တူညီ row"), _survey_duplicates)
                st.caption(T(f"Fully blank rows: {_survey_blank_rows}. Blank cells include empty strings and whitespace-only values.",
                             f"Row တစ်ကြောင်းလုံး ဗလာ: {_survey_blank_rows}။ ဗလာ cell ထဲမှာ စာမရှိတာနဲ့ space ပဲပါတာတွေ ပါပါတယ်။"))
                _survey_column_checks = pd.DataFrame([{
                    "Column": str(_col), "Detected type": str(_survey_df[_col].dtype),
                    "Blank cells": int(_survey_qc_df[_col].isna().sum()),
                    "Distinct values": int(_survey_qc_df[_col].nunique(dropna=True)),
                } for _col in _survey_df.columns])
                st.dataframe(_survey_column_checks, use_container_width=True, hide_index=True)
                if _survey_duplicates:
                    st.markdown("**" + T("Exact duplicate rows to review", "ပြန်စစ်ရန် တူညီနေတဲ့ row များ") + "**")
                    st.dataframe(_survey_qc_df.loc[_survey_qc_df.duplicated(keep=False)].head(100),
                                 use_container_width=True, hide_index=True)
                    st.caption(T("Preview is limited to 100 rows. Confirm duplicates against the source before removing any records.",
                                 "ပြထားတဲ့ preview က row ၁၀၀ အထိပဲပါပါတယ်။ Record မဖယ်ခင် source နဲ့တိုက်ပြီး အတည်ပြုပါ။"))
                st.download_button(T("Download column check (.csv)", "Column စစ်ဆေးချက် (.csv) ဒေါင်းလုပ်"),
                                   data=_survey_column_checks.to_csv(index=False).encode("utf-8-sig"),
                                   file_name=f"{_survey_path.stem}_quality_check.csv", mime="text/csv",
                                   key="survey_qc_download")

                st.divider()
                st.markdown("### " + T("Create a reviewed clean copy", "စစ်ပြီး clean copy ဖန်တီးရန်"))
                _survey_clean_col1, _survey_clean_col2 = st.columns(2)
                _survey_clean_key = re.sub(r"[^\w]+", "_", f"{current_project()}_{_survey_name}_{_survey_sheet_name}")
                _remove_exact_duplicates = _survey_clean_col1.checkbox(
                    T("Remove exact duplicate rows", "တူညီတဲ့ row အပြည့်အစုံကို ဖယ်မယ်"),
                    key="survey_remove_duplicates_" + _survey_clean_key)
                _remove_blank_rows = _survey_clean_col2.checkbox(
                    T("Remove fully blank rows", "လုံးဝဗလာ row ကို ဖယ်မယ်"),
                    key="survey_remove_blank_rows_" + _survey_clean_key)
                _survey_remove_mask = pd.Series(False, index=_survey_df.index)
                if _remove_exact_duplicates:
                    _survey_remove_mask |= _survey_qc_df.duplicated(keep="first")
                if _remove_blank_rows:
                    _survey_remove_mask |= _survey_qc_df.isna().all(axis=1)
                _survey_removed_n = int(_survey_remove_mask.sum())
                st.caption(T(f"Selected operations will remove {_survey_removed_n} row(s). Missing cells and other values will stay unchanged.",
                             f"ရွေးထားတဲ့လုပ်ဆောင်ချက်အရ row {_survey_removed_n} ခု ဖယ်ပါမယ်။ ဗလာ cell နဲ့ အခြားတန်ဖိုးတွေကို မပြောင်းပါ။"))
                if _survey_removed_n:
                    st.dataframe(_survey_df.loc[_survey_remove_mask].head(100), use_container_width=True, hide_index=True)
                if st.button(T("Save clean copy (CSV)", "Clean copy (CSV) သိမ်းမယ်"),
                             key="survey_clean_save_" + _survey_clean_key, type="primary",
                             disabled=_survey_removed_n == 0):
                    _survey_cleaned_df = _survey_df.loc[~_survey_remove_mask].copy()
                    _survey_sheet_part = re.sub(r"[^\w\-.]+", "_", str(_survey_sheet_name)).strip("_") or "data"
                    _survey_clean_base = f"{_survey_path.stem}_{_survey_sheet_part}_cleaned"
                    _survey_clean_version = 1
                    while (NOTES_DIR / f"{_survey_clean_base}_v{_survey_clean_version:02d}.csv").exists():
                        _survey_clean_version += 1
                    _survey_clean_name = f"{_survey_clean_base}_v{_survey_clean_version:02d}.csv"
                    _survey_clean_path = store_write_bytes("notes", _survey_clean_name,
                                                           _survey_cleaned_df.to_csv(index=False).encode("utf-8-sig"))
                    _survey_audit_path = NOTES_DIR / SURVEY_CLEAN_AUDIT_FILE
                    try:
                        _survey_audit = json.loads(_survey_audit_path.read_text(encoding="utf-8"))
                        if not isinstance(_survey_audit, list):
                            _survey_audit = []
                    except Exception:
                        _survey_audit = []
                    _survey_audit.append({
                        "timestamp": datetime.datetime.now(ZoneInfo("Asia/Rangoon")).strftime("%Y-%m-%d %H:%M"),
                        "source": _survey_name, "worksheet": str(_survey_sheet_name),
                        "clean_copy": _survey_clean_name, "rows_before": int(len(_survey_df)),
                        "rows_after": int(len(_survey_cleaned_df)), "rows_removed": _survey_removed_n,
                        "removed_duplicates": int((_survey_qc_df.duplicated(keep="first") & _survey_remove_mask & ~_survey_qc_df.isna().all(axis=1)).sum()),
                        "removed_blank_rows": int((_survey_qc_df.isna().all(axis=1) & _survey_remove_mask).sum()),
                        "missing_cells_left": _survey_missing,
                    })
                    store_write_text("notes", SURVEY_CLEAN_AUDIT_FILE, json.dumps(_survey_audit, ensure_ascii=False, indent=2))
                    _flash(T(f"Clean copy saved: {_survey_clean_name}. Original file is unchanged.",
                             f"Clean copy သိမ်းပြီးပါပြီ: {_survey_clean_name}။ မူရင်းဖိုင်ကို မပြင်ထားပါ။"))
                    st.rerun()
                st.caption(T("Only the selected worksheet is exported as CSV. Missing values are never filled automatically; the original CSV/XLSX is unchanged.",
                             "ရွေးထားတဲ့ worksheet ကိုပဲ CSV အဖြစ် ထုတ်ပါတယ်။ ဗလာတန်ဖိုးတွေကို အလိုအလျောက် မဖြည့်ပါ။ မူရင်း CSV/XLSX ကို မပြင်ပါ။"))
                _survey_audit_path = NOTES_DIR / SURVEY_CLEAN_AUDIT_FILE
                if _survey_audit_path.exists():
                    try:
                        _survey_audit_rows = json.loads(_survey_audit_path.read_text(encoding="utf-8"))
                    except Exception:
                        _survey_audit_rows = []
                    if _survey_audit_rows:
                        st.markdown("**" + T("Clean-copy history", "Clean copy မှတ်တမ်း") + "**")
                        st.dataframe(pd.DataFrame(list(reversed(_survey_audit_rows))), use_container_width=True, hide_index=True)
                        for _audit_i, _audit_row in enumerate(reversed(_survey_audit_rows)):
                            _cleaned_path = NOTES_DIR / str(_audit_row.get("clean_copy", ""))
                            if _cleaned_path.exists():
                                st.download_button(T(f"Download {_cleaned_path.name}", f"{_cleaned_path.name} ဒေါင်းလုပ်"),
                                                   data=_cleaned_path.read_bytes(), file_name=_cleaned_path.name,
                                                   mime="text/csv", key=f"survey_clean_download_{_audit_i}")
            except Exception as _survey_qc_error:
                st.error(T(f"Could not read this survey file: {_survey_qc_error}",
                           f"ဒီ survey ဖိုင်ကို ဖတ်မရပါ: {_survey_qc_error}"))

    elif _dc_tab == 4:
        st.subheader(T("Persona codebook", "Persona Codebook"))
        st.caption(T("The codebook is the list of codes used to tag transcript quotes in the coding step. The default below comes from the YKKO discussion guide — it is a starting point for review, not final. Codes never contain respondent quotes. Counts are computed in Python in a later step, never by AI.",
                     "Codebook ဆိုတာ transcript စကားတွေကို tag တပ်ဖို့ သုံးမယ့် code စာရင်းပါ။ အောက်က default က YKKO discussion guide ကနေ ထုတ်ထားတာ — ပြန်စစ်ပြီး ပြင်ဖို့ အစမှတ်ပါ, အပြီးသတ် မဟုတ်ပါ။ Code တွေထဲမှာ ဖြေဆိုသူရဲ့ စကား မပါပါ။ အရေအတွက်ကို နောက်အဆင့်မှာ Python နဲ့ တွက်မယ်, AI နဲ့ မတွက်ပါ။"))
        _cb_data, _cb_corrupt = load_codebook()
        if _cb_corrupt:
            st.warning(T("The saved codebook could not be read, so the default is shown below. Saving any change will replace the unreadable file.",
                         "သိမ်းထားတဲ့ codebook ကို ဖတ်လို့မရလို့ အောက်မှာ default ကို ပြထားပါတယ်။ တစ်ခုခု သိမ်းလိုက်ရင် ဖတ်မရတဲ့ဖိုင်ကို အစားထိုးသွားပါမယ်။"))
        _cb_codes = _cb_data.get("codes") or []
        _cb_ratings = _cb_data.get("rating_tags") or []
        _cb_m1, _cb_m2, _cb_m3 = st.columns(3)
        _cb_m1.metric(T("Codes", "Code"), len(_cb_codes))
        _cb_m2.metric(T("Dimensions", "Dimension"), len(_CODEBOOK_DIMENSIONS))
        _cb_m3.metric(T("Rating tags", "Rating tag"), len(_cb_ratings))
        # --- edit form (shown when an Edit button was clicked) ---
        _cb_edit_id = st.session_state.get("codebook_edit_id")
        _cb_edit_code = next((c for c in _cb_codes if c.get("id") == _cb_edit_id), None) if _cb_edit_id else None
        if _cb_edit_code is not None:
            _cb_ekey = re.sub(r"[^\w]+", "_", str(_cb_edit_id))
            st.markdown("**" + T(f"Edit code: {_cb_edit_code.get('name_en', '')}", f"Code ပြင်ပါ: {_cb_edit_code.get('name_en', '')}") + "**")
            _cb_e_name_en = st.text_input(T("Name (English)", "နာမည် (English)"), value=_cb_edit_code.get("name_en", ""), key=f"cb_edit_name_en_{_cb_ekey}")
            _cb_e_name_mm = st.text_input(T("Name (Myanmar)", "နာမည် (မြန်မာ)"), value=_cb_edit_code.get("name_mm", ""), key=f"cb_edit_name_mm_{_cb_ekey}")
            _cb_e_def = st.text_area(T("Definition (English, plain language)", "အဓိပ္ပာယ် (English, ရိုးရိုးစကား)"), value=_cb_edit_code.get("definition", ""), key=f"cb_edit_def_{_cb_ekey}")
            _cb_e_def_mm = st.text_area(T("Definition (Myanmar, plain language)", "အဓိပ္ပာယ် (မြန်မာ, ရိုးရိုးစကား)"), value=_cb_edit_code.get("definition_mm", ""), key=f"cb_edit_def_mm_{_cb_ekey}")
            _cb_e_inc = st.text_area(T("Include — what to tag with this code", "Include — ဒီ code နဲ့ ဘာကို tag မလဲ"), value=_cb_edit_code.get("include", ""), key=f"cb_edit_inc_{_cb_ekey}")
            _cb_e_exc = st.text_area(T("Exclude — what NOT to tag with this code", "Exclude — ဒီ code နဲ့ ဘာကို မတပ်ရဘူး"), value=_cb_edit_code.get("exclude", ""), key=f"cb_edit_exc_{_cb_ekey}")
            _cb_e1, _cb_e2 = st.columns(2)
            if _cb_e1.button(T("Save changes", "သိမ်းမယ်"), key="cb_edit_save", type="primary"):
                if not _cb_e_name_en.strip():
                    st.error(T("The English name cannot be empty.", "English နာမည် ဗလာမထားရပါ။"))
                else:
                    _cb_new = load_codebook()[0]
                    for _c in _cb_new.get("codes") or []:
                        if _c.get("id") == _cb_edit_id:
                            _c["name_en"] = _cb_e_name_en.strip()
                            _c["name_mm"] = _cb_e_name_mm.strip()
                            _c["definition"] = _cb_e_def.strip()
                            _c["definition_mm"] = _cb_e_def_mm.strip()
                            _c["include"] = _cb_e_inc.strip()
                            _c["exclude"] = _cb_e_exc.strip()
                    save_codebook(_cb_new)
                    st.session_state.pop("codebook_edit_id", None)
                    _flash(T("Code saved.", "Code သိမ်းပြီးပါပြီ။"))
                    st.rerun()
            if _cb_e2.button(T("Cancel", "မပြင်တော့ဘူး"), key="cb_edit_cancel"):
                st.session_state.pop("codebook_edit_id", None)
                st.rerun()
            st.divider()
        # --- delete confirm (shown when a Delete button was clicked) ---
        _cb_del_id = st.session_state.get("codebook_delete_id")
        _cb_del_code = next((c for c in _cb_codes if c.get("id") == _cb_del_id), None) if _cb_del_id else None
        if _cb_del_code is not None:
            st.warning(T(f"Delete code **{_cb_del_code.get('name_en', '')}** ({_cb_del_code.get('id', '')})? It will be gone from the codebook. Quotes tagged with it in a later step will lose their code.",
                         f"Code **{_cb_del_code.get('name_en', '')}** ({_cb_del_code.get('id', '')}) ကို ဖျက်မလား — codebook ထဲက ပျောက်သွားမယ်။ နောက်အဆင့်မှာ ဒီ code နဲ့ tag ထားတဲ့ စကားတွေ code ပျောက်သွားမယ်။"))
            _cb_d1, _cb_d2 = st.columns(2)
            if _cb_d1.button(T("Yes, delete it", "သေချာ ဖျက်မယ်"), key="cb_delete_confirm", type="primary"):
                _cb_new = load_codebook()[0]
                _cb_new["codes"] = [c for c in (_cb_new.get("codes") or []) if c.get("id") != _cb_del_id]
                save_codebook(_cb_new)
                st.session_state.pop("codebook_delete_id", None)
                _flash(T("Code deleted.", "Code ဖျက်ပြီးပါပြီ။"))
                st.rerun()
            if _cb_d2.button(T("Cancel", "မဖျက်တော့ဘူး"), key="cb_delete_cancel"):
                st.session_state.pop("codebook_delete_id", None)
                st.rerun()
        # --- reset to default (with confirm) ---
        if st.session_state.get("codebook_reset_confirm"):
            st.warning(T("Reset the codebook to the default? All your edits, added codes and deletions will be lost.",
                         "Codebook ကို default အတိုင်း ပြန်ထားမလား — ပြင်ထားတာ, ထည့်ထားတာ, ဖျက်ထားတာ အကုန် ပျောက်သွားမယ်။"))
            _cb_r1, _cb_r2 = st.columns(2)
            if _cb_r1.button(T("Yes, reset to default", "သေချာ ပြန်ထားမယ်"), key="cb_reset_confirm", type="primary"):
                save_codebook(_codebook_default())
                st.session_state.pop("codebook_reset_confirm", None)
                _flash(T("Codebook reset to default.", "Codebook ကို default အတိုင်း ပြန်ထားပြီးပါပြီ။"))
                st.rerun()
            if _cb_r2.button(T("Cancel", "မလုပ်တော့ဘူး"), key="cb_reset_cancel"):
                st.session_state.pop("codebook_reset_confirm", None)
                st.rerun()
        elif st.button(T("Reset to default codebook", "Default codebook အတိုင်း ပြန်ထားမယ်"), key="cb_reset"):
            st.session_state["codebook_reset_confirm"] = True
            st.rerun()
        # --- rating tags (numbers, not codes) ---
        st.markdown("**" + T("Rating tags (numbers, not codes)", "Rating tag များ (ဂဏန်း, code မဟုတ်)") + "**")
        st.caption(T("The three 1–5 ratings from the discussion guide are recorded here so they are not mistaken for codes. Summarise ratings in Python (counts and averages from the recorded numbers) — never tag quotes with them and never let AI invent them.",
                     "Discussion guide ထဲက 1–5 rating ၃ ခုကို code နဲ့ မမှားအောင် ဒီမှာ သီးသန့်မှတ်ထားပါတယ်။ Rating တွေကို Python နဲ့ပဲ စုစည်းပါ (မှတ်ထားတဲ့ ဂဏန်းတွေကနေ အရေအတွက်နဲ့ ပျမ်းမျှ တွက်) — စကားတွေကို ဒီ tag နဲ့ မတပ်ပါနဲ့, AI ကို ဂဏန်း မဖန်တီးခိုင်းပါနဲ့။"))
        if _cb_ratings:
            rfo.grid_table([{"ID": r.get("id", ""), "Name": r.get("name_en", ""), "နာမည်": r.get("name_mm", ""),
                             "Definition": r.get("definition", ""), "Source": r.get("source", "")} for r in _cb_ratings])
        # --- codes grouped by dimension ---
        for _dim in _CODEBOOK_DIMENSIONS:
            _dim_codes = [c for c in _cb_codes if c.get("dimension") == _dim["id"]]
            st.markdown(f"**{_dim['name_en']} — {_dim['name_mm']}**  ({len(_dim_codes)})")
            for _code in _dim_codes:
                _cid = str(_code.get("id", ""))
                _ckey = re.sub(r"[^\w]+", "_", _cid)
                with st.expander(f"{_code.get('name_en', '')} — {_code.get('name_mm', '')}  ·  {_cid}"):
                    if _code.get("definition"):
                        st.write(_code["definition"])
                    if _code.get("definition_mm"):
                        st.write(_code["definition_mm"])
                    if _code.get("include"):
                        st.markdown(f"**Include:** {_code['include']}")
                    if _code.get("exclude"):
                        st.markdown(f"**Exclude:** {_code['exclude']}")
                    _cb_b1, _cb_b2 = st.columns(2)
                    if _cb_b1.button(T("Edit", "ပြင်မယ်"), key=f"cb_edit_{_ckey}"):
                        st.session_state["codebook_edit_id"] = _cid
                        st.rerun()
                    if _cb_b2.button(T("Delete", "ဖျက်မယ်"), key=f"cb_del_{_ckey}"):
                        st.session_state["codebook_delete_id"] = _cid
                        st.rerun()
        # --- add a code ---
        with st.expander(T("Add a code", "Code အသစ် ထည့်မယ်")):
            _cb_a_dim = st.selectbox(T("Dimension", "Dimension"),
                                     [d["id"] for d in _CODEBOOK_DIMENSIONS],
                                     format_func=lambda _d: next(x["name_en"] + " — " + x["name_mm"] for x in _CODEBOOK_DIMENSIONS if x["id"] == _d),
                                     key="cb_add_dim")
            _cb_a_name_en = st.text_input(T("Name (English)", "နာမည် (English)"), key="cb_add_name_en")
            _cb_a_name_mm = st.text_input(T("Name (Myanmar)", "နာမည် (မြန်မာ)"), key="cb_add_name_mm")
            _cb_a_def = st.text_area(T("Definition (English, plain language)", "အဓိပ္ပာယ် (English, ရိုးရိုးစကား)"), key="cb_add_def")
            _cb_a_def_mm = st.text_area(T("Definition (Myanmar, plain language)", "အဓိပ္ပာယ် (မြန်မာ, ရိုးရိုးစကား)"), key="cb_add_def_mm")
            _cb_a_inc = st.text_area(T("Include — what to tag with this code", "Include — ဒီ code နဲ့ ဘာကို tag မလဲ"), key="cb_add_inc")
            _cb_a_exc = st.text_area(T("Exclude — what NOT to tag with this code", "Exclude — ဒီ code နဲ့ ဘာကို မတပ်ရဘူး"), key="cb_add_exc")
            if st.button(T("Add code", "Code ထည့်မယ်"), key="cb_add_save", type="primary"):
                if not _cb_a_name_en.strip():
                    st.error(T("The English name cannot be empty.", "English နာမည် ဗလာမထားရပါ။"))
                else:
                    _cb_new = load_codebook()[0]
                    _existing = {str(c.get("id", "")) for c in (_cb_new.get("codes") or [])}
                    _new_id = _codebook_new_id(_cb_a_dim, _cb_a_name_en.strip(), _existing)
                    _cb_new.setdefault("codes", []).append({
                        "id": _new_id, "dimension": _cb_a_dim,
                        "name_en": _cb_a_name_en.strip(), "name_mm": _cb_a_name_mm.strip(),
                        "definition": _cb_a_def.strip(), "definition_mm": _cb_a_def_mm.strip(),
                        "include": _cb_a_inc.strip(), "exclude": _cb_a_exc.strip()})
                    save_codebook(_cb_new)
                    _flash(T(f"Code added: {_new_id}.", f"Code ထည့်ပြီးပါပြီ: {_new_id}။"))
                    st.rerun()

    elif _dc_tab == 5:
        # office7: Quotes sheet of 3.3 — attach codebook codes to the quotes of the SAVED analysis files.
        st.subheader(T("Quotes — attach codes", "Quote များ — code တပ်ရန်"))
        st.caption(T("One row per quote from the saved analysis files (3.4). Pick up to 3 codes, a rating and a note, then Save codes. "
                     "Transcripts and analysis files are never changed; codes are kept in this project's notes/coded_quotes.json.",
                     "သိမ်းထားတဲ့ analysis ဖိုင်တွေ (3.4) ထဲက quote တစ်ခု တစ်ကြောင်း။ Code ၃ ခုအထိ၊ rating နဲ့ မှတ်စု ရွေးပြီး Code သိမ်းပါ။ "
                     "Transcript နဲ့ analysis ဖိုင်တွေကို ဘယ်တော့မှ မပြင်ဘူး; code တွေကို ဒီ project ရဲ့ notes/coded_quotes.json မှာ သိမ်းတယ်။"))
        _render_coded_quotes_editor(rfo.findings_to_rows(_ins_qual_findings(), merge_twins=True))
        _render_themes_section()  # office45

    elif _dc_tab == 6:
        # office8-B: Personas sheet of 3.3 — READ-ONLY. Uses only the two existing loaders; nothing is written.
        _pv_data, _pv_bad = load_coded_quotes()
        _pv_cb, _pv_cb_bad = load_codebook()
        rfo.render_persona_view(_pv_data.get("quotes", []), _pv_cb, L=T, corrupt=_pv_bad,
                                codebook_corrupt=_pv_cb_bad, quotes_tab=T("Quotes", "Quote များ"))

    elif _dc_tab in (7, 8, 9, 10):
        # office11: persona mapping + coding additions (rf_persona, Part B). No AI call on these sheets.
        if rfp is None:
            _rfp_missing("rf_persona")
        else:
            try:
                _pm_cb, _pm_cb_bad = load_codebook()
                _pm_store = _rfp_store()
                if _dc_tab == 7:
                    rfp.render_setup(_pm_store, T, _pm_cb)
                else:
                    _pm_data, _pm_bad = load_coded_quotes()
                    _pm_quotes = _pm_data.get("quotes", [])
                    if _dc_tab == 8:
                        rfp.render_speakers(_pm_store, T, _rfp_pieces(), _rfp_read_piece, quotes=None if _pm_bad else _pm_quotes,
                                            save_quotes=None if _pm_bad else _rfp_save_quotes, codebook=_pm_cb)
                    elif _dc_tab == 9:
                        rfp.render_tags(_pm_store, T, _pm_quotes, _rfp_save_quotes, _pm_cb, _rfp_pieces(), _rfp_read_piece,
                                        quotes_bad=_pm_bad)
                    else:
                        rfp.render_matrix(_pm_store, T, _pm_quotes, _pm_cb, rfc=rfc, pieces=_rfp_pieces(),
                                          read_piece=_rfp_read_piece)
                        if rfc is None:
                            _rfp_missing("rf_audit")
            except (KeyboardInterrupt, SystemExit):
                raise
            except Exception as _pm_e:
                if type(_pm_e).__name__ in ("RerunException", "StopException", "RerunData"):
                    raise
                st.error(T(f"This sheet hit a fault and was stopped; nothing else is affected. ({type(_pm_e).__name__}: {str(_pm_e)[:200]})",
                           f"ဒီ sheet မှာ ချို့ယွင်းချက်ဖြစ်လို့ ရပ်လိုက်တယ်; တခြားဘာမှ မထိခိုက်ဘူး။ ({type(_pm_e).__name__}: {str(_pm_e)[:200]})"))

elif page == "Market Analysis":
    st.title(T("Market Analysis", "ဈေးကွက် ခွဲခြမ်းစိတ်ဖြာမှု"))

    # Analysis uses FULL transcripts only — never chunks.
    full_files, pending = get_full_transcripts()
    _analysis_design = load_design()
    _analysis_fw = load_fieldwork()
    _analysis_plan = _fw_plan_sessions(_analysis_design)
    _analysis_methods = _analysis_design.get("methods") or []
    _analysis_statuses = _analysis_fw.get("session_status") or {}
    _analysis_completed = sum(1 for _s in _analysis_plan
                              if _analysis_statuses.get(_fw_session_key(_s)) == "Completed")
    _analysis_sample_target = _ed_int(_analysis_design.get("sample_size"), 0)
    _analysis_participants = sum(len(_v) for _v in (_analysis_fw.get("participants") or {}).values() if isinstance(_v, list))
    _analysis_responses_header, _analysis_responses = read_responses()
    _analysis_survey_files = [f for f in (_analysis_fw.get("survey_files") or []) if isinstance(f, dict)]
    _analysis_survey_rows = sum(_ed_int(f.get("rows"), 0) for f in _analysis_survey_files)
    _analysis_qual_sessions = sum(1 for _s in _analysis_plan if _s.get("method") in ("IDI", "FGD"))
    _analysis_qc = load_qc().get("files", {})
    _analysis_qc_checked = sum(1 for _f in full_files
                               if isinstance(_analysis_qc.get(_f.name), dict)
                               and _analysis_qc[_f.name].get("status") in ("Checked", "Needs correction", "Corrected"))
    _analysis_qc_needs = sum(1 for _f in full_files
                             if isinstance(_analysis_qc.get(_f.name), dict)
                             and _analysis_qc[_f.name].get("status") == "Needs correction")

    st.caption(T("Analysis workflow: 1. Check completeness → 2. Preserve source files → 3. Clean and verify → 4. Analyze → 5. Prepare the client deliverable.",
                 "Analysis အလုပ်စဉ်: ၁။ ဒေတာပြည့်စုံမှုစစ် → ၂။ မူရင်းဖိုင်ထိန်းသိမ်း → ၃။ သန့်စင်စစ်ဆေး → ၄။ ခွဲခြမ်းစိတ်ဖြာ → ၅။ Client အတွက် deliverable ပြင်ဆင်။"))
    _theme_base_caption()  # office46
    st.subheader(T("1 · Data completeness against the Fieldwork Plan", "၁ · Fieldwork Plan နဲ့ ဒေတာပြည့်စုံမှု တိုက်စစ်ရန်"))
    st.caption(T("Review what was planned against what has arrived. Counts stay separate by data type; file names are not assumed to match sessions.",
                 "Plan ထားတာနဲ့ ရောက်လာတဲ့ဒေတာကို တိုက်စစ်ပါ။ Data အမျိုးအစားအလိုက် သီးခြားရေတွက်ပြီး ဖိုင်နာမည်ကို session နဲ့ အလိုအလျောက် မချိတ်ဆက်ပါ။"))
    _survey_method = "Survey" in _analysis_methods
    _qual_method = any(_m in _analysis_methods for _m in ("IDI", "FGD"))
    # v4.18: every cell below is a string on purpose. Mixing ints with the
    # "Not applicable" / "Not set" strings made pandas infer an object column
    # and pyarrow then failed to serialize it (ArrowInvalid: "Could not
    # convert 'Not applicable' ... tried to convert to int64", column
    # "Expected"). All-string columns serialize cleanly.
    _completeness_rows = [
        {"Check": "Planned sessions", "Expected": str(len(_analysis_plan)),
         "Received / done": f"{_analysis_completed} marked Completed", "Review": "Match status to the Fieldwork Plan" if _analysis_plan else "Set the plan in Proposal & Quotation"},
        {"Check": "Survey responses", "Expected": str(_analysis_sample_target) if _survey_method and _analysis_sample_target else ("Not set" if _survey_method else "Not applicable"),
         "Received / done": str(len(_analysis_responses)), "Review": "Compare with target and quotas" if _survey_method else "No Survey method in this project"},
        {"Check": "Recruitment-list entries", "Expected": str(_analysis_sample_target) if _qual_method and _analysis_sample_target else ("Not set" if _qual_method else "Not applicable"),
         "Received / done": str(_analysis_participants), "Review": "List entries do not confirm attendance" if _qual_method else "No IDI / FGD method in this project"},
        {"Check": "Qualitative sessions / full transcripts", "Expected": str(_analysis_qual_sessions),
         "Received / done": f"{len(full_files)} full transcript(s); {len(pending)} group(s) unmerged", "Review": "Match each transcript to its session" if _qual_method else "Not applicable"},
        {"Check": "Survey source files", "Expected": "As specified in plan", "Received / done": f"{len(_analysis_survey_files)} file(s), {_analysis_survey_rows} row(s)", "Review": "Confirm file coverage and duplicates"},
        {"Check": "Transcript quality review", "Expected": str(len(full_files)),
         "Received / done": f"{_analysis_qc_checked} checked; {_analysis_qc_needs} need correction", "Review": "Resolve flagged items on Data Cleansing" if _analysis_qc_needs or _analysis_qc_checked < len(full_files) else "Review complete"},
    ]
    st.dataframe(pd.DataFrame(_completeness_rows), use_container_width=True, hide_index=True)
    _completeness_actions = st.columns(3)
    if _completeness_actions[0].button(T("Open Fieldwork", "Fieldwork ဖွင့်မယ်"), key="analysis_open_fieldworks"):
        st.session_state["page"] = "Fieldworks"
        st.rerun()
    if _completeness_actions[1].button(T("Open Transcripts", "Transcripts ဖွင့်မယ်"), key="analysis_open_transcripts"):
        st.session_state["page"] = "Transcripts"
        st.rerun()
    if _completeness_actions[2].button(T("Open Data Cleansing", "Data Cleansing ဖွင့်မယ်"), key="analysis_open_cleansing"):
        st.session_state["page"] = "Data Cleansing"
        st.rerun()
    st.divider()
    # v3.97: a batch queue that is not finished yet blocks analysis — the
    # owner runs analysis only when every queued transcript is done.
    # Projects with no batch queue are never blocked.
    _batch_blocked, _batch_missing = batch_queue_status()
    if _batch_blocked:
        st.warning(T(
            f"Batch transcription is not finished yet — analysis waits until every queued transcript is done. Still to transcribe: {', '.join(_batch_missing)}",
            f"Batch transcription မပြီးသေးဘူး — queue ထဲက transcript အားလုံး ပြီးမှ analysis လုပ်မယ်။ ကျန်သေးတယ်: {', '.join(_batch_missing)}"))
        if st.button(T("Open Batch Processing", "Batch Processing ဖွင့်မယ်"), key="analysis_open_batch"):
            st.session_state["page"] = "Batch Processing"
            st.rerun()
    if not full_files:
        st.warning(T("No full transcript yet — merge on the Transcripts page first.", "Full transcript မရှိသေးပါ — အရင် Transcripts page မှာ Merge လုပ်ပါ။"))
    else:
        names = [f.name for f in full_files]
        file_map = {f.name: f for f in full_files}
        if pending:
            st.caption(T("Not merged yet: " + ", ".join(f"{k} ({n} chunks)" for k, n in pending) + " — merge on the Transcripts page.", "Merge မလုပ်ရသေးဘူး: " + ", ".join(f"{k} ({n} chunks)" for k, n in pending) + " — Transcripts page မှာ Merge လုပ်ပါ။"))

        st.subheader(T("Analysis Planner", "Analysis Planner"))
        st.caption(T("Before analysis: look at the Brief + Discussion Guide + Questionnaire + transcripts together and plan first.", "Analysis မလုပ်ခင်: Brief + Discussion Guide + Questionnaire + transcript ပေါင်းကြည့်ပြီး plan အရင် ဆွဲမယ်။"))
        # Use the saved Brief, Discussion Guide and Screener as the analysis
        # pre-read; the DG and Screener are stored in Research Design.
        _brief = load_brief()
        brief_text = _brief.get("objectives", "")
        dg_text = str(_analysis_design.get("dg_text") or "")
        _analysis_qdata = _analysis_design.get("questionnaire") or {}
        if isinstance(_analysis_qdata, list):
            _analysis_qdata = {"questions": _analysis_qdata}
        _analysis_q_lines = []
        if isinstance(_analysis_qdata, dict):
            for _qi, _q in enumerate(_analysis_qdata.get("questions") or [], start=1):
                if not isinstance(_q, dict):
                    continue
                _q_code = str(_q.get("code") or f"Q{_qi}").strip()
                _q_section = str(_q.get("section") or "").strip()
                _q_text_en = str(_q.get("question_en") or "").strip()
                _q_text_mm = str(_q.get("question_mm") or "").strip()
                _q_text = _q_text_en or _q_text_mm
                if not _q_text:
                    continue
                if _q_text_mm and _q_text_mm != _q_text_en:
                    _q_text += f" / {_q_text_mm}"
                _q_line = f"{_q_code}" + (f" [{_q_section}]" if _q_section else "") + f" {_q_text}"
                _q_options_en = str(_q.get("options_en") or "").strip()
                _q_options_mm = str(_q.get("options_mm") or "").strip()
                _q_options = _q_options_en or _q_options_mm
                if _q_options_mm and _q_options_mm != _q_options_en:
                    _q_options += f" / {_q_options_mm}" if _q_options else _q_options_mm
                if _q_options:
                    _q_line += f" (Options: {_q_options})"
                _analysis_q_lines.append(_q_line)
        _saved_questionnaire_text = "\n".join(_analysis_q_lines)
        if brief_text or dg_text or _saved_questionnaire_text:
            with st.expander(T("Brief, Discussion Guide & Screener (saved project records)", "Brief, Discussion Guide နဲ့ Screener (project မှာ သိမ်းထားတာ)")):
                if brief_text:
                    st.markdown(f"**{T('Objective', 'ရည်ရွယ်ချက်')}**")
                    st.text(brief_text)
                if dg_text:
                    st.markdown(f"**{T('Discussion Guide', 'Discussion Guide')}**")
                    st.text(dg_text)
                if _saved_questionnaire_text:
                    st.markdown(f"**{T('Screener / Questionnaire', 'Screener / Questionnaire')}**")
                    st.text(_saved_questionnaire_text)
                st.caption(T("Edit the Brief on Client Brief and the instruments on Research Design.", "Brief ကို Client Brief မှာ၊ instrument တွေကို Research Design မှာ ပြင်ပါ။"))
        else:
            st.info(T("No brief saved yet — fill in the Client Brief page first.", "Brief မသိမ်းရသေးဘူး — အရင် Client Brief page မှာ ဖြည့်ပါ။"))
        _analysis_questionnaire_key = f"analysis_questionnaire_{current_project()}"
        if _analysis_questionnaire_key not in st.session_state:
            st.session_state[_analysis_questionnaire_key] = _saved_questionnaire_text
        questionnaire_text = st.text_area(T("Screener / Questionnaire context (prefilled from Research Design; editable)", "Screener / Questionnaire အချက်အလက် (Research Design ကနေ ဖြည့်ထားပြီး ပြင်လို့ရတယ်)"), key=_analysis_questionnaire_key, height=150)
        collection_tool = st.selectbox(
            T("Data collection tool", "Data ကောက်တဲ့ tool"),
            ["Google Forms", "SurveyMonkey", "Kobo Collect", T("Other", "အခြား")],
            key="collection_tool",
        )
        plan_transcripts = st.multiselect(
            T("Pick transcripts for the plan", "Plan အတွက် transcript တွေ ရွေးပါ"),
            names,
            key="plan_transcripts",
        )
        st.caption(T("The transcripts you pick for the plan must match the ones you pick for Analyze below.", "Plan အတွက် ရွေးတဲ့ transcript တွေနဲ့ အောက်က Analyze အတွက် ရွေးတာ တူရမယ်။"))
        if st.button("Plan analysis"):
            if not brief_text.strip() and not dg_text.strip() and not questionnaire_text.strip():
                st.warning(T("Add at least one of Brief / Discussion Guide / Questionnaire.", "Brief / Discussion Guide / Questionnaire အနည်းဆုံး တစ်ခု ထည့်ပါ။"))
            elif not plan_transcripts:
                st.warning(T("Pick at least 1 transcript for the plan.", "Plan အတွက် transcript အနည်းဆုံး ၁ ခု ရွေးပါ။"))
            else:
                # office32: plan input is size-guarded (labelled excerpts at
                # real scale) instead of one oversized call.
                combined_plan, _plan_excerpted = _plan_transcript_input(
                    [(name, file_map[name].read_text(encoding="utf-8")) for name in plan_transcripts])
                if _plan_excerpted:
                    st.caption(T("Many transcripts: the plan uses a labelled start+end excerpt of each file (planning only — analysis still reads every word).",
                                 "Transcript များတယ်: plan အတွက် ဖိုင်တစ်ခုချင်းစီရဲ့ အစ+အဆုံး excerpt သုံးတယ် (plan အတွက်ပဲ — analysis က စကားလုံးတိုင်း ဖတ်တယ်)။"))
                plan_prompt = (
                    PROMPT_LIBRARY["planning"]["template"]
                    + ("\nNOTE: transcript excerpts (start + end of each file) are provided for planning only; the full analysis reads every word.\n" if _plan_excerpted else "")
                    + "\n\nClient Brief / Objective:\n" + brief_text + "\n\nDiscussion Guide:\n" + dg_text + "\n\nQuestionnaire:\n" + questionnaire_text + "\n\nData collection tool: " + collection_tool + "\n\nTranscripts:\n" + combined_plan
                )
                with st.spinner(T("Planning... (many transcripts can take a few minutes)", "Planning... (transcript များရင် မိနစ်အနည်းငယ် ကြာနိုင်တယ်)")):
                    plan_result, plan_model = ask_gemini(plan_prompt)
                if plan_result:
                    st.success(f"Done — model: {plan_model}")
                    plan_ids = short_ids_for(plan_transcripts)
                    plan_file = store_write_text("analysis", f"plan_{'-'.join(plan_ids)}.txt", plan_result)
                    st.session_state["current_plan"] = plan_result
                    st.session_state["current_plan_name"] = plan_file.name
                    st.caption(f"Saved: {plan_file.name}")
                else:
                    st.error(f"Failed: {plan_model}")

        plan_files = sorted(ANALYSIS_DIR.glob("plan_*.txt"), key=lambda f: f.name)
        if plan_files:
            plan_names = [f.name for f in plan_files]
            plan_selected = st.selectbox(T("Pick a saved plan", "သိမ်းထားတဲ့ plan ရွေးပါ"), plan_names)
            if st.button("Load plan"):
                st.session_state["current_plan"] = (ANALYSIS_DIR / plan_selected).read_text(encoding="utf-8")
                st.session_state["current_plan_name"] = plan_selected
                st.success(f"Loaded: {plan_selected}")

        if st.session_state.get("current_plan"):
            st.caption(f"Current plan: {st.session_state.get('current_plan_name')}")
            with st.expander(T("View plan", "Plan ကြည့်ပါ")):
                st.markdown(st.session_state["current_plan"])

        st.divider()
        has_plan = st.session_state.get("current_plan") is not None
        use_plan = st.checkbox(
            T("Analyse following the approved plan", "Approved plan အတိုင်း analyse လုပ်မယ်"),
            value=has_plan,
            disabled=not has_plan,
        )
        mode = st.radio(T("Analysis mode", "Analysis ပုံစံ"), ["single", "multi"], format_func=lambda v: T("One transcript", "တစ်ခုတည်း") if v == "single" else T("Many (multi)", "အများကြီး (multi)"), horizontal=True)
        if mode == "single":
            default_idx = names.index("interview_01_full.txt") if "interview_01_full.txt" in names else 0
            selected = st.selectbox(T("Pick a transcript", "Transcript ရွေးပါ"), names, index=default_idx)
            if st.button("Analyze", disabled=_batch_blocked):
                text = file_map[selected].read_text(encoding="utf-8")
                if use_plan and st.session_state.get("current_plan"):
                    prompt = plan_based_prompt(st.session_state["current_plan"], text, 1) + _theme_scope_block()
                else:
                    prompt = PROMPT_LIBRARY["qualitative"]["template"] + _theme_scope_block() + "\n\nTranscript:\n" + text
                with st.spinner(T("Analyzing... (please wait)", "Analyzing... (ခဏစောင့်ပါ)")):
                    result, model = ask_gemini(prompt)
                if result:
                    st.success(f"Done — model: {model}")
                    analysis_file = store_write_text("analysis", next_analysis_output_name(selected), result)
                    st.session_state["last_analysis"] = analysis_file.name
                    st.caption(T(f"Saved: {analysis_file.name} — reopen it under Saved analyses below.", f"Saved: {analysis_file.name} — အောက်က Saved analyses မှာ ပြန်ဖွင့်လို့ရတယ်။"))
                else:
                    st.error(f"Failed: {model}")
        else:
            selected_multi = st.multiselect(
                T("Pick transcripts (whole groups are fine — analysis runs group by group)", "Transcript တွေ ရွေးပါ (group အကုန်ရွေးလို့ရတယ် — analysis က group တစ်ခုချင်းစီ လုပ်မယ်)"),
                names,
            )
            # office32: show the real size + call count before spending quota.
            _multi_items = [(name, file_map[name].read_text(encoding="utf-8")) for name in selected_multi]
            _multi_batches = analysis_batches(_multi_items) if _multi_items else []
            _multi_chars = sum(len(t) for _n, t in _multi_items)
            if selected_multi:
                _calls = len(_multi_batches) + (1 if len(_multi_batches) > 1 else 0)
                st.caption(T(
                    f"{len(selected_multi)} file(s), {_multi_chars:,} characters → {len(_multi_batches)} batch(es) "
                    f"({', '.join(b['label'] for b in _multi_batches)}) = {_calls} AI call(s). "
                    "People counts are counted by Python from the speaker map, never written by the AI.",
                    f"ဖိုင် {len(selected_multi)} ခု၊ စာလုံး {_multi_chars:,} → batch {len(_multi_batches)} ခု "
                    f"({', '.join(b['label'] for b in _multi_batches)}) = AI call {_calls} ခု။ "
                    "လူအရေအတွက်ကို speaker map ကနေ Python နဲ့ ရေတွက်တယ်၊ AI က မရေးဘူး။"))
            if selected_multi and st.button("Analyze multi", disabled=_batch_blocked):
                _batch_results, _batch_models, _failed = [], [], None
                for _bi, _batch in enumerate(_multi_batches, 1):
                    if use_plan and st.session_state.get("current_plan"):
                        _bprompt = plan_based_prompt(st.session_state["current_plan"], _batch["text"], len(_batch["files"]))
                    else:
                        _bprompt = (
                            PROMPT_LIBRARY["qualitative"]["variants"]["Multi-interview"].format(count=len(_batch["files"]))
                            + "\n\nTranscripts:\n" + _batch["text"]
                        )
                    _bprompt += _theme_scope_block() + "\n\n" + NO_PEOPLE_COUNTS_RULE
                    with st.spinner(T(f"Analyzing batch {_bi}/{len(_multi_batches)}: {_batch['label']}...",
                                      f"Batch {_bi}/{len(_multi_batches)} analyse လုပ်နေတယ်: {_batch['label']}...")):
                        _bres, _bmodel = ask_gemini(_bprompt)
                    if not _bres:
                        _failed = (_batch["label"], _bmodel)
                        break
                    _bres = _strip_ai_people_counts(_bres)
                    _batch_results.append((_batch, _bres))
                    _batch_models.append(_bmodel)
                    if len(_multi_batches) > 1:
                        # each group analysis is saved on its own: a later
                        # failure never loses finished groups.
                        store_write_text("analysis", next_analysis_output_name(
                            f"multi_{_batch['label'].replace(' ', '_')}_group"), _bres)
                if _failed:
                    st.error(T(f"Failed on batch '{_failed[0]}': {_failed[1]} — {len(_batch_results)} finished batch(es) were saved under Saved analyses; fix the cause and run again.",
                               f"Batch '{_failed[0]}' မှာ မအောင်မြင်ဘူး: {_failed[1]} — ပြီးတဲ့ batch {len(_batch_results)} ခု Saved analyses မှာ သိမ်းထားတယ်; အကြောင်းရင်း ပြင်ပြီး ပြန်လုပ်ပါ။"))
                elif len(_batch_results) == 1:
                    result = _batch_results[0][1]
                    result += python_people_counts_section(result, _load_speaker_map_rows())
                    st.success(f"Done — model: {_batch_models[0]}")
                    short_ids = short_ids_for(selected_multi)
                    analysis_file = store_write_text("analysis", next_analysis_output_name(f"multi_{'-'.join(short_ids)}"), result)
                    st.session_state["last_analysis"] = analysis_file.name
                    st.caption(T(f"Saved: {analysis_file.name} — reopen it under Saved analyses below.", f"Saved: {analysis_file.name} — အောက်က Saved analyses မှာ ပြန်ဖွင့်လို့ရတယ်။"))
                elif _batch_results:
                    _combine_input = "".join(
                        f"\n\n=== Batch analysis: {_b['label']} ({', '.join(_b['files'])}) ===\n{_r}"
                        for _b, _r in _batch_results)
                    if use_plan and st.session_state.get("current_plan"):
                        _cprompt = (PLAN_APPLY_TEMPLATE.format(plan=st.session_state["current_plan"])
                                    + "\n" + NO_PEOPLE_COUNTS_RULE
                                    + "\nCombine these per-group analyses into one, following the plan sections exactly. "
                                      "Use ONLY what they say; keep quotes verbatim with attribution; name disagreement between groups.\n"
                                    + _combine_input)
                    else:
                        _cprompt = COMBINE_ANALYSIS_TEMPLATE + "\nBatch analyses:\n" + _combine_input
                    with st.spinner(T("Combining group analyses...", "Group analysis တွေ ပေါင်းနေတယ်...")):
                        result, model = ask_gemini(_cprompt)
                    if result:
                        result = _strip_ai_people_counts(result)
                        result += python_people_counts_section(result, _load_speaker_map_rows())
                        st.success(f"Done — {len(_batch_results)} group batch(es) + combine, model: {model}")
                    else:
                        # combine failed: keep every group analysis, clearly
                        # labelled, instead of losing the work.
                        result = ("## Group analyses (combine step failed — read per group)\n"
                                  + _combine_input)
                        result += python_people_counts_section(result, _load_speaker_map_rows())
                        st.warning(T(f"Combine call failed ({model}); the {len(_batch_results)} group analyses were saved together instead.",
                                     f"Combine call မအောင်မြင်ဘူး ({model}); group analysis {len(_batch_results)} ခုကို အတူတူ သိမ်းထားတယ်။"))
                    short_ids = short_ids_for(selected_multi)
                    analysis_file = store_write_text("analysis", next_analysis_output_name(f"multi_{'-'.join(short_ids)}"), result)
                    st.session_state["last_analysis"] = analysis_file.name
                    st.caption(T(f"Saved: {analysis_file.name} — reopen it under Saved analyses below.", f"Saved: {analysis_file.name} — အောက်က Saved analyses မှာ ပြန်ဖွင့်လို့ရတယ်။"))

        st.divider()
        st.subheader(T("Saved analyses", "သိမ်းထားတဲ့ analysis များ"))
        saved = sorted(ANALYSIS_DIR.glob("*_analysis.txt"), key=lambda f: f.name)
        if saved:
            saved_names = [f.name for f in saved]
            last = st.session_state.get("last_analysis")
            default_saved = saved_names.index(last) if last in saved_names else 0
            saved_selected = st.selectbox(T("Pick a saved analysis", "သိမ်းထားတာ ရွေးပါ"), saved_names, index=default_saved)
            saved_text = (ANALYSIS_DIR / saved_selected).read_text(encoding="utf-8")
            if looks_like_html(saved_text):
                saved_text = html_to_text(saved_text)
            st.markdown(saved_text)
            st.download_button(
                "Download saved analysis (.txt)",
                data=(ANALYSIS_DIR / saved_selected).read_bytes(),
                file_name=saved_selected,
                mime="text/plain",
            )
            _ec_stem = saved_selected[:-4] if saved_selected.endswith(".txt") else saved_selected
            _ec_path = NOTES_DIR / f"evidence_check_{_ec_stem}.txt"
            if _ec_path.exists():
                _ec_lines = _ec_path.read_text(encoding="utf-8", errors="replace").splitlines()
                _ec_score = _ec_lines[1] if len(_ec_lines) > 1 else ""
                st.caption("Evidence: " + _ec_score)
            else:
                st.caption(T("Evidence: not yet verified.", "Evidence: မစစ်ရသေးဘူး။"))
            if st.button(T("Verify evidence", "Evidence စစ်မယ်"), key="ma_verify_evidence") or rfo.act_take("ma_verify_evidence"):
                with st.spinner(T("Verifying quotes against transcripts... (no AI call)", "Transcript တွေနဲ့ quote တွေ တိုက်စစ်နေတယ်... (AI မသုံးဘူး)")):
                    _ev_results, _ev_score, _ev_path = run_evidence_check(saved_selected)
                st.success(T(f"Verified: {_ev_score[0]} of {_ev_score[1]} findings",
                             f"စစ်ပြီးပြီ: finding {_ev_score[1]} ခု ထဲက {_ev_score[0]} ခု အတည်ပြုနိုင်တယ်"))
                _ev_rows = [{
                    "Finding": r["finding"][:120],
                    "Quote": r["quote"][:120],
                    "Source": r["source"],
                    "Claimed n": r["claimed_n"] if r["claimed_n"] is not None else "",
                    "Found n": r["found_n"],
                    "Status": r["status"],
                    "Reason": r["reason"],
                } for r in _ev_results]
                st.dataframe(pd.DataFrame(_ev_rows))
                st.download_button(
                    "Download evidence check (.txt)",
                    data=_ev_path.read_bytes(),
                    file_name=_ev_path.name,
                    mime="text/plain",
                    key="ma_dl_evidence",
                )
        else:
            st.info(T("No saved analysis yet.", "သိမ်းထားတဲ့ analysis မရှိသေးပါ။"))

        st.divider()
        st.subheader(T("Cross-interview themes", "Theme တွေ — transcript တိုင်းမှာ ပါမပါ"))
        _th_themes, _th_files = cross_interview_themes()
        if not _th_themes:
            st.info(T("No single-transcript analyses yet — analyze transcripts one by one first.",
                      "Transcript တစ်ခုချင်းစီ analyse လုပ်ထားတာ မရှိသေးဘူး — အရင် တစ်ခုချင်းစီ analyse လုပ်ပါ။"))
        else:
            _th_rows = {}
            for _th, _counts in _th_themes.items():
                _th_rows[_th] = {f: (f"✓ {_counts[f]}" if _counts.get(f) else "—") for f in _th_files}
            st.dataframe(pd.DataFrame.from_dict(_th_rows, orient="index"))
            st.caption(T("✓ n = findings in that theme for that transcript. Multi-interview analyses are not listed here — they already combine interviews.",
                         "✓ n = အဲဒီ transcript မှာ အဲဒီ theme အောက် finding အရေအတွက်။ Multi-interview analysis တွေ ဒီမှာ မပါဘူး — သူတို့က interview တွေ ပေါင်းပြီးသား။"))

    # office12: Python audit on 3.4 — the SAME function as 3.3 Coding > Matrix (rf_persona.render_audit).
    # No AI call; saves through the app's storage; a fault here never stops the page.
    if rfp is not None:
        st.divider()
        try:
            _pa_data, _pa_bad = load_coded_quotes()
            _pa_cb, _pa_cb_bad = load_codebook()
            if _pa_bad:
                st.caption(T("Python audit: the saved coding file could not be read, so the audit is not shown here.",
                             "Python audit: သိမ်းထားတဲ့ coding ဖိုင်ကို ဖတ်မရလို့ audit ကို ဒီမှာ မပြဘူး။"))
            else:
                rfp.render_audit(_rfp_store(), T, _pa_data.get("quotes", []), _pa_cb, rfc, _rfp_pieces(),
                                 _rfp_read_piece, where="analysis")
        except (KeyboardInterrupt, SystemExit):
            raise
        except Exception as _pa_e:
            if type(_pa_e).__name__ in ("RerunException", "StopException", "RerunData"):
                raise
            st.caption(T(f"The Python audit section hit a fault and was skipped; nothing else is affected. ({type(_pa_e).__name__}: {str(_pa_e)[:200]})",
                         f"Python audit အပိုင်းမှာ ချို့ယွင်းချက်ဖြစ်လို့ ကျော်လိုက်တယ်; တခြားဘာမှ မထိခိုက်ဘူး။ ({type(_pa_e).__name__}: {str(_pa_e)[:200]})"))

elif page == "Quantitative Analysis":
    st.title("Quantitative Analysis")
    st.caption("Survey data (Google Forms / SurveyMonkey / Kobo Collect export — CSV / XLSX) → counts, %, charts, cross-tab.")
    # office40: Charts from saved survey files (Python counts, base N, (*) small base)
    if rfch is not None:
        try:
            rfch.render_charts_section(st, NOTES_DIR, (load_fieldwork().get("survey_files") or []), T=T)
        except Exception as _ch_e:
            st.warning(f"⚠️ Charts unavailable: {_ch_e}")
        st.divider()
    _quant_clean_files = sorted(NOTES_DIR.glob("*_cleaned_v*.csv"), key=lambda f: f.name)
    if _quant_clean_files:
        _quant_source_mode = st.radio(T("Data source", "ဒေတာရင်းမြစ်"),
                                      ["clean", "upload"],
                                      format_func=lambda v: T("Use a saved clean copy", "သိမ်းထားတဲ့ clean copy သုံးမယ်") if v == "clean" else T("Upload another file", "တခြားဖိုင်တင်မယ်"),
                                      horizontal=True, key="quant_source_mode")
    else:
        _quant_source_mode = "upload"
        st.caption(T("No saved clean copies yet — files created on Data Cleansing will appear here.",
                     "သိမ်းထားတဲ့ clean copy မရှိသေးပါ — Data Cleansing မှာ ဖန်တီးထားတဲ့ဖိုင်တွေ ဒီမှာပေါ်ပါမယ်။"))
    df = None
    _quant_source_name = ""
    if _quant_clean_files and _quant_source_mode == "clean":
        _quant_source_name = st.selectbox(T("Choose a clean survey file", "Clean survey ဖိုင်ရွေးပါ"),
                                          [f.name for f in _quant_clean_files], key="quant_clean_file")
        try:
            df = pd.read_csv(NOTES_DIR / _quant_source_name)
            st.caption(T(f"Using the saved clean copy: {_quant_source_name}", f"သိမ်းထားတဲ့ clean copy ကို သုံးနေပါတယ်: {_quant_source_name}"))
        except Exception as e:
            st.error(T(f"Could not read the clean copy: {e}", f"Clean copy ကို ဖတ်မရပါ: {e}"))
    else:
        uploaded = st.file_uploader(T("Upload a survey file (CSV / XLSX)", "Survey file တင်ပါ (CSV / XLSX)"), type=["csv", "xlsx"])
        if uploaded is not None:
            _quant_source_name = uploaded.name
            try:
                if uploaded.name.lower().endswith(".csv"):
                    df = pd.read_csv(uploaded)
                else:
                    df = pd.read_excel(uploaded)
            except ImportError:
                st.error(T("openpyxl is not installed — run this in PowerShell: .\\.venv\\Scripts\\python.exe -m pip install openpyxl", "openpyxl မရှိသေးဘူး — PowerShell မှာ ဒါ run လုပ်ပါ: .\\.venv\\Scripts\\python.exe -m pip install openpyxl"))
            except Exception as e:
                st.error(T(f"Could not read the file: {e}", f"File ဖတ်မရပါ: {e}"))
    if df is not None:
        st.write(f"Rows: {len(df)} | Columns: {len(df.columns)}")
        st.dataframe(df.head(5))
        summary_lines = [f"Quant summary — {_quant_source_name}", f"Rows: {len(df)}", ""]
        cat_cols = []
        for col in df.columns:
            series = df[col].dropna()
            n = len(series)
            nunique = series.nunique()
            st.subheader(f"{col}")
            summary_lines.append(f"## {col} (n={n})")
            if pd.api.types.is_numeric_dtype(series):
                counts = series.value_counts().sort_index()
                table = pd.DataFrame({"Count": counts, "%": (counts / n * 100).round(1)})
                st.dataframe(table)
                st.bar_chart(counts, color=rf.CHART_COLOR)
                st.caption(f"Mean: {series.mean():.2f}")
                summary_lines.append(f"Mean: {series.mean():.2f}")
                for val, cnt in counts.items():
                    summary_lines.append(f"- {val}: {cnt} ({cnt / n * 100:.1f}%)")
                if nunique <= 20:
                    cat_cols.append(col)
            elif nunique <= 20:
                counts = series.value_counts()
                table = pd.DataFrame({"Count": counts, "%": (counts / n * 100).round(1)})
                st.dataframe(table)
                st.bar_chart(counts, color=rf.CHART_COLOR)
                for val, cnt in counts.items():
                    summary_lines.append(f"- {val}: {cnt} ({cnt / n * 100:.1f}%)")
                cat_cols.append(col)
            else:
                st.caption(T(f"Open text — {nunique} unique answers. Examples:", f"Open text — {nunique} unique answers. နမူနာ:"))
                for val in series.head(5):
                    st.write(f"- {val}")
                summary_lines.append(f"Open text — {nunique} unique answers.")
            summary_lines.append("")
        if len(cat_cols) >= 2:
            st.divider()
            st.subheader("Cross-tab")
            col_a = st.selectbox(T("First question", "ပထမ မေးခွန်း"), cat_cols, key="xtab_a")
            col_b = st.selectbox(T("Second question", "ဒုတိယ မေးခွန်း"), cat_cols, index=1 if len(cat_cols) > 1 else 0, key="xtab_b")
            if col_a != col_b:
                ctab = pd.crosstab(df[col_a], df[col_b])
                st.dataframe(ctab)
                summary_lines.append("## Cross-tab")
                summary_lines.append(f"{col_a} x {col_b}")
                summary_lines.append(ctab.to_string())
        if st.button("Save quant summary"):
            out_file = store_write_text("analysis", f"quant_{Path(_quant_source_name).stem}.txt", "\n".join(summary_lines))
            st.success(f"Saved: {out_file.name}")
            st.download_button(
                "Download quant summary (.txt)",
                data=out_file.read_bytes(),
                file_name=out_file.name,
                mime="text/plain",
            )
        if st.button("Interpret with AI"):
            _qprompt = PROMPT_LIBRARY["quantitative"]["template"] + "\n\nSurvey results:\n" + "\n".join(summary_lines)
            with st.spinner("Interpreting..."):
                _qres, _qmodel = ask_gemini(_qprompt)
            if _qres:
                _qfile = store_write_text("analysis", f"quant_{Path(_quant_source_name).stem}_interpretation.txt", _qres)
                st.success(f"Done — model: {_qmodel} — Saved: {_qfile.name}")
            else:
                st.error(f"Failed: {_qmodel}")

elif page == "Insights":
    # v3.60 fix F3 (also brings back the save_insights calls): page body restored from v3.47 (bda6fc7e); it was dropped in 127000c8.
    # Stage 5 (v3.27): build insight cards from SAVED outputs — Qual
    # analysis files + Quant summaries. Nothing is invented: a missing
    # input is shown as missing, with a link to the page that makes it.
    st.title(T("Insights", "Insights"))
    _ins_qual = _ins_qual_findings()
    _ins_quant = _ins_quant_numbers()
    _ins_design = load_design()
    _ins_personas = [p.get("name") for p in (_ins_design.get("personas") or []) if isinstance(p, dict) and p.get("name")]
    _ins_sections = _ins_dg_sections()
    st.write(("✓ " if _ins_qual else "○ ") + T(f"Qualitative findings saved: {len(_ins_qual)}", f"သိမ်းထားတဲ့ Qualitative finding: {len(_ins_qual)}"))
    st.write(("✓ " if _ins_quant else "○ ") + T(f"Quantitative numbers saved: {len(_ins_quant)}", f"သိမ်းထားတဲ့ Quantitative နံပါတ်: {len(_ins_quant)}"))
    # office-ui start — read-only views of SAVED findings; nothing is generated here.
    if _ins_qual:
        _rfo_rows = rfo.findings_to_rows(_ins_qual)
        _rfo_tab_grid, _rfo_tab_view, _rfo_tab_slides = st.tabs([
            T("Grid", "ဇယား"), T("Explore", "စစ်ထုတ်ကြည့်ရန်"), T("Slides", "Slide များ")])
        with _rfo_tab_grid:
            rfo.formula_bar(T("Evidence", "Evidence"),
                            T(f"{len(_rfo_rows)} rows · one row per quote · from saved analysis files",
                              f"စာကြောင်း {len(_rfo_rows)} · quote တစ်ခု တစ်ကြောင်း · သိမ်းထားတဲ့ analysis ဖိုင်များမှ"))
            rfo.evidence_grid(_rfo_rows, [
                ("finding", T("Finding", "Finding")), ("quote", T("Quote", "Quote")),
                ("speaker", T("Speaker", "ပြောသူ")), ("source", T("Transcript", "Transcript")),
                ("section", T("Section", "အပိုင်း"))], key="rfo_ins_grid")
        with _rfo_tab_view:
            rfo.render_explorer(_rfo_rows, [
                ("source", T("Group / transcript", "အုပ်စု / Transcript")),
                ("speaker", T("Speaker", "ပြောသူ")), ("section", T("Section", "အပိုင်း"))],
                key="ins", table_columns=[("finding", T("Finding", "Finding")), ("quote", T("Quote", "Quote")),
                                          ("speaker", T("Speaker", "ပြောသူ")), ("source", T("Transcript", "Transcript"))])
        with _rfo_tab_slides:
            rfo.render_finding_slides(_ins_qual, key="ins", footer=current_project())
    # office-ui end
    if not _ins_qual and not _ins_quant:
        st.info(T("No analysis saved yet — analyze on the Market Analysis page (Qual) and save a quant summary on the Quantitative Analysis page first.",
                  "Analysis မသိမ်းရသေးဘူး — အရင် Market Analysis မှာ Qual analyse လုပ်ပြီး Quantitative Analysis မှာ quant summary သိမ်းပါ။"))
        if st.button(T("Open Market Analysis", "Market Analysis ဖွင့်မယ်"), key="ins_goto_ma"):
            st.session_state["page"] = "Market Analysis"
            st.rerun()  # v3.60: open the page on this click
        if st.button(T("Open Quantitative Analysis", "Quantitative Analysis ဖွင့်မယ်"), key="ins_goto_quant"):
            st.session_state["page"] = "Quantitative Analysis"
            st.rerun()  # v3.60: open the page on this click
    else:
        st.subheader(T("Build an insight", "Insight တစ်ခု ဆောက်မယ်"))
        _q_labels = [f"{q['section']} — {q['statement'][:90]}" for q in _ins_qual]
        _qi = 0
        if _q_labels:
            _qi = st.selectbox(T("Pick a Qual finding", "Qual finding ရွေးပါ"), range(len(_q_labels)),
                               format_func=lambda i: _q_labels[i], key="ins_pick_qual")
        _picked = _ins_qual[_qi] if _ins_qual else None
        if _picked:
            st.caption(T("Qual evidence:", "Qual evidence:"))
            for _qq in _picked.get("quotes", []):
                st.write(f"> \"{_qq.get('quote', '')}\" — Speaker {_qq.get('speaker', '')}, {_qq.get('source', '')}")
            if not _picked.get("quotes"):
                st.caption(T("This finding has no verbatim quote attached.", "ဒီ finding မှာ verbatim quote မပါဘူး။"))
        _qnum_labels = [f"{n['label']}: {n['value']} ({n['source']})" for n in _ins_quant]
        _picked_nums = []
        if _qnum_labels:
            _sel_nums = st.multiselect(T("Attach Quant numbers (optional)", "Quant နံပါတ်တွေ တွဲမယ် (မတွဲလည်းရတယ်)"), range(len(_qnum_labels)),
                                       format_func=lambda i: _qnum_labels[i], key="ins_pick_quant")
            _picked_nums = [_ins_quant[i] for i in _sel_nums]
        _sec_opts = _ins_sections if _ins_sections else [T("General", "အထွေထွေ")]
        _sec = st.selectbox(T("DG section it answers", "ဘယ် DG section ကို ဖြေတာလဲ"), _sec_opts, key="ins_section")
        _per_opts = _ins_personas if _ins_personas else [T("All", "အားလုံး")]
        _per = st.selectbox(T("Persona", "Persona"), _per_opts, key="ins_persona")
        _stmt_default = _picked["statement"] if _picked else ""
        _stmt = st.text_area(T("Insight statement (edit freely)", "Insight စာသား (စိတ်ကြိုက် ပြင်လို့ရတယ်)"),
                             value=_stmt_default, height=120, key=f"ins_statement_{_qi}")
        if st.button(T("Save insight", "Insight သိမ်းမယ်"), key="ins_save"):
            if not _stmt.strip():
                st.warning(T("Write the insight statement first.", "Insight စာသား အရင် ရေးပါ။"))
            else:
                _data = load_insights()
                _now = datetime.datetime.now(ZoneInfo("Asia/Rangoon"))
                _data.setdefault("insights", []).append({
                    "id": _now.strftime("%Y%m%d%H%M%S%f"),
                    "statement": _stmt.strip(),
                    "qual_evidence": _picked.get("quotes", []) if _picked else [],
                    "qual_source": _picked.get("analysis_file", "") if _picked else "",
                    "quant_evidence": _picked_nums,
                    "section": _sec, "persona": _per,
                    "created": _now.strftime("%Y-%m-%d %H:%M"),
                })
                save_insights(_data)
                st.success(T("Insight saved.", "Insight သိမ်းပြီးပြီ။"))
    _saved_ins = load_insights().get("insights", [])
    if _saved_ins:
        st.divider()
        st.subheader(T("Saved insights", "သိမ်းထားတဲ့ insight များ"))
        for _n, _ins in enumerate(_saved_ins):
            if not isinstance(_ins, dict):
                continue
            st.markdown(f"**{_ins.get('statement', '')}**")
            st.caption(T(f"Section: {_ins.get('section', '')} | Persona: {_ins.get('persona', '')} | {_ins.get('created', '')}",
                         f"Section: {_ins.get('section', '')} | Persona: {_ins.get('persona', '')} | {_ins.get('created', '')}"))
            for _qq in _ins.get("qual_evidence", []):
                st.write(f"> \"{_qq.get('quote', '')}\" — Speaker {_qq.get('speaker', '')}, {_qq.get('source', '')}")
            for _qn in _ins.get("quant_evidence", []):
                st.write(f"- {_qn.get('label', '')}: {_qn.get('value', '')} ({_qn.get('source', '')})")
            if st.button(T("Delete insight", "Insight ဖျက်မယ်"), key=f"ins_del_{_n}_{_ins.get('id', '')}"):
                # v3.60: remove exactly this one card. Matching by id removed
                # every insight without an id at once (and two such cards
                # crashed the page with a duplicate button key).
                _data = load_insights()
                _items = _data.get("insights", [])
                if _n < len(_items) and _items[_n] == _ins:
                    del _items[_n]
                elif _ins in _items:
                    _items.remove(_ins)
                _data["insights"] = _items
                save_insights(_data)
                st.rerun()
elif page == "Presentation":
    # v4.08 (Phase 1): Presentation is out of the menu — the page id is
    # kept (old links still resolve) but every visit redirects to Reports
    # (3.5), where the PPTX is exported from the report.
    st.session_state["page"] = "Reports"
    st.rerun()
elif page == "Reports":
    st.title(T("Reports", "Report များ"))
    _render_template_checklist("report")  # office24
    # Reports use the saved brief and research design as export context.
    _pbrief = load_brief()
    _pdesign = load_design()

    # v4.05: report theme selector lives at the TOP of the Reports page,
    # before the analysis gate — it was invisible when no analysis existed
    # (the page ended at the "No analysis yet" notice). Per project,
    # stored in .ui_prefs.json under report_themes {project: theme};
    # default is Cyan. The export controls below stay gated behind the
    # analysis check exactly as before.
    _proj = st.session_state.get("active_project", "Default")
    _stored_themes = _load_ui_prefs().get("report_themes", {})
    if not isinstance(_stored_themes, dict):
        _stored_themes = {}
    _theme_default = _stored_themes.get(_proj, "Cyan")
    if _theme_default not in REPORT_THEMES:
        _theme_default = "Cyan"
    theme = st.selectbox(T("Pick a theme", "Theme ရွေးပါ"),
                         list(REPORT_THEMES.keys()),
                         index=list(REPORT_THEMES.keys()).index(_theme_default))
    if theme != _theme_default:
        _stored_themes[_proj] = theme
        _update_ui_prefs(report_themes=_stored_themes)

    saved = sorted(ANALYSIS_DIR.glob("*_analysis.txt"), key=lambda f: f.name)
    if not saved:
        st.info(T("No analysis yet — Analyze on the Market Analysis page first.", "Analysis မရှိသေးပါ — အရင် Market Analysis မှာ Analyze လုပ်ပါ။"))
    else:
        saved_names = [f.name for f in saved]
        selected = st.selectbox(T("Pick an analysis", "Analysis ရွေးပါ"), saved_names)
        template = st.selectbox(T("Pick a template", "Template ရွေးပါ"), list(TEMPLATES.keys()))
        # v3.39: report types are built one at a time, in REPORT_TYPES
        # order — Summary first, Topline report second (v3.40),
        # Full report third (v3.41), Presentation fourth (v3.42),
        # Data only fifth (v3.43), Tabulation sixth (v3.44),
        # Transcripts seventh (v3.45) — all 7 types built.
        report_type = st.selectbox(T("Report type", "Report အမျိုးအစား"), REPORT_TYPES)
        _stem = selected[:-len("_analysis.txt")] if selected.endswith("_analysis.txt") else selected
        _report_artifacts = [
            ("Summary", f"{_stem}_summary.docx"),
            ("Topline report", f"{_stem}_topline.docx"),
            ("Full report", f"{_stem}_full_report.docx"),
            ("Presentation", f"{_stem}.pptx"),
            ("Data only", f"{_stem}_data.zip"),
            ("Tabulation", f"{_stem}_tabulation.xlsx"),
            ("Transcripts", f"{_stem}_transcripts.docx"),
        ]
        # office11: the count line + table are drawn into a placeholder and drawn again after the export
        # buttons further down, so a file exported in this run is counted in this run. (No rerun: a rerun
        # would wipe the "Done" line and the Download button.)
        _deliv_box = st.empty()
        _deliv_seen = []

        def _draw_deliverables():
            _ready = tuple((REPORTS_DIR / _name).exists() for _kind, _name in _report_artifacts)
            if _deliv_seen and _deliv_seen[-1] == _ready:
                return  # nothing new since the last draw
            _deliv_seen.append(_ready)
            _report_done_n = sum(_ready)
            with _deliv_box.container():
                st.caption(T("Deliverables order: Summary → Topline report → Full report → Presentation → Data only → Tabulation → Transcripts.",
                             "Deliverable အစဉ်: Summary → Topline report → Full report → Presentation → Data only → Tabulation → Transcripts။"))
                st.caption(T(f"Prepared for this analysis: {_report_done_n} of 7 deliverables.",
                             f"ဒီ analysis အတွက် ပြင်ဆင်ပြီး deliverable: ၇ ခုမှာ {_report_done_n} ခု။"))
                st.dataframe(pd.DataFrame([
                    {"Step": i, "Deliverable": T(_kind, _kind), "Status": T("Ready", "ရှိပြီး") if (REPORTS_DIR / _name).exists() else T("Not prepared", "မပြင်ဆင်ရသေး"), "File": _name}
                    for i, (_kind, _name) in enumerate(_report_artifacts, start=1)
                ]), use_container_width=True, hide_index=True)

        _draw_deliverables()
        _analysis_text = (ANALYSIS_DIR / selected).read_text(encoding="utf-8")
        if looks_like_html(_analysis_text):
            _analysis_text = html_to_text(_analysis_text)
        title_text = selected.replace("_analysis.txt", "").replace("_", " ")

        # office31: design-system export (20 templates, 23 themes) —
        # guarded module; a fault there never breaks this page.
        if rfde is not None:
            try:
                rfde.render_design_export(
                    T, _pbrief, _pdesign, _analysis_text, title_text,
                    _proj, selected, REPORTS_DIR, store_upload_existing,
                    persona_loader=lambda: _persona_report_data(_pbrief),
                    notes_dir=NOTES_DIR, store_write=store_write_text)
            except Exception as _rfde_e:
                st.warning(f"Design export unavailable: {_rfde_e}")

        # v3.28: PPTX is the main deliverable — it uses the assembled report
        # structure template (Qual or Quant, picked from the design method);
        # DOCX stays topline/summary — the original analysis + Executive
        # Summary. The summary comes from the saved topline when it exists,
        # else from the analysis's Key Findings.
        _insights = load_insights()
        _struct = _pick_report_template(_pdesign)
        if _struct == "quant":
            _assembled_text, _rep_included, _rep_missing = _assemble_quant_report(_analysis_text, _pbrief, _pdesign, _insights, _stem)
            _qn = _quant_total_n(_load_quant_texts())
            _pptx_footer = f"Base: N={_qn}" if _qn else None
            st.caption(T("Structure template: Quantitative report — picked from the design method.", "ပုံစံ: Quantitative report — design method ကနေ ရွေးထားတာ။"))
        else:
            _assembled_text, _rep_included, _rep_missing = _assemble_report(_analysis_text, _pbrief, _pdesign, _insights)
            _pptx_footer = None
            st.caption(T("Structure template: Qualitative report — picked from the design method.", "ပုံစံ: Qualitative report — design method ကနေ ရွေးထားတာ။"))
        _pptx_text, _summary_src = _report_text_with_summary(_assembled_text, _stem, _analysis_text)
        _docx_text, _ = _report_text_with_summary(_analysis_text, _stem)
        if _struct == "quant" and _summary_src == "existing":
            st.caption(T("Executive Summary is in the template order, with KPI cards from the survey data.", "Executive Summary က ပုံစံအစီအစဉ်အတိုင်း ပါတယ်, survey data က KPI cards နဲ့အတူ။"))
        elif _summary_src == "topline":
            st.caption(T("Executive Summary at the top is from the saved topline.", "အပေါ်က Executive Summary က သိမ်းထားတဲ့ topline ကနေ ယူထားတာ။"))
        elif _summary_src == "key_findings":
            st.caption(T("Executive Summary at the top is from the analysis Key Findings.", "အပေါ်က Executive Summary က analysis ရဲ့ Key Findings ကနေ ယူထားတာ။"))
        elif _summary_src == "existing":
            st.caption(T("This analysis already has an Executive Summary section.", "ဒီ analysis မှာ Executive Summary အပိုင်း ရှိနေပြီးသားမို့ ထပ်မထည့်ဘူး။"))
        else:
            st.caption(T("No Executive Summary available — create a topline below, or add a Key Findings section.", "Executive Summary မရှိသေးဘူး — အောက်မှာ topline လုပ်ပါ၊ ဒါမှမဟုတ် Key Findings အပိုင်း ထည့်ပါ။"))

        # PPTX title slide: client + export month, like the sample title slides.
        # v3.42: _pptx_subtitle is computed HERE (it only needs _pbrief +
        # today's date) so the Presentation branch below can use it — the
        # v3.39 wiring rule: every variable a button uses must be assigned
        # above it. The standalone "Export PPTX" button below still uses
        # the same subtitle.
        _pptx_subtitle = "Market Research AI — ResearchFlow"
        if _pbrief.get("client_name"):
            _pptx_subtitle += f" · {_pbrief['client_name']}"
        _pptx_subtitle += f" · {datetime.date.today().strftime('%b %Y')}"

        # v3.41: the report-type exports live HERE — after _stem /
        # _analysis_text / title_text AND _assembled_text are
        # assigned. v3.40 moved them after _stem/_analysis_text
        # (fixing the v3.39 NameError); v3.41 moves them after
        # _assembled_text too, so the Full report can render the
        # assembled Qual/Quant report text. v3.42 moves
        # _pptx_subtitle up here too, so Presentation can call
        # analysis_to_pptx with the same subtitle. v3.43 adds Data
        # only (fifth) — it uses _stem + the raw-data helpers only.
        # v3.44 adds Tabulation (sixth) — it uses _stem + the saved
        # quant summaries only. v3.45 adds Transcripts (seventh) — it
        # uses _stem + the cleaned transcripts only. All 7 types are
        # built; the else note below stays only as a guard for a
        # future unbuilt type.
        # Unbuilt types get an info note only, no export button;
        # the existing PPTX/DOCX exports below are untouched.
        if report_type == "Summary":
            if st.button("Export Summary (DOCX)"):
                _summary_text = _build_summary_text(_pbrief, _analysis_text, _stem, selected)
                _summary_path = REPORTS_DIR / f"{_stem}_summary.docx"
                with st.spinner(T("Exporting Summary...", "Summary ထုတ်နေပါတယ်...")):
                    analysis_to_docx(_clean_export(_summary_text), f"{title_text} — Summary", _summary_path)
                store_upload_existing("reports", _summary_path.name)
                st.success(f"Done — {_summary_path.name}")
                st.download_button(
                    "Download Summary (DOCX)",
                    data=_summary_path.read_bytes(),
                    file_name=_summary_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        elif report_type == "Topline report":
            _topline_lines, _topline_src = _topline_source(_analysis_text, _stem)
            if not _topline_lines:
                st.info(T("No topline yet — create the executive summary (topline) below first, or add an Executive Summary or Key Findings section to the analysis.",
                          "Topline မရှိသေးဘူး — အောက်မှာ executive summary (topline) အရင် လုပ်ပါ၊ ဒါမှမဟုတ် analysis မှာ Executive Summary ဒါမှမဟုတ် Key Findings အပိုင်း ထည့်ပါ။"))
            elif st.button("Export Topline (DOCX)"):
                _topline_path = REPORTS_DIR / f"{_stem}_topline.docx"
                with st.spinner(T("Exporting Topline...", "Topline ထုတ်နေပါတယ်...")):
                    # office33 (blocker 4): topline with verbatim quotes +
                    # Myanmar font; old text builder stays as fallback.
                    _tl_quotes_n = None
                    if rfpr is not None:
                        try:
                            _cq_data, _cq_bad = load_coded_quotes()
                            _, _tl_quotes_n = rfpr.build_topline_docx(
                                _pbrief, _analysis_text, f"{title_text} — Topline",
                                _topline_path, source_name=selected,
                                quotes=[] if _cq_bad else _cq_data.get("quotes", []))
                        except Exception:
                            _tl_quotes_n = None
                    if _tl_quotes_n is None:
                        _topline_text = _build_topline_text(_pbrief, _analysis_text, _stem, selected)
                        analysis_to_docx(_clean_export(_topline_text), f"{title_text} — Topline", _topline_path)
                    elif not _tl_quotes_n:
                        st.info(T("Topline exported without verbatim quotes — none found in the analysis or coded quotes.",
                                  "Topline ထုတ်ပြီးပြီ၊ verbatim quote မပါဘူး — analysis / coded quotes ထဲမှာ မတွေ့လို့။"))
                store_upload_existing("reports", _topline_path.name)
                st.success(f"Done — {_topline_path.name}")
                st.download_button(
                    "Download Topline (DOCX)",
                    data=_topline_path.read_bytes(),
                    file_name=_topline_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        elif report_type == "Full report":
            if st.button("Export Full report (DOCX)"):
                _full_path = REPORTS_DIR / f"{_stem}_full_report.docx"
                with st.spinner(T("Exporting Full report...", "Full report ထုတ်နေပါတယ်...")):
                    analysis_to_docx(_clean_export(_assembled_text), f"{title_text} — Full report", _full_path)
                store_upload_existing("reports", _full_path.name)
                st.success(f"Done — {_full_path.name}")
                st.download_button(
                    "Download Full report (DOCX)",
                    data=_full_path.read_bytes(),
                    file_name=_full_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        elif report_type == "Presentation":
            if st.button("Export Presentation (PPTX)"):
                _pres_path = REPORTS_DIR / selected.replace("_analysis.txt", ".pptx")
                with st.spinner(T("Exporting Presentation...", "Presentation ထုတ်နေပါတယ်...")):
                    analysis_to_pptx(_clean_export(_pptx_text), title_text, _pres_path, template,
                                     subtitle=_pptx_subtitle, footer=_pptx_footer, theme=theme)
                store_upload_existing("reports", _pres_path.name)
                st.success(f"Done — {_pres_path.name} ({template} · {theme})")
                st.download_button(
                    "Download Presentation (PPTX)",
                    data=_pres_path.read_bytes(),
                    file_name=_pres_path.name,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
        elif report_type == "Data only":
            _data_files = _data_only_files()
            if not _data_files:
                st.info(T("No raw data yet — collect survey responses or transcribe recordings first, then export the data.",
                          "Raw data မရှိသေးဘူး — survey response စုတာ ဒါမှမဟုတ် recording transcribe လုပ်တာ အရင် လုပ်ပါ၊ ပြီးမှ data ထုတ်ပါ။"))
            elif st.button("Export Data only (ZIP)"):
                _data_path = REPORTS_DIR / f"{_stem}_data.zip"
                with st.spinner(T("Exporting Data only...", "Data only ထုတ်နေပါတယ်...")):
                    _data_names = _write_data_zip(_data_path)
                store_upload_existing("reports", _data_path.name)
                st.success(f"Done — {_data_path.name} ({len(_data_names)} files)")
                st.download_button(
                    "Download Data only (ZIP)",
                    data=_data_path.read_bytes(),
                    file_name=_data_path.name,
                    mime="application/zip",
                )
        elif report_type == "Tabulation":
            _tab_stats = _quant_question_stats(_load_quant_texts())
            if not _tab_stats:
                st.info(T("No quant data yet — upload survey results and save a quant summary first, then export the tabulation.",
                          "Quant data မရှိသေးဘူး — survey result တင်ပြီး quant summary အရင် သိမ်းပါ၊ ပြီးမှ tabulation ထုတ်ပါ။"))
            elif st.button("Export Tabulation (XLSX)"):
                _tab_path = REPORTS_DIR / f"{_stem}_tabulation.xlsx"
                with st.spinner(T("Exporting Tabulation...", "Tabulation ထုတ်နေပါတယ်...")):
                    _tab_out, _tab_n, _tab_xtab = _build_tabulation_xlsx(_tab_path)
                if _tab_out is None:
                    st.error(_tab_n)
                else:
                    store_upload_existing("reports", _tab_path.name)
                    st.success(f"Done — {_tab_path.name} ({_tab_n} questions)")
                    st.download_button(
                        "Download Tabulation (XLSX)",
                        data=_tab_path.read_bytes(),
                        file_name=_tab_path.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
        elif report_type == "Transcripts":
            _tr_text, _tr_names = _build_transcripts_text()
            if not _tr_names:
                st.info(T("No transcripts yet — transcribe recordings first, then export the transcripts.",
                          "Transcript မရှိသေးဘူး — recording transcribe အရင် လုပ်ပါ၊ ပြီးမှ transcript ထုတ်ပါ။"))
            elif st.button("Export Transcripts (DOCX)"):
                _tr_path = REPORTS_DIR / f"{_stem}_transcripts.docx"
                with st.spinner(T("Exporting Transcripts...", "Transcripts ထုတ်နေပါတယ်...")):
                    analysis_to_docx(_tr_text, f"{title_text} — Transcripts", _tr_path)
                store_upload_existing("reports", _tr_path.name)
                st.success(f"Done — {_tr_path.name} ({len(_tr_names)} transcript{'' if len(_tr_names) == 1 else 's'})")  # v3.60 F9
                st.download_button(
                    "Download Transcripts (DOCX)",
                    data=_tr_path.read_bytes(),
                    file_name=_tr_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        elif report_type == "Employee Personas":
            # office11: persona report (rf_infographic, Part D) on rf_persona's data, gated by rf_audit (Part C). No AI call.
            if rfp is None or rfc is None or rfd is None:
                _rfp_missing("rf_persona" if rfp is None else ("rf_audit" if rfc is None else "rf_infographic"))
            else:
                try:
                    _pr_cb, _pr_cb_bad = load_codebook()
                    _pr_data, _pr_bad = load_coded_quotes()
                    _pr_pptx = REPORTS_DIR / f"{_stem}_personas.pptx"
                    _pr_docx = REPORTS_DIR / f"{_stem}_personas.docx"

                    # office33: design-system persona deck/docx
                    # (rf_persona_report) from coded_quotes + personas +
                    # respondents + audit; old exporter below = fallback.
                    if rfpr is None:
                        st.info(T("Design persona export unavailable (rf_persona_report not loaded) — old exporter below.",
                                  "Design persona export သုံးလို့မရသေးဘူး (rf_persona_report မတက်ဘူး) — အောက်က exporter အဟောင်း သုံးပါ။"))
                    else:
                        _pr_design_pptx = REPORTS_DIR / f"{_stem}_personas_design.pptx"
                        _pr_design_docx = REPORTS_DIR / f"{_stem}_personas_design.docx"
                        _pr_col1, _pr_col2 = st.columns(2)
                        if _pr_col1.button(T("Generate persona deck (design PPTX)", "Persona deck ထုတ်ပါ (design PPTX)"), key="rfpr_deck_btn"):
                            try:
                                _pd = _persona_report_data(_pbrief)
                                with st.spinner(T("Generating persona deck...", "Persona deck ထုတ်နေပါတယ်...")):
                                    _deck_res = rfpr.build_persona_deck(
                                        _pd["personas"], _pd["quotes"], _pd["codebook"],
                                        _pr_design_pptx, respondents=_pd["respondents"],
                                        audit_result=_pd["audit_result"],
                                        objectives=_pd["objectives"], config=_pd["config"],
                                        project_config=_pd.get("project_config"),
                                        speaker_map=_pd.get("speaker_map"),
                                        participants=_pd.get("participants"),
                                        review_list=_pd.get("review_list"),
                                        brief=_pd.get("brief"),
                                        title=f"{title_text} — Employee Personas",
                                        project=_proj, subtitle=str(_pbrief.get("client_name", "")))
                                store_upload_existing("reports", _pr_design_pptx.name)
                                _prep = _deck_res.get("persona_report", {})
                                st.success(f"Done — {_pr_design_pptx.name} ({_deck_res.get('slides')} slides, "
                                           f"{_prep.get('personas_shown')} personas, base {_prep.get('mapped')} of {_prep.get('total')})")
                                for _sk in _prep.get("skipped_personas", []):
                                    st.caption(T(f"Skipped: {_sk}", f"ကျော်ခဲ့တာ: {_sk}"))
                                for _sk in _prep.get("skipped_sections", [])[:8]:
                                    st.caption(T(f"Skipped section: {_sk}", f"ကျော်ခဲ့တဲ့ section: {_sk}"))
                                st.caption(T(f"EVP source: {_pd['evp_reason']}", f"EVP အရင်းအမြစ်: {_pd['evp_reason']}"))
                            except Exception as _pd_e:
                                st.warning(T(f"Design persona deck not built: {_pd_e} — old exporter below still works.",
                                             f"Design persona deck မထုတ်ဘူး: {_pd_e} — အောက်က exporter အဟောင်း ဆက်သုံးလို့ရတယ်။"))
                        if _pr_col2.button(T("Generate persona summary (design DOCX)", "Persona summary ထုတ်ပါ (design DOCX)"), key="rfpr_docx_btn"):
                            try:
                                _pd = _persona_report_data(_pbrief)
                                with st.spinner(T("Generating persona summary...", "Persona summary ထုတ်နေပါတယ်...")):
                                    _, _prep = rfpr.build_persona_docx(
                                        _pd["personas"], _pd["quotes"], _pd["codebook"],
                                        _pr_design_docx, respondents=_pd["respondents"],
                                        audit_result=_pd["audit_result"],
                                        objectives=_pd["objectives"],
                                        title=f"{title_text} — Employee Personas")
                                store_upload_existing("reports", _pr_design_docx.name)
                                st.success(f"Done — {_pr_design_docx.name} ({_prep.get('personas_shown')} personas, "
                                           f"base {_prep.get('mapped')} of {_prep.get('total')})")
                                for _sk in _prep.get("skipped_personas", []):
                                    st.caption(T(f"Skipped: {_sk}", f"ကျော်ခဲ့တာ: {_sk}"))
                            except Exception as _pd_e:
                                st.warning(T(f"Design persona summary not built: {_pd_e} — old exporter below still works.",
                                             f"Design persona summary မထုတ်ဘူး: {_pd_e} — အောက်က exporter အဟောင်း ဆက်သုံးလို့ရတယ်။"))
                        for _pr_p, _pr_mime in ((_pr_design_pptx, "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
                                                (_pr_design_docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")):
                            if _pr_p.exists():
                                st.download_button(f"Download {_pr_p.name}", data=_pr_p.read_bytes(), file_name=_pr_p.name,
                                                   mime=_pr_mime, key=f"rfpr_dl_{_pr_p.suffix}")
                        st.caption(T("Old persona exporter (fallback) below.", "Persona exporter အဟောင်း (fallback) အောက်မှာ။"))

                    def _pr_export_pptx(_t, _ti, _p):
                        analysis_to_pptx(_clean_export(_t), _ti, _p, template)
                        store_upload_existing("reports", _p.name)
                        return _p.name

                    def _pr_export_docx(_t, _ti, _p):
                        analysis_to_docx(_t, _ti, _p)
                        store_upload_existing("reports", _p.name)
                        return _p.name

                    if _pr_bad:
                        st.warning(T("The saved coding file could not be read — the persona report is not built.",
                                     "သိမ်းထားတဲ့ coding ဖိုင်ကို ဖတ်မရဘူး — persona report မထုတ်ဘူး။"))
                    else:
                        rfp.render_persona_report(
                            _rfp_store(), T, _pr_data.get("quotes", []), _pr_cb, rfc, rfd,
                            exporters={"pptx": _pr_export_pptx, "docx": _pr_export_docx,
                                       "pptx_path": _pr_pptx, "docx_path": _pr_docx},
                            title=f"{title_text} — Employee Personas", project_name="",
                            pieces=_rfp_pieces(), read_piece=_rfp_read_piece)
                        for _pr_p, _pr_mime in ((_pr_pptx, "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
                                                (_pr_docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")):
                            if _pr_p.exists():
                                st.download_button(f"Download {_pr_p.name}", data=_pr_p.read_bytes(), file_name=_pr_p.name,
                                                   mime=_pr_mime, key=f"rfp_dl_{_pr_p.suffix}")
                except (KeyboardInterrupt, SystemExit):
                    raise
                except Exception as _pr_e:
                    if type(_pr_e).__name__ in ("RerunException", "StopException", "RerunData"):
                        raise
                    st.error(T(f"The persona report hit a fault and was stopped; the other report types are not affected. ({type(_pr_e).__name__}: {str(_pr_e)[:200]})",
                               f"Persona report မှာ ချို့ယွင်းချက်ဖြစ်လို့ ရပ်လိုက်တယ်; တခြား report အမျိုးအစားတွေ မထိခိုက်ဘူး။ ({type(_pr_e).__name__}: {str(_pr_e)[:200]})"))
        else:
            st.info(T(f"{report_type} is not built yet — report types are built one at a time, in order, starting with Summary.",
                      f"{report_type} ကို မဆောက်ရသေးဘူး — report အမျိုးအစားတွေကို အစဉ်အတိုင်း တစ်ခုချင်း ဆောက်နေတာ၊ Summary က အရင်ဆုံး။"))

        # v3.28: pre-export checks — warnings only, exports are never blocked.
        st.subheader(T("Pre-export checks", "ထုတ်ခင် စစ်ဆေးခြင်း"))
        if st.button(T("Run pre-export checks", "ထုတ်ခင် စစ်မယ်"), key="report_precheck_btn") or rfo.act_take("report_precheck_btn"):
            _en_issues = report_english_check(_pptx_text)
            _unverified, _ev_total, _ev_note = report_evidence_warnings(_analysis_text)
            st.session_state["report_precheck"] = {"en": _en_issues, "unverified": _unverified, "total": _ev_total, "note": _ev_note, "stem": _stem}
        _pc = st.session_state.get("report_precheck") or {}
        if _pc.get("stem") == _stem:
            if _pc.get("en"):
                _en_list = "; ".join(f"line {n}: {t[:80]}" for n, t in _pc["en"][:5])
                st.warning(T(f"English-only check: {len(_pc['en'])} non-English line(s) found.", f"English-only စစ်ဆေးမှု: English မဟုတ်တဲ့ စာကြောင်း {len(_pc['en'])} ကြောင်း တွေ့တယ်။") + " " + _en_list)
            else:
                st.success(T("English-only check: no non-English lines.", "English-only စစ်ဆေးမှု: English မဟုတ်တဲ့ စာကြောင်း မရှိဘူး။"))
            if _pc.get("note"):
                st.info(T(_pc["note"], "စစ်ဆေးဖို့ transcript မရှိသေးဘူး။"))
            elif _pc.get("total"):
                _uv = _pc["unverified"]
                if _uv:
                    _uv_list = "; ".join(r["finding"][:80] for r in _uv[:5])
                    st.warning(T(f"Evidence check: {len(_uv)} of {_pc['total']} finding(s) UNVERIFIED.", f"Evidence စစ်ဆေးမှု: finding {_pc['total']} ခုမှာ {len(_uv)} ခု အတည်မပြုနိုင်သေးဘူး။") + " " + _uv_list)
                else:
                    st.success(T(f"Evidence check: all {_pc['total']} finding(s) verified.", f"Evidence စစ်ဆေးမှု: finding {_pc['total']} ခု လုံး အတည်ပြုပြီးပြီ။"))

        col_pptx, col_docx = st.columns(2)
        # office11: drawn right after the two columns, so it sits under the two buttons
        st.caption(T("Quick exports — 'Export DOCX' / 'Export PPTX' here are quick files of the selected analysis; 'Export DOCX' is not the 'Full report' deliverable above (pick Report type 'Full report' for that).",
                     "အမြန် export — ဒီက 'Export DOCX' / 'Export PPTX' က ရွေးထားတဲ့ analysis ရဲ့ အမြန်ဖိုင်တွေပါ; 'Export DOCX' က အပေါ်က 'Full report' deliverable မဟုတ်ပါ (အဲဒါအတွက် Report အမျိုးအစား 'Full report' ကို ရွေးပါ)။"))
        if col_pptx.button("Export PPTX"):
            out_path = REPORTS_DIR / selected.replace("_analysis.txt", ".pptx")
            with st.spinner(T("Exporting PPTX...", "PPTX ထုတ်နေပါတယ်...")):
                analysis_to_pptx(_clean_export(_pptx_text), title_text, out_path, template,
                                 subtitle=_pptx_subtitle, footer=_pptx_footer, theme=theme)
            store_upload_existing("reports", out_path.name)
            st.success(f"Done — {out_path.name} ({template} · {theme})")
            st.download_button(
                "Download PPTX",
                data=out_path.read_bytes(),
                file_name=out_path.name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
        if col_docx.button("Export DOCX"):
            out_path = REPORTS_DIR / selected.replace("_analysis.txt", ".docx")
            with st.spinner("DOCX ထုတ်နေပါတယ်..."):
                analysis_to_docx(_clean_export(_docx_text), title_text, out_path)
            store_upload_existing("reports", out_path.name)
            st.success(f"Done — {out_path.name}")
            st.download_button(
                "Download DOCX",
                data=out_path.read_bytes(),
                file_name=out_path.name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

        _draw_deliverables()  # office11: count again, after the export buttons above
        st.divider()
        if st.button("Create executive summary (topline)"):
            analysis_text = (ANALYSIS_DIR / selected).read_text(encoding="utf-8")
            if looks_like_html(analysis_text):
                analysis_text = html_to_text(analysis_text)
            _sprompt = PROMPT_LIBRARY["executive_summary"]["template"] + analysis_text
            with st.spinner("Summarizing..."):
                _sres, _smodel = ask_gemini(_sprompt)
            if _sres:
                _sfile = store_write_text("analysis", selected.replace("_analysis.txt", "_topline.txt"), _sres)
                st.success(f"Done — model: {_smodel} — Saved: {_sfile.name}")
                st.download_button(
                    "Download topline (.txt)",
                    data=_sfile.read_bytes(),
                    file_name=_sfile.name,
                    mime="text/plain",
                )
            else:
                st.error(f"Failed: {_smodel}")

        st.divider()
        st.subheader("Saved reports")
        # v3.60 fix F8: the exports also write .xlsx (tabulation) and .zip (data only).
        reports = (sorted(REPORTS_DIR.glob("*.pptx")) + sorted(REPORTS_DIR.glob("*.docx"))
                   + sorted(REPORTS_DIR.glob("*.xlsx")) + sorted(REPORTS_DIR.glob("*.zip")))
        if reports:
            report_names = [f.name for f in reports]
            report_selected = st.selectbox(T("Pick a saved report", "သိမ်းထားတဲ့ report ရွေးပါ"), report_names)
            if report_selected.endswith(".pptx"):
                mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            elif report_selected.endswith(".xlsx"):
                mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            elif report_selected.endswith(".zip"):
                mime = "application/zip"
            else:
                mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            st.download_button(
                "Download saved report",
                data=(REPORTS_DIR / report_selected).read_bytes(),
                file_name=report_selected,
                mime=mime,
            )
        else:
            st.info(T("No saved report yet.", "သိမ်းထားတဲ့ report မရှိသေးပါ။"))

        st.divider()
        with st.expander(T(f"Report structure template ({'Quant' if _struct == 'quant' else 'Qual'})", f"Report ပုံစံ ({'Quant' if _struct == 'quant' else 'Qual'})")):
            if _struct == "quant":
                st.caption(T("Template order: Actionable Insights → Timeline → Overview → …", "ပုံစံ အစီအစဉ်: Actionable Insights → Timeline → Overview → …"))
                _rows = report_template_coverage_quant(_analysis_text, _pbrief, _pdesign, _insights, _stem)
            else:
                st.caption(T("Template order: Goal → Personas → Deep Dive per segment → Strategy → Action Plan.", "ပုံစံ အစီအစဉ်: Goal → Personas → Deep Dive → Strategy → Action Plan။"))
                _rows = report_template_coverage(_analysis_text, _pbrief, _pdesign, _insights)
            if not _rows:
                st.info(T("This report template does not apply to this project's method.", "ဒီ report ပုံစံက ဒီ project ရဲ့ method နဲ့ မကိုက်ဘူး။"))
            else:
                for _row in _rows:
                    st.write(("✓ " if _row["present"] else "○ ") + _row["label"]
                             + (f" — {_row['detail']}" if _row.get("detail") else ""))
            if _rep_missing:
                st.caption(T("Sections without data are skipped in export.", "Data မရှိတဲ့ အပိုင်း export မှာ မပါဘူး။"))
            st.caption(T("Template = structure only. Add strategy/images in Docs/PowerPoint.", "ပုံစံက structure ပဲ — strategy / ပုံ ကို Docs/PowerPoint မှာ ထည့်ပါ။"))


elif page == "Report Editor":
    st.title("Report Editor")
    st.caption(T("Edit in Google Docs — open the Doc, edit, then press Import back. The original file is untouched.", "Google Docs မှာ ပြင် — Doc ဖွင့်, ပြင်ပြီး, Import back နှိပ်. မူရင်း file ကို မထိဘူး."))
    _mobile_better_on_computer_note("report")

    saved = sorted(ANALYSIS_DIR.glob("*_analysis.txt"), key=lambda f: f.name)
    if not saved:
        st.info(T("No analysis yet — Analyze on the Market Analysis page first.", "Analysis မရှိသေးပါ — အရင် Market Analysis မှာ Analyze လုပ်ပါ။"))
    else:
        saved_names = [f.name for f in saved]
        # v3.2 fix: a widget's value may only be set BEFORE the widget is
        # created in the current run. Load buttons set a plain flag and rerun;
        # it is applied here, before the selectbox exists in this run.
        _load_target = st.session_state.pop("editor_load_target", None)
        if _load_target in saved_names:
            st.session_state["editor_select"] = _load_target
        selected = st.selectbox(T("Pick an analysis", "Analysis ရွေးပါ"), saved_names, key="editor_select")
        content = (ANALYSIS_DIR / selected).read_text(encoding="utf-8")
        if looks_like_html(content):
            content = html_to_text(content)
        edited = st.text_area("Report", value=content, height=400, key=f"ed_text_{selected}")
        stem = selected[:-len("_analysis.txt")]

        if docs_available():
            col_c, col_i = st.columns(2)
            if col_c.button("Create Google Doc"):
                title = stem.replace("_", " ")
                with st.spinner(T("Creating the Google Doc...", "Google Doc ဖန်တီးနေပါတယ်...")):
                    try:
                        doc_id, url = drive_create_doc(title, edited)
                        st.session_state[f"editor_doc_id_{selected}"] = doc_id
                        st.session_state[f"editor_doc_url_{selected}"] = url
                        # v3.2 fix: fill the link field too — the text input
                        # keeps its old value unless its own key is set here.
                        st.session_state["editor_doc_input"] = url
                        st.success(T("Google Doc ready — press the link below to edit.", "Google Doc ရပြီ — အောက်က link နှိပ်ပြီး ပြင်ပါ."))
                    except Exception as e:
                        st.error(T(f"Could not create the Doc: {e}", f"Doc ဖန်တီးမရဘူး: {e}"))
            # v3.2 fix: when the selected analysis changes, show that
            # analysis's stored Doc link (or empty) instead of a stale one.
            if st.session_state.get("_editor_last_selected") != selected:
                st.session_state["_editor_last_selected"] = selected
                st.session_state["editor_doc_input"] = st.session_state.get(f"editor_doc_url_{selected}", "")
            doc_url_default = st.session_state.get(f"editor_doc_url_{selected}", "")
            doc_input = st.text_input(T("Google Doc link (or ID)", "Google Doc link (သို့မဟုတ် ID)"), value=doc_url_default, key="editor_doc_input")
            if st.session_state.get(f"editor_doc_url_{selected}"):
                st.link_button("Open Google Doc", st.session_state[f"editor_doc_url_{selected}"])
            if col_i.button("Import back from Doc"):
                doc_id = _doc_id_from_input(doc_input)
                if not doc_id:
                    st.warning(T("Add the Doc link first.", "Doc link အရင် ထည့်ပါ."))
                else:
                    with st.spinner(T("Importing back from the Doc...", "Doc ကနေ ပြန်ယူနေပါတယ်...")):
                        try:
                            new_text = docs_read_text(doc_id)
                            out_name = f"{stem}_v{next_version_number(stem)}_analysis.txt"
                            store_write_text("analysis", out_name, new_text)
                            st.success(T(f"Saved: {out_name} — the original {selected} is unchanged.", f"Saved: {out_name} — မူရင်း {selected} က မပြောင်းဘူး."))
                            st.caption(T("Pick the new version on Reports to export.", "Reports မှာ version အသစ် ရွေးပြီး export လုပ်ပါ။"))
                        except Exception as e:
                            st.error(f"Import မရဘူး: {e}")
        else:
            st.info(T("Google is not connected yet — Docs cannot open. Edit here and save as a new version.", "Google နဲ့ မချိတ်ရသေးဘူး — Doc ဖွင့်လို့ မရသေးဘူး. ဒီမှာ ပြင်ပြီး version အသစ် အဖြစ် သိမ်းလို့ရတယ်."))
            if st.button("Save as new version"):
                out_name = f"{stem}_v{next_version_number(stem)}_analysis.txt"
                store_write_text("analysis", out_name, edited or "")
                st.success(T(f"Saved: {out_name} — the original {selected} is unchanged.", f"Saved: {out_name} — မူရင်း {selected} က မပြောင်းဘူး."))
                st.caption(T("Pick the new version on Reports to export.", "Reports မှာ version အသစ် ရွေးပြီး export လုပ်ပါ။"))

        st.divider()
        st.subheader("Versions")
        versions = sorted(ANALYSIS_DIR.glob(f"{stem}_v*_analysis.txt"), key=lambda f: f.name)
        if versions:
            for v in versions:
                col_v, col_l = st.columns([4, 1])
                with col_v:
                    st.write(f"- {v.name}")
                with col_l:
                    if st.button("Load", key=f"ed_load_{v.name}"):
                        # v3.2 fix: do NOT write the selectbox key here — the
                        # selectbox already exists in this run (crash). Set a
                        # flag; the top of this page applies it, then reruns.
                        st.session_state["editor_load_target"] = v.name
                        st.rerun()
        else:
            st.caption(T("No new version yet.", "Version အသစ် မရှိသေးဘူး။"))

elif page == "Profile":
    st.title(T("Profile", "Profile"))
    st.caption(T("Your account and app settings.", "အကောင့်နဲ့ app setting များ။"))
    # v3.77: Profile page (Ko Soe's mockup) — account card, Settings (moved
    # from the sidebar, same keys), Storage, About, Log out. Account details
    # are display only: sign-in is Google OAuth, so nothing is edited here.
    with st.container(key="rf_card_profile"):
        _av, _nm = st.columns([0.6, 5])
        with _av:
            st.markdown('<div class="rf-avatar">SM</div>', unsafe_allow_html=True)
        with _nm:
            st.markdown("**Soe Moe**")
            st.caption("Research Team")
        # v3.79: account details are secondary info — caption size, not body.
        st.caption(f"**{T('Email', 'Email')}** · {_MY_EMAIL}")
        st.caption(f"**{T('Account', 'အကောင့်')}** · {T('Owner', 'Owner') if current_user_is_owner() else T('Member', 'အဖွဲ့ဝင်')}")
        st.caption(f"**{T('Signed in with', 'ဝင်ထားတာ')}** · Google")
    st.markdown(f'<div class="rf-sec">{T("Settings", "Setting များ")}</div>', unsafe_allow_html=True)
    _pll, _plr = st.columns([3, 1])
    with _pll:
        st.markdown(f'<div class="rf-side-label">{T("Language", "ဘာသာစကား")}</div>', unsafe_allow_html=True)
    with _plr:
        st.segmented_control(T("Language", "ဘာသာစကား"), options=["EN", "MM"], selection_mode="single",
                             default=st.session_state.get("lang", "EN"),
                             key="lang_seg", on_change=_lang_seg_changed, label_visibility="collapsed")
    _ptl, _ptr = st.columns([3, 1])
    with _ptl:
        st.markdown(f'<div class="rf-side-label">{T("Theme", "အပြင်အဆင်")}</div>', unsafe_allow_html=True)
    with _ptr:
        st.segmented_control(T("Theme", "အပြင်အဆင်"), options=["light", "dark"],
                             format_func=lambda _v: T("Light", "အလင်း") if _v == "light" else T("Dark", "အမှောင်"),
                             selection_mode="single",
                             default=st.session_state.get("theme", "light"),
                             key="theme_seg", on_change=_theme_seg_changed, label_visibility="collapsed")
    _pfl, _pfr = st.columns([3, 1])
    with _pfl:
        st.markdown(f'<div class="rf-side-label">{T("Font size", "စာလုံးအရွယ်")}</div>', unsafe_allow_html=True)
    with _pfr:
        st.segmented_control(T("Font size", "စာလုံးအရွယ်"), options=("small", "normal", "large"),
                             format_func=lambda _v: T(*_FONT_SIZE_LABELS[_v]),
                             selection_mode="single",
                             default=st.session_state.get("font_size", "normal"),
                             key="font_seg", on_change=_font_seg_changed, label_visibility="collapsed")
    st.markdown(f'<div class="rf-sec">{T("Storage", "သိမ်းဆည်းမှု")}</div>', unsafe_allow_html=True)
    st.caption(_storage_label)
    st.markdown(f'<div class="rf-sec">{T("About", "About")}</div>', unsafe_allow_html=True)
    st.caption(f"ResearchFlow Master · v{APP_VERSION}")
    if _MY_EMAIL:
        if st.button(T("Log out", "Log out ထွက်မယ်"), icon=":material/logout:", key="logout_btn"):
            st.logout()

elif page == "Prompt Library":
    st.title("Prompt Library")
    st.caption("Every prompt Gemini is given, in one place. Prompts live in the code — to change one, ask SM.")
    for _key, _eng in PROMPT_LIBRARY.items():
        with st.expander(f"{_eng['name']}"):
            st.write(_eng["purpose"])
            st.caption(f"Used by: {_eng['used_by']}")
            st.code(_eng["template"], language="text")
            for _vname, _vtext in _eng.get("variants", {}).items():
                st.markdown(f"**Variant: {_vname}**")
                st.code(_vtext, language="text")

# v3.23: move on to the next stage from the bottom of any stage page.
# office5: close the canvas; the step buttons live in the summary pane (sample B)
if _rfo_frame is not None:
    # office11: the Summary pane (and the pill after the title) were drawn BEFORE the page body ran, so
    # something saved in this run (an analysis, a report, a codebook) showed only on the next click.
    # Ask the same state function again and redraw — only when something changed, and never let a
    # look refresh break the page.
    if PAGE_STAGE.get(page) == 3:
        try:
            _rfo_d2, _rfo_s2, _rfo_en2, _rfo_mm2 = _s3_substep_state()[_rfo_cur_i]
            _rfo_st2 = ((T("Done", "ပြီး"), "done") if _rfo_d2 else
                        ((T("In progress", "လုပ်နေဆဲ"), "now") if _rfo_s2 else (T("Not started", "မစရသေး"), "todo")))
            if (_rfo_st2, _rfo_en2) != (_rfo_st, _rfo_sum_en):
                _rfo_frame.refresh_summary(
                    [(_a, _rfo_st2[0] if _a == T("Status", "အခြေအနေ") else
                      (T(_rfo_en2, _rfo_mm2) if _a == T("Saved so far", "သိမ်းပြီးသား") else _b))
                     for _a, _b in _rfo_summary], status=_rfo_st2)
        except Exception:
            pass
    _rfo_frame.close()
_stage_no = PAGE_STAGE.get(page)  # office6: the hidden old Dashboard cards overwrite this name
_rfo_btn_box = (_rfo_frame.buttons if (_rfo_frame is not None and _rfo_frame.buttons is not None)
                else st.container(key="rfo_tail"))
with _rfo_btn_box:
    # v4.11 / v4.10: Stage 2 and Stage 3 save-and-next / save-only buttons (unchanged functions)
    if PAGE_STAGE.get(page) == 2:
        _render_s2_nav_buttons()
    if PAGE_STAGE.get(page) == 3:
        _render_s3_nav_buttons()
    if _stage_no == 1 and _rfo_next_sid:
        st.button(T("Next step →", "နောက်တစ်ဆင့် →"), key="rfo_next", type="primary", use_container_width=True,
                  on_click=_rfo_open_substep, args=(_rfo_next_sid,))
    if _stage_no and _stage_no < 3:
        _nx = _stage_no + 1
        _nx_nm = _STAGE_NAME_EN[_nx]
        if st.button(
            T(f"Next: Stage {_nx} · {_nx_nm} →", f"နောက်တစ်ဆင့်: အဆင့် {_nx} · {_STAGE_MM.get(_nx_nm, _nx_nm)} →"),
            key=f"next_stage_{_stage_no}", on_click=rfo.nav_flag_hard,
        ):
            st.session_state["page"] = st.session_state.get(f"stage_last_{_nx}", _STAGE_HOME[_nx])
            st.rerun()
    if _stage_no:
        _rfo_bk = _stage_nav_back(_stage_no, _rfo_cur_i)  # office-merge: main v4.15 Back rule
        if _rfo_bk[0] == "stage":
            st.button(T("← Back", "← အနောက်"), key="rfo_prev", use_container_width=True,
                      on_click=_rfo_open_substep, args=(f"{_rfo_bk[1]}.{_rfo_bk[2] + 1}",))
        st.button(T("← Back to Dashboard", "← Dashboard ကို ပြန်သွားရန်"), key="rfo_back",
                  on_click=_rfo_goto, args=("Dashboard",))

# office-ui start
rfo.act_end()  # office7: say so when a ribbon action could not run
if page != "Dashboard":
    rfo.status_bar(_rfo_status_left + " · " + _rfo_n_txt, f"{_storage_label} · v{APP_VERSION}")
rfo.nav_seen(set(_RF_ICONS), _rfo_cur_sid if _stage_no else None)  # office8-A2
# office-ui end
