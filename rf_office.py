"""rf_office.py — Office-style look and analysis helpers for ResearchFlow Master.

A NEW, self-contained module. It does not import app.py or rf_design.py and adds
no dependency: it needs only streamlit and pandas, which requirements.txt
already lists. Written 2026-12-09 from a plain-text read of app.py / rf_design.py
at v4.10 (commit 0eadfccb). See APPLY.md for where each call goes.

What it gives
  Look      apply_office_theme()  title_bar()  ribbon_tabs()  tool_group()
            formula_bar()  work_layout()  status_bar()
  Dashboard kpi_cards()  project_map()  code_summary()  files_table()
            continue_button()  render_dashboard()
  Analysis  transcript_to_rows()  findings_to_rows()  evidence_grid()
            (Excel)  ·  CLEAN_STEPS / apply_steps() / render_cleansing_steps()
            (Power Query)  ·  count_by() / render_explorer() (Power BI)  ·
            render_finding_slides() (PowerPoint)

Rules kept from the app
  * Every helper takes plain data as arguments. Nothing here reads or writes
    project files, Drive, or Gemini. Saving stays in app.py's own functions.
  * No sample data and no button without an effect.
  * Evidence rule: a finding is shown with its quote and its source; a
    finding without a quote is marked, never dressed up.
  * EN / MM follows st.session_state["lang"] ("EN" / "MM"), the same key the
    app's T() reads. Light / Dark follows st.session_state["theme"].
  * Page ids, session keys of the app, and saved file formats are untouched.
    All widget keys created here start with "rfo_".
  * Computer-first (about 1280px). On a phone it stays readable; the ribbon
    and grid are not forced into a phone layout.
"""
from __future__ import annotations

import hashlib
import html
import re
import sys
from contextlib import contextmanager

import pandas as pd
import streamlit as st

__version__ = "office-1"

GREEN = "#0f5132"
GREEN_DEEP = "#0b3d26"
GOLD = "#d4af37"

# The app's 10 sub-step ids, in the app's order (app.py _SUBSTEP_LABELS, v4.10).
SUBSTEP_IDS = ["1.1", "1.2", "2.1", "2.2", "2.3", "3.1", "3.2", "3.3", "3.4", "3.5"]
STAGE_OF = {sid: int(sid.split(".")[0]) for sid in SUBSTEP_IDS}
DEFAULT_STAGE_NAMES = {1: "Brief", 2: "Fieldwork", 3: "Analysis + Report"}


# --------------------------------------------------------------------------- #
# Language and mode (same session keys the app uses)
# --------------------------------------------------------------------------- #
def L(en, mm=None):
    """Same contract as the app's T(): Myanmar text when lang == "MM" and given."""
    if mm is not None and st.session_state.get("lang") == "MM":
        return mm
    return en


def current_mode() -> str:
    mode = st.session_state.get("theme") or st.session_state.get("_rf_mode") or "light"
    return "dark" if str(mode).lower() == "dark" else "light"


def _esc(value) -> str:
    return html.escape("" if value is None else str(value))


def _key(text) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", str(text)).strip("_") or "x"


# --------------------------------------------------------------------------- #
# Theme
# --------------------------------------------------------------------------- #
_PALETTES = {
    "light": {
        "green": GREEN, "green-deep": GREEN_DEEP, "gold": GOLD, "on-green": "#ffffff",
        "on-green-soft": "#dbeee4", "on-gold": "#3d2f00",
        "chrome": "#f3f2f1", "surface": "#ffffff", "band": "#f4faf6", "pane": "#faf9f8",
        "line": "#d2d0ce", "grid": "#e1dfdd", "text": "#201f1e", "muted": "#605e5c",
        "sel": "#eaf6ef", "ok": "#1f7a55", "blue": "#5b8def", "red": "#c0504d",
        "tag-a-bg": "#fff2cc", "tag-a-fg": "#7a5c00", "tag-b-bg": "#d9ead3", "tag-b-fg": "#274e13",
        "tag-c-bg": "#e7e6e6", "tag-c-fg": "#3b3a39", "tag-d-bg": "#f8d7da", "tag-d-fg": "#842029",
    },
    "dark": {
        "green": "#12392b", "green-deep": "#0c2a20", "gold": GOLD, "on-green": "#f5f7f6",
        "on-green-soft": "#b9d6c9", "on-gold": "#2a2000",
        "chrome": "#2c2e30", "surface": "#323537", "band": "#2b3a33", "pane": "#2c2e30",
        "line": "#4a4e51", "grid": "#4a4e51", "text": "#eceeef", "muted": "#aaafb2",
        "sel": "#24453a", "ok": "#3fb98a", "blue": "#7aa7ff", "red": "#e07b78",
        "tag-a-bg": "#5c4a12", "tag-a-fg": "#ffe9a6", "tag-b-bg": "#234a35", "tag-b-fg": "#c9efd9",
        "tag-c-bg": "#4a4e51", "tag-c-fg": "#eceeef", "tag-d-bg": "#5a2a2d", "tag-d-fg": "#ffd5d8",
    },
}

# Written as one block; no blank lines inside rules that Streamlit would wrap.
_CSS = """
.rfo-title{background:var(--rfo-green);color:var(--rfo-on-green);display:flex;align-items:center;gap:.75rem;padding:.5rem .9rem;border-radius:8px 8px 0 0;flex-wrap:wrap}
.rfo-title .rfo-app{font-weight:700;display:flex;align-items:center;gap:.5rem;white-space:nowrap}
.rfo-title .rfo-badge{width:1.5rem;height:1.5rem;background:var(--rfo-gold);color:var(--rfo-on-gold);border-radius:4px;font-weight:800;font-size:.72rem;display:flex;align-items:center;justify-content:center}
.rfo-title .rfo-file{flex:1;text-align:center;opacity:.92;min-width:8rem}
.rfo-title .rfo-user{width:1.7rem;height:1.7rem;border-radius:50%;background:var(--rfo-on-green);color:var(--rfo-green);font-weight:700;font-size:.7rem;display:flex;align-items:center;justify-content:center}
[class*="st-key-rfo_tabs"]{background:var(--rfo-green);padding:0 .5rem;margin-top:-1rem;border-bottom:3px solid var(--rfo-gold)}
[class*="st-key-rfo_tabs"] [data-testid="stHorizontalBlock"]{gap:.15rem}
[class*="st-key-rfo_tab_"] button{background:transparent!important;border:0!important;border-radius:6px 6px 0 0!important;color:var(--rfo-on-green-soft)!important;min-height:2.3rem;white-space:normal;box-shadow:none!important}
[class*="st-key-rfo_tab_"] button p{color:var(--rfo-on-green-soft)!important;font-weight:500}
[class*="st-key-rfo_tab_"] button:hover{background:rgba(255,255,255,.12)!important}
[class*="st-key-rfo_ribbon"]{background:var(--rfo-chrome);border:1px solid var(--rfo-line);border-top:0;padding:.45rem .5rem .2rem;margin-top:-1rem}
[class*="st-key-rfo_grp_"]{border-right:1px solid var(--rfo-line);padding:0 .45rem .1rem}
[class*="st-key-rfo_grp_"] button{background:transparent!important;border:1px solid transparent!important;border-radius:5px!important;color:var(--rfo-text)!important;min-height:2.6rem;white-space:normal;line-height:1.25;box-shadow:none!important}
[class*="st-key-rfo_grp_"] button p{color:var(--rfo-text)!important;font-size:var(--rf-small,.85rem)}
[class*="st-key-rfo_grp_"] button:hover{background:var(--rfo-sel)!important;border-color:var(--rfo-green)!important}
.rfo-grp-label{font-size:.72rem;color:var(--rfo-muted);text-align:center;margin:.1rem 0 .2rem}
.rfo-fx{background:var(--rfo-surface);border:1px solid var(--rfo-line);padding:.3rem .65rem;display:flex;gap:.55rem;align-items:center;margin:.2rem 0 .5rem}
.rfo-fx b{color:var(--rfo-green);border:1px solid var(--rfo-line);padding:.05rem .55rem;border-radius:3px;background:var(--rfo-chrome);white-space:nowrap}
.rfo-fx span{color:var(--rfo-muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
.rfo-kpis{display:flex;gap:.7rem;flex-wrap:wrap;margin:.6rem 0}
.rfo-kpi{flex:1 1 9rem;background:var(--rfo-surface);border:1px solid var(--rfo-grid);border-top:3px solid var(--rfo-green);border-radius:6px;padding:.6rem .8rem}
.rfo-kpi.gold{border-top-color:var(--rfo-gold)}.rfo-kpi.blue{border-top-color:var(--rfo-blue)}.rfo-kpi.red{border-top-color:var(--rfo-red)}
.rfo-kpi b{display:block;font-size:1.5rem;color:var(--rfo-text);line-height:1.2}
.rfo-kpi span{color:var(--rfo-muted);font-size:var(--rf-small,.85rem)}
.rfo-card-title{font-weight:700;color:var(--rfo-text);margin:.2rem 0 .5rem;border-left:4px solid var(--rfo-gold);padding-left:.5rem}
.rfo-node-head{background:var(--rfo-green);color:var(--rfo-on-green);padding:.4rem .6rem;border-radius:8px 8px 0 0;font-weight:700;display:flex;justify-content:space-between;gap:.4rem}
.rfo-node-head em{font-style:normal;color:var(--rfo-gold)}
.rfo-node-head.now{background:var(--rfo-gold);color:var(--rfo-on-gold)}
.rfo-node-head.now em{color:var(--rfo-on-gold)}
.rfo-node-prog{height:5px;background:var(--rfo-grid)}
.rfo-node-prog div{height:5px;background:var(--rfo-ok)}
.rfo-arrow{display:flex;align-items:center;justify-content:center;height:100%;min-height:5rem;color:var(--rfo-green);font-size:1.5rem;font-weight:700}
[class*="st-key-rfo_map_"] button{justify-content:flex-start!important;text-align:left;background:var(--rfo-surface)!important;border:1px solid var(--rfo-grid)!important;border-radius:0!important;color:var(--rfo-text)!important;min-height:2.1rem;white-space:normal;box-shadow:none!important}
[class*="st-key-rfo_map_"] button p{color:var(--rfo-text)!important}
[class*="st-key-rfo_map_"] button:hover{background:var(--rfo-sel)!important;border-color:var(--rfo-green)!important}
.rfo-bar{display:flex;align-items:center;gap:.5rem;margin-bottom:.35rem}
.rfo-bar span{flex:0 0 38%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--rfo-text)}
.rfo-bar i{display:block;height:.8rem;border-radius:2px;background:var(--rfo-green);min-width:2px}
.rfo-bar:nth-child(3n+2) i{background:var(--rfo-gold)}.rfo-bar:nth-child(3n) i{background:var(--rfo-blue)}
.rfo-bar b{color:var(--rfo-muted);font-weight:600}
.rfo-table-wrap{overflow-x:auto}
table.rfo-table{border-collapse:collapse;width:100%}
table.rfo-table th{background:var(--rfo-green);color:var(--rfo-on-green);text-align:left;padding:.4rem .55rem;font-weight:600;border:1px solid var(--rfo-green-deep);white-space:nowrap}
table.rfo-table td{padding:.4rem .55rem;border:1px solid var(--rfo-grid);vertical-align:top;color:var(--rfo-text);background:var(--rfo-surface)}
table.rfo-table tr:nth-child(even) td{background:var(--rfo-band)}
.rfo-tag{display:inline-block;padding:.05rem .55rem;border-radius:3px;font-size:.8rem;font-weight:600;white-space:nowrap}
.rfo-tag.done{background:var(--rfo-tag-b-bg);color:var(--rfo-tag-b-fg)}.rfo-tag.wip{background:var(--rfo-tag-a-bg);color:var(--rfo-tag-a-fg)}
.rfo-tag.todo{background:var(--rfo-tag-c-bg);color:var(--rfo-tag-c-fg)}.rfo-tag.warn{background:var(--rfo-tag-d-bg);color:var(--rfo-tag-d-fg)}
[class*="st-key-rfo_pane"]{background:var(--rfo-pane);border:1px solid var(--rfo-line);border-radius:6px;padding:.7rem}
[class*="st-key-rfo_continue"] button,[class*="st-key-rfo_next"] button{background:var(--rfo-green)!important;border:0!important;border-bottom:3px solid var(--rfo-gold)!important;color:var(--rfo-on-green)!important;font-weight:700!important;min-height:2.8rem}
[class*="st-key-rfo_continue"] button p,[class*="st-key-rfo_next"] button p{color:var(--rfo-on-green)!important;font-weight:700!important}
[class*="st-key-rfo_continue"] button:hover,[class*="st-key-rfo_next"] button:hover{background:var(--rfo-green-deep)!important}
.rfo-status{background:var(--rfo-green);color:var(--rfo-on-green-soft);display:flex;justify-content:space-between;gap:.7rem;padding:.3rem .8rem;font-size:.8rem;flex-wrap:wrap;border-radius:0 0 8px 8px;margin-top:.8rem}
.rfo-step{display:flex;gap:.5rem;align-items:center;padding:.3rem .5rem;border:1px solid var(--rfo-grid);border-left:4px solid var(--rfo-green);background:var(--rfo-surface);margin-bottom:.25rem;color:var(--rfo-text)}
.rfo-step b{color:var(--rfo-green);min-width:1.4rem}
.rfo-step small{color:var(--rfo-muted);margin-left:auto;white-space:nowrap}
.rfo-slide{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-top:6px solid var(--rfo-green);border-radius:4px;padding:1.1rem 1.3rem;aspect-ratio:16/9;max-height:30rem;overflow:auto;box-shadow:0 2px 8px rgba(0,0,0,.08)}
.rfo-slide .rfo-kicker{color:var(--rfo-muted);font-size:.8rem;letter-spacing:.04em;text-transform:uppercase}
.rfo-slide h4{margin:.2rem 0 .8rem;color:var(--rfo-text);font-size:1.15rem;line-height:1.4;border-bottom:2px solid var(--rfo-gold);padding-bottom:.4rem}
.rfo-quote{border-left:3px solid var(--rfo-gold);background:var(--rfo-band);padding:.5rem .7rem;margin-bottom:.45rem;color:var(--rfo-text)}
.rfo-quote small{display:block;color:var(--rfo-muted);margin-top:.25rem}
.rfo-slide-foot{display:flex;justify-content:space-between;color:var(--rfo-muted);font-size:.78rem;margin-top:.6rem}
@media (max-width:768px){
 .rfo-title .rfo-file{display:none}
 .rfo-arrow{min-height:1.5rem;transform:rotate(90deg)}
 .rfo-slide{aspect-ratio:auto;max-height:none}
 [class*="st-key-rfo_grp_"]{border-right:0}
}
"""


def _vars_css(mode: str) -> str:
    pal = _PALETTES[mode]
    return ":root{" + "".join(f"--rfo-{k}:{v};" for k, v in pal.items()) + "}"


# Optional: lean the app's own palette (rf_design --rfd-*) toward the Office
# greens so existing pages match the new chrome. Only variables that exist in
# rf_design._PALETTES at v4.10 are named here.
_APP_OVERRIDES = {
    "light": {"ink2": GREEN, "banner-bg": f"linear-gradient(90deg,{GREEN} 0%,#14694a 100%)",
              "banner-line": GREEN, "link": GREEN, "btn2-text": GREEN, "btn2-line": GREEN,
              "badge-bg": GREEN},
    "dark": {},
}


def theme_css(mode: str | None = None, override_app_palette: bool = True) -> str:
    """The CSS text (no <style> tag). Split out so it can be checked without Streamlit."""
    mode = "dark" if str(mode or "").lower() == "dark" else "light"
    out = _vars_css(mode) + _CSS
    if override_app_palette and _APP_OVERRIDES[mode]:
        out += ":root{" + "".join(f"--rfd-{k}:{v};" for k, v in _APP_OVERRIDES[mode].items()) + "}"
    return out


def apply_office_theme(mode: str | None = None, override_app_palette: bool = True) -> None:
    """Inject the Office look. Call once per run, AFTER rf.apply_theme(...)
    (later CSS wins, so the order matters)."""
    st.markdown("<style>" + theme_css(mode or current_mode(), override_app_palette) + "</style>",
                unsafe_allow_html=True)


# --- office14: title-bar logo ----------------------------------------------------------------
# The gold brain on dark green — the same picture as the browser-tab icon and the sign-in page.
# Read once per process from rf_icon_b64.txt (beside app.py, already in the repo), made small with
# Pillow when it is there (it comes with Streamlit). If the file is missing or unreadable the picture
# of rf_design (when the app has already loaded it) is used; if that fails too, the letters "RF" stay.
_LOGO14 = {}


def _logo_uri() -> str:
    if "uri" in _LOGO14:
        return _LOGO14["uri"]
    uri = ""
    try:
        import base64
        import os
        p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rf_icon_b64.txt")
        with open(p, "r", encoding="ascii") as fh:
            b64 = "".join(fh.read().split())
        b64 = b64.split(",", 1)[1] if b64.startswith("data:") else b64
        raw = base64.b64decode(b64, validate=True)
        if raw[:8] == b"\x89PNG\r\n\x1a\n":
            try:                      # 256px -> 72px: a few KB in the page instead of 60
                import io
                from PIL import Image
                im = Image.open(io.BytesIO(raw)).convert("RGBA")
                if max(im.size) > 72:
                    im = im.resize((72, 72), Image.LANCZOS)
                buf = io.BytesIO()
                im.save(buf, format="PNG", optimize=True)
                raw = buf.getvalue()
            except Exception:         # noqa: BLE001 — no Pillow: the picture is used as it is
                pass
            uri = "data:image/png;base64," + base64.b64encode(raw).decode("ascii")
    except Exception:                 # noqa: BLE001 — a logo is never a reason to fail
        uri = ""
    if not uri:
        try:
            import sys
            alt = getattr(sys.modules.get("rf_design"), "_LOGO_ICON", "")
            if isinstance(alt, str) and alt.startswith("data:image/"):
                uri = alt
        except Exception:             # noqa: BLE001
            uri = ""
    _LOGO14["uri"] = uri
    return uri


def _badge_html() -> str:
    uri = _logo_uri()
    if not uri:
        return '<span class="rfo-badge">RF</span>'
    return '<span class="rfo-badge rfo-logo"><img src="' + uri + '" alt="RF" width="28" height="28"/></span>'


# --------------------------------------------------------------------------- #
# Chrome: title bar, ribbon tabs, tool groups, formula bar, status bar
# --------------------------------------------------------------------------- #
def title_bar(project: str, note: str = "", app_name: str = "ResearchFlow Master",
              initials: str = "SM") -> None:
    """Coloured title bar: app badge + name, the open project (and a short note,
    e.g. the storage line), user initials."""
    mid = _esc(project) + ((" · " + _esc(note)) if note else "")
    st.markdown(
        '<div class="rfo-title"><div class="rfo-app">' + _badge_html() + ''
        + _esc(app_name) + '</div><div class="rfo-file">' + mid + '</div>'
        '<div class="rfo-user">' + _esc(initials) + "</div></div>", unsafe_allow_html=True)


def ribbon_tabs(tabs, current=None, on_select=None, key: str = "rfo_tabs"):
    """Ribbon tab row. tabs: [(tab_id, label)] or [(tab_id, label, done_bool)].
    on_select(tab_id) is called as a button callback (it runs before the rerun,
    the same pattern as rf_design._goto), so the caller only sets its page.
    Returns the clicked tab id on that run, else None."""
    tabs = [tuple(t) + (False,) * (3 - len(t)) for t in tabs]
    if not tabs:
        return None
    cur = None if current is None else str(current)
    css = ""
    if cur is not None:
        k = f".st-key-rfo_tab_{_key(key)}_{_key(cur)}"   # exact class: "1" must not also match "10"
        css = ('<style>' + k + ' button{background:var(--rfo-chrome)!important}'
               + k + ' button p{color:var(--rfo-green)!important;font-weight:700!important}</style>')
        if current_mode() == "dark":
            css = css.replace("var(--rfo-green)!important;font-weight", "var(--rfo-gold)!important;font-weight")
    clicked = None
    with st.container(key=key):
        if css:
            st.markdown(css, unsafe_allow_html=True)
        cols = st.columns(len(tabs))
        for col, (tid, label, done) in zip(cols, tabs):
            with col:
                text = ("✓ " if done else "") + str(label)
                if st.button(text, key=f"rfo_tab_{_key(key)}_{_key(tid)}", use_container_width=True,
                             on_click=on_select, args=(tid,) if on_select else None):
                    clicked = tid
    return clicked


@contextmanager
def ribbon(key: str = "rfo_ribbon"):
    """The ribbon band under the tabs. Use: with rfo.ribbon(): cols = st.columns(n) ..."""
    with st.container(key=key):
        yield


def tool_group(label: str, tools, key: str, on_click=None):
    """One ribbon group: a row of tool buttons with the group name under it.
    tools: [(tool_id, label)] or [(tool_id, label, disabled_bool)].
    Every tool must do something: pass on_click(tool_id) or use the return
    value (the clicked tool id on that run, else None)."""
    tools = [tuple(t) + (False,) * (3 - len(t)) for t in tools]
    clicked = None
    with st.container(key=f"rfo_grp_{_key(key)}"):
        if tools:
            cols = st.columns(len(tools))
            for col, (tid, tlabel, disabled) in zip(cols, tools):
                with col:
                    if st.button(str(tlabel), key=f"rfo_tool_{_key(key)}_{_key(tid)}",
                                 use_container_width=True, disabled=bool(disabled),
                                 on_click=on_click, args=(tid,) if on_click else None):
                        clicked = tid
        st.markdown('<div class="rfo-grp-label">' + _esc(label) + "</div>", unsafe_allow_html=True)
    return clicked


def formula_bar(ref: str, text: str) -> None:
    """The line under the ribbon: a small reference box + what is selected."""
    st.markdown('<div class="rfo-fx"><b>' + _esc(ref) + "</b><span>" + _esc(text) + "</span></div>",
                unsafe_allow_html=True)


def work_layout(pane_ratio=(3, 1), key: str = "rfo_pane"):
    """(main, pane): the work area and the side summary pane. Use:
        main, pane = rfo.work_layout()
        with main: ...grid...
        with pane: ...summary + rfo.continue_button(...)..."""
    main_col, pane_col = st.columns(list(pane_ratio))
    return main_col, pane_col.container(key=key)


def status_bar(left: str, right: str = "") -> None:
    """Bottom status line (plain, not sticky: Stage 3 already has the app's
    own sticky button row at the bottom of the screen)."""
    st.markdown('<div class="rfo-status"><span>' + _esc(left) + "</span><span>" + _esc(right)
                + "</span></div>", unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Dashboard
# --------------------------------------------------------------------------- #
def kpi_cards(items) -> None:
    """items: [(value, label)] or [(value, label, tone)], tone in
    "green" (default) / "gold" / "blue" / "red". Values are shown as given —
    compute them in the app from real project data."""
    cards = []
    for it in items:
        value, label = it[0], it[1]
        tone = it[2] if len(it) > 2 and it[2] in ("gold", "blue", "red") else ""
        cards.append('<div class="rfo-kpi ' + tone + '"><b>' + _esc(value) + "</b><span>"
                     + _esc(label) + "</span></div>")
    st.markdown('<div class="rfo-kpis">' + "".join(cards) + "</div>", unsafe_allow_html=True)


def progress_summary(substeps) -> dict:
    """Pure. substeps: the app's substep_status() list [(sid, en, mm, done)].
    Returns done / total / pct (done ÷ total, the app's only % rule), the
    first sub-step not done (current), and per-stage counts."""
    subs = [(str(s[0]), s[1], s[2], bool(s[3])) for s in substeps]
    done = sum(1 for s in subs if s[3])
    total = len(subs)
    current = next((s[0] for s in subs if not s[3]), None)
    stages = {}
    for sid, _en, _mm, d in subs:
        n = int(sid.split(".")[0])
        st_ = stages.setdefault(n, {"done": 0, "total": 0})
        st_["total"] += 1
        st_["done"] += 1 if d else 0
    return {"done": done, "total": total, "pct": round(done / total * 100) if total else 0,
            "current": current, "current_stage": int(current.split(".")[0]) if current else None,
            "stages": stages}


def project_map(substeps, stage_names=None, on_open=None, current=None, key: str = "rfo_map"):
    """The 3 stages as boxes joined by arrows; each lists its sub-steps with a
    done / current mark. Every row is a button — no locks.

    substeps:    the app's substep_status() list [(sid, en, mm, done)].
    stage_names: {1: "...", 2: "...", 3: "..."} already in the display language.
    on_open:     callback on_open(sid), run before the rerun (set the page there).
    current:     the sub-step to mark as current; default = first not done.
    Returns the clicked sub-step id on that run, else None."""
    names = dict(DEFAULT_STAGE_NAMES)
    names.update(stage_names or {})
    summ = progress_summary(substeps)
    cur = current if current is not None else summ["current"]
    cur_stage = int(str(cur).split(".")[0]) if cur else None
    stage_nos = sorted(summ["stages"])
    if not stage_nos:
        return None
    widths = []
    for i, _n in enumerate(stage_nos):
        widths.append(10)
        if i < len(stage_nos) - 1:
            widths.append(1)
    cols = st.columns(widths)
    clicked = None
    for i, n in enumerate(stage_nos):
        info = summ["stages"][n]
        all_done = info["done"] == info["total"]
        pct = round(info["done"] / info["total"] * 100) if info["total"] else 0
        head_cls = "rfo-node-head" + (" now" if n == cur_stage and not all_done else "")
        mark = "✓" if all_done else (L("now", "အခု") if n == cur_stage else f'{info["done"]}/{info["total"]}')
        with cols[i * 2]:
            st.markdown(
                '<div class="' + head_cls + '"><span>' + _esc(f"{n} · {names.get(n, n)}") + "</span><em>"
                + _esc(mark) + '</em></div><div class="rfo-node-prog"><div style="width:' + str(pct)
                + '%"></div></div>', unsafe_allow_html=True)
            with st.container(key=f"{key}_{n}"):
                for sid, en, mm, done in substeps:
                    sid = str(sid)
                    if int(sid.split(".")[0]) != n:
                        continue
                    sym = "✓" if done else ("▶" if sid == cur else "○")
                    if st.button(f"{sym}  {sid} {L(en, mm)}", key=f"{key}_btn_{_key(sid)}",
                                 use_container_width=True, on_click=on_open,
                                 args=(sid,) if on_open else None):
                        clicked = sid
        if i < len(stage_nos) - 1:
            with cols[i * 2 + 1]:
                st.markdown('<div class="rfo-arrow">→</div>', unsafe_allow_html=True)
    return clicked


def code_summary(rows, title: str | None = None, limit: int = 12) -> None:
    """Horizontal bars. rows: [(label, count)] — real counts only; an empty
    list shows one plain line instead of an empty chart."""
    if title:
        st.markdown('<div class="rfo-card-title">' + _esc(title) + "</div>", unsafe_allow_html=True)
    rows = [(str(a), int(b)) for a, b in rows if b is not None]
    if not rows:
        st.caption(L("Nothing to count yet.", "ရေတွက်စရာ မရှိသေးဘူး။"))
        return
    rows = sorted(rows, key=lambda r: -r[1])[:limit]
    top = max(r[1] for r in rows) or 1
    parts = []
    for label, n in rows:
        parts.append('<div class="rfo-bar"><span title="' + _esc(label) + '">' + _esc(label)
                     + '</span><i style="width:' + f"{n / top * 55:.1f}" + '%"></i><b>' + str(n) + "</b></div>")
    st.markdown("<div>" + "".join(parts) + "</div>", unsafe_allow_html=True)


_STATUS_CLASS = {"done": "done", "wip": "wip", "todo": "todo", "warn": "warn"}


def files_table(rows, columns, status_col: str | None = None, title: str | None = None) -> None:
    """Green-header table. rows: list of dicts; columns: [(dict key, header)].
    status_col: a key whose value is (text, kind) with kind in
    done / wip / todo / warn — drawn as a coloured tag."""
    if title:
        st.markdown('<div class="rfo-card-title">' + _esc(title) + "</div>", unsafe_allow_html=True)
    if not rows:
        st.caption(L("No files yet.", "ဖိုင် မရှိသေးဘူး။"))
        return
    head = "".join("<th>" + _esc(h) + "</th>" for _k, h in columns)
    body = []
    for r in rows:
        tds = []
        for k, _h in columns:
            v = r.get(k, "")
            if k == status_col and isinstance(v, (tuple, list)) and len(v) == 2:
                tds.append('<td><span class="rfo-tag ' + _STATUS_CLASS.get(str(v[1]), "todo") + '">'
                           + _esc(v[0]) + "</span></td>")
            else:
                tds.append("<td>" + _esc(v) + "</td>")
        body.append("<tr>" + "".join(tds) + "</tr>")
    st.markdown('<div class="rfo-table-wrap"><table class="rfo-table"><tr>' + head + "</tr>"
                + "".join(body) + "</table></div>", unsafe_allow_html=True)


def continue_button(label: str, on_click=None, args=(), key: str = "rfo_continue") -> bool:
    """The one big green button with the gold underline. Returns True on the
    run it was clicked; on_click (if given) runs before the rerun."""
    return bool(st.button(label, key=key, use_container_width=True, type="primary",
                          on_click=on_click, args=args if on_click else None))


def render_dashboard(project: str, substeps, kpis, code_rows=None, file_rows=None,
                     file_columns=None, file_status_col=None, stage_names=None,
                     on_open=None, on_continue=None, note: str = "", show_title: bool = True) -> None:
    """The whole Office dashboard in one call (title bar → KPI cards → project
    map → code summary + files table → continue button → status bar).
    All arguments are plain data computed by the app from saved files."""
    summ = progress_summary(substeps)
    if show_title:
        title_bar(project, note)
    kpi_cards(kpis)
    st.markdown('<div class="rfo-card-title">' + _esc(L("Project map — click a step to open it",
                                                         "Project မြေပုံ — နှိပ်ရင် အဲဒီအဆင့်ကို ရောက်မယ်"))
                + "</div>", unsafe_allow_html=True)
    project_map(substeps, stage_names, on_open=on_open)
    left, right = st.columns(2)
    with left:
        code_summary(code_rows or [], title=L("Summary", "အကျဉ်းချုပ်"))
    with right:
        files_table(file_rows or [], file_columns or [], status_col=file_status_col,
                    title=L("Files", "ဖိုင်များ"))
    cur = summ["current"]
    if cur:
        label_row = next((s for s in substeps if str(s[0]) == cur), None)
        nm = L(label_row[1], label_row[2]) if label_row else cur
        continue_button(L(f"Continue · {cur} {nm} →", f"ဆက်လုပ်ရန် · {cur} {nm} →"),
                        on_click=on_open, args=(cur,))
    else:
        st.success(L("All sub-steps are done.", "အဆင့်ငယ် အားလုံး ပြီးပြီ။"))
    status_bar(L(f"{summ['done']} of {summ['total']} sub-steps done · {summ['pct']}%",
                 f"အဆင့်ငယ် {summ['total']} ခုအနက် {summ['done']} ခု ပြီးပြီ · {summ['pct']}%"), note)


# --------------------------------------------------------------------------- #
# Analysis 1 — the grid (Excel): real transcript turns and real findings as rows
# --------------------------------------------------------------------------- #
# Same speaker labels the app's own checks accept (app.py _QC_SPEAKER_RE /
# _EV_TURN_RE at v4.10), with the FGD template's optional [MM:SS] stamp on
# either side of the label.
_TS = r"\[(\d{1,3}:\d{2}(?::\d{2})?)\]"
# office27: the transcription also writes the label as **Speaker 1:** , **Speaker 1**: or [Speaker 1]: —
# all three are read as the same label (before this, such a turn was glued onto the turn above).
# office39: also **[mm:ss] Speaker 1:** — the whole label in bold with the time inside (seen in real FGD pieces).
_TURN_RE = re.compile(
    r"^\s*\**\s*(?:" + _TS + r"\s*)?[\*\[]*\s*(Speaker\s*\d+|Moderator|Respondent|Interviewer)\s*[\]\*]*\s*:\s*\**\s*(?:" + _TS + r"\s*)?(.*)$",
    re.IGNORECASE)


def _speaker_name(label: str) -> str:
    """ "speaker2" / "SPEAKER  2" -> "Speaker 2"; "moderator" -> "Moderator". Display only."""
    m = re.match(r"(?i)\s*speaker\s*(\d+)\s*$", label or "")
    return f"Speaker {int(m.group(1))}" if m else str(label or "").strip().capitalize()


def transcript_to_rows(text: str, source: str = "") -> list[dict]:
    """Pure. One row per speaker turn: {source, turn, time, speaker, text}.
    Lines without a speaker label are joined to the turn above; text before
    the first label becomes a turn with speaker "Unlabelled". Separator
    lines (=== / ---) are skipped. The text itself is never changed."""
    rows: list[dict] = []
    cur = None
    for raw in str(text or "").splitlines():
        s = raw.strip()
        if not s or s.startswith("===") or s.startswith("---"):
            continue
        m = _TURN_RE.match(s)
        if m:
            cur = {"source": source, "turn": len(rows) + 1, "time": m.group(1) or m.group(3) or "",
                   "speaker": _speaker_name(m.group(2)), "text": m.group(4).strip()}
            rows.append(cur)
        elif cur is None:
            cur = {"source": source, "turn": 1, "time": "", "speaker": "Unlabelled", "text": s}
            rows.append(cur)
        else:
            cur["text"] = (cur["text"] + " " + s).strip()
    return rows


def row_id(*parts) -> str:
    """Stable short id for a row (source + speaker + quote), so a code picked
    in the grid can be kept by the app and matched again later."""
    joined = "\x1f".join(re.sub(r"\s+", " ", str(p or "")).strip().lower() for p in parts)
    return hashlib.md5(joined.encode("utf-8")).hexdigest()[:12]


TWIN_SEP = " · "      # office10: between the finding names of one quote that sits under several findings


def _merge_twin_rows(rows) -> list[dict]:
    """Pure (office10). The row id of a quote is source + speaker + quote, so
    the same quote under two findings is two rows with ONE id — the saved
    file (notes/coded_quotes.json) keeps one row per id. Here the twins
    become one row: it stays where the first one was (order never changes),
    keeps the first one's section / analysis_file, and its "finding" lists
    every distinct finding name, in order, joined by TWIN_SEP. Rows without
    a quote (evidence=False) are left exactly as they are."""
    out, at, names = [], {}, {}
    for r in rows:
        rid = r.get("id")
        if not r.get("evidence") or not rid:
            out.append(r)
            continue
        fnd = str(r.get("finding") or "").strip()
        if rid not in at:
            at[rid] = len(out)
            names[rid] = [fnd] if fnd else []
            out.append(dict(r))
        elif fnd and fnd not in names[rid]:
            names[rid].append(fnd)
            out[at[rid]]["finding"] = TWIN_SEP.join(names[rid])
    return out


def _twins_default() -> bool:
    """office10: merge twins on the page that holds the 3.3 Quotes sheet
    (one row = one saved id). The Insights views keep one row per finding
    and quote, as before."""
    try:
        return st.session_state.get("page") == "Data Cleansing"
    except Exception:
        return False


def findings_to_rows(findings, merge_twins=None) -> list[dict]:
    """Pure. findings: the app's _ins_qual_findings() list — each
    {statement, quotes: [{quote, speaker, source}], section, analysis_file}.
    One row per quote; a finding with no quote gives one row with an empty
    quote and evidence=False (the evidence rule: it is shown as missing).

    merge_twins (office10): True -> one row per row id (see _merge_twin_rows);
    False -> one row per finding and quote; None -> True only on the page of
    the 3.3 Quotes sheet (_twins_default)."""
    rows = []
    for f in findings or []:
        base = {"analysis_file": f.get("analysis_file", ""), "section": f.get("section", ""),
                "finding": f.get("statement", "")}
        quotes = [q for q in (f.get("quotes") or []) if isinstance(q, dict) and str(q.get("quote") or "").strip()]
        if not quotes:
            rows.append(dict(base, quote="", speaker="", source="", evidence=False,
                             id=row_id(base["analysis_file"], base["finding"], "")))
            continue
        for q in quotes:
            spk = str(q.get("speaker") or "").strip()
            rows.append(dict(base, quote=str(q.get("quote")).strip(),
                             speaker=("Speaker " + spk) if spk.isdigit() else spk,
                             source=str(q.get("source") or "").strip(), evidence=True,
                             id=row_id(q.get("source"), spk, q.get("quote"))))
    if _twins_default() if merge_twins is None else merge_twins:
        rows = _merge_twin_rows(rows)
    if merge_twins is True:  # office39: only the 3.3 Quotes sheet asks with merge_twins=True
        rows = rows + saved_only_rows(rows, _caller_saved_quotes(sys._getframe(1)))
    return rows


def saved_only_rows(rows, saved) -> list[dict]:
    """office39. Pure. Rows for coded quotes that are SAVED in notes/coded_quotes.json but are in no saved
    analysis file (coding done outside an AI analysis, or the analysis was re-run). Before this the Quotes
    sheet showed "0 quotes" for a project that had every quote coded. Each row keeps the saved id, quote,
    speaker, source, finding and section exactly, so "Save codes" writes the same row back."""
    have = {r.get("id") for r in rows or []}
    out = []
    for q in saved or []:
        if not isinstance(q, dict):
            continue
        qid, quote = str(q.get("id") or "").strip(), str(q.get("quote") or "").strip()
        if not qid or not quote or qid in have:
            continue
        have.add(qid)
        out.append({"analysis_file": str(q.get("analysis_file") or ""), "section": str(q.get("section") or ""),
                    "finding": str(q.get("finding") or ""), "quote": str(q.get("quote") or ""),
                    "speaker": str(q.get("speaker") or ""),
                    "source": str(q.get("source") or ""), "evidence": True, "id": qid, "saved_only": True})
    return out


def _caller_saved_quotes(frame) -> list:
    """office39. The saved coded quotes of the open project, read with the app's own loader
    (load_coded_quotes in the calling module). Read-only; any problem -> [] (the sheet then shows what it
    showed before). A damaged file is left to the app's own warning."""
    try:
        fn = (frame.f_globals or {}).get("load_coded_quotes")
        if not callable(fn):
            return []
        data, corrupt = fn()
        return [] if corrupt else list((data or {}).get("quotes") or [])
    except Exception:
        return []


def apply_saved_codes(rows, saved: dict | None, col: str = "code") -> list[dict]:
    """Pure. Put saved {row id: code id} back onto rows (new list, new dicts)."""
    saved = saved if isinstance(saved, dict) else {}
    return [dict(r, **{col: saved.get(r.get("id"), r.get(col, "") or "")}) for r in rows]


def collect_codes(df, col: str = "code") -> dict:
    """Pure. {row id: code id} for rows where a code is set — what the app saves."""
    out = {}
    if df is None or "id" not in getattr(df, "columns", []) or col not in df.columns:
        return out
    for rid, code in zip(df["id"], df[col]):
        if isinstance(code, str) and code.strip():
            out[str(rid)] = code.strip()
    return out


def evidence_grid(rows, columns, key: str, editable=None, code_options=None, code_col: str = "code",
                  height: int = 420):
    """Excel-style grid (st.data_editor). Returns the edited DataFrame.

    rows:         list of dicts (transcript_to_rows / findings_to_rows / your own).
    columns:      [(dict key, header)] — the columns shown, in order.
    editable:     keys the user may change; everything else is locked.
    code_options: list of code ids (from the saved codebook). When given, the
                  `code_col` column becomes a pick-list of exactly these.
    The grid edits only its own copy. Saving is the app's job (see APPLY.md)."""
    editable = set(editable or [])
    keys = [k for k, _h in columns]
    df = pd.DataFrame([{k: r.get(k, "") for k in keys + (["id"] if "id" in r and "id" not in keys else [])}
                       for r in rows])
    if df.empty:
        st.caption(L("No rows yet.", "စာကြောင်း မရှိသေးဘူး။"))
        return df
    for k in keys:
        if k not in df.columns:
            df[k] = ""
    config = {}
    for k, h in columns:
        if code_options is not None and k == code_col:
            config[k] = st.column_config.SelectboxColumn(h, options=[""] + list(code_options))
        elif k in ("quote", "text", "finding"):
            config[k] = st.column_config.TextColumn(h, width="large")
        else:
            config[k] = st.column_config.Column(h)
    order = keys
    return st.data_editor(df, key=key, column_order=order, column_config=config,
                          disabled=[c for c in df.columns if c not in editable],
                          hide_index=True, use_container_width=True, height=height, num_rows="fixed")


# --------------------------------------------------------------------------- #
# Analysis 2 — applied steps (Power Query): ordered, visible, undoable
# --------------------------------------------------------------------------- #
# Every step is deliberately narrow. None rewrites wording, drops a speaker
# call-out, or touches an [unclear] mark — the app's rule is that transcript
# text stays as spoken. The original file is never passed back changed: the
# caller gets the cleaned TEXT and saves it through the app's own
# qc_save_correction(), which writes a corrected copy and logs the audit trail.
def _s_trim(text, **_):
    return "\n".join(ln.rstrip() for ln in text.splitlines())


def _s_blank(text, **_):
    return re.sub(r"\n{3,}", "\n\n", text)


def _s_invisible(text, **_):
    return re.sub(r"[\u200b\u200c\u200d\u2060\ufeff]", "", text)


_LABEL_FIX_RE = re.compile(r"(?im)^(\s*(?:\[\d{1,3}:\d{2}(?::\d{2})?\]\s*)?)(speaker)\s*(\d+)\s*[:：]\s*")
_ROLE_FIX_RE = re.compile(r"(?im)^(\s*(?:\[\d{1,3}:\d{2}(?::\d{2})?\]\s*)?)(moderator|respondent|interviewer)\s*[:：]\s*")


def _s_labels(text, **_):
    text = _LABEL_FIX_RE.sub(lambda m: f"{m.group(1)}Speaker {int(m.group(3))}: ", text)
    return _ROLE_FIX_RE.sub(lambda m: f"{m.group(1)}{m.group(2).capitalize()}: ", text)


def _s_replace(text, find="", replace="", **_):
    return text.replace(find, replace) if find else text


CLEAN_STEPS = {
    "trim": ("Trim spaces at line ends", "စာကြောင်းအဆုံးက space ဖြတ်မယ်", _s_trim),
    "blank": ("Collapse 3+ blank lines to one", "ဆက်တိုက် စာကြောင်းလွတ်တွေကို တစ်ကြောင်းထား", _s_blank),
    "invisible": ("Remove invisible characters", "မမြင်ရတဲ့ စာလုံးတွေ ဖယ်မယ်", _s_invisible),
    "labels": ("Tidy speaker labels (Speaker 1:)", "Speaker label ပုံစံညှိမယ် (Speaker 1:)", _s_labels),
    "replace": ("Find and replace (exact text)", "ရှာပြီး အစားထိုးမယ် (စာသားအတိအကျ)", _s_replace),
}


def _changed_lines(before: str, after: str) -> int:
    b, a = before.splitlines(), after.splitlines()
    n = abs(len(b) - len(a))
    return n + sum(1 for x, y in zip(b, a) if x != y)


def apply_steps(text: str, steps) -> tuple[str, list[dict]]:
    """Pure. Run steps in order. steps: [{"id": ..., "find": ..., "replace": ...}].
    Returns (text, log) with one log entry per step: {id, label, changed_lines}.
    Unknown step ids are skipped and logged with changed_lines = 0."""
    out = str(text or "")
    log = []
    for s in steps or []:
        sid = s.get("id") if isinstance(s, dict) else None
        spec = CLEAN_STEPS.get(sid)
        if not spec:
            log.append({"id": sid, "label": str(sid), "changed_lines": 0})
            continue
        new = spec[2](out, **{k: v for k, v in s.items() if k != "id"})
        label = spec[0]
        if sid == "replace":
            label += f': "{s.get("find", "")}" → "{s.get("replace", "")}"'
        log.append({"id": sid, "label": label, "changed_lines": _changed_lines(out, new)})
        out = new
    return out, log


def steps_note(log) -> str:
    """Pure. One line for the audit-trail note: what was applied, in order."""
    return "; ".join(f'{i + 1}. {e["label"]} ({e["changed_lines"]})' for i, e in enumerate(log or []))


def _steps_state(key: str) -> list:
    return st.session_state.setdefault(f"rfo_steps_{key}", [])


def _step_add(key: str) -> None:
    sid = st.session_state.get(f"rfo_step_pick_{key}")
    if sid not in CLEAN_STEPS:
        return
    step = {"id": sid}
    if sid == "replace":
        find = st.session_state.get(f"rfo_step_find_{key}", "")
        if not find:
            return
        step.update(find=find, replace=st.session_state.get(f"rfo_step_repl_{key}", ""))
    _steps_state(key).append(step)


def _step_undo(key: str) -> None:
    steps = _steps_state(key)
    if steps:
        steps.pop()


def _step_remove(key: str, index: int) -> None:
    steps = _steps_state(key)
    if 0 <= index < len(steps):
        steps.pop(index)


def _step_clear(key: str) -> None:
    st.session_state[f"rfo_steps_{key}"] = []


def render_cleansing_steps(original_text: str, key: str):
    """Power Query-style "applied steps" for one transcript.

    Shows the ordered step list (each with how many lines it changed and a
    remove button), Undo last / Clear all, a step picker, and a before/after
    line count. Nothing is saved here. Returns (cleaned_text, log, note):
    hand cleaned_text and note to the app's qc_save_correction() when the
    user confirms — the original file stays untouched.
    `key` must be unique per transcript (e.g. the file name)."""
    key = _key(key)
    steps = _steps_state(key)
    cleaned, log = apply_steps(original_text, steps)
    st.markdown('<div class="rfo-card-title">' + _esc(L("Applied steps", "လုပ်ထားတဲ့ အဆင့်များ")) + "</div>",
                unsafe_allow_html=True)
    if not log:
        st.caption(L("No step yet — the text below is the original.",
                     "အဆင့် မထည့်ရသေးဘူး — အောက်က စာသားက မူရင်းပါ။"))
    for i, entry in enumerate(log):
        c1, c2 = st.columns([8, 1])
        spec = CLEAN_STEPS.get(entry["id"])
        label = entry["label"] if not spec else (L(spec[0], spec[1]) + entry["label"][len(spec[0]):])
        c1.markdown('<div class="rfo-step"><b>' + str(i + 1) + "</b><span>" + _esc(label) + "</span><small>"
                    + _esc(L(f'{entry["changed_lines"]} line(s) changed', f'{entry["changed_lines"]} ကြောင်း ပြောင်း'))
                    + "</small></div>", unsafe_allow_html=True)
        c2.button("✕", key=f"rfo_step_rm_{key}_{i}", on_click=_step_remove, args=(key, i),
                  help=L("Remove this step", "ဒီအဆင့်ကို ဖယ်မယ်"))
    pick_col, add_col, undo_col, clear_col = st.columns([4, 2, 2, 2])
    ids = list(CLEAN_STEPS)
    pick_col.selectbox(L("Add a step", "အဆင့် ထည့်မယ်"), ids, key=f"rfo_step_pick_{key}",
                       format_func=lambda s: L(CLEAN_STEPS[s][0], CLEAN_STEPS[s][1]))
    if st.session_state.get(f"rfo_step_pick_{key}") == "replace":
        f_col, r_col = st.columns(2)
        f_col.text_input(L("Find (exact)", "ရှာမယ့် စာသား (အတိအကျ)"), key=f"rfo_step_find_{key}")
        r_col.text_input(L("Replace with", "အစားထိုးမယ့် စာသား"), key=f"rfo_step_repl_{key}")
    add_col.button(L("Add step", "ထည့်မယ်"), key=f"rfo_step_add_{key}", on_click=_step_add, args=(key,),
                   use_container_width=True)
    undo_col.button(L("Undo last", "နောက်ဆုံးအဆင့် ပြန်ဖြုတ်"), key=f"rfo_step_undo_{key}", on_click=_step_undo,
                    args=(key,), use_container_width=True, disabled=not steps)
    clear_col.button(L("Clear all", "အားလုံး ဖြုတ်"), key=f"rfo_step_clear_{key}", on_click=_step_clear,
                     args=(key,), use_container_width=True, disabled=not steps)
    total_changed = _changed_lines(str(original_text or ""), cleaned)
    st.caption(L(f"Original {len(str(original_text or '').splitlines())} lines → now {len(cleaned.splitlines())} lines · "
                 f"{total_changed} line(s) differ from the original.",
                 f"မူရင်း {len(str(original_text or '').splitlines())} ကြောင်း → အခု {len(cleaned.splitlines())} ကြောင်း · "
                 f"မူရင်းနဲ့ {total_changed} ကြောင်း ကွာတယ်။"))
    return cleaned, log, steps_note(log)


# --------------------------------------------------------------------------- #
# Analysis 3 — the explorer (Power BI): filters on the left, chart + table
# --------------------------------------------------------------------------- #
def count_by(rows, by: str, filters: dict | None = None) -> pd.DataFrame:
    """Pure. Count rows per value of `by` after applying filters
    {column: [allowed values]} (an empty list = no filter on that column).
    Returns a DataFrame [by, "count"], largest first. Counting is plain
    Python/pandas — never AI."""
    df = rows if isinstance(rows, pd.DataFrame) else pd.DataFrame(list(rows or []))
    if df.empty or by not in df.columns:
        return pd.DataFrame({by: [], "count": []})
    for col, allowed in (filters or {}).items():
        if allowed and col in df.columns:
            df = df[df[col].isin(list(allowed))]
    if df.empty:
        return pd.DataFrame({by: [], "count": []})
    out = df.groupby(by, dropna=False).size().reset_index(name="count")
    out[by] = out[by].fillna("").astype(str).replace("", L("(blank)", "(အလွတ်)"))
    return out.sort_values(["count", by], ascending=[False, True]).reset_index(drop=True)


def filter_rows(rows, filters: dict | None = None) -> pd.DataFrame:
    """Pure. The rows left after the same filters count_by() uses."""
    df = rows if isinstance(rows, pd.DataFrame) else pd.DataFrame(list(rows or []))
    for col, allowed in (filters or {}).items():
        if allowed and not df.empty and col in df.columns:
            df = df[df[col].isin(list(allowed))]
    return df.reset_index(drop=True)


def render_explorer(rows, dims, key: str, table_columns=None, default_by: str | None = None):
    """Interactive view: pick filters, pick what to count by, see a bar chart
    and the matching rows. dims: [(column, label)] — offered both as filters
    and as "count by". Returns (filtered DataFrame, counts DataFrame)."""
    df = rows if isinstance(rows, pd.DataFrame) else pd.DataFrame(list(rows or []))
    dims = [(c, lab) for c, lab in dims if not df.empty and c in df.columns]
    if df.empty or not dims:
        st.caption(L("Nothing to explore yet.", "ကြည့်စရာ ဒေတာ မရှိသေးဘူး။"))
        return df, pd.DataFrame()
    key = _key(key)
    f_col, v_col = st.columns([1, 3])
    filters = {}
    with f_col:
        st.markdown('<div class="rfo-card-title">' + _esc(L("Filters", "စစ်ထုတ်ရန်")) + "</div>",
                    unsafe_allow_html=True)
        for col, lab in dims:
            options = sorted({str(v) for v in df[col].dropna().unique() if str(v) != ""})
            filters[col] = st.multiselect(lab, options, key=f"rfo_flt_{key}_{_key(col)}")
    labels = dict(dims)
    cols = [c for c, _l in dims]
    with v_col:
        by = st.radio(L("Count by", "ဘာအလိုက် ရေတွက်မလဲ"), cols,
                      index=cols.index(default_by) if default_by in cols else 0,
                      format_func=lambda c: labels[c], horizontal=True, key=f"rfo_by_{key}")
        df_str = df.copy()
        for c in cols:
            df_str[c] = df_str[c].fillna("").astype(str)
        counts = count_by(df_str, by, filters)
        shown = filter_rows(df_str, filters)
        st.caption(L(f"{len(shown)} of {len(df)} rows match.", f"စာကြောင်း {len(df)} ခုအနက် {len(shown)} ခု ကိုက်ညီတယ်။"))
        if not counts.empty:
            st.bar_chart(counts.set_index(by)["count"], color=GREEN, horizontal=True)
        tcols = [c for c, _h in (table_columns or []) if c in shown.columns] or list(shown.columns)
        st.dataframe(shown[tcols], use_container_width=True, hide_index=True,
                     column_config={c: h for c, h in (table_columns or []) if c in tcols} or None)
    return shown, counts


# --------------------------------------------------------------------------- #
# Analysis 4 — finding slides (PowerPoint): finding → quote → source
# --------------------------------------------------------------------------- #
def group_findings(findings) -> list[dict]:
    """Pure. Normalise the app's _ins_qual_findings() list into slide data:
    [{title, kicker, quotes: [{quote, by, source}], has_evidence, file}]."""
    slides = []
    for f in findings or []:
        quotes = []
        for q in f.get("quotes") or []:
            if not isinstance(q, dict) or not str(q.get("quote") or "").strip():
                continue
            spk = str(q.get("speaker") or "").strip()
            quotes.append({"quote": str(q["quote"]).strip(),
                           "by": ("Speaker " + spk) if spk.isdigit() else spk,
                           "source": str(q.get("source") or "").strip()})
        title = str(f.get("statement") or "").strip()
        if not title:
            continue
        slides.append({"title": title, "kicker": str(f.get("section") or "").strip(), "quotes": quotes,
                       "has_evidence": bool(quotes), "file": str(f.get("analysis_file") or "")})
    return slides


def slide_html(slide: dict, number: int, total: int, footer: str = "") -> str:
    """Pure. One slide as HTML (single line). A finding without a quote is
    marked in red — it is never shown as if it had evidence."""
    qs = []
    for q in slide.get("quotes") or []:
        meta = " · ".join(x for x in (q.get("by"), q.get("source")) if x)
        qs.append('<div class="rfo-quote">“' + _esc(q.get("quote")) + "”"
                  + ("<small>" + _esc(meta) + "</small>" if meta else "") + "</div>")
    if not qs:
        qs.append('<span class="rfo-tag warn">' + _esc(L("No quote attached — not evidence-backed",
                                                           "Quote မပါ — evidence မရှိသေးဘူး")) + "</span>")
    return ('<div class="rfo-slide"><div class="rfo-kicker">' + _esc(slide.get("kicker")) + "</div><h4>"
            + _esc(slide.get("title")) + "</h4>" + "".join(qs) + '<div class="rfo-slide-foot"><span>'
            + _esc(footer or slide.get("file")) + "</span><span>" + f"{number} / {total}" + "</span></div></div>")


def _slide_move(key: str, delta: int, total: int) -> None:
    cur = int(st.session_state.get(f"rfo_slide_{key}", 0) or 0)
    st.session_state[f"rfo_slide_{key}"] = max(0, min(total - 1, cur + delta))


def render_finding_slides(findings, key: str, footer: str = ""):
    """Slide view of saved findings: one 16:9 card at a time with Previous /
    Next, a count of findings without a quote, and an "evidence only"
    switch. Returns the list of slides shown. Export stays with the app's
    own report / PPTX page."""
    key = _key(key)
    slides = group_findings(findings)
    if not slides:
        st.caption(L("No saved finding yet.", "သိမ်းထားတဲ့ finding မရှိသေးဘူး။"))
        return []
    missing = sum(1 for s in slides if not s["has_evidence"])
    only = st.toggle(L("Show evidence-backed findings only", "Evidence ပါတဲ့ finding ပဲ ပြမယ်"),
                     key=f"rfo_slide_only_{key}")
    if missing:
        st.warning(L(f"{missing} of {len(slides)} finding(s) have no quote attached.",
                     f"Finding {len(slides)} ခုအနက် {missing} ခုမှာ quote မပါဘူး။"))
    shown = [s for s in slides if s["has_evidence"]] if only else slides
    if not shown:
        st.caption(L("No evidence-backed finding yet.", "Evidence ပါတဲ့ finding မရှိသေးဘူး။"))
        return []
    total = len(shown)
    idx = max(0, min(total - 1, int(st.session_state.get(f"rfo_slide_{key}", 0) or 0)))
    st.session_state[f"rfo_slide_{key}"] = idx
    st.markdown(slide_html(shown[idx], idx + 1, total, footer), unsafe_allow_html=True)
    p_col, _mid, n_col = st.columns([1, 3, 1])
    p_col.button(L("← Previous", "← ရှေ့"), key=f"rfo_slide_prev_{key}", on_click=_slide_move,
                 args=(key, -1, total), disabled=idx == 0, use_container_width=True)
    n_col.button(L("Next →", "နောက် →"), key=f"rfo_slide_next_{key}", on_click=_slide_move,
                 args=(key, 1, total), disabled=idx >= total - 1, use_container_width=True)
    return shown


# =========================================================================== #
# office-2 — FULL OFFICE SHELL (2026-12-09)
# The whole app in the Office look: no left sidebar, navigation on top
# (title bar -> ribbon tabs -> sub-step strip -> formula line), one global
# CSS layer that restyles every existing widget, and a status bar pinned to
# the bottom. Look only: nothing here reads or writes project data.
# =========================================================================== #
__version__ = "office-2"

# Extra palette entries for the shell (page background, active sheet tab line,
# heading colour). Added to the palettes above so _vars_css() emits them.
_PALETTES["light"].update({
    "bg": "#e9efec", "chrome": "#f4f7f5", "line": "#cfd8d2", "grid": "#e3eae6", "band": "#f6faf7",
    "pane": "#f7faf8", "sel": "#e6f2eb", "text": "#1f2a24", "muted": "#5c6b62",
    "head": "#123527", "tab-idle": "#dde7e0", "tab-text": "#33463b", "green2": "#146c43", "green3": "#198754",
    "title-bg": "linear-gradient(90deg,#0b3d26 0%,#0f5132 55%,#12603c 100%)",
    "gold-soft": "#fdf6dd", "gold-line": "#e8d488", "gold-ink": "#5c4705",
})
_PALETTES["dark"].update({
    "bg": "#202224", "head": "#eceeef", "tab-idle": "#3a3d40", "tab-text": "#d5d9db",
    "green2": "#1f7a55", "green3": "#3fb98a",
    "title-bg": "linear-gradient(90deg,#0c2a20 0%,#12392b 55%,#17493a 100%)",
    "gold-soft": "#3d3413", "gold-line": "#6b5a1c", "gold-ink": "#ffe9a6",
})

# The app's own palette variables (rf_design --rfd-*), pointed at the Office
# colours so every page that draws with them changes too.
_SHELL_APP_VARS = {
    "light": {
        "bg": "#e9efec", "card": "#ffffff", "side": "#f4f7f5", "soft": "#eef3f0", "soft2": "#f7faf8",
        "chip": "#dde7e0", "track": "#dde7e0", "ink": "#0f5132", "ink-hover": "#0b3d26", "ink2": "#0f5132",
        "on-ink": "#ffffff", "ink-chip": "#0f5132", "on-ink-chip": "#ffffff",
        "text": "#1f2a24", "text2": "#5c6b62", "muted": "#5c6b62", "line": "#cfd8d2", "line2": "#bcd8c8",
        "art1": "transparent", "art2": "transparent", "art3": "transparent",
        "banner-bg": "linear-gradient(180deg,#fcfefd 0%,#f4f9f6 100%)", "banner-text": "#123527",
        "banner-line": "#d4af37", "banner-art1": "transparent", "banner-art2": "transparent",
        "banner-art3": "transparent", "link": "#0f5132", "mark": "#198754",
        "btn2-bg": "#ffffff", "btn2-text": "#0f5132", "btn2-line": "#bcd8c8", "btn2-hover": "#e6f2eb",
        "nav-on-bg": "#ffffff", "nav-on-text": "#0f5132", "badge-bg": "#0f5132", "badge-fg": "#ffffff",
        "radius": "4px", "shadow": "0 1px 2px rgba(15,81,50,.06)",
    },
    "dark": {
        "bg": "#202224", "card": "#323537", "soft": "#2c2e30", "soft2": "#2c2e30",
        "ink": "#1f7a55", "ink-hover": "#196447", "ink2": "#1f7a55", "line": "#4a4e51",
        "art1": "transparent", "art2": "transparent", "art3": "transparent",
        "banner-bg": "linear-gradient(180deg,#323537 0%,#2c2e30 100%)", "banner-text": "#eceeef",
        "banner-line": "#d4af37", "banner-art1": "transparent", "banner-art2": "transparent",
        "banner-art3": "transparent", "radius": "4px", "shadow": "none",
    },
}

_M = '.stApp [data-testid="stMain"]'          # main-pane prefix (specific enough to win)
_SHELL_CSS = """
/* ---- frame: no sidebar, grey-green desk, 1280px sheet ---- */
[data-testid="stSidebar"],[data-testid="stSidebarCollapsedControl"],[data-testid="stSidebarCollapseButton"],[data-testid="collapsedControl"]{display:none!important}
.stApp,.stApp [data-testid="stAppViewContainer"],.stApp [data-testid="stMain"]{background:var(--rfo-bg)!important}
§ [data-testid="stMainBlockContainer"],§ .block-container{max-width:1280px!important;padding:.6rem 1rem 4.2rem!important}
/* ---- old shell pieces the new shell replaces ---- */
§ .rf-stage-line,§ .rf-mobile-stagebar,§ [class*="st-key-rf_mstage_"],§ .rf-stagebar-pct{display:none!important}
§ [data-testid="stHeading"] h1::before{content:none!important;display:none!important}
/* ---- headings ---- */
§ h1{font-size:1.45rem!important;color:var(--rfo-head)!important;border-bottom:3px solid var(--rfo-gold);padding:.1rem 0 .45rem!important;margin-bottom:.4rem!important;font-weight:700!important}
§ h2{font-size:1.15rem!important;color:var(--rfo-head)!important;border-left:4px solid var(--rfo-gold);padding:0 0 0 .55rem!important;font-weight:700!important}
§ h3{font-size:1.02rem!important;color:var(--rfo-head)!important;border-left:4px solid var(--rfo-green3);padding:0 0 0 .55rem!important;font-weight:700!important}
§ hr{border-color:var(--rfo-line)!important;margin:.6rem 0!important}
/* ---- buttons ---- */
§ button[kind="secondary"],§ button[data-testid="stBaseButton-secondary"],§ [data-testid="stDownloadButton"] button,§ [data-testid="stPopover"] button{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-radius:4px!important;color:var(--rfo-green);box-shadow:none}
§ button[kind="secondary"]:hover,§ button[data-testid="stBaseButton-secondary"]:hover{background:var(--rfo-sel);border-color:var(--rfo-green)}
§ button[kind="primary"],§ button[data-testid="stBaseButton-primary"],§ button[kind="primaryFormSubmit"],§ button[data-testid="stBaseButton-primaryFormSubmit"]{background:var(--rfo-green);border:0;border-bottom:3px solid var(--rfo-gold);border-radius:4px!important;color:var(--rfo-on-green);font-weight:700}
§ button[kind="primary"] p,§ button[data-testid="stBaseButton-primary"] p{color:var(--rfo-on-green)}
§ button[kind="primary"]:hover,§ button[data-testid="stBaseButton-primary"]:hover{background:var(--rfo-green-deep)}
/* ---- fields ---- */
§ [data-baseweb="input"],§ [data-baseweb="textarea"],§ [data-baseweb="base-input"],§ [data-baseweb="select"]>div,§ [data-testid="stNumberInputContainer"],§ [data-testid="stDateInput"]>div>div{border-radius:3px!important;border-color:var(--rfo-line)!important;background:var(--rfo-surface)!important}
§ [data-baseweb="input"]:focus-within,§ [data-baseweb="textarea"]:focus-within,§ [data-baseweb="select"]>div:focus-within{border-color:var(--rfo-green)!important;box-shadow:0 0 0 1px var(--rfo-green)!important}
§ [data-testid="stWidgetLabel"] p{font-weight:600;color:var(--rfo-text)}
§ [data-testid="stForm"]{border:1px solid var(--rfo-line)!important;border-radius:4px!important;background:var(--rfo-surface)!important}
§ [data-testid="stFileUploaderDropzone"]{border:1.5px dashed var(--rfo-green3)!important;border-radius:4px!important;background:var(--rfo-band)!important}
§ [data-testid="stSegmentedControl"] button,§ [data-testid="stRadio"] label{border-radius:3px!important}
§ [data-testid="stProgress"] [role="progressbar"]>div>div{background:var(--rfo-green3)!important}
/* ---- st.tabs as sheet tabs ---- */
§ [data-testid="stTabs"] [data-baseweb="tab-list"]{background:var(--rfo-chrome)!important;border:1px solid var(--rfo-line)!important;border-bottom:1px solid var(--rfo-line)!important;gap:3px!important;padding:.3rem .45rem 0!important}
§ [data-testid="stTabs"] [data-baseweb="tab"]{background:var(--rfo-tab-idle)!important;border-radius:8px 8px 0 0!important;padding:.3rem .95rem!important;height:auto!important;border-top:3px solid transparent!important;color:var(--rfo-tab-text)!important}
§ [data-testid="stTabs"] [data-baseweb="tab"] p{font-weight:600!important;color:inherit!important}
§ [data-testid="stTabs"] [data-baseweb="tab"][aria-selected="true"]{background:var(--rfo-surface)!important;border-top-color:var(--rfo-green3)!important;color:var(--rfo-green)!important}
§ [data-testid="stTabs"] [data-baseweb="tab-highlight"],§ [data-testid="stTabs"] [data-baseweb="tab-border"]{display:none!important}
§ [data-testid="stTabs"] [data-baseweb="tab-panel"]{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-top:0;padding:.8rem .8rem .6rem!important}
/* ---- expanders, cards, alerts, metrics ---- */
§ [data-testid="stExpander"] details{border:1px solid var(--rfo-line)!important;border-radius:4px!important;background:var(--rfo-surface)!important;overflow:hidden}
§ [data-testid="stExpander"] summary{background:var(--rfo-chrome)!important;border-left:4px solid var(--rfo-green)!important;font-weight:600!important;padding:.45rem .7rem!important;border-radius:0!important}
§ [data-testid="stExpander"] summary:hover{background:var(--rfo-sel)!important}
§ [data-testid="stAlert"],§ [data-testid="stAlertContainer"]{border-radius:4px!important}
§ [data-testid="stMetric"]{background:var(--rfo-surface);border:1px solid var(--rfo-grid);border-top:3px solid var(--rfo-green);border-radius:6px;padding:.55rem .8rem}
§ [data-testid="stMetricValue"]{color:var(--rfo-text)!important}
§ .rf-stat,§ [class*="st-key-rf_card"]{border-radius:6px!important;border:1px solid var(--rfo-grid)!important;border-top:3px solid var(--rfo-green)!important;box-shadow:none!important}
§ .rf-banner,§ .rf-page-header{border-radius:4px!important;border:1px solid var(--rfo-line)!important;border-bottom:3px solid var(--rfo-gold)!important;box-shadow:none!important}
§ .rf-banner-art,§ .rf-next-art{display:none!important}
§ .rf-sec{border-left:4px solid var(--rfo-gold);padding-left:.5rem;font-weight:700;color:var(--rfo-head)}
/* ---- tables and grids ---- */
§ [data-testid="stTable"] table,§ table.rf-table,§ [data-testid="stMarkdownContainer"] table{border-collapse:collapse!important;width:100%;border:1px solid var(--rfo-grid)!important}
§ [data-testid="stTable"] th,§ table.rf-table th,§ [data-testid="stMarkdownContainer"] table th{background:var(--rfo-green)!important;color:var(--rfo-on-green)!important;border:1px solid var(--rfo-green-deep)!important;font-weight:600!important;text-align:left!important}
§ [data-testid="stTable"] td,§ table.rf-table td,§ [data-testid="stMarkdownContainer"] table td{border:1px solid var(--rfo-grid)!important;background:var(--rfo-surface);color:var(--rfo-text)}
§ [data-testid="stTable"] tr:nth-child(even) td,§ table.rf-table tr:nth-child(even) td,§ [data-testid="stMarkdownContainer"] table tr:nth-child(even) td{background:var(--rfo-band)!important}
§ [data-testid="stDataFrame"],§ [data-testid="stDataEditor"]{border:1px solid var(--rfo-line)!important;border-top:3px solid var(--rfo-green)!important;border-radius:0!important;--gdg-bg-header:var(--rfo-sel);--gdg-bg-header-has-focus:var(--rfo-sel);--gdg-text-header:var(--rfo-green);--gdg-border-color:var(--rfo-grid);--gdg-accent-color:var(--rfo-green3)}
/* ---- Stage 2 / 3 accordions as grid rows ---- */
§ [class*="st-key-s2_row_"] button,§ [class*="st-key-s3_row_"] button,§ [class*="st-key-home_stage_"] button{justify-content:flex-start!important;text-align:left!important;background:var(--rfo-surface)!important;border:1px solid var(--rfo-grid)!important;border-left:4px solid var(--rfo-green)!important;border-radius:0!important;box-shadow:none!important}
§ [class*="st-key-s2_row_"] button:hover,§ [class*="st-key-s3_row_"] button:hover,§ [class*="st-key-home_stage_"] button:hover{background:var(--rfo-sel)!important}
§ [class*="st-key-s2_way_"] button,§ [class*="st-key-s3_way_"] button{border-radius:8px 8px 0 0!important;border-bottom:3px solid var(--rfo-line)!important}
§ [class*="st-key-s2_way_"] button[kind="primary"],§ [class*="st-key-s3_way_"] button[kind="primary"]{border-bottom:3px solid var(--rfo-gold)!important}
@media (max-width:768px){
 § [data-testid="stMainBlockContainer"],§ .block-container{padding:.4rem .5rem 4.6rem!important}
 .rfo-title .rfo-names small{display:none}
}
""".replace("§", _M)


def shell_css(mode: str | None = None) -> str:
    """CSS text of the full Office shell (no <style> tag): the palette, the
    component rules above, then the global widget layer. Pure."""
    mode = "dark" if str(mode or "").lower() == "dark" else "light"
    app_vars = ":root,.stApp{" + "".join(f"--rfd-{k}:{v};" for k, v in _SHELL_APP_VARS[mode].items()) + "}"
    dark = (_M + ' [class*="st-key-rfo_navon_"] button p{color:var(--rfo-gold)!important}') if mode == "dark" else ""
    return _vars_css(mode) + app_vars + _CSS + _SHELL_CSS + dark


def apply_office_shell(mode: str | None = None) -> None:
    """Inject the full Office shell. Call once per run AFTER rf.apply_theme(),
    the app's LEGACY_CSS and apply_office_theme() — later CSS wins."""
    st.markdown("<style>" + shell_css(mode or current_mode()) + "</style>", unsafe_allow_html=True)


def shell_title(project: str, user: str = "", version: str = "", app_name: str = "ResearchFlow Master",
                initials: str = "SM") -> None:
    """Title bar of the shell: gold RF badge, app name over the user line,
    the open project in the middle, the version as a gold pill, initials."""
    sub = _esc(user)
    st.markdown(
        '<div class="rfo-title"><div class="rfo-app">' + _badge_html() + ''
        '<span class="rfo-names">' + _esc(app_name) + (("<small>" + sub + "</small>") if sub else "")
        + '</span></div><div class="rfo-file">' + _esc(project) + '</div>'
        + (('<span class="rfo-pill">v' + _esc(version) + '</span>') if version else "")
        + '<div class="rfo-user">' + _esc(initials) + '</div></div>',
        unsafe_allow_html=True)


def _nav_goto(page) -> None:
    """Button callback. Uses the same two session keys as the old sidebar
    (rf_design._goto), so any other code that relies on them keeps working."""
    st.session_state["rf_page"] = page
    st.session_state["_rf_clicked"] = True
    st.session_state["_rfo_nav"] = True      # office6: next run starts with the veil


def render_top_nav(stages, current_page=None, top_items=None, bottom_items=None,
                   stage_targets=None, tools=None, key: str = "rfo_nav"):
    """Ribbon tab row that replaces the left sidebar. Returns the selected page
    with the same rule as the old sidebar: a click made on this run wins,
    otherwise the app's own page is followed.

    stages:       [{"label": str, "pages": [page ids]}] — one tab per stage.
    top_items / bottom_items: [(page, label)] tabs before / after the stages
                  (Dashboard · New project, Prompt Library, Profile).
    stage_targets: page each stage tab opens (default: its first page).
    tools:        [(label, callback)] small buttons at the right end
                  (language, theme). Each callback is the app's own.
    """
    top_items, bottom_items = list(top_items or []), list(bottom_items or [])
    items = [{"label": s["label"], "pages": list(s["pages"])} for s in stages]
    all_pages = [p for s in items for p in s["pages"]] + [t[0] for t in top_items + bottom_items]
    ss = st.session_state
    if ss.pop("_rf_clicked", False) and ss.get("rf_page") in all_pages:
        page = ss["rf_page"]
    elif current_page is not None:
        page = current_page
    else:
        page = ss.get("rf_page")
        if page not in all_pages:
            page = all_pages[0] if all_pages else None
    ss["rf_page"] = page

    entries = []                       # (key suffix, label, target, active)
    for i, t in enumerate(top_items):
        entries.append((f"t{i}", str(t[1]), t[0], t[0] == page))
    for i, s in enumerate(items):
        on = page in s["pages"]
        target = page if on else (stage_targets[i] if stage_targets and i < len(stage_targets)
                                  and stage_targets[i] in s["pages"] else s["pages"][0])
        entries.append((f"s{i}", f"{i + 1} · {s['label']}", target, on))
    for i, t in enumerate(bottom_items):
        entries.append((f"b{i}", str(t[1]), t[0], t[0] == page))
    tools = list(tools or [])
    weights = [3] * len(entries) + [2] * len(tools)
    with st.container(key=key):
        cols = st.columns(weights) if weights else []
        for col, (suffix, label, target, on) in zip(cols, entries):
            with col:
                st.button(label, key=("rfo_navon_" if on else "rfo_nav_") + suffix,
                          use_container_width=True, on_click=_nav_goto, args=(target,))
        for j, (col, tool) in enumerate(zip(cols[len(entries):], tools)):
            with col:
                st.button(str(tool[0]), key=f"rfo_navt_{j}", use_container_width=True, on_click=tool[1])
    return page


def substep_strip(substeps, current=None, on_open=None, group_label: str = "", key: str = "rfo_strip"):
    """Ribbon tool strip: the sub-steps of the open stage as tools, the open
    one filled green. substeps: [(sid, label)] or [(sid, label, done)].
    on_open(sid) runs as a button callback."""
    subs = [tuple(s) + (False,) * (3 - len(s)) for s in substeps]
    if not subs:
        return
    cur = None if current is None else str(current)
    with st.container(key=key):
        cols = st.columns(len(subs))
        for col, (sid, label, done) in zip(cols, subs):
            with col:
                on = str(sid) == cur
                st.button(("✓ " if done else "") + f"{sid}  {label}",
                          key=("rfo_subon_" if on else "rfo_sub_") + _key(sid),
                          use_container_width=True, on_click=on_open, args=(str(sid),) if on_open else None)
        if group_label:
            st.markdown('<div class="rfo-strip-label">' + _esc(group_label) + "</div>", unsafe_allow_html=True)


def shell_formula(ref: str, text: str, right: str = "") -> None:
    """Formula line of the shell: name box · fx · what is open · a short note."""
    st.markdown('<div class="rfo-fx"><b>' + _esc(ref) + "</b><i>fx</i><span>" + _esc(text) + "</span>"
                + (("<em>" + _esc(right) + "</em>") if right else "") + "</div>", unsafe_allow_html=True)


# =========================================================================== #
# office-5 — shell rebuilt from the two approved samples (2026-12-09)
#   A: the Office mock picture (title bar -> tabs ON the green band -> icon
#      ribbon in labelled groups -> formula line -> grid + summary pane ->
#      sheet tabs -> status bar).
#   B: the clickable clone (dashboard layout, canvas + summary pane, sheet
#      tabs fixed above the status bar).
# The functions below replace the office-2 ones of the same name. Look only:
# nothing here reads or writes project data. Every button either runs a
# callback given by the app or is not drawn.
# =========================================================================== #
__version__ = "office-5"

_PALETTES["light"].update({
    "chrome": "#f3f2f1", "line": "#d2d0ce", "tool-on": "#dff1e7", "tool-dn": "#5b6660",
    "tab-soft": "#dbeee4", "orange": "#d97706", "kpi-gold": "#9a7b14", "kpi-blue": "#2563a8",
    "green-line": "#bcd8c8", "green-soft": "#e6f2eb",
})
_PALETTES["dark"].update({
    "tool-on": "#24453a", "tool-dn": "#9aa3a0", "tab-soft": "#b9d6c9", "orange": "#e59a3c",
    "kpi-gold": "#9a7b14", "kpi-blue": "#3b74b8", "green-line": "#3c5a4c", "green-soft": "#24453a",
})

_SHELL5_CSS = """
/* ---- frame: one joined Office window, 1280px, centred ---- */
§ [data-testid="stMainBlockContainer"],§ .block-container{max-width:1280px!important;padding:0 0 5.4rem!important}
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>*:not(:has(>.st-key-rfo_chrome)){padding-left:1rem!important;padding-right:1rem!important}
[data-testid="stHeader"]{display:none!important}
§ [data-testid="stElementContainer"]:has([data-testid="stMarkdownContainer"]>style:only-child){display:none!important}
.st-key-rfo_chrome{gap:0!important;background:var(--rfo-chrome);border:1px solid var(--rfo-line);border-top:0}
.st-key-rfo_chrome [data-testid="stElementContainer"],.st-key-rfo_chrome [data-testid="stMarkdown"]{margin:0!important}
.st-key-rfo_ribslot{gap:0!important}
§ [data-testid="stMarkdownContainer"]:has(>[class^="rfo-"]){margin-bottom:0!important}
/* ---- title bar ---- */
.rfo-title{background:var(--rfo-green)!important;color:var(--rfo-on-green);display:flex;align-items:center;gap:.65rem;padding:.5rem .8rem .4rem!important;border-radius:0!important;min-height:0!important;flex-wrap:nowrap;font-size:.95rem;line-height:1.3}
.rfo-title .rfo-app{font-weight:700;display:flex;align-items:center;gap:.5rem;white-space:nowrap}
.rfo-title .rfo-badge{width:1.55rem!important;height:1.55rem!important;background:var(--rfo-gold);color:var(--rfo-green)!important;border-radius:4px!important;font-weight:800;font-size:.72rem!important;display:flex;align-items:center;justify-content:center}
.rfo-title .rfo-file{flex:1;text-align:center;opacity:.92;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.rfo-title .rfo-user{width:1.75rem;height:1.75rem;flex:none;border-radius:50%;background:#fff;color:var(--rfo-green);font-weight:700;font-size:.7rem;display:flex;align-items:center;justify-content:center}
/* ---- tab row, on the same green band ---- */
.st-key-rfo_ntabs{background:var(--rfo-green);padding:0 .55rem!important;gap:2px!important;align-items:flex-end!important;flex-wrap:wrap!important}
.st-key-rfo_ntabs [data-testid="stElementContainer"]{width:auto!important;flex:0 0 auto!important}
.st-key-rfo_ntabs button{background:transparent!important;border:0!important;border-radius:6px 6px 0 0!important;box-shadow:none!important;min-height:0!important;height:auto!important;padding:.42rem .9rem!important;white-space:nowrap!important;line-height:1.35!important}
.st-key-rfo_ntabs button p{font-family:"Segoe UI","Noto Sans Myanmar","Myanmar Text","Pyidaungsu",system-ui,sans-serif!important;overflow:visible!important;color:var(--rfo-tab-soft)!important;font-weight:500!important;font-size:.93rem!important;white-space:nowrap!important}
/* Myanmar labels are taller than Latin: the label box must not clip them (the cause of the mark over "မြန်မာ") */
.st-key-rfo_ntabs button [data-testid="stMarkdownContainer"],.st-key-rfo_rib button [data-testid="stMarkdownContainer"],.st-key-rfo_sheets button [data-testid="stMarkdownContainer"]{overflow:visible!important;height:auto!important;max-height:none!important}
.st-key-rfo_ntabs button p{line-height:1.75!important}
.st-key-rfo_ntabs button:hover{background:rgba(255,255,255,.13)!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabon_"] button,.st-key-rfo_ntabs [class*="st-key-rfo_ntabon_"] button:hover{background:var(--rfo-chrome)!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabon_"] button p{color:var(--rfo-tabon-ink,var(--rfo-green))!important;font-weight:700!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabdn_"] button p::before{content:"\\2713";color:var(--rfo-gold);font-weight:700;margin-right:.35rem}
.st-key-rfo_ntabs .st-key-rfo_ntabx_0{margin-left:auto!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabx_"] button{padding:.25rem .8rem!important;margin-bottom:.25rem;border:1px solid rgba(255,255,255,.35)!important;border-radius:5px!important;min-width:4.6rem;line-height:1.7!important;overflow:visible!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabx_"] button p{font-size:.82rem!important;color:#fff!important}
/* ---- ribbon: icon tools in labelled groups ---- */
.st-key-rfo_rib{background:var(--rfo-chrome);border-bottom:1px solid var(--rfo-line);padding:.4rem .25rem 0!important;gap:0!important;align-items:stretch!important;flex-wrap:wrap!important}
.st-key-rfo_rib>[data-testid="stLayoutWrapper"]{width:auto!important;flex:0 0 auto!important;display:flex}
.st-key-rfo_rib [class*="st-key-rfo_rg_"]{width:auto!important;gap:0!important;padding:0 .5rem .25rem!important;border-right:1px solid var(--rfo-line);align-items:center;justify-content:space-between!important;flex:1 1 auto}
.st-key-rfo_rib>[data-testid="stLayoutWrapper"]:last-child [class*="st-key-rfo_rg_"]{border-right:0}
.st-key-rfo_rib [class*="st-key-rfo_rgt_"]{gap:4px!important;flex-wrap:nowrap!important;width:auto!important;align-items:flex-start!important}
.st-key-rfo_rib [class*="st-key-rfo_rgt_"] [data-testid="stElementContainer"]{width:auto!important;flex:0 0 auto!important}
.st-key-rfo_rib button{width:4.6rem!important;min-height:0!important;height:auto!important;padding:.3rem .1rem!important;background:transparent!important;border:1px solid transparent!important;border-radius:5px!important;box-shadow:none!important}
.st-key-rfo_rib button>div{width:100%}
.st-key-rfo_rib button>div>span{display:flex!important;flex-direction:column!important;align-items:center!important;gap:.15rem!important;width:100%}
.st-key-rfo_rib button [data-testid="stIconMaterial"]{font-size:1.6rem!important;width:1.6rem!important;height:1.6rem!important;line-height:1!important;color:var(--rfo-ribicon,var(--rfo-green))!important;margin:0!important}
.st-key-rfo_rib button p{font-size:.76rem!important;line-height:1.25!important;color:var(--rfo-text)!important;font-weight:400!important;white-space:normal!important;text-align:center}
.st-key-rfo_rib button:hover{background:var(--rfo-sel)!important;border-color:var(--rfo-green-line)!important}
.st-key-rfo_rib [class*="st-key-rfo_rton_"] button{background:var(--rfo-tool-on)!important;border-color:var(--rfo-ribicon,var(--rfo-green))!important}
.st-key-rfo_rib [class*="st-key-rfo_rton_"] button p{font-weight:700!important}
.st-key-rfo_rib [class*="st-key-rfo_rtdn_"] button p{color:var(--rfo-tool-dn)!important}
.st-key-rfo_rib [class*="st-key-rfo_rtgo_"] button [data-testid="stIconMaterial"]{color:var(--rfo-kpi-gold)!important}
.rfo-gl{font-size:.7rem;color:var(--rfo-muted);text-align:center;margin-top:.2rem;line-height:1.3;white-space:nowrap}
/* ---- formula line ---- */
.rfo-fx{background:var(--rfo-surface)!important;border:0!important;border-bottom:1px solid var(--rfo-line)!important;padding:.34rem .7rem!important;margin:0!important;display:flex;gap:.55rem;align-items:center;font-size:.9rem}
.rfo-fx b{color:var(--rfo-fx-ink,var(--rfo-green));border:1px solid var(--rfo-line);padding:.02rem .6rem;border-radius:3px;background:var(--rfo-chrome);white-space:nowrap;font-weight:700}
.rfo-fx i{font-style:italic;font-weight:700;color:var(--rfo-muted)}
.rfo-fx span{flex:1;border:0!important;padding:0!important;background:transparent!important;color:var(--rfo-muted)!important;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
.rfo-fx em{font-style:normal;color:var(--rfo-muted);font-size:.8rem;white-space:nowrap}
/* ---- status bar + sheet tabs, fixed to the bottom ---- */
.rfo-status{position:fixed!important;left:0;right:0;bottom:0;z-index:1000;background:var(--rfo-green);color:var(--rfo-tab-soft);display:flex;justify-content:space-between;gap:.7rem;padding:.3rem 15rem .3rem .9rem!important;font-size:.8rem;border-radius:0!important;margin:0!important;min-height:2.1rem;align-items:center;flex-wrap:nowrap;white-space:nowrap;overflow:hidden}
.st-key-rfo_sheets{position:fixed!important;left:0;right:0;bottom:2.1rem;z-index:999;width:auto!important;background:var(--rfo-chrome);border-top:1px solid var(--rfo-line);padding:0 .6rem!important;gap:2px!important;align-items:flex-end!important;flex-wrap:nowrap!important;overflow-x:auto}
.st-key-rfo_sheets [data-testid="stElementContainer"]{width:auto!important;flex:0 0 auto!important}
.st-key-rfo_sheets button{background:transparent!important;border:0!important;border-bottom:3px solid transparent!important;border-radius:0!important;box-shadow:none!important;min-height:0!important;height:auto!important;padding:.32rem .85rem .2rem!important}
.st-key-rfo_sheets button p{color:var(--rfo-muted)!important;font-size:.86rem!important;font-weight:500!important;white-space:nowrap!important}
.st-key-rfo_sheets button:hover{background:var(--rfo-sel)!important}
.st-key-rfo_sheets [class*="st-key-rfo_sheeton_"] button{background:var(--rfo-surface)!important;border-bottom-color:var(--rfo-fx-ink,var(--rfo-green))!important}
.st-key-rfo_sheets [class*="st-key-rfo_sheeton_"] button p{color:var(--rfo-fx-ink,var(--rfo-green))!important;font-weight:700!important}
/* ---- work area: canvas + summary pane ---- */
.st-key-rfo_work{padding:0!important;gap:14px!important;align-items:flex-start!important;flex-wrap:nowrap!important}
.st-key-rfo_work>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_canvas){flex:1 1 0!important;min-width:0!important;width:auto!important}
.st-key-rfo_work>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_side){flex:0 0 264px!important;width:264px!important;min-width:0!important;position:sticky;top:.8rem}
.st-key-rfo_canvas{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-radius:8px;overflow:hidden;gap:0!important;box-shadow:0 2px 10px rgba(20,50,35,.07)}
.rfo-canvas-h{padding:.85rem 1.1rem .7rem;border-bottom:3px solid var(--rfo-gold);background:var(--rfo-canvas-h,linear-gradient(180deg,#fcfefd,#f4f9f6))}
.rfo-canvas-h .rfo-crumb{font-size:.78rem;font-weight:700;color:var(--rfo-green2);letter-spacing:.02em}
.rfo-canvas-h .rfo-h{margin:.15rem 0 .2rem;font-size:1.4rem;line-height:1.3;color:var(--rfo-head);font-weight:700;display:flex;gap:.6rem;align-items:center;flex-wrap:wrap}
.rfo-canvas-h .rfo-d{margin:0;color:var(--rfo-muted);font-size:.88rem}
.st-key-rfo_canvas_b{padding:1rem 1.1rem 1.1rem!important}
.st-key-rfo_canvas_b [data-testid="stHeading"]:has(h1){display:none!important}
.rfo-pill{display:inline-block;font-size:.75rem;font-weight:700;padding:.08rem .6rem;border-radius:99px;white-space:nowrap}
.rfo-pill.done{background:var(--rfo-green-soft);color:var(--rfo-fx-ink,var(--rfo-green))}
.rfo-pill.now{background:var(--rfo-gold-soft);color:var(--rfo-gold-ink);border:1px solid var(--rfo-gold-line)}
.rfo-pill.todo{background:var(--rfo-tab-idle);color:var(--rfo-muted)}
.st-key-rfo_side{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-radius:8px;overflow:hidden;gap:0!important;padding:0!important}
.rfo-side-h{background:var(--rfo-green);color:#fff;padding:.6rem .9rem;font-weight:700;font-size:.95rem}
.rfo-side-b{padding:.5rem .9rem .2rem}
.rfo-sum-row{display:flex;justify-content:space-between;gap:.6rem;padding:.42rem 0;border-bottom:1px dashed var(--rfo-grid);font-size:.88rem;color:var(--rfo-text)}
.rfo-sum-row:last-child{border-bottom:0}
.rfo-sum-row b{color:var(--rfo-head);text-align:right}
.st-key-rfo_side_btns{padding:.3rem .9rem .9rem!important;gap:.5rem!important}
§ .st-key-rfo_side_btns [class*="st-key-rf_s3_nav"],§ .st-key-rfo_side_btns [class*="st-key-rf_s2_nav"]{position:static!important;padding:0!important;border:0!important;background:transparent!important;gap:.5rem!important}
.st-key-rfo_side_btns [data-testid="stHorizontalBlock"]{flex-direction:column!important;gap:.5rem!important}
.st-key-rfo_side_btns [data-testid="stColumn"]{width:100%!important;flex:1 1 auto!important;min-width:0!important}
.st-key-rfo_side_btns button{width:100%!important;border-radius:6px!important;min-height:2.6rem!important;white-space:normal!important}
.st-key-rfo_side_btns button[kind="primary"],.st-key-rfo_side_btns [class*="st-key-rfo_next"] button{background:var(--rfo-green)!important;border:0!important;border-bottom:3px solid var(--rfo-gold)!important}
.st-key-rfo_side_btns button[kind="primary"] p,.st-key-rfo_side_btns [class*="st-key-rfo_next"] button p{color:#fff!important;font-weight:700!important}
.st-key-rfo_side_btns button[kind="secondary"]{background:var(--rfo-surface)!important;border:1.5px solid var(--rfo-green2)!important}
.st-key-rfo_side_btns button[kind="secondary"] p{color:var(--rfo-fx-ink,var(--rfo-green))!important;font-weight:700!important}
.st-key-rfo_side_btns .st-key-rfo_back button{border:0!important;background:transparent!important;min-height:0!important;padding:.1rem!important}
.st-key-rfo_side_btns .st-key-rfo_back button p{color:var(--rfo-muted)!important;font-weight:400!important;text-decoration:underline;font-size:.84rem}
/* ---- dashboard (sample B) ---- */
.st-key-rfo_dash{padding:.2rem 0 0!important;gap:14px!important}
.rfo-dash-head{display:flex;align-items:flex-end;gap:.9rem;flex-wrap:wrap}
.rfo-dash-head h1,§ .rfo-dash-head h1{margin:0!important;padding:0!important;border:0!important;font-size:1.5rem!important;line-height:1.3;color:var(--rfo-head)!important;font-weight:700!important}
.rfo-dash-head p{margin:.1rem 0 0;color:var(--rfo-muted);font-size:.88rem}
.rfo-dash-head .rfo-sp{flex:1}
.rfo-prog{background:var(--rfo-surface);border:1px solid var(--rfo-line);border-radius:10px;padding:.5rem .9rem;display:flex;align-items:center;gap:.75rem}
.rfo-prog b{font-size:1.25rem;color:var(--rfo-fx-ink,var(--rfo-green));display:block;line-height:1.2}
.rfo-prog small{font-size:.75rem;color:var(--rfo-muted)}
.rfo-pbar{width:150px;height:10px;background:var(--rfo-tab-idle);border-radius:99px;overflow:hidden}
.rfo-pbar i{display:block;height:100%;background:linear-gradient(90deg,var(--rfo-green2),var(--rfo-green3));border-radius:99px}
.rfo-kpis{display:grid!important;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px!important;margin:0!important}
.rfo-kpi{flex:none!important;background:var(--rfo-surface);border:1px solid var(--rfo-line)!important;border-radius:12px!important;padding:.85rem 1rem!important;display:flex;gap:.75rem;align-items:center;box-shadow:0 1px 3px rgba(20,50,35,.06)}
.rfo-kpi .rfo-ic{width:46px;height:46px;flex:0 0 46px;border-radius:10px;display:grid;place-items:center;background:var(--rfo-green2)}
.rfo-kpi.gold .rfo-ic{background:var(--rfo-kpi-gold)}.rfo-kpi.blue .rfo-ic{background:var(--rfo-kpi-blue)}.rfo-kpi.orange .rfo-ic{background:var(--rfo-orange)}.rfo-kpi.red .rfo-ic{background:var(--rfo-red)}
.rfo-kpi .rfo-ic svg{width:25px;height:25px;fill:none;stroke:#fff;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
.rfo-kpi b{display:block;font-size:1.55rem!important;line-height:1.15!important;color:var(--rfo-text)}
.rfo-kpi span{font-size:.82rem!important;color:var(--rfo-muted);line-height:1.35;display:block}
[class*="st-key-rfo_panel_"]{padding:0!important;background:var(--rfo-surface);border:1px solid var(--rfo-line);border-radius:12px;box-shadow:0 1px 3px rgba(20,50,35,.06);overflow:hidden;gap:0!important}
.rfo-panel-h{display:flex;align-items:baseline;gap:.6rem;padding:.6rem 1rem;background:var(--rfo-panel-h,linear-gradient(90deg,#e6f2eb,#f7faf8));border-bottom:1px solid var(--rfo-grid);flex-wrap:wrap}
.rfo-panel-h b{font-size:1.02rem;color:var(--rfo-head)}
.rfo-panel-h span{font-size:.82rem;color:var(--rfo-muted)}
[class*="st-key-rfo_panelb_"]{padding:1rem!important}
.st-key-rfo_mapgrid{gap:0!important;align-items:stretch!important;flex-wrap:nowrap!important}
.st-key-rfo_mapgrid>[data-testid="stLayoutWrapper"]{flex:1 1 0!important;min-width:0!important;width:auto!important}
.st-key-rfo_mapgrid>[data-testid="stElementContainer"]{flex:0 0 44px!important;width:44px!important;display:flex;align-items:center;justify-content:center}
[class*="st-key-rfo_sbox_"],[class*="st-key-rfo_sboxnow_"]{border:2px solid var(--rfo-green-line);border-radius:12px;overflow:hidden;background:var(--rfo-surface);gap:0!important;height:100%}
[class*="st-key-rfo_sboxnow_"]{border-color:var(--rfo-gold);box-shadow:0 0 0 3px rgba(212,175,55,.25)}
.rfo-sbox-h{background:var(--rfo-green);color:#fff;padding:.55rem .85rem;display:flex;align-items:center;gap:.6rem}
.rfo-sbox-h.now{background:linear-gradient(90deg,#8a6d10,#b8912a)}
.rfo-sbox-h .rfo-num{width:30px;height:30px;flex:0 0 30px;border-radius:50%;background:rgba(255,255,255,.18);border:2px solid rgba(255,255,255,.6);display:grid;place-items:center;font-weight:800}
.rfo-sbox-h b{font-size:1rem;line-height:1.25;display:block}
.rfo-sbox-h small{font-size:.78rem;color:#d9ecdf;display:block;line-height:1.3}
.rfo-sbox-h.now small{color:#fdf3d0}
[class*="st-key-rfo_sboxb_"]{padding:8px!important;gap:6px!important}
[class*="st-key-rfo_sboxb_"] button{justify-content:flex-start!important;text-align:left!important;background:var(--rfo-surface)!important;border:1px solid var(--rfo-grid)!important;border-radius:9px!important;box-shadow:none!important;min-height:2.5rem!important;padding:.3rem .6rem!important;width:100%!important}
[class*="st-key-rfo_sboxb_"] button>div{width:100%;flex:1 1 100%;max-width:100%;justify-content:flex-start!important}
[class*="st-key-rfo_sboxb_"] button [data-testid="stMarkdownContainer"]{flex:1 1 auto;text-align:left;min-width:0}
[class*="st-key-rfo_sboxb_"] button>div>span{width:100%;display:flex!important;align-items:center;gap:.55rem}
[class*="st-key-rfo_sboxb_"] button p{color:var(--rfo-text)!important;font-size:.9rem!important;text-align:left;flex:1}
[class*="st-key-rfo_sboxb_"] button:hover{border-color:var(--rfo-green3)!important;background:var(--rfo-green-soft)!important}
[class*="st-key-rfo_sboxb_"] button>div>span::before{content:"\\25CB";width:24px;height:24px;flex:0 0 24px;border-radius:50%;display:grid;place-items:center;font-size:.8rem;font-weight:800;border:2px solid var(--rfo-line);color:var(--rfo-muted);background:var(--rfo-surface)}
[class*="st-key-rfo_sboxb_"] button>div>span::after{content:var(--rfo-t-todo,"Not started");font-size:.72rem;font-weight:700;padding:.08rem .55rem;border-radius:99px;background:var(--rfo-tab-idle);color:var(--rfo-muted);white-space:nowrap}
[class*="st-key-rfo_msdone_"] button>div>span::before{content:"\\2713";background:var(--rfo-green2);border-color:var(--rfo-green2);color:#fff}
[class*="st-key-rfo_msdone_"] button>div>span::after{content:var(--rfo-t-done,"Done");background:var(--rfo-green-soft);color:var(--rfo-fx-ink,var(--rfo-green))}
[class*="st-key-rfo_msnow_"] button{border-color:var(--rfo-gold)!important;background:var(--rfo-gold-soft)!important}
[class*="st-key-rfo_msnow_"] button p{font-weight:700!important}
[class*="st-key-rfo_msnow_"] button>div>span::before{content:"\\25CF";background:var(--rfo-gold);border-color:var(--rfo-gold);color:#2b2103}
[class*="st-key-rfo_msnow_"] button>div>span::after{content:var(--rfo-t-now,"In progress");background:var(--rfo-gold);color:#2b2103}
[class*="st-key-rfo_msprog_"] button>div>span::before{content:"\\25D0";border-color:var(--rfo-gold);color:var(--rfo-gold)}
[class*="st-key-rfo_msprog_"] button>div>span::after{content:var(--rfo-t-now,"In progress");background:var(--rfo-gold-soft);color:var(--rfo-text)}
.rfo-arrow2{color:var(--rfo-green2)}
.rfo-arrow2 svg{width:34px;height:34px;fill:none;stroke:currentColor;stroke-width:2.2;stroke-linecap:round;stroke-linejoin:round;display:block}
.st-key-rfo_dashgrid{gap:14px!important;align-items:flex-start!important;flex-wrap:nowrap!important}
.st-key-rfo_dashgrid>[data-testid="stLayoutWrapper"]:first-child{flex:1 1 0!important;min-width:0!important;width:auto!important}
.st-key-rfo_dashgrid>[data-testid="stLayoutWrapper"]:last-child{flex:1.35 1 0!important;min-width:0!important;width:auto!important}
.rfo-code-row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:.25rem .75rem;padding:.5rem 0;border-bottom:1px dashed var(--rfo-grid)}
.rfo-code-row:last-child{border-bottom:0}
.rfo-code-row .nm{font-size:.9rem;display:flex;gap:.5rem;align-items:center;min-width:0;color:var(--rfo-text)}
.rfo-code-row .dot{width:12px;height:12px;flex:0 0 12px;border-radius:3px}
.rfo-code-row .ct{font-weight:700;color:var(--rfo-tab-text)}
.rfo-code-row .bar{grid-column:1/-1;height:9px;background:var(--rfo-tab-idle);border-radius:99px;overflow:hidden}
.rfo-code-row .bar i{display:block;height:100%;border-radius:99px}
.rfo-grid-wrap{overflow-x:auto;border:1px solid var(--rfo-line);border-radius:8px}
§ [data-testid="stMarkdownContainer"] table.rfo-grid{width:100%;border-collapse:collapse;font-size:.9rem;background:var(--rfo-surface);margin:0!important;border:0!important}
§ [data-testid="stMarkdownContainer"] table.rfo-grid th{background:var(--rfo-green)!important;color:#fff!important;text-align:left!important;padding:.55rem .75rem!important;font-size:.85rem;line-height:1.35;border:0!important;border-right:1px solid rgba(255,255,255,.25)!important;font-weight:700!important}
§ [data-testid="stMarkdownContainer"] table.rfo-grid td{padding:.5rem .75rem!important;border:0!important;border-top:1px solid var(--rfo-grid)!important;border-right:1px solid var(--rfo-grid)!important;vertical-align:top;color:var(--rfo-text);background:var(--rfo-surface)}
§ [data-testid="stMarkdownContainer"] table.rfo-grid tr:nth-child(odd) td{background:var(--rfo-band)!important}
§ [data-testid="stMarkdownContainer"] table.rfo-grid td.rn{background:var(--rfo-chrome)!important;color:var(--rfo-muted);font-weight:700;text-align:center;width:44px}
.st-key-rfo_continue button{background:linear-gradient(90deg,var(--rfo-green),var(--rfo-green2))!important;border:0!important;border-radius:12px!important;min-height:3.4rem!important;box-shadow:0 4px 14px rgba(15,81,50,.3)!important}
.st-key-rfo_continue button p{font-size:1.1rem!important;font-weight:700!important;color:#fff!important}
/* ---- old pieces the new frame replaces ---- */
.st-key-rfo_old_stages{display:none!important}
.st-key-rfo_side_btns hr,.st-key-rfo_side_btns [data-testid="stElementContainer"]:has(hr){display:none!important}
[class*="st-key-rf_topbar_"],[class*="st-key-s2_row_"],[class*="st-key-s3_row_"],.st-key-rf_stagebar{display:none!important}
§ [class*="st-key-s2_way_"],§ [class*="st-key-s3_way_"]{display:none!important}
@media (max-width:1020px){
 .st-key-rfo_work{flex-wrap:wrap!important}
 .st-key-rfo_work>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_side){flex:1 1 100%!important;width:100%!important;position:static}
 .st-key-rfo_dashgrid,.st-key-rfo_mapgrid{flex-wrap:wrap!important}
 .st-key-rfo_dashgrid>[data-testid="stLayoutWrapper"],.st-key-rfo_mapgrid>[data-testid="stLayoutWrapper"]{flex:1 1 100%!important}
 .st-key-rfo_mapgrid>[data-testid="stElementContainer"]{flex:1 1 100%!important;width:100%!important}
 .rfo-arrow2 svg{transform:rotate(90deg)}
 .rfo-kpis{grid-template-columns:1fr 1fr}
}
@media (max-width:640px){.rfo-title .rfo-file{display:none}.st-key-rfo_work,.st-key-rfo_dash{padding-left:.5rem!important;padding-right:.5rem!important}}
""".replace("§", _M)

_SHELL5_DARK = (":root{--rfo-tabon-ink:#f5f7f6;--rfo-ribicon:#3fb98a;--rfo-fx-ink:#7fd6b1;"
                "--rfo-canvas-h:linear-gradient(180deg,#323537,#2c2e30);"
                "--rfo-panel-h:linear-gradient(90deg,#24453a,#2c2e30)}")


def shell_css(mode: str | None = None) -> str:
    """CSS text of the full Office shell (no <style> tag). Pure."""
    mode = "dark" if str(mode or "").lower() == "dark" else "light"
    app_vars = ":root,.stApp{" + "".join(f"--rfd-{k}:{v};" for k, v in _SHELL_APP_VARS[mode].items()) + "}"
    return (_vars_css(mode) + app_vars + _CSS + _SHELL_CSS + _SHELL5_CSS
            + (_SHELL5_DARK if mode == "dark" else "") + globals().get("_SHELL6_CSS", "") + globals().get("_SHELL7_CSS", "") + globals().get("_SHELL8_CSS_A1", "") + globals().get("_SHELL8_CSS_A2", "") + globals().get("_SHELL8_CSS_B", "") + globals().get("_SHELL9_CSS", "") + globals().get("_SHELL13_CSS", "") + globals().get("_SHELL14_CSS", "") + globals().get("_SHELL15_CSS", ""))


def shell_title(project: str, user: str = "", version: str = "", app_name: str = "ResearchFlow Master",
                initials: str = "SM", note: str = "") -> None:
    """Title bar (sample A): gold RF badge + app name, the open project in the
    middle (plus a short note), round initials. `version` is kept for the old
    call and shown as the avatar's tooltip only — the status bar shows it."""
    mid = _esc(project) + ((" · " + _esc(note)) if note else "")
    tip = " · ".join(x for x in (str(user or ""), ("v" + str(version)) if version else "") if x)
    st.markdown(
        '<div class="rfo-title"><div class="rfo-app">' + _badge_html() + '' + _esc(app_name)
        + (('<span class="rfo-sub">' + _esc(user) + '</span>') if user else "")
        + '</div><div class="rfo-file">' + mid + '</div><div class="rfo-user" title="' + _esc(tip) + '">'
        + _esc(initials) + '</div></div>', unsafe_allow_html=True)


def render_top_nav(stages, current_page=None, top_items=None, bottom_items=None,
                   stage_targets=None, tools=None, key: str = "rfo_ntabs", stage_done=None):
    """Tab row on the green band (sample A). Same return rule as before: a
    click made on this run wins, otherwise the app's own page is followed.

    stages: [{"label": str, "pages": [page ids]}]; top_items / bottom_items:
    [(page, label)]; stage_targets: page each stage tab opens; tools:
    [(label, callback)] small buttons at the right end; stage_done: [bool]
    per stage — a finished stage shows a gold tick."""
    top_items, bottom_items = list(top_items or []), list(bottom_items or [])
    items = [{"label": s["label"], "pages": list(s["pages"])} for s in stages]
    all_pages = [p for s in items for p in s["pages"]] + [t[0] for t in top_items + bottom_items]
    ss = st.session_state
    if ss.pop("_rf_clicked", False) and ss.get("rf_page") in all_pages:
        page = ss["rf_page"]
    elif current_page is not None:
        page = current_page
    else:
        page = ss.get("rf_page")
        if page not in all_pages:
            page = all_pages[0] if all_pages else None
    ss["rf_page"] = page

    entries = []                       # (key, label, target)
    for i, t in enumerate(top_items):
        entries.append((("rfo_ntabon_" if t[0] == page else "rfo_ntab_") + f"t{i}", str(t[1]), t[0]))
    for i, s in enumerate(items):
        on = page in s["pages"]
        target = page if on else (stage_targets[i] if stage_targets and i < len(stage_targets)
                                  and stage_targets[i] in s["pages"] else s["pages"][0])
        done = bool(stage_done[i]) if stage_done and i < len(stage_done) else False
        pre = "rfo_ntabon_" if on else ("rfo_ntabdn_" if done else "rfo_ntab_")
        entries.append((pre + f"s{i}", f"{i + 1} {s['label']}", target))
    for i, t in enumerate(bottom_items):
        entries.append((("rfo_ntabon_" if t[0] == page else "rfo_ntab_") + f"b{i}", str(t[1]), t[0]))
    with st.container(key="rfo_ntabs", horizontal=True):
        for k, label, target in entries:
            st.button(label, key=k, on_click=_nav_goto, args=(target,))
        for j, tool in enumerate(list(tools or [])):
            st.button(str(tool[0]), key=f"rfo_ntabx_{j}", on_click=tool[1])
    return page


def mark_stage_done(flags) -> None:
    """Gold tick on the tab of each finished stage (flags: [bool] per stage).
    Drawn by CSS on the idle stage tab, so it can be called after the tabs."""
    css = "".join('.st-key-rfo_ntabs .st-key-rfo_ntab_s' + str(i)
                  + ' button p::before{content:"\\2713";color:var(--rfo-gold);font-weight:700;margin-right:.35rem}'
                  for i, f in enumerate(flags or []) if f)
    if css:
        st.markdown("<style>" + css + "</style>", unsafe_allow_html=True)


def shell_ribbon(groups, key: str = "rfo_rib") -> None:
    """Ribbon (sample A): icon tool buttons in groups, a thin line between
    groups and a small grey name under each.

    groups: [{"label": str, "tools": [tool, ...]}]; tool is a dict:
      id (unique), label, icon (":material/…:"), on_click, args,
      on (bool, the open one), done (bool), go (bool, gold icon).
    A tool without on_click is not drawn — no dead buttons."""
    with st.container(key="rfo_rib", horizontal=True):
        for gi, g in enumerate(groups):
            tools = [t for t in (g.get("tools") or []) if t.get("on_click")]
            if not tools:
                continue
            with st.container(key=f"rfo_rg_{gi}"):
                with st.container(key=f"rfo_rgt_{gi}", horizontal=True):
                    for t in tools:
                        pre = ("rfo_rton_" if t.get("on") else "rfo_rtgo_" if t.get("go")
                               else "rfo_rtdn_" if t.get("done") else "rfo_rt_")
                        st.button(str(t["label"]), key=pre + _key(t["id"]), icon=t.get("icon") or None,
                                  on_click=t["on_click"], args=tuple(t.get("args") or ()))
                st.markdown('<div class="rfo-gl">' + _esc(g.get("label", "")) + "</div>", unsafe_allow_html=True)


def shell_formula(ref: str, text: str, right: str = "") -> None:
    """Formula line: name box · fx · what is open · a short note at the right."""
    st.markdown('<div class="rfo-fx"><b>' + _esc(ref) + "</b><i>fx</i><span>" + _esc(text) + "</span>"
                + (("<em>" + _esc(right) + "</em>") if right else "") + "</div>", unsafe_allow_html=True)


def sheet_tabs(sheets, key: str = "rfo_sheets") -> None:
    """Sheet tabs, fixed above the status bar (samples A and B).
    sheets: [(label, active_bool, on_click, args)] — each tab opens one of the
    page choices the sub-step already has."""
    sheets = [s for s in (sheets or []) if s]
    if not sheets:
        return
    with st.container(key="rfo_sheets", horizontal=True):
        for i, s in enumerate(sheets):
            label, on = s[0], bool(s[1])
            cb = s[2] if len(s) > 2 else None
            args = tuple(s[3]) if len(s) > 3 and s[3] is not None else ()
            st.button(str(label), key=("rfo_sheeton_" if on else "rfo_sheet_") + str(i),
                      on_click=cb, args=args if cb else None)


def _summary_html(title, summary) -> str:
    """office11: the Summary pane's markup (unchanged) — one place, so the pane can be drawn again."""
    rows = "".join('<div class="rfo-sum-row"><span>' + _esc(a) + "</span><b>" + _esc(b) + "</b></div>"
                   for a, b in (summary or []))
    return '<div class="rfo-side-h">' + _esc(title) + "</div>" + '<div class="rfo-side-b">' + rows + "</div>"


def _canvas_head_html(crumb, title, desc, status) -> str:
    """office11: the canvas header's markup (unchanged) — one place, so the pill can be drawn again."""
    pill = ""
    if status:
        pill = '<span class="rfo-pill ' + (status[1] if status[1] in ("done", "now", "todo") else "todo") + '">' \
               + _esc(status[0]) + "</span>"
    return ('<div class="rfo-canvas-h">' + (('<div class="rfo-crumb">' + _esc(crumb) + "</div>") if crumb else "")
            + '<div class="rfo-h">' + _esc(title) + pill + "</div>"
            + (('<p class="rfo-d">' + _esc(desc) + "</p>") if desc else "") + "</div>")


class Frame:
    """Handle returned by frame_begin(): the page body is written inside it
    until close(); `buttons` is the place for the pane's buttons."""

    def __init__(self):
        self._open = []
        self.buttons = None
        self.body = None
        # office11: placeholders, so the pane and the header pill can be drawn again at the end of the run
        self._sum_box = None
        self._sum_title = ""
        self._head_box = None
        self._head = None

    def refresh_summary(self, summary, status=None):
        """office11: draw the Summary pane again with new rows — and, when
        status (text, kind) is given, the pill after the title. Same markup
        as the first draw; nothing else on the page moves."""
        if self._sum_box is not None:
            self._sum_box.markdown(_summary_html(self._sum_title, summary), unsafe_allow_html=True)
        if status and self._head_box is not None and self._head is not None:
            self._head_box.markdown(_canvas_head_html(self._head[0], self._head[1], self._head[2], status),
                                    unsafe_allow_html=True)

    def _enter(self, cm):
        cm.__enter__()
        self._open.append(cm)

    def close(self):
        while self._open:
            self._open.pop().__exit__(None, None, None)


def frame_begin(crumb: str = "", title: str = "", desc: str = "", status=None, summary=None,
                sheets=None, side: bool = True, side_title: str | None = None) -> Frame:
    """Open the work area of a page (sample B): a white canvas with a header
    (crumb, title, one line) and — when side is True — a summary pane at the
    right. Sheet tabs go to the fixed bar at the bottom. Everything the page
    draws after this call lands inside the canvas, until frame.close().

    status:  (text, kind) with kind done / now / todo — a pill after the title.
    summary: [(label, value)] rows of the pane — real values from the app."""
    sheet_tabs(sheets)
    f = Frame()
    row = st.container(key="rfo_work", horizontal=True)
    canvas = row.container(key="rfo_canvas")
    if side:
        pane = row.container(key="rfo_side")
        f._sum_title = side_title or L("Summary", "အကျဉ်းချုပ်")
        f._sum_box = pane.empty()   # office11: a placeholder holding the same markdown, see Frame.refresh_summary
        f._sum_box.markdown(_summary_html(f._sum_title, summary), unsafe_allow_html=True)
        f.buttons = pane.container(key="rfo_side_btns")
    f._head = (crumb, title, desc)
    f._head_box = canvas.empty()    # office11: same, for the pill after the title
    f._head_box.markdown(_canvas_head_html(crumb, title, desc, status), unsafe_allow_html=True)
    f.body = canvas.container(key="rfo_canvas_b")
    f._enter(f.body)
    return f


_KPI_ICONS = [
    '<circle cx="12" cy="12" r="9"/><path d="M8.5 12.5l2.5 2.5 4.5-5.5"/>',
    '<rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5 11a7 7 0 0 0 14 0M12 18v3"/>',
    '<rect x="3" y="4" width="18" height="12" rx="1"/><path d="M12 16v3M8 21l4-2 4 2M7 12l3-3 2.5 2.5L16 8"/>',
    '<path d="M4 20V10M10 20V4M16 20v-8M21 20H3"/>',
]
_KPI_TONES = ["", "blue", "gold", "orange"]
_KPI_NAMED = {   # office6: an item may name its icon as a 4th field
    "audio": '<path d="M4 14v-2a8 8 0 0 1 16 0v2"/><rect x="3" y="14" width="4" height="6" rx="1"/><rect x="17" y="14" width="4" height="6" rx="1"/>',
    "files": '<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4M9 12h6M9 16h6"/>',
}
_DOT_COLORS = ["#146c43", "#2563a8", "#d4af37", "#d97706", "#6d4fc2"]


def kpi_cards(items) -> None:
    """Four number cards with a coloured icon square (sample B).
    items: [(value, label)] or [(value, label, tone)] — values as given."""
    cards = []
    for i, it in enumerate(items):
        value, label = it[0], it[1]
        tone = it[2] if len(it) > 2 and it[2] in ("gold", "blue", "red", "orange") else _KPI_TONES[i % 4]
        cards.append('<div class="rfo-kpi ' + tone + '"><div class="rfo-ic"><svg viewBox="0 0 24 24">'
                     + (_KPI_NAMED.get(it[3]) if len(it) > 3 and it[3] in _KPI_NAMED else _KPI_ICONS[i % 4])
                     + "</svg></div><div><b>" + _esc(value) + "</b><span>"
                     + _esc(label) + "</span></div></div>")
    st.markdown('<div class="rfo-kpis">' + "".join(cards) + "</div>", unsafe_allow_html=True)


def _panel(key: str, title: str, sub: str = ""):
    """A white panel with a soft green header; returns the body container."""
    box = st.container(key=f"rfo_panel_{key}")
    box.markdown('<div class="rfo-panel-h"><b>' + _esc(title) + "</b>"
                 + (("<span>" + _esc(sub) + "</span>") if sub else "") + "</div>", unsafe_allow_html=True)
    return box.container(key=f"rfo_panelb_{key}")


def project_map(substeps, stage_names=None, on_open=None, current=None, key: str = "rfo_map",
                stage_subs=None, notes=None):
    """The 3 stages as boxes joined by arrows (sample B); each lists its
    sub-steps as buttons with a done / current / not-started mark. No locks.
    notes (office12, optional): {sub-step id: short text} — the text is added
    after the name, and a sub-step that is not done but has a note shows
    "In progress" instead of "Not started". Wording only: `done` is untouched."""
    names = dict(DEFAULT_STAGE_NAMES)
    names.update(stage_names or {})
    summ = progress_summary(substeps)
    cur = current if current is not None else summ["current"]
    cur_stage = int(str(cur).split(".")[0]) if cur else None
    stage_nos = sorted(summ["stages"])
    if not stage_nos:
        return None
    st.markdown("<style>:root{--rfo-t-done:\"" + L("Done", "ပြီး") + "\";--rfo-t-now:\""
                + L("In progress", "လုပ်နေဆဲ") + "\";--rfo-t-todo:\"" + L("Not started", "မစရသေး") + "\"}</style>",
                unsafe_allow_html=True)
    with st.container(key="rfo_mapgrid", horizontal=True):
        for i, n in enumerate(stage_nos):
            info = summ["stages"][n]
            now = n == cur_stage and info["done"] < info["total"]
            box = st.container(key=("rfo_sboxnow_" if now else "rfo_sbox_") + str(n))
            sub = (stage_subs or {}).get(n) or L(f"{info['done']} of {info['total']} done",
                                                 f"{info['total']} ခုအနက် {info['done']} ခု ပြီး")
            box.markdown('<div class="rfo-sbox-h' + (" now" if now else "") + '"><span class="rfo-num">' + str(n)
                         + "</span><div><b>" + _esc(f"{n} · {names.get(n, n)}") + "</b><small>" + _esc(sub)
                         + "</small></div></div>", unsafe_allow_html=True)
            with box.container(key=f"rfo_sboxb_{n}"):
                for sid, en, mm, done in substeps:
                    sid = str(sid)
                    if int(sid.split(".")[0]) != n:
                        continue
                    note = str((notes or {}).get(sid) or "").strip()
                    # office26: the mark follows the SAME rule as the page header and File > Info
                    # (step_state_cached: done / started / not started from the app's own state functions).
                    # The current sub-step keeps its gold frame, but reads "In progress" only when something
                    # is really saved for it; when the app's state is not known, the old rule applies.
                    _stt = step_state_cached(sid)
                    _started = bool(note) or (_stt == "now") or (_stt is None and sid == cur)
                    pre = "rfo_msdone_" if done else (("rfo_msnow_" if sid == cur else "rfo_msprog_") if _started
                                                       else ("rfo_mscur_" if sid == cur else "rfo_mstodo_"))
                    st.button(f"{sid}  {L(en, mm)}" + (f" · {note}" if note else ""), key=pre + _key(sid), use_container_width=True,
                              on_click=on_open, args=(sid,) if on_open else None)
            if i < len(stage_nos) - 1:
                st.markdown('<div class="rfo-arrow2"><svg viewBox="0 0 24 24"><path d="M4 12h15M14 6l6 6-6 6"/></svg></div>',
                            unsafe_allow_html=True)
    return None


def code_summary(rows, title: str | None = None, limit: int = 8, unit: str = "") -> None:
    """Rows with a coloured dot, the count, and a bar (sample B). rows:
    [(label, count)] — real counts only; an empty list shows one plain line."""
    rows = [(str(a), int(b)) for a, b in (rows or []) if b is not None]
    if not rows:
        st.caption(L("Nothing to count yet.", "ရေတွက်စရာ မရှိသေးဘူး။"))
        return
    rows = sorted(rows, key=lambda r: -r[1])[:limit]
    top = max(r[1] for r in rows) or 1
    parts = []
    for i, (label, n) in enumerate(rows):
        c = _DOT_COLORS[i % len(_DOT_COLORS)]
        parts.append('<div class="rfo-code-row"><span class="nm"><span class="dot" style="background:' + c
                     + '"></span>' + _esc(label) + '</span><span class="ct">' + str(n) + (" " + _esc(unit) if unit else "")
                     + '</span><span class="bar"><i style="width:' + f"{n / top * 100:.0f}" + "%;background:" + c
                     + '"></i></span></div>')
    st.markdown("<div>" + "".join(parts) + "</div>", unsafe_allow_html=True)


def files_table(rows, columns, status_col: str | None = None, title: str | None = None) -> None:
    """Excel-style grid: green header, row numbers, banded rows. rows: list of
    dicts; columns: [(dict key, header)]; status_col values are (text, kind)."""
    if not rows:
        st.caption(L("No files yet.", "ဖိုင် မရှိသေးဘူး။"))
        return
    head = '<th style="width:44px">#</th>' + "".join("<th>" + _esc(h) + "</th>" for _k, h in columns)
    body = []
    for i, r in enumerate(rows):
        tds = ['<td class="rn">' + str(i + 1) + "</td>"]
        for k, _h in columns:
            v = r.get(k, "")
            if k == status_col and isinstance(v, (tuple, list)) and len(v) == 2:
                kind = {"done": "done", "wip": "now", "now": "now"}.get(str(v[1]), "todo")
                tds.append('<td><span class="rfo-pill ' + kind + '">' + _esc(v[0]) + "</span></td>")
            else:
                tds.append("<td>" + _esc(v) + "</td>")
        body.append("<tr>" + "".join(tds) + "</tr>")
    st.markdown('<div class="rfo-grid-wrap"><table class="rfo-grid"><thead><tr>' + head + "</tr></thead><tbody>"
                + "".join(body) + "</tbody></table></div>", unsafe_allow_html=True)


def render_dashboard(project: str, substeps, kpis, code_rows=None, file_rows=None,
                     file_columns=None, file_status_col=None, stage_names=None,
                     on_open=None, on_continue=None, note: str = "", show_title: bool = True,
                     sub: str = "", code_title: str | None = None, code_unit: str = "",
                     stage_subs=None, top=None, sub_notes=None) -> None:
    """The dashboard in the layout of sample B: heading + progress pill, four
    number cards, the project map panel, summary + files panels, one big
    continue button, the status bar. All arguments are plain data computed by
    the app from saved files. `top` (optional) is a function drawn first,
    inside the dashboard — the app's own project picker."""
    summ = progress_summary(substeps)
    with st.container(key="rfo_dash"):
        if top:
            top()
        st.markdown(
            '<div class="rfo-dash-head"><div><h1>Dashboard — ' + _esc(project) + "</h1>"
            + (("<p>" + _esc(sub) + "</p>") if sub else "") + '</div><div class="rfo-sp"></div>'
            + '<div class="rfo-prog"><div><b>' + str(summ["pct"]) + "%</b><small>"
            + _esc(L(f"{summ['done']} of {summ['total']} sub-steps done",
                     f"အဆင့်ငယ် {summ['total']} ခုထဲက {summ['done']} ခု ပြီး"))
            + '</small></div><div class="rfo-pbar"><i style="width:' + str(summ["pct"]) + '%"></i></div></div></div>',
            unsafe_allow_html=True)
        kpi_cards(kpis)
        with _panel("map", L("Project map", "Project မြေပုံ"),
                    L("3 linked stages — click a sub-step to go straight there; nothing is locked",
                      "အဆင့် ၃ ဆင့် ဆက်ထားပုံ — အဆင့်ငယ်ကို နှိပ်ရင် အဲဒီနေရာ တန်းရောက်မယ်၊ သော့ခတ်မထားပါ")):
            project_map(substeps, stage_names, on_open=on_open, stage_subs=stage_subs, notes=sub_notes)
        with st.container(key="rfo_dashgrid", horizontal=True):
            with _panel("codes", code_title or L("Summary", "အကျဉ်းချုပ်")):
                code_summary(code_rows or [], unit=code_unit)
            with _panel("files", L("Files", "ဖိုင်များ")):
                files_table(file_rows or [], file_columns or [], status_col=file_status_col)
        cur = summ["current"]
        if cur:
            label_row = next((s for s in substeps if str(s[0]) == cur), None)
            nm = L(label_row[1], label_row[2]) if label_row else cur
            continue_button(L(f"Continue — {cur} {nm}  →", f"ဆက်လုပ်ရန် — {cur} {nm}  →"),
                            on_click=on_open, args=(cur,))
        else:
            st.success(L("All sub-steps are done.", "အဆင့်ငယ် အားလုံး ပြီးပြီ။"))
    status_bar("Dashboard · " + L(f"{summ['done']} / {summ['total']} done", f"{summ['done']} / {summ['total']} ပြီး"),
               note)


# --------------------------------------------------------------------------- #
# office-6 — fixes after the live check of office5 (look/helpers only)
# --------------------------------------------------------------------------- #
_SHELL6_CSS = """
/* 1 · summary pane always fully visible above the two bottom bars */
.st-key-rfo_work>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_side){top:.6rem!important}
.st-key-rfo_side{display:flex!important;flex-direction:column!important;flex-wrap:nowrap!important;max-height:max(14.5rem,calc(100vh - var(--rfo-chrome-h,14.1rem) - 5rem))!important}
.st-key-rfo_side>[data-testid="stElementContainer"]{flex:1 1 auto!important;min-height:2.3rem!important;overflow-y:auto!important;overflow-x:hidden!important;height:auto!important}
.st-key-rfo_side>[data-testid="stLayoutWrapper"]{flex:0 0 auto!important;height:auto!important}
.rfo-side-h{position:sticky;top:0;z-index:1;padding:.34rem .9rem!important;font-size:.9rem!important}
.rfo-side-b{padding:.25rem .9rem .1rem!important}
.rfo-sum-row{padding:.2rem 0!important;font-size:.84rem!important;line-height:1.35!important}
.rfo-sum-row>span{white-space:nowrap;flex:0 0 auto}
.rfo-sum-row>b{min-width:0;overflow-wrap:anywhere}
.st-key-rfo_side_btns [class*="st-key-next_stage_"] button{min-height:1.8rem!important}
.st-key-rfo_side_btns [class*="st-key-next_stage_"] button p{font-size:.78rem!important;white-space:nowrap!important;overflow:hidden;text-overflow:ellipsis;font-weight:600!important}
.st-key-rfo_side>[data-testid="stElementContainer"]{scrollbar-width:thin}
.st-key-rfo_side_btns{padding:.35rem .8rem .45rem!important;gap:.3rem!important;border-top:1px solid var(--rfo-line)}
§ .st-key-rfo_side_btns [class*="st-key-rf_s3_nav"],§ .st-key-rfo_side_btns [class*="st-key-rf_s2_nav"]{gap:.35rem!important}
.st-key-rfo_side_btns [data-testid="stHorizontalBlock"]{gap:.35rem!important}
.st-key-rfo_side_btns button{min-height:2rem!important;padding:.15rem .5rem!important}
.st-key-rfo_side_btns button p{font-size:.86rem!important;line-height:1.3!important}
.st-key-rfo_side_btns [data-testid="stElementContainer"]:has([data-testid="stMarkdownContainer"]>style:only-child){display:none!important}
@media (max-width:900px){.st-key-rfo_side{max-height:none!important}}
[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_sheets){display:contents!important}
/* 2 · ribbon labels: whole words only, two even lines */
.st-key-rfo_rib [class*="st-key-rfo_rgt_"]{align-items:stretch!important}
.st-key-rfo_rib button{width:auto!important;min-width:4.5rem!important;max-width:7.6rem!important;padding:.3rem .4rem!important;height:100%!important;align-items:flex-start!important}
.st-key-rfo_rib button [data-testid="stMarkdownContainer"],.st-key-rfo_rib button p{word-break:normal!important;overflow-wrap:normal!important;hyphens:none!important}
.st-key-rfo_rib button p{display:block!important;white-space:normal!important;text-wrap:balance;max-width:6.7rem;min-height:2.5em;margin:0 auto!important}
/* 3 · one control only: the section radios are driven by the sheet tabs */
.st-key-rd_tab_radio,.st-key-fw_tab_radio,.st-key-dc_tab_radio{display:none!important}
/* 4 · nothing spills out of the sheet */
.st-key-rfo_canvas_b{min-width:0!important;max-width:100%!important}
.st-key-rfo_canvas_b .rfo-grid-wrap{max-width:100%;overflow-x:auto}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.wrap td{white-space:normal!important;overflow-wrap:break-word;word-break:normal}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.wrap td:first-child{white-space:nowrap!important}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.wrap th{white-space:nowrap}
/* 5 · keep the end of the sheet-tab bar clear of the host's fixed button */
.st-key-rfo_sheets{padding-right:11rem!important}
/* 6 · language button: Myanmar text needs a little more size and height to stay readable */
.st-key-rfo_ntabs [class*="st-key-rfo_ntabx_"] button{line-height:1.9!important;padding:.2rem .8rem!important}
.st-key-rfo_ntabs [class*="st-key-rfo_ntabx_"] button p{font-family:"Noto Sans Myanmar","Pyidaungsu","Myanmar Text","Segoe UI",system-ui,sans-serif!important;font-size:.9rem!important;font-weight:400!important;line-height:1.9!important;letter-spacing:0!important}
/* title bar: who is signed in, small, after the app name */
.rfo-title .rfo-sub{font-weight:400;font-size:.78rem;opacity:.78;margin-left:.15rem;white-space:nowrap}
@media (max-width:900px){.rfo-title .rfo-sub{display:none}}
""".replace("§", _M)

# 8 · while a page change is loading, the previous page's leftovers are hidden
_VEIL_CSS = """
§ [data-testid="stMainBlockContainer"] [data-stale="true"]:not(:has(.rfo-status)):not(.st-key-rfo_chrome [data-stale="true"]){opacity:0!important;transition:none!important;pointer-events:none!important}
§ .st-key-rfo_chrome .st-key-rfo_ribslot [data-stale="true"]{opacity:0!important;transition:none!important;pointer-events:none!important}
§ .st-key-rfo_sheets [data-stale="true"]{opacity:0!important}
§ [data-stale="true"]:has(.rfo-status){opacity:1!important}
§ [data-stale="true"] .rfo-status span{opacity:0!important}
§ [data-testid="stMainBlockContainer"]:has([data-stale="true"]) .st-key-rfo_canvas::before{content:"%s";display:block;padding:.9rem 1.1rem;font-size:.95rem;color:var(--rfo-muted)}
""".replace("§", _M)

RIBBON_SHORT = {}


def nav_flag() -> None:
    """Call from a navigation callback: the next run starts with the veil
    (old page leftovers hidden), and a tab click left unfinished by an
    interrupted run can no longer override this navigation."""
    st.session_state["_rfo_nav"] = True
    st.session_state.pop("_rf_clicked", None)


def nav_veil() -> None:
    """Call once per run, as early as possible (right after set_page_config).
    Always writes exactly one style element, so nothing below it shifts.
    After a page change it hides what is left over from the previous page
    until this run has redrawn it; on ordinary reruns it is empty."""
    if st.session_state.pop("_rfo_nav", False):
        css = _VEIL_CSS % L("Opening…", "ဖွင့်နေသည်…")
    else:
        css = ""
    # the element that carries a style only never takes room (also before sign-in)
    css = ('[data-testid="stElementContainer"]:has([data-testid="stMarkdownContainer"]>style:only-child)'
           '{display:none!important}') + css
    st.markdown("<style>" + css + "</style>", unsafe_allow_html=True)


def sheet_panels(n: int, active: int = 0, key: str = "rfo_tabp"):
    """n containers of which only `active` is shown — the body of a page whose
    sections are chosen by the bottom sheet tabs. Like st.tabs, every body
    still runs, so widget values and logic are unchanged."""
    n = max(1, int(n))
    try:
        active = int(active)
    except Exception:
        active = 0
    if not 0 <= active < n:
        active = 0
    css = "".join('.st-key-%s_%d,[data-testid="stLayoutWrapper"]:has(>.st-key-%s_%d){display:none!important}'
                  % (key, i, key, i) for i in range(n) if i != active)
    st.markdown("<style>" + css + "</style>", unsafe_allow_html=True)
    return [st.container(key="%s_%d" % (key, i)) for i in range(n)]


def grid_table(rows, columns=None) -> None:
    """Green-header table whose long text wraps inside the sheet (no cut-off
    columns). rows: list of dicts; columns: [(key, header)] or None = all keys."""
    rows = list(rows or [])
    if not rows:
        return
    cols = list(columns) if columns else [(k, k) for k in rows[0].keys()]
    head = "".join("<th>" + _esc(h) + "</th>" for _k, h in cols)
    body = "".join("<tr>" + "".join("<td>" + _esc(r.get(k, "")) + "</td>" for k, _h in cols) + "</tr>" for r in rows)
    st.markdown('<div class="rfo-grid-wrap"><table class="rfo-grid wrap"><thead><tr>' + head
                + "</tr></thead><tbody>" + body + "</tbody></table></div>", unsafe_allow_html=True)


def fit_columns(widths, labels=None, skip=()):
    """column_config entries that only set a pixel width (and, optionally, a
    shorter header) so a wide editor fits the sheet. Column keys and types
    are untouched. widths: {column: px}; labels: {column: header}."""
    out = {}
    for name, px in (widths or {}).items():
        if name in skip:
            continue
        try:
            out[name] = st.column_config.Column((labels or {}).get(name), width=int(px))
        except Exception:
            pass
    return out


# ============================ office7 ============================
# Ribbon "Actions": a ribbon tool does not copy any page logic. It only
# ARMS an action id; in the very next run the page's own button line
#     if st.button(...) or rfo.act_take("id", <same enabled-condition>):
# runs its own body, with its own guards and confirms. If the page button
# is not drawn in that run (a prerequisite is missing), nothing runs and
# act_end() says so.
_ACT_KEY = "_rfo_act"


def act_arm(act_id) -> None:
    """Ribbon callback: ask for one page action in the next run."""
    st.session_state[_ACT_KEY] = str(act_id)


def act_begin() -> None:
    """Call once at the top of every run: the armed id lives for this run only."""
    st.session_state["_rfo_act_now"] = st.session_state.pop(_ACT_KEY, None)
    st.session_state["_rfo_act_seen"] = False
    st.session_state["_rfo_act_blocked"] = False


def act_take(act_id, ok=True) -> bool:
    """True once, in the run right after the ribbon click, at the page's own
    button. ok = the same condition that enables the page button."""
    if st.session_state.get("_rfo_act_now") != str(act_id):
        return False
    st.session_state["_rfo_act_seen"] = True
    st.session_state["_rfo_act_now"] = None
    if not ok:
        st.session_state["_rfo_act_blocked"] = True
        return False
    return True


def act_end() -> None:
    """Call once at the end of the run: tell the user when a ribbon action
    could not run (never silent)."""
    pending = st.session_state.get("_rfo_act_now")
    if st.session_state.get("_rfo_act_blocked") or pending:
        st.session_state["_rfo_act_now"] = None
        st.session_state["_rfo_act_blocked"] = False
        msg = L("This action is not available yet — the page shows what is still missing.",
                "ဒီလုပ်ဆောင်ချက်ကို အခု မလုပ်နိုင်သေးဘူး — ဘာလိုသေးလဲ စာမျက်နှာမှာ ပြထားတယ်။")
        try:
            st.toast(msg, icon=":material/info:")
        except Exception:
            st.warning(msg)


def shell_ribbon(groups, key: str = "rfo_rib") -> None:
    """office7: same ribbon; a tool may carry "act": True (an action of the
    open page) and "ai": True (it spends AI quota — gold icon)."""
    with st.container(key="rfo_rib", horizontal=True):
        for gi, g in enumerate(groups):
            tools = [t for t in (g.get("tools") or []) if t.get("on_click")]
            if not tools:
                continue
            with st.container(key=f"rfo_rg_{gi}"):
                with st.container(key=f"rfo_rgt_{gi}", horizontal=True):
                    for t in tools:
                        if t.get("act"):
                            pre = "rfo_rtai_" if t.get("ai") else "rfo_rtac_"
                        else:
                            pre = ("rfo_rton_" if t.get("on") else "rfo_rtgo_" if t.get("go")
                                   else "rfo_rtdn_" if t.get("done") else "rfo_rt_")
                        st.button(str(t["label"]), key=pre + _key(t["id"]), icon=t.get("icon") or None,
                                  on_click=t["on_click"], args=tuple(t.get("args") or ()),
                                  help=t.get("help") or None)
                st.markdown('<div class="rfo-gl">' + _esc(g.get("label", "")) + "</div>", unsafe_allow_html=True)


_SHELL7_CSS = """
/* office7 · ribbon action tools (blue icon; AI = gold) + compact ribbon so two more groups fit at 1280px */
.st-key-rfo_rib [class*="st-key-rfo_rtac_"] button [data-testid="stIconMaterial"]{color:var(--rfo-kpi-blue,#2563a8)!important}
.st-key-rfo_rib [class*="st-key-rfo_rtai_"] button [data-testid="stIconMaterial"]{color:var(--rfo-kpi-gold,#d4af37)!important}
.st-key-rfo_rib{overflow-x:auto!important;overflow-y:hidden!important;flex-wrap:nowrap!important}
.st-key-rfo_rib [class*="st-key-rfo_rg_"]{padding:0 .3rem .25rem!important;flex:0 1 auto!important}
.st-key-rfo_rib button{min-width:3.9rem!important;max-width:6.4rem!important;padding:.3rem .25rem!important}
.st-key-rfo_rib button p{max-width:5.9rem}
/* office7 · "← Back" in the pane is a quiet link, like "Back to Dashboard" */
.st-key-rfo_side_btns .st-key-rfo_prev button{border:0!important;background:transparent!important;min-height:0!important;padding:.1rem!important}
.st-key-rfo_side_btns .st-key-rfo_prev button p{color:var(--rfo-muted)!important;font-weight:400!important;text-decoration:underline;font-size:.84rem}
"""
_SHELL7_CSS += """
/* office7 · a long (renamed) sub-step name never makes the ribbon taller: two lines, then … */
.st-key-rfo_rib button p{display:-webkit-box!important;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden!important}
"""


# ============================ office8 · lane A2 ============================
# Navigation hardening (N1) + look faults L1–L6. Look/helpers only: no data
# function, no saved file, no AI call. Later defs override earlier ones.
_SHELL8_CSS_A2 = """
/* L1 · summary pane: the rows are never squeezed or half-covered — the button block gives way (and scrolls) instead */
.st-key-rfo_side{max-height:max(15rem,calc(100vh - var(--rfo-chrome-h,14.1rem) - 5.8rem))!important}
.st-key-rfo_side>[data-testid="stElementContainer"]{flex:0 0 auto!important;min-height:0!important;max-height:11.5rem!important;overflow-y:auto!important}
.st-key-rfo_side>[data-testid="stLayoutWrapper"]{flex:0 1 auto!important;min-height:2.7rem!important;overflow-y:auto!important;overflow-x:hidden!important;scrollbar-width:thin}
.st-key-rfo_side_btns{flex-direction:row!important;flex-wrap:wrap!important;align-items:center!important;padding:.3rem .8rem .35rem!important;gap:.25rem .4rem!important}
.st-key-rfo_side_btns>*{flex:1 1 100%!important;width:100%!important;min-width:0!important}
.st-key-rfo_side_btns>.st-key-rfo_prev,.st-key-rfo_side_btns>.st-key-rfo_back{flex:1 1 auto!important;width:auto!important}
.st-key-rfo_side_btns>.st-key-rfo_prev button,.st-key-rfo_side_btns>.st-key-rfo_back button{width:auto!important;min-height:1.5rem!important}
.st-key-rfo_side_btns>.st-key-rfo_prev{flex:0 0 auto!important}
.st-key-rfo_side_btns>.st-key-rfo_back>div,.st-key-rfo_side_btns>.st-key-rfo_back{display:flex!important;justify-content:flex-end!important}
.st-key-rfo_side_btns>.st-key-rfo_prev:only-of-type~.st-key-rfo_back{justify-content:flex-end!important}
.st-key-rfo_side_btns button{min-height:1.9rem!important}
.st-key-rfo_side_btns [data-testid="stHorizontalBlock"]{gap:.25rem!important}
/* L2 · the last controls of the sheet and of the pane can always be scrolled clear of the two fixed bottom bars */
§ [data-testid="stMainBlockContainer"],§ .block-container{padding-bottom:8rem!important}
[data-testid="stMain"]{scroll-padding-bottom:5.5rem}
/* L3 · the host's fixed "Manage app" button (bottom right): sheet tabs end before it and scroll inside the rest */
.st-key-rfo_sheets{padding-right:.6rem!important;border-right:150px solid var(--rfo-chrome)!important;box-sizing:border-box!important;scrollbar-width:thin}
.st-key-rfo_dash{padding-bottom:1.5rem!important}
/* L6 · 1.2 sessions table: a little more room so all 11 headers show in full */
.st-key-rfo_p12_0 [data-testid="stElementContainer"]:has(>[data-testid="stDataFrame"]),.st-key-rfo_p12_0 [data-testid="stElementContainer"]:has(>div>[data-testid="stDataFrame"]){margin-left:-.7rem!important;margin-right:-.7rem!important;width:calc(100% + 1.4rem)!important;max-width:none!important}
/* N1 · session-restart note on the Dashboard */
.st-key-rfo_resume_box{align-items:center!important;gap:.6rem!important;background:var(--rfo-gold-soft);border:1px solid var(--rfo-gold-line);border-radius:8px;padding:.45rem .8rem!important;flex-wrap:wrap!important}
.st-key-rfo_resume_box [data-testid="stElementContainer"]{width:auto!important;flex:0 1 auto!important}
.st-key-rfo_resume_box p{margin:0!important;font-size:.9rem}
.st-key-rfo_resume_box button{min-height:1.9rem!important;padding:.1rem .7rem!important}
""".replace("§", _M)

# N1 · while a page change is loading, the old page's sheet tabs cannot be clicked either
_VEIL8_EXTRA = """
§ .st-key-rfo_sheets [data-stale="true"]{pointer-events:none!important}
""".replace("§", _M)

# L5 · pane buttons that change the page only at the END of their own run ("Save and go to next step", "Next: Stage N"):
# the sheet body is covered for that run. It always comes back by itself: nav_seen() clears it at the end of the run,
# the next run does not write it, and the animation ends it after 20 s even if neither happens.
_VEIL8_HARD = """
@keyframes rfo8hide{from{visibility:hidden}to{visibility:visible}}
@keyframes rfo8lab{from{max-height:3rem;padding:.9rem 1.1rem;opacity:1}to{max-height:0;padding:0 1.1rem;opacity:0}}
§ .st-key-rfo_canvas_b{animation:rfo8hide 20s steps(1,end) 1 both}
§ .st-key-rfo_canvas::before{content:"%s";display:block;overflow:hidden;font-size:.95rem;color:var(--rfo-muted);animation:rfo8lab 20s steps(1,end) 1 both}
""".replace("§", _M)

_NAV_SIG = "_rfo_seen_sig"      # (page, s2_open, s3_open) of the last run that finished drawing
_NAV_LAST = "_rfo_last_page"    # last valid page — a plain key, never a widget key
_NAV_URL = "rfo"                # query parameter that names the open page (read only when a NEW session starts)
_STYLE_ONLY = ('[data-testid="stElementContainer"]:has([data-testid="stMarkdownContainer"]>style:only-child)'
               '{display:none!important}')


def _nav_sig():
    ss = st.session_state
    return (ss.get("page"), ss.get("s2_open"), ss.get("s3_open"))


def nav_flag_hard() -> None:
    """on_click of a pane button whose own code changes the page at the end of
    the run (the owner's function is untouched): cover the sheet now."""
    nav_flag()
    st.session_state["_rfo_nav_hard"] = True


def nav_veil() -> None:
    """office8: call once per run, first thing. Writes exactly one element.
    The veil is raised when a navigation callback flagged it OR when the page
    / open sub-step differs from the last run that finished drawing — so every
    page change is covered, whichever button made it. Flags are consumed here,
    once; an ordinary rerun writes an empty style, which clears the veil."""
    ss = st.session_state
    if "_rfo_resume" not in ss:                 # once per session: where the browser says we were
        try:
            ss["_rfo_resume"] = str(st.query_params.get(_NAV_URL, "") or "")
        except Exception:
            ss["_rfo_resume"] = ""
    flagged = bool(ss.pop("_rfo_nav", False))
    hard = bool(ss.pop("_rfo_nav_hard", False))
    seen = ss.get(_NAV_SIG)
    moved = seen is not None and tuple(seen) != _nav_sig()
    label = L("Opening…", "ဖွင့်နေသည်…")
    css = _STYLE_ONLY
    if not ss.get("_rfo_ran26"):                # office26 (N5): first run of a session — an "Opening…" card
        ss["_rfo_ran26"] = True                 # until the run has finished drawing (same single style element)
        css += _SPLASH26 % ("ResearchFlow Master — " + label)
    if flagged or hard or moved:
        css += (_VEIL_CSS % label) + _VEIL8_EXTRA
    hard = hard and not moved
    if hard:
        css += _VEIL8_HARD % label
    ph = st.empty()
    ph.markdown("<style>" + css + "</style>", unsafe_allow_html=True)
    ss["_rfo_veil_hard"] = hard
    if hard:
        try:
            ss["_rfo_veil_ph"] = ph
        except Exception:
            pass


def nav_last(default="Dashboard"):
    """Page for a session_state without "page": the last valid page when one is known."""
    return st.session_state.get(_NAV_LAST) or default


def nav_guard(page, valid, default="Dashboard"):
    """A page the app can draw: `page` when valid, else the last valid page, else default."""
    if page in valid:
        return page
    last = st.session_state.get(_NAV_LAST)
    return last if last in valid else default


def nav_seen(valid=None, sub=None) -> None:
    """Call once at the very end of a run that drew the page: remembers what
    was drawn (veil rule), the last valid page, and — in the URL — the open
    sub-step id (`sub`, e.g. "2.2") or else the page name; lifts the
    pane-button veil when the page did not change after all."""
    ss = st.session_state
    ss[_NAV_SIG] = _nav_sig()
    page = ss.get("page")
    ok = bool(page) and (valid is None or page in valid)
    if ok:
        ss[_NAV_LAST] = page
    if ss.pop("_rfo_veil_hard", False):
        ph = ss.pop("_rfo_veil_ph", None)
        if ph is not None:
            try:
                ph.markdown("<style>" + _STYLE_ONLY + "</style>", unsafe_allow_html=True)
            except Exception:
                pass
    else:
        ss.pop("_rfo_veil_ph", None)
    if ok and page != "Dashboard":
        ss["_rfo_resume"] = ""                  # the note is for a fresh session's Dashboard only
    try:
        qp = st.query_params
        if ok and page != "Dashboard":
            mark = str(sub) if sub in SUBSTEP_IDS else str(page)
            if qp.get(_NAV_URL) != mark:
                qp[_NAV_URL] = mark
        elif _NAV_URL in qp and not ss.get("_rfo_resume"):
            del qp[_NAV_URL]
    except Exception:
        pass


def _resume_go(on_open, page) -> None:
    st.session_state["_rfo_resume"] = ""
    if on_open:
        on_open(page)


def nav_resume_note(valid, on_open, label=None, key: str = "rfo_resume") -> None:  # noqa: D401
    """Dashboard only. A NEW session (page reloaded, connection lost, app
    restarted) cannot keep the open page — code cannot prevent that. When the
    address still names the page that was open, say so and offer one click
    back. Nothing is opened automatically. The address holds a sub-step id
    ("2.2") or a page name; on_open(value) and label(value) get that value."""
    ss = st.session_state
    page = ss.get("_rfo_resume")
    if not page or page == "Dashboard" or ss.get("page") != "Dashboard" or not (page in SUBSTEP_IDS or page in valid):
        return
    name = str(label(page)) if label else str(page)
    with st.container(key="rfo_resume_box", horizontal=True):
        st.markdown(L("The session restarted (page reloaded or app restarted). You were on: **%s**",
                      "Session အသစ် ပြန်စသွားတယ် (စာမျက်နှာ reload သို့မဟုတ် app restart)။ အရင်က ဖွင့်ထားတာ: **%s**") % name)
        st.button(L("Reopen", "ပြန်ဖွင့်") + " " + name, key=key + "_go", type="primary", on_click=_resume_go, args=(on_open, page))
        st.button(L("Stay here", "ဒီမှာပဲနေမယ်"), key=key + "_no", on_click=_resume_go, args=(None, page))


def _click8(cb, args) -> None:
    """Every sheet-tab / ribbon click: an older top-tab click that an
    interrupted run never finished must not override this one (the flag is
    dropped here, once), then the button's own callback runs."""
    st.session_state.pop("_rf_clicked", None)
    if cb:
        cb(*tuple(args or ()))


def _h8(*parts) -> str:
    import hashlib
    return hashlib.md5("|".join(repr(p) for p in parts).encode("utf-8")).hexdigest()[:6]


def sheet_tabs(sheets, key: str = "rfo_sheets") -> None:
    """office8: same bar. Each tab's key now carries its own label + target, so
    the 3rd tab of one page and the 3rd tab of another are different buttons
    (a click can never run another page's tab), and every click goes through
    _click8."""
    sheets = [s for s in (sheets or []) if s]
    if not sheets:
        return
    with st.container(key="rfo_sheets", horizontal=True):
        for i, s in enumerate(sheets):
            label, on = s[0], bool(s[1])
            cb = s[2] if len(s) > 2 else None
            args = tuple(s[3]) if len(s) > 3 and s[3] is not None else ()
            st.button(str(label), key=("rfo_sheeton_" if on else "rfo_sheet_") + str(i) + "_" + _h8(label, args),
                      on_click=_click8 if cb else None, args=(cb, args) if cb else None)


_shell_ribbon_pre8 = shell_ribbon


def shell_ribbon(groups, key: str = "rfo_rib") -> None:
    """office8: same ribbon (drawn by the definition above); every tool click
    goes through _click8, and a tool whose target changes from page to page
    ("Next step", "Continue") is a different button on each page."""
    out = []
    for g in groups or []:
        tools = []
        for t in (g.get("tools") or []):
            if not t.get("on_click"):
                continue
            t2 = dict(t)
            args = tuple(t.get("args") or ())
            if t.get("go"):
                t2["id"] = str(t["id"]) + "_" + _h8(args)
            t2["on_click"], t2["args"] = _click8, (t["on_click"], args)
            tools.append(t2)
        out.append(dict(g, tools=tools))
    _shell_ribbon_pre8(out, key)



# ============================ office8 · lane B ============================
# 3.3 Coding · "Personas" sheet: a READ-ONLY view of what is already saved —
# the coded quotes (notes/coded_quotes.json) and the project's codebook
# (codes + their persona dimension). Counting is plain Python. No AI call,
# nothing is written, no file is read here: the app passes plain data in.
#
# Saved quote row (app.py _coded_quotes_clean): id, quote, speaker, source,
# analysis_file, finding, section, codes[<=3 code ids], rating, note.
# There is NO group/segment field and NO timestamp in that row today.
_PV_SEGMENT_KEYS = ("group", "segment", "department")   # shown only if a saved row really carries one
_PV_NO_DIM = ""                                          # dimension id of a code that has no (known) dimension


def _pv_txt(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def _pv_rows(rows) -> list:
    """Only well-formed saved rows that carry at least one code (a row with
    only a rating or a note is not a coded quote)."""
    out = []
    for r in rows if isinstance(rows, (list, tuple)) else []:
        if not isinstance(r, dict):
            continue
        codes = r.get("codes")
        codes = [_pv_txt(c) for c in codes if _pv_txt(c)] if isinstance(codes, (list, tuple)) else []
        codes = list(dict.fromkeys(codes))
        if codes:
            out.append(dict(r, codes=codes))
    return out


def persona_split_fields(rows) -> list:
    """Pure. The split choices that really exist in the saved rows:
    [(key, label_en, label_mm, is_segment)]. "source" (transcript) and
    "speaker" are the two fields the Quotes sheet saves; a group/segment
    key is listed only when at least one saved row has a value for it."""
    rows = _pv_rows(rows)
    out = []
    if any(_pv_txt(r.get("source")) for r in rows):
        out.append(("source", "Transcript", "Transcript", False))
    if any(_pv_txt(r.get("speaker")) for r in rows):
        out.append(("speaker", "Speaker (within a transcript)", "Speaker (transcript တစ်ခုအတွင်း)", False))
    for k in _PV_SEGMENT_KEYS:
        if any(_pv_txt(r.get(k)) for r in rows):
            out.append((k, k.capitalize(), k.capitalize(), True))
    if not out and rows:
        out.append(("source", "Transcript", "Transcript", False))
    return out


def _pv_group_key(r, split):
    src = _pv_txt(r.get("source"))
    if split == "speaker":
        # "Speaker 1" of one transcript is not "Speaker 1" of another: the key is transcript + speaker
        return (src, _pv_txt(r.get("speaker")))
    return (_pv_txt(r.get(split)),)


def persona_counts(rows, codebook, split: str = "source") -> dict:
    """Pure. Count saved coded quotes per split value -> dimension -> code.

    rows:     the "quotes" list of notes/coded_quotes.json.
    codebook: the project's codebook dict ({"dimensions": [...], "codes":
              [{"id", "dimension", "name_en", "name_mm"}, ...]}).
    Returns {"split", "n_quotes", "n_sources", "n_speakers", "n_not_coded",
             "dimensions": [(dim id, name_en, name_mm)],          # codebook order, "" = no dimension (last)
             "codes": {code id: (dim id, name_en, name_mm, known)},
             "groups": [{"key", "n_quotes", "n_sources", "n_speakers",
                         "matrix": [(dim id, code id, count)],    # codebook order
                         "dim_quotes": {dim id: distinct quotes},
                         "quotes": [row, ...]}]}                   # sorted by key
    A quote with two codes counts once under each code; n_quotes is always
    the number of distinct coded quotes (the base). Bad input -> all zero."""
    cb = codebook if isinstance(codebook, dict) else {}
    dims = [(str(d.get("id")), str(d.get("name_en") or d.get("id")), str(d.get("name_mm") or d.get("name_en") or d.get("id")))
            for d in (cb.get("dimensions") if isinstance(cb.get("dimensions"), list) else [])
            if isinstance(d, dict) and _pv_txt(d.get("id"))]
    dim_ids = [d[0] for d in dims]
    codes, order = {}, {}
    for c in (cb.get("codes") if isinstance(cb.get("codes"), list) else []):
        if not isinstance(c, dict) or not _pv_txt(c.get("id")):
            continue
        cid = _pv_txt(c.get("id"))
        dim = _pv_txt(c.get("dimension"))
        name = _pv_txt(c.get("name_en")) or cid
        codes[cid] = (dim if dim in dim_ids else _PV_NO_DIM, name, _pv_txt(c.get("name_mm")) or name, True)
        order.setdefault(cid, len(order))
    all_rows = rows if isinstance(rows, (list, tuple)) else []
    good = _pv_rows(all_rows)
    for r in good:                       # a code id that is no longer in the codebook: shown by its id, no dimension
        for cid in r["codes"]:
            if cid not in codes:
                codes[cid] = (_PV_NO_DIM, cid, cid, False)
                order.setdefault(cid, len(order))
    dim_rank = {d: i for i, d in enumerate(dim_ids)}
    dim_rank[_PV_NO_DIM] = len(dim_ids)

    def _base(rs):
        srcs = {_pv_txt(r.get("source")) for r in rs}
        spk = {(_pv_txt(r.get("source")), _pv_txt(r.get("speaker"))) for r in rs if _pv_txt(r.get("speaker"))}
        return len(rs), len(srcs), len(spk)

    buckets = {}
    for r in good:
        buckets.setdefault(_pv_group_key(r, split), []).append(r)
    groups = []
    for key in sorted(buckets, key=lambda k: tuple(_pv_natural(x) for x in k)):
        rs = buckets[key]
        n = {}
        dq = {}
        for r in rs:
            for cid in r["codes"]:
                n[cid] = n.get(cid, 0) + 1
            for dim in {codes[cid][0] for cid in r["codes"]}:
                dq[dim] = dq.get(dim, 0) + 1
        matrix = sorted(((codes[cid][0], cid, k) for cid, k in n.items()),
                        key=lambda m: (dim_rank.get(m[0], 99), order.get(m[1], 9999)))
        nq, ns, nsp = _base(rs)
        groups.append({"key": key, "n_quotes": nq, "n_sources": ns, "n_speakers": nsp,
                       "matrix": matrix, "dim_quotes": dq, "quotes": rs})
    nq, ns, nsp = _base(good)
    used_dims = {codes[cid][0] for r in good for cid in r["codes"]}
    out_dims = list(dims) + ([(_PV_NO_DIM, "No dimension", "Dimension မရှိ")] if _PV_NO_DIM in used_dims else [])
    return {"split": split, "n_quotes": nq, "n_sources": ns, "n_speakers": nsp,
            "n_not_coded": sum(1 for r in all_rows if isinstance(r, dict)) - len(good),
            "dimensions": out_dims, "codes": codes, "groups": groups}


def _pv_natural(s):
    """Sort key: 'Speaker 10' after 'Speaker 2'."""
    return [(0, int(p), "") if p.isdigit() else (1, 0, p.lower()) for p in re.split(r"(\d+)", str(s)) if p != ""]


def _pv_group_label(key, split, L=L) -> str:
    if split == "speaker":
        return (key[1] or L("(no speaker)", "(speaker မပါ)")) + " · " + (key[0] or L("(no transcript)", "(transcript မပါ)"))
    return key[0] or (L("(no transcript)", "(transcript မပါ)") if split == "source" else L("(blank)", "(အလွတ်)"))


def _pv_source(r, L=L) -> str:
    """Where a quote comes from: transcript · speaker (· time, only when the saved row has one)."""
    parts = [_pv_txt(r.get("source")) or L("(no transcript)", "(transcript မပါ)"),
             _pv_txt(r.get("speaker")) or L("(no speaker)", "(speaker မပါ)")]
    t = _pv_txt(r.get("time") or r.get("timestamp"))
    if t:
        parts.append(t)
    return " · ".join(parts)


def _pv_base_text(nq, ns, nsp, L=L) -> str:
    # office31: a speaker number starts again in every transcript piece, so this is a count of LABELS, not people.
    return L(f"n = {nq} coded quote(s) · {ns} transcript(s) · {nsp} speaker label(s) (a label is per transcript — not a count of people)",
             f"n = code တပ်ပြီး quote {nq} ခု · transcript {ns} ခု · speaker အမှတ် {nsp} ခု (အမှတ်က transcript တစ်ခုချင်းအတွက်ပါ — လူအရေအတွက် မဟုတ်ပါ)")


def _pv_table(head, body_rows, cls="") -> None:
    st.markdown('<div class="rfo-grid-wrap"><table class="rfo-grid wrap rfo-pv ' + cls + '"><thead><tr>'
                + "".join("<th" + (' class="num"' if num else "") + ">" + _esc(h) + "</th>" for h, num in head)
                + "</tr></thead><tbody>" + "".join(body_rows) + "</tbody></table></div>", unsafe_allow_html=True)


def _employee_types_section(frame, rows, codebook, L) -> bool:
    """office41. Draw rf_persona.render_employee_types() on the Personas sheet, using the calling module's
    own helpers for the project's notes store (app.py is not changed). If the helpers are not there the
    section is left out and the sheet shows what it showed before. Streamlit's own rerun/stop signals pass through."""
    try:
        g = frame.f_globals or {}
        rfp_mod, store_fn = g.get("rfp") or sys.modules.get("rf_persona"), g.get("_rfp_store")
        if rfp_mod is None or not callable(store_fn) or not hasattr(rfp_mod, "render_employee_types"):
            return False
        pieces_fn = g.get("_rfp_pieces")
        pieces = pieces_fn() if callable(pieces_fn) else None
        store = store_fn()
    except Exception:
        return False
    try:
        rfp_mod.render_employee_types(store, L, rows, codebook, pieces=pieces)
        st.markdown("---")
        return True
    except Exception as e:
        if type(e).__name__ in ("RerunException", "StopException") or "streamlit" in (type(e).__module__ or ""):
            raise
        st.warning(L("The employee-types section could not be shown (%s). Nothing was changed; the counts below still work." % type(e).__name__,
                     "ဝန်ထမ်းအမျိုးအစား အပိုင်းကို မပြနိုင်ဘူး (%s)။ ဘာမှ မပြောင်းထားဘူး; အောက်က အရေအတွက်တွေ ဆက်သုံးလို့ရတယ်။" % type(e).__name__))
        return False


def render_persona_view(rows, codebook, L=L, key: str = "rfo_pv", corrupt: bool = False,
                        codebook_corrupt: bool = False, quotes_tab: str | None = None) -> dict:
    """The "Personas" sheet of 3.3 Coding. READ-ONLY: draws counts and the
    quotes behind them from the data passed in; writes nothing, calls nothing.

    rows / codebook: see persona_counts(). corrupt: the saved coding file
    exists but could not be read. Returns the persona_counts() result."""
    quotes_tab = quotes_tab or L("Quotes", "Quote များ")
    # office41: employee types worked out from the findings come first (rf_persona.py); the read-only counts stay below.
    if not corrupt:
        _employee_types_section(sys._getframe(1), rows, codebook, L)
    st.subheader(L("Counts behind the types — what the coded quotes say, by group", "အမျိုးအစားတွေနောက်က အရေအတွက် — code တပ်ပြီး quote တွေက အုပ်စုအလိုက် ဘာပြောလဲ"))
    st.caption(L("Read-only. Built only from the saved coded quotes (notes/coded_quotes.json) and this project's codebook. "
                 "Counted in the app, not by AI. Nothing is saved or changed here.",
                 "ကြည့်ရန်သာ။ သိမ်းပြီးသား code တပ် quote တွေ (notes/coded_quotes.json) နဲ့ ဒီ project ရဲ့ codebook ကနေပဲ တည်ဆောက်ထားတယ်။ "
                 "AI မဟုတ်ဘဲ app က ရေတွက်တာ။ ဒီမှာ ဘာမှ မသိမ်း၊ မပြင်ဘူး။"))
    if corrupt:
        st.warning(L("The saved coding file could not be read, so no coded quotes can be shown. The file was not changed.",
                     "သိမ်းထားတဲ့ coding ဖိုင်ကို ဖတ်မရလို့ code တပ် quote တွေ မပြနိုင်ဘူး။ ဖိုင်ကို မပြင်ထားဘူး။"))
    if codebook_corrupt:
        st.warning(L("The saved codebook could not be read — the default codebook is used for code names and dimensions.",
                     "သိမ်းထားတဲ့ codebook ကို ဖတ်မရဘူး — code နာမည်နဲ့ dimension အတွက် default codebook ကို သုံးထားတယ်။"))
    fields = persona_split_fields(rows)
    if not fields:
        st.info(L(f"No coded quotes saved yet. Open the “{quotes_tab}” sheet (bottom tabs), attach codes to quotes and press “Save codes” — they will be counted here.",
                  f"Code တပ်ပြီး သိမ်းထားတဲ့ quote မရှိသေးဘူး။ အောက်ခြေက “{quotes_tab}” sheet ကိုဖွင့်၊ quote တွေကို code တပ်ပြီး “Code တွေ သိမ်းမယ်” နှိပ်ပါ — ဒီမှာ ရေတွက်ပြမယ်။"))
        return persona_counts([], codebook)
    has_segment = any(f[3] for f in fields)
    if not has_segment:
        st.markdown('<div class="rfo-pv-note">' + _esc(L(
            "Split is by transcript and by speaker only — the saved data has no group/segment field yet "
            "(no department, role level or persona segment). Nothing is guessed: a transcript is treated as one group only because it is one file.",
            "Transcript အလိုက်နဲ့ speaker အလိုက်ပဲ ခွဲပြနိုင်တယ် — သိမ်းထားတဲ့ ဒေတာမှာ အုပ်စု/segment အကွက် မရှိသေးဘူး "
            "(ဌာန၊ ရာထူးအဆင့်၊ persona segment မပါ)။ ဘာမှ မခန့်မှန်းထားဘူး: transcript တစ်ခုကို ဖိုင်တစ်ခုဖြစ်လို့သာ အုပ်စုတစ်ခုအဖြစ် ပြထားတာ။")) + "</div>",
            unsafe_allow_html=True)
    keys = [f[0] for f in fields]
    labels = {f[0]: L(f[1], f[2]) for f in fields}
    split = st.radio(L("Split by", "ဘာအလိုက် ခွဲမလဲ"), keys, format_func=lambda k: labels[k], horizontal=True, key=key + "_split")
    res = persona_counts(rows, codebook, split if split in keys else keys[0])
    split = res["split"]
    codes = res["codes"]
    dim_name = {d[0]: L(d[1], d[2]) for d in res["dimensions"]}
    dim_name.setdefault(_PV_NO_DIM, L("No dimension", "Dimension မရှိ"))

    def code_name(cid):
        c = codes[cid]
        return L(c[1], c[2]) + ("" if c[3] else " " + L("(not in the codebook)", "(codebook ထဲ မရှိတော့)"))

    st.markdown('<div class="rfo-pv-base"><b>' + _esc(L("Base", "အခြေခံ")) + "</b> " + _esc(_pv_base_text(res["n_quotes"], res["n_sources"], res["n_speakers"], L))
                + " — " + _esc(L("a quote with two codes is counted once under each code, so code counts can add up to more than n.",
                                 "code နှစ်ခုတပ်ထားတဲ့ quote ကို code တစ်ခုစီအောက်မှာ တစ်ခါစီ ရေတယ်၊ ဒါကြောင့် code အရေအတွက် ပေါင်းလဒ်က n ထက် များနိုင်တယ်။"))
                + ((" " + _esc(L(f"{res['n_not_coded']} saved row(s) have only a rating or a note and are not counted.",
                                 f"သိမ်းထားတဲ့ {res['n_not_coded']} ကြောင်းမှာ rating သို့မဟုတ် မှတ်စုပဲ ရှိလို့ မရေတွက်ဘူး။"))) if res["n_not_coded"] else "")
                + "</div>", unsafe_allow_html=True)
    groups = res["groups"]

    # --- side by side (only when it fits: 2–6 groups) ---
    if 2 <= len(groups) <= 6:
        box = _panel(key + "_x", L("Side by side", "ယှဉ်ကြည့်ရန်"),
                     L("number of coded quotes per code; n under each name is that group's base",
                       "code တစ်ခုစီအတွက် code တပ် quote အရေအတွက်; နာမည်အောက်က n က အဲဒီအုပ်စုရဲ့ အခြေခံ"))
        with box:
            cells = {}
            for gi, g in enumerate(groups):
                for dim, cid, k in g["matrix"]:
                    cells.setdefault((dim, cid), {})[gi] = k
            order = []
            for g in groups:
                for dim, cid, _k in g["matrix"]:
                    if (dim, cid) not in order:
                        order.append((dim, cid))
            rank = {d[0]: i for i, d in enumerate(res["dimensions"])}
            pos = {cid: i for i, cid in enumerate(codes)}
            order.sort(key=lambda m: (rank.get(m[0], 99), pos.get(m[1], 9999)))
            body, last = [], None
            for dim, cid in order:
                span = sum(1 for d, _c in order if d == dim)
                tr = "<tr>"
                if dim != last:
                    tr += '<td class="dim" rowspan="%d">%s</td>' % (span, _esc(dim_name.get(dim, dim)))
                    last = dim
                tr += "<td>" + _esc(code_name(cid)) + "</td>"
                for gi in range(len(groups)):
                    k = cells[(dim, cid)].get(gi, 0)
                    tr += '<td class="num' + ("" if k else " zero") + '">' + str(k) + "</td>"
                body.append(tr + "</tr>")
            head = [(L("Dimension", "Dimension"), False), (L("Code", "Code"), False)] + [
                (_pv_group_label(g["key"], split, L) + "  (n=" + str(g["n_quotes"]) + ")", True) for g in groups]
            _pv_table(head, body, "x")

    # --- one panel per split value: matrix, then the quotes with their source ---
    open_quotes = res["n_quotes"] <= 60
    for gi, g in enumerate(groups):
        box = _panel(key + "_g%d" % gi, _pv_group_label(g["key"], split, L), _pv_base_text(g["n_quotes"], g["n_sources"], g["n_speakers"], L))
        with box:
            body, last = [], None
            for dim, cid, k in g["matrix"]:
                span = sum(1 for d, _c, _k in g["matrix"] if d == dim)
                tr = "<tr>"
                if dim != last:
                    tr += ('<td class="dim" rowspan="%d">%s<small>%s</small></td>'
                           % (span, _esc(dim_name.get(dim, dim)),
                              _esc(L(f"{g['dim_quotes'].get(dim, 0)} of {g['n_quotes']} quotes",
                                     f"quote {g['n_quotes']} ခုအနက် {g['dim_quotes'].get(dim, 0)} ခု"))))
                    last = dim
                body.append(tr + "<td>" + _esc(code_name(cid)) + '</td><td class="num">' + str(k) + "</td></tr>")
            _pv_table([(L("Dimension", "Dimension"), False), (L("Code", "Code"), False),
                       (L(f"Coded quotes (n = {g['n_quotes']})", f"Code တပ် quote (n = {g['n_quotes']})"), True)], body, "m")
            with st.expander(L(f"Quotes behind these counts ({g['n_quotes']})", f"ဒီအရေအတွက်တွေရဲ့ နောက်ကွယ်က quote များ ({g['n_quotes']})"),
                             expanded=open_quotes):
                qbody = []
                for qi, r in enumerate(g["quotes"], 1):
                    qbody.append('<tr><td class="rn">' + str(qi) + "</td><td>“" + _esc(_pv_txt(r.get("quote"))) + "”</td><td>"
                                 + "<br>".join(_esc(code_name(cid)) for cid in r["codes"]) + "</td><td>" + _esc(_pv_source(r, L)) + "</td></tr>")
                _pv_table([("#", False), (L("Quote", "Quote"), False), (L("Code", "Code"), False),
                           (L("Source (transcript · speaker)", "ရင်းမြစ် (transcript · speaker)"), False)], qbody, "q")
    return res


_SHELL8_CSS_B = """
/* office8 · lane B · Personas sheet (3.3) */
.rfo-pv-note{border:1px solid var(--rfo-line);border-left:4px solid var(--rfo-gold,#d4af37);background:var(--rfo-band);color:var(--rfo-text);padding:.55rem .8rem;border-radius:6px;font-size:.9rem;margin:.1rem 0 .5rem}
.rfo-pv-base{font-size:.86rem;color:var(--rfo-muted);margin:.1rem 0 .6rem}
.rfo-pv-base b{color:var(--rfo-text)}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv th.num,§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv td.num{text-align:right!important;white-space:nowrap}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv td.num{font-weight:700;font-variant-numeric:tabular-nums}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv td.num.zero{font-weight:400;color:var(--rfo-muted)}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv td.dim{font-weight:700;background:var(--rfo-surface)!important;white-space:normal!important;min-width:9rem}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv td.dim small{display:block;font-weight:400;color:var(--rfo-muted);font-size:.78rem}
/* side-by-side: up to 6 group columns must fit the sheet at 1280px — fixed layout, long file names wrap */
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x{table-layout:fixed}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x th{white-space:normal!important;overflow-wrap:anywhere;font-size:.78rem;padding:.45rem .5rem!important}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x th:nth-child(1){width:9.5rem}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x th:nth-child(2){width:11.5rem}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x td{overflow-wrap:anywhere}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.x td.dim{min-width:0}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.q td:nth-child(2){min-width:16rem}
§ [data-testid="stMarkdownContainer"] table.rfo-grid.rfo-pv.q td:nth-child(4){white-space:nowrap}
""".replace("§", _M)


# ============================ office9 · look fixes ============================
# After the live check of v4.18-office8 (2026-12-09 16:10–16:17). CSS only: no data function, no saved file,
# no AI call, no new widget, no change to any button's behaviour or label.
# P1 · Summary pane: its last row ("← Back" / "← Back to Dashboard") was cut on 2.1/2.2/2.3/3.1 in a short window.
#      Cause: (a) the pane's height had a floor of 15rem, so in a window under ~560px it was pushed behind the
#      sheet-tab bar; (b) five stacked buttons + three rows need more height than a ~550–600px window leaves.
#      Fix: no forcing floor; tighter header/rows/buttons; in a short window "Save only" shares a line with
#      "Next: Stage N" and the two Back links always share one line; if it still cannot fit, the ROWS scroll
#      inside the pane and the buttons stay whole.
# P2 · Status bar: the storage + version text now sits next to the left text, far from the host's fixed
#      "Manage app" button (bottom right), and the bar keeps a wide clear zone there.
_SHELL9_CSS = """
/* P1-a · the pane always ends above the two fixed bottom bars (no floor that forces it under them) */
.st-key-rfo_side{max-height:max(8.5rem,calc(100vh - var(--rfo-chrome-h,14.1rem) - 5.9rem))!important}
/* P1-b · when height is short the rows give way first (they scroll inside); the buttons keep their size */
.st-key-rfo_side>[data-testid="stElementContainer"]{flex:0 1000 auto!important;min-height:4.6rem!important;max-height:none!important;overflow-y:auto!important;scrollbar-width:thin}
.st-key-rfo_side>[data-testid="stLayoutWrapper"]{flex:0 1 auto!important;min-height:2.4rem!important}
/* P1-c · a little tighter everywhere */
.rfo-side-h{padding:.24rem .9rem!important;font-size:.88rem!important}
.rfo-side-b{padding:.15rem .9rem .05rem!important}
.rfo-sum-row{padding:.14rem 0!important;font-size:.82rem!important;line-height:1.3!important}
.st-key-rfo_side_btns{padding:.28rem .8rem .3rem!important;gap:.22rem .35rem!important}
.st-key-rfo_side_btns button{min-height:1.75rem!important;padding:.1rem .5rem!important}
.st-key-rfo_side_btns button p{font-size:.84rem!important;line-height:1.25!important}
/* P1-d · the two Back links always fit on one line (also in Burmese) */
.st-key-rfo_side_btns>.st-key-rfo_prev,.st-key-rfo_side_btns>.st-key-rfo_back{flex:0 1 auto!important;min-width:0!important}
.st-key-rfo_side_btns>.st-key-rfo_back{flex:1 1 auto!important}
.st-key-rfo_side_btns>.st-key-rfo_prev button,.st-key-rfo_side_btns>.st-key-rfo_back button{min-height:1.35rem!important;padding:0 .1rem!important;max-width:100%!important}
.st-key-rfo_side_btns>.st-key-rfo_prev button p,.st-key-rfo_side_btns>.st-key-rfo_back button p{font-size:.78rem!important;white-space:nowrap!important;overflow:hidden;text-overflow:ellipsis}
/* P1-e · short window (under 640px high, e.g. a laptop at 150% scale): "Save only" and "Next: Stage N" share one line */
@media (min-width:901px) and (max-height:640px){
.rfo-sum-row{padding:.08rem 0!important;font-size:.79rem!important}
.rfo-side-h{padding:.18rem .9rem!important}
.st-key-rfo_side_btns>[data-testid="stLayoutWrapper"]:has(>[class*="st-key-rf_s2_nav"]),.st-key-rfo_side_btns>[data-testid="stLayoutWrapper"]:has(>[class*="st-key-rf_s3_nav"]),
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"],.st-key-rfo_side_btns [class*="st-key-rf_s3_nav"],
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"]>[data-testid="stLayoutWrapper"],.st-key-rfo_side_btns [class*="st-key-rf_s3_nav"]>[data-testid="stLayoutWrapper"],
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"] [data-testid="stHorizontalBlock"],.st-key-rfo_side_btns [class*="st-key-rf_s3_nav"] [data-testid="stHorizontalBlock"],
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"] [data-testid="stColumn"],.st-key-rfo_side_btns [class*="st-key-rf_s3_nav"] [data-testid="stColumn"],
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"] [data-testid="stColumn"]>[data-testid="stVerticalBlock"],.st-key-rfo_side_btns [class*="st-key-rf_s3_nav"] [data-testid="stColumn"]>[data-testid="stVerticalBlock"]{display:contents!important}
.st-key-rfo_side_btns [class*="st-key-rf_s2_next"],.st-key-rfo_side_btns [class*="st-key-rf_s3_next"]{flex:1 1 100%!important;width:100%!important;min-width:0!important}
.st-key-rfo_side_btns [class*="st-key-rf_s2_save_only"]{flex:0 0 auto!important;width:auto!important;min-width:0!important}
.st-key-rfo_side_btns [class*="st-key-rf_s3_save_only"]{flex:1 1 100%!important;width:100%!important;min-width:0!important}
.st-key-rfo_side_btns [class*="st-key-rf_s2_save_only"] button p,.st-key-rfo_side_btns [class*="st-key-rf_s3_save_only"] button p{white-space:nowrap!important}
.st-key-rfo_side_btns>[class*="st-key-next_stage_"]{flex:1 1 8.5rem!important;width:auto!important;min-width:8.5rem!important}
.st-key-rfo_side_btns>[class*="st-key-next_stage_"] button{min-height:1.75rem!important;width:100%!important}
.st-key-rfo_side_btns [class*="st-key-rf_s2_nav"]~[class*="st-key-rfo_next"]{flex:1 1 100%!important}
}
@media (max-width:900px){.st-key-rfo_side{max-height:none!important}.st-key-rfo_side>[data-testid="stElementContainer"]{min-height:0!important;overflow:visible!important}}
/* P2 · status bar: both texts start from the left; nothing reaches the host's "Manage app" button */
.rfo-status{justify-content:flex-start!important;gap:0!important;padding-right:17rem!important;box-sizing:border-box!important}
.rfo-status>span{min-width:0;overflow:hidden;text-overflow:ellipsis}
.rfo-status>span:first-child{flex:0 1 auto}
.rfo-status>span:last-child{flex:0 2 auto}
.rfo-status>span+span{margin-left:1.1rem;padding-left:1.1rem;border-left:1px solid rgba(255,255,255,.35)}
@media (max-width:640px){.rfo-status{padding-right:9.5rem!important}.rfo-status>span+span{display:none}}
""".replace("§", _M)



# --- office13 ----------------------------------------------------------------------------------
# E1 · the end of every work page can be scrolled clear of the two fixed bottom bars (status bar + sheet tabs):
#      a margin under the work row (outside the white sheet, so nothing looks different) and a deeper
#      scroll-padding so a focused control near the end is brought above the bars.
# (office14: the margin under the work row is 1.5rem, not 5rem — 5rem left a large empty gap under short pages;
#  the pop-up rule is gone together with the pop-ups, which never showed on the live site.)
_SHELL13_CSS = """
.st-key-rfo_work{margin-bottom:1.5rem!important}
.st-key-rfo_dash{margin-bottom:3.5rem!important}
[data-testid="stMain"]{scroll-padding-bottom:7rem!important}
"""


# --- office14 ----------------------------------------------------------------------------------
# F1 · title bar: the logo picture sits where the "RF" letters were (same bar height).
# F2 · Summary pane: the "Next: Stage N · … →" button shows its whole label (wraps to a second line when the
#      pane is narrow) instead of ending in "…".
# F4 · room under the page: 8rem (office9) + 5rem (office13) left a large empty band under short pages. Now
#      3.5rem page padding + 1.5rem under the work row: the last line stops about 30px above the sheet-tab bar.
# F3 · sheet-tab bar: a tab changes its key when it becomes the active one, so for the length of one run the
#      previous run's copy stayed beside the new one ("Matrix" twice). A left-over tab is taken out of the bar
#      as soon as this run has drawn at least one tab.
_SHELL14_CSS = """
.rfo-title .rfo-badge.rfo-logo{width:1.75rem!important;height:1.75rem!important;flex:0 0 1.75rem!important;background:transparent!important;border-radius:50%!important;padding:0!important;overflow:hidden!important;box-shadow:0 0 0 1px rgba(212,175,55,.7)}
.rfo-title .rfo-badge.rfo-logo img{width:100%!important;height:100%!important;object-fit:contain!important;display:block!important;border-radius:50%!important}
.st-key-rfo_side_btns [class*="st-key-next_stage_"] button{height:auto!important;min-height:1.8rem!important;padding:.2rem .5rem!important}
.st-key-rfo_side_btns [class*="st-key-next_stage_"] button p,.st-key-rfo_side_btns [class*="st-key-next_stage_"] button div{white-space:normal!important;overflow:visible!important;text-overflow:clip!important;overflow-wrap:anywhere!important;line-height:1.25!important;height:auto!important;max-height:none!important}
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"],.stApp [data-testid="stMain"] .block-container{padding-bottom:3.5rem!important}
.st-key-rfo_sheets:has([data-testid="stElementContainer"]:not([data-stale="true"]) button) [data-testid="stElementContainer"][data-stale="true"]{display:none!important}
"""


# --- office15 ----------------------------------------------------------------------------------
# G1 · room under the page, measured on the real app (root font 14px): the white sheet ended 18px above the
#      sheet-tab bar, but 55px above the status bar on pages that have NO sheet tabs (1.1 Client Brief): the
#      page padding always kept room for both bars. Now the room is counted from the bars that are really
#      there: the status-bar element no longer takes a row of its own (it is fixed to the window anyway, its
#      empty row only added one more gap), 2.1rem under the work row, and page padding 3.5rem with sheet
#      tabs / 0.9rem without. The sheet ends about 12px above the topmost fixed bar in both cases.
# G2 · top tab row: a stage tab changes its key when it becomes the open one, so while the page loads the
#      previous run's copy stayed beside the new one ("3 Analysis + Report" twice) — the same left-over
#      pattern as the sheet tabs in office14. A left-over tab is taken out of the row as soon as this run has
#      drawn at least one tab.
_SHELL15_CSS = """
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"] [data-testid="stElementContainer"]:has(.rfo-status){position:absolute!important;height:0!important;min-height:0!important;margin:0!important}
.st-key-rfo_work{margin-bottom:2.1rem!important}
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"]:not(:has(.st-key-rfo_sheets button)),.stApp [data-testid="stMain"] .block-container:not(:has(.st-key-rfo_sheets button)){padding-bottom:.9rem!important}
.st-key-rfo_ntabs:has([data-testid="stElementContainer"]:not([data-stale="true"]) button) [data-testid="stElementContainer"][data-stale="true"]{display:none!important}
"""


# G3 · top tab row (owner, 2026-12-10): "Prompt Library" is not offered any more — a view-only list of the AI
#      prompts, no use to a researcher. "Profile" leaves the row too and opens from the round initials at the
#      right end of the title bar (one click). The row now holds Dashboard · the 3 stages · New project, left
#      aligned; the space after them is kept free for tabs to come. The page code in app.py stays as it is.
#      A session that is already on "Prompt Library" (or comes back to it through a saved address) is sent to
#      the first top tab (Dashboard) — no error, no bounce. "Profile" stays a normal page, only its door moved.
NAV_HIDDEN_PAGES = ("Prompt Library",)      # not reachable from the Office menu at all
NAV_USER_PAGES = ("Profile",)               # no tab; opened by the initials in the title bar
_render_top_nav_pre15 = render_top_nav
_shell_title_pre15 = shell_title

_SHELL15_USER_CSS = """
.st-key-rfo_chrome{position:relative!important}
.st-key-rfo_chrome:has(.st-key-rfo_userbtn) .rfo-title .rfo-user{visibility:hidden!important}
.st-key-rfo_chrome .st-key-rfo_userbtn{position:absolute!important;top:.42rem!important;right:.8rem!important;width:1.75rem!important;height:1.75rem!important;min-height:0!important;margin:0!important;padding:0!important;z-index:6!important;opacity:1!important}
.st-key-rfo_userbtn div{width:1.75rem!important;height:1.75rem!important;min-height:0!important}
.st-key-rfo_userbtn button{width:1.75rem!important;height:1.75rem!important;min-width:0!important;min-height:0!important;padding:0!important;margin:0!important;border-radius:50%!important;background:#fff!important;border:0!important;box-shadow:none!important;display:flex!important;align-items:center!important;justify-content:center!important;cursor:pointer!important}
.st-key-rfo_userbtn button div{width:auto!important;height:auto!important}
.st-key-rfo_userbtn button p{color:var(--rfo-green)!important;font-weight:700!important;font-size:.7rem!important;line-height:1!important;margin:0!important;white-space:nowrap!important;font-family:"Segoe UI",system-ui,sans-serif!important}
.st-key-rfo_userbtn button:hover,.st-key-rfo_userbtn button:focus-visible{box-shadow:0 0 0 2px var(--rfo-gold)!important;background:#fff!important}
"""
_SHELL15_USER_ON = ".st-key-rfo_userbtn button{box-shadow:0 0 0 2px var(--rfo-gold)!important}"
_SHELL15_CSS = _SHELL15_CSS + _SHELL15_USER_CSS


def shell_title(project: str, user: str = "", version: str = "", app_name: str = "ResearchFlow Master",
                initials: str = "SM", note: str = "") -> None:
    """office15: the same title bar; the initials and the tooltip are remembered so that the round button
    drawn with the tab row (render_top_nav) shows the same letters in the same place."""
    try:
        st.session_state["_rfo_user_ini"] = str(initials or "")[:3]
        st.session_state["_rfo_user_tip"] = " · ".join(x for x in (str(user or ""), ("v" + str(version)) if version else "") if x)
    except Exception:  # noqa: BLE001
        pass
    _shell_title_pre15(project, user, version, app_name=app_name, initials=initials, note=note)


def nav_visible_items(items):
    """[(page, label)] without the pages that have no tab (NAV_HIDDEN_PAGES, NAV_USER_PAGES). Pure."""
    off = set(NAV_HIDDEN_PAGES) | set(NAV_USER_PAGES)
    return [t for t in list(items or []) if not (t and t[0] in off)]


def render_top_nav(stages, current_page=None, top_items=None, bottom_items=None, **kw):
    """office15: the tab row without the pages that have no tab, plus the round initials button (title bar,
    right end) that opens Profile. Same return rule as before: a click made on this run wins, otherwise the
    app's own page is followed."""
    both = [t for t in list(top_items or []) + list(bottom_items or []) if t]
    top, bottom = nav_visible_items(top_items), nav_visible_items(bottom_items)
    home = top[0][0] if top else (stages[0]["pages"][0] if stages and stages[0].get("pages") else None)
    user_page = next((t[0] for t in both if t[0] in NAV_USER_PAGES), None)
    ss = st.session_state
    if current_page in NAV_HIDDEN_PAGES:
        current_page = home
    if ss.get("rf_page") in NAV_HIDDEN_PAGES:
        ss["rf_page"] = home
        ss.pop("_rf_clicked", None)
    if ss.get(_NAV_LAST) in NAV_HIDDEN_PAGES:
        ss[_NAV_LAST] = home
    if user_page and ss.get("_rf_clicked") and ss.get("rf_page") == user_page:
        ss.pop("_rf_clicked", None)          # the initials were clicked: this run opens Profile
        current_page = user_page
    page = _render_top_nav_pre15(stages, current_page, top_items=top, bottom_items=bottom, **kw)
    if user_page:
        # no help= here: with a tooltip Streamlit draws the button twice (desktop + touch copy)
        st.button(ss.get("_rfo_user_ini") or "SM", key="rfo_userbtn", on_click=_nav_goto, args=(user_page,))
        if page == user_page:
            st.markdown("<style>" + _SHELL15_USER_ON + "</style>", unsafe_allow_html=True)
    return page


# --- office16 ----------------------------------------------------------------------------------
# Owner, 2026-12-10 03:09: "re-do the layout well — placement more systematic" and "build the menu bar in a
# more complete form". Look + menu only: no data function, no saved file, no AI call. Only this file changed.
#
# H1 · ONE spacing system (root font 14px; every size below is a step of 4px):
#        page margin 16px · steps 4 / 8 / 12 / 16px
#        title bar 40px · menu row 36px · ribbon 84px (tools 56 + caption 18 + 6/4 air) · formula line 32px
#        sheet-tab bar 36px · status bar 28px
#      One left edge at 16px for: logo, first menu label, first ribbon tool, the name box of the formula line,
#      the work sheet, the first sheet tab, the status text. Right edge 16px for the title cluster, the note of
#      the formula line and the sheet / Summary pane.
# H2 · title bar: logo + name left, the project name in the true middle of the window, and ONE right cluster:
#      language · theme · round initials (all three one click away, same height, 8px apart). The two small
#      buttons left the menu row.
# H3 · menu bar (Office): Home · Brief · Fieldwork · Analysis + Report · Review · Files · View · Help (office19: no stage numbers).
#      Home and the stage tabs open a page as before. Review / Files / View / Help do not change the page: they
#      switch the ribbon to their own groups (click the tab again, or any page tab, to get the page's ribbon back).
#      Every tool calls something the app already has — the app's own callbacks are taken from the tools the app
#      passes to shell_ribbon() (same functions the sub-step buttons, the "Actions" group and the sheet tabs call).
#      A tool whose function is not found is not drawn. "New project" is in the Home ribbon (it was there already)
#      and has no tab of its own (NAV_RIBBON_PAGES).
# H4 · the gap between the formula line and the sheet: three hidden left-overs of the old layout each added one
#      14px row gap (58px in all). They no longer take a row: the sheet starts 12px under the formula line.
# H5 · Profile / New project bodies (app.py, CSS only): the avatar sits next to the name, the three Settings
#      rows are label + control side by side (not at the far right), the cards keep a readable width.
NAV_RIBBON_PAGES = ("New Project",)        # reachable from the Home ribbon; no tab of its own
MENU16 = (("review", "Review", "စစ်ဆေးရန်"), ("files", "Export", "ထုတ်ယူရန်"),
          ("view", "View", "မြင်ကွင်း"), ("help", "Help", "အကူအညီ"))
MENU_FILE = ("file", "File", "File")       # H6: the first tab — opens the backstage screen (Excel "File")
_MENU16_IDS = (MENU_FILE[0],) + tuple(m[0] for m in MENU16)
_BS_VIEW = "_rfo_bs_view"
_MENU_KEY, _MENU_SIG, _MENU_HELP = "_rfo_menu", "_rfo_menu_sig", "_rfo_help"

_SHELL16_CSS = """
:root{--r16-m:1.143rem;--r16-1:.286rem;--r16-2:.571rem;--r16-3:.857rem;--r16-title:2.857rem;--r16-menu:2.571rem;--r16-fx:2.286rem;--r16-tool:4.286rem;--r16-cap:1.286rem}
/* H4 · hidden left-overs take no row; one 12px step between the top-level blocks */
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]{gap:var(--r16-3)!important}
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>[data-testid="stLayoutWrapper"]:has(>[class*="st-key-rf_topbar"]),
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>[data-testid="stElementContainer"]:has(.rf-stage-line),
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>[data-testid="stElementContainer"]:has(>.stHtml script),
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>[data-testid="stElementContainer"]:has(>.stMarkdown style):not(:has(.rfo-status)){position:absolute!important;height:0!important;min-height:0!important;margin:0!important;overflow:hidden!important}
§ [data-testid="stMainBlockContainer"]>[data-testid="stVerticalBlock"]>*:not(:has(>.st-key-rfo_chrome)){padding-left:var(--r16-m)!important;padding-right:var(--r16-m)!important}
.st-key-rfo_work{gap:var(--r16-m)!important}
/* H1/H2 · title bar */
.st-key-rfo_chrome{border-left:0!important;border-right:0!important}
.rfo-title{position:relative!important;min-height:var(--r16-title)!important;height:var(--r16-title)!important;padding:0 var(--r16-m)!important;gap:var(--r16-2)!important;box-sizing:border-box!important}
.rfo-title .rfo-app{gap:var(--r16-2)!important;min-width:0;max-width:34%;overflow:hidden}
.rfo-title .rfo-sub{margin-left:var(--r16-1)!important;overflow:hidden;text-overflow:ellipsis}
.rfo-title .rfo-file{position:absolute!important;left:50%!important;top:50%!important;transform:translate(-50%,-50%)!important;flex:none!important;max-width:30%!important;font-weight:600;opacity:1!important}
.rfo-title .rfo-user,.rfo-title .rfo-sub{display:none!important}
.st-key-rfo_tools [data-testid="stMarkdown"],.st-key-rfo_tools [data-testid="stMarkdownContainer"]{display:flex!important;align-items:center!important;height:2rem!important}
.st-key-rfo_tools .st-key-rfo_userbtn button p{font-size:.786rem!important}
.st-key-rfo_tools .rfo-uname{color:#fff;font-size:.9rem;white-space:nowrap;opacity:.95;padding-left:var(--r16-2);border-left:1px solid rgba(255,255,255,.28);line-height:1.6;display:block}
.st-key-rfo_tools [data-testid="stMarkdownContainer"] p{margin:0!important}
.st-key-rfo_tools [data-testid="stMarkdown"]>div,.st-key-rfo_tools [data-testid="stMarkdownContainer"],.st-key-rfo_tools [data-testid="stMarkdownContainer"] p{height:2rem!important;min-height:0!important;margin:0!important;padding:0!important;display:flex!important;align-items:center!important}
.st-key-rfo_tools .rfo-uname{line-height:1.2!important}
.st-key-rfo_chrome .st-key-rfo_tools .st-key-rfo_userbtn button{border-radius:50%!important;overflow:hidden!important}
[class*="st-key-rfo_bs_row_"] [data-testid="stButton"]{display:flex!important;align-items:center!important}
[class*="st-key-rfo_bs_row_"] button{height:2.571rem!important}
.st-key-rfo_chrome .st-key-rfo_tools{position:absolute!important;top:0!important;right:var(--r16-m)!important;height:var(--r16-title)!important;width:auto!important;display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;align-items:center!important;justify-content:flex-end!important;gap:var(--r16-2)!important;z-index:6!important;margin:0!important;padding:0!important}
.st-key-rfo_tools [data-testid="stElementContainer"]{width:auto!important;flex:0 0 auto!important;margin:0!important;opacity:1!important}
.st-key-rfo_tools [data-testid="stElementContainer"][data-stale="true"]{opacity:1!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_"] button{height:2rem!important;min-height:0!important;min-width:4.9rem!important;padding:0 var(--r16-3)!important;margin:0!important;display:flex!important;align-items:center!important;justify-content:center!important;background:rgba(255,255,255,.10)!important;border:1px solid rgba(255,255,255,.38)!important;border-radius:6px!important;box-shadow:none!important;line-height:1!important;overflow:visible!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_"] button:hover{background:rgba(255,255,255,.22)!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_"] button [data-testid="stMarkdownContainer"]{overflow:visible!important;height:auto!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_"] button p{font-family:"Noto Sans Myanmar","Pyidaungsu","Myanmar Text","Segoe UI",system-ui,sans-serif!important;color:#fff!important;font-size:.86rem!important;font-weight:400!important;line-height:1.9!important;white-space:nowrap!important;margin:0!important;overflow:visible!important}
.st-key-rfo_chrome .st-key-rfo_tools .st-key-rfo_userbtn{position:static!important;top:auto!important;right:auto!important;width:2rem!important;height:2rem!important}
.st-key-rfo_tools .st-key-rfo_userbtn div,.st-key-rfo_tools .st-key-rfo_userbtn button{width:2rem!important;height:2rem!important}
.st-key-rfo_tools .st-key-rfo_userbtn button div{width:auto!important;height:auto!important}
/* H1/H3 · menu row */
.st-key-rfo_ntabs{height:var(--r16-menu)!important;min-height:var(--r16-menu)!important;padding:0 calc(var(--r16-m) - var(--r16-3))!important;gap:var(--r16-1)!important;align-items:flex-end!important;flex-wrap:nowrap!important;overflow:hidden!important;box-sizing:border-box!important}
.st-key-rfo_ntabs button{height:2.286rem!important;padding:0 var(--r16-3)!important;display:flex!important;align-items:center!important}
.st-key-rfo_ntabs button p{line-height:1.9!important;font-size:.93rem!important}

/* H1 · ribbon: equal group heights, one icon size, labels on one line, captions on one line */
.st-key-rfo_rib{padding:.429rem var(--r16-m) 0!important;min-height:6rem!important;box-sizing:border-box!important;align-items:stretch!important}
.st-key-rfo_rib [class*="st-key-rfo_rg_"]{padding:0 var(--r16-2) var(--r16-1)!important;justify-content:flex-start!important;align-items:stretch!important;height:100%!important;box-sizing:border-box!important}
.st-key-rfo_rib>[data-testid="stLayoutWrapper"]:first-child [class*="st-key-rfo_rg_"]{padding-left:0!important}
.st-key-rfo_rib>[data-testid="stLayoutWrapper"]{align-self:stretch!important}
.st-key-rfo_rib [class*="st-key-rfo_rgt_"]{height:var(--r16-tool)!important;min-height:var(--r16-tool)!important;gap:var(--r16-1)!important;align-items:stretch!important}
.st-key-rfo_rib [class*="st-key-rfo_rgt_"] [data-testid="stElementContainer"],.st-key-rfo_rib [class*="st-key-rfo_rgt_"] [data-testid="stElementContainer"]>div,.st-key-rfo_rib [class*="st-key-rfo_rgt_"] [data-testid="stButton"]{height:100%!important}
.st-key-rfo_rib button{min-width:4.286rem!important;max-width:6.857rem!important;height:100%!important;padding:var(--r16-1) var(--r16-1) 0!important;align-items:flex-start!important;justify-content:center!important}
.st-key-rfo_rib button>div>span{gap:.286rem!important}
.st-key-rfo_rib button [data-testid="stIconMaterial"]{font-size:1.714rem!important;width:1.714rem!important;height:1.714rem!important}
.st-key-rfo_rib button p{font-size:.786rem!important;line-height:1.2!important;min-height:2.4em!important;max-width:6.2rem!important}
.rfo-gl{height:var(--r16-cap)!important;line-height:var(--r16-cap)!important;margin:0!important;font-size:.714rem!important;text-align:center!important;letter-spacing:.01em}
/* H1 · formula line */
.rfo-fx{height:var(--r16-fx)!important;min-height:var(--r16-fx)!important;padding:0 var(--r16-m)!important;gap:var(--r16-2)!important;box-sizing:border-box!important}
.rfo-fx b{min-width:3.43rem;text-align:center;box-sizing:border-box;line-height:1.5;padding:0 var(--r16-2)!important}
/* H1 · bottom bars */
.st-key-rfo_sheets{padding-left:calc(var(--r16-m) - var(--r16-3))!important}
.rfo-status{padding-left:var(--r16-m)!important;height:2rem!important;box-sizing:border-box!important;align-items:center!important}
/* H5 · Profile + New project bodies (app.py pages; CSS only) */
.st-key-rfo_canvas_b .st-key-rf_card_profile{max-width:40rem!important}
.st-key-rf_card_profile [data-testid="stHorizontalBlock"]{gap:var(--r16-3)!important;align-items:center!important}
.st-key-rf_card_profile [data-testid="stHorizontalBlock"]>[data-testid="stColumn"]:first-child{flex:0 0 3.2rem!important;width:3.2rem!important;min-width:0!important}
.st-key-rf_card_profile [data-testid="stHorizontalBlock"]>[data-testid="stColumn"]:last-child{flex:1 1 auto!important;min-width:0!important}
.st-key-rf_card_profile [data-testid="stHorizontalBlock"]>[data-testid="stColumn"]:last-child [data-testid="stVerticalBlock"]{gap:0!important}
.st-key-rfo_canvas_b [data-testid="stHorizontalBlock"]:has(.rf-side-label){max-width:40rem!important;gap:var(--r16-m)!important;align-items:center!important;padding:var(--r16-1) 0!important;border-bottom:1px dashed var(--rfo-line)}
.st-key-rfo_canvas_b [data-testid="stHorizontalBlock"]:has(.rf-side-label)>[data-testid="stColumn"]:first-child{flex:0 0 10rem!important;width:10rem!important;min-width:0!important}
.st-key-rfo_canvas_b [data-testid="stHorizontalBlock"]:has(.rf-side-label)>[data-testid="stColumn"]:last-child{flex:1 1 auto!important;min-width:0!important}
.st-key-rfo_canvas_b .rf-side-label{margin:0!important}
.st-key-rfo_canvas_b:has(.st-key-np_name) [data-testid="stTextInput"],.st-key-rfo_canvas_b:has([class*="st-key-np_name"]) [data-testid="stTextInput"]{max-width:40rem!important}
/* H6 · File backstage (Excel "File" screen) */
.st-key-rfo_bs{position:fixed!important;inset:0!important;z-index:999990!important;display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;gap:0!important;background:var(--rfo-surface)!important;width:100vw!important;height:100vh!important;margin:0!important;padding:0!important;align-items:stretch!important}
.st-key-rfo_bs [data-testid="stElementContainer"]{opacity:1!important}
.st-key-rfo_bs>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_bs_side){flex:0 0 15rem!important;width:15rem!important}
.st-key-rfo_bs>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_bs_main){flex:1 1 auto!important;min-width:0!important;overflow-y:auto!important}
.st-key-rfo_bs_side{background:var(--rfo-green)!important;height:100vh!important;padding:var(--r16-m) 0!important;gap:0!important;box-sizing:border-box!important}
.st-key-rfo_bs_side [data-testid="stElementContainer"],.st-key-rfo_bs_side [data-testid="stButton"]{width:100%!important;margin:0!important}
.st-key-rfo_bs_side button{width:100%!important;height:3.143rem!important;min-height:0!important;justify-content:flex-start!important;background:transparent!important;border:0!important;border-radius:0!important;box-shadow:none!important;padding:0 var(--r16-m) 0 1.714rem!important}
.st-key-rfo_bs_side button>div{justify-content:flex-start!important;width:100%!important}
.st-key-rfo_bs_side button>div>span{justify-content:flex-start!important}
.st-key-rfo_bs_side [class*="st-key-rfo_bsi_"]:not(:has([data-testid="stIconMaterial"])) button,.st-key-rfo_bs_side [class*="st-key-rfo_bson_"]:not(:has([data-testid="stIconMaterial"])) button{padding-left:4.5rem!important}
.st-key-rfo_bs_side button:hover{background:rgba(255,255,255,.14)!important}
.st-key-rfo_bs_side button p{color:#fff!important;font-size:1rem!important;font-weight:400!important;white-space:nowrap!important}
.st-key-rfo_bs_side button>div>span>span:first-child:has([data-testid="stIconMaterial"]){width:1.43rem!important;height:1.43rem!important;flex:0 0 1.43rem!important;margin-right:var(--r16-3)!important}
.st-key-rfo_bs_side button [data-testid="stIconMaterial"]{color:#fff!important;font-size:1.43rem!important;width:1.43rem!important;height:1.43rem!important;margin:0!important}
.st-key-rfo_bs_side .st-key-rfo_bs_back{margin-bottom:var(--r16-3)!important}
.st-key-rfo_bs_side .st-key-rfo_bs_back button>div>span>span:first-child,.st-key-rfo_bs_side .st-key-rfo_bs_back button [data-testid="stIconMaterial"]{font-size:2.143rem!important;width:2.143rem!important;height:2.143rem!important;flex-basis:2.143rem!important}
.st-key-rfo_bs_side [class*="st-key-rfo_bson_"] button{background:rgba(0,0,0,.28)!important}
.st-key-rfo_bs_side [class*="st-key-rfo_bson_"] button p{font-weight:700!important}
.st-key-rfo_bs_side .rfo-bs-sep{height:1px;background:rgba(255,255,255,.4);margin:var(--r16-3) 2.143rem var(--r16-3) 1.714rem}
.st-key-rfo_bs_main{padding:2rem 3rem 3rem 4.286rem!important;gap:var(--r16-3)!important;max-width:84rem;box-sizing:border-box!important}
.st-key-rfo_bs_main .rfo-bs-h1{font-size:2rem;font-weight:400;color:var(--rfo-text);margin:0 0 var(--r16-2);line-height:1.3}
.st-key-rfo_bs_main .rfo-bs-h2{font-size:1.286rem;font-weight:400;color:var(--rfo-text);margin:var(--r16-2) 0 0;padding-top:var(--r16-m);border-top:1px solid var(--rfo-line)}
.st-key-rfo_bs_main .rfo-bs-tab{display:inline-block;font-size:1.143rem;font-weight:600;color:var(--rfo-text);border-bottom:3px solid var(--rfo-fx-ink,var(--rfo-green));padding:0 var(--r16-1) var(--r16-1);margin-top:var(--r16-m)}
.st-key-rfo_bs_main .rfo-bs-note{color:var(--rfo-muted);font-size:.857rem;margin:0}
.st-key-rfo_bs_new{gap:var(--r16-m)!important;align-items:flex-start!important}
.st-key-rfo_bs_new [data-testid="stElementContainer"]{width:auto!important;flex:0 0 auto!important}
.st-key-rfo_bs_new,.st-key-rfo_bs_new [data-testid="stElementContainer"],.st-key-rfo_bs_new [data-testid="stButton"]{height:11.143rem!important;min-height:11.143rem!important}
.st-key-rfo_bs_new button{width:12.857rem!important;height:11.143rem!important;padding:0!important;background:transparent!important;border:0!important;box-shadow:none!important;display:block!important}
.st-key-rfo_bs_new button>div{display:block!important;width:100%}
.st-key-rfo_bs_new button>div>span{display:flex!important;flex-direction:column!important;align-items:center!important;gap:var(--r16-2)!important}
.st-key-rfo_bs_new button>div>span>span:first-child{width:12.857rem!important;height:8.571rem!important;flex:0 0 8.571rem!important;border:1px solid var(--rfo-line)!important;border-radius:2px;background:linear-gradient(var(--rfo-line) 1px,transparent 1px) 0 0/100% 1.43rem,linear-gradient(90deg,var(--rfo-line) 1px,transparent 1px) 0 0/3.2rem 100%,var(--rfo-surface);display:flex!important;align-items:center!important;justify-content:center!important;box-sizing:border-box}
.st-key-rfo_bs_new button [data-testid="stIconMaterial"]{font-size:2.857rem!important;width:2.857rem!important;height:2.857rem!important;color:var(--rfo-fx-ink,var(--rfo-green))!important;margin:0!important;background:var(--rfo-surface);border-radius:50%}
.st-key-rfo_bs_new button:hover>div>span>span:first-child{border-color:var(--rfo-fx-ink,var(--rfo-green))!important;box-shadow:0 0 0 1px var(--rfo-fx-ink,var(--rfo-green))}
.st-key-rfo_bs_new button p{font-size:1rem!important;font-weight:600!important;color:var(--rfo-text)!important}
.rfo-bs-head,[class*="st-key-rfo_bs_row_"]{display:grid!important;grid-template-columns:minmax(14rem,2.2fr) 1.3fr 1fr!important;column-gap:var(--r16-m)!important;align-items:center!important}
.rfo-bs-head{color:var(--rfo-muted);font-size:.929rem;padding:var(--r16-2) var(--r16-3);border-bottom:1px solid var(--rfo-line)}
[class*="st-key-rfo_bs_row_"]{padding:var(--r16-2) var(--r16-3)!important;border-bottom:1px solid var(--rfo-line)!important;min-height:4rem;gap:0 var(--r16-m)!important}
[class*="st-key-rfo_bs_row_"]:hover{background:var(--rfo-sel)}
[class*="st-key-rfo_bs_row_"] [data-testid="stElementContainer"]{width:auto!important;margin:0!important;min-width:0}
[class*="st-key-rfo_bs_row_"] button{background:transparent!important;border:0!important;box-shadow:none!important;padding:0!important;min-height:0!important;height:auto!important;justify-content:flex-start!important;width:100%!important}
[class*="st-key-rfo_bs_row_"] button>div{justify-content:flex-start!important;width:100%!important}
[class*="st-key-rfo_bs_row_"] button>div>span{justify-content:flex-start!important}
[class*="st-key-rfo_bs_row_"] button p{font-size:1.143rem!important;color:var(--rfo-text)!important;font-weight:400!important;text-align:left!important;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
[class*="st-key-rfo_bs_row_"] button>div>span>span:first-child{width:1.857rem!important;height:1.857rem!important;flex:0 0 1.857rem!important;margin-right:var(--r16-3)!important}
[class*="st-key-rfo_bs_row_"] button [data-testid="stIconMaterial"]{color:var(--rfo-fx-ink,var(--rfo-green))!important;font-size:1.857rem!important;width:1.857rem!important;height:1.857rem!important;margin:0!important}
[class*="st-key-rfo_bs_row_"] button>div>span{align-items:center!important}
[class*="st-key-rfo_bs_row_"] [data-testid="stElementContainer"]{display:flex!important;align-items:center!important}
[class*="st-key-rfo_bs_row_"] [data-testid="stMarkdown"]{width:100%}
[class*="st-key-rfo_bs_row_"] button:hover p{text-decoration:underline}
[class*="st-key-rfo_bs_row_"] .rfo-bs-c{color:var(--rfo-muted);font-size:.929rem;line-height:1.4}
[class*="st-key-rfo_bs_row_"] .rfo-bs-c b{color:var(--rfo-text);font-weight:600}
[class*="st-key-rfo_bs_row_"] [data-testid="stMarkdownContainer"] p{margin:0!important}
.rfo-bs-tbl{width:100%;border-collapse:collapse;font-size:.929rem}
.rfo-bs-tbl th{font-weight:400;background:transparent!important;color:var(--rfo-muted)!important;text-align:left;padding:var(--r16-2) var(--r16-3);border-bottom:1px solid var(--rfo-line)}
.rfo-bs-tbl,.rfo-bs-tbl tr,.rfo-bs-tbl td,.rfo-bs-tbl th{border-left:0!important;border-right:0!important;border-top:0!important;background:transparent!important}
.rfo-bs-tbl td{padding:var(--r16-2) var(--r16-3);border-bottom:1px solid var(--rfo-line);color:var(--rfo-text)}
@media (max-width:760px){.st-key-rfo_bs>[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_bs_side){flex-basis:9rem!important;width:9rem!important}.st-key-rfo_bs_main{padding:1rem!important}.rfo-bs-head,[class*="st-key-rfo_bs_row_"]{grid-template-columns:1fr!important}}
/* H8 · Templates selectbox: his option labels are long — let them run on one line */
.st-key-templates_kind,.st-key-templates_pick{max-width:60rem!important}
.st-key-templates_pick [data-testid="stMarkdownContainer"] p,.st-key-templates_pick [role="option"]{white-space:nowrap!important}
/* help card */
.rfo-help h4{margin:.2rem 0 .3rem!important;font-size:1rem!important;color:var(--rfo-fx-ink,var(--rfo-green))}
.rfo-help p,.rfo-help li{font-size:.9rem;line-height:1.6;margin:0 0 .2rem}
.rfo-help ul{margin:0 0 .5rem 1.1rem;padding:0}
.rfo-help .rfo-help-v{color:var(--rfo-muted);font-size:.82rem;border-top:1px solid var(--rfo-line);padding-top:.4rem;margin-top:.4rem}
@media (max-width:900px){.rfo-title .rfo-file{display:none!important}.st-key-rfo_ntabs{flex-wrap:wrap!important;height:auto!important;overflow:visible!important}}
""".replace("§", _M)

_shell_css_pre16 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office16: the same shell CSS plus the one spacing system (H1–H5). Pure."""
    return _shell_css_pre16(mode) + _SHELL16_CSS



# ================= office19 =================================================================================
# I1 · the stage tabs carry no number: Brief · Fieldwork · Analysis + Report (sub-step numbers 1.1 … 3.5 stay).
#      The Home ribbon's "Stages" tools lose their "1 · " prefix the same way (label only, same callbacks).
# I2 · OPTIONAL, off by default: RFO_SPLIT_ANALYSIS_REPORT = True draws the stage-3 tab as two menu tabs,
#      "Analysis" (3.1–3.4) and "Report" (3.5 + the tools of the "Export" tab, which then has no tab of its own).
#      Menu grouping only: stages, sub-step ids, pages and saved data are the same in both modes.
#      (Local preview without editing the file: environment variable RFO_SPLIT=1.)
RFO_SPLIT_ANALYSIS_REPORT = True
_O19_PART, _O19_LAST_A = "_rfo19_part", "_rfo19_last_a"
_O19_NUM = re.compile(r"^\s*\d+\s*[·.\-]?\s+")


def split_on() -> bool:
    import os as _os
    return bool(RFO_SPLIT_ANALYSIS_REPORT) or _os.environ.get("RFO_SPLIT") == "1"


def _o19_G(tools=None) -> dict:
    """The app's namespace, read from the title-bar tools the app passes in (else {})."""
    for tool in list(tools or st.session_state.get("_rfo_tools16") or []):
        gl = getattr(tool[1] if len(tool) > 1 else None, "__globals__", None)
        if isinstance(gl, dict) and ("_rfo_open_substep" in gl or "_STAGE_SECTIONS" in gl):
            return gl
    return {}


def _o19_hidden(G) -> set:
    try:
        return set((G["_ui_custom"]().get("hidden") or [])) if callable(G.get("_ui_custom")) else set()
    except Exception:  # noqa: BLE001
        return set()


def split_where(page, pages3, G=None):
    """(part, sub-step index) of a stage-3 page: part "a" (3.1–3.4) or "r" (the last sub-step, 3.5);
    (None, None) for a page outside stage 3. A page that backs two sub-steps follows the app's own s3_open."""
    if page not in list(pages3 or []):
        return None, None
    G = G if isinstance(G, dict) else {}
    try:
        secs = [[p for p, _a, _b in sec[2]] for sec in (G.get("_STAGE_SECTIONS") or {}).get(3) or []]
    except Exception:  # noqa: BLE001
        secs = []
    if len(secs) > 1:
        hits = [i for i, pl in enumerate(secs) if page in pl]
        i = hits[0] if len(hits) == 1 else st.session_state.get("s3_open", hits[0] if hits else 0)
        if not isinstance(i, int) or not 0 <= i < len(secs):
            i = hits[0] if hits else 0
        return ("r" if i == len(secs) - 1 else "a"), i
    if len(pages3) > 1 and page == list(pages3)[-1]:
        return "r", len(pages3) - 1
    return "a", list(pages3).index(page)


def split_active(G=None) -> bool:
    """The split is drawn only when it can be: the flag is on, and neither half is fully hidden in Customize."""
    if not split_on():
        return False
    hid = _o19_hidden(G if isinstance(G, dict) else {})
    return "3.5" not in hid and any(x not in hid for x in ("3.1", "3.2", "3.3", "3.4"))


def _split_goto(part, fallback_page) -> None:
    """Tab callback of "Analysis" / "Report": the app's own _rfo_open_substep (the call the ribbon's sub-step
    tools make). Analysis reopens the analysis sub-step used last (else the first visible one); Report opens 3.5."""
    ss = st.session_state
    ss[_MENU_KEY] = None
    G = _o19_G()
    fn = G.get("_rfo_open_substep")
    if callable(fn):
        hid = _o19_hidden(G)
        if part == "r":
            sid = "3.5"
        else:
            cands = [x for x in ("3.1", "3.2", "3.3", "3.4") if x not in hid]
            sid = ss.get(_O19_LAST_A) if ss.get(_O19_LAST_A) in cands else (cands[0] if cands else "3.1")
        try:
            fn(sid)
            return
        except Exception:  # noqa: BLE001 — fall back to the plain tab click
            pass
    _nav_goto(fallback_page)


def ribbon19(groups) -> list:
    """The page's ribbon groups as drawn: no stage number on the Home "Stages" tools; with the split on, the
    Home ribbon offers Analysis + Report, an analysis page lists 3.1–3.4, the report page lists 3.5 plus the
    Export tools. Never changes a callback of an existing tool."""
    ss = st.session_state
    G = _o19_G() or _m16_app(groups)
    split = split_active(G)
    part = ss.get(_O19_PART) if split else None
    out = []
    for g in list(groups or []):
        tools = []
        for t in list(g.get("tools") or []):
            tid = str(t.get("id") or "")
            if re.match(r"^st[123]$", tid):
                t = dict(t, label=_O19_NUM.sub("", str(t.get("label") or ""), count=1))
                if split and tid == "st3":
                    fb = (tuple(t.get("args") or ()) + (None,))[0]
                    tools.append(dict(t, label=L("Analysis", "Analysis"), on_click=_split_goto, args=("a", fb)))
                    t = dict(t, id="st3r", label=L("Report", "Report"), icon=":material/co_present:",
                             on_click=_split_goto, args=("r", fb))
            elif part and re.match(r"^3\.\d+$", tid) and not t.get("on"):
                if (tid == "3.5") != (part == "r"):
                    continue
            tools.append(t)
        if tools:
            out.append(dict(g, tools=tools))
    if part == "r":
        try:
            for g in menu_groups("files", _m16_app(groups) or G, page=ss.get("page")):
                tools = [t for t in g["tools"] if t.get("id") != "m_reports"]
                if tools:
                    out.append(dict(g, tools=tools))
        except Exception:  # noqa: BLE001
            pass
    return out


# ---- menu state -----------------------------------------------------------------------------------------


def menu_current():
    """Id of the open menu tab ("review" / "files" / "view" / "help") or None (the page's own ribbon)."""
    m = st.session_state.get(_MENU_KEY)
    return m if m in _MENU16_IDS else None


def _menu_sig(page=None):
    ss = st.session_state
    return (page if page is not None else ss.get("page"), ss.get("s2_open"), ss.get("s3_open"))


def _menu_open(mid) -> None:
    """Menu-tab callback: open that menu's ribbon; a second click on the open one gives the page's ribbon back."""
    ss = st.session_state
    ss.pop("_rf_clicked", None)
    ss[_MENU_KEY] = None if ss.get(_MENU_KEY) == mid else mid
    ss[_BS_VIEW] = "home"
    ss[_MENU_SIG] = _menu_sig()


def _menu_goto(page) -> None:
    """Page-tab callback (Home, stages): the page's own ribbon comes back, then the usual tab click."""
    st.session_state[_MENU_KEY] = None
    _nav_goto(page)


def _menu_user(page) -> None:
    st.session_state[_MENU_KEY] = None
    _nav_goto(page)


def render_top_nav(stages, current_page=None, top_items=None, bottom_items=None,
                   stage_targets=None, tools=None, key: str = "rfo_ntabs", stage_done=None):
    """office16: the menu bar. Home · stage tabs · (other page tabs the app passes) · Review · Files · View · Help,
    and — in the title bar — language, theme and the round initials (opens Profile).
    Same return rule as before: a tab click made on this run wins, otherwise the app's own page is followed."""
    ss = st.session_state
    both = [t for t in list(top_items or []) + list(bottom_items or []) if t]
    top = nav_visible_items(top_items)
    bottom_all = nav_visible_items(bottom_items)
    bottom = [t for t in bottom_all if t[0] not in NAV_RIBBON_PAGES]
    items = [{"label": s["label"], "pages": list(s["pages"])} for s in stages]
    home = top[0][0] if top else (items[0]["pages"][0] if items and items[0]["pages"] else None)
    user_page = next((t[0] for t in both if t[0] in NAV_USER_PAGES), None)
    known = ([p for s in items for p in s["pages"]] + [t[0] for t in top + bottom_all]
             + ([user_page] if user_page else []))
    # office15: a page that has no door any more is sent home
    if current_page in NAV_HIDDEN_PAGES:
        current_page = home
    if ss.get("rf_page") in NAV_HIDDEN_PAGES:
        ss["rf_page"] = home
        ss.pop("_rf_clicked", None)
    if ss.get(_NAV_LAST) in NAV_HIDDEN_PAGES:
        ss[_NAV_LAST] = home
    if ss.pop("_rf_clicked", False) and ss.get("rf_page") in known:
        page = ss["rf_page"]
    elif current_page is not None:
        page = current_page
    else:
        page = ss.get("rf_page")
        if page not in known:
            page = known[0] if known else None
    ss["rf_page"] = page
    # the open menu belongs to the place it was opened on: any move (tab, pane button, sub-step) closes it
    menu = menu_current()
    if menu and ss.get(_MENU_SIG) != _menu_sig(page):
        menu = None
        ss[_MENU_KEY] = None
    ss["_rfo_tools16"] = list(tools or [])
    home_pages = [t[0] for t in top] + [t[0] for t in bottom_all if t[0] in NAV_RIBBON_PAGES]

    G19 = _o19_G(tools)
    split19 = split_active(G19) and len(items) >= 3
    if not split19:
        ss.pop(_O19_PART, None)
    if split19 and menu == "files":                              # the Export tab has no door in split mode
        menu = None
        ss[_MENU_KEY] = None
    entries = [(("rfo_ntabon_" if menu == MENU_FILE[0] else "rfo_ntab_") + "m_file",
                L(MENU_FILE[1], MENU_FILE[2]), _menu_open, MENU_FILE[0])]     # (key, label, callback, arg)
    for i, t in enumerate(top):
        on = (not menu) and (page == t[0] or (i == 0 and page in home_pages))
        label = L("Home", "Home") if i == 0 else str(t[1])
        entries.append((("rfo_ntabon_" if on else "rfo_ntab_") + f"t{i}", label, _menu_goto, t[0]))
    for i, s in enumerate(items):
        here = page in s["pages"]
        on = here and not menu
        target = page if here else (stage_targets[i] if stage_targets and i < len(stage_targets)
                                    and stage_targets[i] in s["pages"] else s["pages"][0])
        done = bool(stage_done[i]) if stage_done and i < len(stage_done) else False
        pre = "rfo_ntabon_" if on else ("rfo_ntabdn_" if done else "rfo_ntab_")
        if i == 2 and split19:                                   # office19 I2: Analysis | Report
            part, si = split_where(page, s["pages"], G19)
            ss[_O19_PART] = part
            if part == "a":
                ss[_O19_LAST_A] = f"3.{si + 1}"
            fb = s["pages"][0]
            for pk, plabel, suffix in (("a", L("Analysis", "Analysis"), "s2"), ("r", L("Report", "Report"), "s2r")):
                p_on = (part == pk) and not menu
                p_pre = "rfo_ntabon_" if p_on else ("rfo_ntabdn_" if done else "rfo_ntab_")
                if part == pk:
                    entries.append((p_pre + suffix, plabel, _menu_goto, page))
                else:
                    entries.append((p_pre + suffix, plabel, _split_goto, (pk, fb if pk == "a" else s["pages"][-1])))
            continue
        entries.append((pre + f"s{i}", str(s["label"]), _menu_goto, target))      # office19 I1: no stage number
    for i, t in enumerate(bottom):
        on = (not menu) and page == t[0]
        entries.append((("rfo_ntabon_" if on else "rfo_ntab_") + f"b{i}", str(t[1]), _menu_goto, t[0]))
    for mid, en, mm in MENU16:
        if split19 and mid == "files":
            continue
        entries.append((("rfo_ntabon_" if menu == mid else "rfo_ntab_") + "m_" + mid, L(en, mm), _menu_open, mid))
    with st.container(key="rfo_ntabs", horizontal=True):
        for k, label, cb, arg in entries:
            st.button(label, key=k, on_click=cb, args=(arg if isinstance(arg, tuple) else (arg,)))
    with st.container(key="rfo_tools", horizontal=True):
        for j, tool in enumerate(list(tools or [])):
            st.button(str(tool[0]), key=f"rfo_ntabx_{j}", on_click=tool[1])
        uname = str(ss.get("_rfo_user_tip") or "").split(" · ")[0]
        if uname and not uname.startswith("v"):
            st.markdown('<span class="rfo-uname">' + _esc(uname) + "</span>", unsafe_allow_html=True)
        if user_page:
            # no help= here: with a tooltip Streamlit draws the button twice (desktop + touch copy)
            st.button(ss.get("_rfo_user_ini") or "SM", key="rfo_userbtn", on_click=_menu_user, args=(user_page,))
    if user_page and page == user_page:
        st.markdown("<style>" + _SHELL15_USER_ON + "</style>", unsafe_allow_html=True)
    return page


# ---- menu ribbons: every tool calls a function the app already has ---------------------------------------
def _m16_app(groups) -> dict:
    """The app's own namespace, read from a callback the app itself passed in (ribbon tools; else the two
    title-bar tools). Empty dict when nothing was passed — then only self-contained tools are drawn."""
    for g in groups or []:
        for t in (g.get("tools") or []):
            fn = t.get("on_click")
            gl = getattr(fn, "__globals__", None)
            if isinstance(gl, dict) and "_rfo_goto" in gl:
                return gl
    for tool in st.session_state.get("_rfo_tools16") or []:
        gl = getattr(tool[1] if len(tool) > 1 else None, "__globals__", None)
        if isinstance(gl, dict):
            return gl
    return {}


def _m16_close() -> None:
    st.session_state[_MENU_KEY] = None


def _m16_page(G, page, flag=None) -> None:
    """Open a plain page (Dashboard) through the app's own _rfo_goto; flag = a session key to switch on."""
    _m16_close()
    if flag:
        st.session_state[flag] = True
    G["_rfo_goto"](page)


def _m16_sub(G, sid, tabkey=None, tab=None, page=None, act=None, actargs=()) -> None:
    """Open a sub-step through the app's own _rfo_open_substep, then (optional) one of its sheets, then
    (optional) arm one of its own buttons through the app's own _rfo_do — the same three calls the ribbon's
    sub-step tools, the sheet tabs and the "Actions" group make."""
    _m16_close()
    G["_rfo_open_substep"](sid)
    if page:
        st.session_state["page"] = page
    if tabkey is not None:
        st.session_state[tabkey] = tab
    if act:
        G["_rfo_do"](act, *tuple(actargs or ()))


def _m16_tool(j) -> None:
    """Language / theme: the app's own callback (the same one the title-bar button calls). The menu stays open."""
    tools = st.session_state.get("_rfo_tools16") or []
    if 0 <= j < len(tools) and callable(tools[j][1]):
        tools[j][1]()


def _m16_font(G, size) -> None:
    """Font size: the same two lines as the Profile page's control (app.py _font_seg_changed)."""
    ss = st.session_state
    ss["font_size"] = size
    if "font_seg" in ss:
        ss["font_seg"] = size
    G["_update_ui_prefs"](font_size=size)


def _m16_help(kind) -> None:
    st.session_state[_MENU_HELP] = kind


def menu_groups(menu, G=None, tools=None, page=None) -> list:
    """Ribbon groups of one menu tab. Pure given (menu, app namespace G, the two title tools): a tool is listed
    only when the app function it needs is there. Returns [] for an unknown menu."""
    G = G if isinstance(G, dict) else {}
    ss = st.session_state
    has = lambda *names: all(callable(G.get(n)) or isinstance(G.get(n), (dict, list, tuple)) for n in names)  # noqa: E731
    try:
        hidden = set((G["_ui_custom"]().get("hidden") or [])) if callable(G.get("_ui_custom")) else set()
    except Exception:  # noqa: BLE001
        hidden = set()
    acts = {}
    try:
        for sid, lst in (G.get("_RFO_ACTIONS") or {}).items():
            for x in lst:
                acts[x[0]] = (sid, x)
    except Exception:  # noqa: BLE001
        acts = {}
    can_sub = has("_rfo_open_substep")
    can_do = can_sub and has("_rfo_do")

    def sub(tid, en, mm, icon, sid, **kw):
        if not can_sub or sid in hidden:
            return None
        return {"id": "m_" + tid, "label": L(en, mm), "icon": icon, "on_click": _m16_sub,
                "args": (G, sid, kw.get("tabkey"), kw.get("tab"), kw.get("page"))}

    def act(tid, en, mm, icon, act_id):
        if not can_do or act_id not in acts or acts[act_id][0] in hidden:
            return None
        sid, x = acts[act_id]
        return {"id": "m_" + tid, "label": L(en, mm), "icon": icon, "on_click": _m16_sub, "act": True,
                "args": (G, sid, None, None, None, act_id, tuple(x[4]))}

    def grp(en, mm, tools_):
        tools_ = [t for t in tools_ if t]
        return {"label": L(en, mm), "tools": tools_} if tools_ else None

    out = []
    if menu == "review":
        qual_ok = True
        try:
            if callable(G.get("_s34_visible_pages")) and G.get("_STAGE_SECTIONS"):
                qual_ok = "Market Analysis" in G["_s34_visible_pages"]([p for p, _a, _b in G["_STAGE_SECTIONS"][3][3][2]])
        except Exception:  # noqa: BLE001
            qual_ok = True
        out = [
            grp("Data", "ဒေတာ", [
                sub("dc", "Data checks", "ဒေတာ စစ်ဆေး", ":material/filter_alt:", "3.2", tabkey="dc_tab_request", tab=0),
                act("qc", "Run checks", "စစ်ဆေးမယ်", ":material/rule:", "qc_run_all"),
                sub("trail", "Audit trail", "ပြင်ဆင်မှတ်တမ်း", ":material/history:", "3.2", tabkey="dc_tab_request", tab=2)]),
            grp("Coding", "Coding", [
                sub("quotes", "Coded quotes", "Code ထိုးပြီး Quote", ":material/format_quote:", "3.3", tabkey="rfo_s33_tab", tab=1),
                sub("rlist", "Review list", "ပြန်ကြည့်ရန် စာရင်း", ":material/checklist:", "3.3", tabkey="rfo_s33_tab", tab=6)]),
            grp("Audit", "Audit", [
                (sub("audit", "Python audit", "Python audit", ":material/verified_user:", "3.4", page="Market Analysis") if qual_ok else None),
                (act("verify", "Verify evidence", "Evidence စစ်", ":material/verified:", "ma_verify_evidence") if qual_ok else None),
                act("precheck", "Pre-export checks", "ထုတ်ခင် စစ်", ":material/fact_check:", "report_precheck_btn")]),
        ]
    elif menu == "files":
        out = [
            grp("Project", "Project", [
                ({"id": "m_pfiles", "label": L("Project files", "Project ဖိုင်များ"), "icon": ":material/folder_open:",
                  "on_click": _m16_page, "args": (G, "Dashboard")} if has("_rfo_goto") else None),
                sub("trans", "Transcripts", "Transcript များ", ":material/mic:", "3.1"),
                sub("reports", "Reports", "Report များ", ":material/co_present:", "3.5")]),
            grp("Export", "ထုတ်ယူရန်", [
                act("x_prop", "Proposal DOCX", "Proposal DOCX", ":material/article:", "proposal_generate"),
                act("x_kobo", "Kobo XLSForm", "Kobo XLSForm", ":material/download:", "q_export_kobo"),
                act("x_seat", "Seating plan", "ထိုင်ခုံစီစဉ်", ":material/event_seat:", "fw_sp_export"),
                act("x_dg", "Guide DOCX", "Guide DOCX", ":material/description:", "dg_export")]),
        ]
    elif menu == "view":
        tl = list(tools if tools is not None else (ss.get("_rfo_tools16") or []))
        size = ss.get("font_size", "normal")
        out = [
            grp("Language", "ဘာသာစကား", [
                ({"id": "m_lang", "label": str(tl[0][0]), "icon": ":material/translate:", "on_click": _m16_tool, "args": (0,)}
                 if len(tl) > 0 and callable(tl[0][1]) else None)]),
            grp("Theme", "အပြင်အဆင်", [
                ({"id": "m_theme", "label": str(tl[1][0]), "icon": ":material/contrast:", "on_click": _m16_tool, "args": (1,)}
                 if len(tl) > 1 and callable(tl[1][1]) else None)]),
            grp("Font size", "စာလုံးအရွယ်", [
                ({"id": "m_font_" + v, "label": L(en, mm), "icon": ic, "on_click": _m16_font, "args": (G, v), "on": size == v}
                 if has("_update_ui_prefs") else None)
                for v, en, mm, ic in (("small", "Small", "သေး", ":material/text_decrease:"),
                                      ("normal", "Normal", "ပုံမှန်", ":material/format_size:"),
                                      ("large", "Large", "ကြီး", ":material/text_increase:"))]),
            grp("Layout", "Layout", [
                ({"id": "m_custom", "label": L("Customize", "စိတ်ကြိုက်ပြင်"), "icon": ":material/tune:",
                  "on_click": _m16_page, "args": (G, "Dashboard", "rf_customize")} if has("_rfo_goto") else None)]),
        ]
    elif menu == "help":
        out = [grp("Help", "အကူအညီ", [
            {"id": "m_guide", "label": L("Quick guide", "အသုံးပြုနည်း"), "icon": ":material/help:", "on_click": _m16_help, "args": ("guide",)},
            {"id": "m_about", "label": L("About", "App အကြောင်း"), "icon": ":material/info:", "on_click": _m16_help, "args": ("about",)}])]
    return [g for g in out if g]


def help_html(kind: str = "guide", version: str = "") -> str:
    """Body of the Help card (plain HTML, no data). Pure."""
    v = ('<div class="rfo-help-v">ResearchFlow Master' + ((" · " + _esc(version)) if version else "") + "</div>")
    if kind == "about":
        return ('<div class="rfo-help"><p>' + _esc(L(
            "ResearchFlow Master — one place for a market-research project, from the client brief to the report.",
            "ResearchFlow Master — Client brief ကနေ report အထိ သုတေသန project တစ်ခုလုံးကို တစ်နေရာတည်းမှာ လုပ်ဖို့။"))
            + "</p><p>" + _esc(L("Your files stay in your own project folder. Numbers are counted by the app from saved files.",
                                 "ဖိုင်တွေက ကိုယ့် project folder ထဲမှာပဲ ရှိတယ်။ ကိန်းဂဏန်းတွေကို သိမ်းထားတဲ့ဖိုင်ကနေ app က ရေတွက်တယ်။"))
            + "</p>" + v + "</div>")
    rows = [
        (L("Home", "Home"), L("Dashboard, project map, new project.", "Dashboard၊ project မြေပုံ၊ project အသစ်။")),
        (L("Brief", "Brief"), L("Client brief, then the proposal.", "Client brief၊ ပြီးရင် proposal။")),
        (L("Fieldwork", "Fieldwork"), L("Screener, recruitment, discussion guide or survey.", "Screener၊ လူရွေး၊ discussion guide သို့ survey။")),
        (L("Analysis + Report", "Analysis + Report"), L("Transcript, data cleansing, coding, analysis, report.", "Transcript၊ ဒေတာသန့်စင်၊ coding၊ analysis၊ report။")),
        (L("Review", "Review"), L("Shortcuts to the checks: data checks, coded quotes, review list, Python audit.", "စစ်ဆေးချက်တွေဆီ တိုက်ရိုက်သွားရန်။")),
        (L("Files", "Files"), L("Project files, transcripts, reports and the export buttons.", "Project ဖိုင်၊ transcript၊ report နဲ့ ထုတ်ယူတဲ့ခလုတ်များ။")),
        (L("View", "View"), L("Language, theme, font size, customize the steps.", "ဘာသာစကား၊ အပြင်အဆင်၊ စာလုံးအရွယ်၊ အဆင့်တွေ စိတ်ကြိုက်ပြင်ရန်။")),
    ]
    return ('<div class="rfo-help"><h4>' + _esc(L("How the window is laid out", "မျက်နှာပြင် ဖွဲ့စည်းပုံ")) + "</h4><ul>"
            + "".join("<li><b>" + _esc(a) + "</b> — " + _esc(b) + "</li>" for a, b in rows) + "</ul><p>"
            + _esc(L("The ribbon under the menu shows the tools of the open tab. The sheet tabs at the bottom switch the "
                     "sections of the open step. The Summary pane at the right shows what is saved and the next step.",
                     "Menu အောက်က ribbon မှာ ဖွင့်ထားတဲ့ tab ရဲ့ ခလုတ်တွေ ပေါ်တယ်။ အောက်ခြေ sheet tab တွေက ဖွင့်ထားတဲ့ အဆင့်ရဲ့ အပိုင်းတွေကို ပြောင်းတယ်။ ညာဘက် Summary မှာ သိမ်းပြီးသားနဲ့ နောက်တစ်ဆင့်ကို ပြတယ်။"))
            + "</p>" + v + "</div>")


def _help_card(kind: str) -> None:
    ver = str(st.session_state.get("_rfo_user_tip") or "")
    ver = ver.split(" · ")[-1] if " · " in ver else (ver if ver.startswith("v") else "")
    title = L("About", "App အကြောင်း") if kind == "about" else L("Quick guide", "အသုံးပြုနည်း")
    dlg = getattr(st, "dialog", None)
    if callable(dlg):
        try:
            deco = dlg(title, width="large")
        except TypeError:
            deco = dlg(title)

        @deco
        def _show():
            _help_body(kind, ver)
        _show()
    else:  # very old Streamlit: an ordinary box under the ribbon
        st.info(title)
        _help_body(kind, ver)


def office21_module(name: str):
    """rf_timeline / rf_help / rf_trash from the same folder, or None. Cached so a failed import is not retried."""
    key = "_O21_MOD_" + name
    if key in globals():
        return globals()[key]
    mod = None
    try:
        import importlib
        mod = importlib.import_module(name)
    except Exception:  # noqa: BLE001 — a missing or broken feature file must never take the app down
        mod = None
    globals()[key] = mod
    return mod


def timeline_ready(G) -> bool:
    G = G if isinstance(G, dict) else {}
    return (office21_module("rf_timeline") is not None and callable(G.get("substep_status"))
            and callable(G.get("store_write_text")) and G.get("NOTES_DIR") is not None)


def trash_ready(G) -> bool:
    mod = office21_module("rf_trash")
    try:
        return bool(mod is not None and mod._need(G) and callable(G.get("_delete_project_file")))
    except Exception:  # noqa: BLE001
        return False


def _help_focus():
    """Sub-step to mark in the Help guide. Not wired yet (the open sub-step is app.py state): always None."""
    return None


def _help_body(kind: str, ver: str) -> None:
    """Help content: rf_help (office21, item 27) when the file is there, else the short built-in text."""
    mod = office21_module("rf_help")
    if mod is not None:
        try:
            mod.render_help(st, L, kind, ver, _help_focus())
            return
        except Exception:  # noqa: BLE001
            pass
    st.markdown(help_html(kind, ver), unsafe_allow_html=True)


def _bs_rename_do(G) -> None:
    """Callback of File > Info > Rename: hands the typed name to the app's own rename_project()."""
    ss = st.session_state
    try:
        ok, msg = G["rename_project"](ss.get("rfo_bs_rename_to") or "")
    except Exception as e:  # noqa: BLE001
        ok, msg = False, L("Rename failed — nothing was changed.", "နာမည်ပြောင်းလို့ မရပါ — ဘာမှ မပြောင်းပါ။") + " (" + str(e)[:120] + ")"
    ss["_rfo_bs_rename_msg"] = (bool(ok), str(msg))
    if ok:
        ss["rfo_bs_rename_to"] = ""


def rename_state(G, cur) -> str:
    """'ok' (show the form), 'drive_off' (Drive storage: switched off), '' (no rename here). Pure given G."""
    G = G if isinstance(G, dict) else {}
    if not callable(G.get("rename_project")) or not cur or cur == "Default":
        return ""
    try:
        if callable(G.get("_is_placeholder_name")) and G["_is_placeholder_name"](cur):
            return ""
        if callable(G.get("drive_available")) and G["drive_available"]() and not G.get("RENAME_ON_DRIVE"):
            return "drive_off"
    except Exception:  # noqa: BLE001
        return ""
    return "ok"


def _bs_rename(G, cur) -> None:
    """File > Info > Rename project (office21, item 28). The work is the app's rename_project()."""
    state = rename_state(G, cur)
    if not state:
        return
    ss = st.session_state
    st.markdown('<div class="rfo-bs-h2">' + _esc(L("Rename project", "Project နာမည်ပြောင်းရန်")) + "</div>", unsafe_allow_html=True)
    msg = ss.pop("_rfo_bs_rename_msg", None)
    if msg:
        (st.success if msg[0] else st.error)(msg[1])
    if state == "drive_off":
        st.markdown('<p class="rfo-bs-note">' + _esc(L(
            "Rename is not switched on for Google Drive storage yet (it has to be tested once on a test project first).",
            "Google Drive သိမ်းဆည်းမှုအတွက် နာမည်ပြောင်းတာ မဖွင့်ရသေးပါ (စမ်းသပ် project တစ်ခုမှာ အရင် တစ်ခါစမ်းရပါမယ်)။")) + "</p>",
            unsafe_allow_html=True)
        return
    st.markdown('<p class="rfo-bs-note">' + _esc(L(
        "Only the name changes. The files inside the project stay as they are. Letters, numbers, spaces, - and _ only.",
        "နာမည်ပဲ ပြောင်းပါတယ်။ Project ထဲက ဖိုင်တွေ အရင်အတိုင်း ရှိပါတယ်။ စာလုံး၊ ဂဏန်း၊ space၊ - နဲ့ _ ပဲ သုံးပါ။")) + "</p>", unsafe_allow_html=True)
    with st.container(key="rfo_bs_rename", horizontal=True, vertical_alignment="bottom"):
        st.text_input(L("New name", "နာမည်အသစ်"), key="rfo_bs_rename_to", max_chars=80, placeholder=project_display(cur))
        st.button(L("Rename", "နာမည်ပြောင်းမယ်"), key="rfo_bs_rename_go", icon=":material/edit:", on_click=_bs_rename_do, args=(G,))


# ---- H6 · File backstage ---------------------------------------------------------------------------------
# Excel's "File" screen: a green side list at the left; at the right a greeting, "New" and the project list.
# Everything on it is real: the list is the app's own project list (session "project_list", already loaded —
# no Drive call here), "Open" hands the name to the app's own switch ("project_select_target", the same key
# the Dashboard picker sets), progress is the app's own substep_status(), dates are file times of the local
# working copy (read only; "—" when this computer has no copy). Nothing is written.
def _bs_view(v) -> None:
    st.session_state[_BS_VIEW] = v


def _bs_close() -> None:
    st.session_state[_MENU_KEY] = None


def _bs_page(G, page) -> None:
    _m16_close()
    G["_rfo_goto"](page)


def _bs_open_project(G, name) -> None:
    """Open a project: the app's own switch (same key as the Dashboard picker), then the Dashboard."""
    _m16_close()
    cur = G["current_project"]() if callable(G.get("current_project")) else None
    if name and name != cur:
        st.session_state["project_select_target"] = name
    G["_rfo_goto"]("Dashboard")


def templates_module():
    """rf_templates (SM.Developer's #20, pushed 03:33) if importable from the same folder, else None.
    Cached on the module so a failed import is not retried every run."""
    mod = globals().get("_TPL_MOD", None)
    if "_TPL_MOD" in globals():
        return mod
    mod = None
    try:
        import rf_templates as _t
        mod = _t
    except Exception:  # noqa: BLE001
        try:
            import importlib.util as _ilu
            import os as _os
            here = _os.path.dirname(_os.path.abspath(__file__))
            for name in ("rf_templates.py",):
                path = _os.path.join(here, name)
                if _os.path.isfile(path):
                    spec = _ilu.spec_from_file_location("rf_templates", path)
                    _t = _ilu.module_from_spec(spec)
                    spec.loader.exec_module(_t)
                    mod = _t
                    break
        except Exception:  # noqa: BLE001
            mod = None
    globals()["_TPL_MOD"] = mod
    return mod


def templates_count():
    """Number of starters the module holds (13 at 03:33), or 0 when it is not importable. Pure given the module."""
    mod = templates_module()
    try:
        return len(mod.list_templates()) if mod and callable(getattr(mod, "list_templates", None)) else 0
    except Exception:  # noqa: BLE001
        return 0


def templates_apply_live():
    """office25: is choosing a starter a real apply (not browse-only)? True when the templates module
    imports and holds starters — app.py (office24) consumes st.session_state["template_chosen"] itself
    (_apply_template_choice: fill-empty-only via rf_templates.apply_template, saved with the step's own
    save helper), so no app function name is needed from rf_office.py. Pure given the module."""
    return templates_count() > 0


def bs_greeting(hour: int) -> tuple:
    """(EN, MM) greeting for an hour 0–23. Pure."""
    if 5 <= hour < 12:
        return ("Good morning", "မင်္ဂလာနံနက်ခင်းပါ")
    if 12 <= hour < 17:
        return ("Good afternoon", "မင်္ဂလာနေ့လယ်ခင်းပါ")
    return ("Good evening", "မင်္ဂလာညနေခင်းပါ")


def _bs_now():
    import datetime as _dt
    try:
        from zoneinfo import ZoneInfo
        return _dt.datetime.now(ZoneInfo("Asia/Rangoon"))
    except Exception:  # noqa: BLE001
        return _dt.datetime.now()


def bs_local_mtime(base_dir, name):
    """Newest file time (epoch seconds) in the project's LOCAL working folders, or None when there is no local
    copy. Read only (stat) — never creates a folder, never opens a file."""
    try:
        from pathlib import Path
        base = Path(base_dir) if name == "Default" else Path(base_dir) / "projects" / str(name)
        best = None
        for sub in ("notes", "output", "analysis", "reports", "audio"):
            d = base / sub
            if not d.is_dir():
                continue
            for f in d.iterdir():
                if f.is_file() and not f.name.startswith("."):
                    t = f.stat().st_mtime
                    best = t if best is None or t > best else best
        return best
    except Exception:  # noqa: BLE001
        return None


def bs_when(ts, now=None) -> str:
    """'Just now' / '5 min ago' / '3h ago' / 'Dec 09, 2026' — or '—' for no time. Pure given now."""
    import datetime as _dt
    if not ts:
        return "—"
    now_ts = now if now is not None else _dt.datetime.now().timestamp()
    d = max(0, now_ts - ts)
    if d < 90:
        return L("Just now", "ခုနက")
    if d < 3600:
        return L(f"{int(d // 60)} min ago", f"လွန်ခဲ့သော {int(d // 60)} မိနစ်")
    if d < 86400:
        return L(f"{int(d // 3600)}h ago", f"လွန်ခဲ့သော {int(d // 3600)} နာရီ")
    try:
        from zoneinfo import ZoneInfo
        return _dt.datetime.fromtimestamp(ts, tz=ZoneInfo("Asia/Rangoon")).strftime("%b %d, %Y")
    except Exception:  # noqa: BLE001
        return _dt.datetime.fromtimestamp(ts).strftime("%b %d, %Y")


def bs_project_rows(G) -> list:
    """[{name, current, mtime, done, total, pct}] — the app's own project list; the open project first, then
    newest local change first. Progress only for the open project (the others are not loaded)."""
    ss = st.session_state
    names = [str(n) for n in (ss.get("project_list") or [])]
    cur = G["current_project"]() if callable(G.get("current_project")) else None
    if cur and cur not in names:
        names.insert(0, cur)
    summ = None
    try:
        if callable(G.get("substep_status")):
            summ = progress_summary(G["substep_status"]())
    except Exception:  # noqa: BLE001
        summ = None
    rows = []
    for n in names:
        r = {"name": n, "current": n == cur, "mtime": bs_local_mtime(G.get("BASE_DIR"), n) if G.get("BASE_DIR") else None,
             "done": None, "total": None, "pct": None}
        if r["current"] and summ:
            r.update(done=summ["done"], total=summ["total"], pct=summ["pct"])
        rows.append(r)
    rows.sort(key=lambda r: (not r["current"], -(r["mtime"] or 0), r["name"].lower()))
    return rows


def _bs_project_list(G, limit=None) -> None:
    rows = bs_project_rows(G)
    if limit:
        rows = rows[:limit]
    st.markdown('<div class="rfo-bs-head"><span>' + _esc(L("Name", "နာမည်")) + "</span><span>"
                + _esc(L("Progress", "တိုးတက်မှု")) + "</span><span>" + _esc(L("Last change on this computer", "ဒီစက်ပေါ်မှာ နောက်ဆုံးပြင်ချိန်"))
                + "</span></div>", unsafe_allow_html=True)
    now = _bs_now().timestamp()
    labels = project_labels([r["name"] for r in bs_project_rows(G)])   # office24: display names, kept apart
    for i, r in enumerate(rows):
        with st.container(key=f"rfo_bs_row_{i}"):
            st.button(labels.get(r["name"]) or project_display(r["name"]), key=f"rfo_bs_p_{i}", icon=":material/folder_open:" if r["current"] else ":material/folder:",
                      on_click=_bs_open_project, args=(G, r["name"]))
            if r["current"] and r["total"]:
                prog = ("<b>" + _esc(L("Open now", "ဖွင့်ထားသည်")) + "</b> · "
                        + _esc(L(f"{r['done']} of {r['total']} sub-steps done ({r['pct']}%)",
                                 f"အဆင့်ခွဲ {r['total']} ခုမှာ {r['done']} ခု ပြီး ({r['pct']}%)")))
            elif r["current"]:
                prog = "<b>" + _esc(L("Open now", "ဖွင့်ထားသည်")) + "</b>"
            else:
                prog = _esc(L("Shown after you open it", "ဖွင့်ပြီးမှ ပြမည်"))
            st.markdown('<span class="rfo-bs-c">' + prog + "</span>", unsafe_allow_html=True)
            st.markdown('<span class="rfo-bs-c">' + _esc(bs_when(r["mtime"], now)) + "</span>", unsafe_allow_html=True)


def _bs_info(G) -> None:
    cur = G["current_project"]() if callable(G.get("current_project")) else ""
    st.markdown('<div class="rfo-bs-h1">' + _esc(L("Info", "အချက်အလက်")) + " — " + _esc(project_display(cur)) + "</div>", unsafe_allow_html=True)
    try:
        subs = G["substep_status"]()
        summ = progress_summary(subs)
        body = "".join("<tr><td>" + _esc(str(s[0])) + " " + _esc(L(s[1], s[2])) + "</td><td>"
                       + _esc(L("Done", "ပြီးပြီ") if s[3] else L("Not done", "မပြီးသေး")) + "</td></tr>" for s in subs)
        st.markdown('<p class="rfo-bs-note">' + _esc(L(f"{summ['done']} of {summ['total']} sub-steps done ({summ['pct']}%) — counted from this project's saved files.",
                                                         f"အဆင့်ခွဲ {summ['total']} ခုမှာ {summ['done']} ခု ပြီး ({summ['pct']}%) — ဒီ project ရဲ့ သိမ်းထားတဲ့ဖိုင်ကနေ ရေတွက်သည်။"))
                    + '</p><table class="rfo-bs-tbl"><tr><th>' + _esc(L("Sub-step", "အဆင့်ခွဲ")) + "</th><th>"
                    + _esc(L("Status", "အခြေအနေ")) + "</th></tr>" + body + "</table>", unsafe_allow_html=True)
    except Exception:  # noqa: BLE001
        pass
    try:
        _bs_rename(G, cur)                                       # office21 · item 28
    except Exception:  # noqa: BLE001 — the Info view must never fail over the rename box
        pass
    try:
        files = G["_rfo_recent_files"](8) if callable(G.get("_rfo_recent_files")) else []
    except Exception:  # noqa: BLE001
        files = []
    st.markdown('<div class="rfo-bs-h2">' + _esc(L("Recent files", "မကြာသေးခင်က ဖိုင်များ")) + "</div>", unsafe_allow_html=True)
    if files:
        st.markdown('<table class="rfo-bs-tbl"><tr><th>' + _esc(L("File", "ဖိုင်")) + "</th><th>" + _esc(L("Activity", "လုပ်ဆောင်ချက်"))
                    + "</th><th>" + _esc(L("Time", "အချိန်")) + "</th></tr>"
                    + "".join("<tr><td>" + _esc(f[1]) + "</td><td>" + _esc(f[2]) + "</td><td>" + _esc(f[0]) + "</td></tr>" for f in files)
                    + "</table>", unsafe_allow_html=True)
    else:
        st.markdown('<p class="rfo-bs-note">' + _esc(L("No files yet.", "ဖိုင် မရှိသေးပါ။")) + "</p>", unsafe_allow_html=True)


def backstage_items(G) -> list:
    """Side list of the backstage: (id, EN, MM, icon, kind, arg). kind: view (stays here) / page / sub.
    Only items whose function exists. Pure given G."""
    G = G if isinstance(G, dict) else {}
    go = callable(G.get("_rfo_goto"))
    # office21 · J1: "Home" leaves the File screen for the Dashboard on the first click (it used to be a
    # view that stayed inside the File screen). Without the app's page switch it stays a view, as before.
    out = [("home", "Home", "Home", ":material/home:", "page", "Dashboard") if go
           else ("home", "Home", "Home", ":material/home:", "view", "home")]
    if go:
        out.append(("new", "New", "အသစ်", ":material/note_add:", "page", "New Project"))
    if templates_count():
        # office25: the "(browse)" tag is gone — since app.py office24, "Use this starter" really applies
        # (fill-empty-only, never overwrites), so the label is plain "Templates" whenever apply is live.
        _live = templates_apply_live()
        out.append(("templates", "Templates" if _live else "Templates (browse)", "Templates" if _live else "Templates (ကြည့်ရန်)",
                    ":material/collections_bookmark:", "view", "templates"))
    out.append(("open", "Open", "ဖွင့်ရန်", ":material/folder_open:", "view", "open"))
    out.append(("-", "", "", "", "sep", None))
    if callable(G.get("substep_status")):
        out.append(("info", "Info", "အချက်အလက်", None, "view", "info"))
    if timeline_ready(G):                                        # office21 · item 23
        out.append(("timeline", "Timeline", "အချိန်ဇယား", None, "view", "timeline"))
    if trash_ready(G):                                           # office21 · item 26
        out.append(("trash", "Trash", "Trash", None, "view", "trash"))
    for fid, en, mm in (("usage", "Usage", "AI သုံးစွဲမှု"), ("team", "Team", "အဖွဲ့"), ("charts", "Charts", "ဇယားပုံများ")):
        try:                                                     # office24 · M: off unless its flag is on AND it is ready
            if feature_ready(fid, G):
                out.append((fid, en, mm, None, "view", fid))
        except Exception:  # noqa: BLE001
            pass
    if callable(G.get("_rfo_open_substep")):
        out.append(("export", "Export", "ထုတ်ယူရန်", None, "sub", "3.5"))
    if go:
        out.append(("account", "Account", "အကောင့်", None, "page", NAV_USER_PAGES[0] if NAV_USER_PAGES else "Profile"))
    out.append(("help", "Help", "အကူအညီ", None, "view", "help"))
    return out


def render_backstage(G) -> None:
    """The File screen. Drawn over the whole window; the back arrow (or any item that opens a page) closes it."""
    G = G if isinstance(G, dict) else {}
    ss = st.session_state
    items = backstage_items(G)
    views = [it[5] for it in items if it[4] == "view"] + ["home"]   # "home" = the start view File opens on
    view = ss.get(_BS_VIEW) if ss.get(_BS_VIEW) in views else "home"
    with st.container(key="rfo_bs", horizontal=True):
        with st.container(key="rfo_bs_side"):
            st.button(" ", key="rfo_bs_back", icon=":material/arrow_circle_left:", on_click=_bs_close)
            for iid, en, mm, icon, kind, arg in items:
                if kind == "sep":
                    st.markdown('<div class="rfo-bs-sep"></div>', unsafe_allow_html=True)
                    continue
                on = kind == "view" and arg == view
                k = ("rfo_bson_" if on else "rfo_bsi_") + iid
                if kind == "view":
                    st.button(L(en, mm), key=k, icon=icon, on_click=_bs_view, args=(arg,))
                elif kind == "page":
                    st.button(L(en, mm), key=k, icon=icon, on_click=_bs_page, args=(G, arg))
                else:
                    st.button(L(en, mm), key=k, icon=icon, on_click=_m16_sub, args=(G, arg))
        with st.container(key="rfo_bs_main"):
            if view in ("usage", "team", "charts") or (view == "templates" and feature_ready("templates_apply", G)):
                feature_view(view, G)                            # office24 · M (flags, default off)
            elif view == "templates":
                # office25: the "browse only" note is stale — since app.py office24, "Use this starter"
                # fills the starter into its step (empty fields only, never overwrites what you wrote)
                # and saves with that step's own save helper; the filled sections then show on the step
                # page as a checklist to write in and save (_render_template_checklist). The choice is
                # left in session_state for app.py to consume — never popped here.
                _live = templates_apply_live()
                st.markdown('<div class="rfo-bs-h1">' + _esc(L("Templates", "Templates")) + "</div>", unsafe_allow_html=True)
                st.markdown('<p class="rfo-bs-note">' + _esc(L(
                    "'Use this starter' fills the starter's sections into its step — empty fields only, "
                    "never overwrites what you already wrote — and saves with that step's own save. "
                    "The filled sections then show on the step page as a checklist you can write in and save.",
                    "‘Use this starter’ က starter ရဲ့ အပိုင်းတွေကို သက်ဆိုင်ရာ step ထဲ ထည့်ပေးတယ် — ဗလာနေရာတွေပဲ ဖြည့်တယ်၊ "
                    "ရေးပြီးသားကို ဘယ်တော့မှ မဖျက်ဘူး — ပြီးတော့ အဲဒီ step ရဲ့ Save နဲ့ သိမ်းတယ်။ ထည့်ပြီးတဲ့ အပိုင်းတွေကို "
                    "step စာမျက်နှာမှာ checklist အနေနဲ့ မြင်ရပြီး ကိုယ်တိုင် ရေးပြီး Save လုပ်နိုင်တယ်။") if _live else L(
                    "Browse only for now: 'Use this starter' only remembers the choice — it does not fill anything into "
                    "the proposal, screener, discussion guide or report yet. Applying a starter into a step needs the app hook (see report).",
                    "အခု ဖတ်ကြည့်ရုံပဲ: 'Use this starter' က ရွေးချယ်မှုကို မှတ်ထားရုံပဲ — proposal၊ screener၊ discussion guide၊ report ထဲကို ဘာမှ ဖြည့်မပေးသေးဘူး။ Step တစ်ခုထဲကို starter ထည့်ဖို့ app hook လိုတယ်။"))
                    + "</p>", unsafe_allow_html=True)
                mod = templates_module()
                if mod is not None:
                    mod.render_templates_page(st)
            elif view == "info":
                _bs_info(G)
            elif view == "timeline":
                cur = G["current_project"]() if callable(G.get("current_project")) else ""
                st.markdown('<div class="rfo-bs-h1">' + _esc(L("Timeline", "အချိန်ဇယား")) + " — " + _esc(project_display(cur)) + "</div>", unsafe_allow_html=True)
                office21_module("rf_timeline").render_timeline_page(st, G, L)
            elif view == "trash":
                cur = G["current_project"]() if callable(G.get("current_project")) else ""
                st.markdown('<div class="rfo-bs-h1">' + _esc(L("Trash", "Trash")) + " — " + _esc(project_display(cur)) + "</div>", unsafe_allow_html=True)
                office21_module("rf_trash").render_trash_page(st, G, L)
            elif view == "help":
                ver = str(ss.get("_rfo_user_tip") or "")
                ver = ver.split(" · ")[-1] if " · " in ver else ""
                st.markdown('<div class="rfo-bs-h1">' + _esc(L("Help", "အကူအညီ")) + "</div>", unsafe_allow_html=True)
                _help_body("guide", ver)
            elif view == "open":
                st.markdown('<div class="rfo-bs-h1">' + _esc(L("Open", "ဖွင့်ရန်")) + "</div>", unsafe_allow_html=True)
                st.markdown('<span class="rfo-bs-tab">' + _esc(L("Projects", "Project များ")) + "</span>", unsafe_allow_html=True)
                _bs_project_list(G)
            else:
                en, mm = bs_greeting(_bs_now().hour)
                st.markdown('<div class="rfo-bs-h1">' + _esc(L(en, mm)) + "</div>", unsafe_allow_html=True)
                if callable(G.get("_rfo_goto")):
                    st.markdown('<div class="rfo-bs-h2" style="border-top:0;padding-top:0">' + _esc(L("New", "အသစ်")) + "</div>", unsafe_allow_html=True)
                    with st.container(key="rfo_bs_new", horizontal=True):
                        st.button(L("Blank project", "Project အလွတ်"), key="rfo_bs_blank", icon=":material/add:",
                                  on_click=_bs_page, args=(G, "New Project"))
                st.markdown('<span class="rfo-bs-tab">' + _esc(L("Recent", "မကြာသေးခင်က")) + "</span>", unsafe_allow_html=True)
                _bs_project_list(G, limit=8)


_shell_ribbon_pre16 = shell_ribbon


def shell_ribbon(groups, key: str = "rfo_rib") -> None:
    """office16: the page's own ribbon — or, while a menu tab (Review / Files / View / Help) is open, that
    menu's groups. Tools are drawn by the same code as before (no dead buttons)."""
    menu = menu_current()
    try:
        groups = ribbon19(groups)                                # office19
    except Exception:  # noqa: BLE001 — never lose the ribbon over a label
        pass
    shown = groups
    try:                                                         # office21 · item 26: keep a trash copy on delete
        _tm = office21_module("rf_trash")
        if _tm is not None:
            _tm.install(_m16_app(groups))
    except Exception:  # noqa: BLE001
        pass
    if menu == MENU_FILE[0]:
        _shell_ribbon_pre16(groups, key)
        try:
            render_backstage(_m16_app(groups))
        except Exception:  # noqa: BLE001 — the backstage must never take the page down
            st.session_state[_MENU_KEY] = None
        return
    if menu:
        try:
            mg = menu_groups(menu, _m16_app(groups), page=st.session_state.get("page"))
        except Exception:  # noqa: BLE001
            mg = []
        if mg:
            shown = mg
        else:
            st.session_state[_MENU_KEY] = None
    _shell_ribbon_pre16(shown, key)
    kind = st.session_state.pop(_MENU_HELP, None)
    if kind:
        _help_card(kind)


# ================= office21 =================================================================================
# J1 · File screen: the side item "Home" closes the File screen and opens the Dashboard (see backstage_items).
# J2 · language button: the Myanmar label gets its own room — title bar: wider button, taller line box, nothing
#      clipped; View ribbon "Language" tool: a clear gap under the icon, a taller line box and no line clamp, so
#      the tall Myanmar letters are not cut by the label box or touched by the icon. Glyph shapes are untouched.
_SHELL21_CSS = """
[data-testid="stDialog"] .rfh{max-height:calc(100vh - 13rem);overflow-y:auto;padding-right:.4rem}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_0"] button{min-width:5.6rem!important;padding:0 1rem!important;overflow:visible!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_0"] button>div,.st-key-rfo_tools [class*="st-key-rfo_ntabx_0"] button>div>span{overflow:visible!important;height:auto!important;max-height:none!important}
.st-key-rfo_tools [class*="st-key-rfo_ntabx_0"] button p{font-size:.929rem!important;line-height:2!important;padding:0 .143rem!important}
.st-key-rfo_rib .st-key-rfo_rt_m_lang button>div>span{gap:.5rem!important}
.st-key-rfo_rib .st-key-rfo_rt_m_lang button>div,.st-key-rfo_rib .st-key-rfo_rt_m_lang button>div>span,.st-key-rfo_rib .st-key-rfo_rt_m_lang button [data-testid="stMarkdownContainer"]{overflow:visible!important;height:auto!important;max-height:none!important}
.st-key-rfo_rib .st-key-rfo_rt_m_lang button p{font-family:"Noto Sans Myanmar","Pyidaungsu","Myanmar Text","Segoe UI",system-ui,sans-serif!important;display:block!important;-webkit-line-clamp:unset!important;overflow:visible!important;font-size:.857rem!important;line-height:2!important;min-height:0!important;white-space:nowrap!important;padding:0 .143rem!important}
.st-key-rfo_rib .st-key-rfo_rt_m_lang button{min-width:4.6rem!important;overflow:visible!important}
"""
_shell_css_pre21 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office21: the same shell CSS plus the language-label room (J2). Pure."""
    return _shell_css_pre21(mode) + _SHELL21_CSS


# ================= office22 =================================================================================
# K1 · project name for DISPLAY: a project's folder name can carry the owner's tag in front ("tag -- Name",
#      per-user separation in app.py, ISOLATION_SEP). The title bar, the canvas crumb, the Dashboard heading and
#      the File screen show only "Name". The stored name is never changed — every function still gets the full name.
# K2 · canvas title of 3.2 / 3.3: app.py adds " — <page name>" when a stage-3 sub-step has several sheet tabs.
#      3.2 and 3.3 both live on the page "Data Cleansing", so 3.3 read "3.3 Coding — Data Cleansing". The suffix
#      is dropped for these two sub-steps only (3.1 / 3.4 keep theirs: there the sheet tabs ARE different pages).
# K3 · address bar: the open sub-step id is written to "?rfo=" as soon as the formula line is drawn (top of the
#      run) instead of only at the very end of the run (nav_seen), so on a slow page the address no longer shows
#      the page before. nav_seen() still does the same write at the end (pages without a formula line, cleanup).
_PROJECT_SEP = " -- "            # same text as app.py ISOLATION_SEP (display only)


def project_display(name) -> str:
    """Name to SHOW for a project folder name: the part after the owner's tag. Pure; never used for storage."""
    name = str(name or "")
    if _PROJECT_SEP in name:
        tail = name.split(_PROJECT_SEP, 1)[1].strip()
        return tail or L("No project yet", "Project မရှိသေး")
    return name


def canvas_title_clean(title) -> str:
    """K2: "3.3 Coding — Data Cleansing" -> "3.3 Coding" (3.2 and 3.3 only). Pure."""
    title = str(title or "")
    if title[:4] in ("3.2 ", "3.3 ") and " — " in title:
        return title.split(" — ", 1)[0]
    return title


def crumb_display(crumb) -> str:
    """K1: the crumb ends with " · <project folder name>"; show the display name there. Pure."""
    crumb = str(crumb or "")
    if _PROJECT_SEP in crumb and " · " in crumb:
        head, tail = crumb.rsplit(" · ", 1)
        if _PROJECT_SEP in tail:
            return head + " · " + project_display(tail)
    elif _PROJECT_SEP in crumb and " · " not in crumb and " › " not in crumb:
        return project_display(crumb)        # office24: Profile / New project pages — the crumb IS the project name
    return crumb


_shell_title_pre22 = shell_title
_frame_begin_pre22 = frame_begin
_render_dashboard_pre22 = render_dashboard
_shell_formula_pre22 = shell_formula


def shell_title(project: str, *args, **kwargs) -> None:
    """office22: the same title bar; the project is shown without the owner's tag (K1)."""
    _shell_title_pre22(project_display(project), *args, **kwargs)


def frame_begin(crumb: str = "", title: str = "", *args, **kwargs):
    """office22: the same frame; crumb without the owner's tag (K1), 3.2 / 3.3 title without the page name (K2)."""
    return _frame_begin_pre22(crumb_display(crumb), canvas_title_clean(title), *args, **kwargs)


def render_dashboard(project: str, *args, **kwargs):
    """office22: the same Dashboard; its heading shows the project without the owner's tag (K1)."""
    return _render_dashboard_pre22(project_display(project), *args, **kwargs)


def shell_formula(ref: str, text: str, right: str = "") -> None:
    """office22: the same formula line; when `ref` is a sub-step id the address is marked now (K3)."""
    _shell_formula_pre22(ref, text, right)
    try:
        if str(ref) in SUBSTEP_IDS and st.session_state.get("page") not in (None, "Dashboard"):
            qp = st.query_params
            if qp.get(_NAV_URL) != str(ref):
                qp[_NAV_URL] = str(ref)
    except Exception:  # noqa: BLE001
        pass


# K4 · dark mode only (seen locally in office22): three things could not be read on the dark surface —
#      (a) the plain (secondary) buttons inside a page / the File screen kept Streamlit's dark label,
#      (b) the date boxes (File > Timeline): placeholder, typed date and calendar icon,
#      (c) the small green crumb above the canvas title. Colours come from the dark palette; light mode untouched.
_SHELL22_DARK = """
.stApp .st-key-rfo_canvas_b button[data-testid="stBaseButton-secondary"]:not(:disabled),.stApp .st-key-rfo_bs_main button[data-testid="stBaseButton-secondary"]:not(:disabled),.stApp .st-key-rfo_bs_main button[data-testid="stBaseButton-secondaryFormSubmit"]:not(:disabled){color:var(--rfo-text)!important;border-color:var(--rfo-line)!important;background:var(--rfo-chrome)!important}
.stApp .st-key-rfo_canvas_b button[data-testid="stBaseButton-secondary"]:not(:disabled) p,.stApp .st-key-rfo_bs_main button[data-testid="stBaseButton-secondary"]:not(:disabled) p,.stApp .st-key-rfo_bs_main button[data-testid="stBaseButton-secondaryFormSubmit"]:not(:disabled) p{color:var(--rfo-text)!important}
.stApp .st-key-rfo_canvas_b button[data-testid="stBaseButton-secondary"]:disabled p,.stApp .st-key-rfo_bs_main button[data-testid="stBaseButton-secondary"]:disabled p{color:var(--rfo-muted)!important}
.stApp [data-testid="stDateInput"] input{color:var(--rfo-text)!important;-webkit-text-fill-color:var(--rfo-text)!important}
.stApp [data-testid="stDateInput"] input::placeholder{color:var(--rfo-muted)!important;-webkit-text-fill-color:var(--rfo-muted)!important;opacity:1!important}
.stApp [data-testid="stDateInputField"],.stApp [data-testid="stDateInputField"] *{color:var(--rfo-text)!important;-webkit-text-fill-color:var(--rfo-text)!important}
.stApp [data-testid="stDateInputField"] [aria-valuetext="Empty"],.stApp [data-testid="stDateInputField"] [data-placeholder="true"]{color:var(--rfo-muted)!important;-webkit-text-fill-color:var(--rfo-muted)!important}
.stApp [data-testid="stDateInput"] button{color:var(--rfo-muted)!important}
.stApp [data-testid="stDateInput"] svg{fill:var(--rfo-muted)!important;color:var(--rfo-muted)!important}
.rfo-canvas-h .rfo-crumb{color:var(--rfo-green3)!important}
"""
_shell_css_pre22 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office22: the same shell CSS; in dark mode also the three readability rules (K4). Pure."""
    return _shell_css_pre22(mode) + (_SHELL22_DARK if str(mode or "").lower() == "dark" else "")


# ================= office24 =================================================================================
# L1 · project names for display in LISTS: project_labels() gives every stored folder name its display name
#      (project_display) and keeps two projects apart when their display names are the same — the owner's tag
#      is then added in brackets ("Tea (tester_one)"); a name without a tag stays as it is. Used by the File >
#      Open / Recent list and by the Dashboard "Open project" box.
# L2 · the Dashboard "Open project" box is drawn by app.py (st.selectbox, key "rfo_open_project") with the
#      stored folder names as options and no label function. While app.py is not changed, the same box gets a
#      label function here: st.selectbox is wrapped for THIS ONE KEY only, and only when the caller gave no
#      format_func of its own. Options and the selected value stay the stored names, so the app's own switch
#      (project_select_target) works exactly as before. Every other selectbox goes straight through.
#      Once app.py passes format_func=rfo.project_label_func(options) itself, this wrapper does nothing.
# L3 · File screen side list: an item changes its key when it becomes the open one, so for a moment the old
#      copy (still on screen from the run before) and the new copy were both shown — "Trash" twice. Seen on
#      every click with a DOM probe (harness24/dup_probe.py). Same cure as the top tabs (office15 G2) and the
#      sheet tabs (office14): a left-over item is taken out as soon as this run has drawn one item.
# L4 · end of page, measured on every page at 1280x827 (harness24/pad_probe.py): sub-step pages, Profile and
#      New project end 11-13px above the topmost fixed bar — fine. The Dashboard did not: it has no work frame
#      (so no 2.1rem under it) and no sheet tabs (so page padding .9rem = 13px), but the status bar is 29px
#      high — the last line of the page (the app's own boxes under the Continue button) sat under the bar.
#      Pages without a work frame and without sheet tabs now keep 3.4rem (48px) at the end.
# L5 · Profile / New project: the crumb above the title is the project name alone — shown without the tag.
def project_labels(names) -> dict:
    """{stored name: label to show}. Labels are unique: equal display names get the owner's tag in brackets,
    and if that is still not unique the stored name itself is shown. Pure."""
    names = [str(n) for n in (names or [])]
    disp = {n: project_display(n) for n in names}
    count = {}
    for n in set(names):
        count[disp[n]] = count.get(disp[n], 0) + 1
    out = {}
    for n in names:
        lab = disp[n]
        if count.get(lab, 0) > 1 and _PROJECT_SEP in n:
            lab = lab + " (" + n.split(_PROJECT_SEP, 1)[0].strip() + ")"
        out[n] = lab
    seen = {}
    for n in set(names):
        seen[out[n]] = seen.get(out[n], 0) + 1
    for n in names:
        if seen.get(out[n], 0) > 1:
            out[n] = n
    return out


def project_label_func(options):
    """format_func for a project selectbox: stored name -> unique display label. Pure."""
    labels = project_labels(options)
    return lambda n: labels.get(str(n), project_display(n))


_PROJECT_BOX_KEYS = ("rfo_open_project",)


def _selectbox24(label, options=(), *args, **kwargs):
    """st.selectbox, plus display labels for the Dashboard project box (L2). Anything else: unchanged."""
    try:
        if kwargs.get("key") in _PROJECT_BOX_KEYS and "format_func" not in kwargs and len(args) < 2:
            kwargs["format_func"] = project_label_func(list(options))
    except Exception:  # noqa: BLE001 — never lose the box over a label
        kwargs.pop("format_func", None)
    return getattr(st, "_rfo24_selectbox_orig")(label, options, *args, **kwargs)


def install_project_box() -> bool:
    """Wrap st.selectbox once per process. The original is kept on the streamlit module itself, so calling
    this again (or loading this file again) only swaps in the newest wrapper around the same original."""
    try:
        if not callable(getattr(st, "_rfo24_selectbox_orig", None)):
            st._rfo24_selectbox_orig = st.selectbox
        st.selectbox = _selectbox24
        return True
    except Exception:  # noqa: BLE001
        return False


install_project_box()

# M · wiring points for the other developer's four features (items 20, 22, 24, 25). ALL OFF by default: with a
#     flag off nothing of that feature is drawn or imported. With a flag on, the item is still shown only when
#     (1) its module imports and (2) its data / app hook is really there — otherwise it stays hidden, so the
#     menu never offers a page that would be empty or a button that does nothing.
#       RFO_MENU_USAGE            File > Usage   rf_usage.render_usage_page(st, log_path=<project>/notes/usage_log.json)
#                                 shown when that log holds at least one record (written by app.py's recording hook)
#       RFO_MENU_TEAM             File > Team    rf_team.render_team_page(st, members, current_user_email, team_path)
#                                 shown when <project>/notes/team.json holds at least one member, app.py has
#                                 current_user_email(), and app.py has the save function named in RFO_TEAM_SAVE_FN
#                                 (called as fn(members) after the page's own add / remove — the module never saves)
#       RFO_MENU_CHARTS           File > Charts  rf_charts.render_charts_page(st, rows=<rows>)
#                                 shown when app.py has the row function named in RFO_CHARTS_ROWS_FN and it
#                                 returns at least one well-formed row (rf_charts.validate_rows)
#       RFO_TEMPLATES_APPLY       File > Templates goes through feature_view (same page, plain heading) instead
#                                 of the browse branch; shown that way only when the flag is on AND apply is live.
#                                 office25: apply needs NO app function — app.py office24 consumes
#                                 session_state["template_chosen"] itself (_apply_template_choice: fill-empty-only,
#                                 saved with the step's own save helper). The "(browse)" label and the browse-only
#                                 note are gone whenever apply is live, flag or no flag.
#     For a test without editing this file: environment RFO_FEATURES="usage,team,charts,templates_apply".
RFO_MENU_USAGE = False
RFO_MENU_TEAM = False
RFO_MENU_CHARTS = False
RFO_TEMPLATES_APPLY = False
RFO_TEAM_SAVE_FN = "team_save_members"          # name of app.py's saver — set to the real name when it exists
RFO_CHARTS_ROWS_FN = "charts_survey_rows"       # name of app.py's row feed — set to the real name when it exists
RFO_TEMPLATES_APPLY_FN = "template_apply"       # office25: OBSOLETE — app.py office24 consumes session_state["template_chosen"]
                                                  # itself (_apply_template_choice); no app function is called. Kept so
                                                  # nothing that still names it breaks.
_FEATURE_FLAGS = {"usage": "RFO_MENU_USAGE", "team": "RFO_MENU_TEAM", "charts": "RFO_MENU_CHARTS",
                  "templates_apply": "RFO_TEMPLATES_APPLY"}
_FEATURE_MODULES = {"usage": "rf_usage", "team": "rf_team", "charts": "rf_charts", "templates_apply": "rf_templates"}


def feature_on(fid: str) -> bool:
    """Is the flag of this feature on (constant, or named in the RFO_FEATURES environment variable)?"""
    import os as _os
    if bool(globals().get(_FEATURE_FLAGS.get(fid, ""), False)):
        return True
    return fid in [x.strip() for x in (_os.environ.get("RFO_FEATURES") or "").split(",") if x.strip()]


def _feature_notes_file(G, name):
    import os as _os
    nd = G.get("NOTES_DIR") if isinstance(G, dict) else None
    return _os.path.join(str(nd), name) if nd is not None else ""


def feature_data(fid: str, G):
    """What the feature's page needs, read with the feature's own loader — or None when it is not there.
    usage: the log records · team: the member list · charts: the rows · templates_apply: True when apply is live
    (office25: no app function — app.py consumes the choice itself)."""
    G = G if isinstance(G, dict) else {}
    mod = office21_module(_FEATURE_MODULES[fid])
    if mod is None:
        return None
    if fid == "usage":
        recs = mod.load_usage(_feature_notes_file(G, "usage_log.json"))
        return recs or None
    if fid == "team":
        if not callable(G.get("current_user_email")) or not callable(G.get(RFO_TEAM_SAVE_FN)):
            return None
        members = mod.load_team(_feature_notes_file(G, "team.json"))
        return members or None
    if fid == "charts":
        fn = G.get(RFO_CHARTS_ROWS_FN)
        if not callable(fn):
            return None
        kept = mod.validate_rows(fn() or [])[0]
        return kept or None
    if fid == "templates_apply":
        # office25: no app function is needed any more — app.py office24 consumes
        # st.session_state["template_chosen"] itself (_apply_template_choice). Ready = module + starters.
        return True if templates_apply_live() else None
    return None


def feature_ready(fid: str, G) -> bool:
    """Flag on AND module there AND data / hook there. Never raises."""
    try:
        return bool(fid in _FEATURE_FLAGS and feature_on(fid) and feature_data(fid, G) is not None)
    except Exception:  # noqa: BLE001
        return False


def feature_view(fid: str, G) -> None:
    """Draw one of the four pages inside the File screen. Only called when feature_ready() said yes."""
    G = G if isinstance(G, dict) else {}
    data = feature_data("templates_apply" if fid == "templates" else fid, G)
    if fid == "usage":
        office21_module("rf_usage").render_usage_page(st, records=data, log_path=_feature_notes_file(G, "usage_log.json"))
    elif fid == "team":
        new = office21_module("rf_team").render_team_page(st, members=list(data), current_user_email=G["current_user_email"](),
                                                          team_path=_feature_notes_file(G, "team.json"))
        st.session_state.pop("team_member_added", None)
        if isinstance(new, list) and new != list(data):          # the page added / removed someone: the app saves
            G[RFO_TEAM_SAVE_FN](new)
            st.rerun()
    elif fid == "charts":
        office21_module("rf_charts").render_charts_page(st, rows=data)
    elif fid == "templates":
        # office25: just render the page. The choice stays in session_state["template_chosen"] for app.py
        # (_apply_template_choice) to consume once — popping it here would stop the apply, and there is
        # no app function to call any more. The flag only decides whether this branch (same page, plain
        # heading) is used instead of the browse branch above.
        st.markdown('<div class="rfo-bs-h1">' + _esc(L("Templates", "Templates")) + "</div>", unsafe_allow_html=True)
        templates_module().render_templates_page(st)


_SHELL24_CSS = """
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"]:not(:has(.st-key-rfo_sheets button)):not(:has(.st-key-rfo_work)),.stApp [data-testid="stMain"] .block-container:not(:has(.st-key-rfo_sheets button)):not(:has(.st-key-rfo_work)){padding-bottom:3.4rem!important}
.st-key-rfo_bs_side:has([data-testid="stElementContainer"]:not([data-stale="true"]) button) [data-testid="stElementContainer"][data-stale="true"]{display:none!important}
"""
_shell_css_pre24 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office24: the same shell CSS plus L3 / L4. Pure."""
    return _shell_css_pre24(mode) + _SHELL24_CSS


# ================= office26 =================================================================================
# N1 · one status per sub-step, everywhere. The page header (pill + Summary pane) reads the app's
#      _s1/_s2/_s3_substep_state(): done / started / not started. File > Info used to print only Done / Not
#      done, and the Dashboard map called the first open sub-step "In progress" even with nothing saved. Both
#      now read the same three states from the same functions (step_states), so the three places agree.
# N2 · File screen: a page shows only its own content. While the app redraws (slow on the hosted app) the
#      leftovers of the page before (e.g. Timeline's "Set deadlines" under Trash) stayed visible: hidden now.
# N3 · File screen: the step / Dashboard body under the File screen is not drawn (display:none) while it is
#      open — nothing of the step shows through, scrolls behind, or is read out with the File page.
# N4 · a new session whose address names a sub-step (?rfo=1.2 — a direct link, or a reload) opens that
#      sub-step straight away, once, instead of the Dashboard with a "session restarted" note
#      (RFO_RESUME_AUTO; set False to get the note back). If opening fails the note is shown as before.
# N5 · first run of a session: an "Opening…" card until the run has finished drawing (_SPLASH26, added to
#      the one style element nav_veil already writes). office27: the old rule hid the card as soon as the
#      title bar was drawn — but the slow part of a first run (the Drive sync, app.py ~11238) comes AFTER
#      the title bar, so the card never showed (live: ~20 s white + spinner; local slow harness: never
#      seen). Now it shows once the title bar exists and hides when the status bar (drawn at the end of
#      the run) appears. It still never covers the sign-in screen (no title bar there) or an error box,
#      and takes no clicks.
_SPLASH26 = ('.stApp:has(.rfo-title):not(:has(.rfo-status)):not(:has([data-testid="stException"]))'
             '::before{content:"%s";position:fixed;inset:0;'
             'display:grid;place-items:center;font:600 1.05rem/1.4 system-ui,sans-serif;color:#0f5132;'
             'background:#f3f6f4;z-index:5;pointer-events:none}')
_STEP_STATE_FNS = ((1, "_s1_substep_state"), (2, "_s2_substep_state"), (3, "_s3_substep_state"))
_STEP_STATES_KEY = "_rfo_step_states26"


def step_states(G) -> dict:
    """{sub-step id: (state, summary EN, summary MM)} with state done / now / todo, from the app's own
    state functions (the ones the page header uses). Empty dict when they are not there. Never raises."""
    out = {}
    G = G if isinstance(G, dict) else {}
    try:
        for n, fn_name in _STEP_STATE_FNS:
            fn = G.get(fn_name)
            if not callable(fn):
                return {}
            ids = [sid for sid in SUBSTEP_IDS if sid.startswith(str(n) + ".")]
            rows = list(fn())
            if len(rows) != len(ids):
                return {}
            for sid, row in zip(ids, rows):
                out[sid] = ("done" if row[0] else ("now" if row[1] else "todo"), str(row[2] or ""), str(row[3] or ""))
    except Exception:  # noqa: BLE001
        return {}
    return out


def step_state_cached(sid):
    """State of one sub-step as computed for this run (shell_ribbon), or None when not known."""
    try:
        row = (st.session_state.get(_STEP_STATES_KEY) or {}).get(str(sid))
        return row[0] if row else None
    except Exception:  # noqa: BLE001
        return None


def step_state_label(state: str) -> str:
    return {"done": L("Done", "ပြီး"), "now": L("In progress", "လုပ်နေဆဲ")}.get(state, L("Not started", "မစရသေး"))


def _bs_info(G) -> None:
    """office26: File > Info — the same three states (and the same 'saved so far' line) as the page header."""
    cur = G["current_project"]() if callable(G.get("current_project")) else ""
    st.markdown('<div class="rfo-bs-h1">' + _esc(L("Info", "အချက်အလက်")) + " — " + _esc(project_display(cur)) + "</div>", unsafe_allow_html=True)
    try:
        subs = G["substep_status"]()
        summ = progress_summary(subs)
        states = step_states(G)
        rows = []
        for s in subs:
            sid = str(s[0])
            stt = states.get(sid)
            state = "done" if s[3] else ((stt[0] if stt[0] != "done" else "todo") if stt else "todo")
            if stt:
                label = step_state_label(state)
                saved = L(stt[1], stt[2])
            else:                                                # the app's state functions are not there: old wording
                label = L("Done", "ပြီးပြီ") if s[3] else L("Not done", "မပြီးသေး")
                saved = ""
            rows.append("<tr><td>" + _esc(sid) + " " + _esc(L(s[1], s[2])) + '</td><td class="rfo-st26-' + state + '">'
                        + _esc(label) + "</td>" + (("<td>" + _esc(saved) + "</td>") if states else "") + "</tr>")
        st.markdown('<p class="rfo-bs-note">' + _esc(L(f"{summ['done']} of {summ['total']} sub-steps done ({summ['pct']}%) — counted from this project's saved files.",
                                                         f"အဆင့်ခွဲ {summ['total']} ခုမှာ {summ['done']} ခု ပြီး ({summ['pct']}%) — ဒီ project ရဲ့ သိမ်းထားတဲ့ဖိုင်ကနေ ရေတွက်သည်။"))
                    + '</p><table class="rfo-bs-tbl"><tr><th>' + _esc(L("Sub-step", "အဆင့်ခွဲ")) + "</th><th>"
                    + _esc(L("Status", "အခြေအနေ")) + "</th>"
                    + (("<th>" + _esc(L("Saved so far", "သိမ်းပြီးသား")) + "</th>") if states else "")
                    + "</tr>" + "".join(rows) + "</table>", unsafe_allow_html=True)
    except Exception:  # noqa: BLE001
        pass
    try:
        _bs_rename(G, cur)                                       # office21 · item 28
    except Exception:  # noqa: BLE001
        pass


_shell_ribbon_pre26 = shell_ribbon


def shell_ribbon(groups, key: str = "rfo_rib") -> None:
    """office26: the same ribbon. On the Dashboard the sub-step states are read once for this run, so the
    map marks each sub-step by the page-header rule (N1). Other pages: nothing extra is read."""
    try:
        if st.session_state.get("page") == "Dashboard":
            st.session_state[_STEP_STATES_KEY] = step_states(_m16_app(groups))
        else:
            st.session_state.pop(_STEP_STATES_KEY, None)
    except Exception:  # noqa: BLE001
        pass
    _shell_ribbon_pre26(groups, key)


RFO_RESUME_AUTO = True
_nav_resume_note_pre26 = nav_resume_note


def nav_resume_note(valid, on_open, label=None, key: str = "rfo_resume") -> None:  # noqa: D401
    """office26 (N4): open the sub-step / page named in the address of a NEW session straight away — once per
    session; the note with its two buttons stays as the fallback (flag off, or the open did not work)."""
    ss = st.session_state
    page = ss.get("_rfo_resume")
    go = False
    try:
        if (RFO_RESUME_AUTO and page and page != "Dashboard" and callable(on_open) and not ss.get("_rfo_resume_auto26")
                and ss.get("page") == "Dashboard" and (page in SUBSTEP_IDS or page in valid)):
            ss["_rfo_resume_auto26"] = True
            on_open(page)
            go = ss.get("page") != "Dashboard"
    except Exception:  # noqa: BLE001
        go = False
    if go:
        ss["_rfo_resume"] = ""
        st.rerun()
    _nav_resume_note_pre26(valid, on_open, label, key)


# N6 · Team (item 22), following app.py office25 (dee7191d). app.py now owns the whole Team page:
#        _render_team_section()   loads NOTES_DIR/team.json (rfteam.load_team), draws rf_team.render_team_page
#                                 with current_user_email(), saves with rfteam.save_team when the list changed,
#                                 flashes "Team saved." and reruns. Module handle in app.py: rfteam.
#      So File > Team only has to call that one function — no member list, no save function, is passed.
#      It is drawn in the Dashboard body today (expander "Team"). rf_team uses fixed widget keys (team_new_name,
#      team_new_email, team_new_role, team_add_btn, team_remove_pick, team_remove_btn), and the Dashboard body
#      is still run under the File screen — so the menu item and the expander must never exist together.
#      The menu item therefore appears only when ALL of these hold:
#        RFO_MENU_TEAM is True (here) · rf_team imports · app.py has _render_team_section() ·
#        app.py says the expander is gone by defining  RFO_TEAM_IN_MENU = True.
RFO_TEAM_SECTION_FN = "_render_team_section"
RFO_TEAM_APP_MARK = "RFO_TEAM_IN_MENU"
RFO_TEAM_SAVE_FN = RFO_TEAM_SECTION_FN            # old name kept; the saver now lives inside that function
_feature_data_pre26 = feature_data
_feature_view_pre26 = feature_view


def feature_data(fid: str, G):
    """office26: Team is ready when app.py's own Team section is there and app.py marked the expander as gone."""
    if fid == "team":
        G = G if isinstance(G, dict) else {}
        if office21_module("rf_team") is None or not callable(G.get(RFO_TEAM_SECTION_FN)) or G.get(RFO_TEAM_APP_MARK) is not True:
            return None
        return True
    return _feature_data_pre26(fid, G)


def feature_view(fid: str, G) -> None:
    """office26: File > Team draws app.py's own section (it loads, saves and reruns by itself)."""
    if fid == "team":
        G = G if isinstance(G, dict) else {}
        cur = G["current_project"]() if callable(G.get("current_project")) else ""
        st.markdown('<div class="rfo-bs-h1">' + _esc(L("Team", "အဖွဲ့")) + " — " + _esc(project_display(cur)) + "</div>", unsafe_allow_html=True)
        G[RFO_TEAM_SECTION_FN]()
        return
    _feature_view_pre26(fid, G)


_SHELL26_CSS = """
[class*="st-key-rfo_mscur_"] button{border-color:var(--rfo-gold)!important;background:var(--rfo-gold-soft)!important}
[class*="st-key-rfo_mscur_"] button p{font-weight:700!important}
[class*="st-key-rfo_mscur_"] button>div>span::before{border-color:var(--rfo-gold);color:var(--rfo-gold)}
.rfo-bs-tbl td.rfo-st26-done{color:var(--rfo-fx-ink,var(--rfo-green));font-weight:700}
.rfo-bs-tbl td.rfo-st26-now{font-weight:700}
.rfo-bs-tbl td.rfo-st26-todo{color:var(--rfo-muted)}
.st-key-rfo_bs_main:has([data-testid="stElementContainer"]:not([data-stale="true"])) [data-stale="true"]{display:none!important}
[data-testid="stMainBlockContainer"]:has(.st-key-rfo_bs)>[data-testid="stVerticalBlock"]>[data-testid="stLayoutWrapper"]:not(:has(.st-key-rfo_bs)),[data-testid="stMainBlockContainer"]:has(.st-key-rfo_bs)>[data-testid="stVerticalBlock"]>[data-testid="stElementContainer"]:not(:has(style)){display:none!important}
"""
_shell_css_pre26 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office26: the same shell CSS plus N1 (map mark, Info colours), N2 and N3. Pure."""
    return _shell_css_pre26(mode) + _SHELL26_CSS


# ================= office31 =================================================================================
# P · PAGE BODIES in the Office look ("no more old page bodies inside the Office frame"). CSS only, from this
#     file only: everything a sub-step page draws inside the work frame (.st-key-rfo_canvas_b) — and the same
#     pieces on the Dashboard / File pages — takes the vocabulary of the approved clone
#     (ts-spaces/researchflow-clone/index.html): .sec-title section headings (title + hairline rule), .field
#     inputs (1.5px line, 8px corners, 40px high, green focus ring), table.grid tables (green header row, banded
#     rows, hairlines), .note boxes for messages, .panel headers for expanders, .kpi cards for numbers,
#     .next-btn / .save-btn buttons, .sheet-tab tabs. One 16px spacing system (--r16-*), the existing --rfo-*
#     colours, light and dark. No page structure, wording or widget is changed: what needs app.py is listed for
#     the other developer in REPORT-office31.md.
# Q · 3.3 Quotes grid: long (Myanmar) quotes were cut at the cell edge with no way to read the rest. The grid is
#     drawn by app.py (st.data_editor, key "rfo_coded_quotes_editor"); it is wrapped here for THIS ONE KEY only
#     (same way as the project box, office24 L2): rows are three lines high so text wraps inside the cell, and
#     an expander under the grid lists every quote in full. Columns, values, editing and saving are untouched —
#     the wrapper passes the caller's DataFrame through and returns the editor's own result.
_B31 = ".stApp .st-key-rfo_canvas_b"
_SHELL31_CSS = """
/* ---- frame corners as in the clone ---- */
.stApp .st-key-rfo_canvas{border-radius:12px!important}
.stApp .st-key-rfo_side{border-radius:12px!important}
/* ---- text ---- */
§ [data-testid="stMarkdownContainer"] p,§ [data-testid="stMarkdownContainer"] li{line-height:1.65}
§ [data-testid="stCaptionContainer"],§ [data-testid="stCaptionContainer"] p{color:var(--rfo-muted)!important;font-size:.84rem!important;line-height:1.55!important}
/* ---- section headings = .sec-title (title, then a hairline to the right edge) ---- */
§ h2,§ h3,§ h4,§ .rf-sec{display:flex!important;align-items:center!important;gap:9px!important;border:0!important;padding:0!important;margin:var(--r16-1,4px) 0 var(--r16-2,8px)!important;color:var(--rfo-head)!important;font-weight:700!important;line-height:1.4!important}
§ h2{font-size:1.06rem!important}
§ h3,§ .rf-sec{font-size:.97rem!important}
§ h4{font-size:.9rem!important}
§ h2::after,§ h3::after,§ h4::after,§ .rf-sec::after{content:"";flex:1 1 auto;min-width:1.5rem;height:1px;background:var(--rfo-line)}
§ h2::before,§ h3::before,§ h4::before,§ .rf-sec::before{content:none!important;display:none!important}
§ h2>span,§ h3>span,§ h4>span{flex:0 1 auto;min-width:0}
§ [data-testid="stHeading"]{margin-top:var(--r16-2,8px)!important}
§ hr{border:0!important;border-top:1px solid var(--rfo-grid)!important;margin:var(--r16-m,16px) 0!important;background:transparent!important}
/* ---- fields = .field ---- */
§ [data-testid="stWidgetLabel"] p,§ [data-testid="stWidgetLabel"] label{font-size:.82rem!important;font-weight:700!important;color:var(--rfo-tab-text)!important}
§ [data-baseweb="input"],§ [data-baseweb="textarea"],§ [data-baseweb="select"]>div,§ [data-testid="stNumberInputContainer"],§ [data-testid="stDateInput"]>div>div{border:1.5px solid var(--rfo-line)!important;border-radius:8px!important;background:var(--rfo-surface)!important;box-shadow:none!important}
§ [data-baseweb="input"] [data-baseweb="base-input"],§ [data-baseweb="textarea"] [data-baseweb="base-input"],§ [data-testid="stNumberInputContainer"] [data-baseweb="input"]{border:0!important;border-radius:7px!important;background:transparent!important;box-shadow:none!important}
§ [data-baseweb="input"],§ [data-baseweb="select"]>div,§ [data-testid="stNumberInputContainer"]{min-height:40px!important}
§ [data-baseweb="input"] input,§ [data-baseweb="textarea"] textarea{color:var(--rfo-text)!important;padding:9px 11px!important}
§ [data-baseweb="input"]:focus-within,§ [data-baseweb="textarea"]:focus-within,§ [data-baseweb="select"]>div:focus-within,§ [data-testid="stNumberInputContainer"]:focus-within{border-color:var(--rfo-green3)!important;box-shadow:0 0 0 3px rgba(25,135,84,.15)!important}
§ [data-testid="stNumberInputContainer"] button{border-radius:0!important;border:0!important;background:transparent!important;min-height:0!important}
§ [data-testid="stForm"]{border:0!important;padding:0!important;background:transparent!important;border-radius:0!important}
§ [data-testid="stFileUploaderDropzone"]{border:1.5px dashed var(--rfo-green3)!important;border-radius:8px!important;background:var(--rfo-pane)!important;padding:var(--r16-m,16px)!important}
§ [data-testid="stFileUploaderDropzone"] button{border-radius:8px!important}
§ [data-testid="stCheckbox"] label p,§ [data-testid="stRadio"] label p{font-size:.9rem!important;font-weight:400!important;color:var(--rfo-text)!important}
§ [data-testid="stRadio"] [role="radiogroup"]{gap:var(--r16-2,8px) var(--r16-m,16px)!important}
§ [data-testid="stProgress"] [role="progressbar"]>div{height:10px!important;border-radius:99px!important;background:var(--rfo-tab-idle)!important}
§ [data-testid="stProgress"] [role="progressbar"]>div>div{background:linear-gradient(90deg,var(--rfo-green2),var(--rfo-green3))!important;border-radius:99px!important}
/* ---- buttons = .save-btn (plain) and .next-btn (main) ---- */
§ button[data-testid="stBaseButton-secondary"],§ button[data-testid="stBaseButton-secondaryFormSubmit"],§ [data-testid="stDownloadButton"] button,§ [data-testid="stPopover"] button,§ [data-testid="stLinkButton"] a{border-radius:8px!important;border-width:1.5px!important;border-style:solid!important;min-height:38px!important;padding:.3rem 1rem!important;box-shadow:none!important}
§ button[data-testid="stBaseButton-secondary"] p,§ button[data-testid="stBaseButton-secondaryFormSubmit"] p,§ [data-testid="stDownloadButton"] button p,§ [data-testid="stPopover"] button p{font-weight:700!important;font-size:.88rem!important}
§ button[data-testid="stBaseButton-primary"],§ button[data-testid="stBaseButton-primaryFormSubmit"]{background:linear-gradient(90deg,var(--rfo-green),var(--rfo-green2))!important;border:0!important;border-radius:8px!important;min-height:40px!important;padding:.35rem 1.2rem!important;box-shadow:0 3px 10px rgba(15,81,50,.22)!important}
§ button[data-testid="stBaseButton-primary"]:hover,§ button[data-testid="stBaseButton-primaryFormSubmit"]:hover{background:var(--rfo-green)!important}
§ button[data-testid="stBaseButton-primary"] p,§ button[data-testid="stBaseButton-primaryFormSubmit"] p{color:var(--rfo-on-green)!important;font-weight:700!important;font-size:.92rem!important}
§ button:disabled{opacity:.55!important;box-shadow:none!important}
/* ---- messages = .note ---- */
¶ [data-testid="stAlert"]{border-radius:9px!important}
¶ [data-testid="stAlertContainer"]{border-radius:9px!important;border:1px solid var(--rfo-line)!important;padding:10px 13px!important;font-size:.86rem!important;background:var(--rfo-pane)!important;color:var(--rfo-text)!important;box-shadow:none!important}
¶ [data-testid="stAlertContainer"] p{font-size:.86rem!important;line-height:1.55!important;color:inherit!important}
¶ [data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]){background:var(--rfo-gold-soft)!important;border-color:var(--rfo-gold-line)!important;color:var(--rfo-gold-ink)!important}
¶ [data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]){background:var(--rfo-sel)!important;border-color:var(--rfo-n31-line,#bcd8c8)!important;color:var(--rfo-n31-ink,#0f5132)!important}
¶ [data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]){background:var(--rfo-sel)!important;border-color:var(--rfo-green3)!important;color:var(--rfo-n31-ink,#0f5132)!important}
¶ [data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]){background:var(--rfo-tag-d-bg)!important;border-color:var(--rfo-red)!important;color:var(--rfo-tag-d-fg)!important}
/* ---- expanders = .panel with a .panel-h header ---- */
¶ [data-testid="stExpander"] details{border:1px solid var(--rfo-line)!important;border-radius:10px!important;background:var(--rfo-surface)!important;overflow:hidden;box-shadow:0 1px 3px rgba(20,50,35,.05)}
¶ [data-testid="stExpander"] summary{background:var(--rfo-panel-h,linear-gradient(90deg,#e6f2eb,#f7faf8))!important;border:0!important;border-left:0!important;border-radius:0!important;padding:.55rem var(--r16-m,16px)!important;font-weight:700!important;color:var(--rfo-head)!important;min-height:0!important}
¶ [data-testid="stExpander"] summary p{font-weight:700!important;font-size:.92rem!important;color:var(--rfo-head)!important}
¶ [data-testid="stExpander"] details[open]>summary{border-bottom:1px solid var(--rfo-grid)!important}
¶ [data-testid="stExpander"] summary:hover{background:var(--rfo-sel)!important}
¶ [data-testid="stExpander"] [data-testid="stExpanderDetails"]{padding:var(--r16-m,16px)!important}
/* ---- numbers = .kpi ---- */
¶ [data-testid="stMetric"]{background:var(--rfo-surface)!important;border:1px solid var(--rfo-line)!important;border-top:1px solid var(--rfo-line)!important;border-radius:12px!important;padding:12px 16px!important;box-shadow:0 1px 3px rgba(20,50,35,.06)}
¶ [data-testid="stMetricLabel"] p{font-size:.82rem!important;color:var(--rfo-muted)!important;font-weight:400!important}
¶ [data-testid="stMetricValue"]{font-size:1.55rem!important;font-weight:700!important;line-height:1.2!important;color:var(--rfo-text)!important}
§ .rf-stat,§ [class*="st-key-rf_card"]{background:var(--rfo-surface)!important;border:1px solid var(--rfo-line)!important;border-top:1px solid var(--rfo-line)!important;border-radius:12px!important;box-shadow:0 1px 3px rgba(20,50,35,.06)!important;padding:12px 16px!important}
§ .rf-stat-value{font-size:1.55rem!important;font-weight:700!important;line-height:1.2!important;color:var(--rfo-text)!important}
§ .rf-stat-label{font-size:.82rem!important;color:var(--rfo-muted)!important}
/* ---- tables = table.grid ---- */
¶ [data-testid="stTable"],¶ [data-testid="stMarkdownContainer"]:has(>table),¶ .rfo-grid-wrap{border:1px solid var(--rfo-line);border-radius:8px;overflow:hidden}
¶ [data-testid="stTable"] table,¶ table.rf-table,¶ [data-testid="stMarkdownContainer"] table{border:0!important;border-collapse:collapse!important;width:100%;margin:0!important;font-size:.88rem}
¶ [data-testid="stTable"] th,¶ table.rf-table th,¶ [data-testid="stMarkdownContainer"] table th{background:var(--rfo-green)!important;color:var(--rfo-on-green)!important;border:0!important;border-right:1px solid rgba(255,255,255,.25)!important;padding:9px 12px!important;font-size:.84rem!important;font-weight:700!important;text-align:left!important;line-height:1.35!important}
¶ [data-testid="stTable"] td,¶ table.rf-table td,¶ [data-testid="stMarkdownContainer"] table td{border:0!important;border-top:1px solid var(--rfo-grid)!important;border-right:1px solid var(--rfo-grid)!important;padding:8px 12px!important;vertical-align:top!important;background:var(--rfo-surface);color:var(--rfo-text)}
¶ [data-testid="stTable"] th:last-child,¶ [data-testid="stTable"] td:last-child,¶ [data-testid="stMarkdownContainer"] table th:last-child,¶ [data-testid="stMarkdownContainer"] table td:last-child{border-right:0!important}
¶ [data-testid="stTable"] tbody tr:nth-child(even) td,¶ [data-testid="stMarkdownContainer"] table tbody tr:nth-child(even) td{background:var(--rfo-band)!important}
¶ [data-testid="stDataFrame"],¶ [data-testid="stDataEditor"]{border:1px solid var(--rfo-line)!important;border-top:1px solid var(--rfo-line)!important;border-radius:8px!important;overflow:hidden!important;--gdg-bg-header:var(--rfo-green);--gdg-bg-header-has-focus:var(--rfo-green2);--gdg-bg-header-hovered:var(--rfo-green2);--gdg-text-header:var(--rfo-on-green);--gdg-text-group-header:var(--rfo-on-green);--gdg-bg-icon-header:var(--rfo-on-green);--gdg-fg-icon-header:var(--rfo-green);--gdg-border-color:var(--rfo-grid);--gdg-horizontal-border-color:var(--rfo-grid);--gdg-accent-color:var(--rfo-green3);--gdg-accent-light:var(--rfo-sel);--gdg-bg-cell:var(--rfo-surface);--gdg-bg-cell-medium:var(--rfo-band);--gdg-text-dark:var(--rfo-text);--gdg-header-font-style:700 13px}
/* ---- quoted lines of a saved analysis ---- */
§ [data-testid="stMarkdownContainer"] blockquote{border-left:3px solid var(--rfo-gold)!important;background:var(--rfo-band)!important;margin:var(--r16-1,4px) 0 var(--r16-2,8px)!important;padding:8px 12px!important;border-radius:0 8px 8px 0!important;color:var(--rfo-text)!important}
§ [data-testid="stMarkdownContainer"] blockquote,§ [data-testid="stMarkdownContainer"] blockquote p{color:var(--rfo-text)!important;font-size:.9rem!important;opacity:1!important}
/* ---- st.tabs = .sheet-tab ---- */
§ [data-testid="stTabs"] [data-baseweb="tab-list"]{background:transparent!important;border:0!important;border-bottom:1px solid var(--rfo-line)!important;gap:3px!important;padding:0 var(--r16-2,8px)!important}
§ [data-testid="stTabs"] [data-baseweb="tab"]{background:var(--rfo-tab-idle)!important;border:1px solid var(--rfo-line)!important;border-bottom:0!important;border-radius:8px 8px 0 0!important;padding:6px 16px!important;height:auto!important;color:var(--rfo-tab-text)!important;box-shadow:none!important}
§ [data-testid="stTabs"] [data-baseweb="tab"] p{font-size:.84rem!important;font-weight:600!important;color:inherit!important}
§ [data-testid="stTabs"] [data-baseweb="tab"][aria-selected="true"]{background:var(--rfo-surface)!important;color:var(--rfo-fx-ink,var(--rfo-green))!important;box-shadow:inset 0 3px 0 var(--rfo-green3)!important;border-top-color:var(--rfo-line)!important}
§ [data-testid="stTabs"] [data-baseweb="tab-panel"]{background:transparent!important;border:0!important;padding:var(--r16-m,16px) 0 0!important}
/* ---- Dashboard / File pages: the boxes under the Continue button ---- */
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"]:not(:has(.st-key-rfo_work)) [data-testid="stExpander"]{margin-top:0!important}
""".replace("§", _B31).replace("¶", _M)
_SHELL31_DARK = (":root{--rfo-n31-line:#3d6a57;--rfo-n31-ink:#c9efd9}"
                 + _B31 + ' button[data-testid="stBaseButton-primary"]{box-shadow:none!important}')
_SHELL31_LIGHT = (_B31 + ' button[data-testid="stBaseButton-secondary"]:not(:disabled),' + _B31 + ' button[data-testid="stBaseButton-secondaryFormSubmit"]:not(:disabled),'
                  + _B31 + ' [data-testid="stDownloadButton"] button:not(:disabled){background:var(--rfo-surface)!important;border-color:var(--rfo-green2)!important;color:var(--rfo-green)!important}'
                  + _B31 + ' button[data-testid="stBaseButton-secondary"]:not(:disabled):hover,' + _B31 + ' [data-testid="stDownloadButton"] button:not(:disabled):hover{background:var(--rfo-sel)!important}'
                  + _B31 + ' button[data-testid="stBaseButton-secondary"]:not(:disabled) p,' + _B31 + ' button[data-testid="stBaseButton-secondaryFormSubmit"]:not(:disabled) p,'
                  + _B31 + ' [data-testid="stDownloadButton"] button:not(:disabled) p{color:var(--rfo-green)!important}')
_shell_css_pre31 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office31: the same shell CSS plus the page-body layer (P). Pure."""
    dark = str(mode or "").lower() == "dark"
    return _shell_css_pre31(mode) + _SHELL31_CSS + (_SHELL31_DARK if dark else _SHELL31_LIGHT)


_WRAP_GRID_KEYS = ("rfo_coded_quotes_editor",)
_WRAP_ROW_H = 96          # office39: four lines of text in a cell (was 76 = three; a longer quote spilled over the row's top and bottom edge)
_WRAP_ROWS_ONLY_KEYS = ("rfp_tag_editor",)   # 3.3 Tags: taller rows only (it has its own full-quote list)
_WRAP_ROW_H2 = 76         # same three-line rows
_WRAP_TEXT_COLS = ("Quote", "quote")


_WRAP_QUOTE_CHARS = 150   # office41: about five lines of the Quote column in a 96px row; longer text was cut through its last line
_MARKS41 = re.compile("[\u102b-\u103e\u1056-\u1059\u105e-\u1060\u1062-\u1064\u1067-\u106d\u1071-\u1074\u1082-\u108d\u108f\u109a-\u109d\u200b-\u200d]")


def clip_text(text, n: int = _WRAP_QUOTE_CHARS) -> str:
    """Pure. The start of a text with ' …' when something was left out. Cut at a space when one is near the
    end; never between a Myanmar letter and its attached signs (that draws a broken glyph)."""
    t = " ".join(str(text or "").split())
    if len(t) <= n:
        return t
    cut = n
    while cut > 0 and (_MARKS41.match(t[cut]) or t[cut - 1] == "\u1039"):
        cut -= 1
    sp = t.rfind(" ", 0, cut)
    if sp >= n * 0.7:
        cut = sp
    return t[:cut or n].rstrip() + " …"


def clip_quote_column(df, n: int = _WRAP_QUOTE_CHARS):
    """Pure. A copy of df whose quote column holds only the start of each quote; df itself is not changed.
    Returns df itself when there is no quote column or nothing is long enough to cut."""
    col = next((c for c in _WRAP_TEXT_COLS if c in getattr(df, "columns", [])), None)
    if col is None:
        return df
    new = [clip_text(v, n) if isinstance(v, str) and len(v) > n else v for v in df[col]]
    if all(a is b for a, b in zip(new, df[col])):
        return df
    out = df.copy()
    out[col] = new
    return out


def unclip_quote_column(edited, original):
    """Pure. Put the full quote text of `original` back into the edited frame (same rows, same order).
    Anything unexpected -> the edited frame as it is."""
    try:
        col = next((c for c in _WRAP_TEXT_COLS if c in original.columns), None)
        if col is None or col not in edited.columns or len(edited) != len(original):
            return edited
        out = edited.copy()
        out[col] = list(original[col])
        return out
    except Exception:  # noqa: BLE001
        return edited


def wrap_grid_height(n_rows: int, row_h: int = _WRAP_ROW_H, cap: int = 640) -> int:
    """Height of a grid whose rows are row_h high: header + rows + 3px, never above cap. Pure."""
    return int(min(cap, 38 + row_h * max(1, int(n_rows)) + 3))


def full_quote_rows(df) -> list:
    """[(row number, quote, speaker, transcript)] for the list under the Quotes grid. Pure; never raises."""
    out = []
    try:
        col = next((c for c in _WRAP_TEXT_COLS if c in df.columns), None)
        if col is None:
            return out
        for i, (_ix, r) in enumerate(df.iterrows(), 1):
            q = r.get(col)
            if isinstance(q, str) and q.strip():
                out.append((i, q.strip(), str(r.get("Speaker", "") or ""), str(r.get("Transcript", "") or "")))
    except Exception:  # noqa: BLE001 — the list is a reading aid only
        return []
    return out


def _full_quotes_html(rows) -> str:
    body = "".join('<tr><td class="rfo-q31-n">%d</td><td class="rfo-q31-q">%s</td><td>%s</td><td>%s</td></tr>'
                   % (n, _esc(q), _esc(sp), _esc(src)) for n, q, sp, src in rows)
    return ('<div class="rfo-grid-wrap rfo-q31"><table class="rf-table"><thead><tr><th>#</th><th>%s</th><th>%s</th><th>%s</th></tr></thead>'
            "<tbody>%s</tbody></table></div>" % (_esc(L("Quote (full text)", "Quote (စာအပြည့်အစုံ)")), _esc(L("Speaker", "Speaker")),
                                                 _esc(L("Transcript", "Transcript")), body))


def _data_editor31(data=None, *args, **kwargs):
    """st.data_editor, plus wrapped rows and a full-text list for the 3.3 Quotes grid (Q). Anything else: unchanged."""
    orig = getattr(st, "_rfo31_data_editor_orig")
    if kwargs.get("key") not in _WRAP_GRID_KEYS + _WRAP_ROWS_ONLY_KEYS:
        return orig(data, *args, **kwargs)
    extra = dict(kwargs)
    shown = data
    is_quotes = kwargs.get("key") in _WRAP_GRID_KEYS
    try:
        n = len(data) if data is not None else 0
        extra.setdefault("row_height", _WRAP_ROW_H if is_quotes else _WRAP_ROW_H2)
        extra["height"] = wrap_grid_height(n, extra["row_height"])
        if is_quotes:       # office41: the cell shows the START of the quote, cut to what the row holds (full text: the list below)
            shown = clip_quote_column(data)
    except Exception:  # noqa: BLE001
        extra, shown = dict(kwargs), data
    try:
        out = orig(shown, *args, **extra)
    except TypeError:       # an older Streamlit without row_height: draw the grid exactly as the caller asked
        out = orig(data, *args, **kwargs)
        shown = data
    if shown is not data:   # the caller gets the full quote text back, exactly as it passed it in
        out = unclip_quote_column(out, data)
    try:
        rows = full_quote_rows(data) if kwargs.get("key") in _WRAP_GRID_KEYS else []
        if rows:
            with st.expander(L(f"Read the quotes in full ({len(rows)})", f"Quote တွေကို အပြည့်အစုံ ဖတ်ရန် ({len(rows)})"), expanded=False):
                st.markdown(_full_quotes_html(rows), unsafe_allow_html=True)
    except Exception:  # noqa: BLE001 — never lose the grid over the reading aid
        pass
    return out


def install_wrap_grid() -> bool:
    """Wrap st.data_editor once per process (original kept on the streamlit module, like install_project_box)."""
    try:
        if not callable(getattr(st, "_rfo31_data_editor_orig", None)):
            st._rfo31_data_editor_orig = st.data_editor
        st.data_editor = _data_editor31
        return True
    except Exception:  # noqa: BLE001
        return False


install_wrap_grid()


# R · Read-only result tables (st.dataframe) drawn as the clone's table.grid: green header row, banded rows,
#     text that WRAPS (so Myanmar is never cut). Streamlit's own grid draws its header on a canvas — its colours
#     cannot be set from CSS. Only a small, plain table goes this way: a DataFrame / list of dicts of at most
#     RFO_GRID_TABLE_ROWS rows and RFO_GRID_TABLE_COLS columns, called without key / on_select / selection_mode /
#     column_config / column_order / height. Everything else (big previews, editors, selectable grids) stays
#     Streamlit's grid. Trade-off, stated plainly: such a table loses the grid's own column sort / search / CSV
#     toolbar. Switch off with RFO_GRID_TABLES = False.
RFO_GRID_TABLES = True
RFO_GRID_TABLE_ROWS = 60
RFO_GRID_TABLE_COLS = 10
_GRID31_BLOCK = ("key", "on_select", "selection_mode", "column_config", "column_order", "height", "row_height")


def _cell31(v) -> str:
    try:
        if v is None:
            return ""
        if isinstance(v, float):
            if v != v:
                return ""
            return ("%d" % v) if v == int(v) else ("%.2f" % v)
        if isinstance(v, bool):
            return "✓" if v else ""
        s = str(v)
        return "" if s in ("nan", "NaT", "None", "<NA>") else s
    except Exception:  # noqa: BLE001
        return ""


def grid_table_html(data, hide_index: bool = True):
    """HTML of a small read-only table in the Office grid look, or None when it should stay a Streamlit grid. Pure."""
    try:
        import pandas as pd
        if isinstance(data, list) and data and all(isinstance(r, dict) for r in data):
            data = pd.DataFrame(data)
        if not isinstance(data, pd.DataFrame):
            return None
        if getattr(data.columns, "nlevels", 1) != 1 or getattr(data.index, "nlevels", 1) != 1:
            return None
        n, m = data.shape
        if n == 0 or m == 0 or n > RFO_GRID_TABLE_ROWS or m + (0 if hide_index else 1) > RFO_GRID_TABLE_COLS:
            return None
        num = [bool(pd.api.types.is_numeric_dtype(data[c]) and not pd.api.types.is_bool_dtype(data[c])) for c in data.columns]
        head = ("" if hide_index else "<th>%s</th>" % _esc(_cell31(data.index.name))) + "".join(
            '<th%s>%s</th>' % (' class="num"' if z else "", _esc(str(c))) for c, z in zip(data.columns, num))
        body = []
        for ix, row in zip(data.index, data.itertuples(index=False, name=None)):
            tds = ("" if hide_index else '<td class="rfo-g31-ix">%s</td>' % _esc(_cell31(ix))) + "".join(
                '<td%s>%s</td>' % (' class="num"' if z else "", _esc(_cell31(v))) for v, z in zip(row, num))
            body.append("<tr>" + tds + "</tr>")
        return ('<div class="rfo-grid-wrap rfo-g31"><table class="rf-table"><thead><tr>' + head + "</tr></thead><tbody>"
                + "".join(body) + "</tbody></table></div>")
    except Exception:  # noqa: BLE001 — any doubt: leave it to Streamlit's grid
        return None


def _dataframe31(data=None, *args, **kwargs):
    """st.dataframe; a small plain read-only table is drawn as an Office grid table (R). Anything else: unchanged."""
    orig = getattr(st, "_rfo31_dataframe_orig")
    try:
        if RFO_GRID_TABLES and not args and not any(k in kwargs for k in _GRID31_BLOCK):
            html = grid_table_html(data, hide_index=bool(kwargs.get("hide_index", False)))
            if html:
                return st.markdown(html, unsafe_allow_html=True)
    except Exception:  # noqa: BLE001
        pass
    return orig(data, *args, **kwargs)


def install_grid_tables() -> bool:
    try:
        if not callable(getattr(st, "_rfo31_dataframe_orig", None)):
            st._rfo31_dataframe_orig = st.dataframe
        st.dataframe = _dataframe31
        return True
    except Exception:  # noqa: BLE001
        return False


install_grid_tables()

_SHELL31B_CSS = """
¶ .rfo-g31,¶ .rfo-q31{margin:0 0 var(--r16-2,8px);overflow-x:auto}
¶ .rfo-g31 table,¶ .rfo-q31 table{table-layout:auto!important}
¶ .rfo-g31 td,¶ .rfo-q31 td{white-space:normal!important;overflow:visible!important;text-overflow:clip!important;max-width:none!important;overflow-wrap:anywhere;word-break:normal;line-height:1.6!important}
¶ .rfo-g31 th.num,¶ .rfo-g31 td.num{text-align:right!important;white-space:nowrap}
¶ .rfo-g31 td.rfo-g31-ix,¶ .rfo-q31 td.rfo-q31-n{background:var(--rfo-chrome)!important;color:var(--rfo-muted);font-weight:600;white-space:nowrap;width:1%}
¶ .rfo-q31 td.rfo-q31-q{width:64%}
¶ .rfo-g31 tbody tr:nth-child(even) td:not(.rfo-g31-ix),¶ .rfo-q31 tbody tr:nth-child(even) td:not(.rfo-q31-n){background:var(--rfo-band)!important}
¶ .rfo-g31 tbody tr:hover td:not(.rfo-g31-ix){background:var(--rfo-sel)!important}
""".replace("¶", _M)
_shell_css_pre31b = shell_css


def shell_css(mode: str | None = None) -> str:
    """office31: plus the grid-table rules (R). Pure."""
    return _shell_css_pre31b(mode) + _SHELL31B_CSS


# ───────────────────────── office36 · column widths ─────────────────────────
# Boss, 2026-12-12: "some table columns are narrower or wider than they need to be". From this file only:
# W1 · read-only grid tables (R): every column is sized from what it holds — numbers, times, dates, statuses and
#      other short fields are as narrow as their text and never wrap; file names break only after _ - . ( ) so a
#      name is never cut mid-word; the long-text column(s) take the rest of the width and wrap.
# W2 · 3.3 Quotes editor (app.py's grid, key rfo_coded_quotes_editor): pixel widths per column so the work
#      columns (Quote · Speaker · Code 1–3 · Rating · Note) fit a ~1280px page; the two locked reference columns
#      (Finding, Transcript) follow to the right. Only width / order of DISPLAY change — data, editing and saving
#      are app.py's and untouched.
# W3 · "Read the quotes in full": # and Speaker narrow, Transcript one readable column, Quote takes the rest;
#      Finding added so the full line can be read in one place.
# W4 · dark mode: bottom sheet-tab labels readable; W5 · page body keeps clear of the fixed bottom bars.
_FIT36_LONG = 26          # a text column whose longest cell is above this many characters may wrap
_FIT36_FILE_RE = re.compile(r"^[\w\-.()\[\]+ ]{6,}\.[A-Za-z0-9]{2,5}$")


def _wbr36(s: str) -> str:
    """Escaped text with a break opportunity after _ - . ( ) — for file names. Pure."""
    return re.sub(r"([_\-.()])(?=[^\s<])", r"\1<wbr>", _esc(s))


def fit_classes(headers, rows) -> list:
    """Column classes for a read-only table: 'num' | 'short' | 'file' | 'long' — one long/file column at least takes
    the rest of the width ('rest'). headers: list of str; rows: list of lists of display strings. Pure."""
    out = []
    try:
        n = len(headers)
        mx = [max([len(str(headers[i]))] + [len(str(r[i])) for r in rows]) for i in range(n)]
        for i in range(n):
            cells = [str(r[i]) for r in rows if str(r[i]).strip()]
            if cells and all(_FIT36_FILE_RE.match(c) for c in cells):
                out.append("file")
            elif cells and all(re.fullmatch(r"[-+−–]?[\d,.\s]+%?|[-–—]", c) for c in cells):
                out.append("num")
            elif max([len(c) for c in cells] or [0]) <= _FIT36_LONG:
                out.append("short")
            else:
                out.append("long")
        if n and not any(c == "long" for c in out):
            cand = [i for i in range(n) if out[i] == "file"] or [i for i in range(n) if out[i] == "short"] or list(range(n))
            k = max(cand, key=lambda i: mx[i])
            out[k] = out[k] + " rest"
    except Exception:  # noqa: BLE001
        return ["long"] * len(headers)
    return out


def grid_table_html(data, hide_index: bool = True):  # noqa: F811 — office36 version (W1)
    """HTML of a small read-only table in the Office grid look, columns fitted to their content, or None when it
    should stay a Streamlit grid. Pure."""
    try:
        import pandas as pd
        if isinstance(data, list) and data and all(isinstance(r, dict) for r in data):
            data = pd.DataFrame(data)
        if not isinstance(data, pd.DataFrame):
            return None
        if getattr(data.columns, "nlevels", 1) != 1 or getattr(data.index, "nlevels", 1) != 1:
            return None
        n, m = data.shape
        if n == 0 or m == 0 or n > RFO_GRID_TABLE_ROWS or m + (0 if hide_index else 1) > RFO_GRID_TABLE_COLS:
            return None
        isnum = [bool(pd.api.types.is_numeric_dtype(data[c]) and not pd.api.types.is_bool_dtype(data[c])) for c in data.columns]
        heads = [str(c) for c in data.columns]
        rows = [[_cell31(v) for v in row] for row in data.itertuples(index=False, name=None)]
        cls = fit_classes(heads, rows)
        cls = [("num" + (" rest" if "rest" in c else "")) if z else c for c, z in zip(cls, isnum)]
        if not any(("long" in c) or ("rest" in c) for c in cls):
            cls[0] = cls[0] + " rest"
        head = ("" if hide_index else '<th class="short">%s</th>' % _esc(_cell31(data.index.name))) + "".join(
            '<th class="%s">%s</th>' % (c, _esc(h)) for h, c in zip(heads, cls))
        body = []
        for ix, row in zip(data.index, rows):
            tds = ("" if hide_index else '<td class="rfo-g31-ix">%s</td>' % _esc(_cell31(ix))) + "".join(
                '<td class="%s">%s</td>' % (c, _wbr36(v) if c.startswith("file") else _esc(v)) for v, c in zip(row, cls))
            body.append("<tr>" + tds + "</tr>")
        return ('<div class="rfo-grid-wrap rfo-g31 rfo-fit36"><table class="rf-table"><thead><tr>' + head + "</tr></thead><tbody>"
                + "".join(body) + "</tbody></table></div>")
    except Exception:  # noqa: BLE001 — any doubt: leave it to Streamlit's grid
        return None


# W2 — display widths (px) of the 3.3 Quotes editor at a ~936px work area; reference columns go last.
QUOTES_GRID_ORDER = ("Quote", "Speaker", "Code 1", "Code 2", "Code 3", "Rating", "Note", "Finding", "Transcript")
QUOTES_GRID_WIDTHS = {"Quote": 300, "Speaker": 78, "Code 1": 132, "Code 2": 118, "Code 3": 118, "Rating": 96,
                      "Note": 90, "Finding": 220, "Transcript": 230}


def quotes_grid_layout(columns, column_config=None):
    """(column_order, column_config) for the Quotes editor: the caller's config objects with a pixel width added,
    unknown columns left as they are and kept in place after the known ones. Pure apart from st.column_config."""
    cols = [str(c) for c in columns]
    order = [c for c in QUOTES_GRID_ORDER if c in cols] + [c for c in cols if c not in QUOTES_GRID_ORDER]
    cfg = dict(column_config or {})
    for c, w in QUOTES_GRID_WIDTHS.items():
        if c not in cols:
            continue
        cur = cfg.get(c)
        if isinstance(cur, dict):
            cur = dict(cur)
            cur["width"] = int(w)
            cfg[c] = cur
        elif cur is None or isinstance(cur, str):
            cfg[c] = st.column_config.Column(cur if isinstance(cur, str) else None, width=int(w))
    return order, cfg


def full_quote_rows(df) -> list:  # noqa: F811 — office36: plus the finding (W3)
    """[(row number, quote, speaker, transcript, finding)] for the list under the Quotes grid. Pure; never raises."""
    out = []
    try:
        col = next((c for c in _WRAP_TEXT_COLS if c in df.columns), None)
        if col is None:
            return out
        for i, (_ix, r) in enumerate(df.iterrows(), 1):
            q = r.get(col)
            if isinstance(q, str) and q.strip():
                codes = [str(r.get(c)).strip() for c in ("Code 1", "Code 2", "Code 3")   # office41: code names in full (a grid cell cuts them)
                         if isinstance(r.get(c), str) and str(r.get(c)).strip()]
                out.append((i, q.strip(), str(r.get("Speaker", "") or ""), str(r.get("Transcript", "") or ""),
                            str(r.get("Finding", "") or ""), codes))
    except Exception:  # noqa: BLE001 — the list is a reading aid only
        return []
    return out


def _full_quotes_html(rows) -> str:  # noqa: F811 — office36 (W3)
    has_f = any(len(r) > 4 and r[4] for r in rows)
    has_c = any(len(r) > 5 and r[5] for r in rows)    # office41: the codes of each quote, names in full
    body = "".join('<tr><td class="rfo-q31-n">%d</td><td class="rfo-q31-q">%s</td><td class="short">%s</td>%s<td class="file">%s</td>%s</tr>'
                   % (r[0], _esc(r[1]), _esc(r[2]),
                      ('<td class="fnd">%s</td>' % "<br>".join(_esc(c) for c in (r[5] if len(r) > 5 else []))) if has_c else "",
                      _wbr36(r[3]), ('<td class="fnd">%s</td>' % _esc(r[4])) if has_f else "")
                   for r in rows)
    return ('<div class="rfo-grid-wrap rfo-q31 rfo-fit36"><table class="rf-table"><thead><tr><th class="short">#</th><th>%s</th>'
            '<th class="short">%s</th>%s<th>%s</th>%s</tr></thead><tbody>%s</tbody></table></div>'
            % (_esc(L("Quote (full text)", "Quote (စာအပြည့်အစုံ)")), _esc(L("Speaker", "Speaker")),
               ("<th>%s</th>" % _esc(L("Codes (in full)", "Code များ (အပြည့်)"))) if has_c else "",
               _esc(L("Transcript", "Transcript")), ("<th>%s</th>" % _esc(L("Finding", "တွေ့ရှိချက်"))) if has_f else "", body))


# W6 — app.py editors that come with no widths at all (every column the same width, whatever it holds): display
#      widths by editor key (exact key, or a key prefix ending in "*"). Width only — no order, no data, no options.
EDITOR_WIDTHS = {
    "design_personas": {"Name": 200, "Description": 400, "Value framing": 296},
    "design_quotas": {"Segment": 300, "Share": 110, "Notes": 486},
    "quote_items_editor": {"Cost item": 640, "Amount (manual)": 256},
    "q_editor_v*": {"Code": 70, "Section": 110, "Question (EN)": 230, "Question (MM)": 230, "Type": 112,
                    "Options (EN)": 160, "Options (MM)": 160, "Outcome": 100, "Required": 78, "Relevant": 110},
}


def editor_widths(key, columns, column_config=None):
    """column_config with pixel widths for a known app.py editor, or None when the key is not listed. A column the
    caller already gave a width keeps it. Pure apart from st.column_config."""
    try:
        k = str(key or "")
        w = EDITOR_WIDTHS.get(k) or next((v for p, v in EDITOR_WIDTHS.items() if p.endswith("*") and k.startswith(p[:-1])), None)
        if not w:
            return None
        cols = [str(c) for c in columns]
        cfg = dict(column_config or {})
        for c, px in w.items():
            if c not in cols:
                continue
            cur = cfg.get(c)
            if isinstance(cur, dict):
                if cur.get("width") in (None, ""):
                    cur = dict(cur)
                    cur["width"] = int(px)
                    cfg[c] = cur
            elif cur is None or isinstance(cur, str):
                cfg[c] = st.column_config.Column(cur if isinstance(cur, str) else None, width=int(px))
        return cfg
    except Exception:  # noqa: BLE001
        return None


def _data_editor36(data=None, *args, **kwargs):
    """office36: the Quotes editor gets fitted column widths (W2), then goes through the office31 wrapper."""
    try:
        if data is not None and hasattr(data, "columns") and kwargs.get("key") not in _WRAP_GRID_KEYS + _WRAP_ROWS_ONLY_KEYS:
            cfg = editor_widths(kwargs.get("key"), list(data.columns), kwargs.get("column_config"))
            if cfg:
                kw = dict(kwargs)
                kw["column_config"] = cfg
                try:
                    return _data_editor31(data, *args, **kw)
                except Exception:  # noqa: BLE001 — never lose a grid over a width
                    return _data_editor31(data, *args, **kwargs)
    except Exception:  # noqa: BLE001
        pass
    try:
        if kwargs.get("key") in _WRAP_GRID_KEYS and data is not None and hasattr(data, "columns") and "column_order" not in kwargs:
            order, cfg = quotes_grid_layout(list(data.columns), kwargs.get("column_config"))
            kw = dict(kwargs)
            kw["column_order"] = order
            kw["column_config"] = cfg
            try:
                return _data_editor31(data, *args, **kw)
            except Exception:  # noqa: BLE001 — never lose the grid over a width
                return _data_editor31(data, *args, **kwargs)
    except Exception:  # noqa: BLE001
        pass
    return _data_editor31(data, *args, **kwargs)


def install_fit_grid() -> bool:
    try:
        if not callable(getattr(st, "_rfo31_data_editor_orig", None)):
            st._rfo31_data_editor_orig = st.data_editor
        st.data_editor = _data_editor36
        return True
    except Exception:  # noqa: BLE001
        return False


install_fit_grid()

_SHELL36_CSS = """
/* W1/W3 — fitted read-only tables */
¶ .rfo-fit36 table{table-layout:auto!important;width:100%!important}
¶ .rfo-fit36 th{white-space:nowrap!important}
¶ .rfo-fit36 th.num,¶ .rfo-fit36 td.num{width:1%!important;white-space:nowrap!important;text-align:right!important;font-variant-numeric:tabular-nums;padding-left:.9rem!important}
¶ .rfo-fit36 th.short,¶ .rfo-fit36 td.short{width:1%!important;white-space:nowrap!important;overflow-wrap:normal!important}
¶ .rfo-fit36 th.file,¶ .rfo-fit36 td.file{width:17rem;min-width:11rem;white-space:normal!important;overflow-wrap:break-word!important;word-break:normal!important}
¶ .rfo-fit36 td.long{min-width:14rem}
¶ .rfo-fit36 th.rest,¶ .rfo-fit36 td.rest{width:auto!important;text-align:left!important}
¶ .rfo-fit36 th.num.rest,¶ .rfo-fit36 td.num.rest{text-align:left!important;padding-left:.75rem!important}
¶ .rfo-q31.rfo-fit36 td.rfo-q31-n{width:1%!important;white-space:nowrap!important;text-align:right}
¶ .rfo-q31.rfo-fit36 td.rfo-q31-q{width:auto!important;min-width:20rem}
¶ .rfo-q31.rfo-fit36 td.file{width:13.5rem;font-size:.82rem}
¶ .rfo-q31.rfo-fit36 td.fnd{width:12rem;font-size:.84rem;color:var(--rfo-muted)}
/* other HTML tables drawn by this file: no mid-word breaks in the narrow columns */
¶ table.rfo-grid td.rn,¶ table.rfo-grid th:first-child{white-space:nowrap}
.st-key-rfo_dash table.rfo-grid td:nth-child(n+3),.st-key-rfo_dash table.rfo-grid th:nth-child(n+3){white-space:nowrap!important;width:1%}
.st-key-rfo_dash table.rfo-grid td:nth-child(2){overflow-wrap:anywhere;word-break:normal}
/* W5 — the last line of a page never sits under the fixed sheet-tab + status bars */
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"]:has(.st-key-rfo_sheets button),.stApp [data-testid="stMain"] .block-container:has(.st-key-rfo_sheets button){padding-bottom:6.5rem!important}
[data-testid="stMain"]{scroll-padding-bottom:7rem!important}
""".replace("¶", _M)
_SHELL36_DARK = ('.st-key-rfo_sheets button p{color:#c4d3cb!important}'
                 '.st-key-rfo_sheets button:hover p{color:#ffffff!important}'
                 '.st-key-rfo_sheets [class*="st-key-rfo_sheeton_"] button p{color:#8fe3b5!important}')
_shell_css_pre36 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office36: plus the column-fit rules (W1, W3), the dark sheet-tab labels (W4) and the bottom room (W5). Pure."""
    return _shell_css_pre36(mode) + _SHELL36_CSS + (_SHELL36_DARK if str(mode or "").lower() == "dark" else "")


# ───────────────────────── office39 · real-size job ─────────────────────────
# Found on the first real project (52 pieces, 1,425 coded quotes):
# B1 · while scrolling, the fixed sheet-tab + status bars lay ON TOP of the page, so the row at the bottom of the
#      screen was always half covered (Tags / Matrix / Speakers). The page's scroll area now ENDS above the bars:
#      nothing scrolls underneath them and the scrollbar stops there too. The extra bottom room of office36 (W5)
#      is no longer needed and goes back to a normal gap.
# (Quotes sheet reading the saved coded quotes, the **[mm:ss] Speaker n:** label and the 4-line quote rows are
#  changed in place above, each marked "office39".)
_SHELL39_CSS = """
.stApp [data-testid="stMain"]:has(.st-key-rfo_sheets button){box-sizing:border-box!important;border-bottom:calc(2.1rem + 38px) solid var(--rfo-chrome)!important;scroll-padding-bottom:1rem!important}
.stApp [data-testid="stMain"] [data-testid="stMainBlockContainer"]:has(.st-key-rfo_sheets button),.stApp [data-testid="stMain"] .block-container:has(.st-key-rfo_sheets button){padding-bottom:1.6rem!important}
"""
_shell_css_pre39 = shell_css


def shell_css(mode: str | None = None) -> str:
    """office39: plus B1 (the scroll area ends above the fixed bottom bars). Pure."""
    return _shell_css_pre39(mode) + _SHELL39_CSS


# ======================================================================================================
# office43 · arriving on another sheet tab starts at the TOP of that sheet
# ======================================================================================================
# Streamlit keeps the page's scroll position across reruns, so after reading far down one sheet (Personas, Tags)
# a click on another sheet tab opened it mid-table. app.py already resets the scroll when the PAGE changes; a
# sheet-tab switch inside one page was not covered. Same technique as app.py (st.html with a script, main
# document, no iframe), emitted from sheet_tabs() only when the ACTIVE TAB POSITION changes while the set of
# tabs is the same — never on an ordinary widget rerun, never when a label merely changes its count. The script
# carries a number and runs once per number, so a re-mounted element cannot pull the user back to the top.
_SCROLL43_STATE = "_rfo43_sheet_on"
_SCROLL43_N = "_rfo43_scroll_n"


def _sheet_signature(sheets):
    """(tab set with digits removed, position of the active tab or -1). Pure."""
    labels = tuple(re.sub(r"\d+", "#", str(s[0])) for s in sheets)
    on = next((i for i, s in enumerate(sheets) if bool(s[1])), -1)
    return labels, on


def sheet_switch_happened(prev, now) -> bool:
    """True only for a real sheet-tab switch: same set of tabs, another active position. Pure."""
    return bool(prev) and bool(now) and prev[0] == now[0] and prev[1] != now[1] and now[1] >= 0


def scroll_top_script(n: int) -> str:
    """Pure. Runs once per n in the page's lifetime."""
    return ("<script>(function(){var k='__rfo43ScrollN';if(window[k]===%d){return;}window[k]=%d;"
            "function t(){var m=document.querySelector('[data-testid=\"stMain\"]');if(m){m.scrollTop=0;}window.scrollTo(0,0);}"
            "setTimeout(t,60);setTimeout(t,300);})();</script>" % (int(n), int(n)))


_sheet_tabs_pre43 = sheet_tabs


def sheet_tabs(sheets, key: str = "rfo_sheets") -> None:  # noqa: F811 — office43
    clean = [s for s in (sheets or []) if s]
    _sheet_tabs_pre43(sheets, key=key)
    if not clean:
        return
    try:
        now = _sheet_signature(clean)
        prev = st.session_state.get(_SCROLL43_STATE)
        st.session_state[_SCROLL43_STATE] = now
        if sheet_switch_happened(prev, now):
            st.session_state[_SCROLL43_N] = int(st.session_state.get(_SCROLL43_N, 0)) + 1
        n = int(st.session_state.get(_SCROLL43_N, 0))
        if hasattr(st, "html"):                           # always there (hidden), so the page's layout never shifts
            with st.container(key="rfo_scroll43"):
                st.html(scroll_top_script(n) if n else "<script>/* rfo43 */</script>", unsafe_allow_javascript=True)
    except Exception as e:                                # never let this break a page
        if type(e).__name__ in ("RerunException", "StopException"):
            raise


_SCROLL43_CSS = ('<style>.st-key-rfo_scroll43,[data-testid="stLayoutWrapper"]:has(>.st-key-rfo_scroll43),'
                 '[data-testid="stElementContainer"]:has(>.st-key-rfo_scroll43){display:none!important}</style>')
_shell_css_pre43 = shell_css


def shell_css(mode: str | None = None) -> str:  # noqa: F811
    """office43: plus the hidden holder of the scroll-to-top script. Pure."""
    return _shell_css_pre43(mode) + _SCROLL43_CSS
