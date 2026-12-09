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


# --------------------------------------------------------------------------- #
# Chrome: title bar, ribbon tabs, tool groups, formula bar, status bar
# --------------------------------------------------------------------------- #
def title_bar(project: str, note: str = "", app_name: str = "ResearchFlow Master",
              initials: str = "SM") -> None:
    """Coloured title bar: app badge + name, the open project (and a short note,
    e.g. the storage line), user initials."""
    mid = _esc(project) + ((" · " + _esc(note)) if note else "")
    st.markdown(
        '<div class="rfo-title"><div class="rfo-app"><span class="rfo-badge">RF</span>'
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
_TURN_RE = re.compile(
    r"^\s*(?:" + _TS + r"\s*)?(Speaker\s*\d+|Moderator|Respondent|Interviewer)\s*:\s*(?:" + _TS + r"\s*)?(.*)$",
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


def findings_to_rows(findings) -> list[dict]:
    """Pure. findings: the app's _ins_qual_findings() list — each
    {statement, quotes: [{quote, speaker, source}], section, analysis_file}.
    One row per quote; a finding with no quote gives one row with an empty
    quote and evidence=False (the evidence rule: it is shown as missing)."""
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
    return rows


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
/* office3: Streamlit's own fixed header no longer covers the title bar; label under the strip removed; room for "Manage app" */
[data-testid="stHeader"]{display:none!important}
.rfo-strip-label{display:none!important}
.rfo-status{padding-right:15rem!important}
/* office4: old project/search row removed; closed accordion rows hidden (the strip above already lists the sub-steps) */
[class*="st-key-rf_topbar_"]{display:none!important}
[class*="st-key-s2_row_"],[class*="st-key-s3_row_"]{display:none!important}
§ [class*="st-key-rfo_navt_"] button p{white-space:nowrap!important;overflow:visible!important}
§ [class*="st-key-rfo_navt_"] button{padding:.2rem .1rem!important;overflow:visible!important}
§ [class*="st-key-rfo_navt_"] button [data-testid="stIconMaterial"]{display:none!important}
/* ---- title bar + the project/search row joined under it ---- */
.rfo-title{background:var(--rfo-title-bg)!important;border-radius:0!important;padding:.45rem .9rem!important;min-height:3rem}
.rfo-title .rfo-badge{width:2.1rem!important;height:2.1rem!important;border-radius:7px!important;font-size:.85rem!important}
.rfo-title .rfo-names{display:flex;flex-direction:column;line-height:1.25}
.rfo-title .rfo-names small{color:var(--rfo-on-green-soft);font-weight:400;font-size:.76rem}
.rfo-title .rfo-pill{background:var(--rfo-gold);color:var(--rfo-on-gold);border-radius:999px;padding:.05rem .65rem;font-size:.78rem;font-weight:700;white-space:nowrap}
§ [class*="st-key-rf_topbar_"]{background:var(--rfo-green)!important;border:0!important;border-bottom:3px solid var(--rfo-gold)!important;border-radius:0!important;padding:.35rem .9rem .45rem!important;margin-top:-1rem!important;box-shadow:none!important}
§ [class*="st-key-rf_topbar_"] .rf-tb-brand{display:none!important}
§ [class*="st-key-rf_topbar_"] .rf-avatar{background:var(--rfo-on-green)!important;color:var(--rfo-green)!important;border:0!important;font-weight:700}
/* ---- ribbon tab row ---- */
§ .st-key-rfo_nav{background:var(--rfo-chrome);border:1px solid var(--rfo-line);border-top:0;border-bottom:0;padding:.35rem .5rem 0;margin-top:-1rem}
§ .st-key-rfo_nav [data-testid="stHorizontalBlock"]{gap:.2rem;align-items:flex-end}
§ [class*="st-key-rfo_nav_"] button,§ [class*="st-key-rfo_navon_"] button,§ [class*="st-key-rfo_navt_"] button{background:transparent!important;border:1px solid transparent!important;border-bottom:0!important;border-radius:8px 8px 0 0!important;box-shadow:none!important;min-height:2.5rem!important;white-space:normal!important;padding:.2rem .4rem!important}
§ [class*="st-key-rfo_nav_"] button p,§ [class*="st-key-rfo_navt_"] button p{color:var(--rfo-tab-text)!important;font-weight:600!important;font-size:.92rem}
§ [class*="st-key-rfo_nav_"] button:hover,§ [class*="st-key-rfo_navt_"] button:hover{background:var(--rfo-sel)!important;border-color:var(--rfo-line)!important}
§ [class*="st-key-rfo_navon_"] button{background:var(--rfo-surface)!important;border-color:var(--rfo-line)!important;border-top:3px solid var(--rfo-gold)!important}
§ [class*="st-key-rfo_navon_"] button p{color:var(--rfo-green)!important;font-weight:700!important;font-size:.92rem}
§ [class*="st-key-rfo_navt_"] button{border:1px solid var(--rfo-line)!important;border-radius:4px!important;min-height:2rem!important;margin-bottom:.3rem}
/* ---- ribbon tool strip (sub-steps of the open stage) ---- */
§ .st-key-rfo_strip{background:var(--rfo-surface);border:1px solid var(--rfo-line);padding:.45rem .6rem .15rem;margin-top:-1rem}
§ .st-key-rfo_strip [data-testid="stHorizontalBlock"]{gap:.3rem}
§ [class*="st-key-rfo_sub_"] button,§ [class*="st-key-rfo_subon_"] button{background:transparent!important;border:1px solid transparent!important;border-radius:8px!important;box-shadow:none!important;min-height:3rem!important;white-space:normal!important;line-height:1.3!important;padding:.25rem .4rem!important}
§ [class*="st-key-rfo_sub_"] button p{color:var(--rfo-text)!important;font-size:.86rem;font-weight:500!important}
§ [class*="st-key-rfo_sub_"] button:hover{background:var(--rfo-sel)!important;border-color:var(--rfo-green-line,var(--rfo-line))!important}
§ [class*="st-key-rfo_subon_"] button{background:var(--rfo-green)!important;border-color:var(--rfo-green)!important}
§ [class*="st-key-rfo_subon_"] button p{color:var(--rfo-on-green)!important;font-weight:700!important;font-size:.86rem}
.rfo-strip-label{font-size:.74rem;color:var(--rfo-muted);text-align:center;margin:-.35rem 0 .1rem}
/* ---- formula line ---- */
.rfo-fx{margin:-1rem 0 .4rem!important;border-top:0!important;padding:.4rem .65rem!important}
.rfo-fx i{font-style:italic;font-weight:700;color:var(--rfo-muted)}
.rfo-fx span{flex:1;border:1px solid var(--rfo-line);border-radius:4px;padding:.1rem .55rem;background:var(--rfo-surface);color:var(--rfo-text)!important}
.rfo-fx em{font-style:normal;color:var(--rfo-muted);font-size:.8rem;white-space:nowrap}
/* ---- status bar pinned to the bottom; sticky save bars sit above it ---- */
.rfo-status{position:fixed!important;left:0;right:0;bottom:0;z-index:1000;border-radius:0!important;margin:0!important;min-height:2.1rem;align-items:center}
§ [class*="st-key-rf_s3_nav"],§ [class*="st-key-rf_s2_nav"]{bottom:2.1rem!important;background:var(--rfo-chrome)!important;border-top:1px solid var(--rfo-line)!important;padding:.5rem .6rem .3rem!important}
§ [class*="st-key-rf_s3_next"] button,§ [class*="st-key-rf_s2_next"] button{background:var(--rfo-green)!important;border:0!important;border-bottom:3px solid var(--rfo-gold)!important}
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
        '<div class="rfo-title"><div class="rfo-app"><span class="rfo-badge">RF</span>'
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
