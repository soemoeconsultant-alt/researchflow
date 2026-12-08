# APPLY.md — putting the Office look into ResearchFlow

Prepared 2026-12-09 (Asia/Rangoon). For Ko Soe to hand to his code-writing AI.
Nothing here has been pushed. `rf_office.py` is a new file; `app.py` gets small, marked insertions.

## Read this first

- **Anchors were read from `app.py` v4.10** (commit `0eadfccb`, 12,992 lines), as plain text only.
- **`main` is already at v4.11** ("Stage 2 accordion + per-type display (Phase 4)"). v4.11 was **not** read. Line numbers below will have moved, and Stage 2 code has changed. **Find each anchor by its quoted text, not by line number**, and re-check every step against the head you apply to. If an anchor text is not found, stop at that step and ask — do not guess a place.
- Rules that must stay true: page ids unchanged, saved-project file formats unchanged, no existing session key renamed. Everything this package adds uses keys starting `rfo_`.
- Mark every inserted block with `# office-ui start` / `# office-ui end` so it can be found and removed.

## 0. Work on a separate branch (live stays untouched)

1. In the repo `soemoeconsultant-alt/researchflow`, create branch **`office-ui`** from the current `main` head. Do all steps below on that branch only.
2. Do not merge into `main` until Ko Soe has looked at the second app (section 12) and says so.

## 1. Add the file

Copy `rf_office.py` into the repo root, next to `app.py` and `rf_design.py`. No change to `requirements.txt` (it uses only `streamlit` and `pandas`).

## 2. Import it

Anchor (v4.10 lines 16–29) — the block that starts with:

```python
import rf_design as rf  # design copy: look only
```

and ends with the `except Exception:` / `pass` of the reload-if-changed block. **Directly after that `pass`, before `from pathlib import Path`**, insert:

```python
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
# office-ui end
```

(This repeats the app's own stale-module guard, reusing its `_rf_hl` / `_rf_il` names.)

## 3. Version label

Anchor (v4.10 line 63): `APP_VERSION = "4.10"` (on main it should read `"4.11"`).
Change to the head's number plus `-office`, e.g. **`APP_VERSION = "4.11-office"`**. In v4.10 `APP_VERSION` is only shown as text (sidebar caption, Profile caption, backup manifest), so a suffix is safe; re-check that on the head.

## 4. Inject the theme

Anchor (v4.10 lines 8007–8009):

```python
rf.apply_theme(mode=_THEME_NAME,
               font_scale=_FONT_SCALES.get(st.session_state.get("font_size", "normal"), 1.0))
st.markdown(LEGACY_CSS, unsafe_allow_html=True)
```

Insert **directly after** the `LEGACY_CSS` line (order matters — later CSS wins):

```python
rfo.apply_office_theme(mode=_THEME_NAME)  # office-ui
```

To leave the existing pages' own colours exactly as they are and only add the new parts, use `rfo.apply_office_theme(mode=_THEME_NAME, override_app_palette=False)`.

## 5. One navigation helper

Anchor (v4.10 lines 9633–9638): the block

```python
if _stage_no == 3:
    # v4.10 (Phase 3): Stage 3 is a 5-sub-step accordion (script §3(ဂ)).
```

Insert **directly before** `if _stage_no == 3:`:

```python
# office-ui start
def _rfo_open_substep(sid):
    """Open sub-step "1.1" … "3.5". Button callback: runs before the rerun,
    so setting the page here is enough (same idea as _s3_go_substep)."""
    _n, _k = (int(_x) for _x in str(sid).split("."))
    if _n == 3:
        _s3_go_substep(_k - 1)
        return
    _ids = [_p for _p, _a, _b in _STAGE_SECTIONS[_n][_k - 1][2]]
    _last = st.session_state.get(f"sec_last_{_n}_{_k - 1}")
    st.session_state["page"] = _last if _last in _ids else _ids[0]
# office-ui end
```

It uses only names that exist in v4.10: `_s3_go_substep`, `_STAGE_SECTIONS`, `sec_last_<stage>_<index>`, `st.session_state["page"]`.
**v4.11 check:** if v4.11 added a Stage 2 opener like `_s3_go_substep` (for the Stage 2 accordion), call that for `_n == 2` instead of the generic lines.

## 6. Dashboard

Anchor: `if page == "Dashboard":` (v4.10 line 9640).

**Keep** these lines as they are (later code on the page uses the variables): `_projects = …`, `_transcripts = …`, `_reports = …`, `_audio = …`, `_stages = stage_status()`, `_cur_step = next(…)`, and everything from `with st.expander(T("Stages", "အဆင့်များ")):` down.

**Remove** these four pieces (v4.10 lines 9641–9646 and 9658–9690):

1. `rf.render_banner(current_project(), … eyebrow=T("Project dashboard", …),)`
2. `_render_stage_bar(current_stage=_cur_step)` together with the whole `if _cur_step:` … `else: st.success(T("All 3 stages complete.", …))` block (the `rf.render_next_step(… key="workflow_continue" …)` call)
3. the button with `key="dash_stage3"` and its two body lines
4. `_resp_header, _resp_rows = read_responses()` and the `rf.render_stat_cards([...])` call

**Insert** in their place (after the `_cur_step = …` line):

```python
    # office-ui start — Office dashboard; every number is computed from this project's own files.
    _resp_header, _resp_rows = read_responses()
    _rfo_subs = substep_status()
    _rfo_sum = rfo.progress_summary(_rfo_subs)
    _rfo_themes, _rfo_theme_files = cross_interview_themes()
    rfo.render_dashboard(
        current_project(), _rfo_subs,
        kpis=[
            (len(_resp_rows), T("Interviews done", "အင်တာဗျူး ပြီးစီးမှု")),
            (len(_transcripts), T("Transcripts ready", "Transcript အဆင်သင့်ဖြစ်မှု"), "gold"),
            (len(_reports), T("Reports ready", "Report အဆင်သင့်ဖြစ်မှု"), "blue"),
            (f"{_rfo_sum['pct']}%", T(f"{_rfo_sum['done']} of {_rfo_sum['total']} sub-steps done",
                                      f"အဆင့်ငယ် {_rfo_sum['total']} ခုအနက် {_rfo_sum['done']} ခု ပြီးပြီ")),
        ],
        code_rows=[(_t, sum(_c.values())) for _t, _c in _rfo_themes.items()],
        file_rows=[{"time": _a[0], "file": _a[1], "what": _a[2], "status": (_a[3], "done")}
                   for _a in recent_activity(limit=6)],
        file_columns=[("file", T("File", "ဖိုင်")), ("what", T("Activity", "လုပ်ဆောင်ချက်")),
                      ("time", T("When", "အချိန်")), ("status", T("Status", "အခြေအနေ"))],
        file_status_col="status",
        stage_names={_n: T(_STAGE_SHORT[_n], _STAGE_SHORT_MM[_n]) for _n in (1, 2, 3)},
        on_open=_rfo_open_substep,
        note=T("Project dashboard", "Project ပင်မစာမျက်နှာ"),
    )
    # office-ui end
```

Notes for the applier:
- The left card ("Summary") shows **finding counts per theme** from `cross_interview_themes()` (saved single-transcript analyses). With no saved analysis it shows "Nothing to count yet." — correct, not a bug.
- The files table is `recent_activity()` (v4.10 returns `(time, file name, activity label, status)`).
- The % is `done ÷ total` from `substep_status()` — the same rule as `_render_stage_bar`, so the two cannot disagree.

## 7. Title bar and status line on the stage pages

Anchor (v4.10 lines 9315–9324):

```python
_stage_no = PAGE_STAGE.get(page)
if _stage_no:
    st.session_state[f"stage_last_{_stage_no}"] = page
```

…and, a few lines below, `with st.container(key="rf_stagebar"):`. Insert **directly before** that `with st.container(key="rf_stagebar"):` line (inside the `if _stage_no:` block, same indent):

```python
    rfo.title_bar(current_project(), page_label(page))  # office-ui
```

Anchor (v4.10 lines 12991–12992, the end of the file):

```python
if PAGE_STAGE.get(page) == 3:
    _render_s3_nav_buttons()
```

Insert **directly before** `if PAGE_STAGE.get(page) == 3:`:

```python
# office-ui start
if PAGE_STAGE.get(page):
    _rfo_sum_b = rfo.progress_summary(substep_status())
    rfo.status_bar(T(f"{_rfo_sum_b['done']} of {_rfo_sum_b['total']} sub-steps done · {_rfo_sum_b['pct']}%",
                     f"အဆင့်ငယ် {_rfo_sum_b['total']} ခုအနက် {_rfo_sum_b['done']} ခု ပြီးပြီ · {_rfo_sum_b['pct']}%"),
                   f"v{APP_VERSION}")
# office-ui end
```

## 8. Cleansing as undoable steps (3.2 Data cleansing → "Review & correct")

Anchor (v4.10 lines 11689–11692), inside `elif _dc_tab == 1:`:

```python
            _qc_editor_key = "qc_editor_" + re.sub(r"[^\w]+", "_", _qc_selected)
            if _qc_editor_key not in st.session_state:
                st.session_state[_qc_editor_key] = _qc_path.read_text(encoding="utf-8", errors="replace")
            _qc_corrected_text = st.text_area(T("Transcript text (edit only verified corrections)", …
```

Insert **between** the `if _qc_editor_key not in st.session_state:` block and the `_qc_corrected_text = st.text_area(` line (it must come **before** the text area — Streamlit refuses a change to a widget's value after the widget is drawn):

```python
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
```

Nothing is written to disk by this block. The user still presses the existing **"Save corrected copy"** (`key="qc_save_correction"`), which keeps the original file and writes the audit trail. The step list goes into the existing "Correction note" box, so the audit trail records which steps were applied.

## 9. Grid, explorer and slides (3.4 Analysis → Insights page)

Anchor (v4.10 lines 12384–12392), under `elif page == "Insights":`

```python
    st.write(("✓ " if _ins_quant else "○ ") + T(f"Quantitative numbers saved: {len(_ins_quant)}", …
    if not _ins_qual and not _ins_quant:
```

Insert **between** those two statements:

```python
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
```

As written, the grid is **read-only** (no `editable=`), because v4.10 has nowhere to save a code picked per quote. Step 10 turns coding on — it is optional and Ko Soe's decision.

## 10. OPTIONAL — coding in the grid (adds one new file per project)

Only if Ko Soe says yes. It adds a **new** file `coded_quotes.json` in the project's `notes` folder (`{"codes": {row id: code id}}`). No existing file changes format.

a) Next to `load_codebook` / `save_codebook` (v4.10 line ~8770–8815) add:

```python
# office-ui start
_CODED_QUOTES_FILE = "coded_quotes.json"

def load_coded_quotes():
    try:
        _d = json.loads(_safe_storage_path("notes", _CODED_QUOTES_FILE).read_text(encoding="utf-8"))
        return _d.get("codes", {}) if isinstance(_d, dict) and isinstance(_d.get("codes"), dict) else {}
    except Exception:
        return {}

def save_coded_quotes(codes):
    return store_write_text("notes", _CODED_QUOTES_FILE,
                            json.dumps({"version": 1, "codes": codes}, ensure_ascii=False, indent=1))
# office-ui end
```

b) In step 9, replace the `rfo.evidence_grid(...)` call with:

```python
            _rfo_cb, _rfo_cb_bad = load_codebook()
            _rfo_code_ids = [_c["id"] for _c in _rfo_cb.get("codes", [])]
            _rfo_rows = rfo.apply_saved_codes(_rfo_rows, load_coded_quotes())
            _rfo_df = rfo.evidence_grid(_rfo_rows, [
                ("code", T("Code", "Code")), ("finding", T("Finding", "Finding")), ("quote", T("Quote", "Quote")),
                ("speaker", T("Speaker", "ပြောသူ")), ("source", T("Transcript", "Transcript"))],
                key="rfo_ins_grid", editable=["code"], code_options=_rfo_code_ids)
            if st.button(T("Save codes", "Code များ သိမ်းမယ်"), key="rfo_save_codes", type="primary"):
                save_coded_quotes(rfo.collect_codes(_rfo_df))
                _flash(T("Codes saved.", "Code များ သိမ်းပြီးပါပြီ။"))
                st.rerun()
```

and add `("code", T("Code", "Code"))` as the first entry of the explorer's `dims` list so charts can be filtered and counted by code.
Known limit: the Drive read-back used by `load_codebook` (after a redeploy) is not copied here; `load_coded_quotes` reads the local file only. Add the same Drive fallback if this step is taken.

## 11. OPTIONAL — ribbon tabs instead of the 3-box stage bar

Inside the stage header (step 7's anchor), the body of `with st.container(key="rf_stagebar"):` calls `_render_stage_bar(current_stage=_stage_no)`. To try the ribbon look, replace that one call with:

```python
        def _rfo_open_stage(_n):  # office-ui
            st.session_state["page"] = st.session_state.get(f"stage_last_{_n}", _STAGE_HOME[_n])
        rfo.ribbon_tabs([(_n, f"{_n} · " + T(_STAGE_SHORT[_n], _STAGE_SHORT_MM[_n])) for _n in (1, 2, 3)],
                        current=_stage_no, on_select=_rfo_open_stage)
```

This drops the "X of 10 sub-steps done" line of `_render_stage_bar` on stage pages (step 7's status line shows it at the bottom instead). Leave this step out if in doubt — the existing stage bar works with the new colours.

## 12. Run the branch as a second app (Ko Soe's step)

1. Streamlit Community Cloud → **Create app** → same repository, **Branch: `office-ui`**, Main file path: `app.py`, a new address of his choice.
2. Copy the same secrets from the live app's settings into the new app (done by him, in Streamlit's own Secrets box — never in chat).
3. Sign-in: the app signs in with `st.login()`, and a comment in `app.py` (v4.10 line ~1930) shows the secrets carry `redirect_uri = "https://researchflowmaster.streamlit.app/oauth2callback"`. In the **new app's** secrets that line must be the new address + `/oauth2callback`, and the same address must be added as an allowed redirect address in the Google sign-in settings the live app uses. Otherwise sign-in fails on the new address. (Read from a code comment only — his real secrets were not seen.)
4. Both apps then use the same Drive storage — the second app reads and writes the **real** projects. Test on a test project.

## 13. Test checklist (on the second app, at his computer screen)

- [ ] App starts with no red error box; sidebar shows the `-office` version.
- [ ] Dashboard: green title bar, 4 number cards, 3 boxes with arrows listing 1.1–3.5, summary bars (or "Nothing to count yet."), files table, one green Continue button, green status line.
- [ ] Clicking each of the 10 sub-steps opens the right page (3.2 → Data Cleansing "Quality checks", 3.3 → Codebook).
- [ ] The % on the Dashboard equals the % on the stage bar of a stage page.
- [ ] Light and Dark both readable; EN and MM both show (no English left over in the new parts in MM).
- [ ] Data cleansing → Review & correct: add 2 steps, Undo last, add again, "Send result to the editor", then "Save corrected copy" → a corrected copy appears, original unchanged, audit trail shows the step list.
- [ ] Insights with at least one saved analysis: Grid shows one row per quote; Explore filters change the chart and the row count; Slides show finding → quote → source, and a finding without a quote shows the red "No quote attached" tag.
- [ ] Insights with no saved analysis: the page looks as before.
- [ ] Old pages (Client Brief, Fieldworks, Reports) still work and look sane with the darker green.
- [ ] Phone: pages are readable (this look is not meant for phone work).
- [ ] The live app (`main`) is unchanged.

## 14. Undo

- Whole thing: delete the second Streamlit app and the `office-ui` branch. `main` was never touched.
- After a merge: remove every block between `# office-ui start` / `# office-ui end` and every line ending `# office-ui`, restore the four removed Dashboard pieces from the previous commit, set `APP_VERSION` back, delete `rf_office.py`. Or simply revert the merge commit.
- Step 10 only: the extra file `coded_quotes.json` can stay (nothing else reads it) or be deleted by hand.
