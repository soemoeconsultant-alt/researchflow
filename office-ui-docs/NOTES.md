# NOTES.md — what was checked, what was not, and the limits

Prepared 2026-12-09 (Asia/Rangoon), together with `rf_office.py` and `APPLY.md`.

## What was checked

Only `rf_office.py`, on its own:

- It compiles (Python 3.12.3).
- 55 standalone checks passed, using a small stand-in for Streamlit (Streamlit is not installed on the machine where this was written) and real pandas 2.1.4. Test inputs were made up in memory for the check only and are not in the package. Covered:
  - EN / MM switch and Light / Dark switch follow `st.session_state["lang"]` and `["theme"]`.
  - CSS: brackets balance, every colour variable used is defined in both palettes, both palettes have the same keys, the two brand colours `#0f5132` and `#d4af37` are present.
  - Progress: done ÷ total, current sub-step, per-stage counts.
  - Transcript → rows: speaker labels, `[MM:SS]` before or after the label, long stamps like `[113:25]`, lines without a label joined to the turn above, `[unclear]` kept.
  - Findings → rows and → slides: a finding without a quote is kept and marked, never hidden or dressed up; text is escaped.
  - Cleansing steps: each step's result, order, change counts, undo, remove, clear; no steps = original text; Burmese text and name call-outs untouched.
  - Counting and filtering by group / code / speaker.
  - Every render function runs through once in EN+light, EN+dark, MM+light, MM+dark without error; widget keys are unique and all start with `rfo_`; clicking a project-map row, a ribbon tab and the Continue button calls the callback with the right id.
- The Python snippets in `APPLY.md` parse as Python (the shortened anchor quotes excluded).

## What was NOT checked

- **Not run inside the real app.** `app.py` and `rf_design.py` were only read as plain text (v4.10 copy, commit `0eadfccb`). They were not run, compiled, imported or changed. So no one has yet seen this look on a screen — colours, spacing and the ribbon may need a round of look-fixes after the first run.
- **Not run on real Streamlit.** The stand-in does not draw anything and does not enforce Streamlit's rules. Argument names were written for the pinned `streamlit==1.67.0` from memory of the Streamlit API, not tested against it.
- **v4.11 (current `main`) was not read.** Only its commit title is known. Stage 2 code changed there; anchors must be re-found by text.
- Nothing behind sign-in, no Drive, no Gemini, no phone, no real project data.
- `APPLY.md` step 12.3 (sign-in address) comes from a code comment, not from his real settings.

## Could not match in the code

1. **There is no saved "coded quotes" data in v4.10.** The codebook exists (`load_codebook()`), but nothing stores which quote got which code — a comment in the code calls the coding step "a later version". So the grid in `APPLY.md` step 9 is read-only, and step 10 (optional) adds one new file `coded_quotes.json` to make coding real. That is a product decision for Ko Soe, not a styling change.
2. **"Group" has no field of its own on a quote.** A quote carries `speaker` and `source` (the transcript file). The explorer therefore offers "Group / transcript" = the source file. If one FGD = one transcript, that is the group.
3. **"Code summary" on the Dashboard** uses finding counts per theme from `cross_interview_themes()`, because per-code counts do not exist until step 10 is taken.

## Office elements Streamlit cannot do exactly

| Office element | What Streamlit allows | What the package does |
|---|---|---|
| Ribbon with icon buttons | No custom toolbar; only its own buttons in columns | Tab row + groups of text buttons with a group label under them (`ribbon_tabs`, `tool_group`). No icons. |
| Formula bar you can type in | Not possible to tie to a grid cell | A display line showing what the grid holds (`formula_bar`). |
| Excel grid look (green header, banded rows) | `st.data_editor` / `st.dataframe` draw on a canvas; CSS cannot colour them | Green header and banding apply to the HTML tables (`files_table`). The editable grid keeps Streamlit's own look. |
| Dark-mode grid | `rf_design.py` darkens canvas grids and charts by inverting them | Left as is. In Dark the green chart bars will look shifted in colour. |
| Sheet tabs at the bottom | `st.tabs` sits at the top only | Tabs at the top (Grid / Explore / Slides). |
| Status bar fixed to the window bottom | Only sticky inside the page, and Stage 3 already has the sticky button row | A plain status line at the end of the page. |
| Power BI cross-filter (click a bar to filter) | Bar clicks are not passed back by `st.bar_chart` | Filter boxes on the left; chart and table follow them. |
| Power Query step list with drag-reorder | No drag and drop | Ordered list with remove-one, Undo last, Clear all. |
| PowerPoint slide editing | None | One 16:9 card at a time, Previous / Next. Export stays with the app's own Reports page. |
| Instant response | Every click re-runs the whole page | Same as the rest of the app. |

## Risks

- **CSS can break on a Streamlit upgrade.** The look hooks onto Streamlit's `st-key-…` classes and button markup, the same way `rf_design.py` does. Keep the version pinned; re-check the look after any upgrade.
- **Colour clash.** `apply_office_theme()` by default also shifts a few of the app's own colour variables to the dark green (banner, links, secondary buttons). If an existing page looks wrong, switch that off with `override_app_palette=False`.
- **Duplicate key.** `continue_button()` defaults to key `rfo_continue`. Using it twice on one page needs a second key that starts with `rfo_continue` or `rfo_next`.
- **The second app shares the real Drive data** with the live app. Test on a test project.
- **Dashboard load.** `cross_interview_themes()` reads the saved analysis files on every Dashboard run. With many files it may slow the page; drop `code_rows=` if so.
- **Cleansing steps are narrow on purpose** (spaces, blank lines, invisible characters, label shape, exact find-and-replace). Find-and-replace changes every exact match, including inside speech — the change count and the editor let him check before saving.
- **Phone.** Readable only. The ribbon and grid are not shaped for phone work, as he judged.
