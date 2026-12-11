"""rf_charts_page.py — Charts wiring: saved survey files -> rf_charts.

Reads the project's saved survey CSV/XLSX files (Fieldwork survey_files
meta + cleaned copies in notes/), lets the user pick a question column
and an optional split column, converts wide survey rows to rf_charts
long rows, and renders Python-tabulated results: hero (base N, mean,
T2B), bar chart, table, split table, significance note.

Evidence rules: every number from rf_charts.tabulate/split_series in
Python; base N always shown; base < 10 = count only + "(*)"; blank
answers are counted and reported, never silently dropped or filled;
empty state is honest. This module never writes files, never calls AI.
"""

import csv
import io
import re
from pathlib import Path

try:
    import rf_charts as _charts
except Exception:  # guarded: page shows honest unavailable message
    _charts = None

MAX_SPLIT_VALUES = 20
_ID_HINTS = ("respondent_id", "respondent id", "id", "_id", "uuid",
             "submission_id", "instanceid")


# --- file discovery / reading -------------------------------------------
def discover_survey_files(notes_dir, survey_meta=None):
    """Saved survey files that exist: meta-listed first, then cleaned
    copies (*_cleaned_v*.csv). Returns [Path], deduped by name."""
    notes_dir = Path(notes_dir)
    found, seen = [], set()
    for entry in survey_meta or []:
        name = str(entry.get("name", "")) if isinstance(entry, dict) else ""
        if name and name not in seen and (notes_dir / name).exists():
            found.append(notes_dir / name)
            seen.add(name)
    if notes_dir.is_dir():
        for path in sorted(notes_dir.glob("*_cleaned_v*.csv")):
            if path.name not in seen:
                found.append(path)
                seen.add(path.name)
    return found


def read_survey_file(path, sheet=None):
    """Read CSV/XLSX -> (columns, records, sheet_names).

    records: list of dict column -> raw value (str/int/float/None).
    Duplicate/blank headers get unique names (col, col_2, column_3)
    so no column is silently lost. Raises ValueError with a plain
    message when the file cannot be read.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        text = path.read_bytes().decode("utf-8-sig", errors="replace")
        rows = list(csv.reader(io.StringIO(text)))
        sheet_names = []
    elif suffix in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise ValueError("openpyxl is not installed — XLSX cannot "
                             "be read; save the file as CSV instead.")
        wb = load_workbook(path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        ws = wb[sheet] if sheet in sheet_names else wb[sheet_names[0]]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        raise ValueError("Unsupported survey file type: %s" % suffix)
    rows = [r for r in rows if any(c is not None and str(c).strip()
                                    for c in r)]
    if not rows:
        return [], [], sheet_names
    columns, seen = [], {}
    for i, head in enumerate(rows[0]):
        name = str(head).strip() if head is not None else ""
        if not name:
            name = "column_%d" % (i + 1)
        if name in seen:
            seen[name] += 1
            name = "%s_%d" % (name, seen[name])
        else:
            seen[name] = 1
        columns.append(name)
    records = []
    for row in rows[1:]:
        rec = {}
        for i, col in enumerate(columns):
            rec[col] = row[i] if i < len(row) else None
        records.append(rec)
    return columns, records, sheet_names


# --- wide -> long conversion --------------------------------------------
def _coerce(value):
    """Blank -> None; numeric strings -> int/float (scale detection);
    other values trimmed strings. Booleans pass through as text."""
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    if not text:
        return None
    if re.fullmatch(r"-?\d+", text):
        return int(text)
    if re.fullmatch(r"-?\d+\.\d+", text):
        return float(text)
    return text


def _id_column(columns):
    lowered = {c.lower().strip(): c for c in columns}
    for hint in _ID_HINTS:
        if hint in lowered:
            return lowered[hint]
    return None


def records_to_rows(records, question_col, split_col=None,
                    id_col=None):
    """Wide records -> rf_charts long rows for one question.

    Returns (rows, missing) where missing = blank answers skipped
    (reported to the user, never counted in the base). Split values
    are strings; blank split = row counted in Total only.
    """
    rows, missing = [], 0
    for i, rec in enumerate(records):
        value = _coerce(rec.get(question_col))
        if value is None:
            missing += 1
            continue
        rid = ""
        if id_col:
            rid = str(rec.get(id_col) or "").strip()
        if not rid:
            rid = "row_%d" % (i + 1)
        breaks = {}
        if split_col:
            split_val = _coerce(rec.get(split_col))
            if split_val is not None:
                breaks[split_col] = str(split_val)
        rows.append({"respondent_id": rid,
                     "question": question_col,
                     "value": value,
                     "breaks": breaks})
    return rows, missing


def column_stats(columns, records):
    """Per-column answered count + distinct count (picker guidance)."""
    stats = {}
    for col in columns:
        vals = [_coerce(r.get(col)) for r in records]
        answered = [v for v in vals if v is not None]
        stats[col] = {"answered": len(answered),
                      "distinct": len({str(v) for v in answered})}
    return stats


def chart_table(total):
    """Tabulation -> display rows (Option | n | % | flag)."""
    out = []
    for opt in total["options"]:
        out.append({
            "Option": str(opt["value"]),
            "n": opt["n"],
            "%": ("%.1f%%" % opt["pct"]) if opt["pct"] is not None
                 else "— (*)",
            "": opt["flag"],
        })
    return out


def split_table(split):
    """Split result -> display rows (Split | Base N | Mean | T2B | top)."""
    out = []
    for tab in split["series"]:
        top = max(tab["options"], key=lambda o: o["n"], default=None)
        out.append({
            "Split": str(tab["break_value"]),
            "Base N": tab["base"],
            "Mean": ("%.2f" % tab["mean"]) if tab["mean"] is not None
                    else "—",
            "T2B": ("%.1f%%" % tab["t2b_pct"])
                   if tab["t2b_pct"] is not None
                   else ("— (*)" if tab["small_base"] else "—"),
            "Top option": ("%s (%d)" % (top["value"], top["n"]))
                          if top else "—",
        })
    return out


# --- render --------------------------------------------------------------
def render_charts_section(st, notes_dir, survey_meta=None, T=None):
    """Charts section for the Quantitative Analysis page.

    T(en, mm) optional translator from app.py. Returns the Total
    tabulation dict, or None in the honest empty/unavailable states.
    """
    def t(en, mm=None):
        return T(en, mm) if T else en

    st.subheader(t("Charts — saved survey data",
                   "Charts — သိမ်းထားတဲ့ survey data"))
    if _charts is None:
        st.warning("⚠️ " + t("Charts module unavailable — rf_charts.py "
                              "could not be loaded.",
                              "Charts module မရပါ — rf_charts.py load မရပါ။"))
        return None
    files = discover_survey_files(notes_dir, survey_meta)
    if not files:
        st.info(t("No saved survey files yet — add a CSV or XLSX in "
                  "Fieldwork → Collect data (Survey data), then return "
                  "here. Charts are counted in Python from the saved "
                  "file; nothing is estimated.",
                  "Survey file မရှိသေးပါ — Fieldwork → Collect data "
                  "(Survey data) မှာ CSV/XLSX အရင်တင်ပါ။"))
        return None

    name = st.selectbox(t("Survey file", "Survey file"),
                        [f.name for f in files], key="charts_file")
    path = next(f for f in files if f.name == name)
    sheet = None
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            _, _, sheets = read_survey_file(path)
        except Exception as e:
            st.error(t("Could not read the file: %s" % e,
                       "File ဖတ်မရပါ: %s" % e))
            return None
        if len(sheets) > 1:
            sheet = st.selectbox(t("Worksheet", "Worksheet"), sheets,
                                 key="charts_sheet")
    try:
        columns, records, _ = read_survey_file(path, sheet=sheet)
    except Exception as e:
        st.error(t("Could not read the file: %s" % e,
                   "File ဖတ်မရပါ: %s" % e))
        return None
    if not columns or not records:
        st.info(t("This survey file has no data rows yet.",
                  "ဒီ survey file မှာ data row မရှိသေးပါ။"))
        return None

    stats = column_stats(columns, records)
    question = st.selectbox(
        t("Question column", "မေးခွန်း column"), columns,
        format_func=lambda c: "%s (answered %d, %d distinct)"
                              % (c, stats[c]["answered"],
                                 stats[c]["distinct"]),
        key="charts_question")
    split_options = [t("Total only", "Total ပဲ")] + \
        [c for c in columns if c != question]
    split_choice = st.selectbox(t("Split by (optional)",
                                  "ခွဲပြရန် (ရွေးချယ်နိုင်)"),
                                split_options, key="charts_split")
    split_col = None if split_choice == split_options[0] else split_choice
    if split_col and stats[split_col]["distinct"] > MAX_SPLIT_VALUES:
        st.warning("⚠️ " + t(
            "'%s' has %d distinct values — too many to split readably "
            "(max %d). Showing Total only."
            % (split_col, stats[split_col]["distinct"], MAX_SPLIT_VALUES),
            "'%s' မှာ တန်ဖိုး %d မျိုး ရှိတယ် — ခွဲပြဖို့ များလွန်းတယ်။"
            % (split_col, stats[split_col]["distinct"])))
        split_col = None

    rows, missing = records_to_rows(records, question, split_col,
                                    id_col=_id_column(columns))
    if not rows:
        st.info(t("No answers in '%s' yet — every row is blank."
                  % question,
                  "'%s' မှာ အဖြေ မရှိသေးပါ။" % question))
        return None
    if missing:
        st.caption(t("%d blank answer(s) not counted in the base."
                     % missing,
                     "ဗလာအဖြေ %d ခု base ထဲ မပါပါ။" % missing))

    total = _charts.tabulate(rows, question)
    hero = ["Base N=%d" % total["base"]]
    if total["mean"] is not None:
        hero.append("Mean %.2f%s" % (total["mean"],
                    " / 5" if total["scale_max"] == 5 else ""))
    if total["t2b_pct"] is not None:
        hero.append("T2B %.1f%%" % total["t2b_pct"])
    elif total["scale_min"] == 1 and total["small_base"]:
        hero.append("T2B — (*) small base")
    st.markdown("**%s**" % " · ".join(hero))

    chart_data = {str(o["value"]): o["n"] for o in total["options"]}
    if chart_data:
        st.bar_chart(chart_data)
    st.table(chart_table(total))
    if total["small_base"]:
        st.caption("(*) " + t("Small base (N < 10) — counts only, no %.",
                              "Base နည်းတယ် (N < 10) — အရေအတွက်ပဲ၊ % မပြပါ။"))

    if split_col:
        split = _charts.split_series(rows, question, split_col)
        st.markdown("**%s**" % t("Split by %s" % split_col,
                                 "%s အလိုက် ခွဲပြချက်" % split_col))
        st.table(split_table(split))
        flagged = [str(s["break_value"]) for s in split["series"]
                   if s["small_base"]]
        if flagged:
            st.caption("(*) " + t("Small base — %s: counts only, no %%."
                                  % ", ".join(flagged),
                                  "Base နည်းတယ် — %s။"
                                  % ", ".join(flagged)))
        if split["missing_break_rows"]:
            st.caption(t("%d row(s) have no '%s' value — counted in "
                         "Total only."
                         % (split["missing_break_rows"], split_col),
                         "Row %d ခုမှာ '%s' တန်ဖိုး မရှိပါ — Total ထဲပဲ ပါပါတယ်။"
                         % (split["missing_break_rows"], split_col)))
        st.caption(_charts.significance_note(split)["note"])
    return total
