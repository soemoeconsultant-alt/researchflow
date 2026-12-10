"""rf_charts.py — item 25 Charts (survey numbers with filters).

Pure-Python Quant charting for ResearchFlow Office. Stdlib only, no AI
calls, never writes files. All numbers come from caller-supplied survey
rows; nothing is invented, estimated, or filled in.

Rules (from report-style-spec-2026-12-09.md §v1/v2.2 and
quant-report-patterns-2026-12-10.md):
- Hero = T2B % + mean, with scale + base, on every analysis slide.
  Top-Box 4-5 stays for 5-point satisfaction scales; T2B (top 2 of 5)
  for liking / purchase intent.
- Base on every figure. Never show a % without its base.
- Never a bare % when base n < 10: return the count only + the
  "(*)" small-base flag (Samsung does this).
- Significance letters at 95% (two-proportion z-test, pure Python).
  Pairs with either base < 30 are not tested; the note then says
  "bases too small for significance — show counts only".
- One question cut by break variables (Locations / Profiles /
  Family Size & Income in Shwe Kyee) — split_series does this.
- Deltas are points vs the comparison group, never a bare (+x%).

Survey row shape (the caller passes rows in):
    {"respondent_id": str, "question": str, "value": str|int|float,
     "breaks": {"location": str, "profile": str, ...}}
"breaks" is optional. validate_rows() keeps only well-formed rows and
reports dropped rows honestly — it never silently invents data.

Public API:
- validate_rows(rows) -> (kept_rows, dropped_info)
- tabulate(rows, question, break_by=None, break_value=None) -> dict
- split_series(rows, question, break_by) -> dict
- significance_note(split_result) -> dict
- render_charts_page(st, rows=None, question=None, break_by=None,
                     project_config=None) -> dict | None
"""

import math

# --- thresholds (from the report rules) ---------------------------------
MIN_BASE_PCT = 10   # below this base, no % — count only + "(*)"
MIN_BASE_SIG = 30   # below this base, no significance test for the pair
SMALL_BASE_FLAG = "(*)"
T2B_MIN = 4         # Top-2-Box on a 1-5 scale = values 4 and 5


# --- validation ----------------------------------------------------------
def _is_number(value):
    """True for int/float that is not a bool."""
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def validate_rows(rows):
    """Keep only well-formed survey rows; report dropped rows honestly.

    A row is well-formed when it is a dict with a non-empty string
    "respondent_id", a non-empty string "question", a present "value"
    that is str / int / float (not bool, not None), and — when present —
    a "breaks" dict of string -> string.

    Returns (kept_rows, dropped_info) where dropped_info is a list of
    {"row_index": int, "reason": str}. Never raises on bad input:
    a non-list input returns ([], [one entry explaining it]).
    """
    if not isinstance(rows, list):
        return [], [{"row_index": -1, "reason": "rows is not a list"}]
    kept = []
    dropped = []
    for i, row in enumerate(rows):
        if not isinstance(row, dict):
            dropped.append({"row_index": i, "reason": "row is not a dict"})
            continue
        respondent_id = row.get("respondent_id")
        if not isinstance(respondent_id, str) or not respondent_id.strip():
            dropped.append({"row_index": i,
                            "reason": "missing or empty respondent_id"})
            continue
        question = row.get("question")
        if not isinstance(question, str) or not question.strip():
            dropped.append({"row_index": i,
                            "reason": "missing or empty question"})
            continue
        if "value" not in row or row["value"] is None:
            dropped.append({"row_index": i, "reason": "missing value"})
            continue
        value = row["value"]
        if isinstance(value, bool) or not isinstance(value, (str, int, float)):
            dropped.append({"row_index": i,
                            "reason": "value is not str/int/float"})
            continue
        if isinstance(value, str) and not value.strip():
            dropped.append({"row_index": i, "reason": "empty string value"})
            continue
        breaks = row.get("breaks", {})
        if breaks is None:
            breaks = {}
        if not isinstance(breaks, dict):
            dropped.append({"row_index": i,
                            "reason": "breaks is not a dict"})
            continue
        bad_break = [k for k, v in breaks.items()
                     if not isinstance(k, str)
                     or not isinstance(v, str)]
        if bad_break:
            dropped.append({"row_index": i,
                            "reason": "breaks must be string -> string"})
            continue
        kept.append({"respondent_id": respondent_id.strip(),
                     "question": question.strip(),
                     "value": value,
                     "breaks": dict(breaks)})
    return kept, dropped


# --- tabulation ----------------------------------------------------------
def _pct(n, base):
    """Percentage rounded to 1 decimal, or None when base is too small."""
    if base < MIN_BASE_PCT:
        return None
    return round(100.0 * n / base, 1)


def _is_rating(values):
    """True when every value is numeric inside a 1-5 scale."""
    if not values:
        return False
    return all(_is_number(v) and 1 <= v <= 5 for v in values)


def tabulate(rows, question, break_by=None, break_value=None):
    """Count one question in pure Python. Never invents a number.

    rows: survey rows (validated internally; malformed rows are dropped
    and counted in "dropped", never silently used).
    question: exact question string to count.
    break_by / break_value: when both given, count only rows whose
    breaks[break_by] == break_value.

    Returns a dict:
      question, break_by, break_value, base (N), small_base (base < 10),
      options [{value, n, pct, flag}], t2b_pct (1-5 ratings only, None
      when base < 10), mean (numeric answers only, None otherwise),
      scale_min/scale_max (1/5 for rating questions, else None),
      dropped (malformed rows ignored).
    % is None + flag "(*)" whenever base < MIN_BASE_PCT.
    mean is None for non-numeric answers.
    """
    kept, dropped = validate_rows(rows)
    selected = [r for r in kept if r["question"] == question]
    if break_by is not None and break_value is not None:
        selected = [r for r in selected
                    if r["breaks"].get(break_by) == break_value]
    base = len(selected)
    small_base = base < MIN_BASE_PCT
    values = [r["value"] for r in selected]

    counts = {}
    for v in values:
        counts[v] = counts.get(v, 0) + 1
    numeric = all(_is_number(v) for v in values)
    if numeric:
        ordered = sorted(counts, key=lambda v: float(v))
    else:
        ordered = sorted(counts, key=lambda v: (-counts[v], str(v)))
    options = []
    for v in ordered:
        n = counts[v]
        pct = _pct(n, base)
        options.append({"value": v, "n": n, "pct": pct,
                        "flag": SMALL_BASE_FLAG if pct is None else ""})

    rating = _is_rating(values)
    mean = None
    t2b_pct = None
    scale_min = scale_max = None
    if rating:
        scale_min, scale_max = 1, 5
        if base > 0:
            mean = round(sum(float(v) for v in values) / base, 2)
            t2b_n = sum(1 for v in values if float(v) >= T2B_MIN)
            t2b_pct = _pct(t2b_n, base)
    elif numeric and base > 0:
        # Numeric but not a 1-5 scale: a mean is still honest, T2B is not.
        mean = round(sum(float(v) for v in values) / base, 2)

    return {"question": question,
            "break_by": break_by,
            "break_value": break_value,
            "base": base,
            "small_base": small_base,
            "options": options,
            "t2b_pct": t2b_pct,
            "mean": mean,
            "scale_min": scale_min,
            "scale_max": scale_max,
            "dropped": len(dropped)}


def split_series(rows, question, break_by):
    """One series per break value, plus the Total — pure Python.

    Returns {"question", "break_by", "total": tabulate(...),
             "series": [tabulate(...) per break value, sorted by name]}.
    Each series carries its own base, its own "(*)" flag when its base
    is < 10, and its own T2B / mean. Series bases sum to the Total base
    (rows without that break key are counted in Total only, and named
    in "missing_break_rows").
    """
    kept, dropped = validate_rows(rows)
    question_rows = [r for r in kept if r["question"] == question]
    total = tabulate(rows, question)
    break_values = sorted({r["breaks"][break_by] for r in question_rows
                           if break_by in r["breaks"]})
    series = []
    for value in break_values:
        series.append(tabulate(rows, question,
                               break_by=break_by, break_value=value))
    missing = sum(1 for r in question_rows if break_by not in r["breaks"])
    return {"question": question,
            "break_by": break_by,
            "total": total,
            "series": series,
            "missing_break_rows": missing,
            "dropped": len(dropped)}


# --- significance --------------------------------------------------------
def _z_test_proportions(x1, n1, x2, n2):
    """Two-proportion z-test (pooled). Returns True if p < 0.05.

    x1/n1 and x2/n2 are successes/trials. Pure Python, normal
    approximation via math.erf. Returns False whenever the test cannot
    run (zero base, zero standard error).
    """
    if n1 <= 0 or n2 <= 0:
        return False
    p1 = x1 / n1
    p2 = x2 / n2
    pooled = (x1 + x2) / (n1 + n2)
    se2 = pooled * (1.0 - pooled) * (1.0 / n1 + 1.0 / n2)
    if se2 <= 0:
        return False
    z = (p1 - p2) / math.sqrt(se2)
    # Two-sided p-value from the standard normal CDF.
    p_value = 2.0 * (1.0 - 0.5 * (1.0 + math.erf(abs(z) / math.sqrt(2.0))))
    return p_value < 0.05


def _series_metric(series_tab):
    """Comparison metric for one series: T2B % if it has one, else the
    largest option's %. Returns (pct, successes, base) or None when the
    series has no usable % (small base) or no options."""
    if series_tab["base"] == 0 or not series_tab["options"]:
        return None
    if series_tab["t2b_pct"] is not None:
        pct = series_tab["t2b_pct"]
        successes = round(pct / 100.0 * series_tab["base"])
        return pct, successes, series_tab["base"]
    top = max(series_tab["options"], key=lambda o: o["n"])
    if top["pct"] is None:
        return None
    return top["pct"], top["n"], series_tab["base"]


def significance_note(split_result):
    """Significance letters at 95% for a split_series() result.

    Only pairs where BOTH bases are >= 30 are tested. Letters follow the
    report convention: values sharing a letter are NOT significantly
    different; different letters mean significantly different at 95%.

    Returns {"note": str, "letters": {break_value: "a"/"ab"/...},
             "significant_pairs": [(a, b), ...],
             "tested": bool}.
    When no pair qualifies, letters is {} and the note says
    "bases too small for significance — show counts only".
    Never claims significance it did not compute.
    """
    series = split_result.get("series", [])
    metrics = {}
    for tab in series:
        metric = _series_metric(tab)
        if metric is not None:
            metrics[tab["break_value"]] = metric
    if len(metrics) < 2:
        return {"note": ("bases too small for significance — "
                         "show counts only"),
                "letters": {},
                "significant_pairs": [],
                "tested": False}

    names = sorted(metrics, key=lambda k: -metrics[k][0])
    # Pairwise tests, only where both bases qualify.
    different = set()  # frozenset({a, b}) pairs that differ at 95%
    tested_any = False
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            a, b = names[i], names[j]
            _, xa, na = metrics[a]
            _, xb, nb = metrics[b]
            if na < MIN_BASE_SIG or nb < MIN_BASE_SIG:
                continue
            tested_any = True
            if _z_test_proportions(xa, na, xb, nb):
                different.add(frozenset((a, b)))
    if not tested_any:
        return {"note": ("bases too small for significance — "
                         "show counts only"),
                "letters": {},
                "significant_pairs": [],
                "tested": False}

    # Greedy letter assignment in descending-metric order: a series
    # inherits the letters of every earlier series it does NOT differ
    # from; it gets a fresh letter only when it differs from all earlier.
    letters = {}
    next_letter = ord("a")
    for name in names:
        inherited = set()
        for earlier in names[:names.index(name)]:
            if frozenset((name, earlier)) not in different:
                inherited |= set(letters[earlier])
        if not inherited:
            inherited = {chr(next_letter)}
            next_letter += 1
        letters[name] = "".join(sorted(inherited))

    sig_pairs = sorted((tuple(sorted(p)) for p in different))
    metric_name = ("T2B" if all(t["t2b_pct"] is not None for t in series
                                if t["break_value"] in metrics)
                   else "top option")
    parts = ["Significance (95%, two-proportion z-test, "
             "pairs with base < 30 not tested):"]
    for name in names:
        pct, _, n = metrics[name]
        parts.append("  %s (%s) %s %.1f%% (n=%d)"
                     % (name, letters[name], metric_name, pct, n))
    if sig_pairs:
        parts.append("Significantly different at 95%: "
                     + "; ".join("%s vs %s" % p for p in sig_pairs) + ".")
    else:
        parts.append("No significant differences at 95% between breaks.")
    parts.append("Letters: values sharing a letter are not "
                 "significantly different.")
    return {"note": "\n".join(parts),
            "letters": letters,
            "significant_pairs": sig_pairs,
            "tested": True}


# --- render --------------------------------------------------------------
def render_charts_page(st, rows=None, question=None, break_by=None,
                       project_config=None):
    """Render the Charts page (item 25). Streamlit imported lazily.

    Shows: a question picker, a break filter picker, the hero line
    (T2B % + mean + base N) for rating questions, a data table
    (option | n | % | flag), a native st.bar_chart of the split series,
    small-base "(*)" flags next to flagged cells, and the significance
    note. Chart data comes only from tabulate()/split_series().

    project_config is optional: {"scales": {question: {"anchors": str}}}
    prints the scale anchors next to the hero line when present.

    Empty state is honest: "no survey rows yet" — never fake numbers.
    Returns the Total tabulation dict, or None when there is no data.
    """
    # Streamlit is used only through the passed-in `st` object; the
    # import below is lazy and guarded so the pure functions stay usable
    # (and testable) where Streamlit is not installed.
    try:
        import streamlit  # noqa: F401
    except ImportError:
        pass
    if rows is None:
        rows = []
    kept, dropped = validate_rows(rows)
    if not kept:
        st.info("No survey rows yet — upload or enter survey data first.")
        if dropped:
            st.warning("⚠️ %d row(s) were dropped as malformed."
                       % len(dropped))
        return None
    if dropped:
        st.warning("⚠️ %d row(s) dropped as malformed — "
                   "they are not counted anywhere." % len(dropped))

    questions = sorted({r["question"] for r in kept})
    if question is not None and question in questions:
        default_idx = questions.index(question)
    else:
        default_idx = 0
    question = st.selectbox("Question", questions, index=default_idx)

    break_keys = sorted({k for r in kept for k in r["breaks"]})
    break_options = ["Total only"] + break_keys
    if break_by is not None and break_by in break_keys:
        break_idx = break_options.index(break_by)
    else:
        break_idx = 0
    break_choice = st.selectbox("Split by", break_options, index=break_idx)
    break_by = None if break_choice == "Total only" else break_choice

    total = tabulate(rows, question)
    anchors = ""
    if project_config and isinstance(project_config, dict):
        scales = project_config.get("scales", {})
        if isinstance(scales, dict) and question in scales:
            anchors = scales[question].get("anchors", "") or ""

    # Hero line: T2B % + mean + base N (spec v2.2).
    hero_bits = ["Base N=%d" % total["base"]]
    if total["mean"] is not None:
        hero_bits.append("Mean %.2f / 5" % total["mean"])
    if total["t2b_pct"] is not None:
        hero_bits.append("T2B %.1f%%" % total["t2b_pct"])
    elif total["scale_min"] == 1 and total["base"] < MIN_BASE_PCT:
        hero_bits.append("T2B — (*) small base")
    if anchors:
        hero_bits.append("Scale: %s" % anchors)
    st.subheader(" · ".join(hero_bits))

    # Data table: option | n | % | flag.
    table_rows = []
    for opt in total["options"]:
        pct_text = ("%.1f%%" % opt["pct"]) if opt["pct"] is not None \
            else "— (*)"
        table_rows.append({"Option": str(opt["value"]),
                           "n": opt["n"],
                           "%": pct_text,
                           "": opt["flag"]})
    st.table(table_rows)

    if break_by is not None:
        split = split_series(rows, question, break_by)
        note = significance_note(split)
        chart_data = {}
        for tab in split["series"]:
            metric = _series_metric(tab)
            if metric is not None:
                chart_data[tab["break_value"]] = metric[0]
        if chart_data:
            st.bar_chart(chart_data)
        else:
            st.info("Chart not shown — every break base is below %d, "
                    "counts only." % MIN_BASE_PCT)
        flagged = [t["break_value"] for t in split["series"]
                   if t["small_base"]]
        if flagged:
            st.caption("(*) Small base — %s: counts only, no %%."
                       % ", ".join(flagged))
        if split["missing_break_rows"]:
            st.caption("%d row(s) have no '%s' break — counted in "
                       "Total only." % (split["missing_break_rows"],
                                        break_by))
        st.caption(note["note"])
    return total


APP_PY_NEED = """
Hook-up for app.py (menu wiring itself lives in rf_office.py, helper's side):
    from rf_charts import render_charts_page
    render_charts_page(st, rows=survey_rows, project_config=project_config)
— Call inside the Charts menu tab (item 25) in rf_office.py.
— Survey rows source: the caller passes rows in. Expected row shape:
    {"respondent_id": str, "question": str, "value": str|int|float,
     "breaks": {"location": str, "profile": str, ...}}
  Suggested file: the project's survey data file (one file per project,
  JSON list of rows). This module never reads a file itself.
— project_config is optional: {"scales": {question: {"anchors": str}}}
  prints scale anchors next to the hero line.
— Significance is a simple two-proportion z-test at 95% in pure Python,
  not a full statistics package: it compares T2B % (or the top option %)
  between break values, only when both bases are >= 30. Pairs below that
  are not tested; the note says so plainly.
— This module never writes a file.
"""
