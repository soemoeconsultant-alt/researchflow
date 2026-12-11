"""
rf_excel_design.py — Excel observation workbook design (2026-12-11).

Companion to rf_report_design.py (PPTX) / rf_docx_design.py (DOCX). Same
ReportTheme colours/fonts as parameters. Follows the owner's observation
notes workbook shape (Summary + fieldwork notes sheets) and the v4 preview:
theme-coloured header row, banded rows, sheet tabs.

One separate, removable function (owner direction 2026-12-11):
  * build_observation_workbook — Observation Log + Summary + Actions

Evidence rules: Summary counts are computed here in Python from the log
rows passed in — never typed in separately, so summary can never disagree
with the log. Shares show their base; base < 10 -> "(*)", no %.

Dependency: openpyxl.
"""

from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from rf_report_design import DEFAULT_THEME, SMALL_BASE

DEFAULT_COLUMNS = ["Date", "Outlet", "Location", "Observer", "Category",
                   "Observation", "Photo ref", "Follow-up"]
DEFAULT_WIDTHS = [13, 18, 18, 16, 18, 52, 14, 22]
ACTION_COLUMNS = ["Action", "Owner", "Due", "Status"]
ACTION_WIDTHS = [52, 20, 14, 16]
STATUSES = ["Open", "In progress", "Done", "Dropped"]


def _fill(hex_color):
    return PatternFill("solid", fgColor=str(hex_color).replace("#", ""))


def _font(theme, size=11, bold=False, color=None):
    return Font(name=theme.body_font, size=size, bold=bold,
                color=str(color or theme.ink).replace("#", ""))


def _thin_border(theme):
    side = Side(style="thin", color=str(theme.border).replace("#", ""))
    return Border(left=side, right=side, top=side, bottom=side)


def _title_rows(ws, theme, kicker, title, ncols, sample=False):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=kicker)
    c.font = Font(name=theme.heading_font, size=10, bold=True,
                  color=str(theme.primary_mid).replace("#", ""))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws.cell(row=2, column=1,
                value=title + ("  (SAMPLE)" if sample else ""))
    c.font = Font(name=theme.heading_font, size=16, bold=True,
                  color=str(theme.primary).replace("#", ""))
    # gold rule under the title
    for col in range(1, ncols + 1):
        cell = ws.cell(row=2, column=col)
        cell.border = Border(bottom=Side(
            style="medium", color=str(theme.accent).replace("#", "")))
    ws.row_dimensions[1].height = 16
    ws.row_dimensions[2].height = 24


def _header_row(ws, theme, row, headers):
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = _fill(theme.primary)
        c.font = Font(name=theme.heading_font, size=11, bold=True,
                      color=str(theme.white).replace("#", ""))
        c.alignment = Alignment(horizontal="left", vertical="center",
                                wrap_text=True)
        c.border = _thin_border(theme)
    ws.row_dimensions[row].height = 22


def _data_rows(ws, theme, start_row, rows, wrap_cols=()):
    for i, row in enumerate(rows):
        r = start_row + i
        for j, value in enumerate(row, start=1):
            c = ws.cell(row=r, column=j, value=value)
            c.font = _font(theme)
            c.border = _thin_border(theme)
            c.alignment = Alignment(vertical="top",
                                    wrap_text=j in wrap_cols)
            if i % 2 == 1:
                c.fill = _fill(theme.surface)


def _setup_sheet(ws, theme, tab_color, widths, freeze_row, filter_row=None,
                 ncols=None):
    ws.sheet_properties.tabColor = str(tab_color).replace("#", "")
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f"A{freeze_row}"
    if filter_row:
        ws.auto_filter.ref = (
            f"A{filter_row}:{get_column_letter(ncols or len(widths))}"
            f"{filter_row}")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{filter_row}:{filter_row}" if filter_row else None


def _share(count, base):
    if base < SMALL_BASE:
        return f"{count} of {base} (*)"
    return f"{count} of {base} ({round(100.0 * count / base)}%)"


def build_observation_workbook(output_path, *, theme=DEFAULT_THEME,
                               title="Observation / Fieldwork Notes",
                               project="SAMPLE PROJECT", columns=None,
                               widths=None, rows=(), actions=(),
                               summary_by=("Category", "Outlet"),
                               sample=False):
    """Observation workbook: Log + Summary + Actions sheets.

    rows: list of dicts keyed by column name, or lists in column order.
    actions: [{Action, Owner, Due, Status}, ...] or lists; Status gets a
    dropdown (Open / In progress / Done / Dropped).
    summary_by: log columns to count in the Summary sheet — counts computed
    here from `rows`, shares carry their base.
    """
    columns = list(columns or DEFAULT_COLUMNS)
    widths = list(widths or DEFAULT_WIDTHS[:len(columns)])
    norm_rows = []
    for row in rows:
        if isinstance(row, dict):
            norm_rows.append([row.get(c, "") for c in columns])
        else:
            if len(row) != len(columns):
                raise ValueError(
                    f"log row has {len(row)} values, expected {len(columns)}")
            norm_rows.append(list(row))

    wb = Workbook()

    # ------------------------------------------------ Observation Log
    ws = wb.active
    ws.title = "Observation Log"
    _title_rows(ws, theme, f"{project}  ·  OBSERVATION LOG", title,
                len(columns), sample=sample)
    _header_row(ws, theme, 3, columns)
    wrap = tuple(j for j, c in enumerate(columns, start=1)
                 if c in ("Observation", "Follow-up"))
    _data_rows(ws, theme, 4, norm_rows, wrap_cols=wrap)
    _setup_sheet(ws, theme, theme.primary, widths, freeze_row=4,
                 filter_row=3, ncols=len(columns))

    # ------------------------------------------------ Summary (computed)
    ws = wb.create_sheet("Summary")
    _title_rows(ws, theme, f"{project}  ·  SUMMARY", "Summary & Counts", 3,
                sample=sample)
    base = len(norm_rows)
    r = 4
    p = ws.cell(row=r, column=1,
                value=f"Total observations logged: {base}")
    p.font = _font(theme, bold=True)
    r += 2
    for col_name in summary_by:
        if col_name not in columns:
            raise ValueError(f"summary_by column not in log: {col_name}")
        idx = columns.index(col_name)
        counts = Counter(str(row[idx]) for row in norm_rows if row[idx])
        _header_row(ws, theme, r, [col_name, "Count", "Share of log"])
        r += 1
        block = [[name, n, _share(n, base)]
                 for name, n in counts.most_common()]
        _data_rows(ws, theme, r, block)
        r += len(block) + 1
    _setup_sheet(ws, theme, theme.accent, [28, 14, 22], freeze_row=4)

    # ------------------------------------------------ Actions
    ws = wb.create_sheet("Actions")
    _title_rows(ws, theme, f"{project}  ·  ACTIONS", "Actions & Follow-up",
                len(ACTION_COLUMNS), sample=sample)
    _header_row(ws, theme, 3, ACTION_COLUMNS)
    norm_actions = []
    for a in actions:
        if isinstance(a, dict):
            norm_actions.append([a.get(c, "") for c in ACTION_COLUMNS])
        else:
            norm_actions.append(list(a))
    _data_rows(ws, theme, 4, norm_actions, wrap_cols=(1,))
    dv = DataValidation(type="list",
                        formula1='"' + ",".join(STATUSES) + '"',
                        allow_blank=True)
    dv.prompt = "Pick a status"
    dv.promptTitle = "Status"
    ws.add_data_validation(dv)
    last = max(4 + len(norm_actions), 23)  # dropdown ready for new rows too
    dv.add(f"D4:D{last}")
    _setup_sheet(ws, theme, theme.primary_mid, ACTION_WIDTHS, freeze_row=4,
                 filter_row=3, ncols=len(ACTION_COLUMNS))

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return str(output_path)
