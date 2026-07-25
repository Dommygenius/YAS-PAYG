import argparse
import os
import shutil
import urllib.parse
from datetime import date, datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from sqlalchemy import create_engine

RAW_DATA_START_ROW = 3
USN_MERGE_START_ROW = 2
TOP100_START_ROW = 3
MONTHS_DATA_START_ROW = 3
DATA_ANALYSIS_DATA_START_ROW = 4
TOP4_ROWS = 4
DATETIME_FMT = "yyyy-mm-dd hh:mm:ss"

SHEET_RAW_DATA = "RAW DATA "
SHEET_USN_MERGE = "RAW DATA (USN Merge) "
SHEET_DATA_ANALYSIS = "Data Analysis"
SHEET_MONTHS_DATA = "3.0 MONTHS DATA"
SHEET_HOLIDAYS = "HOLIDAYS"
SHEET_EXCLUDE_HOLIDAYS = "EXCLUDE HOLIDAYS"
SHEET_TOP4 = "TOP4 MAX VALUES"

DEFAULT_SQL_CONN = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=TIGO;"
    "DATABASE=PS_KPIS;"
    "UID=pmuser;"
    "PWD=Pmuser@123;"
)

RAW_DATA_SQL = """
SELECT 
    LTE.[Result Time] AS [Start Time],
    60 AS [Period (min)],
    CASE 
        WHEN LTE.[Object Name] LIKE '%dc1_SAL_UNC01%' THEN 'dc1_SAL_UNC01'
        WHEN LTE.[Object Name] LIKE '%dc1_TMK_UNC01%' THEN 'dc1_TMK_UNC01'
        ELSE 'Other'
    END AS [NE Name],
    'OMCAgentId=USN_VNFC_999' AS [Whole System],
    SUM(TRY_CAST(G2.[Gb mode maximum attached users] AS BIGINT)) AS [Gb mode maximum attached users (number)],
    SUM(TRY_CAST(G3.[Iu mode maximum attached users] AS BIGINT)) AS [Iu mode maximum attached users (number)],
    SUM(TRY_CAST(G4.[Maximum attached users] AS BIGINT)) AS [Maximum attached users (number)],
    SUM(TRY_CAST(NSA9.[Number of UEs that support DCNR and subscribe to NR in the HSS] AS BIGINT)) AS [Maximum Number of UEs supporting DCNR in S1 Mode (number)]
FROM [PS_KPIS].[dbo].[117490518] LTE
LEFT JOIN [PS_KPIS].[dbo].[117440556] G2 
    ON LTE.[Result Time] = G2.[Result Time] AND LTE.[Object Name] = G2.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117440578] G3 
    ON LTE.[Result Time] = G3.[Result Time] AND LTE.[Object Name] = G3.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117490527] G4
    ON LTE.[Result Time] = G4.[Result Time] AND LTE.[Object Name] = G4.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117496914] NSA9 
    ON LTE.[Result Time] = NSA9.[Result Time] AND LTE.[Object Name] = NSA9.[Object Name]
WHERE (LTE.[Object Name] LIKE '%dc1_SAL_UNC01%' OR LTE.[Object Name] LIKE '%dc1_TMK_UNC01%')
  AND LTE.[Result Time] >= CAST(DATEADD(MONTH, -3, GETDATE()) AS DATE)
GROUP BY 
    LTE.[Result Time], 
    LTE.[Object Name]
ORDER BY 
    LTE.[Result Time] DESC, 
    [NE Name] ASC;
"""

TOP_100_MAX_SAU_23G_SQL = """
SELECT TOP (100)
    DATEADD(
        HOUR,
        DATEPART(HOUR, LTE.[Result Time]),
        CAST(CAST(LTE.[Result Time] AS DATE) AS DATETIME)
    ) AS [Start Time],
    CAST(ROUND(
        SUM(ISNULL(TRY_CAST(G2.[Gb mode maximum attached users] AS FLOAT), 0)) +
        SUM(ISNULL(TRY_CAST(G3.[Iu mode maximum attached users] AS FLOAT), 0))
    , 0) AS BIGINT) AS [Total USN SAU(2G/3G)]
FROM [PS_KPIS].[dbo].[117490518] LTE
LEFT JOIN [PS_KPIS].[dbo].[117496914] NSA9
    ON LTE.[Result Time] = NSA9.[Result Time] AND LTE.[Object Name] = NSA9.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117440556] G2
    ON LTE.[Result Time] = G2.[Result Time] AND LTE.[Object Name] = G2.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117440578] G3
    ON LTE.[Result Time] = G3.[Result Time] AND LTE.[Object Name] = G3.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117490527] G4
    ON LTE.[Result Time] = G4.[Result Time] AND LTE.[Object Name] = G4.[Object Name]
WHERE (LTE.[Object Name] LIKE '%dc1_SAL_UNC01%' OR LTE.[Object Name] LIKE '%dc1_TMK_UNC01%')
  AND CAST(LTE.[Result Time] AS DATE) >= CAST(DATEADD(MONTH, -3, GETDATE()) AS DATE)
GROUP BY
    CAST(LTE.[Result Time] AS DATE),
    DATEPART(HOUR, LTE.[Result Time])
ORDER BY [Total USN SAU(2G/3G)] DESC;
"""

TOP_100_MAX_SAU_4G5G_SQL = """
SELECT TOP (100)
    DATEADD(
        HOUR,
        DATEPART(HOUR, LTE.[Result Time]),
        CAST(CAST(LTE.[Result Time] AS DATE) AS DATETIME)
    ) AS [Start Time],
    CAST(ROUND(
        SUM(ISNULL(TRY_CAST(G4.[Maximum attached users] AS FLOAT), 0)) +
        SUM(ISNULL(TRY_CAST(NSA9.[Number of UEs that support DCNR and subscribe to NR in the HSS] AS FLOAT), 0))
    , 0) AS BIGINT) AS [Total USN SAU -4G+5G]
FROM [PS_KPIS].[dbo].[117490518] LTE
LEFT JOIN [PS_KPIS].[dbo].[117496914] NSA9
    ON LTE.[Result Time] = NSA9.[Result Time] AND LTE.[Object Name] = NSA9.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117440556] G2
    ON LTE.[Result Time] = G2.[Result Time] AND LTE.[Object Name] = G2.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117440578] G3
    ON LTE.[Result Time] = G3.[Result Time] AND LTE.[Object Name] = G3.[Object Name]
LEFT JOIN [PS_KPIS].[dbo].[117490527] G4
    ON LTE.[Result Time] = G4.[Result Time] AND LTE.[Object Name] = G4.[Object Name]
WHERE (LTE.[Object Name] LIKE '%dc1_SAL_UNC01%' OR LTE.[Object Name] LIKE '%dc1_TMK_UNC01%')
  AND CAST(LTE.[Result Time] AS DATE) >= CAST(DATEADD(MONTH, -3, GETDATE()) AS DATE)
GROUP BY
    CAST(LTE.[Result Time] AS DATE),
    DATEPART(HOUR, LTE.[Result Time])
ORDER BY [Total USN SAU -4G+5G] DESC;
"""


def _default_template_path() -> str:
    return os.path.join(os.path.dirname(__file__), "YAS TZ PS_PAYG.xlsx")


def _fetch(sql_conn: str, query_sql: str) -> pd.DataFrame:
    params = urllib.parse.quote_plus(sql_conn)
    engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", fast_executemany=True)
    with engine.connect() as conn:
        return pd.read_sql(query_sql, conn)


def _sort_a_to_z(df: pd.DataFrame) -> pd.DataFrame:
    """Sort ascending by first column for consistent A->Z ordering."""
    if df.empty:
        return df
    first_col = df.columns[0]
    return df.sort_values(by=first_col, ascending=True, kind="mergesort", na_position="last").reset_index(drop=True)


def _default_output_path(template_path: str) -> str:
    out_dir = os.path.join(os.path.dirname(__file__), "Reports")
    os.makedirs(out_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = os.path.splitext(os.path.basename(template_path))[0]
    return os.path.join(out_dir, f"{base}_{ts}.xlsx")


def _is_formula_cell(cell) -> bool:
    return isinstance(cell.value, str) and cell.value.startswith("=")


def _clear_output_area(
    ws,
    from_row: int,
    to_row: int,
    from_col: int,
    width: int,
    *,
    clear_formulas: bool = False,
) -> None:
    # Clear only the intended output block; preserve formulas unless requested.
    for row in range(from_row, to_row + 1):
        for col in range(from_col, from_col + width):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell, MergedCell):
                continue
            if _is_formula_cell(cell) and not clear_formulas:
                continue
            cell.value = None


def _clear_stale_rows(ws, start_row: int, keep_count: int, from_col: int, to_col: int) -> None:
    if keep_count < 0:
        keep_count = 0
    first_stale = start_row + keep_count
    if first_stale > ws.max_row:
        return
    _clear_output_area(
        ws,
        from_row=first_stale,
        to_row=ws.max_row,
        from_col=from_col,
        width=to_col - from_col + 1,
        clear_formulas=True,
    )


def _find_first_writable_row(ws, start_col: int, width: int, preferred_row: int = 1, scan_limit: int = 200) -> int:
    last_row = preferred_row + scan_limit
    for row in range(preferred_row, last_row + 1):
        writable = True
        for col in range(start_col, start_col + width):
            if isinstance(ws.cell(row=row, column=col), MergedCell):
                writable = False
                break
        if writable:
            return row
    raise ValueError("No writable row found for paste area (merged cells across scanned range).")


def _normalize_sheet_name(name: str) -> str:
    return "".join(ch.lower() for ch in name if ch.isalnum())


def _resolve_sheet_name(wb, requested_name: str) -> str:
    if requested_name in wb.sheetnames:
        return requested_name
    wanted = _normalize_sheet_name(requested_name)
    # Prefer strong partial matches (either direction).
    for existing in wb.sheetnames:
        n = _normalize_sheet_name(existing)
        if wanted and (wanted in n or n in wanted):
            print(f"Sheet '{requested_name}' not found. Using close match '{existing}'.")
            return existing
    raise ValueError(f"Sheet '{requested_name}' not found. Available sheets: {wb.sheetnames}")


def _cell_out(value):
    if pd.isna(value):
        return None, False
    if isinstance(value, (pd.Timestamp, datetime)):
        out = value.to_pydatetime() if isinstance(value, pd.Timestamp) else value
        return out, True
    return value, False


def _write_cell(ws, row: int, col: int, value) -> bool:
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell) or _is_formula_cell(cell):
        return False
    out, is_dt = _cell_out(value)
    cell.value = out
    if is_dt:
        cell.number_format = DATETIME_FMT
    return True


def _apply_datetime_format(ws, row: int, col: int) -> None:
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, MergedCell):
        cell.number_format = DATETIME_FMT


def _paste_to_sheet_a1(
    wb,
    sheet_name: str,
    df: pd.DataFrame,
    clear_first: bool = True,
    start_row: int = 1,
    start_col: int = 1,
    include_headers: bool = True,
) -> int:
    resolved_sheet = _resolve_sheet_name(wb, sheet_name)
    ws = wb[resolved_sheet]
    columns = list(df.columns)
    write_row = _find_first_writable_row(ws, start_col=start_col, width=len(columns), preferred_row=start_row)
    if clear_first:
        clear_start = write_row
        clear_rows = len(df) + (1 if include_headers else 0)
        clear_end = write_row + max(clear_rows - 1, 0)
        _clear_output_area(
            ws,
            from_row=clear_start,
            to_row=clear_end,
            from_col=start_col,
            width=len(columns),
        )

    if include_headers:
        for j, col_name in enumerate(columns):
            header_cell = ws.cell(row=write_row, column=start_col + j)
            if isinstance(header_cell, MergedCell) or _is_formula_cell(header_cell):
                continue
            header_cell.value = str(col_name)
        data_start_row = write_row + 1
    else:
        data_start_row = write_row

    cells_written = 0
    for i, row in enumerate(df.itertuples(index=False), start=0):
        for j, value in enumerate(row):
            if _write_cell(ws, data_start_row + i, start_col + j, value):
                cells_written += 1

    return cells_written


def _paste_top100_columns(
    wb,
    sheet_name: str,
    df: pd.DataFrame,
    *,
    start_row: int = TOP100_START_ROW,
) -> int:
    """Col A = Start Time (col 0), col B = metric (col 1). No headers."""
    resolved_sheet = _resolve_sheet_name(wb, sheet_name)
    ws = wb[resolved_sheet]
    write_row = _find_first_writable_row(ws, start_col=1, width=2, preferred_row=start_row)
    n = len(df)
    if n > 0:
        _clear_output_area(ws, write_row, write_row + n - 1, 1, 2)
    _clear_stale_rows(ws, write_row, n, 1, 2)

    cells_written = 0
    for i in range(n):
        if _write_cell(ws, write_row + i, 1, df.iloc[i, 0]):
            cells_written += 1
        if _write_cell(ws, write_row + i, 2, df.iloc[i, 1]):
            cells_written += 1
    return cells_written


def _extend_raw_data_formulas(ws, start_row: int, row_count: int) -> None:
    for offset in range(row_count):
        row = start_row + offset
        ws.cell(row=row, column=9).value = f"=G{row}+H{row}"
        ws.cell(row=row, column=10).value = f"=E{row}+F{row}"
        _apply_datetime_format(ws, row, 1)


def _extend_usn_merge_formulas(wb, raw_sheet: str, raw_start_row: int, row_count: int) -> int:
    resolved_raw = _resolve_sheet_name(wb, raw_sheet)
    resolved_merge = _resolve_sheet_name(wb, SHEET_USN_MERGE)
    ws = wb[resolved_merge]
    merge_start = raw_start_row - 1
    for offset in range(row_count):
        merge_row = merge_start + offset
        raw_row = raw_start_row + offset
        ws.cell(row=merge_row, column=1).value = f"='{resolved_raw}'!A{raw_row}"
        ws.cell(row=merge_row, column=2).value = f"='{resolved_raw}'!I{raw_row}"
        ws.cell(row=merge_row, column=3).value = f"='{resolved_raw}'!J{raw_row}"
        _apply_datetime_format(ws, merge_row, 1)
    last_merge_row = merge_start + row_count - 1 if row_count else merge_start - 1
    _clear_stale_rows(ws, merge_start, row_count, 1, 3)
    return max(last_merge_row, 1)


def _update_pivot_source(wb, merge_sheet: str, last_row: int) -> None:
    ws = wb[_resolve_sheet_name(wb, SHEET_DATA_ANALYSIS)]
    resolved_merge = _resolve_sheet_name(wb, merge_sheet)
    for pivot in getattr(ws, "_pivots", []) or []:
        source = pivot.cache.cacheSource.worksheetSource
        source.ref = f"A1:C{last_row}"
        source.sheet = resolved_merge
        pivot.cache.refreshOnLoad = True
    wb.calculation.fullCalcOnLoad = True


def _estimate_pivot_rows(df_raw: pd.DataFrame) -> int:
    if df_raw.empty:
        return 0
    return int(df_raw.iloc[:, 0].nunique(dropna=True))


def _extend_months_data_formulas(wb, pivot_row_count: int) -> None:
    ws = wb[_resolve_sheet_name(wb, SHEET_MONTHS_DATA)]
    for offset in range(pivot_row_count):
        months_row = MONTHS_DATA_START_ROW + offset
        da_row = DATA_ANALYSIS_DATA_START_ROW + offset
        ws.cell(row=months_row, column=1).value = f"='{SHEET_DATA_ANALYSIS}'!A{da_row}"
        ws.cell(row=months_row, column=2).value = f"='{SHEET_DATA_ANALYSIS}'!C{da_row}"
        ws.cell(row=months_row, column=3).value = f"='{SHEET_DATA_ANALYSIS}'!B{da_row}"
        _apply_datetime_format(ws, months_row, 1)
    _clear_stale_rows(ws, MONTHS_DATA_START_ROW, pivot_row_count, 1, 3)


def _parse_holiday_date(value) -> date | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime().date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _read_holiday_dates(wb) -> set[date]:
    ws = wb[_resolve_sheet_name(wb, SHEET_HOLIDAYS)]
    holidays: set[date] = set()
    for row in range(3, ws.max_row + 1):
        parsed = _parse_holiday_date(ws.cell(row=row, column=1).value)
        if parsed is not None:
            holidays.add(parsed)
    return holidays


def _filter_top100_by_holidays(df: pd.DataFrame, holidays: set[date]) -> pd.DataFrame:
    if df.empty or not holidays:
        return df.copy()
    out = df.copy()
    start_times = pd.to_datetime(out.iloc[:, 0], errors="coerce")
    mask = ~start_times.dt.date.isin(holidays)
    return out.loc[mask].reset_index(drop=True)


def _populate_exclude_holidays(wb, df_top_23g: pd.DataFrame, df_top_45g: pd.DataFrame) -> tuple[int, int]:
    holidays = _read_holiday_dates(wb)
    filtered_23g = _filter_top100_by_holidays(df_top_23g, holidays)
    filtered_45g = _filter_top100_by_holidays(df_top_45g, holidays)
    ws = wb[_resolve_sheet_name(wb, SHEET_EXCLUDE_HOLIDAYS)]
    start_row = 3

    _clear_stale_rows(ws, start_row, max(len(filtered_23g), len(filtered_45g)), 2, 7)
    cells = 0
    for i in range(len(filtered_23g)):
        if _write_cell(ws, start_row + i, 2, filtered_23g.iloc[i, 0]):
            cells += 1
        if _write_cell(ws, start_row + i, 3, filtered_23g.iloc[i, 1]):
            cells += 1
    for i in range(len(filtered_45g)):
        if _write_cell(ws, start_row + i, 6, filtered_45g.iloc[i, 0]):
            cells += 1
        if _write_cell(ws, start_row + i, 7, filtered_45g.iloc[i, 1]):
            cells += 1
    return len(filtered_23g), cells


def _populate_top4_from_exclude(wb) -> int:
    exclude_ws = wb[_resolve_sheet_name(wb, SHEET_EXCLUDE_HOLIDAYS)]
    top4_ws = wb[_resolve_sheet_name(wb, SHEET_TOP4)]
    start_row = 3
    cells = 0
    for i in range(TOP4_ROWS):
        src_row = start_row + i
        if _write_cell(top4_ws, start_row + i, 1, exclude_ws.cell(row=src_row, column=2).value):
            cells += 1
        if _write_cell(top4_ws, start_row + i, 2, exclude_ws.cell(row=src_row, column=3).value):
            cells += 1
        if _write_cell(top4_ws, start_row + i, 4, exclude_ws.cell(row=src_row, column=6).value):
            cells += 1
        if _write_cell(top4_ws, start_row + i, 5, exclude_ws.cell(row=src_row, column=7).value):
            cells += 1
    return cells


def _refresh_workbook_chains(wb, raw_sheet: str, df_raw: pd.DataFrame) -> None:
    row_count = len(df_raw)
    raw_ws = wb[_resolve_sheet_name(wb, raw_sheet)]
    _extend_raw_data_formulas(raw_ws, RAW_DATA_START_ROW, row_count)
    _clear_stale_rows(raw_ws, RAW_DATA_START_ROW, row_count, 1, 8)
    last_merge_row = _extend_usn_merge_formulas(wb, raw_sheet, RAW_DATA_START_ROW, row_count)
    _update_pivot_source(wb, SHEET_USN_MERGE, last_merge_row)
    pivot_rows = _estimate_pivot_rows(df_raw)
    _extend_months_data_formulas(wb, pivot_rows)
    print(
        f"Refresh chains: RAW formulas I-J ({row_count} rows), "
        f"USN Merge -> row {last_merge_row}, pivot source A1:C{last_merge_row}, "
        f"3.0 MONTHS formulas ({pivot_rows} rows)"
    )


def _try_excel_refresh(workbook_path: str) -> bool:
    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("Excel COM refresh skipped (pywin32 not installed). Workbook set to recalculate on open.")
        return False

    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(os.path.abspath(workbook_path))
        excel.CalculateFullRebuild()
        workbook.RefreshAll()
        excel.CalculateFullRebuild()
        workbook.Save()
        print("Excel COM refresh completed (pivot tables recalculated).")
        return True
    except Exception as exc:
        print(f"Excel COM refresh skipped: {exc}")
        return False
    finally:
        if workbook is not None:
            try:
                close_fn = getattr(workbook, "Close", None)
                if callable(close_fn):
                    close_fn(SaveChanges=False)
            except Exception as exc:
                print(f"Excel COM workbook close warning: {exc}")
        if excel is not None:
            try:
                quit_fn = getattr(excel, "Quit", None)
                if callable(quit_fn):
                    quit_fn()
            except Exception as exc:
                print(f"Excel COM app quit warning: {exc}")


def main() -> None:
    p = argparse.ArgumentParser(
        description="PAYG export: RAW DATA (A-H from row 3) + TOP 100 sheets (Start Time col A, metric col B from row 3).",
    )
    p.add_argument("--template", default=_default_template_path(), help="Template path.")
    p.add_argument(
        "--out",
        default="",
        help="Output workbook path. Default: Reports folder, filename from template + timestamp.",
    )
    p.add_argument("--raw-sheet", default="RAW DATA ", help="RAW DATA sheet name (template tab has trailing space).")
    p.add_argument("--sheet", default=None, help="Same as --raw-sheet (optional alias).")
    p.add_argument(
        "--top100-sheet",
        default="TOP 100 MAX SAU_2 3 G",
        help="Top 100 sheet name (2G+3G sort, default matches template tab).",
    )
    p.add_argument(
        "--top100-4g5g-sheet",
        default="TOP 100 MAX SAU 4G 5G",
        help="Top 100 sheet name (4G+5G sort).",
    )
    p.add_argument("--sql-conn", default="", help="ODBC SQL Server connection string.")
    p.add_argument(
        "--no-excel-refresh",
        action="store_true",
        help="Skip Excel COM pivot refresh even if Excel is installed.",
    )
    args = p.parse_args()
    raw_sheet = args.sheet if args.sheet else args.raw_sheet

    if not os.path.exists(args.template):
        raise FileNotFoundError(f"Template not found: {args.template}")
    sql_conn = (
        args.sql_conn
        or DEFAULT_SQL_CONN
        or os.environ.get("DAILY_SQL_CONN")
        or os.environ.get("SQL_CONN")
        or os.environ.get("DEFAULT_SQL_CONN")
    )
    if not sql_conn:
        sql_conn = input(
            "Enter ODBC SQL connection string (DRIVER=...;SERVER=...;DATABASE=...;UID=...;PWD=...;): "
        ).strip()
    if not sql_conn:
        raise ValueError("SQL connection string is empty. Pass --sql-conn, set env var, or type it when prompted.")

    out_path = args.out.strip() if args.out else _default_output_path(args.template)
    shutil.copy2(args.template, out_path)

    print("===== PAYG Export Started =====")
    print(f"Template: {args.template}")
    print(f"Output:   {out_path}")
    print(f"RAW:             {raw_sheet} (cols A-H from row 3; I-J formulas extended)")
    print(f"USN Merge/Pivot: formulas + pivot source auto-updated for refresh on open")
    print(f"3.0 MONTHS DATA: formulas linked to Data Analysis pivot output")
    print(
        f"TOP 100 (2G/3G): {args.top100_sheet} (Start Time col A, Total USN SAU(2G/3G) col B from row 3)"
    )
    print(
        f"TOP 100 (4G+5G): {args.top100_4g5g_sheet} (Start Time col A, Total USN SAU -4G+5G col B from row 3)"
    )
    print("EXCLUDE HOLIDAYS + TOP4 MAX VALUES: auto-populated from TOP 100 minus HOLIDAYS sheet")
    print("Mode: formulas preserved; stale rows cleared; fullCalcOnLoad enabled.")

    df_raw = _fetch(sql_conn, RAW_DATA_SQL)
    df_raw = _sort_a_to_z(df_raw)
    print(f"DB rows fetched (RAW DATA): {len(df_raw)}")
    if df_raw.empty:
        print("No rows returned for RAW DATA. Nothing to paste.")
        return

    df_top = _fetch(sql_conn, TOP_100_MAX_SAU_23G_SQL)
    print(f"DB rows fetched (TOP 100 2G/3G): {len(df_top)}")

    df_top45 = _fetch(sql_conn, TOP_100_MAX_SAU_4G5G_SQL)
    print(f"DB rows fetched (TOP 100 4G+5G): {len(df_top45)}")

    wb = load_workbook(out_path, keep_vba=out_path.lower().endswith(".xlsm"))

    raw_cells = _paste_to_sheet_a1(
        wb,
        raw_sheet,
        df_raw,
        clear_first=True,
        start_row=RAW_DATA_START_ROW,
        start_col=1,
        include_headers=False,
    )
    print(f"Cells written in '{raw_sheet}': {raw_cells}")

    if df_top.empty:
        print("No rows returned for TOP 100 2G/3G. Skipping that sheet.")
    else:
        top_cells = _paste_top100_columns(wb, args.top100_sheet, df_top, start_row=TOP100_START_ROW)
        print(f"Cells written in '{args.top100_sheet}' (A=Start Time, B=Total USN SAU(2G/3G)): {top_cells}")

    if df_top45.empty:
        print("No rows returned for TOP 100 4G+5G. Skipping that sheet.")
    else:
        top45_cells = _paste_top100_columns(
            wb,
            args.top100_4g5g_sheet,
            df_top45,
            start_row=TOP100_START_ROW,
        )
        print(
            f"Cells written in '{args.top100_4g5g_sheet}' "
            f"(A=Start Time, B=Total USN SAU -4G+5G): {top45_cells}"
        )

    _refresh_workbook_chains(wb, raw_sheet, df_raw)

    if not df_top.empty or not df_top45.empty:
        excl_rows, excl_cells = _populate_exclude_holidays(
            wb,
            df_top if not df_top.empty else pd.DataFrame(columns=["Start Time", "metric"]),
            df_top45 if not df_top45.empty else pd.DataFrame(columns=["Start Time", "metric"]),
        )
        top4_cells = _populate_top4_from_exclude(wb)
        print(
            f"EXCLUDE HOLIDAYS: {excl_rows} rows per side ({excl_cells} cells); "
            f"TOP4 MAX VALUES: {top4_cells} cells"
        )

    wb.save(out_path)

    if not args.no_excel_refresh:
        _try_excel_refresh(out_path)

    print("===== SUCCESS: PAYG Export Completed =====")


if __name__ == "__main__":
    main()
