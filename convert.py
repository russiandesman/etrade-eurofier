#!/usr/bin/env python3
"""
etrade-eurofier -- convert E*Trade gain/loss XLSX report(s) to EUR.

Usage:
    python convert.py input.xlsx [input2.xlsx ...] [-o output.xlsx] [--currency USD]

Multiple input files (e.g. RSU + ESPP) are merged into a single output.

Output: XLSX workbook
  - Result              - one row per lot: EUR amounts + gain/loss (daily rates); SUMIF summary
  - Result (Monthly)    - same, using monthly average ECB rates
  - Filtered Source     - same layout in original currency (no conversion)
  - <filename> ...      - one source sheet per input file, original broker data untouched
  - FX Rates            - daily ECB rates actually used
  - Monthly FX Rates    - monthly average ECB rates actually used
"""

import argparse
import datetime
import sys
from decimal import Decimal
from pathlib import Path

import pandas as pd

from fx_rates import get_reference_rates, get_rate, get_monthly_rate, to_eur

# -- colors -------------------------------------------------------------------
COLOR_HEADER = "D9E1F2"
COLOR_GAIN   = "006100"
COLOR_LOSS   = "9C0006"
COLOR_BLACK  = "000000"

# -- column names as they appear in the E*Trade export ------------------------
COL_RECORD_TYPE        = "Record Type"
COL_SYMBOL             = "Symbol"
COL_PLAN_TYPE          = "Plan Type"
COL_ORDER_TYPE         = "Order Type"
COL_QUANTITY           = "Quantity"
COL_VEST_DATE          = "Vest Date"
COL_VEST_FMV           = "Vest Date FMV"
COL_PURCHASE_DATE      = "Purchase Date"
COL_PURCHASE_FMV       = "Purchase Date Fair Mkt. Value"
COL_DATE_SOLD          = "Date Sold"
COL_PROCEEDS_PER_SHARE = "Proceeds Per Share"

REQUIRED_COLS = {
    COL_SYMBOL, COL_PLAN_TYPE, COL_ORDER_TYPE, COL_QUANTITY,
    COL_VEST_DATE, COL_VEST_FMV,
    COL_PURCHASE_DATE, COL_PURCHASE_FMV,
    COL_DATE_SOLD, COL_PROCEEDS_PER_SHARE,
}


def parse_date(value) -> datetime.date | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            continue
    return None


def parse_usd(value) -> Decimal | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    # openpyxl reads small floats stored in date-formatted cells as datetimes
    # (e.g. $19.855 becomes 1900-01-19 20:31:12 because Excel's epoch is 1899-12-31).
    # Convert back to the original numeric value.
    if isinstance(value, (datetime.datetime, pd.Timestamp)):
        epoch = datetime.datetime(1899, 12, 31)
        dt = value if isinstance(value, datetime.datetime) else value.to_pydatetime()
        delta = dt - epoch
        return Decimal(str(delta.days + delta.seconds / 86400))
    s = str(value).replace("$", "").replace(",", "").strip()
    if not s or s == "nan":
        return None
    try:
        return Decimal(s)
    except Exception:
        return None


def xl_col(idx: int) -> str:
    """0-based column index -> Excel column letter (A, B, ..., Z, AA, ...)."""
    result = ""
    n = idx + 1
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def write_sumif_summary(ws, n_rows: int, gl_col_idx: int) -> None:
    """Write SUMIF formula cells for Total Gains / Total Losses below the data (openpyxl)."""
    from openpyxl.styles import Font

    col = xl_col(gl_col_idx)
    last_data   = n_rows + 1  # 1-indexed last data row (header = row 1)
    summary_row = n_rows + 3  # 1-indexed; +1 header, +1 blank gap

    label_col = gl_col_idx       # 1-indexed column for label (one to the left)
    value_col = gl_col_idx + 1   # 1-indexed column for formula

    net_col = xl_col(value_col - 1)
    for offset, label, formula, color in (
        (0, "Total Gains:",  f'=SUMIF({col}2:{col}{last_data},"> 0")', COLOR_GAIN),
        (1, "Total Losses:", f'=SUMIF({col}2:{col}{last_data},"< 0")', COLOR_LOSS),
        (2, "Net:",          f'={net_col}{summary_row}+{net_col}{summary_row + 1}', COLOR_BLACK),
    ):
        lc = ws.cell(row=summary_row + offset, column=label_col, value=label)
        lc.font = Font(bold=True)

        fc = ws.cell(row=summary_row + offset, column=value_col, value=formula)
        fc.font = Font(bold=True, color=color)
        fc.number_format = "#,##0.00"


def to_float(d: Decimal | None) -> float | None:
    return float(d) if d is not None else None


def validate_input(df: pd.DataFrame) -> None:
    """
    Raise a descriptive ValueError if the DataFrame doesn't look like a
    supported E*Trade gain/loss export.  Called before any processing so
    the user gets a clear message instead of a cryptic KeyError later.
    """
    # 1. Required columns must all be present
    missing = REQUIRED_COLS - set(df.columns)
    if missing:
        found = sorted(df.columns.tolist())
        raise ValueError(
            f"Missing required columns: {sorted(missing)}\n"
            f"Columns found in file:    {found}\n"
            "Make sure you're exporting the 'Gain & Loss' report from E*Trade "
            "with all lots expanded."
        )

    # 2. Must contain at least one sellable row (has a Date Sold value)
    sell_rows = df.dropna(subset=[COL_DATE_SOLD])
    if sell_rows.empty:
        raise ValueError(
            f"No rows with a '{COL_DATE_SOLD}' value found -- "
            "the report appears to contain only summary/total rows."
        )

    # 3. Date Sold must be parseable for at least the first few rows
    sample = sell_rows[COL_DATE_SOLD].iloc[:5]
    bad = [v for v in sample if parse_date(v) is None]
    if len(bad) == len(sample):
        raise ValueError(
            f"Column '{COL_DATE_SOLD}' contains unrecognisable date values: {bad}\n"
            "Expected formats: MM/DD/YYYY, YYYY-MM-DD, DD.MM.YYYY"
        )

    # 4. Every sell row must have a parseable acquisition date + FMV.
    #    RS rows use Vest Date / Vest Date FMV; ESPP rows use Purchase Date / Purchase FMV.
    bad_acq = []
    for _, row in sell_rows.iterrows():
        plan = str(row[COL_PLAN_TYPE] or "").strip()
        if plan == "ESPP":
            d   = parse_date(row[COL_PURCHASE_DATE])
            fmv = parse_usd(row[COL_PURCHASE_FMV])
        else:
            d   = parse_date(row[COL_VEST_DATE])
            fmv = parse_usd(row[COL_VEST_FMV])
        if d is None or fmv is None:
            bad_acq.append((plan, row.get(COL_DATE_SOLD)))
    if len(bad_acq) == len(sell_rows):
        raise ValueError(
            "No sell rows have a valid acquisition date + FMV. "
            f"Problem rows (plan type, sell date): {bad_acq[:5]}"
        )

    # 5. Numeric columns must not be entirely non-numeric
    for col in (COL_QUANTITY, COL_PROCEEDS_PER_SHARE):
        sample = df[col].dropna().iloc[:5] if not df[col].dropna().empty else pd.Series([], dtype=object)
        bad = [v for v in sample if parse_usd(v) is None]
        if len(bad) == len(sample) and len(sample) > 0:
            raise ValueError(
                f"Column '{col}' contains no parseable numeric values: {bad}"
            )


def build_result(df_raw: pd.DataFrame, currency: str, rate_fn) -> tuple[
    pd.DataFrame, pd.DataFrame, pd.DataFrame
]:
    """
    Process each detail row.
    rate_fn: callable(date) -> Decimal -- supply daily or monthly rate lookup.
    Returns (df_result, df_filtered, df_fx_log).
    df_filtered mirrors df_result but keeps original currency amounts (no conversion).
    """
    # drop summary/total rows -- rows without a sell date are not lots
    df = df_raw.dropna(subset=[COL_DATE_SOLD]).copy()

    result_rows   = []
    filtered_rows = []
    fx_log_rows   = []

    for _, row in df.iterrows():
        symbol     = str(row[COL_SYMBOL]).strip()
        plan_type  = str(row[COL_PLAN_TYPE] or "").strip()
        order_type = str(row[COL_ORDER_TYPE]).strip()
        quantity   = parse_usd(row[COL_QUANTITY])
        sell_date  = parse_date(row[COL_DATE_SOLD])
        proceeds_usd = parse_usd(row[COL_PROCEEDS_PER_SHARE])

        # acquisition date and FMV depend on plan type:
        #   ESPP  -> Purchase Date  + Purchase Date Fair Mkt. Value (adjusted cost basis)
        #   RS/RS -> Vest Date      + Vest Date FMV
        if plan_type == "ESPP":
            acq_date    = parse_date(row[COL_PURCHASE_DATE])
            acq_fmv_usd = parse_usd(row[COL_PURCHASE_FMV])
        else:
            acq_date    = parse_date(row[COL_VEST_DATE])
            acq_fmv_usd = parse_usd(row[COL_VEST_FMV])

        if sell_date is None or proceeds_usd is None or quantity is None:
            continue

        # -- sell-side conversion ---------------------------------------------
        sell_rate      = rate_fn(sell_date)
        proceeds_eur   = to_eur(proceeds_usd, sell_rate)
        total_proceeds_eur = proceeds_eur * quantity
        fx_log_rows.append(
            {"Date": sell_date, "Event": "Sell", "Currency": currency, "Rate (1 EUR = X)": float(sell_rate)}
        )

        # -- acquisition-side conversion --------------------------------------
        acq_rate       = None
        acq_fmv_eur    = None
        total_cost_eur = None
        if acq_date is not None and acq_fmv_usd is not None:
            acq_rate       = rate_fn(acq_date)
            acq_fmv_eur    = to_eur(acq_fmv_usd, acq_rate)
            total_cost_eur = acq_fmv_eur * quantity
            fx_log_rows.append(
                {"Date": acq_date, "Event": "Acq", "Currency": currency, "Rate (1 EUR = X)": float(acq_rate)}
            )

        # -- gain / loss ------------------------------------------------------
        gain_loss_eur = (
            total_proceeds_eur - total_cost_eur
            if total_proceeds_eur is not None and total_cost_eur is not None
            else None
        )

        total_proceeds_usd = proceeds_usd * quantity if proceeds_usd and quantity else None
        total_cost_usd     = acq_fmv_usd  * quantity if acq_fmv_usd  and quantity else None
        gain_loss_usd = (
            total_proceeds_usd - total_cost_usd
            if total_proceeds_usd is not None and total_cost_usd is not None
            else None
        )

        result_rows.append(
            {
                "Ticker":                    symbol,
                "Plan Type":                 plan_type,
                "Order Type":                order_type,
                "Acq Date":                  acq_date,
                "Acq FMV (USD)":             to_float(acq_fmv_usd),
                "Acq Rate (1 EUR = X USD)":  to_float(acq_rate),
                "Acq FMV (EUR)":             to_float(acq_fmv_eur),
                "Quantity":                  to_float(quantity),
                "Date Sold":                 sell_date,
                "Proceeds/Share (USD)":      to_float(proceeds_usd),
                "Sell Rate (1 EUR = X USD)": to_float(sell_rate),
                "Proceeds/Share (EUR)":      to_float(proceeds_eur),
                "Total Proceeds (EUR)":      to_float(total_proceeds_eur),
                "Total Cost (EUR)":          to_float(total_cost_eur),
                "Gain/Loss (EUR)":           to_float(gain_loss_eur),
            }
        )

        filtered_rows.append(
            {
                "Ticker":                       symbol,
                "Plan Type":                    plan_type,
                "Order Type":                   order_type,
                "Acq Date":                     acq_date,
                f"Acq FMV ({currency})":        to_float(acq_fmv_usd),
                "Quantity":                     to_float(quantity),
                "Date Sold":                    sell_date,
                f"Proceeds/Share ({currency})": to_float(proceeds_usd),
                f"Total Proceeds ({currency})": to_float(total_proceeds_usd),
                f"Total Cost ({currency})":     to_float(total_cost_usd),
                f"Gain/Loss ({currency})":      to_float(gain_loss_usd),
            }
        )

    df_result   = pd.DataFrame(result_rows)
    df_filtered = pd.DataFrame(filtered_rows)

    # de-duplicate fx log (same date+event can appear for multiple lots)
    df_fx = (
        pd.DataFrame(fx_log_rows)
        .drop_duplicates()
        .sort_values(["Date", "Event"])
        .reset_index(drop=True)
    )

    return df_result, df_filtered, df_fx


def write_xlsx(
    output_path: str,
    df_result: pd.DataFrame,
    df_filtered: pd.DataFrame,
    df_result_monthly: pd.DataFrame,
    sources: list[tuple[str, pd.DataFrame]],
    df_fx: pd.DataFrame,
    df_fx_monthly: pd.DataFrame,
) -> None:
    from openpyxl.styles import Font, PatternFill

    gains  = df_result.loc[df_result["Gain/Loss (EUR)"] > 0, "Gain/Loss (EUR)"].sum()
    losses = df_result.loc[df_result["Gain/Loss (EUR)"] < 0, "Gain/Loss (EUR)"].sum()

    hdr_font = Font(bold=True)
    hdr_fill = PatternFill(start_color=COLOR_HEADER, end_color=COLOR_HEADER, fill_type="solid")

    def style_headers(ws, df):
        for col_idx in range(1, len(df.columns) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.font = hdr_font
            c.fill = hdr_fill

    def set_col_widths(ws, widths: dict, columns):
        for col_idx, col_name in enumerate(columns, start=1):
            ws.column_dimensions[xl_col(col_idx - 1)].width = widths.get(col_name, 14)

    with pd.ExcelWriter(output_path, engine="openpyxl", datetime_format="yyyy-mm-dd") as writer:

        result_col_widths = {
            "Ticker": 8, "Plan Type": 8, "Order Type": 12,
            "Acq Date": 12, "Acq FMV (USD)": 14, "Acq Rate (1 EUR = X USD)": 22,
            "Acq FMV (EUR)": 14, "Quantity": 10,
            "Date Sold": 12, "Proceeds/Share (USD)": 20, "Sell Rate (1 EUR = X USD)": 22,
            "Proceeds/Share (EUR)": 20, "Total Proceeds (EUR)": 20,
            "Total Cost (EUR)": 16, "Gain/Loss (EUR)": 16,
        }

        # -- Sheet 1: Result --------------------------------------------------
        df_result.to_excel(writer, sheet_name="Result", index=False)
        ws = writer.sheets["Result"]
        style_headers(ws, df_result)
        set_col_widths(ws, result_col_widths, df_result.columns)
        write_sumif_summary(ws, len(df_result), list(df_result.columns).index("Gain/Loss (EUR)"))

        # -- Sheet 2: Result (Monthly) ----------------------------------------
        df_result_monthly.to_excel(writer, sheet_name="Result (Monthly)", index=False)
        ws_m = writer.sheets["Result (Monthly)"]
        style_headers(ws_m, df_result_monthly)
        set_col_widths(ws_m, result_col_widths, df_result_monthly.columns)
        write_sumif_summary(ws_m, len(df_result_monthly), list(df_result_monthly.columns).index("Gain/Loss (EUR)"))

        # -- Sheet 3: Filtered Source -----------------------------------------
        df_filtered.to_excel(writer, sheet_name="Filtered Source", index=False)
        ws_filt = writer.sheets["Filtered Source"]
        style_headers(ws_filt, df_filtered)
        set_col_widths(ws_filt, {c: max(14, len(c) + 2) for c in df_filtered.columns}, df_filtered.columns)
        write_sumif_summary(ws_filt, len(df_filtered), len(df_filtered.columns) - 1)

        # -- Source sheets (one per input file) -------------------------------
        for sheet_name, df_src in sources:
            # Excel sheet names: max 31 chars, no \ / ? * [ ] :
            safe = sheet_name.translate(str.maketrans(r'\/?*[]:', '_______'))[:31]
            df_src.to_excel(writer, sheet_name=safe, index=False)
            ws_src = writer.sheets[safe]
            style_headers(ws_src, df_src)
            set_col_widths(ws_src, {c: max(14, len(c) + 2) for c in df_src.columns}, df_src.columns)

        # -- Sheet 5: FX Rates (daily) ----------------------------------------
        df_fx.to_excel(writer, sheet_name="FX Rates", index=False)
        ws_fx = writer.sheets["FX Rates"]
        style_headers(ws_fx, df_fx)
        for col_letter, width in zip(["A", "B", "C", "D"], [14, 8, 10, 22]):
            ws_fx.column_dimensions[col_letter].width = width

        # -- Sheet 6: Monthly FX Rates ----------------------------------------
        df_fx_monthly_display = (
            df_fx_monthly
            .assign(Period=df_fx_monthly["Date"].apply(lambda d: f"{d.year}-{d.month:02d}"))
            .drop(columns=["Date"])
            [["Period", "Event", "Currency", "Rate (1 EUR = X)"]]
            .drop_duplicates()
            .sort_values(["Period", "Event"])
            .reset_index(drop=True)
        )
        df_fx_monthly_display.to_excel(writer, sheet_name="Monthly FX Rates", index=False)
        ws_mfx = writer.sheets["Monthly FX Rates"]
        style_headers(ws_mfx, df_fx_monthly_display)
        for col_letter, width in zip(["A", "B", "C", "D"], [12, 8, 10, 22]):
            ws_mfx.column_dimensions[col_letter].width = width

    print(f"Wrote: {output_path}")
    print(f"  Total Gains  : {gains:>10.2f} EUR")
    print(f"  Total Losses : {losses:>10.2f} EUR")
    print(f"  Net          : {gains + losses:>10.2f} EUR")


def main():
    parser = argparse.ArgumentParser(
        description="Convert E*Trade gain/loss XLSX report(s) to EUR using ECB daily rates"
    )
    parser.add_argument("inputs", nargs="+", help="E*Trade gain/loss XLSX export(s)")
    parser.add_argument(
        "-o", "--output",
        help="Output XLSX file (default: <input>_eur.xlsx, or combined_eur.xlsx for multiple inputs)",
    )
    parser.add_argument(
        "--currency", default="USD",
        help="Source currency of the broker report (default: USD)",
    )
    if len(sys.argv) == 1:
        parser.print_help()
        sys.exit(1)

    args = parser.parse_args()
    currency = args.currency.upper()

    first = Path(args.inputs[0])
    if args.output:
        output = args.output
    elif len(args.inputs) == 1:
        output = str(first.with_suffix("")) + "_eur.xlsx"
    else:
        output = str(first.parent / "combined_eur.xlsx")

    daily_rates, monthly_rates = get_reference_rates()

    sources = []
    for fname in args.inputs:
        print(f"Reading {fname}...")
        sources.append((Path(fname).stem, pd.read_excel(fname)))

    df_source = pd.concat([df for _, df in sources], ignore_index=True) if len(sources) > 1 else sources[0][1]

    validate_input(df_source)

    df_result, df_filtered, df_fx = build_result(
        df_source, currency, lambda d: get_rate(daily_rates, currency, d)
    )
    df_result_monthly, _, df_fx_monthly = build_result(
        df_source, currency, lambda d: get_monthly_rate(monthly_rates, currency, d)
    )

    if df_result.empty:
        print("No processable rows found -- the file may contain only summary rows.")
        sys.exit(1)

    write_xlsx(output, df_result, df_filtered, df_result_monthly, sources, df_fx, df_fx_monthly)


if __name__ == "__main__":
    main()
