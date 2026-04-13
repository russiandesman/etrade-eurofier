# etrade-eurofier

Converts an E*Trade "Gain & Loss" XLSX export to EUR using ECB official daily and
monthly reference rates. Intended to help prepare German income tax returns for RSU
income reported via E*Trade.

## Requirements

Python 3.10+. The script runs on Linux, macOS, and Windows.

Create and activate a virtual environment, then install the dependencies.

Linux / macOS:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Windows:

```bat
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

The venv must be active whenever you run the script. To deactivate it later run
`deactivate`.

The ECB rate cache is stored in a platform-specific location:

- Linux / macOS: `~/.cache/etrade-eurofier/`
- Windows: `%LOCALAPPDATA%\etrade-eurofier\` (typically `C:\Users\<username>\AppData\Local\etrade-eurofier\`)

## Exporting the report from E*Trade

1. Log in to E*Trade and go to **At Work -> My Account -> Gains and Losses**.
2. Set the tax year in first combobox.
3. Benefit type -- Restricted Stock or ESPP or both one by one
4. Rest comboboxes -- All
5. Apply
6. Look for download link below Apply. 
7. Wash sale adjustment -- don't care
8. Download -> Download Expanded

### Remark

The script expects the file to contain a `Record Type` column where sell rows have
the value `Sell`. Summary rows are ignored automatically.

## Usage

```
./convert.py <input.xlsx> [-o output.xlsx] [--currency CURRENCY]
```

On Windows use `python convert.py` instead of `./convert.py`.

| Argument | Description |
|---|---|
| `input` | Path to the E*Trade G&L Expanded XLSX file |
| `-o OUTPUT` | Output file path (default: `<input>_eur.xlsx`) |
| `--currency` | Source currency of the report (default: `USD`) |

### Examples

```bash
# Basic usage -- output written to G&L_Expanded_eur.xlsx
./convert.py "G&L_Expanded.xlsx"

# Explicit output path
./convert.py "G&L_Expanded.xlsx" -o tax_2025.xlsx

# Non-USD broker account
./convert.py "report.xlsx" --currency GBP
```

## Output

The script produces a single XLSX workbook with 6 sheets:

| Sheet | Description |
|---|---|
| Result | EUR amounts per lot using ECB daily rates; SUMIF gain/loss summary |
| Result (Monthly) | Same as Result but using ECB monthly average rates |
| Filtered Source | Same columns as Result but in original currency (no conversion) |
| Source | Original broker data, untouched |
| FX Rates | ECB daily rates actually used (one row per unique date/event) |
| Monthly FX Rates | ECB monthly average rates actually used |

The "Total Gains", "Total Losses", and "Net" rows at the bottom of Result,
Result (Monthly), and Filtered Source are live SUMIF/SUM formulas so you can
verify them by inspecting the referenced cells directly in the spreadsheet.

## Exchange rates

Rates are fetched from the European Central Bank (ECB) official reference rate
dataset (`eurofxref-hist.zip`). The file is downloaded once per day and cached at:

```
~/.cache/etrade-eurofier/eurofxref-hist.csv
```

All rates are quoted as `1 EUR = X FOREIGN`. To convert a foreign amount to EUR
the script divides by the rate.

- **Daily rates** -- the ECB rate for the exact transaction date. If the market
  was closed that day (weekend or bank holiday), the next available rate within
  7 days is used.
- **Monthly rates** -- the arithmetic mean of all daily rates in the calendar
  month of the transaction.

## Tax notes

- The cost basis for each lot is the Vest Date FMV converted to EUR at the vest
  date rate.
- Gains and losses on share sales go to **Anlage KAP** (Zeile 19/20/23).
- The tool does not apply the Freistellungsauftrag (EUR 1,000 allowance) -- that
  is deducted manually when filling in the form (supposedly Zeile 17, to be verified).
- If your tax adviser requires monthly average rates instead of daily rates, use
  the "Result (Monthly)" sheet.
- (AI advise, not mine) Verify that the vest date in the report matches the date on your payslip --
  they can occasionally differ by a day or two, which affects the rate used.
- Remember which (monthly or daily) rates did you use when filling tax form. Remove extra sheets if decide to send this to tax office.
