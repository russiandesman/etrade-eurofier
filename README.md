# etrade-eurofier

Converts E*Trade "Gain & Loss" XLSX exports to EUR using ECB official daily and
monthly reference rates. Supports RSU and ESPP plans. Intended to help prepare
German income tax returns for equity compensation reported via E*Trade.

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
3. Benefit type -- the interface does not allow exporting all plan types at once.
   Export one file per type (Restricted Stock, ESPP). Skip a type if you had no
   sales in that category during the year.
4. Rest comboboxes -- All
5. Press Apply
6. Look for download link below "Apply" button.
7. Wash sale adjustment -- don't care
8. Download -> Download Expanded. HINT: Name files meaningfully, you'll be grateful later.

### Remark

The script expects the file to contain a `Record Type` column where sell rows have
the value `Sell`. Summary rows are ignored automatically.

## Usage

```
./convert.py <input.xlsx> [input2.xlsx ...] [-o output.xlsx] [--currency CURRENCY]
```

On Windows use `python convert.py` instead of `./convert.py`.

Multiple input files (e.g. separate RSU and ESPP exports) are merged into one output.

| Argument | Description |
|---|---|
| `inputs` | One or more E*Trade G&L Expanded XLSX files |
| `-o OUTPUT` | Output file path (default: `<input>_eur.xlsx`, or `combined_eur.xlsx` for multiple inputs) |
| `--currency` | Source currency of the report (default: `USD`) |

### Examples

```bash
# RSU only -- output written to G&L_Expanded_eur.xlsx
./convert.py "G&L_Expanded.xlsx"

# RSU + ESPP combined -- output written to combined_eur.xlsx
./convert.py "G&L_Expanded.xlsx" "G&L_Expanded_ESPP.xlsx"

# Explicit output path
./convert.py "G&L_Expanded.xlsx" "G&L_Expanded_ESPP.xlsx" -o tax_2025.xlsx

# Non-USD broker account
./convert.py "report.xlsx" --currency GBP
```

## Output

The script produces a single XLSX workbook. The number of sheets depends on how
many input files were passed:

| Sheet | Description |
|---|---|
| Result | EUR amounts per lot using ECB daily rates; includes Plan Type column to distinguish RSU from ESPP; SUMIF gain/loss summary |
| Result (Monthly) | Same as Result but using ECB monthly average rates |
| Filtered Source | Same columns as Result but in original currency (no conversion); useful for cross-checking USD amounts before conversion |
| `<filename>` ... | One sheet per input file with the original broker data, untouched |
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

- The cost basis for each RSU lot is the Vest Date FMV converted to EUR at the
  vest date rate.
- The cost basis for each ESPP lot is the adjusted cost basis (see below).
- Gains and losses on share sales go to **Anlage KAP** (Zeile 19/20/23).
- The tool does not apply the Sparerpauschbetrag (EUR 1,000 per person, EUR 2,000
  for married couples filing jointly) -- ELSTER applies it automatically, no manual
  entry needed. Zeilen 16 and 17 of Anlage KAP only report Freistellungsauftrag
  already consumed at German banks (read from your bank's Steuerbescheinigung;
  enter 0 if no Freistellungsauftrag was set up).
- If your tax adviser requires monthly average rates instead of daily rates, use
  the "Result (Monthly)" sheet.
- (AI advice, not verified) Verify that the vest date in the report matches the date on your payslip --
  they can occasionally differ by a day or two, which affects the rate used.
- Remember which rates (daily or monthly) you used when filling in the tax form.
  Remove the extra sheets if you plan to submit this file to the tax office.

## ESPP cost basis

ESPP shares are purchased at a discount to the market price. Example with
imaginary numbers:

| | USD |
|---|---|
| FMV at purchase date | 25.00 |
| Purchase price paid (discounted) | 20.00 |
| Discount (= Ordinary Income) | 5.00 |
| Sale price | 30.00 |

The discount of USD 5.00 per share is **employment income** (Arbeitslohn, SS 19
EStG). The employer reports it in the Lohnsteuerbescheinigung and withholds
Lohnsteuer on it -- it is not a capital gain.

The capital gain for Anlage KAP is calculated from the **adjusted cost basis**,
which is the full FMV at the time of purchase (not the discounted price paid):

```
Capital gain = Sale price - Adjusted cost basis
             = 30.00 - 25.00 = 5.00 USD per share
```

Using the discounted price as cost basis would double-count the discount: once
as employment income and again as a lower cost basis inflating the capital gain.

E*Trade reports the adjusted cost basis in the "Adjusted Cost Basis Per Share"
column, which equals "Purchase Date Fair Mkt. Value". This tool uses that value
(converted to EUR at the purchase date rate) as the acquisition FMV for ESPP rows.
