"""
ECB exchange rate loader — adapted from pyFIFOtax.
Rates are quoted as 1 EUR = X FOREIGN, so to convert foreign -> EUR: amount / rate.
"""

import datetime
import io
import os
import zipfile
from decimal import Decimal
from pathlib import Path

import sys

import requests

ECB_URL = (
    "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip"
    "?69474b1034fa15ae36103fbf3554d272"
)

def _cache_dir() -> str:
    # Windows: %LOCALAPPDATA%\etrade-eurofier  (always writable by the current user)
    # Linux / macOS: ~/.cache/etrade-eurofier  (XDG convention)
    if sys.platform == "win32":
        base = os.environ.get("LOCALAPPDATA") or os.path.join(Path.home(), "AppData", "Local")
    else:
        base = os.path.join(Path.home(), ".cache")
    return os.path.join(base, "etrade-eurofier")

CACHE_DIR = _cache_dir()
CACHE_FILE = os.path.join(CACHE_DIR, "eurofxref-hist.csv")


DailyRates   = dict[str, dict[datetime.date, Decimal]]
MonthlyRates = dict[str, dict[tuple[int, int], Decimal]]


def get_reference_rates() -> tuple[DailyRates, MonthlyRates]:
    """
    Download (once per day) and parse the ECB historical reference rate CSV.
    Returns (daily_rates, monthly_rates) where:
      daily_rates:   currency -> {date          -> Decimal rate}
      monthly_rates: currency -> {(year, month) -> Decimal rate (month average)}
    """
    import pandas as pd

    os.makedirs(CACHE_DIR, exist_ok=True)

    cached_date = None
    if os.path.exists(CACHE_FILE):
        cached_date = datetime.datetime.fromtimestamp(
            os.path.getmtime(CACHE_FILE)
        ).date()

    if cached_date != datetime.date.today():
        print("Downloading ECB exchange rate data...", flush=True)
        response = requests.get(ECB_URL, timeout=30)
        if response.status_code != 200:
            raise RuntimeError(
                f"Failed to download ECB rates (HTTP {response.status_code})"
            )
        zipfile.ZipFile(io.BytesIO(response.content)).extractall(CACHE_DIR)
        print("ECB exchange rate data downloaded.")
    else:
        print(f"Using cached ECB rates from today ({cached_date}).")

    df = pd.read_csv(CACHE_FILE, parse_dates=["Date"])
    df = df.loc[:, ~df.columns.str.contains("^Unnamed")]
    df.index = df["Date"]
    df = df[df.index.year >= 2009]
    df = df.dropna(axis="columns")
    df = df.drop("Date", axis="columns")

    daily: DailyRates = {}
    for currency in df.columns:
        daily[currency] = {
            date.date(): Decimal(str(value))
            for date, value in df[currency].items()
        }

    monthly_df = df.groupby([df.index.year, df.index.month]).mean()
    monthly: MonthlyRates = {}
    for currency in df.columns:
        monthly[currency] = {
            (year, month): Decimal(str(monthly_df[currency][(year, month)]))
            for year, month in monthly_df.index
        }

    return daily, monthly


def get_rate(rates: DailyRates, currency: str, date: datetime.date) -> Decimal:
    """
    Return the ECB daily rate for `currency` on `date` (1 EUR = X currency).
    Falls back up to 7 following days to handle weekends / bank holidays.
    Returns Decimal("1") for EUR.
    """
    if currency.upper() == "EUR":
        return Decimal("1")

    cur = currency.upper()
    if cur not in rates:
        raise KeyError(f"Currency {cur!r} not in ECB dataset")

    for offset in range(8):
        day = date + datetime.timedelta(days=offset)
        if day in rates[cur]:
            return rates[cur][day]

    raise ValueError(
        f"No ECB rate for {cur} on {date} or the following 7 days"
    )


def get_monthly_rate(monthly_rates: MonthlyRates, currency: str, date: datetime.date) -> Decimal:
    """
    Return the ECB monthly average rate for the month containing `date`.
    Returns Decimal("1") for EUR.
    """
    if currency.upper() == "EUR":
        return Decimal("1")

    cur = currency.upper()
    if cur not in monthly_rates:
        raise KeyError(f"Currency {cur!r} not in ECB dataset")

    key = (date.year, date.month)
    if key not in monthly_rates[cur]:
        raise ValueError(f"No monthly ECB rate for {cur} in {date.year}-{date.month:02d}")

    return monthly_rates[cur][key]


def to_eur(amount: Decimal, rate: Decimal) -> Decimal:
    """Convert a foreign-currency amount to EUR given a 1-EUR=X-FOREIGN rate."""
    return amount / rate
