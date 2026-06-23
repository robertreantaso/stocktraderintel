"""
Option-Write Premium Watchlist
==============================

Builds a single presentation-grade Excel sheet to help screen tickers for
selling (writing) options. For each ticker it collects:

  * company / sector context and spot price
  * the at-the-money strike for the expiry nearest ``TARGET_DTE`` days out
  * call & put bids, expressed as % of strike and annualized
  * the analyst target range and implied upside
  * (optional) mean institutional cost from Fintel's top-N 13F holders

Annualized premium at or above ``TARGET_ANN`` is highlighted green.

Sources
-------
* yfinance .. everything except institutional cost
* Fintel .... institutional cost (optional; set the ``FINTEL_`` secret/env var)

The script runs in Google Colab (auto-downloads the workbook) or locally
(writes the workbook to the working directory). Run during US market hours
for live bids; outside of them it falls back to the last traded price.

Requirements: ``pip install yfinance openpyxl requests``
"""

from __future__ import annotations

import math
import os
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Optional

import requests
import yfinance as yf
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# Optional Colab integration — the module also runs fine as a plain script.
try:
    from google.colab import files as colab_files
    from google.colab import userdata as colab_userdata

    IN_COLAB = True
except ImportError:
    colab_files = colab_userdata = None
    IN_COLAB = False


# ---------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------
TARGET_DTE = 45          # aim for the expiry nearest this many days out
TARGET_ANN = 0.40        # annualized premium at/above this is highlighted green
INST_TOP_N = 10          # holders to average for institutional cost (Fintel)
MAX_WORKERS = 8          # lower to ~4 if Yahoo/Fintel start throttling
REQUEST_TIMEOUT = 10     # seconds, per HTTP request
OUTPUT_FILE = "Option_Write_Watchlist.xlsx"

TICKERS = [
    "ACN", "ADSK", "AKAM", "AMBA", "AMRC", "APLD", "APP", "ASPI", "ATS", "AUR",
    "AVEX", "AXON", "AZN", "BABA", "BBAI", "BETA", "BNGO", "BR", "CAE", "CEG",
    "CIEN", "COIN", "CRM", "CTSH", "DASH", "DDOG", "DKNG", "DY", "ESTC", "EXE",
    "FICO", "FLUT", "FN", "FOUR", "FRMI", "GILT", "GPN", "GRRR", "GWRE", "HAWK",
    "HPE", "IDCC", "IE", "III", "INTC", "INV", "INVE", "IREN", "ISSC", "KOPN",
    "KRMN", "KRYS", "KTOS", "LITE", "LTRX", "MARA", "MDLN", "MGTX", "MSTR", "MTZ",
    "NICE", "NRG", "NTES", "NU", "OLED", "ONDS", "PACB", "PATH", "PCTY", "PL",
    "PODD", "QXO", "RBRK", "RDDT", "RKT", "RXRX", "S", "SATS", "SBET", "SHIP",
    "SHOP", "SMTC", "SOFI", "SOUN", "SPOT", "SRAD", "SYM", "TEL", "TEM", "TER",
    "TOST", "TOYO", "TRI", "TRMB", "TYL", "U", "UBER", "VEEV", "VIAV", "VRSK",
    "VST", "VVX", "WIX", "WWD", "ZBRA", "ZETA",
]

NAN = float("nan")


def load_fintel_key() -> Optional[str]:
    """Fintel key from the Colab secret store, falling back to an env var."""
    if colab_userdata is not None:
        try:
            return colab_userdata.get("FINTEL_")
        except Exception:
            return None
    return os.environ.get("FINTEL_")


FINTEL_KEY = load_fintel_key()


# ---------------------------------------------------------------------
# COLUMN SCHEMA  (single source of truth for the output sheet)
# ---------------------------------------------------------------------
# Excel number formats.
CUR = '$#,##0.00;($#,##0.00);"-"'
PCT = "0.0%"
PCT_SIGNED = '0.0%;(0.0%);"-"'
INT = "0"


@dataclass(frozen=True)
class Column:
    """One output column.

    A column is either a *value* column (populated from the per-ticker row
    dict, keyed by ``header``) or a *formula* column (an Excel formula whose
    ``{Header}`` placeholders are resolved to live cell references).
    """

    header: str
    width: float
    align: str = "R"               # "L", "R" or "C"
    fmt: Optional[str] = None      # Excel number format
    formula: Optional[str] = None  # template referencing other columns by header
    bold: bool = False
    highlight: bool = False        # green when value >= TARGET_ANN

    @property
    def is_value(self) -> bool:
        return self.formula is None


COLUMNS = [
    Column("Ticker", 9, "L", bold=True),
    Column("Name", 18, "L"),
    Column("Industry", 22, "L"),
    Column("Price ($)", 10, fmt=CUR),
    Column("Strike ($)", 10, fmt=CUR),
    Column("Expiry", 11, "C"),
    Column("DTE", 6, "C", fmt=INT),
    Column("Call Bid ($)", 10, fmt=CUR),
    Column("Call %", 8, fmt=PCT, formula="{Call Bid ($)}/{Strike ($)}"),
    Column("Call Ann %", 10, fmt=PCT,
           formula="{Call Bid ($)}/{Strike ($)}*365/{DTE}", highlight=True),
    Column("Call IV %", 9, fmt=PCT),
    Column("Call OI", 9, fmt=INT),
    Column("Put Bid ($)", 10, fmt=CUR),
    Column("Put %", 8, fmt=PCT, formula="{Put Bid ($)}/{Strike ($)}"),
    Column("Put Ann %", 10, fmt=PCT,
           formula="{Put Bid ($)}/{Strike ($)}*365/{DTE}", highlight=True),
    Column("Put OI", 9, fmt=INT),
    Column("Low Tgt ($)", 10, fmt=CUR),
    Column("Avg Tgt ($)", 10, fmt=CUR),
    Column("High Tgt ($)", 10, fmt=CUR),
    Column("Upside %", 9, fmt=PCT_SIGNED,
           formula="({Avg Tgt ($)}-{Price ($)})/{Price ($)}"),
    Column("Inst. Avg Cost ($)", 12, fmt=CUR),
    Column("Price vs Cost %", 12, fmt=PCT_SIGNED,
           formula="({Price ($)}-{Inst. Avg Cost ($)})/{Inst. Avg Cost ($)}"),
]

# header -> column letter (1-based positions)
COL_LETTER = {col.header: get_column_letter(i) for i, col in enumerate(COLUMNS, 1)}


def resolve_formula(template: str, row_idx: int) -> str:
    """Turn a ``{Header}`` formula template into an IFERROR-wrapped cell formula."""
    expr = template
    for header, letter in COL_LETTER.items():
        expr = expr.replace("{" + header + "}", f"{letter}{row_idx}")
    return f'=IFERROR({expr},"N/A")'


def default_row(symbol: str) -> dict:
    """A row with every value column set to ``N/A`` except the ticker."""
    row = {col.header: "N/A" for col in COLUMNS if col.is_value}
    row["Ticker"] = symbol
    return row


# ---------------------------------------------------------------------
# HELPERS + SESSION
# ---------------------------------------------------------------------
def to_float(x) -> float:
    """Best-effort float conversion; returns NaN for blanks / 'N/A' / errors."""
    try:
        if x is None or x == "N/A" or (isinstance(x, str) and not x.strip()):
            return NAN
        return float(x)
    except (TypeError, ValueError):
        return NAN


def is_num(x) -> bool:
    """True for real, finite numbers (excludes bools and NaN)."""
    if isinstance(x, bool) or not isinstance(x, (int, float)):
        return False
    return not (isinstance(x, float) and math.isnan(x))


def make_session() -> requests.Session:
    """Requests session with retry/backoff for flaky upstream APIs."""
    session = requests.Session()
    retries = Retry(
        total=3,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=frozenset(["GET"]),
    )
    session.mount("https://", HTTPAdapter(max_retries=retries,
                                          pool_connections=20, pool_maxsize=20))
    session.headers.update({"User-Agent": "Mozilla/5.0"})
    return session


SESSION = make_session()


def pick_expiry(expirations, target: int = TARGET_DTE):
    """Expiry nearest ``target`` days out; returns ``(expiry_str, actual_dte)``."""
    today = datetime.now(timezone.utc).date()
    best, best_dte, best_gap = None, None, None
    for exp in expirations:
        try:
            dte = (datetime.strptime(exp, "%Y-%m-%d").date() - today).days
        except ValueError:
            continue
        gap = abs(dte - target)
        if best_gap is None or gap < best_gap:
            best, best_dte, best_gap = exp, dte, gap
    return best, best_dte


def atm_contract(df, spot: float):
    """The option contract whose strike is nearest spot, as a row, or ``None``."""
    if df is None or df.empty or math.isnan(spot):
        return None
    return df.loc[(df["strike"] - spot).abs().idxmin()]


def contract_premium(row) -> float:
    """Live bid, falling back to the last traded price (e.g. market closed)."""
    bid, last = to_float(row.get("bid")), to_float(row.get("lastPrice"))
    if not math.isnan(bid) and bid > 0:
        return bid
    if not math.isnan(last) and last > 0:
        return last
    return NAN


def fetch_inst_avg_cost(symbol: str, top_n: int = INST_TOP_N) -> float:
    """Mean reported share price across the top-N institutional holders (Fintel)."""
    if not FINTEL_KEY:
        return NAN
    url = f"https://api.fintel.io/data/v/0.0/so/us/{symbol.lower()}"
    try:
        resp = SESSION.get(
            url,
            headers={"X-API-KEY": FINTEL_KEY, "Accept": "application/json"},
            timeout=REQUEST_TIMEOUT,
        )
        if resp.status_code != 200:
            return NAN
        owners = resp.json().get("owners", []) or []
        top = sorted(owners, key=lambda o: o.get("shares") or 0, reverse=True)[:top_n]
        prices = [to_float(o.get("sharePrice")) for o in top]
        prices = [p for p in prices if not math.isnan(p)]
        return round(sum(prices) / len(prices), 2) if prices else NAN
    except Exception:
        return NAN


# ---------------------------------------------------------------------
# PER-TICKER
# ---------------------------------------------------------------------
def fetch_spot(ticker: yf.Ticker) -> float:
    """Latest price via fast_info; NaN on failure."""
    try:
        return to_float(getattr(ticker.fast_info, "last_price", NAN))
    except Exception:
        return NAN


def fetch_info(ticker: yf.Ticker) -> dict:
    """Yahoo ``.info`` with one retry — it is flaky under concurrent load."""
    for attempt in range(2):
        try:
            info = ticker.info or {}
            if info:
                return info
        except Exception:
            pass
        if attempt == 0:
            time.sleep(0.5)
    return {}


def process_ticker(symbol: str) -> dict:
    """Build a single watchlist row for ``symbol``."""
    row = default_row(symbol)
    try:
        ticker = yf.Ticker(symbol)
        spot = fetch_spot(ticker)
        info = fetch_info(ticker)

        row["Name"] = info.get("shortName") or info.get("longName") or "N/A"
        row["Industry"] = info.get("industry", "N/A")
        if not math.isnan(spot):
            row["Price ($)"] = round(spot, 2)

        for header, key in [("Low Tgt ($)", "targetLowPrice"),
                            ("Avg Tgt ($)", "targetMeanPrice"),
                            ("High Tgt ($)", "targetHighPrice")]:
            value = to_float(info.get(key))
            if not math.isnan(value):
                row[header] = round(value, 2)

        expirations = ticker.options
        if expirations:
            expiry, dte = pick_expiry(expirations)
            if expiry:
                row["Expiry"], row["DTE"] = expiry, dte
                chain = ticker.option_chain(expiry)
                call = atm_contract(chain.calls, spot)
                put = atm_contract(chain.puts, spot)

                strike = NAN
                if call is not None:
                    strike = to_float(call.get("strike"))
                    prem = contract_premium(call)
                    if not math.isnan(prem):
                        row["Call Bid ($)"] = round(prem, 2)
                    iv = to_float(call.get("impliedVolatility"))
                    if not math.isnan(iv):
                        row["Call IV %"] = round(iv, 4)  # fraction; shown as %
                    oi = to_float(call.get("openInterest"))
                    if not math.isnan(oi):
                        row["Call OI"] = int(oi)
                if put is not None:
                    if math.isnan(strike):
                        strike = to_float(put.get("strike"))
                    prem = contract_premium(put)
                    if not math.isnan(prem):
                        row["Put Bid ($)"] = round(prem, 2)
                    oi = to_float(put.get("openInterest"))
                    if not math.isnan(oi):
                        row["Put OI"] = int(oi)
                if not math.isnan(strike):
                    row["Strike ($)"] = round(strike, 2)
    except Exception:
        pass

    inst = fetch_inst_avg_cost(symbol)  # Fintel (optional)
    if not math.isnan(inst):
        row["Inst. Avg Cost ($)"] = inst
    return row


def run_pipeline(tickers) -> list:
    """Fetch every ticker concurrently, returning a list of row dicts."""
    rows = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(process_ticker, t): t for t in tickers}
        for i, future in enumerate(as_completed(futures), 1):
            try:
                rows.append(future.result())
            except Exception:
                rows.append(default_row(futures[future]))
            if i % 10 == 0 or i == len(tickers):
                print(f"  {i}/{len(tickers)} done")
    return rows


# ---------------------------------------------------------------------
# EXPORT  (single presentation-grade sheet; %s are live formulas)
# ---------------------------------------------------------------------
def build_workbook(rows: list, path: str) -> int:
    """Write the sorted rows to a formatted single-sheet workbook at ``path``."""
    rows = sorted(rows, key=lambda r: r["Ticker"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Write Watchlist"

    ncol = len(COLUMNS)
    last_col = get_column_letter(ncol)

    # palette
    navy, navy_dk, band, line = "203864", "16273D", "F2F5F9", "D9D9D9"
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    base = Font(name="Arial", size=10, color="1A1A1A")
    bold = Font(name="Arial", size=10, bold=True, color="1A1A1A")
    thin = Side(style="thin", color=line)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor=navy)
    band_fill = PatternFill("solid", fgColor=band)
    title_fill = PatternFill("solid", fgColor=navy_dk)
    green_fill = PatternFill("solid", fgColor="C6EFCE")
    aligns = {
        "L": Alignment(horizontal="left", vertical="center", indent=1),
        "R": Alignment(horizontal="right", vertical="center"),
        "C": Alignment(horizontal="center", vertical="center"),
    }

    # ---- title band (rows 1-2) ----
    for j in range(1, ncol + 1):
        ws.cell(1, j).fill = title_fill
        ws.cell(2, j).fill = title_fill
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    title = ws.cell(1, 1, "Option-Write Premium Watchlist")
    title.font = Font(name="Arial", size=15, bold=True, color="FFFFFF")
    title.alignment = aligns["L"]
    stamp = datetime.now(timezone.utc).strftime("%B %d, %Y · %H:%M UTC")
    subtitle = ws.cell(2, 1, (
        f"{stamp} · {len(rows)} names · ATM strike ~{TARGET_DTE} DTE · "
        f"premium = bid ÷ strike · green = annualized ≥ {TARGET_ANN:.0%}"
    ))
    subtitle.font = Font(name="Arial", size=9, italic=True, color="C7D0DC")
    subtitle.alignment = aligns["L"]
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 16

    # ---- header row ----
    hrow = 3
    for j, col in enumerate(COLUMNS, 1):
        cell = ws.cell(hrow, j, col.header)
        cell.font, cell.fill, cell.border = hdr_font, hdr_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hrow].height = 30

    # ---- data rows ----
    first = hrow + 1
    for i, row in enumerate(rows):
        rr = first + i
        banded = i % 2 == 1
        for j, col in enumerate(COLUMNS, 1):
            if col.is_value:
                value = row.get(col.header, "N/A")
                cell = ws.cell(rr, j, value)
                if col.fmt and is_num(value):
                    cell.number_format = col.fmt
            else:
                cell = ws.cell(rr, j, resolve_formula(col.formula, rr))
                cell.number_format = col.fmt
            cell.font = bold if col.bold else base
            cell.alignment = aligns[col.align]
            cell.border = border
            if banded:
                cell.fill = band_fill
    last = first + len(rows) - 1

    # ---- green highlight where annualized premium >= target ----
    for j, col in enumerate(COLUMNS, 1):
        if col.highlight:
            letter = get_column_letter(j)
            ws.conditional_formatting.add(
                f"{letter}{first}:{letter}{last}",
                CellIsRule(operator="greaterThanOrEqual",
                           formula=[str(TARGET_ANN)], fill=green_fill),
            )

    # ---- layout ----
    ws.freeze_panes = f"B{first}"
    ws.auto_filter.ref = f"A{hrow}:{last_col}{last}"  # click any header to rank
    for j, col in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(j)].width = col.width
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{hrow}:{hrow}"

    # ---- footnote ----
    fr = last + 2
    ws.merge_cells(start_row=fr, start_column=1, end_row=fr, end_column=ncol)
    footnote = ws.cell(fr, 1, (
        "Reference for selling options. ATM = strike nearest spot (max time premium; "
        "writing OTM collects less). Bid = live bid, or last trade when markets are closed. "
        "Call/Put % = bid ÷ strike (return on collateral); "
        f"Ann % = × 365 ÷ DTE; green = annualized ≥ {TARGET_ANN:.0%}. "
        "Call IV % = at-the-money implied volatility; OI = open interest "
        "(contract liquidity). Upside % = avg analyst target vs spot. "
        f"Inst. Avg Cost = mean reported share price across top-{INST_TOP_N} holders' "
        "latest 13F filings (reference level, not cost basis); "
        "Price vs Cost = spot vs that level. "
        "Run during US market hours (3:30–10:00 AM HST) for live bids. Sources: yfinance, Fintel."
    ))
    footnote.font = Font(name="Arial", size=8, italic=True, color="808080")
    footnote.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[fr].height = 46

    wb.save(path)
    return len(rows)


# ---------------------------------------------------------------------
# RUN
# ---------------------------------------------------------------------
def main():
    if not FINTEL_KEY:
        print("ℹ️  No Fintel key found — Inst. Avg Cost / Price vs Cost will show "
              "N/A; everything else runs.\n")

    start = time.time()
    print(f"🔄 Building option-write watchlist for {len(TICKERS)} tickers "
          f"(~{TARGET_DTE} DTE)...\n")
    rows = run_pipeline(TICKERS)
    n = build_workbook(rows, OUTPUT_FILE)

    no_opts = [r["Ticker"] for r in rows
               if r["Call Bid ($)"] == "N/A" and r["Put Bid ($)"] == "N/A"]
    print(f"\n✅ Saved {OUTPUT_FILE} ({n} names) in {time.time() - start:.1f}s")
    if no_opts:
        print(f"   No option premium found for {len(no_opts)}: {', '.join(no_opts)}")

    if IN_COLAB and colab_files is not None:
        colab_files.download(OUTPUT_FILE)


if __name__ == "__main__":
    main()
