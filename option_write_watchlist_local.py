# =====================================================================
#  OPTION-WRITE PREMIUM WATCHLIST  —  COMPREHENSIVE (all columns)
#  LOCAL / CLAUDE CODE VERSION — runs on your own computer (not Colab).
#
#  Per ticker: company/sector context, spot, the ATM strike ~45 DTE,
#  call & put BID + bid-as-%-of-strike + annualized, full analyst target
#  range + upside, and Fintel top-10 institutional cost + price-vs-cost.
#
#  Sources: yfinance (everything except institutional cost) · Fintel (inst cost).
#  Fintel is optional — if its key isn't reachable, those two columns show
#  N/A and the rest of the sheet still runs. Annualized premium >= target = green.
#
#  ── ONE-TIME SETUP (do this once, in the terminal, inside this folder) ──
#    1) Install the libraries:
#         pip install yfinance openpyxl requests python-dotenv
#    2) Create a file named exactly  .env  in this same folder, containing
#       your keys:
#         FINTEL_=your_fintel_key_here
#         JB_KEY=your_finnhub_key_here
#         GOOGLE_API_KEY=your_google_key_here
#       (This script only uses FINTEL_. The other two are listed so your
#       setup mirrors Colab and they're ready if you need them later.)
#
#  ── RUN IT ──
#    python option_write_watchlist_local.py
#
#  The finished Excel file is saved into this folder (its full path is
#  printed at the end). Keep .env private — never share or commit it.
# =====================================================================

import os
from dotenv import load_dotenv
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import yfinance as yf
import math, time
from datetime import datetime, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import CellIsRule

load_dotenv()   # reads the .env file in this folder and loads the keys

# ---------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------
TARGET_DTE   = 45        # aim for the expiry nearest this many days out
TARGET_ANN   = 0.40      # annualized premium at/above this is highlighted green
INST_TOP_N   = 10        # holders to average for institutional cost (Fintel)
MAX_WORKERS  = 8         # lower to ~4 if Yahoo/Fintel start throttling
REQUEST_TIMEOUT = 10
OUTPUT_FILE  = 'Option_Write_Watchlist.xlsx'

# Fintel key now comes from the .env file (was Colab's userdata.get)
FINTEL_KEY = os.getenv('FINTEL_')
if not FINTEL_KEY:
    print("No Fintel key found in .env — Inst. Avg Cost / Price vs Cost will show N/A; everything else runs.\n")

TICKERS = [
    'ACN', 'ADSK', 'AKAM', 'AMBA', 'AMRC', 'APLD', 'APP', 'ASPI', 'ATS', 'AUR',
    'AVEX', 'AXON', 'AZN', 'BABA', 'BBAI', 'BETA', 'BNGO', 'BR', 'CAE', 'CEG',
    'CIEN', 'COIN', 'CRM', 'CTSH', 'DASH', 'DDOG', 'DKNG', 'DY', 'ESTC', 'EXE',
    'FICO', 'FLUT', 'FN', 'FOUR', 'FRMI', 'GILT', 'GPN', 'GRRR', 'GWRE', 'HAWK',
    'HPE', 'IDCC', 'IE', 'III', 'INTC', 'INV', 'INVE', 'IREN', 'ISSC', 'KOPN',
    'KRMN', 'KRYS', 'KTOS', 'LITE', 'LTRX', 'MARA', 'MDLN', 'MGTX', 'MSTR', 'MTZ',
    'NICE', 'NRG', 'NTES', 'NU', 'OLED', 'ONDS', 'PACB', 'PATH', 'PCTY', 'PL',
    'PODD', 'QXO', 'RBRK', 'RDDT', 'RKT', 'RXRX', 'S', 'SATS', 'SBET', 'SHIP',
    'SHOP', 'SMTC', 'SOFI', 'SOUN', 'SPOT', 'SRAD', 'SYM', 'TEL', 'TEM', 'TER',
    'TOST', 'TOYO', 'TRI', 'TRMB', 'TYL', 'U', 'UBER', 'VEEV', 'VIAV', 'VRSK',
    'VST', 'VVX', 'WIX', 'WWD', 'ZBRA', 'ZETA',
]

NAN = float('nan')


# ---------------------------------------------------------------------
# HELPERS + SESSION
# ---------------------------------------------------------------------
def to_float(x):
    try:
        if x is None or x == 'N/A' or (isinstance(x, str) and not x.strip()):
            return NAN
        return float(x)
    except Exception:
        return NAN

def is_num(x):
    if isinstance(x, bool) or not isinstance(x, (int, float)):
        return False
    return not (isinstance(x, float) and math.isnan(x))

def make_session():
    s = requests.Session()
    retries = Retry(total=3, backoff_factor=0.5, status_forcelist=[429, 500, 502, 503, 504],
                    allowed_methods=frozenset(['GET']))
    s.mount('https://', HTTPAdapter(max_retries=retries, pool_connections=20, pool_maxsize=20))
    s.headers.update({'User-Agent': 'Mozilla/5.0'})
    return s

SESSION = make_session()

def pick_expiry(expirations, target=TARGET_DTE):
    """Expiry nearest `target` days out; returns (expiry_str, actual_dte)."""
    today = datetime.now(timezone.utc).date()
    best, best_dte, best_gap = None, None, None
    for e in expirations:
        try:
            dte = (datetime.strptime(e, "%Y-%m-%d").date() - today).days
        except ValueError:
            continue
        gap = abs(dte - target)
        if best_gap is None or gap < best_gap:
            best, best_dte, best_gap = e, dte, gap
    return best, best_dte

def atm_premium(df, spot):
    """At the strike nearest spot: (strike, bid). Falls back to last traded
    price when there is no live bid (e.g. the US market is closed)."""
    if df is None or df.empty or math.isnan(spot):
        return NAN, NAN
    row = df.loc[(df['strike'] - spot).abs().idxmin()]
    strike = to_float(row.get('strike'))
    bid, last = to_float(row.get('bid')), to_float(row.get('lastPrice'))
    if not math.isnan(bid) and bid > 0:
        prem = bid
    elif not math.isnan(last) and last > 0:
        prem = last
    else:
        prem = NAN
    return strike, prem

def fetch_inst_avg_cost(symbol, top_n=INST_TOP_N):
    """Mean reported share price across top-N institutional holders (Fintel)."""
    if not FINTEL_KEY:
        return NAN
    url = f"https://api.fintel.io/data/v/0.0/so/us/{symbol.lower()}"
    try:
        r = SESSION.get(url, headers={'X-API-KEY': FINTEL_KEY, 'Accept': 'application/json'},
                        timeout=REQUEST_TIMEOUT)
        if r.status_code != 200:
            return NAN
        owners = r.json().get('owners', []) or []
        top = sorted(owners, key=lambda o: o.get('shares') or 0, reverse=True)[:top_n]
        prices = [to_float(o.get('sharePrice')) for o in top]
        prices = [p for p in prices if not math.isnan(p)]
        return round(sum(prices) / len(prices), 2) if prices else NAN
    except Exception:
        return NAN


# ---------------------------------------------------------------------
# PER-TICKER
# ---------------------------------------------------------------------
def process_ticker(symbol):
    row = {'Ticker': symbol, 'Name': 'N/A', 'Industry': 'N/A', 'Price ($)': 'N/A',
           'Strike ($)': 'N/A', 'Expiry': 'N/A', 'DTE': 'N/A',
           'Call Bid ($)': 'N/A', 'Put Bid ($)': 'N/A',
           'Low Tgt ($)': 'N/A', 'Avg Tgt ($)': 'N/A', 'High Tgt ($)': 'N/A',
           'Inst. Avg Cost ($)': 'N/A'}
    try:
        y = yf.Ticker(symbol)
        try:
            spot = to_float(getattr(y.fast_info, 'last_price', NAN))
        except Exception:
            spot = NAN

        info = {}
        for attempt in range(2):                    # one retry — Yahoo .info is flaky under load
            try:
                info = y.info or {}
                if info:
                    break
            except Exception:
                pass
            if attempt == 0:
                time.sleep(0.5)

        row['Name'] = info.get('shortName') or info.get('longName') or 'N/A'
        row['Industry'] = info.get('industry', 'N/A')
        if not math.isnan(spot):
            row['Price ($)'] = round(spot, 2)
        for disp, key in [('Low Tgt ($)', 'targetLowPrice'), ('Avg Tgt ($)', 'targetMeanPrice'),
                          ('High Tgt ($)', 'targetHighPrice')]:
            v = to_float(info.get(key))
            if not math.isnan(v):
                row[disp] = round(v, 2)

        exps = y.options
        if exps:
            expiry, dte = pick_expiry(exps)
            if expiry:
                row['Expiry'], row['DTE'] = expiry, dte
                chain = y.option_chain(expiry)
                cs, cb = atm_premium(chain.calls, spot)
                ps, pb = atm_premium(chain.puts, spot)
                strike = cs if not math.isnan(cs) else ps
                if not math.isnan(strike):
                    row['Strike ($)'] = round(strike, 2)
                if not math.isnan(cb):
                    row['Call Bid ($)'] = round(cb, 2)
                if not math.isnan(pb):
                    row['Put Bid ($)'] = round(pb, 2)
    except Exception:
        pass

    inst = fetch_inst_avg_cost(symbol)               # Fintel (optional)
    if not math.isnan(inst):
        row['Inst. Avg Cost ($)'] = inst
    return row


def run_pipeline(tickers):
    rows = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        futures = {ex.submit(process_ticker, t): t for t in tickers}
        for i, fut in enumerate(as_completed(futures), 1):
            try:
                rows.append(fut.result())
            except Exception:
                rows.append({'Ticker': futures[fut], 'Name': 'N/A', 'Industry': 'N/A',
                             'Price ($)': 'N/A', 'Strike ($)': 'N/A', 'Expiry': 'N/A', 'DTE': 'N/A',
                             'Call Bid ($)': 'N/A', 'Put Bid ($)': 'N/A', 'Low Tgt ($)': 'N/A',
                             'Avg Tgt ($)': 'N/A', 'High Tgt ($)': 'N/A', 'Inst. Avg Cost ($)': 'N/A'})
            if i % 10 == 0 or i == len(tickers):
                print(f"  {i}/{len(tickers)} done")
    return rows


# ---------------------------------------------------------------------
# EXPORT  (single presentation-grade sheet; %s are live formulas)
# ---------------------------------------------------------------------
def build_workbook(rows, path):
    rows = sorted(rows, key=lambda r: r['Ticker'])
    wb = Workbook(); ws = wb.active; ws.title = "Write Watchlist"

    headers = ['Ticker', 'Name', 'Industry', 'Price ($)', 'Strike ($)', 'Expiry', 'DTE',
               'Call Bid ($)', 'Call %', 'Call Ann %', 'Put Bid ($)', 'Put %', 'Put Ann %',
               'Low Tgt ($)', 'Avg Tgt ($)', 'High Tgt ($)', 'Upside %',
               'Inst. Avg Cost ($)', 'Price vs Cost %']
    ncol = len(headers); last_col = get_column_letter(ncol)

    NAVY, NAVY_DK, BAND, LINE = "203864", "16273D", "F2F5F9", "D9D9D9"
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    base = Font(name="Arial", size=10, color="1A1A1A")
    bold = Font(name="Arial", size=10, bold=True, color="1A1A1A")
    thin = Side(style="thin", color=LINE); border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor=NAVY); band_fill = PatternFill("solid", fgColor=BAND)
    title_fill = PatternFill("solid", fgColor=NAVY_DK)
    green_fill = PatternFill("solid", fgColor="C6EFCE")
    L = Alignment(horizontal="left", vertical="center", indent=1)
    R = Alignment(horizontal="right", vertical="center")
    Ctr = Alignment(horizontal="center", vertical="center")
    CUR, PCT, PCT_SIGNED = '$#,##0.00;($#,##0.00);"-"', '0.0%', '0.0%;(0.0%);"-"'

    for j in range(1, ncol + 1):
        ws.cell(1, j).fill = title_fill; ws.cell(2, j).fill = title_fill
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    t = ws.cell(1, 1, "Option-Write Premium Watchlist")
    t.font = Font(name="Arial", size=15, bold=True, color="FFFFFF"); t.alignment = L
    stamp = datetime.now(timezone.utc).strftime('%B %d, %Y · %H:%M UTC')
    s = ws.cell(2, 1, f"{stamp} · {len(rows)} names · ATM strike ~{TARGET_DTE} DTE · "
                      f"premium = bid ÷ strike · green = annualized ≥ {TARGET_ANN:.0%}")
    s.font = Font(name="Arial", size=9, italic=True, color="C7D0DC"); s.alignment = L
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 28, 16

    HROW = 3
    for j, h in enumerate(headers, 1):
        c = ws.cell(HROW, j, h); c.font, c.fill, c.border = hdr_font, hdr_fill, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HROW].height = 30

    # value columns; formula columns (I,J,L,M,Q,S) handled separately
    spec = [(1, 'Ticker', L, None, bold), (2, 'Name', L, None, base),
            (3, 'Industry', L, None, base), (4, 'Price ($)', R, CUR, base),
            (5, 'Strike ($)', R, CUR, base), (6, 'Expiry', Ctr, None, base),
            (7, 'DTE', Ctr, '0', base), (8, 'Call Bid ($)', R, CUR, base),
            (11, 'Put Bid ($)', R, CUR, base), (14, 'Low Tgt ($)', R, CUR, base),
            (15, 'Avg Tgt ($)', R, CUR, base), (16, 'High Tgt ($)', R, CUR, base),
            (18, 'Inst. Avg Cost ($)', R, CUR, base)]
    first = HROW + 1
    for i, r in enumerate(rows):
        rr = first + i; band = (i % 2 == 1)
        for col, key, align, fmt, font in spec:
            val = r.get(key, 'N/A')
            c = ws.cell(rr, col, val); c.font, c.alignment, c.border = font, align, border
            if band: c.fill = band_fill
            if fmt and is_num(val): c.number_format = fmt
        formulas = {
            9:  (f'=IFERROR(H{rr}/E{rr},"N/A")', PCT),               # Call %
            10: (f'=IFERROR(H{rr}/E{rr}*365/G{rr},"N/A")', PCT),      # Call Ann %
            12: (f'=IFERROR(K{rr}/E{rr},"N/A")', PCT),               # Put %
            13: (f'=IFERROR(K{rr}/E{rr}*365/G{rr},"N/A")', PCT),      # Put Ann %
            17: (f'=IFERROR((O{rr}-D{rr})/D{rr},"N/A")', PCT_SIGNED), # Upside %  (Avg Tgt vs Price)
            19: (f'=IFERROR((D{rr}-R{rr})/R{rr},"N/A")', PCT_SIGNED), # Price vs Cost %
        }
        for col, (f, fmt) in formulas.items():
            c = ws.cell(rr, col, f)
            c.font, c.alignment, c.border, c.number_format = base, R, border, fmt
            if band: c.fill = band_fill
    last = first + len(rows) - 1

    # highlight annualized premium at/above target (Call Ann % = J, Put Ann % = M)
    for col_letter in ('J', 'M'):
        ws.conditional_formatting.add(
            f"{col_letter}{first}:{col_letter}{last}",
            CellIsRule(operator="greaterThanOrEqual", formula=[str(TARGET_ANN)], fill=green_fill))

    ws.freeze_panes = f"B{first}"
    ws.auto_filter.ref = f"A{HROW}:{last_col}{last}"        # click any header to rank
    widths = {'A': 9, 'B': 18, 'C': 22, 'D': 10, 'E': 10, 'F': 11, 'G': 6, 'H': 10, 'I': 8,
              'J': 10, 'K': 10, 'L': 8, 'M': 10, 'N': 10, 'O': 10, 'P': 10, 'Q': 9, 'R': 12, 'S': 12}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{HROW}:{HROW}"

    fr = last + 2
    ws.merge_cells(start_row=fr, start_column=1, end_row=fr, end_column=ncol)
    fc = ws.cell(fr, 1,
                 "Reference for selling options. ATM = strike nearest spot (max time premium; writing OTM collects less). "
                 "Bid = live bid, or last trade when markets are closed. Call/Put % = bid ÷ strike (return on collateral); "
                 f"Ann % = × 365 ÷ DTE; green = annualized ≥ {TARGET_ANN:.0%}. Upside % = avg analyst target vs spot. "
                 "Inst. Avg Cost = mean reported share price across top-{0} holders' latest 13F filings "
                 "(reference level, not cost basis); Price vs Cost = spot vs that level. "
                 "Run during US market hours (3:30–10:00 AM HST) for live bids. Sources: yfinance, Fintel.".format(INST_TOP_N))
    fc.font = Font(name="Arial", size=8, italic=True, color="808080")
    fc.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    ws.row_dimensions[fr].height = 46

    wb.save(path)
    return len(rows)


# ---------------------------------------------------------------------
# RUN
# ---------------------------------------------------------------------
if __name__ == "__main__":
    start = time.time()
    print(f"Building option-write watchlist for {len(TICKERS)} tickers (~{TARGET_DTE} DTE)...\n")
    rows = run_pipeline(TICKERS)
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), OUTPUT_FILE)
    n = build_workbook(rows, out_path)
    no_opts = [r['Ticker'] for r in rows if r['Call Bid ($)'] == 'N/A' and r['Put Bid ($)'] == 'N/A']
    print(f"\nSaved: {out_path} ({n} names) in {time.time() - start:.1f}s")
    if no_opts:
        print(f"   No option premium found for {len(no_opts)}: {', '.join(no_opts)}")
