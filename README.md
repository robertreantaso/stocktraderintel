# stocktraderintel

## Option-Write Premium Watchlist

`option_write_watchlist.py` builds a single presentation-grade Excel sheet to
help screen tickers for selling (writing) options. For each ticker it collects:

- company / sector context and spot price
- the at-the-money strike for the expiry nearest `TARGET_DTE` days out
- call & put bids, expressed as % of strike and annualized
- at-the-money implied volatility and open interest (contract liquidity)
- the analyst target range and implied upside
- (optional) mean institutional cost from Fintel's top-N 13F holders

Annualized premium at or above `TARGET_ANN` is highlighted green.

### Sources

- **yfinance** — everything except institutional cost
- **Fintel** — institutional cost (optional; set the `FINTEL_` secret/env var)

### Usage

```bash
pip install -r requirements.txt
python option_write_watchlist.py
```

The script also runs as a Google Colab cell — paste its contents into a cell
(prefixed with `!pip install yfinance openpyxl requests -q`). In Colab it reads
the `FINTEL_` key from the secret store and auto-downloads the workbook; run
locally it reads `FINTEL_` from the environment and writes
`Option_Write_Watchlist.xlsx` to the working directory.

Run during US market hours for live bids; outside of them it falls back to the
last traded price.

### Configuration

Tunable constants live at the top of `option_write_watchlist.py`
(`TARGET_DTE`, `TARGET_ANN`, `INST_TOP_N`, `MAX_WORKERS`, `TICKERS`, …). The
output sheet is driven entirely by the `COLUMNS` schema, so adding or
reordering columns only requires editing that one list.
