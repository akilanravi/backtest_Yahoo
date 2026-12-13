# Yahoo Finance Paper Trading & 60-Day Backtest Engine (Trend-Day Filtered v2)

Zero-cost, zero-token paper trading & 60-day historical backtest engine covering **all 221 NSE F&O stocks + 3 indices** powered by **Yahoo Finance (`yfinance`)**, **Black-Scholes Option Pricing (`ITM 0.70Δ`, `ATM 0.50Δ`, `OTM 0.30Δ`)**, and **NSE Indian Options Brokerage/Tax Calculation**, automated via **GitHub Actions** with **Telegram alerts** and **daily styled Excel reports**.

## Key Features
1. **Exact Strategy Match (`RETEST`, `SMC OB`, `FLIP50`):**
   - Evaluates Supertrend `(10, 2.0)` 50% candle retest, SMC BOS/CHoCH + Order Blocks, and `FLIP50` early-trend setups with `CHOP < 50`, 15-minute HTF alignment, Daily CPR boundary (`CE > TC` / `PE < BC`), and `ADX(14) >= 22`.
2. **Symbol-Calibrated Targets & Strike Selection:**
   - **Tier 1 (`0.45%` Spot Target → `ATM 0.50Δ`):** Indices (`^NSEI`, `^NSEBANK`, `NIFTY_FIN_SERVICE.NS`) & defensive large-caps.
   - **Tier 2 (`0.55%` Spot Target → `ATM 0.50Δ`):** Moderate-beta large-caps (`RELIANCE`, `TCS`, `SBIN`, `M&M`, etc.).
   - **Tier 3 (`0.70%` Spot Target → `ITM 0.70Δ` / `ATM`):** Standard F&O movers (`RECLTD`, `HAL`, `CANBK`, `BANKBARODA`, etc.).
   - **Tier 4 (`0.85%` Spot Target → `ITM 0.70Δ` / `ATM`):** High-beta movers (`ANGELONE`, `MCX`, `BSE`, `MAZDOCK`, `RVNL`, etc.).
3. **Realistic Option Premium + Indian Statutory Charges (`₹20,000` Capital/Trade):**
   - Computes **ITM (`0.70Δ`)**, **ATM (`0.50Δ`)**, and **OTM (`0.30Δ`)** option entry/exit premiums using live Black-Scholes with historical annualized volatility ($\sigma$), time-decay ($	heta$), and round-trip charges:
     - **Brokerage:** `₹20` Buy + `₹20` Sell = `₹40` flat
     - **STT:** `0.10%` on Sell side premium
     - **NSE Exchange Txn Charges:** `0.03503%` on turnover
     - **SEBI Turnover Fee:** `₹10 / crore` (`0.0001%`)
     - **Stamp Duty:** `0.003%` on Buy side
     - **GST:** `18%` on `(Brokerage + Exchange Txn + SEBI Fee)`
4. **Daily Excel Reports (`reports/Paper_PnL_YYYY-MM-DD.xlsx` & `reports/Backtest_60D_Report.xlsx`):**
   - Multi-sheet styled Excel workbooks with **Executive Summary**, **ITM vs ATM vs OTM Comparison**, **Symbol-Wise Breakdown**, and **Full Trade Log with Brokerage & Net P&L**.

## GitHub Secrets (Optional for Telegram Alerts)
- `TG_BOT_TOKEN`
- `TG_CHAT_ID`
*(No DhanHQ token or paid subscription required — Yahoo Finance fetches `.NS` data automatically!)*
