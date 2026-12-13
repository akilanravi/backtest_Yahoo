import os
import json
import math
import time
import pytz
import requests
import numpy as np
import pandas as pd
import yfinance as yf
from scipy.stats import norm
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# 1. CONFIGURATION & ENVIRONMENT
# ==========================================
TG_BOT_TOKEN       = os.environ.get("TG_BOT_TOKEN", "")
TG_CHAT_ID         = os.environ.get("TG_CHAT_ID", "")
RUN_MODE           = os.environ.get("RUN_MODE", "live").strip().lower()  # "live", "backtest60d", "test"

IST                = pytz.timezone("Asia/Kolkata")
STATE_FILE         = Path("paper_state.json")
REPORTS_DIR        = Path("reports")
REPORTS_DIR.mkdir(exist_ok=True)

CAPITAL_PER_TRADE  = 20000.0   # Rs 20,000 per option slot (5 slots from Rs 1,00,000)
MAX_TRADES_PER_DAY = 2
LAST_ENTRY_HOUR    = 14
LAST_ENTRY_MIN     = 15
EOD_HOUR, EOD_MIN  = 15, 15

# Strategy Parameters (Matches Master Strategy v2)
ST_PERIOD          = 10
ST_FACTOR          = 2.0
C1_MIN_ATR         = 0.8
C1_BODY_RATIO      = 0.55
USE_CHOP_IDX       = True
CHOP_LEN           = 14
CHOP_MAX           = 50.0
USE_ST_COOL        = True
ST_MIN_BARS        = 6
USE_HTF            = True
USE_CPR_WIDTH      = True
MAX_CPR_PCT        = 0.35
MIN_VWAP_DIST      = 0.12
USE_ADX            = True
ADX_LEN            = 14
ADX_MIN            = 22.0
ADX_RISING         = True
USE_VOL            = True
VOL_MULT           = 1.1
USE_CPR            = True
USE_FLIP_50        = True
FLIP_MIN_BARS      = 1
FLIP_MAX_BARS      = 6
FLIP_TOUCH_TOL     = 0.15
SWING_LEN          = 5
BOX_EXTEND         = 35
ATR_SL_MULT        = 0.5

# Post-Target Trailing Parameters
TRAIL_AFTER_TGT    = True
POST_TGT_LOCK_FRAC = 0.50
POST_TGT_MUL       = 1.0
PRE_TGT_TRAIL      = True
ATR_TRAIL_MUL      = 1.2
TRAIL_ACT_PCT      = 0.30

# ==========================================
# 2. SYMBOL UNIVERSE & VOLATILITY TIERS
# ==========================================
# Map clean display symbols -> Yahoo Finance tickers
INDEX_YF_MAP = {
    "NIFTY": "^NSEI",
    "BANKNIFTY": "^NSEBANK",
    "FINNIFTY": "NIFTY_FIN_SERVICE.NS",
}

TIER_1_SYMS = {
    "NIFTY", "BANKNIFTY", "FINNIFTY",
    "HDFCBANK", "ICICIBANK", "KOTAKBANK", "INFY", "HCLTECH",
    "WIPRO", "ITC", "HINDUNILVR", "BHARTIARTL", "LT",
    "ASIANPAINT", "NTPC", "POWERGRID", "IOC", "NESTLEIND",
    "BRITANNIA", "CIPLA", "DRREDDY", "GRASIM", "MARICO",
    "COLPAL", "DABUR", "SBILIFE", "ICICIGI", "TATACONSUM",
    "TORNTPHARM", "ULTRACEMCO", "PETRONET"
}

TIER_2_SYMS = {
    "RELIANCE", "TCS", "SBIN", "M&M", "MARUTI",
    "BAJAJ-AUTO", "BAJAJFINSV", "TITAN", "TECHM", "JSWSTEEL",
    "TATAPOWER", "BEL", "GAIL", "ONGC", "BPCL",
    "LUPIN", "DIVISLAB", "INDUSINDBK", "HEROMOTOCO", "TVSMOTOR",
    "UPL", "ZYDUSLIFE", "SUNPHARMA", "ABB", "ALKEM",
    "ASHOKLEY", "CUMMINSIND", "DMART", "HAVELLS", "HDFCAMC",
    "HDFCLIFE", "HINDZINC", "ICICILIFE", "INDHOTEL", "IRFC",
    "LICI", "LTM", "MUTHOOTFIN", "NHPC", "OFSS",
    "PAGEIND", "PIDILITIND", "SHREECEM", "SOLARINDS", "360ONE"
}

TIER_4_SYMS = {
    "ANGELONE", "MCX", "BSE", "MAZDOCK", "COCHINSHIP",
    "BDL", "RVNL", "KPITTECH", "TATAELXSI", "KAYNES",
    "POLICYBZR", "PAYTM", "JSWENERGY", "RBLBANK", "IDFCFIRSTB",
    "APLAPOLLO", "BANKINDIA", "BHARATFORG", "CGPOWER", "DATAPATTNS",
    "DELHIVERY", "FORTIS", "GLENMARK", "GMRAIRPORT", "HINDPETRO",
    "IDEA", "INDIANB", "INOXWIND", "KEI", "KFINTECH",
    "LODHA", "MAHABANK", "MAXHEALTH", "MPHASIS", "NBCC",
    "PIIND", "PNBHOUSING", "SUZLON", "TIINDIA", "YESBANK"
}

# Watchlist: All 221 NSE F&O Stocks + 3 Indices
WATCHLIST = [
    "NIFTY", "BANKNIFTY", "FINNIFTY", "RECLTD", "BANDHANBNK", "BANKBARODA", "CANBK", "MCX", "HAL", "TMPV",
    "UNIONBANK", "MOTHERSON", "PAYTM", "PFC", "JIOFIN", "TITAN", "ANGELONE", "RELIANCE", "UPL", "POLICYBZR",
    "INDUSINDBK", "BAJAJ-AUTO", "VBL", "JINDALSTEL", "TATAPOWER", "HDFCAMC", "SWIGGY", "M&M", "BIOCON", "PREMIERENE",
    "HEROMOTOCO", "SRF", "BHARTIARTL", "APOLLOHOSP", "LTF", "CDSL", "SBIN", "SONACOMS", "360ONE", "ABB",
    "ABCAPITAL", "ACUTAAS", "ADANIENSOL", "ADANIENT", "ADANIGREEN", "ADANIPORTS", "ADANIPOWER", "ALKEM", "AMBER", "AMBUJACEM",
    "ANANDRATHI", "APARINDS", "APLAPOLLO", "ASHOKLEY", "ASIANPAINT", "ASTRAL", "ATHERENERG", "AUBANK", "AUROPHARMA", "AXISBANK",
    "BAJAJFINSV", "BAJFINANCE", "BANKINDIA", "BDL", "BEL", "BHARATFORG", "BHEL", "BLUESTARCO", "BOSCHLTD", "BPCL",
    "BRITANNIA", "BSE", "CAMS", "CGPOWER", "CHOLAFIN", "CIPLA", "COALINDIA", "COCHINSHIP", "COFORGE", "COLPAL",
    "CONCOR", "COROMANDEL", "CROMPTON", "CUB", "CUMMINSIND", "DABUR", "DATAPATTNS", "DELHIVERY", "DIVISLAB", "DIXON",
    "DLF", "DMART", "DRREDDY", "EICHERMOT", "ENRIN", "ETERNAL", "FEDERALBNK", "FORCEMOT", "FORTIS", "GAIL",
    "GLENMARK", "GMRAIRPORT", "GODFRYPHLP", "GODREJCP", "GODREJPROP", "GRASIM", "GVT&D", "HAVELLS", "HCLTECH", "HDFCBANK",
    "HDFCLIFE", "HINDALCO", "HINDPETRO", "HINDUNILVR", "HINDZINC", "HYUNDAI", "ICICIBANK", "ICICIGI", "ICICILIFE", "IDEA",
    "IDFCFIRSTB", "INDHOTEL", "INDIANB", "INDIGO", "INDUSTOWER", "INFY", "INOXWIND", "IOC", "IRFC", "ITC",
    "JSWENERGY", "JSWSTEEL", "JUBLFOOD", "KALYANKJIL", "KARURVYSYA", "KAYNES", "KEI", "KFINTECH", "KOTAKBANK", "KPITTECH",
    "LAURUSLABS", "LICHSGFIN", "LICI", "LODHA", "LT", "LTM", "LUPIN", "MAHABANK", "MANAPPURAM", "MANKIND",
    "MARICO", "MARUTI", "MAXHEALTH", "MAZDOCK", "MFSL", "MOTILALOFS", "MPHASIS", "MUTHOOTFIN", "NAM-INDIA", "NATIONALUM",
    "NAUKRI", "NAVINFLUOR", "NBCC", "NESTLEIND", "NHPC", "NMDC", "NTPC", "NYKAA", "OBEROIRLTY", "OFSS",
    "OIL", "ONGC", "PAGEIND", "PATANJALI", "PERSISTENT", "PETRONET", "PGEL", "PHOENIXLTD", "PIDILITIND", "PIIND",
    "PNB", "PNBHOUSING", "POLYCAB", "POWERGRID", "POWERINDIA", "PRESTIGE", "RADICO", "RBLBANK", "RVNL", "SAGILITY",
    "SAIL", "SBICARD", "SBILIFE", "SHREECEM", "SHRIRAMFIN", "SIEMENS", "SOLARINDS", "SUNPHARMA", "SUPREMEIND", "SUZLON",
    "SYRMA", "TATACONSUM", "TATAELXSI", "TATASTEEL", "TCS", "TECHM", "TIINDIA", "TORNTPHARM", "TRENT", "TVSMOTOR",
    "UJJIVANSFB", "ULTRACEMCO", "UNITDSPR", "UNOMINDA", "VEDL", "VMM", "VOLTAS", "WAAREEENER", "WIPRO", "YESBANK",
    "ZYDUSLIFE",
]


def to_yf_ticker(sym: str) -> str:
    if sym in INDEX_YF_MAP:
        return INDEX_YF_MAP[sym]
    return f"{sym}.NS"


def get_symbol_tier_info(sym: str) -> tuple:
    t = sym.upper().strip()
    if t in TIER_1_SYMS:
        return "Tier 1 (0.45%)", 0.45, "ATM"
    elif t in TIER_2_SYMS:
        return "Tier 2 (0.55%)", 0.55, "ATM"
    elif t in TIER_4_SYMS:
        return "Tier 4 (0.85%)", 0.85, "ITM"
    else:
        return "Tier 3 (0.70%)", 0.70, "ITM"


# ==========================================
# 3. BLACK-SCHOLES OPTION PRICING & INDIAN BROKERAGE ENGINE
# ==========================================
def bs_option_price(spot: float, strike: float, dte_days: float, iv: float, side: str, r: float = 0.07) -> float:
    """Computes realistic European option premium (CE or PE) using Black-Scholes."""
    T = max(dte_days / 365.0, 1.0 / (365.0 * 24.0))
    sigma = max(iv, 0.12)
    d1 = (math.log(spot / strike) + (r + 0.5 * sigma ** 2) * T) / (sigma * math.sqrt(T))
    d2 = d1 - sigma * math.sqrt(T)
    if side == "CE":
        price = spot * norm.cdf(d1) - strike * math.exp(-r * T) * norm.cdf(d2)
    else:
        price = strike * math.exp(-r * T) * norm.cdf(-d2) - spot * norm.cdf(-d1)
    return max(price, 0.50)


def get_strike_for_delta(spot: float, dte_days: float, iv: float, side: str, target_delta: float) -> float:
    """Finds the exact strike corresponding to ITM (0.70), ATM (0.50), or OTM (0.30) delta."""
    T = max(dte_days / 365.0, 1.0 / (365.0 * 24.0))
    sigma = max(iv, 0.12)
    r = 0.07
    if side == "CE":
        # N(d1) = target_delta -> d1 = norm.ppf(target_delta)
        d1 = norm.ppf(target_delta)
    else:
        # N(d1) - 1 = -target_delta -> N(d1) = 1 - target_delta
        d1 = norm.ppf(1.0 - target_delta)
    strike = spot * math.exp(-d1 * sigma * math.sqrt(T) + (r + 0.5 * sigma ** 2) * T)
    # Round strike to realistic NSE step (~0.5% of spot)
    step = max(1.0, round(spot * 0.005))
    return round(strike / step) * step


def calc_indian_option_charges(buy_val: float, sell_val: float) -> dict:
    """
    Exact NSE Options statutory charges & flat Rs 20/order brokerage:
    - Brokerage: Rs 20 buy + Rs 20 sell = Rs 40
    - STT: 0.10% on Sell value (NSE F&O options rate)
    - Exchange Txn Charges: 0.03503% on total turnover (Buy + Sell)
    - SEBI Turnover Charges: 0.0001% (Rs 10/crore) on total turnover
    - Stamp Duty: 0.003% on Buy value
    - GST: 18% on (Brokerage + Exchange Txn + SEBI Charges)
    """
    brokerage = 40.0
    turnover  = buy_val + sell_val
    stt       = round(sell_val * 0.001, 2)
    exch_txn  = round(turnover * 0.0003503, 2)
    sebi_fee  = round(turnover * 0.000001, 2)
    stamp     = round(buy_val * 0.00003, 2)
    gst       = round((brokerage + exch_txn + sebi_fee) * 0.18, 2)
    total_tax_brok = round(brokerage + stt + exch_txn + sebi_fee + stamp + gst, 2)
    return {
        "brokerage": brokerage,
        "stt": stt,
        "exch_txn": exch_txn,
        "sebi_fee": sebi_fee,
        "stamp": stamp,
        "gst": gst,
        "total_charges": total_tax_brok,
    }


def simulate_option_trade_legs(spot_entry: float, spot_exit: float, hold_mins: float, iv: float, side: str, capital: float = CAPITAL_PER_TRADE) -> dict:
    """Calculates full ITM (0.70), ATM (0.50), and OTM (0.30) option P&L with exact Indian charges."""
    # Assume average 4.5 DTE (weekly/monthly blend) at entry, decaying by hold_mins
    dte_entry = 4.5
    dte_exit  = max(dte_entry - (hold_mins / (60.0 * 24.0)), 0.1)

    results = {}
    for label, delta in [("ITM", 0.70), ("ATM", 0.50), ("OTM", 0.30)]:
        strike   = get_strike_for_delta(spot_entry, dte_entry, iv, side, delta)
        opt_ent  = bs_option_price(spot_entry, strike, dte_entry, iv, side)
        opt_ext  = bs_option_price(spot_exit,  strike, dte_exit,  iv, side)
        qty      = max(1, int(capital // opt_ent))
        buy_val  = round(qty * opt_ent, 2)
        sell_val = round(qty * opt_ext, 2)
        gross_pnl = round(sell_val - buy_val, 2)
        charges   = calc_indian_option_charges(buy_val, sell_val)
        net_pnl   = round(gross_pnl - charges["total_charges"], 2)
        net_pct   = round((net_pnl / max(buy_val, 1.0)) * 100.0, 2)
        results[label] = {
            "strike": strike,
            "opt_entry": round(opt_ent, 2),
            "opt_exit": round(opt_ext, 2),
            "qty": qty,
            "buy_val": buy_val,
            "sell_val": sell_val,
            "gross_pnl": gross_pnl,
            "charges": charges["total_charges"],
            "brokerage": charges["brokerage"],
            "taxes": round(charges["total_charges"] - charges["brokerage"], 2),
            "net_pnl": net_pnl,
            "net_pct": net_pct,
        }
    return results


# ==========================================
# 4. INDICATOR ENGINE (MATCHES PINE V2)
# ==========================================
def wilder_rma(series: pd.Series, length: int) -> pd.Series:
    return series.ewm(alpha=1.0 / length, min_periods=length, adjust=False).mean()


def calc_supertrend(high: pd.Series, low: pd.Series, close: pd.Series, period: int, factor: float):
    prev_close = close.shift(1)
    tr = pd.concat([high - low, (high - prev_close).abs(), (low - prev_close).abs()], axis=1).max(axis=1)
    atr = wilder_rma(tr, period)
    hl2 = (high + low) / 2.0
    upper_band = (hl2 + factor * atr).to_numpy().copy()
    lower_band = (hl2 - factor * atr).to_numpy().copy()
    close_arr  = close.to_numpy()
    atr_arr    = atr.to_numpy()

    n = len(close)
    st_val = np.full(n, np.nan)
    st_dir = np.ones(n, dtype=int)

    for i in range(1, n):
        if np.isnan(atr_arr[i]):
            continue
        if np.isnan(atr_arr[i - 1]):
            st_dir[i] = -1
            st_val[i] = lower_band[i]
            continue

        if not (lower_band[i] > lower_band[i - 1] or close_arr[i - 1] < lower_band[i - 1]):
            lower_band[i] = lower_band[i - 1]
        if not (upper_band[i] < upper_band[i - 1] or close_arr[i - 1] > upper_band[i - 1]):
            upper_band[i] = upper_band[i - 1]

        if st_dir[i - 1] == -1:
            if close_arr[i] < lower_band[i]:
                st_dir[i], st_val[i] = 1, upper_band[i]
            else:
                st_dir[i], st_val[i] = -1, lower_band[i]
        else:
            if close_arr[i] > upper_band[i]:
                st_dir[i], st_val[i] = -1, lower_band[i]
            else:
                st_dir[i], st_val[i] = 1, upper_band[i]

    return st_val, st_dir


def calc_adx(high: pd.Series, low: pd.Series, close: pd.Series, length: int):
    prev_high, prev_low, prev_close = high.shift(1), low.shift(1), close.shift(1)
    tr = pd.concat([high - low, (high - prev_close).abs(), (low - prev_close).abs()], axis=1).max(axis=1)
    up_move, down_move = high - prev_high, prev_low - low

    plus_dm  = pd.Series(np.where((up_move > down_move) & (up_move > 0), up_move, 0.0), index=high.index)
    minus_dm = pd.Series(np.where((down_move > up_move) & (down_move > 0), down_move, 0.0), index=high.index)

    tr_rma   = wilder_rma(tr, length)
    di_plus  = 100.0 * wilder_rma(plus_dm, length) / tr_rma.replace(0, np.nan)
    di_minus = 100.0 * wilder_rma(minus_dm, length) / tr_rma.replace(0, np.nan)
    dx       = 100.0 * (di_plus - di_minus).abs() / (di_plus + di_minus).replace(0, np.nan)
    adx      = wilder_rma(dx, length)
    return di_plus, di_minus, adx


def prepare_symbol_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy().sort_values("datetime").reset_index(drop=True)
    df["date"] = df["datetime"].dt.date

    # Daily CPR from previous trading day
    daily = df.groupby("date").agg(d_high=("high", "max"), d_low=("low", "min"), d_close=("close", "last")).reset_index()
    daily["prev_h"] = daily["d_high"].shift(1)
    daily["prev_l"] = daily["d_low"].shift(1)
    daily["prev_c"] = daily["d_close"].shift(1)
    daily["pivot"]  = (daily["prev_h"] + daily["prev_l"] + daily["prev_c"]) / 3.0
    daily["bc"]     = (daily["prev_h"] + daily["prev_l"]) / 2.0
    daily["tc"]     = (daily["pivot"] - daily["bc"]) + daily["pivot"]
    daily["cpr_top"] = daily[["tc", "bc"]].max(axis=1)
    daily["cpr_bot"] = daily[["tc", "bc"]].min(axis=1)
    df = df.merge(daily[["date", "cpr_top", "cpr_bot"]], on="date", how="left")

    # 5m Indicators
    prev_close = df["close"].shift(1)
    tr1 = pd.concat([df["high"] - df["low"], (df["high"] - prev_close).abs(), (df["low"] - prev_close).abs()], axis=1).max(axis=1)
    df["atr1"] = tr1
    df["atr"]  = wilder_rma(tr1, 14)
    df["di_plus"], df["di_minus"], df["adx"] = calc_adx(df["high"], df["low"], df["close"], ADX_LEN)
    df["st_val"], df["st_dir"] = calc_supertrend(df["high"], df["low"], df["close"], ST_PERIOD, ST_FACTOR)

    # Annualized Realized Volatility (for Black-Scholes IV proxy)
    log_ret = np.log(df["close"] / df["close"].shift(1))
    df["iv"] = (log_ret.rolling(75).std() * np.sqrt(75 * 252)).fillna(0.24).clip(0.14, 0.75)

    has_vol = df["volume"].sum() > 0
    df["has_vol"] = has_vol
    if has_vol:
        df["vol_sma"] = df["volume"].rolling(20).mean()
        hlc3 = (df["high"] + df["low"] + df["close"]) / 3.0
        df["vwap"] = (hlc3 * df["volume"]).groupby(df["date"]).cumsum() / df["volume"].groupby(df["date"]).cumsum().replace(0, np.nan)
    else:
        df["vol_sma"] = np.nan
        hlc3 = (df["high"] + df["low"] + df["close"]) / 3.0
        df["vwap"] = hlc3.groupby(df["date"]).expanding().mean().reset_index(level=0, drop=True)

    # CHOP
    atr_sum = df["atr1"].rolling(CHOP_LEN).sum()
    hl_span = (df["high"].rolling(CHOP_LEN).max() - df["low"].rolling(CHOP_LEN).min()).clip(lower=0.0001)
    df["chop"] = 100.0 * np.log10(atr_sum / hl_span) / np.log10(CHOP_LEN)

    # Bars since ST flip
    st_flip = df["st_dir"].diff().fillna(0) != 0
    df["bars_since_flip"] = df.groupby(st_flip.cumsum()).cumcount()

    # 15m HTF Confirmed Alignment
    df_15 = (
        df.set_index("datetime")
        .resample("15min", origin="start_day", offset="15min")
        .agg({"open": "first", "high": "max", "low": "min", "close": "last"})
        .dropna()
    )
    if len(df_15) >= 20:
        _, htf_st_dir = calc_supertrend(df_15["high"], df_15["low"], df_15["close"], ST_PERIOD, ST_FACTOR)
        df_15["conf_st_dir"] = pd.Series(htf_st_dir, index=df_15.index).shift(1)
        df_15["conf_ema"]    = df_15["close"].ewm(span=20, adjust=False).mean().shift(1)
        df_15["conf_close"]  = df_15["close"].shift(1)
        df = pd.merge_asof(df, df_15[["conf_st_dir", "conf_ema", "conf_close"]].reset_index(), on="datetime", direction="backward")
    else:
        df["conf_st_dir"], df["conf_ema"], df["conf_close"] = np.nan, np.nan, np.nan

    return df


# ==========================================
# 5. FULL 60-DAY & SINGLE-BAR SIGNAL + EXIT SIMULATOR
# ==========================================
def run_symbol_simulation(sym: str, df_raw: pd.DataFrame, target_date=None) -> list:
    """
    Runs exact bar-by-bar simulation across df_raw (up to 60 days of 5m bars).
    If target_date is specified, returns closed trades for that date only.
    """
    df = prepare_symbol_df(df_raw)
    if len(df) < 40:
        return []

    tier_name, tgt_pct, rec_strike = get_symbol_tier_info(sym)

    # Precompute SMC swing pivots & order blocks across the dataframe
    n = len(df)
    highs  = df["high"].to_numpy()
    lows   = df["low"].to_numpy()
    opens  = df["open"].to_numpy()
    closes = df["close"].to_numpy()
    vols   = df["volume"].to_numpy()
    atrs   = df["atr"].to_numpy()
    st_v   = df["st_val"].to_numpy()
    st_d   = df["st_dir"].to_numpy()
    adxs   = df["adx"].to_numpy()
    dip    = df["di_plus"].to_numpy()
    dim    = df["di_minus"].to_numpy()
    vwaps  = df["vwap"].to_numpy()
    chops  = df["chop"].to_numpy()
    bsf    = df["bars_since_flip"].to_numpy()
    vsma   = df["vol_sma"].to_numpy()
    cpr_t  = df["cpr_top"].to_numpy()
    cpr_b  = df["cpr_bot"].to_numpy()
    htf_d  = df["conf_st_dir"].to_numpy()
    htf_e  = df["conf_ema"].to_numpy()
    htf_c  = df["conf_close"].to_numpy()
    ivs    = df["iv"].to_numpy()
    dts    = df["datetime"].tolist()
    dates  = df["date"].tolist()
    has_vol = bool(df["has_vol"].iloc[0])

    # State variables matching Pine Script v2
    last_sh, sh_broken = np.nan, False
    last_sl, sl_broken = np.nan, False
    bull_ob_top, bull_ob_bot, bull_ob_exp, bull_ob_used = np.nan, np.nan, -1, True
    bear_ob_top, bear_ob_bot, bear_ob_exp, bear_ob_used = np.nan, np.nan, -1, True

    flip_mid_up, flip_bar_up, flip_up_broke, flip_up_used = np.nan, -1, False, False
    flip_mid_dn, flip_bar_dn, flip_dn_broke, flip_dn_used = np.nan, -1, False, False

    trade_state = 0
    entry_px, sl_px, tp_px = np.nan, np.nan, np.nan
    tp_reached, is_trailing, peak_px = False, False, np.nan
    entry_dt, entry_iv, entry_setup, entry_side = None, 0.24, "", ""
    daily_trades = 0
    cur_day = None

    completed_trades = []

    for i in range(25, n):
        dt = dts[i]
        d  = dates[i]
        if cur_day != d:
            # Force close any stray overnight state
            trade_state = 0
            daily_trades = 0
            cur_day = d

        # Update Swing Pivots (confirmed at i - SWING_LEN)
        piv_idx = i - SWING_LEN
        if piv_idx >= SWING_LEN:
            win_h = highs[piv_idx - SWING_LEN : piv_idx + SWING_LEN + 1]
            win_l = lows[piv_idx - SWING_LEN : piv_idx + SWING_LEN + 1]
            if highs[piv_idx] == np.max(win_h):
                last_sh, sh_broken = highs[piv_idx], False
            if lows[piv_idx] == np.min(win_l):
                last_sl, sl_broken = lows[piv_idx], False

        # Invalidate Order Blocks if closed through far side
        if not bull_ob_used and not np.isnan(bull_ob_bot) and closes[i] < bull_ob_bot:
            bull_ob_used = True
        if not bear_ob_used and not np.isnan(bear_ob_top) and closes[i] > bear_ob_top:
            bear_ob_used = True

        # Detect BOS / CHoCH & record Order Block
        if not np.isnan(last_sh) and not sh_broken and closes[i] > last_sh and closes[i - 1] <= last_sh:
            sh_broken = True
            for k in range(1, 11):
                if i - k >= 0 and closes[i - k] < opens[i - k]:
                    bull_ob_top, bull_ob_bot, bull_ob_exp, bull_ob_used = highs[i - k], lows[i - k], i + BOX_EXTEND, False
                    break

        if not np.isnan(last_sl) and not sl_broken and closes[i] < last_sl and closes[i - 1] >= last_sl:
            sl_broken = True
            for k in range(1, 11):
                if i - k >= 0 and closes[i - k] > opens[i - k]:
                    bear_ob_top, bear_ob_bot, bear_ob_exp, bear_ob_used = highs[i - k], lows[i - k], i + BOX_EXTEND, False
                    break

        # Track Supertrend Flip candles
        if st_d[i] == -1 and st_d[i - 1] == 1:
            flip_mid_up, flip_bar_up, flip_up_broke, flip_up_used = (highs[i] + lows[i]) / 2.0, i, False, False
        elif not np.isnan(flip_mid_up) and closes[i] < flip_mid_up:
            flip_up_broke = True

        if st_d[i] == 1 and st_d[i - 1] == -1:
            flip_mid_dn, flip_bar_dn, flip_dn_broke, flip_dn_used = (highs[i] + lows[i]) / 2.0, i, False, False
        elif not np.isnan(flip_mid_dn) and closes[i] > flip_mid_dn:
            flip_dn_broke = True

        hr, mn = dt.hour, dt.minute
        mins_day = hr * 60 + mn
        in_entry_time = (565 <= mins_day <= (LAST_ENTRY_HOUR * 60 + LAST_ENTRY_MIN))
        is_eod_bar    = (hr == EOD_HOUR and mn >= EOD_MIN) or (hr > EOD_HOUR)

        # ------------------------------------------
        # A. CHECK NEW ENTRY AT BAR i (USING CLOSED i-1 & i-2)
        # ------------------------------------------
        if trade_state == 0 and in_entry_time and daily_trades < MAX_TRADES_PER_DAY and not is_eod_bar:
            if not np.isnan(atrs[i - 1]) and not np.isnan(cpr_t[i - 1]) and not np.isnan(st_v[i - 1]):
                cpr_w_pct = ((cpr_t[i - 1] - cpr_b[i - 1]) / closes[i - 1]) * 100.0
                vwap_d_pct = (abs(closes[i - 1] - vwaps[i - 1]) / closes[i - 1]) * 100.0

                chop_ok = (not USE_CHOP_IDX) or (chops[i - 1] < CHOP_MAX)
                cool_ok = (not USE_ST_COOL) or (bsf[i - 1] >= ST_MIN_BARS)
                cprw_ok = (not USE_CPR_WIDTH) or (cpr_w_pct <= MAX_CPR_PCT)
                vwpd_ok = vwap_d_pct >= MIN_VWAP_DIST

                is_choppy_mkt  = not (chop_ok and cool_ok and cprw_ok and vwpd_ok)
                is_choppy_flip = not (cprw_ok and vwpd_ok)

                htf_bull = (not USE_HTF) or (np.isnan(htf_d[i - 1])) or ((htf_d[i - 1] == -1) and (htf_c[i - 1] > htf_e[i - 1]))
                htf_bear = (not USE_HTF) or (np.isnan(htf_d[i - 1])) or ((htf_d[i - 1] == 1)  and (htf_c[i - 1] < htf_e[i - 1]))

                vol_ok   = (not USE_VOL) or (not has_vol) or (np.isnan(vsma[i - 2])) or (vols[i - 2] >= vsma[i - 2] * VOL_MULT)
                adx_base = (adxs[i - 1] >= ADX_MIN) and (not ADX_RISING or adxs[i - 1] > adxs[i - 2])
                adx_ce   = (not USE_ADX) or (adx_base and dip[i - 1] > dim[i - 1])
                adx_pe   = (not USE_ADX) or (adx_base and dim[i - 1] > dip[i - 1])

                cpr_ce   = (not USE_CPR) or (closes[i - 1] > cpr_t[i - 1])
                cpr_pe   = (not USE_CPR) or (closes[i - 1] < cpr_b[i - 1])
                vwap_ce  = closes[i - 1] > vwaps[i - 1]
                vwap_pe  = closes[i - 1] < vwaps[i - 1]

                # 1. RETEST
                c1_rng  = highs[i - 2] - lows[i - 2]
                c1_body = abs(closes[i - 2] - opens[i - 2])
                c1_mid  = (highs[i - 2] + lows[i - 2]) / 2.0

                imp_ce  = (closes[i - 2] > opens[i - 2]) and (closes[i - 2] > st_v[i - 2]) and (c1_body >= atrs[i - 2] * C1_MIN_ATR) and (c1_body >= c1_rng * C1_BODY_RATIO) and vol_ok
                imp_pe  = (closes[i - 2] < opens[i - 2]) and (closes[i - 2] < st_v[i - 2]) and (c1_body >= atrs[i - 2] * C1_MIN_ATR) and (c1_body >= c1_rng * C1_BODY_RATIO) and vol_ok

                ret_ce  = imp_ce and (closes[i - 1] >= c1_mid) and (lows[i - 1] >= lows[i - 2]) and (st_d[i - 1] == -1) and cpr_ce and vwap_ce and adx_ce and (not is_choppy_mkt) and htf_bull
                ret_pe  = imp_pe and (closes[i - 1] <= c1_mid) and (highs[i - 1] <= highs[i - 2]) and (st_d[i - 1] == 1)  and cpr_pe and vwap_pe and adx_pe and (not is_choppy_mkt) and htf_bear

                # 2. SMC OB (confirmed on i-1 close)
                ob_ce   = (not bull_ob_used) and (not np.isnan(bull_ob_top)) and ((i - 1) <= bull_ob_exp) and (lows[i - 1] <= bull_ob_top) and (closes[i - 1] > bull_ob_bot) and (closes[i - 1] > opens[i - 1]) and (st_d[i - 1] == -1) and vwap_ce and adx_ce and cpr_ce and (not is_choppy_mkt) and htf_bull
                ob_pe   = (not bear_ob_used) and (not np.isnan(bear_ob_top)) and ((i - 1) <= bear_ob_exp) and (highs[i - 1] >= bear_ob_bot) and (closes[i - 1] < bear_ob_top) and (closes[i - 1] < opens[i - 1]) and (st_d[i - 1] == 1)  and vwap_pe and adx_pe and cpr_pe and (not is_choppy_mkt) and htf_bear

                # 3. FLIP50
                age_up  = (i - 1) - flip_bar_up
                age_dn  = (i - 1) - flip_bar_dn
                flp_ce  = USE_FLIP_50 and (not flip_up_used) and (not flip_up_broke) and (FLIP_MIN_BARS <= age_up <= FLIP_MAX_BARS) and (st_d[i - 1] == -1) and (lows[i - 1] <= flip_mid_up + atrs[i - 1] * FLIP_TOUCH_TOL) and (closes[i - 1] > flip_mid_up) and (closes[i - 1] > opens[i - 1]) and cpr_ce and vwap_ce and (dip[i - 1] > dim[i - 1]) and (not is_choppy_flip) and htf_bull
                flp_pe  = USE_FLIP_50 and (not flip_dn_used) and (not flip_dn_broke) and (FLIP_MIN_BARS <= age_dn <= FLIP_MAX_BARS) and (st_d[i - 1] == 1)  and (highs[i - 1] >= flip_mid_dn - atrs[i - 1] * FLIP_TOUCH_TOL) and (closes[i - 1] < flip_mid_dn) and (closes[i - 1] < opens[i - 1]) and cpr_pe and vwap_pe and (dim[i - 1] > dip[i - 1]) and (not is_choppy_flip) and htf_bear

                if ret_ce or ob_ce or flp_ce:
                    trade_state = 1
                    entry_side  = "CE"
                    entry_setup = "RETEST" if ret_ce else ("SMC OB" if ob_ce else "FLIP50")
                    entry_px    = float(opens[i])
                    buf         = float(atrs[i - 1]) * ATR_SL_MULT
                    if entry_setup == "SMC OB":
                        bull_ob_used = True
                        sl_px = float(bull_ob_bot) - buf
                    else:
                        if entry_setup == "FLIP50":
                            flip_up_used = True
                        sl_px = min(float(lows[i - 1]), float(lows[i - 2])) - buf
                    if sl_px >= entry_px:
                        sl_px = entry_px - (float(atrs[i - 1]) * 0.75)
                    tp_px       = entry_px * (1.0 + tgt_pct / 100.0)
                    tp_reached  = False
                    is_trailing = False
                    peak_px     = entry_px
                    entry_dt    = dt
                    entry_iv    = float(ivs[i - 1])
                    daily_trades += 1

                elif ret_pe or ob_pe or flp_pe:
                    trade_state = -1
                    entry_side  = "PE"
                    entry_setup = "RETEST" if ret_pe else ("SMC OB" if ob_pe else "FLIP50")
                    entry_px    = float(opens[i])
                    buf         = float(atrs[i - 1]) * ATR_SL_MULT
                    if entry_setup == "SMC OB":
                        bear_ob_used = True
                        sl_px = float(bear_ob_top) + buf
                    else:
                        if entry_setup == "FLIP50":
                            flip_dn_used = True
                        sl_px = max(float(highs[i - 1]), float(highs[i - 2])) + buf
                    if sl_px <= entry_px:
                        sl_px = entry_px + (float(atrs[i - 1]) * 0.75)
                    tp_px       = entry_px * (1.0 - tgt_pct / 100.0)
                    tp_reached  = False
                    is_trailing = False
                    peak_px     = entry_px
                    entry_dt    = dt
                    entry_iv    = float(ivs[i - 1])
                    daily_trades += 1

        # ------------------------------------------
        # B. MANAGE ACTIVE TRADE EXITS & POST-TARGET TRAILING
        # ------------------------------------------
        if trade_state == 1:
            tp_hit = (not tp_reached) and (highs[i] >= tp_px)
            sl_hit = lows[i] <= sl_px
            exit_px, exit_reason = np.nan, ""

            if tp_hit and not sl_hit:
                if TRAIL_AFTER_TGT:
                    tp_reached  = True
                    is_trailing = True
                    peak_px     = float(highs[i])
                    lock_lvl    = entry_px + (tp_px - entry_px) * POST_TGT_LOCK_FRAC
                    sl_px       = max(sl_px, lock_lvl)
                else:
                    exit_px, exit_reason = tp_px, f"TARGET (+{tgt_pct}%)"
            elif sl_hit:
                exit_px = min(float(opens[i]), sl_px)
                exit_reason = "POST-TGT TRAIL EXIT" if tp_reached else ("ATR TRAIL EXIT" if is_trailing else "STOP LOSS")
            elif is_eod_bar:
                exit_px, exit_reason = float(closes[i]), "EOD SQUARE-OFF"

            if not np.isnan(exit_px):
                hold_mins = max((dt - entry_dt).total_seconds() / 60.0, 5.0)
                spot_pnl_pct = round(((exit_px - entry_px) / entry_px) * 100.0, 3)
                opt_legs = simulate_option_trade_legs(entry_px, exit_px, hold_mins, entry_iv, "CE")
                rec_leg  = opt_legs[rec_strike]
                if target_date is None or d == target_date:
                    completed_trades.append({
                        "Date": str(d),
                        "Symbol": sym,
                        "Tier": tier_name,
                        "Setup": entry_setup,
                        "Side": "CE",
                        "Rec_Strike": rec_strike,
                        "Entry_Time": entry_dt.strftime("%H:%M"),
                        "Exit_Time": dt.strftime("%H:%M"),
                        "Spot_Entry": round(entry_px, 2),
                        "Spot_Exit": round(exit_px, 2),
                        "Spot_PnL_%": spot_pnl_pct,
                        "Exit_Reason": exit_reason,
                        "IV_%": round(entry_iv * 100.0, 1),
                        # Recommended Strike Details
                        "Strike_Price": rec_leg["strike"],
                        "Opt_Entry": rec_leg["opt_entry"],
                        "Opt_Exit": rec_leg["opt_exit"],
                        "Qty": rec_leg["qty"],
                        "Capital_Used": rec_leg["buy_val"],
                        "Gross_PnL_Rs": rec_leg["gross_pnl"],
                        "Brokerage_Rs": rec_leg["brokerage"],
                        "Taxes_Charges_Rs": rec_leg["taxes"],
                        "Total_Cost_Rs": rec_leg["charges"],
                        "Net_PnL_Rs": rec_leg["net_pnl"],
                        "Net_ROI_%": rec_leg["net_pct"],
                        # Side-by-side comparison across ITM, ATM, OTM
                        "ITM_Net_PnL_Rs": opt_legs["ITM"]["net_pnl"],
                        "ATM_Net_PnL_Rs": opt_legs["ATM"]["net_pnl"],
                        "OTM_Net_PnL_Rs": opt_legs["OTM"]["net_pnl"],
                    })
                trade_state = 0
            else:
                # Ratchet trailing stop for next bar
                if tp_reached:
                    peak_px = max(peak_px, float(highs[i]))
                    sl_px = max(sl_px, peak_px - float(atrs[i]) * POST_TGT_MUL)
                elif PRE_TGT_TRAIL:
                    gain_pct = ((float(highs[i]) - entry_px) / entry_px) * 100.0
                    if gain_pct >= TRAIL_ACT_PCT:
                        is_trailing = True
                        sl_px = max(sl_px, float(closes[i]) - float(atrs[i]) * ATR_TRAIL_MUL)

        elif trade_state == -1:
            tp_hit = (not tp_reached) and (lows[i] <= tp_px)
            sl_hit = highs[i] >= sl_px
            exit_px, exit_reason = np.nan, ""

            if tp_hit and not sl_hit:
                if TRAIL_AFTER_TGT:
                    tp_reached  = True
                    is_trailing = True
                    peak_px     = float(lows[i])
                    lock_lvl    = entry_px - (entry_px - tp_px) * POST_TGT_LOCK_FRAC
                    sl_px       = min(sl_px, lock_lvl)
                else:
                    exit_px, exit_reason = tp_px, f"TARGET (-{tgt_pct}%)"
            elif sl_hit:
                exit_px = max(float(opens[i]), sl_px)
                exit_reason = "POST-TGT TRAIL EXIT" if tp_reached else ("ATR TRAIL EXIT" if is_trailing else "STOP LOSS")
            elif is_eod_bar:
                exit_px, exit_reason = float(closes[i]), "EOD SQUARE-OFF"

            if not np.isnan(exit_px):
                hold_mins = max((dt - entry_dt).total_seconds() / 60.0, 5.0)
                spot_pnl_pct = round(((entry_px - exit_px) / entry_px) * 100.0, 3)
                opt_legs = simulate_option_trade_legs(entry_px, exit_px, hold_mins, entry_iv, "PE")
                rec_leg  = opt_legs[rec_strike]
                if target_date is None or d == target_date:
                    completed_trades.append({
                        "Date": str(d),
                        "Symbol": sym,
                        "Tier": tier_name,
                        "Setup": entry_setup,
                        "Side": "PE",
                        "Rec_Strike": rec_strike,
                        "Entry_Time": entry_dt.strftime("%H:%M"),
                        "Exit_Time": dt.strftime("%H:%M"),
                        "Spot_Entry": round(entry_px, 2),
                        "Spot_Exit": round(exit_px, 2),
                        "Spot_PnL_%": spot_pnl_pct,
                        "Exit_Reason": exit_reason,
                        "IV_%": round(entry_iv * 100.0, 1),
                        "Strike_Price": rec_leg["strike"],
                        "Opt_Entry": rec_leg["opt_entry"],
                        "Opt_Exit": rec_leg["opt_exit"],
                        "Qty": rec_leg["qty"],
                        "Capital_Used": rec_leg["buy_val"],
                        "Gross_PnL_Rs": rec_leg["gross_pnl"],
                        "Brokerage_Rs": rec_leg["brokerage"],
                        "Taxes_Charges_Rs": rec_leg["taxes"],
                        "Total_Cost_Rs": rec_leg["charges"],
                        "Net_PnL_Rs": rec_leg["net_pnl"],
                        "Net_ROI_%": rec_leg["net_pct"],
                        "ITM_Net_PnL_Rs": opt_legs["ITM"]["net_pnl"],
                        "ATM_Net_PnL_Rs": opt_legs["ATM"]["net_pnl"],
                        "OTM_Net_PnL_Rs": opt_legs["OTM"]["net_pnl"],
                    })
                trade_state = 0
            else:
                if tp_reached:
                    peak_px = min(peak_px, float(lows[i]))
                    sl_px = min(sl_px, peak_px + float(atrs[i]) * POST_TGT_MUL)
                elif PRE_TGT_TRAIL:
                    gain_pct = ((entry_px - float(lows[i])) / entry_px) * 100.0
                    if gain_pct >= TRAIL_ACT_PCT:
                        is_trailing = True
                        sl_px = min(sl_px, float(closes[i]) + float(atrs[i]) * ATR_TRAIL_MUL)

    return completed_trades


# ==========================================
# 6. YAHOO FINANCE BATCH DATA DOWNLOADER (60 DAYS OF 5M BARS)
# ==========================================
def fetch_yahoo_60d_5m(symbols: list) -> dict:
    """Downloads 60 days of 5-minute OHLCV data from Yahoo Finance in chunks."""
    yf_map = {to_yf_ticker(s): s for s in symbols}
    yf_tickers = list(yf_map.keys())
    data_by_sym = {}

    chunk_size = 25
    for start in range(0, len(yf_tickers), chunk_size):
        chunk = yf_tickers[start : start + chunk_size]
        try:
            raw = yf.download(
                tickers=chunk,
                period="60d",
                interval="5m",
                group_by="ticker",
                auto_adjust=False,
                progress=False,
                threads=True,
            )
            if raw.empty:
                continue

            for yt in chunk:
                orig_sym = yf_map[yt]
                try:
                    sub = raw[yt].dropna(subset=["Open", "High", "Low", "Close"]).copy() if len(chunk) > 1 else raw.dropna(subset=["Open", "High", "Low", "Close"]).copy()
                    if sub.empty:
                        continue
                    idx = sub.index
                    if idx.tz is None:
                        idx = idx.tz_localize("UTC").tz_convert(IST)
                    else:
                        idx = idx.tz_convert(IST)
                    df_sym = pd.DataFrame({
                        "datetime": idx,
                        "open": sub["Open"].astype(float).values,
                        "high": sub["High"].astype(float).values,
                        "low": sub["Low"].astype(float).values,
                        "close": sub["Close"].astype(float).values,
                        "volume": sub["Volume"].fillna(0).astype(float).values,
                    })
                    data_by_sym[orig_sym] = df_sym
                except Exception:
                    continue
        except Exception as e:
            print(f"[WARN] Chunk download failed: {e}")
        time.sleep(1.0)

    return data_by_sym


# ==========================================
# 7. STYLED EXCEL REPORT GENERATOR
# ==========================================
def generate_styled_excel(trades_list: list, filepath: Path, report_title: str):
    wb = Workbook()
    # Color Palette: Classic Navy corporate theme
    hdr_fill   = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_fill   = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F5F7FA", end_color="F5F7FA", fill_type="solid")
    win_fill   = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    loss_fill  = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    hdr_font   = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="1B365D")
    bold_font  = Font(name="Calibri", size=10, bold=True, color="000000")
    reg_font   = Font(name="Calibri", size=10, bold=False, color="000000")

    thin_side   = Side(style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    df = pd.DataFrame(trades_list)

    # --- TAB 1: EXECUTIVE SUMMARY & DELTA COMPARISON ---
    ws1 = wb.active
    ws1.title = "1_Executive_Summary"
    ws1.views.sheetView[0].showGridLines = True
    ws1["A1"] = report_title
    ws1["A1"].font = title_font
    ws1["A2"] = f"Capital Per Option Slot: Rs {CAPITAL_PER_TRADE:,.0f} | Brokerage: Rs 40/round-trip + NSE STT/Txn/Stamp/GST"
    ws1["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    if df.empty:
        ws1["A4"] = "No trades triggered during this period."
        wb.save(filepath)
        return

    # KPI Summary Table
    headers_kpi = ["Strike Strategy", "Total Trades", "Winning Trades", "Win Rate %", "Gross P&L (Rs)", "Brokerage & Taxes (Rs)", "Net P&L (Rs)", "Avg Net P&L / Trade (Rs)"]
    ws1.append([])
    ws1.append(headers_kpi)
    for col_idx in range(1, len(headers_kpi) + 1):
        c = ws1.cell(row=4, column=col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    tot_trades = len(df)
    wins_rec   = int((df["Net_PnL_Rs"] > 0).sum())
    win_rate   = round((wins_rec / tot_trades) * 100.0, 2)
    gross_rec  = round(df["Gross_PnL_Rs"].sum(), 2)
    cost_rec   = round(df["Total_Cost_Rs"].sum(), 2)
    net_rec    = round(df["Net_PnL_Rs"].sum(), 2)
    avg_rec    = round(df["Net_PnL_Rs"].mean(), 2)

    # ITM / ATM / OTM Comparison Rows
    itm_wins = int((df["ITM_Net_PnL_Rs"] > 0).sum())
    atm_wins = int((df["ATM_Net_PnL_Rs"] > 0).sum())
    otm_wins = int((df["OTM_Net_PnL_Rs"] > 0).sum())

    summary_rows = [
        ["Auto-Calibrated (Tier ATM/ITM)", tot_trades, wins_rec, win_rate, gross_rec, cost_rec, net_rec, avg_rec],
        ["All ITM (0.70 Delta)", tot_trades, itm_wins, round(itm_wins / tot_trades * 100, 2), "-", "-", round(df["ITM_Net_PnL_Rs"].sum(), 2), round(df["ITM_Net_PnL_Rs"].mean(), 2)],
        ["All ATM (0.50 Delta)", tot_trades, atm_wins, round(atm_wins / tot_trades * 100, 2), "-", "-", round(df["ATM_Net_PnL_Rs"].sum(), 2), round(df["ATM_Net_PnL_Rs"].mean(), 2)],
        ["All OTM (0.30 Delta)", tot_trades, otm_wins, round(otm_wins / tot_trades * 100, 2), "-", "-", round(df["OTM_Net_PnL_Rs"].sum(), 2), round(df["OTM_Net_PnL_Rs"].mean(), 2)],
    ]

    for r_i, r_data in enumerate(summary_rows, start=5):
        ws1.append(r_data)
        for c_i in range(1, len(headers_kpi) + 1):
            cell = ws1.cell(row=r_i, column=c_i)
            cell.font = bold_font if r_i == 5 else reg_font
            cell.border = cell_border
            if r_i == 5:
                cell.fill = sub_fill
            if isinstance(cell.value, (int, float)) and c_i >= 5:
                cell.number_format = "#,##0.00"

    # Setup-Wise Breakdown on Tab 1
    ws1.append([])
    ws1.append(["Setup Type", "Trades", "Wins", "Win Rate %", "Net P&L (Rs)", "Avg Net P&L (Rs)"])
    hdr_r2 = 10
    for c_i in range(1, 7):
        c = ws1.cell(row=hdr_r2, column=c_i)
        c.fill = hdr_fill
        c.font = hdr_font

    for idx_s, (stp, grp) in enumerate(df.groupby("Setup"), start=11):
        w_s = int((grp["Net_PnL_Rs"] > 0).sum())
        row_v = [stp, len(grp), w_s, round(w_s / len(grp) * 100, 2), round(grp["Net_PnL_Rs"].sum(), 2), round(grp["Net_PnL_Rs"].mean(), 2)]
        ws1.append(row_v)
        for c_i in range(1, 7):
            cell = ws1.cell(row=idx_s, column=c_i)
            cell.font = reg_font
            cell.border = cell_border
            if c_i in (5, 6):
                cell.number_format = "#,##0.00"

    # --- TAB 2: SYMBOL-WISE PERFORMANCE ---
    ws2 = wb.create_sheet("2_Symbol_Performance")
    ws2.views.sheetView[0].showGridLines = True
    sym_grp = df.groupby(["Symbol", "Tier", "Rec_Strike"]).agg(
        Trades=("Net_PnL_Rs", "count"),
        Wins=("Net_PnL_Rs", lambda x: int((x > 0).sum())),
        Gross_PnL_Rs=("Gross_PnL_Rs", "sum"),
        Total_Cost_Rs=("Total_Cost_Rs", "sum"),
        Net_PnL_Rs=("Net_PnL_Rs", "sum"),
        ITM_Net_Rs=("ITM_Net_PnL_Rs", "sum"),
        ATM_Net_Rs=("ATM_Net_PnL_Rs", "sum"),
        OTM_Net_Rs=("OTM_Net_PnL_Rs", "sum"),
    ).reset_index().sort_values("Net_PnL_Rs", ascending=False)
    sym_grp["Win_Rate_%"] = (sym_grp["Wins"] / sym_grp["Trades"] * 100).round(2)

    cols_s2 = list(sym_grp.columns)
    ws2.append(cols_s2)
    for c_i in range(1, len(cols_s2) + 1):
        c = ws2.cell(row=1, column=c_i)
        c.fill = hdr_fill
        c.font = hdr_font

    for r_idx, row_vals in enumerate(sym_grp.itertuples(index=False), start=2):
        ws2.append(list(row_vals))
        for c_i in range(1, len(cols_s2) + 1):
            cell = ws2.cell(row=r_idx, column=c_i)
            cell.font = reg_font
            cell.border = cell_border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
            if isinstance(cell.value, float):
                cell.number_format = "#,##0.00"

    # --- TAB 3: COMPLETE TRADE LOG (WITH BROKERAGE & TAXES) ---
    ws3 = wb.create_sheet("3_All_Paper_Trades")
    ws3.views.sheetView[0].showGridLines = True
    cols_s3 = list(df.columns)
    ws3.append(cols_s3)
    for c_i in range(1, len(cols_s3) + 1):
        c = ws3.cell(row=1, column=c_i)
        c.fill = hdr_fill
        c.font = hdr_font

    net_col_idx = cols_s3.index("Net_PnL_Rs") + 1
    for r_idx, row_vals in enumerate(df.itertuples(index=False), start=2):
        ws3.append(list(row_vals))
        is_win = row_vals[net_col_idx - 1] > 0
        for c_i in range(1, len(cols_s3) + 1):
            cell = ws3.cell(row=r_idx, column=c_i)
            cell.font = reg_font
            cell.border = cell_border
            if c_i == net_col_idx:
                cell.fill = win_fill if is_win else loss_fill
                cell.font = bold_font
            elif r_idx % 2 == 1:
                cell.fill = zebra_fill
            if isinstance(cell.value, float):
                cell.number_format = "#,##0.00"

    # Auto-fit column widths across all sheets
    for ws in [ws1, ws2, ws3]:
        ws.freeze_panes = "A2" if ws != ws1 else "A5"
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or "")
                if len(val_str) > max_len:
                    max_len = len(val_str)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 34)

    wb.save(filepath)
    print(f"[EXCEL] Saved report: {filepath}")


# ==========================================
# 8. TELEGRAM NOTIFICATION & STATE HELPERS
# ==========================================
def send_telegram(msg: str):
    if not TG_BOT_TOKEN or not TG_CHAT_ID:
        print("[TG SKIPPED - NO TOKEN]", msg)
        return
    url = f"https://api.telegram.org/bot{TG_BOT_TOKEN}/sendMessage"
    try:
        requests.post(url, json={"chat_id": TG_CHAT_ID, "text": msg, "parse_mode": "HTML"}, timeout=15)
    except Exception as e:
        print(f"[TG ERROR] {e}")


def load_paper_state(today_str: str) -> dict:
    if STATE_FILE.exists():
        try:
            data = json.loads(STATE_FILE.read_text())
            if data.get("date") == today_str:
                data.setdefault("sent_keys", [])
                return data
        except Exception:
            pass
    return {"date": today_str, "sent_keys": []}


def save_paper_state(state: dict):
    STATE_FILE.write_text(json.dumps(state, indent=2))


# ==========================================
# 9. MAIN ENTRYPOINT (LIVE / 60-DAY BACKTEST / TEST)
# ==========================================
def main():
    now_ist = datetime.now(IST)
    today_str = now_ist.strftime("%Y-%m-%d")
    print(f"[{now_ist.strftime('%Y-%m-%d %H:%M:%S IST')}] Running Yahoo Finance Paper Trader (Mode={RUN_MODE})...")

    if RUN_MODE == "test":
        sample = fetch_yahoo_60d_5m(["NIFTY", "RECLTD"])
        ok = len(sample) > 0
        send_telegram("\n".join([
            "🧪 <b>Yahoo Finance Paper Trader — TEST OK</b>",
            f"📡 <b>Yahoo Finance Feed:</b> {'✅ Connected' if ok else '❌ Error'}",
            f"📋 <b>Watchlist:</b> {len(WATCHLIST)} Symbols (3 Indices + All 218 NSE F&O Stocks)",
            f"💰 <b>Capital/Trade:</b> ₹{CAPITAL_PER_TRADE:,.0f} (ITM 0.70Δ / ATM 0.50Δ / OTM 0.30Δ + Indian Brokerage)",
        ]))
        return

    data_map = fetch_yahoo_60d_5m(WATCHLIST)
    print(f"[DATA] Downloaded 60d 5m history for {len(data_map)}/{len(WATCHLIST)} symbols.")

    if RUN_MODE == "backtest60d":
        all_trades = []
        for sym, df_s in data_map.items():
            t_list = run_symbol_simulation(sym, df_s, target_date=None)
            all_trades.extend(t_list)

        out_xlsx = REPORTS_DIR / f"Backtest_60D_Options_PnL_{today_str}.xlsx"
        generate_styled_excel(all_trades, out_xlsx, f"60-Day Options Paper Backtest Report ({today_str})")
        if all_trades:
            df_t = pd.DataFrame(all_trades)
            net_rs = df_t["Net_PnL_Rs"].sum()
            win_rt = (df_t["Net_PnL_Rs"] > 0).mean() * 100
            send_telegram("\n".join([
                "📊 <b>60-Day Yahoo Finance Options Backtest Complete</b>",
                f"📈 <b>Total Trades:</b> {len(df_t)} | <b>Win Rate:</b> {win_rt:.1f}%",
                f"💰 <b>Net P&L (After Brokerage & Taxes):</b> ₹{net_rs:,.2f}",
                f"📁 <b>Excel Saved:</b> <code>{out_xlsx}</code>",
            ]))
        return

    # LIVE PAPER TRADING MODE (Runs every 5 mins Mon-Fri)
    if now_ist.weekday() >= 5:
        print("Weekend detected. Skipping live paper scan.")
        return

    state = load_paper_state(today_str)
    today_date = now_ist.date()
    todays_trades = []

    for sym, df_s in data_map.items():
        t_list = run_symbol_simulation(sym, df_s, target_date=today_date)
        todays_trades.extend(t_list)
        for tr in t_list:
            key = f"{today_str}_{sym}_{tr['Side']}_{tr['Entry_Time']}_{tr['Exit_Time']}"
            if key not in state["sent_keys"]:
                state["sent_keys"].append(key)
                icon = "🟢" if tr["Net_PnL_Rs"] > 0 else "🔴"
                send_telegram("\n".join([
                    f"{icon} <b>PAPER TRADE CLOSED — {sym} {tr['Side']}</b> [{tr['Setup']}]",
                    f"🎯 <b>Strike:</b> {tr['Rec_Strike']} {tr['Strike_Price']} | <b>Qty:</b> {tr['Qty']}",
                    f"⏱ <b>Time:</b> {tr['Entry_Time']} → {tr['Exit_Time']} ({tr['Exit_Reason']})",
                    f"💵 <b>Option:</b> ₹{tr['Opt_Entry']} → ₹{tr['Opt_Exit']} | <b>Charges:</b> ₹{tr['Total_Cost_Rs']}",
                    f"💰 <b>Net P&L:</b> ₹{tr['Net_PnL_Rs']:+,.2f} ({tr['Net_ROI_%']:+.1f}%)",
                ]))

    # Save daily Excel report at market close or whenever new trades close
    daily_xlsx = REPORTS_DIR / f"Paper_PnL_{today_str}.xlsx"
    generate_styled_excel(todays_trades, daily_xlsx, f"Daily Paper Trading Options P&L — {today_str}")
    save_paper_state(state)
    print(f"[LIVE PAPER] Completed. Today's closed paper trades: {len(todays_trades)}")


if __name__ == "__main__":
    main()
