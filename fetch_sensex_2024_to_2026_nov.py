import datetime as dt
import json
import math
import os
import time
from typing import Dict, List, Optional, Tuple

from fyers_apiv3 import fyersModel
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

# ==============================================================================
# 1. CONFIGURATION (2024-01-01 TO 2026-11-30 | 09:20 -> 15:25 IST | SENSEX ATM)
# ==============================================================================
START_DATE = "2024-01-01"
END_DATE = "2026-11-30"
ENTRY_TIME = "09:20"
EXIT_TIME = "15:25"
ATM_STEP = 100
RISK_FREE_RATE = 0.065

FYERS_APP_ID = os.environ.get("FYERS_APP_ID", "YOUR_FYERS_APP_ID").strip()
FYERS_SECRET_ID = os.environ.get("FYERS_SECRET_ID", "YOUR_FYERS_SECRET_ID").strip()
FYERS_REDIRECT_URI = os.environ.get(
    "FYERS_REDIRECT_URI",
    "https://trade.fyers.in/api-login/redirect-uri/index.html",
).strip()

INDEX_SYMBOL = "BSE:SENSEX-INDEX"
VIX_SYMBOL = "NSE:INDIAVIX-INDEX"
TOKEN_FILE = ".fyers_sensex_token.json"
CACHE_DIR = "fyers_sensex_cache"
OUTPUT_XLSX = (
    f"SENSEX_{START_DATE}_to_{END_DATE}_0920_1525_ATM_Straddle_Pure_Weekly_Dynamic.xlsx"
)


# ==============================================================================
# 2. FYERS AUTH CODE -> ACCESS TOKEN HELPER (DAILY CACHE)
# ==============================================================================
def get_fyers_client() -> fyersModel.FyersModel:
    access_token: Optional[str] = None
    today_str = dt.date.today().strftime("%Y-%m-%d")

    if os.path.exists(TOKEN_FILE):
        try:
            with open(TOKEN_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if saved.get("date") == today_str and saved.get("access_token"):
                access_token = saved["access_token"]
        except Exception:
            access_token = None

    if not access_token:
        session = fyersModel.SessionModel(
            client_id=FYERS_APP_ID,
            secret_key=FYERS_SECRET_ID,
            redirect_uri=FYERS_REDIRECT_URI,
            response_type="code",
            grant_type="authorization_code",
        )
        auth_url = session.generate_authcode()
        print("\n=== STEP 1: OPEN THIS URL IN BROWSER & LOG IN TO FYERS ===", flush=True)
        print(auth_url, flush=True)
        raw_input_code = input(
            "\nPaste the `auth_code` (or full redirected URL) and press Enter: "
        ).strip()

        if "auth_code=" in raw_input_code:
            auth_code = raw_input_code.split("auth_code=")[1].split("&")[0].strip()
        else:
            auth_code = raw_input_code

        session.set_token(auth_code)
        token_resp = session.generate_token()
        if not isinstance(token_resp, dict) or not token_resp.get("access_token"):
            raise RuntimeError(f"Failed to generate access_token: {token_resp}")

        access_token = token_resp["access_token"]
        with open(TOKEN_FILE, "w", encoding="utf-8") as f:
            json.dump({"date": today_str, "access_token": access_token}, f, indent=2)
        print("Access token generated and cached for today.\n", flush=True)

    os.makedirs(CACHE_DIR, exist_ok=True)
    return fyersModel.FyersModel(
        client_id=FYERS_APP_ID, token=access_token, is_async=False, log_path=""
    )


# ==============================================================================
# 3. FYERS V3 DATA FETCHERS (SPOT, VIX, EXPIRIES, CONTRACTS, FNO 1-MIN + GREEKS)
# ==============================================================================
def _spot_candles_to_df(candles: list) -> pd.DataFrame:
    if not candles:
        return pd.DataFrame(
            columns=["dt_ist", "date", "time", "open", "high", "low", "close", "volume"]
        )
    trimmed = [c[:6] for c in candles if len(c) >= 6]
    cdf = pd.DataFrame(
        trimmed, columns=["epoch", "open", "high", "low", "close", "volume"]
    )
    cdf = (
        cdf.drop_duplicates(subset=["epoch"])
        .sort_values("epoch")
        .reset_index(drop=True)
    )
    cdf["dt_ist"] = (
        pd.to_datetime(cdf["epoch"], unit="s", utc=True)
        .dt.tz_convert("Asia/Kolkata")
        .dt.tz_localize(None)
    )
    cdf["date"] = cdf["dt_ist"].dt.strftime("%Y-%m-%d")
    cdf["time"] = cdf["dt_ist"].dt.strftime("%H:%M")
    return cdf[["dt_ist", "date", "time", "open", "high", "low", "close", "volume"]]


def fetch_spot_or_vix_candles(
    fyers: fyersModel.FyersModel, symbol: str, start_str: str, end_str: str
) -> pd.DataFrame:
    safe_sym = symbol.replace(":", "_").replace("-", "_")
    cache_path = os.path.join(CACHE_DIR, f"{safe_sym}_1_{start_str}_{end_str}.parquet")
    if os.path.exists(cache_path):
        return pd.read_parquet(cache_path)

    d_start = dt.date.fromisoformat(start_str)
    d_end = dt.date.fromisoformat(end_str)
    all_candles: List[list] = []
    cur = d_start
    while cur <= d_end:
        nxt = min(d_end, cur + dt.timedelta(days=95))
        resp = fyers.history(
            data={
                "symbol": symbol,
                "resolution": "1",
                "date_format": "1",
                "range_from": cur.strftime("%Y-%m-%d"),
                "range_to": nxt.strftime("%Y-%m-%d"),
                "cont_flag": "1",
            }
        )
        if isinstance(resp, dict) and resp.get("s") == "ok" and resp.get("candles"):
            all_candles.extend(resp["candles"])
        else:
            print(f"[WARN] history failed for {symbol} {cur} -> {nxt}: {resp}", flush=True)
        cur = nxt + dt.timedelta(days=1)
        time.sleep(0.12)

    out = _spot_candles_to_df(all_candles)
    if not out.empty:
        out.to_parquet(cache_path, index=False)
    return out


def fetch_sensex_expiry_dates(
    fyers: fyersModel.FyersModel, start_str: str, end_str: str
) -> List[dt.date]:
    cache_path = os.path.join(
        CACHE_DIR, f"sensex_expiries_{start_str}_{end_str}_v3.json"
    )
    if os.path.exists(cache_path):
        with open(cache_path, "r", encoding="utf-8") as f:
            cached = [dt.date.fromisoformat(x) for x in json.load(f)]
            if cached:
                return cached

    d_start = dt.date.fromisoformat(start_str)
    # Fyers rejects current or future dates in expiry_dates(); cap strictly at yesterday
    d_end = min(
        dt.date.fromisoformat(end_str) + dt.timedelta(days=14),
        dt.date.today() - dt.timedelta(days=1),
    )
    exp_set = set()
    cur = d_start
    while cur <= d_end:
        nxt = min(d_end, cur + dt.timedelta(days=90))
        resp = fyers.expiry_dates(
            data={
                "symbol": INDEX_SYMBOL,
                "range_from": cur.strftime("%Y-%m-%d"),
                "range_to": nxt.strftime("%Y-%m-%d"),
                "date_format": "1",
            }
        )
        if isinstance(resp, dict) and resp.get("s") == "ok":
            opt_dates = (
                (resp.get("data") or {}).get("expiry_dates", {}).get("options", [])
            )
            for ds in opt_dates:
                exp_set.add(dt.date.fromisoformat(ds))
        else:
            print(f"[WARN] expiry_dates failed for {cur} -> {nxt}: {resp}", flush=True)
        cur = nxt + dt.timedelta(days=1)
        time.sleep(0.12)

    sorted_exps = sorted(exp_set)
    print(
        f"Expiry range fetched: {sorted_exps[0] if sorted_exps else None} -> "
        f"{sorted_exps[-1] if sorted_exps else None} ({len(sorted_exps)} expiries)",
        flush=True,
    )
    if sorted_exps:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump([d.isoformat() for d in sorted_exps], f, indent=2)
    return sorted_exps


def fetch_expiry_option_contracts(
    fyers: fyersModel.FyersModel, exp_date: dt.date
) -> List[str]:
    exp_str = exp_date.strftime("%Y-%m-%d")
    cache_path = os.path.join(CACHE_DIR, f"sensex_contracts_{exp_str}.json")
    if os.path.exists(cache_path):
        with open(cache_path, "r", encoding="utf-8") as f:
            cached = json.load(f)
            if cached:
                return cached

    resp = fyers.history_underlying_symbols(
        data={"symbol": INDEX_SYMBOL, "expiry_date": exp_str}
    )
    opts: List[str] = []
    if isinstance(resp, dict) and resp.get("s") == "ok":
        opts = (resp.get("data") or {}).get("contracts", {}).get("options", []) or []
    else:
        print(f"[WARN] contracts failed for expiry {exp_str}: {resp}", flush=True)

    if opts:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(opts, f, indent=2)
    time.sleep(0.08)
    return opts


def pick_atm_ce_pe(
    contracts: List[str], atm_strike: int
) -> Tuple[Optional[str], Optional[str]]:
    strike_s = str(int(atm_strike))
    ce_sym = next((s for s in contracts if s.endswith(f"{strike_s}CE")), None)
    pe_sym = next((s for s in contracts if s.endswith(f"{strike_s}PE")), None)
    return ce_sym, pe_sym


def fetch_fno_option_day(
    fyers: fyersModel.FyersModel, symbol: str, day_str: str
) -> pd.DataFrame:
    safe_sym = symbol.replace(":", "_").replace("-", "_")
    cache_path = os.path.join(CACHE_DIR, f"{safe_sym}_fno1m_{day_str}.parquet")
    if os.path.exists(cache_path):
        return pd.read_parquet(cache_path)

    resp = fyers.fno_historical_data(
        data={
            "symbol": symbol,
            "resolution": "1",
            "date_format": "1",
            "range_from": day_str,
            "range_to": day_str,
            "include_oi": 1,
            "include_greeks": 1,
        }
    )
    candles = (
        resp.get("candles")
        if isinstance(resp, dict) and resp.get("s") == "ok"
        else []
    )
    cols = (
        resp.get("columns")
        if isinstance(resp, dict) and resp.get("columns")
        else []
    )

    if not candles:
        # Fallback for currently active/unexpired contracts
        resp_live = fyers.history(
            data={
                "symbol": symbol,
                "resolution": "1",
                "date_format": "1",
                "range_from": day_str,
                "range_to": day_str,
                "cont_flag": "1",
            }
        )
        if (
            isinstance(resp_live, dict)
            and resp_live.get("s") == "ok"
            and resp_live.get("candles")
        ):
            candles = resp_live["candles"]
            cols = ["timestamp", "open", "high", "low", "close", "volume"]

    if not candles:
        time.sleep(0.08)
        return pd.DataFrame(
            columns=["dt_ist", "date", "time", "open", "high", "low", "close", "iv"]
        )

    if not cols or len(cols) != len(candles[0]):
        base_names = [
            "timestamp",
            "open",
            "high",
            "low",
            "close",
            "volume",
            "open_interest",
            "implied_volatility",
            "delta",
            "gamma",
            "theta",
            "vega",
        ]
        cols = base_names[: len(candles[0])]

    cdf = pd.DataFrame(candles, columns=cols)
    cdf = (
        cdf.drop_duplicates(subset=["timestamp"])
        .sort_values("timestamp")
        .reset_index(drop=True)
    )
    cdf["dt_ist"] = (
        pd.to_datetime(cdf["timestamp"], unit="s", utc=True)
        .dt.tz_convert("Asia/Kolkata")
        .dt.tz_localize(None)
    )
    cdf["date"] = cdf["dt_ist"].dt.strftime("%Y-%m-%d")
    cdf["time"] = cdf["dt_ist"].dt.strftime("%H:%M")
    cdf["iv"] = (
        pd.to_numeric(cdf["implied_volatility"], errors="coerce")
        if "implied_volatility" in cdf.columns
        else np.nan
    )

    out = cdf[["dt_ist", "date", "time", "open", "high", "low", "close", "iv"]]
    out.to_parquet(cache_path, index=False)
    time.sleep(0.08)
    return out


# ==============================================================================
# 4. BLACK-SCHOLES IV FALLBACK (USED IF FYERS_GREEKS IV IS MISSING OR GLITCHED)
# ==============================================================================
def _norm_cdf(x: float) -> float:
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def _norm_pdf(x: float) -> float:
    return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)


def implied_vol_newton(
    market_price: float,
    spot: float,
    strike: float,
    t_years: float,
    rate: float,
    opt_type: str,
) -> float:
    if market_price <= 0.05 or t_years <= 1e-6 or spot <= 0 or strike <= 0:
        return np.nan
    sigma = 0.18
    sqrt_t = math.sqrt(t_years)
    disc = math.exp(-rate * t_years)
    for _ in range(40):
        d1 = (math.log(spot / strike) + (rate + 0.5 * sigma * sigma) * t_years) / (
            sigma * sqrt_t
        )
        d2 = d1 - sigma * sqrt_t
        px = (
            (spot * _norm_cdf(d1) - strike * disc * _norm_cdf(d2))
            if opt_type == "CE"
            else (strike * disc * _norm_cdf(-d2) - spot * _norm_cdf(-d1))
        )
        vega = spot * _norm_pdf(d1) * sqrt_t
        diff = px - market_price
        if abs(diff) < 1e-4:
            return round(sigma * 100.0, 2)
        if vega < 1e-6:
            break
        sigma = max(0.02, min(2.50, sigma - diff / vega))
    return round(sigma * 100.0, 2)


# ==============================================================================
# 5. BUILD DAILY OBSERVATIONS (09:20 -> 15:25 IST) & 4-SHEET EXCEL WORKBOOK
# ==============================================================================
def build_sensex_dataset(fyers: fyersModel.FyersModel) -> pd.DataFrame:
    print(
        f"Fetching {INDEX_SYMBOL} & {VIX_SYMBOL} 1-min candles ({START_DATE} -> {END_DATE})...",
        flush=True,
    )
    idx_df = fetch_spot_or_vix_candles(fyers, INDEX_SYMBOL, START_DATE, END_DATE)
    vix_df = fetch_spot_or_vix_candles(fyers, VIX_SYMBOL, START_DATE, END_DATE)

    if idx_df.empty:
        raise RuntimeError(f"No 1-minute candles returned for {INDEX_SYMBOL}.")

    daily_idx = (
        idx_df.sort_values("dt_ist")
        .groupby("date", as_index=False)
        .agg(day_open=("open", "first"), day_close=("close", "last"))
    )
    daily_idx["ret"] = np.log(daily_idx["day_close"] / daily_idx["day_close"].shift(1))
    daily_idx["rv_20d_pct"] = (
        daily_idx["ret"].rolling(20).std() * np.sqrt(252.0) * 100.0
    ).round(2)
    rv_lookup = dict(zip(daily_idx["date"], daily_idx["rv_20d_pct"]))

    vix_0920 = vix_df[vix_df["time"] == ENTRY_TIME].set_index("date")["open"].to_dict()
    if not vix_0920 and not vix_df.empty:
        vix_0920 = vix_df.groupby("date")["open"].first().to_dict()

    trading_dates = [
        dt.date.fromisoformat(d) for d in sorted(idx_df["date"].unique())
    ]
    exp_dates = fetch_sensex_expiry_dates(fyers, START_DATE, END_DATE)
    print(
        f"Loaded {len(trading_dates)} trading days and {len(exp_dates)} SENSEX option expiries.",
        flush=True,
    )

    contracts_cache: Dict[dt.date, List[str]] = {}
    idx_by_date = {
        d_str: g.reset_index(drop=True) for d_str, g in idx_df.groupby("date")
    }

    rows: List[dict] = []
    skipped = 0

    for idx_i, d in enumerate(trading_dates, start=1):
        future_exps = [e for e in exp_dates if e >= d]
        if not future_exps:
            skipped += 1
            continue
        exp_date = future_exps[0]
        cal_dte = max(0, (exp_date - d).days)
        if cal_dte > 6:
            # Pure weekly DTE 0-6 study
            continue

        d_str = d.strftime("%Y-%m-%d")
        g_idx = idx_by_date.get(d_str)
        if g_idx is None or g_idx.empty:
            continue

        row_0920 = g_idx[g_idx["time"] >= ENTRY_TIME]
        g_win = g_idx[(g_idx["time"] >= ENTRY_TIME) & (g_idx["time"] <= EXIT_TIME)]
        if row_0920.empty or g_win.empty:
            continue

        spot_open = float(row_0920.iloc[0]["open"])
        spot_close = float(g_win.iloc[-1]["close"])
        spot_move_pts = round(spot_close - spot_open, 2)
        spot_move_pct = round((spot_move_pts / spot_open) * 100.0, 2)
        atm_strike = int(round(spot_open / ATM_STEP) * ATM_STEP)
        trading_dte = sum(1 for td in trading_dates if d < td <= exp_date)

        if exp_date not in contracts_cache:
            contracts_cache[exp_date] = fetch_expiry_option_contracts(fyers, exp_date)

        ce_sym, pe_sym = pick_atm_ce_pe(contracts_cache[exp_date], atm_strike)
        if not ce_sym or not pe_sym:
            skipped += 1
            continue

        ce_df = fetch_fno_option_day(fyers, ce_sym, d_str)
        pe_df = fetch_fno_option_day(fyers, pe_sym, d_str)

        ce_win = ce_df[
            (ce_df["time"] >= ENTRY_TIME) & (ce_df["time"] <= EXIT_TIME)
        ].copy()
        pe_win = pe_df[
            (pe_df["time"] >= ENTRY_TIME) & (pe_df["time"] <= EXIT_TIME)
        ].copy()
        if ce_win.empty or pe_win.empty:
            skipped += 1
            continue

        ce_0920 = ce_win.iloc[0]
        pe_0920 = pe_win.iloc[0]
        ce_open = float(ce_0920["open"])
        pe_open = float(pe_0920["open"])
        strad_open = round(ce_open + pe_open, 2)
        if strad_open <= 0:
            skipped += 1
            continue

        merged = (
            pd.merge(
                ce_win[["dt_ist", "time", "high", "low", "close"]],
                pe_win[["dt_ist", "time", "high", "low", "close"]],
                on=["dt_ist", "time"],
                suffixes=("_ce", "_pe"),
            )
            .sort_values("dt_ist")
            .reset_index(drop=True)
        )
        if merged.empty:
            skipped += 1
            continue

        merged["strad_high"] = merged["high_ce"] + merged["high_pe"]
        merged["strad_low"] = merged["low_ce"] + merged["low_pe"]
        merged["strad_close"] = merged["close_ce"] + merged["close_pe"]

        strad_high = round(float(merged["strad_high"].max()), 2)
        strad_low = round(float(merged["strad_low"].min()), 2)
        strad_close = round(float(merged.iloc[-1]["strad_close"]), 2)

        time_of_high = str(merged.loc[merged["strad_high"].idxmax(), "time"])
        time_of_low = str(merged.loc[merged["strad_low"].idxmin(), "time"])

        hi_pts = round(strad_high - strad_open, 2)
        lo_pts = round(strad_low - strad_open, 2)
        cl_pts = round(strad_close - strad_open, 2)

        hi_pct = round((hi_pts / strad_open) * 100.0, 2)
        lo_pct = round((lo_pts / strad_open) * 100.0, 2)
        cl_pct = round((cl_pts / strad_open) * 100.0, 2)
        rng_pct = round(((strad_high - strad_low) / strad_open) * 100.0, 2)

        vix_val = (
            round(float(vix_0920.get(d_str, np.nan)), 2)
            if d_str in vix_0920
            else np.nan
        )

        # Native FYERS_Greeks IV first; Black-Scholes fallback if missing or glitched (< 7%)
        iv_vals = [
            float(v)
            for v in (ce_0920["iv"], pe_0920["iv"])
            if pd.notna(v) and float(v) > 0
        ]
        raw_iv = round(float(np.mean(iv_vals)), 2) if iv_vals else np.nan
        if pd.notna(raw_iv) and raw_iv >= 7.0:
            open_iv = raw_iv
            iv_source = "FYERS_Greeks"
        else:
            t_yrs = max(cal_dte / 365.0, 0.25 / 365.0)
            iv_ce = implied_vol_newton(
                ce_open, spot_open, atm_strike, t_yrs, RISK_FREE_RATE, "CE"
            )
            iv_pe = implied_vol_newton(
                pe_open, spot_open, atm_strike, t_yrs, RISK_FREE_RATE, "PE"
            )
            open_iv = (
                round(float(np.nanmean([iv_ce, iv_pe])), 2)
                if not np.isnan([iv_ce, iv_pe]).all()
                else raw_iv
            )
            iv_source = "BS_Newton_Fallback"

        rv_20d = rv_lookup.get(d_str, np.nan)
        iv_minus_rv = (
            round(open_iv - rv_20d, 2)
            if (pd.notna(open_iv) and pd.notna(rv_20d))
            else np.nan
        )
        vix_minus_rv = (
            round(vix_val - rv_20d, 2)
            if (pd.notna(vix_val) and pd.notna(rv_20d))
            else np.nan
        )

        rows.append(
            {
                "Date": d_str,
                "Year": int(d.year),
                "Month": d.strftime("%Y-%m"),
                "Weekday": d.strftime("%A"),
                "Expiry_Date": exp_date.strftime("%Y-%m-%d"),
                "Expiry_Weekday": exp_date.strftime("%A"),
                "Cal_DTE": int(cal_dte),
                "Trading_DTE": int(trading_dte),
                "DTE_Bucket": f"DTE {int(cal_dte)}",
                "SENSEX_Open_0920": round(spot_open, 2),
                "SENSEX_Close_1525": round(spot_close, 2),
                "SENSEX_Move_Pts": spot_move_pts,
                "SENSEX_Move_Pct": spot_move_pct,
                "ATM_Strike": int(atm_strike),
                "CE_Open_0920": round(ce_open, 2),
                "PE_Open_0920": round(pe_open, 2),
                "Straddle_Open_0920": strad_open,
                "Straddle_High_0920_1525": strad_high,
                "Time_Of_High": time_of_high,
                "Straddle_Low_0920_1525": strad_low,
                "Time_Of_Low": time_of_low,
                "Straddle_Close_1525": strad_close,
                "High_From_Open_Pts": hi_pts,
                "Low_From_Open_Pts": lo_pts,
                "Close_From_Open_Pts": cl_pts,
                "High_From_Open_Pct": hi_pct,
                "Low_From_Open_Pct": lo_pct,
                "Close_From_Open_Pct": cl_pct,
                "Range_Pct_Of_Open": rng_pct,
                "India_VIX_Open_0920": vix_val,
                "Opening_IV_Pct": open_iv,
                "IV_Source": iv_source,
                "Opening_RV_20D_Pct": rv_20d,
                "IV_Minus_RV_Spread": iv_minus_rv,
                "VIX_Minus_RV_Spread": vix_minus_rv,
            }
        )

        if idx_i % 25 == 0 or idx_i == len(trading_dates):
            print(
                f"  Progress: {idx_i}/{len(trading_dates)} days | Built={len(rows)} | Skipped={skipped}",
                flush=True,
            )

    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values("Date").reset_index(drop=True)


def export_four_sheet_workbook(df_obs: pd.DataFrame, out_path: str) -> None:
    n_rows = len(df_obs)
    last_r = n_rows + 1
    months_sorted = sorted(df_obs["Month"].unique().tolist())

    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "DTE_Micro_Dashboard"
    ws_mat = wb.create_sheet("DTE_0_to_6_Matrix")
    ws_mon = wb.create_sheet("Monthly_Coverage")
    ws_obs = wb.create_sheet("Daily_Observations")

    navy_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="0F172A")

    base_cols = list(df_obs.columns)
    dyn_cols = [
        "Active_Flag",
        "Active_High_Pct",
        "Active_Low_Pct",
        "Active_Close_Pct",
        "Active_VIX",
        "Active_IV",
        "Active_RV",
    ]
    for c_idx, h_name in enumerate(base_cols + dyn_cols, start=1):
        cell = ws_obs.cell(1, c_idx, h_name)
        cell.fill = navy_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center")

    for r_idx, r in enumerate(df_obs.itertuples(index=False), start=2):
        for c_idx, val in enumerate(r, start=1):
            ws_obs.cell(r_idx, c_idx, None if pd.isna(val) else val)

        ws_obs.cell(
            r_idx,
            36,
            f'=IF(AND(OR(DTE_Micro_Dashboard!$C$4="All DTE (0-6)",I{r_idx}=DTE_Micro_Dashboard!$C$4),'
            f'OR(DTE_Micro_Dashboard!$C$5="All VIX Regimes",'
            f'AND(DTE_Micro_Dashboard!$C$5="Low VIX (<13)",AD{r_idx}<13),'
            f'AND(DTE_Micro_Dashboard!$C$5="Medium VIX (13-17)",AD{r_idx}>=13,AD{r_idx}<=17),'
            f'AND(DTE_Micro_Dashboard!$C$5="High VIX (>17)",AD{r_idx}>17)),'
            f'OR(DTE_Micro_Dashboard!$C$6="All Years",TEXT(B{r_idx},"0")=DTE_Micro_Dashboard!$C$6)),1,0)',
        )
        ws_obs.cell(r_idx, 37, f'=IF(AJ{r_idx}=1,Z{r_idx},"")')
        ws_obs.cell(r_idx, 38, f'=IF(AJ{r_idx}=1,AA{r_idx},"")')
        ws_obs.cell(r_idx, 39, f'=IF(AJ{r_idx}=1,AB{r_idx},"")')
        ws_obs.cell(r_idx, 40, f'=IF(AJ{r_idx}=1,AD{r_idx},"")')
        ws_obs.cell(r_idx, 41, f'=IF(AJ{r_idx}=1,AE{r_idx},"")')
        ws_obs.cell(r_idx, 42, f'=IF(AJ{r_idx}=1,AG{r_idx},"")')

    ws_dash["B2"] = (
        f"SENSEX WEEKLY ATM STRADDLE MICRO STUDY ({START_DATE} to {END_DATE} | {ENTRY_TIME} -> {EXIT_TIME} | DTE 0-6)"
    )
    ws_dash["B2"].font = title_font
    ws_dash["B4"], ws_dash["C4"] = "DTE Filter (Current Weekly):", "All DTE (0-6)"
    ws_dash["B5"], ws_dash["C5"] = "Opening VIX Filter:", "All VIX Regimes"
    ws_dash["B6"], ws_dash["C6"] = "Calendar Year Filter:", "All Years"

    ws_dash["B8"], ws_dash["C8"] = "Filtered Micro Study Metric", "Live Value"
    for col_let in ("B", "C"):
        ws_dash[f"{col_let}8"].fill = navy_fill
        ws_dash[f"{col_let}8"].font = hdr_font

    dash_spec = [
        ("Filtered Trading Days", f"=SUM(Daily_Observations!AJ2:AJ{last_r})"),
        (
            "Avg Straddle Open at 09:20 (Pts)",
            f"=IF(C9>0,AVERAGEIFS(Daily_Observations!Q2:Q{last_r},Daily_Observations!AJ2:AJ{last_r},1),0)",
        ),
        (
            "Avg Straddle High 09:20-15:25 (Pts)",
            f"=IF(C9>0,AVERAGEIFS(Daily_Observations!R2:R{last_r},Daily_Observations!AJ2:AJ{last_r},1),0)",
        ),
        (
            "Avg Straddle Low 09:20-15:25 (Pts)",
            f"=IF(C9>0,AVERAGEIFS(Daily_Observations!T2:T{last_r},Daily_Observations!AJ2:AJ{last_r},1),0)",
        ),
        (
            "Avg Straddle Close at 15:25 (Pts)",
            f"=IF(C9>0,AVERAGEIFS(Daily_Observations!V2:V{last_r},Daily_Observations!AJ2:AJ{last_r},1),0)",
        ),
        (
            "Avg Intraday High % from 09:20 Open",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AK2:AK{last_r}),0)",
        ),
        (
            "Max Intraday High % Spike",
            f"=IF(C9>0,MAX(Daily_Observations!AK2:AK{last_r}),0)",
        ),
        (
            "Avg Intraday Low % from 09:20 Open",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AL2:AL{last_r}),0)",
        ),
        (
            "Deepest Intraday Low % Drop",
            f"=IF(C9>0,MIN(Daily_Observations!AL2:AL{last_r}),0)",
        ),
        (
            "Avg Close % Change at 15:25",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AM2:AM{last_r}),0)",
        ),
        (
            "% Days Straddle Closed ABOVE 09:20 Open",
            f'=IF(C9>0,COUNTIFS(Daily_Observations!AJ2:AJ{last_r},1,Daily_Observations!AB2:AB{last_r},">0")/C9,0)',
        ),
        (
            "% Days Straddle Closed BELOW 09:20 Open",
            f'=IF(C9>0,COUNTIFS(Daily_Observations!AJ2:AJ{last_r},1,Daily_Observations!AB2:AB{last_r},"<0")/C9,0)',
        ),
        (
            "Avg Opening India VIX (09:20)",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AN2:AN{last_r}),0)",
        ),
        (
            "Avg Opening Straddle IV % (09:20)",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AO2:AO{last_r}),0)",
        ),
        (
            "Avg Opening 20D Realized Vol (RV %)",
            f"=IF(C9>0,AVERAGE(Daily_Observations!AP2:AP{last_r}),0)",
        ),
        ("Avg Opening IV - RV Spread (%)", "=C22-C23"),
    ]
    for offset, (lbl, formula) in enumerate(dash_spec):
        r_num = 9 + offset
        ws_dash.cell(r_num, 2, lbl)
        ws_dash.cell(r_num, 3, formula)

    mat_headers = [
        "Cal_DTE",
        "DTE_Label",
        "Sample_Days",
        "Avg_Straddle_Open_Pts",
        "Avg_Straddle_High_Pts",
        "Avg_Straddle_Low_Pts",
        "Avg_Straddle_Close_Pts",
        "Avg_High_From_Open_%",
        "Max_High_From_Open_%",
        "Avg_Range_%",
        "Avg_Low_From_Open_%",
        "Min_Low_From_Open_%",
        "Avg_Close_From_Open_%",
        "Pct_Close_Above_Open_%",
        "Pct_Close_Below_Open_%",
        "Avg_VIX_Open",
        "Avg_Opening_IV_%",
        "Avg_Opening_RV_20D_%",
        "Avg_IV_Minus_RV",
    ]
    for c_idx, h_name in enumerate(mat_headers, start=1):
        cell = ws_mat.cell(1, c_idx, h_name)
        cell.fill = navy_fill
        cell.font = hdr_font

    for d_val in range(7):
        r_num = d_val + 2
        ws_mat.cell(r_num, 1, d_val)
        ws_mat.cell(r_num, 2, f"DTE {d_val}")
        ws_mat.cell(
            r_num, 3, f"=COUNTIF(Daily_Observations!$G$2:$G${last_r},A{r_num})"
        )
        ws_mat.cell(
            r_num,
            4,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$Q$2:$Q${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            5,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$R$2:$R${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            6,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$T$2:$T${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            7,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$V$2:$V${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            8,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$Z$2:$Z${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            9,
            f"=IF(C{r_num}>0,MAXIFS(Daily_Observations!$Z$2:$Z${last_r},Daily_Observations!$G$2:$G${last_r},A{r_num}),0)",
        )
        ws_mat.cell(
            r_num,
            10,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AC$2:$AC${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            11,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AA$2:$AA${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            12,
            f"=IF(C{r_num}>0,MINIFS(Daily_Observations!$AA$2:$AA${last_r},Daily_Observations!$G$2:$G${last_r},A{r_num}),0)",
        )
        ws_mat.cell(
            r_num,
            13,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AB$2:$AB${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            14,
            f'=IF(C{r_num}>0,COUNTIFS(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AB$2:$AB${last_r},">0")/C{r_num},0)',
        )
        ws_mat.cell(
            r_num,
            15,
            f'=IF(C{r_num}>0,COUNTIFS(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AB$2:$AB${last_r},"<0")/C{r_num},0)',
        )
        ws_mat.cell(
            r_num,
            16,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AD$2:$AD${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            17,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AE$2:$AE${last_r}),0)",
        )
        ws_mat.cell(
            r_num,
            18,
            f"=IF(C{r_num}>0,AVERAGEIF(Daily_Observations!$G$2:$G${last_r},A{r_num},Daily_Observations!$AG$2:$AG${last_r}),0)",
        )
        ws_mat.cell(r_num, 19, f"=Q{r_num}-R{r_num}")

    mon_headers = [
        "Month",
        "Active_Days",
        "Avg_High_%",
        "Avg_Low_%",
        "Avg_Close_%",
        "Avg_VIX",
        "Avg_Opening_IV_%",
        "Avg_Opening_RV_%",
    ]
    for c_idx, h_name in enumerate(mon_headers, start=1):
        cell = ws_mon.cell(1, c_idx, h_name)
        cell.fill = navy_fill
        cell.font = hdr_font

    for idx_m, m_str in enumerate(months_sorted, start=2):
        ws_mon.cell(idx_m, 1, m_str)
        ws_mon.cell(
            idx_m,
            2,
            f"=COUNTIFS(Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1)",
        )
        ws_mon.cell(
            idx_m,
            3,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$Z$2:$Z${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )
        ws_mon.cell(
            idx_m,
            4,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$AA$2:$AA${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )
        ws_mon.cell(
            idx_m,
            5,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$AB$2:$AB${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )
        ws_mon.cell(
            idx_m,
            6,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$AD$2:$AD${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )
        ws_mon.cell(
            idx_m,
            7,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$AE$2:$AE${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )
        ws_mon.cell(
            idx_m,
            8,
            f"=IF(B{idx_m}>0,AVERAGEIFS(Daily_Observations!$AG$2:$AG${last_r},Daily_Observations!$C$2:$C${last_r},A{idx_m},Daily_Observations!$AJ$2:$AJ${last_r},1),0)",
        )

    for ws in wb.worksheets:
        for c_idx in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = 22

    try:
        wb.save(out_path)
        saved_path = out_path
    except PermissionError:
        ts = dt.datetime.now().strftime("%H%M%S")
        saved_path = out_path.replace(".xlsx", f"_{ts}.xlsx")
        wb.save(saved_path)
        print(
            f"[WARN] '{out_path}' was open in Excel; saved instead to '{saved_path}'",
            flush=True,
        )

    print(
        f"\n[SAVED] SENSEX 4-Sheet Dynamic Excel Report ({n_rows} sessions: "
        f"{df_obs['Date'].min()} -> {df_obs['Date'].max()}) -> {saved_path}",
        flush=True,
    )


def main() -> None:
    fyers = get_fyers_client()
    df_obs = build_sensex_dataset(fyers)
    if df_obs.empty:
        print("[ERROR] No SENSEX observations built.", flush=True)
        return
    export_four_sheet_workbook(df_obs, OUTPUT_XLSX)


if __name__ == "__main__":
    main()
