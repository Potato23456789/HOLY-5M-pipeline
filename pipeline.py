"""
Trading Pipeline
Run: python pipeline.py

1. Scan all symbols for EMA50/MA200 crossovers on 5m data (today, GMT+7)
2. For each crossover, check 2H/4H/8H confluence (MACD, RSI-EMA, RSI)
3. Send BULLISH / BEARISH signals to Telegram
"""

import os
import sys
import json
import time
import urllib.request
from datetime import datetime, timedelta
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

import pytz
import yfinance as yf
import pandas as pd
import numpy as np
from dotenv import load_dotenv

load_dotenv()

TELEGRAM_TOKEN   = os.getenv("TELEGRAM_BOT_TOKEN")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID")

TZ_GMT7 = pytz.timezone("Asia/Ho_Chi_Minh")

# ── SYMBOLS ──────────────────────────────────────────────────────────────────

SYMBOLS = {
    "AUDCAD": "AUDCAD=X", "AUDCHF": "AUDCHF=X", "AUDEUR": "EURAUD=X",
    "AUDGBP": "GBPAUD=X", "AUDJPY": "AUDJPY=X", "AUDNZD": "AUDNZD=X",
    "AUDUSD": "AUDUSD=X", "XBRUSD": "BZ=F",     "BTCUSD": "BTC-USD",
    "CADCHF": "CADCHF=X", "CADEUR": "EURCAD=X", "CADGBP": "GBPCAD=X",
    "CADJPY": "CADJPY=X", "CADNZD": "NZDCAD=X", "CADUSD": "USDCAD=X",
    "CHFCAD": "CADCHF=X", "CHFEUR": "EURCHF=X", "CHFGBP": "GBPCHF=X",
    "CHFJPY": "CHFJPY=X", "CHFNZD": "NZDCHF=X", "CHFUSD": "USDCHF=X",
    "EURGBP": "EURGBP=X", "EURJPY": "EURJPY=X", "EURNZD": "EURNZD=X",
    "EURUSD": "EURUSD=X", "GBPJPY": "GBPJPY=X", "GBPNZD": "GBPNZD=X",
    "GBPUSD": "GBPUSD=X", "JPYNZD": "NZDJPY=X", "JPYUSD": "USDJPY=X",
    "NZDUSD": "NZDUSD=X", "XAGUSD": "SI=F",     "XAUUSD": "GC=F",
}

EMA_FAST  = 50
EMA_SLOW  = 200
MA_PERIOD = 200

# ── INDICATOR SETTINGS (from signal_analyzer) ────────────────────────────────

MACD_FAST         = 10
MACD_SLOW         = 20
MACD_SIGNAL_P     = 9
RSI_LENGTH        = 14
EMA_OF_RSI_LENGTH = 9
RMA_LENGTH        = 14

LOOKBACK_DAYS = 90

# ── STEP 1: EMA CROSSOVER SCAN ───────────────────────────────────────────────

def detect_crossovers(df, label, target_date_str):
    if df is None or df.empty or len(df) < MA_PERIOD:
        return []

    close    = df["Close"].squeeze()
    ema_fast = close.ewm(span=EMA_FAST, adjust=False).mean()
    ma200    = close.rolling(window=MA_PERIOD).mean()

    prev_ema_fast = ema_fast.shift(1)
    prev_ma200    = ma200.shift(1)

    cross_up   = (prev_ema_fast < prev_ma200) & (ema_fast >= ma200)
    cross_down = (prev_ema_fast > prev_ma200) & (ema_fast <= ma200)

    events = []
    for direction, mask in [("BULLISH", cross_up), ("BEARISH", cross_down)]:
        for ts in close.index[mask]:
            ts_gmt7 = (
                pd.Timestamp(ts).tz_convert(TZ_GMT7)
                if pd.Timestamp(ts).tzinfo
                else pd.Timestamp(ts, tz="UTC").tz_convert(TZ_GMT7)
            )
            if not ts_gmt7.strftime("%Y-%m-%d") == target_date_str:
                continue
            events.append({
                "symbol":    label,
                "ts_gmt7":   ts_gmt7,
                "direction": direction,
            })
    return events


def run_ema_scan(target_date):
    date_str  = target_date.strftime("%Y-%m-%d")
    start_str = (target_date - timedelta(days=10)).strftime("%Y-%m-%d")
    end_str   = (target_date + timedelta(days=1)).strftime("%Y-%m-%d")

    print(f"Scanning EMA crossovers for {date_str} (GMT+7)...")
    all_events = []

    for label, ticker in SYMBOLS.items():
        try:
            df = yf.download(ticker, start=start_str, end=end_str,
                             interval="5m", progress=False, auto_adjust=True)
            if df.empty:
                continue
            if isinstance(df.columns, pd.MultiIndex):
                df.columns = df.columns.get_level_values(0)
            df.index = pd.to_datetime(df.index)
            if df.index.tz is None:
                df.index = df.index.tz_localize("UTC")
            else:
                df.index = df.index.tz_convert("UTC")

            events = detect_crossovers(df, label, date_str)
            all_events.extend(events)
            if events:
                for e in events:
                    print(f"  {label:<10} {e['ts_gmt7'].strftime('%H:%M')}  {e['direction']}")
        except Exception as ex:
            print(f"  {label:<10} ERROR: {ex}")

    print(f"  Total crossovers: {len(all_events)}\n")
    return all_events


# ── STEP 2: CONFLUENCE CHECK ─────────────────────────────────────────────────

def calc_rsi(close, length=14):
    delta    = close.diff()
    gain     = delta.clip(lower=0)
    loss     = -delta.clip(upper=0)
    avg_gain = gain.ewm(alpha=1/length, min_periods=length, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1/length, min_periods=length, adjust=False).mean()
    rs       = avg_gain / avg_loss.replace(0, np.nan)
    return 100 - (100 / (1 + rs))

def calc_ema(series, length):
    return series.ewm(span=length, adjust=False).mean()

def calc_sma(series, length):
    return series.rolling(window=length).mean()

def calc_macd_direction(close):
    macd_line   = calc_ema(close, MACD_FAST) - calc_ema(close, MACD_SLOW)
    signal_line = calc_ema(macd_line, MACD_SIGNAL_P)
    return (macd_line > signal_line).astype(int)

def resample_1h_to(df_1h, hours):
    return df_1h.resample(f"{hours}h", closed="left", label="left").agg({
        "Open": "first", "High": "max", "Low": "min",
        "Close": "last", "Volume": "sum"
    }).dropna(subset=["Close"])


def check_confluence(symbol, ticker, triggers, file_date_str):
    end   = datetime.strptime(file_date_str, "%Y-%m-%d") + timedelta(days=1)
    start = end - timedelta(days=LOOKBACK_DAYS)

    try:
        df = yf.download(ticker, start=start, end=end, interval="1h",
                         progress=False, auto_adjust=True)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)
        if df.empty or "Close" not in df.columns:
            return []
    except Exception:
        return []

    df_2h = resample_1h_to(df, 2)
    df_4h = resample_1h_to(df, 4)
    df_8h = resample_1h_to(df, 8)

    macd_dir      = calc_macd_direction(df_2h["Close"])
    rsi_4h        = calc_rsi(df_4h["Close"], RSI_LENGTH)
    ema_rsi_4h    = calc_ema(rsi_4h, EMA_OF_RSI_LENGTH)
    rma_4h        = calc_sma(rsi_4h, RMA_LENGTH)
    ema_above_rma = (ema_rsi_4h > rma_4h).astype(int)
    rsi_8h        = calc_rsi(df_8h["Close"], RSI_LENGTH)
    ema_rsi_8h    = calc_ema(rsi_8h, EMA_OF_RSI_LENGTH)
    rsi_above_ema = (rsi_8h > ema_rsi_8h).astype(int)

    rows = []
    for t in triggers:
        ts = t["ts_gmt7"].tz_convert("UTC")
        if not df_2h.index.tz:
            ts = ts.tz_localize(None)

        m  = macd_dir.get(ts.floor("2h"))
        er = ema_above_rma.get(ts.floor("4h"))
        re = rsi_above_ema.get(ts.floor("8h"))

        macd_lbl = "CU" if m == 1 else ("CD" if m == 0 else "N/A")
        er_lbl   = "ABOVE" if er == 1 else ("BELOW" if er == 0 else "N/A")
        re_lbl   = "ABOVE" if re == 1 else ("BELOW" if re == 0 else "N/A")

        if None not in (m, er, re) and "N/A" not in (macd_lbl, er_lbl, re_lbl):
            combo = "BULLISH" if (m == 1 and re == 1) else ("BEARISH" if (m == 0 and re == 0) else "MIXED")
        else:
            combo = "INCOMPLETE"

        rows.append({
            "symbol":    symbol,
            "time":      t["ts_gmt7"].strftime("%H:%M"),
            "direction": t["direction"],
            "2H_MACD":   macd_lbl,
            "4H_EMA_RMA": er_lbl,
            "8H_RSI_EMA": re_lbl,
            "combo":     combo,
        })
    return rows


def run_confluence(events, file_date_str):
    print("Checking multi-timeframe confluence...")
    by_symbol = defaultdict(list)
    for e in events:
        by_symbol[e["symbol"]].append(e)

    results = []
    for symbol, triggers in by_symbol.items():
        ticker = SYMBOLS.get(symbol)
        if not ticker:
            continue
        rows = check_confluence(symbol, ticker, triggers, file_date_str)
        results.extend(rows)

    return results


# ── STEP 3: TELEGRAM ─────────────────────────────────────────────────────────

def send_telegram(text):
    url  = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    data = json.dumps({"chat_id": TELEGRAM_CHAT_ID, "text": text, "parse_mode": "HTML"}).encode()
    req  = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"})
    urllib.request.urlopen(req)


def fmt_row(r):
    v2 = "1" if r["2H_MACD"] == "CU" else "0"
    v4 = "1" if r["4H_EMA_RMA"] == "ABOVE" else "0"
    v8 = "1" if r["8H_RSI_EMA"] == "ABOVE" else "0"
    return f"  {r['symbol']:<10} {r['time']}  {v2}  {v4}  {v8}"


def format_message(results, date_str):
    bullish = sorted([r for r in results if r["combo"] == "BULLISH"], key=lambda r: r["time"])
    bearish = sorted([r for r in results if r["combo"] == "BEARISH"], key=lambda r: r["time"])

    lines = [f"<b>HOLY_5M — {date_str}</b>"]

    if bullish:
        lines.append("\nBULLISH:")
        for r in bullish:
            lines.append(fmt_row(r))

    if bearish:
        lines.append("\nBEARISH:")
        for r in bearish:
            lines.append(fmt_row(r))

    if not bullish and not bearish:
        lines.append("\nNo BULLISH or BEARISH setups found today.")

    return "\n".join(lines)


def export_xlsx(results, date_str):
    path = os.path.join(os.path.dirname(__file__), "alerts", f"holy5m_{date_str}.xlsx")
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "HOLY_5M"

    headers = ["Symbol", "Time", "Combo", "2H", "4H", "8H"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font      = Font(bold=True)
        cell.fill      = PatternFill("solid", fgColor="1F4E79")
        cell.font      = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")

    sorted_results = sorted(
        [r for r in results if r["combo"] in ("BULLISH", "BEARISH")],
        key=lambda r: r["symbol"]
    )
    for r in sorted_results:
        v2 = "1" if r["2H_MACD"] == "CU" else "0"
        v4 = "1" if r["4H_EMA_RMA"] == "ABOVE" else "0"
        v8 = "1" if r["8H_RSI_EMA"] == "ABOVE" else "0"
        ws.append([r["symbol"], r["time"], r["combo"], v2, v4, v8])

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 12

    wb.save(path)
    print(f"XLSX saved: {path}")
    return path


def export_pdf(results, date_str):
    path = os.path.join(os.path.dirname(__file__), "alerts", f"holy5m_{date_str}.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4)
    styles = getSampleStyleSheet()
    story  = []

    story.append(Paragraph(f"HOLY_5M — {date_str}", styles["Title"]))
    story.append(Spacer(1, 12))

    sorted_results = sorted(
        [r for r in results if r["combo"] in ("BULLISH", "BEARISH")],
        key=lambda r: r["symbol"]
    )

    data = [["Symbol", "Time", "Combo", "2H", "4H", "8H"]]
    for r in sorted_results:
        v2 = "1" if r["2H_MACD"] == "CU" else "0"
        v4 = "1" if r["4H_EMA_RMA"] == "ABOVE" else "0"
        v8 = "1" if r["8H_RSI_EMA"] == "ABOVE" else "0"
        data.append([r["symbol"], r["time"], r["combo"], v2, v4, v8])

    table = Table(data, colWidths=[90, 60, 80, 40, 40, 40])
    table.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, 0),  colors.HexColor("#1F4E79")),
        ("TEXTCOLOR",   (0, 0), (-1, 0),  colors.white),
        ("FONTNAME",    (0, 0), (-1, 0),  "Helvetica-Bold"),
        ("ALIGN",       (0, 0), (-1, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EBF3FB")]),
        ("GRID",        (0, 0), (-1, -1), 0.5, colors.grey),
    ]))
    story.append(table)
    doc.build(story)
    print(f"PDF saved: {path}")
    return path


# ── DEDUP ────────────────────────────────────────────────────────────────────

def state_path(date_str):
    return os.path.join(os.path.dirname(__file__), "alerts", f"sent_{date_str}.json")

def load_sent(date_str):
    path = state_path(date_str)
    if os.path.exists(path):
        with open(path) as f:
            return set(json.load(f))
    return set()

def save_sent(date_str, sent):
    path = state_path(date_str)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w") as f:
        json.dump(list(sent), f)

def signal_id(r):
    return f"{r['symbol']}_{r['time']}"


# ── MAIN ─────────────────────────────────────────────────────────────────────

def main():
    today_gmt7 = datetime.now(TZ_GMT7).date()
    date_str   = today_gmt7.strftime("%Y-%m-%d")

    sent = load_sent(date_str)

    # Step 1: EMA scan
    events = run_ema_scan(today_gmt7)

    if not events:
        print("No crossovers found.")
        return

    # Step 2: Confluence
    results = run_confluence(events, date_str)

    # Step 3: Dedup — only new signals
    new_results = [r for r in results if signal_id(r) not in sent]
    if not new_results:
        print("No new signals since last run.")
        return

    # Step 4: Send
    msg = format_message(new_results, date_str)
    print("\n" + msg)
    send_telegram(msg)
    print("\nSent to Telegram.")

    # Step 5: Export XLSX + PDF (all signals for the day, not just new ones)
    export_xlsx(results, date_str)
    export_pdf(results, date_str)

    # Step 6: Update state
    for r in new_results:
        sent.add(signal_id(r))
    save_sent(date_str, sent)


if __name__ == "__main__":
    main()
