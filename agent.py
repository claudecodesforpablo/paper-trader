#!/usr/bin/env python3
"""
Claude Paper-Trading Agent
==========================
Holt Marktdaten von Alpaca (Paper-Account, Fake-Geld), lässt Claude per API
entscheiden (kaufen / verkaufen / nichts tun), führt die Orders im Paper-Account
aus und loggt ALLES in eine Excel-Datei (trading_log.xlsx).

Nutzung:
    python agent.py --once              # ein Durchlauf (z.B. per Cron / Aufgabenplanung)
    python agent.py --loop --hours 4    # läuft dauerhaft, alle 4 Stunden ein Durchlauf
    python agent.py --loop --days 60    # stoppt nach 60 Tagen

Keys stehen in der Datei .env (siehe .env.example). NIEMALS Keys in Chats schicken.
"""
import argparse
import datetime as dt
import json
import os
import sys
import time

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill

# --------------------------------------------------------------------------
# EINSTELLUNGEN – hier kannst du drehen
# --------------------------------------------------------------------------
WATCHLIST = [
    "GLD",       # Gold-ETF (nur US-Börsenzeiten)
    "BTC/USD",   # Bitcoin (24/7)
    "ETH/USD",   # Ethereum (24/7)
    "TSLA",      # volatile Aktie
    "NVDA",      # volatile Aktie
]
MAX_POSITION_PCT = 0.25   # max. 25 % des Equity pro Symbol
STOP_LOSS_PCT = 0.10      # automatischer Verkauf bei -10 % auf die Position
MIN_ORDER_USD = 50        # kleinere Orders werden ignoriert
CASH_BUFFER_PCT = 0.05    # 5 % Cash bleibt immer übrig
MODEL = os.environ.get("CLAUDE_MODEL", "claude-sonnet-5-5")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "trading_log.xlsx")
STATE_PATH = os.path.join(BASE_DIR, "agent_state.json")
JSONL_PATH = os.path.join(BASE_DIR, "decisions.jsonl")  # Rohlog als Backup

TRADES_HEADERS = ["Zeit", "Symbol", "Seite", "Menge", "Fill-Preis", "Betrag USD",
                  "Einstiegspreis", "Realisierter G/V $", "G/V %", "Grund", "Order-ID", "Status"]
DECISION_HEADERS = ["Zeit", "Symbol", "Kurs", "Aktion", "Betrag USD", "Konfidenz",
                    "Begründung", "Ausstiegsplan", "Ausführung"]


# --------------------------------------------------------------------------
# Hilfsfunktionen
# --------------------------------------------------------------------------
def load_env():
    path = os.path.join(BASE_DIR, ".env")
    if os.path.exists(path):
        for line in open(path, encoding="utf-8"):
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


try:  # Zeiten in deutscher Zeit, auch wenn das Script auf einem Server (UTC) läuft
    from zoneinfo import ZoneInfo
    TZ = ZoneInfo("Europe/Berlin")
except Exception:
    TZ = None

PENDING_MSGS = []  # Nachrichten, die am Ende des Laufs per Telegram rausgehen


def now_dt():
    return dt.datetime.now(TZ) if TZ else dt.datetime.now()


def now():
    return now_dt().strftime("%Y-%m-%d %H:%M")


def tg_send(text):
    """Schickt eine Nachricht an dein Handy (Telegram). Ohne Token passiert nichts."""
    token, chats = os.environ.get("TELEGRAM_BOT_TOKEN"), os.environ.get("TELEGRAM_CHAT_ID")
    if not token or not chats:
        return
    # TELEGRAM_CHAT_ID darf mehrere Empfänger enthalten, getrennt durch Komma (Personen, Gruppen, Kanäle)
    for chat in [c.strip() for c in chats.split(",") if c.strip()]:
        try:
            r = requests.post(f"https://api.telegram.org/bot{token}/sendMessage",
                              json={"chat_id": chat, "text": text[:4000]}, timeout=15)
            if r.status_code >= 400:
                print(f"Telegram-Fehler bei {chat}: {r.status_code} {r.text[:200]}")
        except Exception as e:
            print(f"Telegram nicht erreichbar ({chat}): {e}")


def telegram_setup():
    """Hilfe beim Einrichten: zeigt deine Chat-ID und schickt eine Test-Nachricht."""
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    if not token:
        sys.exit("TELEGRAM_BOT_TOKEN fehlt in der .env")
    r = requests.get(f"https://api.telegram.org/bot{token}/getUpdates", timeout=15).json()
    chats = {}
    for u in r.get("result", []):
        m = u.get("message") or u.get("channel_post") or u.get("my_chat_member")
        if m and "chat" in m:
            c = m["chat"]
            chats[c["id"]] = c.get("title") or c.get("username") or c.get("first_name") or "?"
    if not chats:
        sys.exit("Keine Nachricht gefunden. Schreib deinem Bot (oder poste in deiner Gruppe/deinem Kanal) "
                 "etwas und starte den Befehl nochmal.")
    print("Gefundene Chats:")
    for cid, name in chats.items():
        print(f"  {cid}   ({name})")
    print("Trag die gewünschten IDs in die .env ein, mehrere getrennt durch Komma, z.B. "
          "TELEGRAM_CHAT_ID=123456,-1001234567890")
    os.environ["TELEGRAM_CHAT_ID"] = ",".join(str(c) for c in chats)
    tg_send("✅ Trading-Bot verbunden. Ab jetzt kommen hier die Trades.")


def maybe_daily_summary(state, equity, positions_list, marktsicht):
    """Einmal am Abend (ab 20 Uhr): Tagesbericht aufs Handy."""
    t = now_dt()
    today = t.strftime("%Y-%m-%d")
    if t.hour < 20 or state.get("last_summary") == today:
        return
    start = state["start_equity"]
    prev = state.get("equity_last_summary") or start
    pos = "\n".join(f"• {p['symbol']}: {f(p['market_value']):,.0f} $ ({f(p['unrealized_plpc']) * 100:+.1f} %)"
                    for p in positions_list) or "keine"
    text = (f"📊 Tagesbericht {today}\n"
            f"Equity: {equity:,.2f} $\n"
            f"Seit gestern: {equity - prev:+,.2f} $\n"
            f"Seit Start: {equity - start:+,.2f} $ ({(equity / start - 1) * 100:+.2f} %)\n"
            f"Trades heute: {state.get('trades_today', 0)}\n\nPositionen:\n{pos}")
    if marktsicht:
        text += f"\n\nClaudes Marktsicht: {marktsicht}"
    tg_send(text)
    state["last_summary"], state["equity_last_summary"], state["trades_today"] = today, equity, 0


def norm(sym):
    return sym.replace("/", "")


def is_crypto(sym):
    return "/" in sym


def f(x, default=0.0):
    try:
        return float(x)
    except (TypeError, ValueError):
        return default


def sma(vals, n):
    return sum(vals[-n:]) / n if len(vals) >= n else None


def rsi(closes, n=14):
    if len(closes) < n + 1:
        return None
    gains, losses = [], []
    for a, b in zip(closes[-n - 1:-1], closes[-n:]):
        d = b - a
        gains.append(max(d, 0))
        losses.append(max(-d, 0))
    ag, al = sum(gains) / n, sum(losses) / n
    if al == 0:
        return 100.0
    return round(100 - 100 / (1 + ag / al), 1)


def pct_change(closes, days):
    if len(closes) <= days:
        return None
    return round((closes[-1] / closes[-1 - days] - 1) * 100, 2)


def load_state():
    if os.path.exists(STATE_PATH):
        return json.load(open(STATE_PATH, encoding="utf-8"))
    return {"started": dt.datetime.now().isoformat(), "start_equity": None,
            "tokens_in": 0, "tokens_out": 0, "history": []}


def save_state(state):
    json.dump(state, open(STATE_PATH, "w", encoding="utf-8"), indent=2, ensure_ascii=False)


# --------------------------------------------------------------------------
# Alpaca (Paper) – reine REST-Aufrufe
# --------------------------------------------------------------------------
class Alpaca:
    TRADE = "https://paper-api.alpaca.markets/v2"
    DATA = "https://data.alpaca.markets"

    def __init__(self, key, secret):
        self.h = {"APCA-API-KEY-ID": key, "APCA-API-SECRET-KEY": secret}

    def _req(self, method, url, **kw):
        r = requests.request(method, url, headers=self.h, timeout=30, **kw)
        if r.status_code >= 400:
            raise RuntimeError(f"{method} {url} -> {r.status_code}: {r.text[:300]}")
        return r.json() if r.text else {}

    def account(self):
        return self._req("GET", f"{self.TRADE}/account")

    def clock(self):
        return self._req("GET", f"{self.TRADE}/clock")

    def positions(self):
        return self._req("GET", f"{self.TRADE}/positions")

    def order(self, order_id):
        return self._req("GET", f"{self.TRADE}/orders/{order_id}")

    def bars(self, symbol, days=120):
        start = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=days)).strftime("%Y-%m-%dT00:00:00Z")
        if is_crypto(symbol):
            url = f"{self.DATA}/v1beta3/crypto/us/bars"
            params = {"symbols": symbol, "timeframe": "1Day", "start": start, "limit": 1000}
        else:
            url = f"{self.DATA}/v2/stocks/bars"
            params = {"symbols": symbol, "timeframe": "1Day", "start": start, "limit": 1000,
                      "feed": "iex", "adjustment": "raw"}
        return self._req("GET", url, params=params).get("bars", {}).get(symbol, [])

    def latest_price(self, symbol):
        if is_crypto(symbol):
            url = f"{self.DATA}/v1beta3/crypto/us/latest/trades"
        else:
            url = f"{self.DATA}/v2/stocks/trades/latest"
        params = {"symbols": symbol}
        if not is_crypto(symbol):
            params["feed"] = "iex"
        t = self._req("GET", url, params=params).get("trades", {}).get(symbol)
        return f(t["p"]) if t else None

    def news(self, symbol, limit=5):
        try:
            r = self._req("GET", f"{self.DATA}/v1beta1/news",
                          params={"symbols": norm(symbol), "limit": limit, "sort": "desc"})
            return [f"{n.get('created_at', '')[:10]}: {n.get('headline', '')}" for n in r.get("news", [])]
        except Exception:
            return []

    def submit(self, symbol, side, qty=None, notional=None):
        body = {"symbol": symbol, "side": side, "type": "market",
                "time_in_force": "gtc" if is_crypto(symbol) else "day"}
        if notional is not None:
            body["notional"] = f"{notional:.2f}"
        else:
            body["qty"] = f"{qty:.9f}".rstrip("0").rstrip(".") if is_crypto(symbol) else f"{qty:.6f}"
        return self._req("POST", f"{self.TRADE}/orders", json=body)

    def close_position(self, symbol):
        return self._req("DELETE", f"{self.TRADE}/positions/{norm(symbol)}")


def wait_for_fill(alp, order, seconds=20):
    """Wartet kurz, bis die Order ausgeführt ist (Market-Orders gehen meist sofort durch)."""
    end = time.time() + seconds
    while order.get("status") not in ("filled", "canceled", "rejected", "expired") and time.time() < end:
        time.sleep(1.5)
        order = alp.order(order["id"])
    return order


# --------------------------------------------------------------------------
# Claude
# --------------------------------------------------------------------------
SYSTEM_PROMPT = """Du bist ein Trading-Agent in einem PAPER-Account (Fake-Geld, Lernexperiment über 1-2 Monate).
Ziel: möglichst hohe Rendite. Hohes Risiko ist ausdrücklich erlaubt – aber du bist diszipliniert, nicht wild.

Regeln:
- Nur Long: kaufen oder (vorhandene Positionen) verkaufen. Kein Short, kein Hebel.
- Max. {max_pos:.0f} % des Gesamt-Equity pro Symbol und {buffer:.0f} % Cash-Puffer – das erzwingt der Code.
- Bei -{sl:.0f} % auf eine Position verkauft der Code automatisch (Stop-Loss).
- "hold" ist oft richtig. Handle nur bei klarem Grund; jeder Trade kostet Spread und Nerven.
- Begründe jede Entscheidung konkret mit den gelieferten Zahlen (Trend, RSI, SMA, Nachrichten, Positionsstand).
  Erfinde keine Fakten und keine Nachrichten, die nicht in den Daten stehen.
- Bei einer offenen Position: sag, warum du sie hältst oder verkaufst, und nenne einen Ausstiegsplan.
- Du siehst deine letzten Entscheidungen – bleib konsistent oder erkläre, warum du deine Meinung änderst.
- Schreibe alles auf Deutsch.

Antworte AUSSCHLIESSLICH mit JSON, ohne Text drumherum:
{{"marktsicht": "2-3 Sätze",
  "entscheidungen": [
    {{"symbol": "GLD", "aktion": "buy|sell|hold",
      "anteil_equity_prozent": 0-25,   // nur bei buy: wie viel % vom Gesamt-Equity zusätzlich investieren
      "verkaufsanteil": 0-1,           // nur bei sell: 1 = ganze Position
      "konfidenz": 0-100,
      "begruendung": "...",
      "ausstiegsplan": "bei welchem Kurs / welcher Bedingung du wieder raus willst"}}
  ]}}
Gib für JEDES übergebene Symbol genau eine Entscheidung zurück.""".format(
    max_pos=MAX_POSITION_PCT * 100, buffer=CASH_BUFFER_PCT * 100, sl=STOP_LOSS_PCT * 100)


def ask_claude(payload, state):
    """Fragt Claude; bei kaputtem JSON bis zu 3 Versuche mit Hinweis auf das Format."""
    messages = [{"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
    last_err = None
    for attempt in range(3):
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": os.environ["ANTHROPIC_API_KEY"],
                     "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": MODEL, "max_tokens": 6000, "system": SYSTEM_PROMPT,
                  "messages": messages},
            timeout=180)
        if r.status_code >= 400:
            raise RuntimeError(f"Claude-API {r.status_code}: {r.text[:300]}")
        data = r.json()
        usage = data.get("usage", {})
        state["tokens_in"] += usage.get("input_tokens", 0)
        state["tokens_out"] += usage.get("output_tokens", 0)
        text = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
        try:
            return parse_json(text)
        except Exception as e:
            last_err = e
            print(f"JSON-Fehler (Versuch {attempt + 1}/3): {e}")
            messages = [messages[0],
                        {"role": "assistant", "content": text[:4000]},
                        {"role": "user", "content": "Dein JSON war ungültig (" + str(e)[:120] +
                         "). Antworte NUR mit einem gültigen JSON-Objekt im verlangten Format, "
                         "ohne Text davor oder danach, ohne Zeilenumbrüche in Strings, "
                         "ohne doppelte Anführungszeichen innerhalb von Texten, Begründungen kurz halten."}]
    raise ValueError(f"Claude lieferte 3x kaputtes JSON: {last_err}")


def parse_json(text):
    a, b = text.find("{"), text.rfind("}")
    if a < 0 or b < 0:
        raise ValueError(f"Keine JSON-Antwort von Claude: {text[:200]}")
    raw = text[a:b + 1]
    try:
        return json.loads(raw, strict=False)
    except json.JSONDecodeError:
        import re
        fixed = re.sub(r",\s*([}\]])", r"\1", raw)  # überflüssige Kommas vor } oder ]
        return json.loads(fixed, strict=False)


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")


def style_header(ws, widths):
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = "A2"


def open_workbook():
    if os.path.exists(EXCEL_PATH):
        return load_workbook(EXCEL_PATH)
    wb = Workbook()
    ws = wb.active
    ws.title = "Übersicht"
    wd = wb.create_sheet("Entscheidungen")
    wd.append(DECISION_HEADERS)
    style_header(wd, [17, 10, 11, 11, 12, 10, 70, 45, 40])
    wt = wb.create_sheet("Trades")
    wt.append(TRADES_HEADERS)
    style_header(wt, [17, 10, 8, 14, 12, 12, 14, 16, 9, 60, 38, 12])
    green, red = Font(color="1B7F3B", bold=True), Font(color="C0392B", bold=True)
    for col in ("H", "I"):
        rng = f"{col}2:{col}5000"
        wt.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=green))
        wt.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=red))
    wp = wb.create_sheet("Portfolio")
    wp.append(["Zeit", "Equity", "Cash", "G/V seit Start $", "G/V seit Start %", "Offene Positionen",
               "Marktsicht Claude", "Tokens in (kum.)", "Tokens out (kum.)"]
              + [f"Kurs {s}" for s in WATCHLIST])
    style_header(wp, [17, 13, 13, 15, 14, 45, 70, 14, 14] + [12] * len(WATCHLIST))
    wpos = wb.create_sheet("Positionen")
    wpos.append(["Symbol", "Menge", "Einstieg", "Aktueller Kurs", "Marktwert", "Unrealisiert $", "Unrealisiert %"])
    style_header(wpos, [10, 14, 12, 14, 13, 14, 14])
    return wb


def wrap_new_row(ws):
    for c in ws[ws.max_row]:
        c.alignment = Alignment(wrap_text=True, vertical="top")


def save_workbook(wb):
    try:
        wb.save(EXCEL_PATH)
    except PermissionError:
        alt = EXCEL_PATH.replace(".xlsx", f"_backup_{int(time.time())}.xlsx")
        wb.save(alt)
        print(f"! trading_log.xlsx ist offen/gesperrt – gespeichert als {alt}. "
              f"Excel schließen, dann Backup-Zeilen später nachtragen.")


def update_overview(wb, state, equity):
    ws = wb["Übersicht"]
    start = state["start_equity"] or equity
    rows = [
        ("Experiment gestartet", state["started"][:16].replace("T", " ")),
        ("Letzter Lauf", now()),
        ("Start-Equity $", round(start, 2)),
        ("Aktuelles Equity $", round(equity, 2)),
        ("Gesamt G/V $", round(equity - start, 2)),
        ("Gesamt G/V %", round((equity / start - 1) * 100, 2) if start else 0),
        ("Realisierter G/V aus Verkäufen $", "=SUM(Trades!H2:H5000)"),
        ("Anzahl Verkäufe", "=COUNT(Trades!H2:H5000)"),
        ("Gewinnquote Verkäufe", '=IFERROR(COUNTIF(Trades!H2:H5000,">0")/COUNT(Trades!H2:H5000),"-")'),
        ("Claude-Tokens in / out", f"{state['tokens_in']} / {state['tokens_out']}"),
        ("Modell", MODEL),
    ]
    for r, (k, v) in enumerate(rows, 1):
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v)
    ws["B9"].number_format = "0%"
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 22
    if not ws._charts:
        ch = LineChart()
        ch.title, ch.height, ch.width = "Equity-Verlauf", 8, 18
        wp = wb["Portfolio"]
        ch.add_data(Reference(wp, min_col=2, min_row=1, max_row=2000), titles_from_data=True)
        ch.set_categories(Reference(wp, min_col=1, min_row=2, max_row=2000))
        ws.add_chart(ch, "D2")


def log_trade(wb, *, symbol, side, qty, fill, entry, reason, order_id, status):
    amount = qty * fill if (qty and fill) else None
    pl = pl_pct = None
    if side == "sell" and fill and entry:
        pl = round((fill - entry) * qty, 2)
        pl_pct = round((fill / entry - 1) * 100, 2)
    wb["Trades"].append([now(), symbol, side, qty, fill, round(amount, 2) if amount else None,
                         entry, pl, pl_pct, reason, order_id, status])
    wrap_new_row(wb["Trades"])
    msg = f"{'🟢 KAUF' if side == 'buy' else '🔴 VERKAUF'} {symbol}"
    if qty and fill:
        msg += f"\n{qty:.6g} Stück @ {fill:,.2f} $ (≈ {qty * fill:,.0f} $)"
    elif status != "filled":
        msg += f"\nStatus: {status}"
    if pl is not None:
        msg += f"\nG/V: {pl:+,.2f} $ ({pl_pct:+.1f} %)"
    msg += f"\nGrund: {str(reason)[:500]}"
    PENDING_MSGS.append(msg)


def reconcile_pending(alp, wb):
    """Offene Orders (z.B. Aktie außerhalb der Börsenzeit) beim nächsten Lauf nachtragen."""
    ws = wb["Trades"]
    for row in ws.iter_rows(min_row=2):
        status, oid = row[11].value, row[10].value
        if not oid or status in ("filled", "canceled", "rejected", "expired"):
            continue
        try:
            o = alp.order(oid)
        except Exception:
            continue
        row[11].value = o.get("status")
        if o.get("status") == "filled":
            qty, fill = f(o.get("filled_qty")), f(o.get("filled_avg_price"))
            row[3].value, row[4].value, row[5].value = qty, fill, round(qty * fill, 2)
            entry = row[6].value
            if row[2].value == "sell" and entry:
                row[7].value = round((fill - entry) * qty, 2)
                row[8].value = round((fill / entry - 1) * 100, 2)


# --------------------------------------------------------------------------
# Ein Durchlauf
# --------------------------------------------------------------------------
def run_cycle(alp, state, claude=ask_claude):
    print(f"\n=== Lauf {now()} ===")
    wb = open_workbook()
    reconcile_pending(alp, wb)

    acct = alp.account()
    equity, cash = f(acct["equity"]), f(acct["cash"])
    if state["start_equity"] is None:
        state["start_equity"] = equity
    positions = {norm(p["symbol"]): p for p in alp.positions()}
    stocks_open = bool(alp.clock().get("is_open"))

    decisions_rows, trade_notes = [], []
    prices = {}

    # 1) Automatischer Stop-Loss
    stopped = []
    for sym in WATCHLIST:
        p = positions.get(norm(sym))
        if p and f(p.get("unrealized_plpc")) <= -STOP_LOSS_PCT:
            if not is_crypto(sym) and not stocks_open:
                continue
            entry, qty = f(p["avg_entry_price"]), f(p["qty"])
            try:
                o = wait_for_fill(alp, alp.close_position(sym))
                log_trade(wb, symbol=sym, side="sell", qty=f(o.get("filled_qty")) or qty,
                          fill=f(o.get("filled_avg_price")) or None, entry=entry,
                          reason=f"AUTOMATISCHER STOP-LOSS ({f(p['unrealized_plpc']) * 100:.1f} %)",
                          order_id=o.get("id"), status=o.get("status"))
                stopped.append(sym)
                trade_notes.append(f"Stop-Loss {sym}")
            except Exception as e:
                print(f"Stop-Loss {sym} fehlgeschlagen: {e}")
    if stopped:
        acct = alp.account()
        equity, cash = f(acct["equity"]), f(acct["cash"])
        positions = {norm(p["symbol"]): p for p in alp.positions()}

    # 2) Marktdaten sammeln
    sym_data, skipped = [], []
    for sym in WATCHLIST:
        if not is_crypto(sym) and not stocks_open:
            skipped.append(sym)
            continue
        try:
            bars = alp.bars(sym)
            closes = [f(b["c"]) for b in bars]
            if len(closes) < 5:
                raise ValueError("zu wenig Kursdaten")
            price = alp.latest_price(sym) or closes[-1]
            prices[sym] = price
            p = positions.get(norm(sym))
            sym_data.append({
                "symbol": sym, "kurs": round(price, 4),
                "aenderung_1t_%": pct_change(closes, 1), "aenderung_7t_%": pct_change(closes, 7),
                "aenderung_30t_%": pct_change(closes, 30),
                "rsi14": rsi(closes), "sma10": round(sma(closes, 10), 2) if sma(closes, 10) else None,
                "sma30": round(sma(closes, 30), 2) if sma(closes, 30) else None,
                "hoch_30t": round(max(closes[-30:]), 2), "tief_30t": round(min(closes[-30:]), 2),
                "letzte_15_schlusskurse": [round(c, 2) for c in closes[-15:]],
                "nachrichten": alp.news(sym),
                "position": ({"menge": f(p["qty"]), "einstieg": f(p["avg_entry_price"]),
                              "unrealisiert_%": round(f(p["unrealized_plpc"]) * 100, 2)} if p else None),
            })
        except Exception as e:
            print(f"Daten für {sym} fehlgeschlagen: {e}")
            decisions_rows.append([now(), sym, None, "–", None, None, "", "", f"Datenfehler: {e}"])

    for sym in skipped:
        decisions_rows.append([now(), sym, None, "–", None, None, "", "", "übersprungen: Börse geschlossen"])

    # 3) Claude entscheiden lassen
    marktsicht = ""
    if sym_data:
        payload = {
            "zeit": now(),
            "portfolio": {"equity": round(equity, 2), "cash": round(cash, 2),
                          "start_equity": round(state["start_equity"], 2),
                          "gesamt_gv_%": round((equity / state["start_equity"] - 1) * 100, 2)},
            "stop_loss_heute_ausgeloest": stopped,
            "deine_letzten_entscheidungen": state["history"][-8:],
            "symbole": sym_data,
        }
        try:
            result = claude(payload, state)
        except Exception as e:
            print(f"Claude-Aufruf fehlgeschlagen: {e}")
            PENDING_MSGS.append(f"⚠️ Claude-Aufruf fehlgeschlagen (kein Trade in diesem Lauf): {str(e)[:300]}")
            result = {"marktsicht": f"Fehler: {e}", "entscheidungen": []}
        marktsicht = result.get("marktsicht", "")
        by_sym = {d.get("symbol"): d for d in result.get("entscheidungen", [])}

        for sd in sym_data:
            sym = sd["symbol"]
            d = by_sym.get(sym, {"aktion": "hold", "begruendung": "(keine Angabe von Claude)"})
            action = str(d.get("aktion", "hold")).lower()
            if action not in ("buy", "sell", "hold"):
                action = "hold"
            reason, plan = d.get("begruendung", ""), d.get("ausstiegsplan", "")
            conf = d.get("konfidenz")
            amount, exec_note = None, "nichts getan"
            p = positions.get(norm(sym))
            price = prices[sym]

            try:
                if action == "buy" and sym in stopped:
                    exec_note = "blockiert: heute per Stop-Loss ausgestoppt (kein Rückkauf im selben Lauf)"
                elif action == "buy":
                    want = f(d.get("anteil_equity_prozent")) / 100 * equity
                    held = f(p["market_value"]) if p else 0.0
                    room = MAX_POSITION_PCT * equity - held
                    avail = cash - CASH_BUFFER_PCT * equity
                    amount = round(min(want, room, avail), 2)
                    if amount < MIN_ORDER_USD:
                        exec_note = f"blockiert: Betrag zu klein/Limit (gewünscht {want:.0f} $, Platz {room:.0f} $, Cash frei {avail:.0f} $)"
                        amount = None
                    else:
                        o = wait_for_fill(alp, alp.submit(sym, "buy", notional=amount))
                        qty, fill = f(o.get("filled_qty")), f(o.get("filled_avg_price")) or None
                        log_trade(wb, symbol=sym, side="buy", qty=qty or None, fill=fill, entry=None,
                                  reason=reason, order_id=o.get("id"), status=o.get("status"))
                        cash -= amount
                        exec_note = f"Kauf {o.get('status')}"
                        trade_notes.append(f"BUY {sym} {amount:.0f}$")
                elif action == "sell":
                    if not p:
                        exec_note = "blockiert: keine Position vorhanden"
                    else:
                        frac = min(max(f(d.get("verkaufsanteil"), 1.0), 0.0), 1.0)
                        qty_pos, entry = f(p["qty"]), f(p["avg_entry_price"])
                        amount = round(f(p["market_value"]) * frac, 2)
                        if amount < MIN_ORDER_USD and frac < 1:
                            exec_note = "blockiert: Verkaufsbetrag zu klein"
                            amount = None
                        else:
                            if frac >= 0.98:
                                o = alp.close_position(sym)
                            else:
                                o = alp.submit(sym, "sell", qty=qty_pos * frac)
                            o = wait_for_fill(alp, o)
                            qty = f(o.get("filled_qty")) or qty_pos * frac
                            fill = f(o.get("filled_avg_price")) or None
                            log_trade(wb, symbol=sym, side="sell", qty=qty, fill=fill, entry=entry,
                                      reason=reason, order_id=o.get("id"), status=o.get("status"))
                            exec_note = f"Verkauf {o.get('status')}"
                            trade_notes.append(f"SELL {sym} {frac * 100:.0f}%")
            except Exception as e:
                exec_note = f"FEHLER bei Order: {e}"
                print(exec_note)

            decisions_rows.append([now(), sym, round(price, 4), action.upper(), amount, conf,
                                   reason, plan, exec_note])
            state["history"].append({"zeit": now(), "symbol": sym, "aktion": action,
                                     "begruendung": str(reason)[:220], "ausgefuehrt": exec_note})

    # 4) Alles in Excel schreiben
    wd = wb["Entscheidungen"]
    for row in decisions_rows:
        wd.append(row)
        wrap_new_row(wd)
        with open(JSONL_PATH, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(dict(zip(DECISION_HEADERS, row)), ensure_ascii=False) + "\n")

    acct = alp.account()
    equity, cash = f(acct["equity"]), f(acct["cash"])
    positions_list = alp.positions()
    start = state["start_equity"]
    pos_text = "; ".join(f"{p['symbol']} {f(p['unrealized_plpc']) * 100:+.1f}%" for p in positions_list) or "keine"
    wp = wb["Portfolio"]
    wp.append([now(), round(equity, 2), round(cash, 2), round(equity - start, 2),
               round((equity / start - 1) * 100, 2), pos_text, marktsicht,
               state["tokens_in"], state["tokens_out"]] + [prices.get(s) for s in WATCHLIST])
    wrap_new_row(wp)

    wpos = wb["Positionen"]
    wpos.delete_rows(2, wpos.max_row)
    for p in positions_list:
        wpos.append([p["symbol"], f(p["qty"]), f(p["avg_entry_price"]), f(p["current_price"]),
                     f(p["market_value"]), f(p["unrealized_pl"]), round(f(p["unrealized_plpc"]) * 100, 2)])

    update_overview(wb, state, equity)
    save_workbook(wb)
    state["trades_today"] = state.get("trades_today", 0) + len(trade_notes)
    for m in PENDING_MSGS:
        tg_send(m)
    PENDING_MSGS.clear()
    if os.environ.get("TELEGRAM_HEARTBEAT", "1") == "1":  # in der Testphase: nach jedem Lauf kurz melden
        tg_send(f"✅ Lauf {now()[-5:]} Uhr: {', '.join(trade_notes) or 'nichts getan'}\n"
                f"Equity {equity:,.2f} $ ({equity - state['start_equity']:+,.2f} $ seit Start)")
    maybe_daily_summary(state, equity, positions_list, marktsicht)
    save_state(state)
    print(f"Equity {equity:,.2f} $ | Aktionen: {', '.join(trade_notes) or 'keine'}")
    return equity


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--once", action="store_true", help="ein Durchlauf")
    ap.add_argument("--loop", action="store_true", help="dauerhaft laufen")
    ap.add_argument("--hours", type=float, default=4, help="Abstand zwischen Läufen (loop)")
    ap.add_argument("--days", type=float, default=60, help="Laufzeit-Ende (loop)")
    ap.add_argument("--telegram-setup", action="store_true", help="Telegram verbinden / testen")
    args = ap.parse_args()

    load_env()
    if args.telegram_setup:
        telegram_setup()
        return
    for k in ("ALPACA_KEY", "ALPACA_SECRET", "ANTHROPIC_API_KEY"):
        if not os.environ.get(k):
            sys.exit(f"Fehlt: {k} (in .env eintragen, siehe .env.example)")
    alp = Alpaca(os.environ["ALPACA_KEY"], os.environ["ALPACA_SECRET"])
    state = load_state()

    if not args.loop:
        run_cycle(alp, state)
        return
    end = dt.datetime.fromisoformat(state["started"]) + dt.timedelta(days=args.days)
    while dt.datetime.now() < end:
        try:
            run_cycle(alp, state)
        except Exception as e:  # ein Fehler soll das Experiment nicht beenden
            print(f"Lauf fehlgeschlagen: {e}")
            tg_send(f"⚠️ Lauf fehlgeschlagen: {str(e)[:300]}")
        time.sleep(args.hours * 3600)
    print("Experiment-Laufzeit vorbei. Auswertung: trading_log.xlsx")


if __name__ == "__main__":
    main()
