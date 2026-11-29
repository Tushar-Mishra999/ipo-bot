"""Best-effort market snapshots for the daily static dashboard."""

import math
import re
from datetime import datetime
from zoneinfo import ZoneInfo

import requests
from bs4 import BeautifulSoup

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; ipo-bot/1.0)"}


def _index_quote(symbol, label):
    url = f"https://www.google.com/finance/quote/{symbol}?hl=en"
    response = requests.get(url, headers=HEADERS, timeout=15)
    response.raise_for_status()
    text = BeautifulSoup(response.text, "html.parser").get_text(" ", strip=True)
    match = re.search(rf"{re.escape(label)}\s+([\d,]+\.\d{{2}}).*?\b([A-Z][a-z]{{2}} \d{{1,2}}, \d{{1,2}}:\d{{2}}:\d{{2}}\s*[AP]M GMT\+5:30)", text)
    if not match:
        raise ValueError(f"Could not read {label} quote")
    return {"value": float(match.group(1).replace(",", "")), "as_of": match.group(2), "source": "Google Finance", "url": url}


def _bullion_quotes():
    url = "https://ibjarates.com/"
    response = requests.get(url, headers=HEADERS, timeout=15)
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    table = soup.find("table", id="TodayRatesTableDataYes")
    if table is None:
        # IBJA removes today's table on weekends and holidays, but keeps dated
        # AM and PM history tables. The later matching table contains PM rates.
        history = []
        for candidate in soup.find_all("table"):
            rows = candidate.find_all("tr")
            if not rows:
                continue
            headings = [cell.get_text(" ", strip=True) for cell in rows[0].find_all(["th", "td"])]
            if "999" not in headings or "Silver 999" not in headings:
                continue
            date_rows = []
            for row in rows[1:]:
                cells = [cell.get_text(" ", strip=True) for cell in row.find_all(["th", "td"])]
                if len(cells) <= headings.index("Silver 999") or not re.fullmatch(r"\d{2}/\d{2}/\d{4}", cells[0]):
                    continue
                try:
                    day = datetime.strptime(cells[0], "%d/%m/%Y")
                    gold = float(cells[headings.index("999")].replace(",", ""))
                    silver = float(cells[headings.index("Silver 999")].replace(",", ""))
                except ValueError:
                    continue
                date_rows.append((day, gold, silver))
            if date_rows:
                history.append(max(date_rows, key=lambda item: item[0]))
        if not history:
            raise ValueError("Could not find IBJA rates")
        day, gold, silver = max(enumerate(history), key=lambda item: (item[1][0], item[0]))[1]
        session = "PM" if len(history) > 1 else "AM"
        as_of = f'{day:%d %b %Y} · {session} rate'
        return {
            "gold": {"value": gold, "unit": "₹/10 g", "session": session, "as_of": as_of, "source": "IBJA", "url": url},
            "silver": {"value": silver, "unit": "₹/kg", "session": session, "as_of": as_of, "source": "IBJA", "url": url},
        }
    found = {}
    for row in table.find_all("tr"):
        cells = [cell.get_text(" ", strip=True) for cell in row.find_all(["th", "td"])]
        if not cells:
            continue
        for name, key, unit in (("Gold 999", "gold", "₹/10 g"), ("Silver 999", "silver", "₹/kg")):
            if cells[0] != name:
                continue
            values = [float(value.replace(",", "")) for value in cells[1:3] if re.fullmatch(r"[\d,]+(?:\.\d+)?", value)]
            if values:
                session = "PM" if len(values) > 1 else "AM"
                found[key] = {"value": values[-1], "unit": unit, "session": session,
                              "as_of": f'{datetime.now(ZoneInfo("Asia/Kolkata")):%d %b %Y} · {session} rate',
                              "source": "IBJA", "url": url}
    if len(found) != 2:
        raise ValueError("Could not read both IBJA rates")
    return found


def load_previous_snapshot(site_url):
    try:
        response = requests.get(f'{site_url.rstrip("/")}/market_snapshot.json',
                                headers={**HEADERS, "Cache-Control": "no-cache"}, timeout=10)
        response.raise_for_status()
        saved = response.json()
        return saved if isinstance(saved, dict) and isinstance(saved.get("quotes"), dict) else {}
    except (requests.RequestException, ValueError) as exc:
        print(f"Previous market snapshot unavailable: {exc}")
        return {}


def market_snapshot(previous=None):
    previous = previous or {}
    snapshot = {"fetched_at": datetime.now(ZoneInfo("Asia/Kolkata")).isoformat(timespec="minutes"), "quotes": {}}
    def retain(key):
        quote = previous.get("quotes", {}).get(key)
        if isinstance(quote, dict) and isinstance(quote.get("value"), (int, float)) and math.isfinite(quote["value"]) and quote["value"] > 0:
            snapshot["quotes"][key] = {**quote, "as_of": quote.get("as_of") or previous.get("fetched_at", "Unknown date"), "stale": True}
            print(f"Retained last available {key} quote.")
    for key, symbol, label in (("nifty", "NIFTY_50:INDEXNSE", "NIFTY 50"), ("sensex", "SENSEX:INDEXBOM", "BSE SENSEX")):
        try:
            snapshot["quotes"][key] = _index_quote(symbol, label)
        except (requests.RequestException, ValueError) as exc:
            print(f"Market quote unavailable for {key}: {exc}")
            retain(key)
    try:
        snapshot["quotes"].update(_bullion_quotes())
    except (requests.RequestException, ValueError) as exc:
        print(f"Bullion quotes unavailable: {exc}")
        retain("gold")
        retain("silver")
    return snapshot
