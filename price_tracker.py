"""
Scheduled Price Tracker with Alerts
===================================
LOGIC (read this first):
    watchlist.json (what to watch)
        -> for each product: fetch page -> pull out the price
        -> compare with the LAST saved price and the TARGET price
        -> save every check to price_history.csv   (the tracker's memory)
        -> if something interesting happened -> ALERT
              (console + Mac notification + optional email)
        -> rebuild price_report.xlsx (latest prices + full history)
    Run it on a schedule (cron) or with --every N minutes.

Alert rules (so you don't get spammed):
    * price DROPPED since last check, or
    * price just went AT/BELOW your target for the first time

Usage:
    python price_tracker.py                 # check once
    python price_tracker.py --every 30      # keep checking every 30 minutes
"""

import argparse
import json
import os
import re
import smtplib
import subprocess
import sys
import time
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ----------------------------- CONFIG ---------------------------------
WATCHLIST_FILE = "watchlist.json"
HISTORY_FILE = "price_history.csv"
REPORT_FILE = "price_report.xlsx"
TIMEOUT = 15
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; PortfolioPriceTracker/1.0)"}
DELAY_BETWEEN_ITEMS = 1.0           # be polite to websites

# Optional email alerts: set these environment variables to turn them on
#   EMAIL_USER, EMAIL_APP_PASSWORD, EMAIL_TO      (Gmail needs an "app password")
SMTP_HOST, SMTP_PORT = "smtp.gmail.com", 465


# ----------------------- STEP 1: READ THE WATCHLIST -------------------
def load_watchlist(path):
    if not Path(path).exists():
        sys.exit(f"Watchlist not found: {path}")
    with open(path, encoding="utf-8") as f:
        items = json.load(f)
    for item in items:
        for key in ("name", "url", "selector"):
            if key not in item:
                sys.exit(f"Watchlist item is missing '{key}': {item}")
    return items


# ----------------------- STEP 2: GET A PRICE --------------------------
def get_price(item, retries=3):
    """Download the page and return the price as a float (or None on failure)."""
    for attempt in range(1, retries + 1):
        try:
            resp = requests.get(item["url"], headers=HEADERS, timeout=TIMEOUT)
            resp.raise_for_status()
            resp.encoding = "utf-8"
            tag = BeautifulSoup(resp.text, "html.parser").select_one(item["selector"])
            if tag is None:
                print(f"  ! Selector '{item['selector']}' found nothing for {item['name']}")
                return None
            digits = re.sub(r"[^\d.]", "", tag.get_text())     # "£51.77" -> "51.77"
            return float(digits)
        except (requests.RequestException, ValueError) as err:
            print(f"  ! Attempt {attempt}/{retries} failed for {item['name']}: {err}")
            time.sleep(2 * attempt)
    return None


# ----------------------- STEP 3: MEMORY (HISTORY) ---------------------
def load_history():
    if Path(HISTORY_FILE).exists():
        return pd.read_csv(HISTORY_FILE)
    return pd.DataFrame(columns=["checked_at", "name", "price"])


def last_price(history, name):
    rows = history[history["name"] == name]
    return float(rows.iloc[-1]["price"]) if len(rows) else None


def save_history(history, new_rows):
    if not new_rows:
        return history
    history = pd.concat([history, pd.DataFrame(new_rows)], ignore_index=True)
    history.to_csv(HISTORY_FILE, index=False)
    return history


# ----------------------- STEP 4: DECIDE + ALERT -----------------------
def decide_alert(item, price, previous):
    """Return an alert message, or None if nothing interesting happened."""
    target = item.get("target_price")
    name = item["name"]

    if previous is not None and price < previous:
        return f"PRICE DROP: {name} went {previous:.2f} -> {price:.2f}"
    if target is not None and price <= target and (previous is None or previous > target):
        return f"TARGET HIT: {name} is {price:.2f} (your target: {target:.2f})"
    return None


def notify_mac(message):
    if sys.platform != "darwin":
        return
    safe = message.replace('"', "'")
    subprocess.run(
        ["osascript", "-e", f'display notification "{safe}" with title "Price Alert"'],
        check=False,
    )


def notify_email(messages):
    user = os.environ.get("EMAIL_USER")
    password = os.environ.get("EMAIL_APP_PASSWORD")
    to = os.environ.get("EMAIL_TO", user)
    if not (user and password):
        return                                   # email not configured: skip quietly
    msg = EmailMessage()
    msg["Subject"] = f"Price alert ({len(messages)} update{'s' if len(messages) > 1 else ''})"
    msg["From"], msg["To"] = user, to
    msg.set_content("\n".join(messages))
    try:
        with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as server:
            server.login(user, password)
            server.send_message(msg)
        print("  Email alert sent.")
    except Exception as err:
        print(f"  ! Could not send email: {err}")


# ----------------------- STEP 5: EXCEL REPORT -------------------------
def style_sheet(ws):
    fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    for i, col in enumerate(ws.columns, start=1):
        longest = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[get_column_letter(i)].width = min(longest + 3, 45)


def write_report(history, watchlist):
    if history.empty:
        return
    latest = history.groupby("name").tail(1).copy()
    first = history.groupby("name").head(1).set_index("name")["price"]
    targets = {i["name"]: i.get("target_price") for i in watchlist}
    latest["first_price"] = latest["name"].map(first)
    latest["change"] = (latest["price"] - latest["first_price"]).round(2)
    latest["target_price"] = latest["name"].map(targets)
    latest["at_or_below_target"] = latest["price"] <= latest["target_price"]
    latest = latest[["name", "price", "first_price", "change", "target_price",
                     "at_or_below_target", "checked_at"]]

    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        latest.to_excel(writer, sheet_name="Latest", index=False)
        history.to_excel(writer, sheet_name="History", index=False)
        for ws in writer.book.worksheets:
            style_sheet(ws)


# ----------------------------- MAIN -----------------------------------
def run_once(watchlist_path):
    watchlist = load_watchlist(watchlist_path)
    history = load_history()
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_rows, alerts = [], []

    print(f"[{now}] Checking {len(watchlist)} product(s)...")
    for item in watchlist:
        price = get_price(item)
        if price is None:
            continue
        previous = last_price(history, item["name"])
        arrow = "" if previous is None else f"  (was {previous:.2f})"
        print(f"  {item['name']}: {price:.2f}{arrow}")

        message = decide_alert(item, price, previous)
        if message:
            alerts.append(message)
        new_rows.append({"checked_at": now, "name": item["name"], "price": price})
        time.sleep(DELAY_BETWEEN_ITEMS)

    history = save_history(history, new_rows)
    write_report(history, watchlist)

    for message in alerts:
        print(f"  *** {message}")
        notify_mac(message)
    if alerts:
        notify_email(alerts)
    print(f"  Saved -> {HISTORY_FILE}, {REPORT_FILE}")


def main():
    parser = argparse.ArgumentParser(description="Scheduled price tracker with alerts")
    parser.add_argument("--watchlist", default=WATCHLIST_FILE)
    parser.add_argument("--every", type=float, default=0,
                        help="repeat every N minutes (0 = check once and exit)")
    args = parser.parse_args()

    run_once(args.watchlist)
    while args.every > 0:
        time.sleep(args.every * 60)
        run_once(args.watchlist)


if __name__ == "__main__":
    main()
