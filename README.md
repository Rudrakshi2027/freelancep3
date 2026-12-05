# Scheduled Price Tracker with Alerts

Watches product prices on any website, remembers every check, and alerts you when a price drops or hits your target.

## The problem it solves
Checking competitor or product prices by hand every day is slow and easy to forget. This tracker does it automatically and tells you only when something changes.

## What it does
- Reads a simple `watchlist.json` (product name, URL, price selector, target price)
- Fetches each page and extracts the price, with retries on failure
- Saves every check to `price_history.csv`, so it knows what changed
- Alerts on a **price drop** or when a price **first reaches your target** (no spam on repeats)
- Alerts show in the terminal and as a Mac notification, with optional email
- Builds `price_report.xlsx` with a **Latest** sheet (change since first check, target status) and a **History** sheet
- Runs on a schedule with `--every N` minutes

## Output
📥 [Download the sample report (price_report.xlsx)](https://github.com/Rudrakshi2027/freelancep3/raw/main/price_report.xlsx)

## Run it
```bash
pip install -r requirements.txt
python price_tracker.py              # check once
python price_tracker.py --every 30   # check every 30 minutes
```

## Track your own products
Edit `watchlist.json`:
```json
{
  "name": "My Product",
  "url": "https://example.com/product",
  "selector": "span.price",
  "target_price": 999.00
}
```
`selector` is the CSS selector of the element that holds the price (right-click the price in your browser, then Inspect).

## Optional email alerts
Set `EMAIL_USER`, `EMAIL_APP_PASSWORD` and `EMAIL_TO` as environment variables (Gmail needs an app password).

## Tech
Python, requests, BeautifulSoup, pandas, openpyxl

Tested on books.toscrape.com (a site built for scraping practice).
