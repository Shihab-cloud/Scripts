import re
import time
import json
import os
import sys
import requests
from datetime import datetime, timezone, timedelta
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup

BOT_TOKEN = "8935042852:AAEdAubKAvhShvygXIdtTuic5NoTnp7dM2s"
CHAT_ID = "7641138144"
URL = "https://rds4.northsouth.ac.bd/offered_courses"
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "seats.json")
CHECK_INTERVAL = 6 * 60  # seconds

# Add courses to watch as ("COURSE_CODE", "SECTION") tuples
WATCHED = [
    ("CSE499A", "5"),
    ("EEE452", "4"),
    ("EEE452", "1"),
    ("EEE452", "2"),
]


def log(msg):
    print(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}", flush=True)


def send_telegram(message):
    api_url = f"https://api.telegram.org/bot{BOT_TOKEN}/sendMessage"
    try:
        r = requests.post(
            api_url,
            json={"chat_id": CHAT_ID, "text": message},
            timeout=10,
        )
        if not r.ok:
            log(f"Telegram error: {r.status_code} {r.text}")
    except Exception as e:
        log(f"Telegram send failed: {e}")


def parse_last_synced(soup):
    """Parse 'Last Synced: 03 Jun 2026, 12:20 PM GMT+6' into a timezone-aware datetime."""
    text = soup.get_text(" ", strip=True)
    match = re.search(
        r'Last Synced[:\s]+(\d{1,2} \w{3} \d{4},\s*\d{1,2}:\d{2} [AP]M) GMT([+-]\d+)',
        text,
    )
    if not match:
        return None
    try:
        dt = datetime.strptime(match.group(1).strip(), "%d %b %Y, %I:%M %p")
        tz = timezone(timedelta(hours=int(match.group(2))))
        return dt.replace(tzinfo=tz)
    except ValueError:
        return None


def fetch_seats(page):
    try:
        page.goto(URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(4000)
    except Exception as e:
        log(f"Page load error: {e}")
        return None

    html = page.content()
    soup = BeautifulSoup(html, "lxml")

    title = soup.title.text if soup.title else ""
    if "Just a moment" in title:
        log("Cloudflare challenge active, waiting extra 6s...")
        page.wait_for_timeout(6000)
        html = page.content()
        soup = BeautifulSoup(html, "lxml")
        title = soup.title.text if soup.title else ""
        if "Just a moment" in title:
            log("Still blocked by Cloudflare.")
            return None

    # Select "All" in the DataTables length dropdown so all rows are rendered
    try:
        page.locator(".dataTables_length select").select_option("-1")
        page.wait_for_timeout(3000)
        html = page.content()
        soup = BeautifulSoup(html, "lxml")
        log("Selected 'All' entries in DataTable.")
    except Exception as e:
        log(f"Could not select 'All' in DataTable dropdown: {e}")

    last_synced = parse_last_synced(soup)
    if last_synced:
        log(f"Page last synced: {last_synced.strftime('%d %b %Y %H:%M %Z')}")
    else:
        log("Could not parse Last Synced timestamp.")

    tables = soup.find_all("table")
    if not tables:
        log("No table found on page.")
        return None, last_synced

    seats = {}
    rows = tables[0].find_all("tr")
    for row in rows[1:]:  # skip header row
        cols = [td.text.strip() for td in row.find_all("td")]
        if len(cols) < 7:
            continue
        course = cols[1]
        section = cols[2]
        faculty = cols[3]
        time_slot = cols[4]
        room = cols[5]
        try:
            available = int(cols[6])
        except ValueError:
            available = 0
        key = f"{course}_Sec{section}"
        seats[key] = {
            "course": course,
            "section": section,
            "faculty": faculty,
            "time": time_slot,
            "room": room,
            "seats": available,
        }

    log(f"Fetched {len(seats)} courses.")
    return seats, last_synced


def load_saved():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r") as f:
            return json.load(f)
    return None


def save_seats(seats):
    with open(DATA_FILE, "w") as f:
        json.dump(seats, f, indent=2)


def find_newly_available(old, new):
    """Return watched courses that went from 0 seats to > 0 seats.
    Matches by course prefix so 'CSE499A' matches 'CSE499A/EEE499A/ETE499A'."""
    alerts = []
    for course, section in WATCHED:
        # Find the actual key — course cell may be a combined name like CSE499A/EEE499A
        matched_key = None
        for key in new:
            c, s = key.rsplit("_Sec", 1)
            if s == section and (c == course or c.startswith(course + "/")):
                matched_key = key
                break
        if matched_key is None:
            log(f"Watched course {course} Sec {section} not found on page.")
            continue
        data = new[matched_key]
        old_seats = old.get(matched_key, {}).get("seats", 0)
        if data["seats"] > 0 and old_seats == 0:
            alerts.append({**data, "old_seats": old_seats})
    return alerts


def main():
    log("NSU seat monitor starting...")
    send_telegram("NSU Seat Monitor started!\nChecking every 6 minutes.\nYou will be notified when any seat count increases.")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="chrome",
            headless=False,
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = browser.new_context()
        page = context.new_page()

        log("Fetching initial seat data...")
        seats, last_synced = fetch_seats(page)
        if not seats:
            log("Could not load initial data. Exiting.")
            send_telegram("ERROR: Could not load initial seat data. Monitor stopped.")
            browser.close()
            sys.exit(1)

        saved = load_saved() or seats
        save_seats(seats)

        watched_summary = []
        for course, section in WATCHED:
            matched = next(
                (v for k, v in seats.items()
                 if k.endswith(f"_Sec{section}") and (v["course"] == course or v["course"].startswith(course + "/"))),
                None,
            )
            if matched:
                watched_summary.append(f"  {matched['course']} Sec {matched['section']} — {matched['seats']} seat(s) available")
            else:
                watched_summary.append(f"  {course} Sec {section} — NOT FOUND on page")

        log(f"Initial snapshot: {len(seats)} total courses loaded.")
        sync_info = last_synced.strftime("%d %b %H:%M %Z") if last_synced else "unknown"
        send_telegram(
            f"NSU Seat Monitor started.\n"
            f"Watching:\n" + "\n".join(watched_summary) +
            f"\n\nPage last synced: {sync_info}\n"
            f"Checking aligned to site sync schedule..."
        )

        # Alert immediately if any watched course already has seats
        already_open = find_newly_available({}, seats)
        if already_open:
            for inc in already_open:
                msg = (
                    f"SEATS AVAILABLE NOW!\n\n"
                    f"Course:  {inc['course']}  Section {inc['section']}\n"
                    f"Faculty: {inc['faculty']}\n"
                    f"Time:    {inc['time']}\n"
                    f"Room:    {inc['room']}\n"
                    f"Seats:   {inc['seats']}"
                )
                log(msg)
                send_telegram(msg)

        while True:
            # Sleep until 30s after the next expected site sync
            if last_synced:
                next_sync = last_synced + timedelta(minutes=6, seconds=30)
                sleep_secs = (next_sync - datetime.now(timezone.utc)).total_seconds()
                sleep_secs = max(sleep_secs, 10)
                log(f"Next check at {next_sync.strftime('%H:%M %Z')} — sleeping {sleep_secs:.0f}s")
            else:
                sleep_secs = CHECK_INTERVAL
                log(f"Sync time unknown, sleeping {CHECK_INTERVAL // 60} min fallback")
            time.sleep(sleep_secs)

            log("Checking for seat changes...")
            new_seats, last_synced = fetch_seats(page)

            if new_seats is None:
                log("Fetch failed, retrying next cycle.")
                send_telegram("Warning: Failed to fetch seat data. Will retry shortly.")
                continue

            alerts = find_newly_available(saved, new_seats)

            if alerts:
                for inc in alerts:
                    msg = (
                        f"SEATS AVAILABLE NOW! - {datetime.now().strftime('%b %d %H:%M')}\n\n"
                        f"Course:  {inc['course']}  Section {inc['section']}\n"
                        f"Faculty: {inc['faculty']}\n"
                        f"Time:    {inc['time']}\n"
                        f"Room:    {inc['room']}\n"
                        f"Seats:   {inc['seats']}"
                    )
                    log(msg)
                    send_telegram(msg)
            else:
                log("No seats opened for watched courses.")

            save_seats(new_seats)
            saved = new_seats


if __name__ == "__main__":
    main()
