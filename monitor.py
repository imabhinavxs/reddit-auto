#!/usr/bin/env python3
"""Monitor Gurgaon/Gurugram rental subreddits and log leads to Google Sheets."""

import argparse
import html
import json
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional

import gspread
import requests
from dotenv import load_dotenv
from google.oauth2.service_account import Credentials
from gspread.exceptions import APIError, WorksheetNotFound

load_dotenv()

SUBREDDITS = [
    "GurugramRentals",
    "gurgaon",
    "GurgaonRent",
    "GurugramClassifieds",
    "gurugram",
]

KEYWORDS = [
    "DLF",
    "2BHK",
    "3BHK",
    "1BHK",
    "flatmate",
    "roommate",
    "looking for flat",
    "available",
    "Phase 2",
    "Phase 3",
    "Cyber City",
    "gurgaon rent",
    "sector 24",
    "sector 25",
    "preoccupied",
]

SEEN_FILE = Path(__file__).resolve().parent / "seen_posts.txt"
POLL_INTERVAL_SECONDS = 30 * 60
REQUEST_DELAY_SECONDS = 2
ATOM_NS = {"atom": "http://www.w3.org/2005/Atom"}
SHEET_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "application/atom+xml, application/xml, text/xml, */*",
}

SEEKING_PATTERNS = [
    re.compile(r"\blooking\s+for\s+(a\s+)?(flat|room|accommodation|place|rental|flatmate|roommate|bhk)\b", re.I),
    re.compile(r"\bneed(s|ed)?\s+(a\s+)?(flat|room|place|accommodation|bhk)\b", re.I),
    re.compile(r"\b(want|wants|wanted)\s+(a\s+)?(flat|room|place|bhk)\b", re.I),
    re.compile(r"\bseeking\s+(a\s+)?(flat|room|place|accommodation|flatmate|roommate|bhk)\b", re.I),
    re.compile(r"\bsearching\s+for\s+(a\s+)?(flat|room|place|flatmate|roommate|bhk)\b", re.I),
    re.compile(r"\bi\s*['']?m\s+looking\b", re.I),
    re.compile(r"\blooking\s+for\s+flat\b", re.I),
]

LISTING_PATTERNS = [
    re.compile(r"\bavailable\b", re.I),
    re.compile(r"\bfor\s+rent\b", re.I),
    re.compile(r"\brenting\s+out\b", re.I),
    re.compile(r"\boffering\b", re.I),
    re.compile(r"\bvacant\b", re.I),
    re.compile(r"\bto\s+let\b", re.I),
    re.compile(r"\bup\s+for\s+rent\b", re.I),
    re.compile(r"\broom\s+available\b", re.I),
    re.compile(r"\bflat\s+available\b", re.I),
    re.compile(r"\bpreoccupied\b", re.I),
    re.compile(r"\bflatmate\s+(wanted|required|needed)\b", re.I),
    re.compile(r"\broommate\s+(wanted|required|needed)\b", re.I),
    re.compile(r"\b\d\s*bhk\s+available\b", re.I),
]


def normalize_spreadsheet_id(raw: str) -> str:
    value = raw.strip().strip('"').strip("'")
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", value)
    if match:
        return match.group(1)
    return value


def load_service_account_info() -> dict:
    json_inline = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    creds_file = os.getenv("GOOGLE_CREDENTIALS_FILE", "credentials.json")

    if json_inline:
        try:
            info = json.loads(json_inline)
        except json.JSONDecodeError as exc:
            raise ValueError(
                "GOOGLE_SERVICE_ACCOUNT_JSON is not valid JSON. "
                "Paste the full credentials.json contents into the GitHub secret."
            ) from exc
    else:
        path = Path(creds_file)
        if not path.is_file():
            raise FileNotFoundError(
                f"Google credentials not found at '{path}'. "
                "Download the service account JSON key from Google Cloud and save it as "
                "credentials.json, or set GOOGLE_SERVICE_ACCOUNT_JSON."
            )
        info = json.loads(path.read_text())

    required = ("type", "project_id", "private_key", "client_email")
    missing = [field for field in required if not info.get(field)]
    if missing:
        raise ValueError(
            f"Service account JSON is missing required fields: {', '.join(missing)}"
        )
    return info


def open_spreadsheet(client: gspread.Client, spreadsheet_id: str) -> gspread.Spreadsheet:
    try:
        return client.open_by_key(spreadsheet_id)
    except APIError as exc:
        status = getattr(getattr(exc, "response", None), "status_code", None)
        if status == 404:
            raise ValueError(
                f"Spreadsheet not found for ID '{spreadsheet_id}'. "
                "Check that SPREADSHEET_ID is correct."
            ) from exc
        if status == 403:
            service_email = load_service_account_info().get("client_email", "your service account")
            raise ValueError(
                f"Permission denied for spreadsheet '{spreadsheet_id}'. "
                f"Share the private sheet with {service_email} as Editor."
            ) from exc
        raise
    except Exception as exc:
        status = getattr(getattr(exc, "response", None), "status_code", None)
        if status == 404:
            raise ValueError(
                f"Spreadsheet not found for ID '{spreadsheet_id}'. "
                "Check that SPREADSHEET_ID is correct."
            ) from exc
        raise


class SheetWriter:
    def __init__(self, spreadsheet_id: str) -> None:
        self.spreadsheet_id = spreadsheet_id
        self.client = self._build_client()
        spreadsheet = open_spreadsheet(self.client, spreadsheet_id)
        try:
            self.listing_sheet = spreadsheet.worksheet("Listing")
            self.seeking_sheet = spreadsheet.worksheet("Seeking")
        except WorksheetNotFound as exc:
            raise ValueError(
                "Spreadsheet must have tabs named exactly 'Listing' and 'Seeking'."
            ) from exc
        self.seen_urls = self._load_seen_urls()

    def _build_client(self) -> gspread.Client:
        info = load_service_account_info()
        credentials = Credentials.from_service_account_info(info, scopes=SHEET_SCOPES)
        return gspread.authorize(credentials)

    def _load_seen_urls(self) -> set[str]:
        seen_urls: set[str] = set()
        for worksheet in (self.listing_sheet, self.seeking_sheet):
            urls = worksheet.col_values(2)
            seen_urls.update(url.strip() for url in urls[1:] if url.strip())
        return seen_urls

    def append_post(self, post: dict, category: str, found_at: str) -> bool:
        url = post.get("url", "").strip()
        if not url or url in self.seen_urls:
            return False

        worksheet = self.listing_sheet if category == "LISTING" else self.seeking_sheet
        row = [
            post.get("title", ""),
            url,
            format_time_ago(post.get("created_utc", 0)),
            post.get("subreddit", ""),
            found_at,
        ]
        worksheet.append_row(row, value_input_option="USER_ENTERED")
        self.seen_urls.add(url)
        return True


def load_seen_ids() -> set[str]:
    if not SEEN_FILE.exists():
        return set()
    return {line.strip() for line in SEEN_FILE.read_text().splitlines() if line.strip()}


def save_seen_ids(seen_ids: set[str]) -> None:
    SEEN_FILE.write_text("\n".join(sorted(seen_ids)) + "\n")


def strip_html(raw_html: str) -> str:
    text = html.unescape(raw_html or "")
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def rss_feed_url(subreddit_name: str) -> str:
    return f"https://www.reddit.com/r/{subreddit_name}/new.rss"


def parse_post_id(entry_id: str) -> str:
    if entry_id.startswith("t3_"):
        return entry_id[3:]
    return entry_id


def parse_timestamp(published: str) -> float:
    if not published:
        return 0.0
    normalized = published.replace("Z", "+00:00")
    return datetime.fromisoformat(normalized).timestamp()


def fetch_posts(subreddit_name: str) -> list[dict]:
    response = None
    for attempt in range(3):
        response = requests.get(
            rss_feed_url(subreddit_name),
            headers=HEADERS,
            params={"limit": 25},
            timeout=30,
        )
        if response.status_code != 429:
            break
        retry_after = int(response.headers.get("Retry-After", 30 * (attempt + 1)))
        time.sleep(retry_after)

    if response is None:
        raise requests.RequestException("No response received from Reddit.")

    response.raise_for_status()

    root = ET.fromstring(response.content)
    posts = []

    for entry in root.findall("atom:entry", ATOM_NS):
        entry_id = entry.findtext("atom:id", default="", namespaces=ATOM_NS)
        title = entry.findtext("atom:title", default="", namespaces=ATOM_NS)
        content = entry.findtext("atom:content", default="", namespaces=ATOM_NS)
        published = entry.findtext("atom:published", default="", namespaces=ATOM_NS)
        link_element = entry.find("atom:link", ATOM_NS)
        link = link_element.get("href", "") if link_element is not None else ""
        category = entry.find("atom:category", ATOM_NS)
        subreddit = (
            category.get("label", "").removeprefix("r/")
            if category is not None and category.get("label")
            else subreddit_name
        )

        posts.append(
            {
                "id": parse_post_id(entry_id),
                "title": title,
                "selftext": strip_html(content),
                "url": link,
                "subreddit": subreddit,
                "created_utc": parse_timestamp(published),
            }
        )

    return posts


def post_text(post: dict) -> str:
    return f"{post.get('title', '')} {post.get('selftext', '')}"


def matches_keywords(text: str) -> bool:
    lowered = text.lower()
    return any(keyword.lower() in lowered for keyword in KEYWORDS)


def categorize_post(text: str) -> str:
    seeking_score = sum(1 for pattern in SEEKING_PATTERNS if pattern.search(text))
    listing_score = sum(1 for pattern in LISTING_PATTERNS if pattern.search(text))

    if seeking_score > listing_score:
        return "SEEKING"
    if listing_score > seeking_score:
        return "LISTING"

    lowered = text.lower()
    if "looking for flat" in lowered or re.search(r"\blooking\s+for\b", lowered):
        return "SEEKING"
    if "available" in lowered or "preoccupied" in lowered:
        return "LISTING"
    return "SEEKING"


def format_time_ago(created_utc: float) -> str:
    now = datetime.now(timezone.utc)
    posted = datetime.fromtimestamp(created_utc, tz=timezone.utc)
    delta = now - posted
    total_minutes = int(delta.total_seconds() // 60)

    if total_minutes < 1:
        return "just now"
    if total_minutes < 60:
        unit = "minute" if total_minutes == 1 else "minutes"
        return f"{total_minutes} {unit} ago"

    total_hours = total_minutes // 60
    unit = "hour" if total_hours == 1 else "hours"
    return f"{total_hours} {unit} ago"


def print_post(post: dict, category: str) -> None:
    url = post.get("url", "")
    title = post.get("title", "(no title)")
    subreddit = post.get("subreddit", "unknown")
    posted = format_time_ago(post.get("created_utc", 0))

    print(f"[{category}] - {title}")
    print(f"URL: {url}")
    print(f"Posted: {posted}")
    print(f"Subreddit: {subreddit}")
    print()


def poll_once(
    seen_ids: set[str],
    sheet_writer: Optional[SheetWriter] = None,
) -> set[str]:
    new_matches = 0
    found_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    for index, subreddit_name in enumerate(SUBREDDITS):
        if index > 0:
            time.sleep(REQUEST_DELAY_SECONDS)

        try:
            posts = fetch_posts(subreddit_name)
        except requests.RequestException as exc:
            print(f"Failed to fetch r/{subreddit_name}: {exc}")
            continue

        for post in posts:
            post_id = post.get("id")
            if not post_id or post_id in seen_ids:
                continue

            text = post_text(post)
            if not matches_keywords(text):
                continue

            category = categorize_post(text)
            print_post(post, category)

            if sheet_writer:
                added = sheet_writer.append_post(post, category, found_at)
                if added:
                    print(f"Added to Google Sheet -> {category} tab")
                else:
                    print("Already in Google Sheet, skipped")
                print()

            seen_ids.add(post_id)
            new_matches += 1

    if new_matches == 0:
        print("No new matching posts found.")
    else:
        print(f"Found {new_matches} new matching post(s).")

    return seen_ids


def build_sheet_writer() -> SheetWriter:
    spreadsheet_id = normalize_spreadsheet_id(os.getenv("SPREADSHEET_ID", ""))
    if not spreadsheet_id:
        raise ValueError(
            "SPREADSHEET_ID is not set. Add it to your .env file, for example:\n"
            "SPREADSHEET_ID=1CLuQFo0Kuz0tev1hOJxnbeaqK-2FsByjB5Nn_Fbvibk"
        )
    return SheetWriter(spreadsheet_id)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Monitor Gurgaon rental subreddits.")
    parser.add_argument(
        "--once",
        action="store_true",
        help="Run a single poll and exit (for scheduled cloud runs).",
    )
    parser.add_argument(
        "--no-sheet",
        action="store_true",
        help="Skip Google Sheets and only print to the terminal.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    sheet_writer = None

    if not args.no_sheet:
        try:
            sheet_writer = build_sheet_writer()
            print(f"Google Sheet connected: {sheet_writer.spreadsheet_id}")
        except Exception as exc:
            print(f"Google Sheets setup error: {exc}", file=sys.stderr)
            sys.exit(1)

    print("Gurgaon rental monitor started.")
    print("Using Reddit RSS feeds (no Reddit API keys required).")
    print(f"Tracking seen posts in: {SEEN_FILE}")
    print()

    seen_ids = load_seen_ids()

    while True:
        started = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        print(f"--- Poll at {started} ---")

        seen_ids = poll_once(seen_ids, sheet_writer=sheet_writer)
        save_seen_ids(seen_ids)

        if args.once:
            break

        print("Next poll in 30 minutes.\n")
        time.sleep(POLL_INTERVAL_SECONDS)


if __name__ == "__main__":
    main()
