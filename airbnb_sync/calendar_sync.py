import json
import re
import sys
from typing import Any
from datetime import date, datetime

import requests
from icalendar import Calendar

from airbnb_sync.models import CalendarConfig, Booking


def load_calendar_configs(file_path: str) -> list[CalendarConfig]:
    with open(file_path, "r", encoding="utf-8") as file:
        raw = json.load(file)

    if isinstance(raw, dict):
        raw_items = raw.get("calendars", [])
    elif isinstance(raw, list):
        raw_items = raw
    else:
        raise ValueError("Calendar config must be a list or object with 'calendars'.")

    configs: list[CalendarConfig] = []
    for item in raw_items:
        name = str(item.get("name", "")).strip()
        url = str(item.get("url", "")).strip()
        if name and url:
            configs.append(CalendarConfig(name=name, url=url))

    if not configs:
        raise ValueError("No valid calendars found in config.")

    return configs


def fetch_ics(url: str, timeout_seconds: int = 20) -> str:
    response = requests.get(url, timeout=timeout_seconds)
    response.raise_for_status()
    return response.text


def _as_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raise TypeError(f"Expected date or datetime, got {type(value)}")


def _extract_guest_count(component: Any) -> int | None:
    direct_guest_fields = [
        "X-AIRBNB-NUM-GUESTS",
        "X-AIRBNB-GUESTS",
        "X-BOOKING-NUM-OF-GUESTS",
    ]

    for field in direct_guest_fields:
        raw_value = component.get(field)
        if raw_value is None:
            continue
        match = re.search(r"\d+", str(raw_value))
        if match:
            return int(match.group(0))

    searchable_text = " ".join(
        str(component.get(field, ""))
        for field in ("DESCRIPTION", "SUMMARY")
    ).lower()

    patterns = [
        r"guests?\s*[:\-]?\s*(\d+)",
        r"(\d+)\s*guests?",
    ]

    for pattern in patterns:
        match = re.search(pattern, searchable_text)
        if match:
            return int(match.group(1))

    return None


def parse_bookings(calendar_text: str, listing_name: str) -> list[Booking]:
    calendar = Calendar.from_ical(calendar_text)
    bookings: list[Booking] = []

    for component in calendar.walk("VEVENT"):
        dtstart = component.get("DTSTART")
        dtend = component.get("DTEND")

        if not dtstart or not dtend:
            continue

        check_in = _as_date(component.decoded("DTSTART"))
        check_out = _as_date(component.decoded("DTEND"))

        if check_out <= check_in:
            continue

        summary = str(component.get("SUMMARY", "Reserved")).strip()
        guests = _extract_guest_count(component)

        bookings.append(
            Booking(
                listing=listing_name,
                check_in=check_in,
                check_out=check_out,
                summary=summary,
                guests=guests,
            )
        )

    bookings.sort(key=lambda b: (b.check_in, b.check_out))
    return bookings


def fetch_all_bookings(calendar_configs: list[CalendarConfig]) -> tuple[list[Booking], list[str]]:
    all_bookings: list[Booking] = []
    failed_calendars: list[str] = []

    for config in calendar_configs:
        try:
            ics_text = fetch_ics(config.url)
            bookings = parse_bookings(ics_text, listing_name=config.name)
            all_bookings.extend(bookings)
        except Exception as exc:
            failed_calendars.append(config.name)
            print(f"Nepodařilo se synchronizovat '{config.name}': {exc}", file=sys.stderr)

    return all_bookings, failed_calendars
