from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path
from dataclasses import dataclass
from datetime import date, datetime, time
from typing import Any, Iterable

import requests
from dotenv import load_dotenv
from icalendar import Calendar

from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter


# ==============================
# DATA STRUCTURES
# ==============================

@dataclass
class CalendarConfig:
    name: str
    url: str


@dataclass
class Booking:
    listing: str
    check_in: date
    check_out: date
    summary: str
    guests: int | None = None


# ==============================
# HELPERS
# ==============================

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


def group_by_listing(bookings: Iterable[Booking]) -> dict[str, list[Booking]]:
    grouped: dict[str, list[Booking]] = {}
    for booking in bookings:
        grouped.setdefault(booking.listing, []).append(booking)

    for listing in grouped.values():
        listing.sort(key=lambda b: (b.check_in, b.check_out))

    return grouped


def classify_item_type(summary: str) -> str:
    normalized = summary.lower()
    if "blocked" in normalized or "not available" in normalized:
        return "blocked"
    return "booked"


def find_next_booked_check_in(
    listing_bookings: list[Booking],
    start_index: int,
) -> date | None:
    for booking in listing_bookings[start_index + 1:]:
        if classify_item_type(booking.summary) == "booked":
            return booking.check_in
    return None


def load_guest_overrides_from_schedule(
    file_path: str,
) -> tuple[dict[tuple[str, str, str], int], dict[tuple[str, str], int]]:
    workbook = load_workbook(file_path, data_only=True)
    worksheet = workbook.active

    exact_overrides: dict[tuple[str, str, str], int] = {}
    checkout_overrides: dict[tuple[str, str], int] = {}

    pattern = re.compile(
        r"(\d{2}\.\d{2})\s*-\s*(\d{2}\.\d{2}).*?počet\s*hostů\s*:\s*(\d+)",
        re.IGNORECASE,
    )

    for row in worksheet.iter_rows(min_row=2):
        listing_value = row[0].value if row else None
        listing_name = str(listing_value).strip() if listing_value is not None else ""
        if not listing_name:
            continue

        for cell in row[1:]:
            if cell.value is None:
                continue

            text = str(cell.value)
            match = pattern.search(text)
            if not match:
                continue

            check_in_text = match.group(1)
            check_out_text = match.group(2)
            guests = int(match.group(3))

            exact_overrides[(listing_name, check_in_text, check_out_text)] = guests
            checkout_overrides[(listing_name, check_out_text)] = guests

    workbook.close()
    return exact_overrides, checkout_overrides


def apply_guest_overrides_from_existing_schedule(
    bookings: list[Booking],
    exact_overrides: dict[tuple[str, str, str], int],
    checkout_overrides: dict[tuple[str, str], int],
) -> None:
    for booking in bookings:
        if booking.guests is not None:
            continue

        check_in_text = booking.check_in.strftime("%d.%m")
        check_out_text = booking.check_out.strftime("%d.%m")

        exact_key = (booking.listing, check_in_text, check_out_text)
        checkout_key = (booking.listing, check_out_text)

        if exact_key in exact_overrides:
            booking.guests = exact_overrides[exact_key]
        elif checkout_key in checkout_overrides:
            booking.guests = checkout_overrides[checkout_key]


def filter_relevant_bookings(
    listing_bookings: list[Booking],
    reference_date: date,
) -> list[Booking]:
    relevant: list[Booking] = []

    for booking in listing_bookings:
        if booking.check_out <= reference_date:
            continue

        adjusted_check_in = max(booking.check_in, reference_date)
        relevant.append(
            Booking(
                listing=booking.listing,
                check_in=adjusted_check_in,
                check_out=booking.check_out,
                summary=booking.summary,
                guests=booking.guests,
            )
        )

    return relevant


# ==============================
# EXCEL EXPORT (HORIZONTAL STYLE)
# ==============================

def export_to_file(output_file: str, bookings: list[Booking]) -> None:
    extension = Path(output_file).suffix.lower()
    if extension != ".xlsx":
        raise ValueError("Tento formátovaný export vyžaduje výstup .xlsx")

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Přehled kalendáře"

    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
    green_fill = PatternFill(start_color="99FF99", end_color="99FF99", fill_type="solid")
    gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    grouped = group_by_listing(bookings)
    reference_date = date.today()

    # Header
    worksheet.cell(row=1, column=1, value="Název")
    worksheet.cell(row=1, column=2, value="Rezervace")
    worksheet.cell(row=1, column=3, value="Úklid")
    worksheet.cell(row=1, column=4, value="Nedostupné (konec kalendáře)")

    reserved_header = worksheet.cell(row=1, column=2)
    reserved_header.fill = red_fill
    reserved_header.comment = Comment("Červená = Rezervace", "Systém")

    cleaning_header = worksheet.cell(row=1, column=3)
    cleaning_header.fill = green_fill
    cleaning_header.comment = Comment("Zelená = Úklid", "Systém")

    unavailable_header = worksheet.cell(row=1, column=4)
    unavailable_header.fill = gray_fill
    unavailable_header.comment = Comment(
        "Šedá = Nedostupné (konec kalendáře dostupnosti)",
        "Systém",
    )

    current_row = 2

    for listing_name in sorted(grouped):
        listing_bookings = filter_relevant_bookings(
            grouped[listing_name],
            reference_date=reference_date,
        )
        if not listing_bookings:
            continue

        worksheet.cell(row=current_row, column=1, value=listing_name)
        col = 2

        for index, booking in enumerate(listing_bookings):
            item_type = classify_item_type(booking.summary)
            is_last_item = index == len(listing_bookings) - 1
            is_terminal_unavailable = item_type == "blocked" and is_last_item

            next_booked_check_in = find_next_booked_check_in(
                listing_bookings,
                start_index=index,
            )

            # 🔴 Reservation cell
            duration_days = (booking.check_out - booking.check_in).days
            guests_text = str(booking.guests) if booking.guests is not None else "__"
            if is_terminal_unavailable:
                text = (
                    f"Nedostupné: {booking.check_in.strftime('%d.%m')} - "
                    f"{booking.check_out.strftime('%d.%m')} "
                    f"({duration_days} dní)"
                )
                fill = gray_fill
            else:
                text = (
                    f"{booking.check_in.strftime('%d.%m')} - "
                    f"{booking.check_out.strftime('%d.%m')} "
                    f"({duration_days} dní) počet hostů: {guests_text}"
                )
                fill = red_fill

            cell = worksheet.cell(row=current_row, column=col, value=text)
            cell.fill = fill
            col += 1

            # 🟢 Cleaning window
            if next_booked_check_in:
                if next_booked_check_in == booking.check_out:
                    cleaning_text = f"{booking.check_out.strftime('%d.%m')} (11:00 - 15:00)"
                else:
                    cleaning_text = (
                        f"{booking.check_out.strftime('%d.%m')} (11:00) - "
                        f"{next_booked_check_in.strftime('%d.%m')} (15:00)"
                    )

                clean_cell = worksheet.cell(
                    row=current_row,
                    column=col,
                    value=cleaning_text,
                )
                clean_cell.fill = green_fill
                col += 1

        current_row += 1

    # Auto column width
    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        worksheet.column_dimensions[column_letter].width = max_length + 2

    workbook.save(output_file)


# ==============================
# MAIN
# ==============================

def main() -> None:
    load_dotenv()

    calendars_file = os.getenv("CALENDARS_CONFIG_PATH", "calendars.json")
    output_file = os.getenv("OUTPUT_FILE_PATH", "cleaning_schedule.xlsx").strip()

    if not output_file:
        raise ValueError("OUTPUT_FILE_PATH nesmí být prázdný")

    calendar_configs = load_calendar_configs(calendars_file)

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

    existing_schedule_path = Path("cleaning_schedule.xlsx")
    if existing_schedule_path.exists():
        try:
            exact_overrides, checkout_overrides = load_guest_overrides_from_schedule(
                str(existing_schedule_path)
            )
            apply_guest_overrides_from_existing_schedule(
                all_bookings,
                exact_overrides,
                checkout_overrides,
            )
        except Exception as exc:
            print(
                f"Nepodařilo se načíst hosty z '{existing_schedule_path}': {exc}",
                file=sys.stderr,
            )

    export_to_file(output_file=output_file, bookings=all_bookings)

    print(f"Přehled kalendáře byl vygenerován do '{output_file}'.")

    if failed_calendars:
        print(
            f"Přeskočeno {len(failed_calendars)} kalendářů: "
            f"{', '.join(failed_calendars)}",
            file=sys.stderr,
        )


if __name__ == "__main__":
    main()
