import re
from pathlib import Path
from datetime import date

from openpyxl import load_workbook

from airbnb_sync.models import Booking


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


def apply_existing_overrides(all_bookings: list[Booking]) -> None:
    existing_schedule_path = Path("cleaning_schedule.xlsx")
    if not existing_schedule_path.exists():
        return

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
        )
