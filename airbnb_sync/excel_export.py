from pathlib import Path
from datetime import date
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

from airbnb_sync.models import Booking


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


def _create_color_fills() -> dict[str, PatternFill]:
    return {
        "red": PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid"),
        "green": PatternFill(start_color="99FF99", end_color="99FF99", fill_type="solid"),
        "gray": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
    }


def _setup_headers(worksheet, fills: dict[str, PatternFill]) -> None:
    headers = [
        ("Název", None),
        ("Rezervace", fills["red"]),
        ("Úklid", fills["green"]),
        ("Nedostupné (konec kalendáře)", fills["gray"]),
    ]
    
    for col, (label, fill) in enumerate(headers, start=1):
        cell = worksheet.cell(row=1, column=col, value=label)
        if fill:
            cell.fill = fill
    
    worksheet.cell(row=1, column=2).comment = Comment("Červená = Rezervace", "Systém")
    worksheet.cell(row=1, column=3).comment = Comment("Zelená = Úklid", "Systém")
    worksheet.cell(row=1, column=4).comment = Comment(
        "Šedá = Nedostupné (konec kalendáře dostupnosti)", "Systém"
    )


def _format_reservation_text(booking: Booking, is_terminal_unavailable: bool) -> tuple[str, str]:
    duration_days = (booking.check_out - booking.check_in).days
    guests_text = str(booking.guests) if booking.guests is not None else "__"
    
    if is_terminal_unavailable:
        text = (
            f"Nedostupné: {booking.check_in.strftime('%d.%m')} - "
            f"{booking.check_out.strftime('%d.%m')} ({duration_days} dní)"
        )
        fill_type = "gray"
    else:
        text = (
            f"{booking.check_in.strftime('%d.%m')} - "
            f"{booking.check_out.strftime('%d.%m')} "
            f"({duration_days} dní) počet hostů: {guests_text}"
        )
        fill_type = "red"
    
    return text, fill_type


def _format_cleaning_text(booking: Booking, next_booked_check_in: date | None) -> str | None:
    if not next_booked_check_in:
        return None
    
    if next_booked_check_in == booking.check_out:
        return f"{booking.check_out.strftime('%d.%m')} (11:00 - 15:00)"
    else:
        return (
            f"{booking.check_out.strftime('%d.%m')} (11:00) - "
            f"{next_booked_check_in.strftime('%d.%m')} (15:00)"
        )


def _add_listing_row(
    worksheet,
    listing_name: str,
    bookings: list[Booking],
    current_row: int,
    fills: dict[str, PatternFill],
) -> int:
    worksheet.cell(row=current_row, column=1, value=listing_name)
    col = 2
    
    for index, booking in enumerate(bookings):
        item_type = classify_item_type(booking.summary)
        is_last_item = index == len(bookings) - 1
        is_terminal_unavailable = item_type == "blocked" and is_last_item
        
        next_booked_check_in = find_next_booked_check_in(bookings, start_index=index)
        
        res_text, fill_type = _format_reservation_text(booking, is_terminal_unavailable)
        res_cell = worksheet.cell(row=current_row, column=col, value=res_text)
        res_cell.fill = fills[fill_type]
        col += 1
        
        cleaning_text = _format_cleaning_text(booking, next_booked_check_in)
        if cleaning_text:
            clean_cell = worksheet.cell(row=current_row, column=col, value=cleaning_text)
            clean_cell.fill = fills["green"]
            col += 1
    
    return current_row + 1


def _adjust_column_widths(worksheet) -> None:
    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        worksheet.column_dimensions[column_letter].width = max_length + 2


def export_to_file(output_file: str, bookings: list[Booking]) -> None:
    extension = Path(output_file).suffix.lower()
    if extension != ".xlsx":
        raise ValueError("Tento formátovaný export vyžaduje výstup .xlsx")

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Přehled kalendáře"

    fills = _create_color_fills()
    _setup_headers(worksheet, fills)

    grouped = group_by_listing(bookings)
    reference_date = date.today()
    current_row = 2

    for listing_name in sorted(grouped):
        listing_bookings = filter_relevant_bookings(
            grouped[listing_name],
            reference_date=reference_date,
        )
        if not listing_bookings:
            continue

        current_row = _add_listing_row(
            worksheet, listing_name, listing_bookings, current_row, fills
        )

    _adjust_column_widths(worksheet)
    workbook.save(output_file)
