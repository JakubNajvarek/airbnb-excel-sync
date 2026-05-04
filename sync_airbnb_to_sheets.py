import os
import sys

from dotenv import load_dotenv

from airbnb_sync.calendar_sync import load_calendar_configs, fetch_all_bookings
from airbnb_sync.excel_export import export_to_file
from airbnb_sync.guest_overrides import apply_existing_overrides


def main() -> None:
    load_dotenv()

    calendars_file = os.getenv("CALENDARS_CONFIG_PATH", "calendars.json")
    output_file = os.getenv("OUTPUT_FILE_PATH", "cleaning_schedule.xlsx").strip()

    if not output_file:
        raise ValueError("OUTPUT_FILE_PATH nesmí být prázdný")

    calendar_configs = load_calendar_configs(calendars_file)
    all_bookings, failed_calendars = fetch_all_bookings(calendar_configs)
    
    apply_existing_overrides(all_bookings)
    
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
