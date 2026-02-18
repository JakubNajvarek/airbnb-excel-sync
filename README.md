# airbnb-excel-sync

Generate a Google Sheets-compatible file from multiple Airbnb iCal calendar links for cleaning planning.

The script downloads bookings from each Airbnb calendar, then creates an export file with one row per calendar item and:
- Listing name
- Item type (`booked` or `blocked`)
- Booking summary
- Check-in and check-out
- Cleaning start/end fields for blocked items
- Cleaning end set to the next booked check-in day at 15:00 (when a next reservation exists)

Default output is `.xlsx` (recommended). You can upload it to Google Sheets with **File → Import → Upload**.

## 1) Setup

1. Install Python 3.10+.
2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Configure calendars in `calendars.json`.

Optional environment variables:
- `CALENDARS_CONFIG_PATH` (default: `calendars.json`)
- `OUTPUT_FILE_PATH` (default: `cleaning_schedule.xlsx`, supports `.xlsx` or `.csv`)


## 3) Run sync

```bash
python sync_airbnb_to_sheets.py
```

If everything is configured, an export file is generated (default: `cleaning_schedule.xlsx`).

## Calendar config format

`calendars.json` supports either:
- a top-level object with `calendars`, or
- a top-level list.

Each item needs:

```json
{
	"name": "Apartment A",
	"url": "https://www.airbnb.com/calendar/ical/....ics?s=..."
}
```

Add as many calendars as you need.