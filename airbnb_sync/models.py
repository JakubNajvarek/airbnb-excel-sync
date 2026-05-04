from dataclasses import dataclass
from datetime import date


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
