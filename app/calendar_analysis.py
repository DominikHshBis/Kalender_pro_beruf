from dataclasses import dataclass
from typing import Any

from dateutil import parser


@dataclass
class ProcessedCalendarEvent:
    start_date: str
    decimal_hours: float
    description: str
    first_day: str
    last_day: str


@dataclass
class CalendarReport:
    events: list[ProcessedCalendarEvent]
    day_tags: dict[str, dict[str, bool]]
    first_day: str
    last_day: str
    start_date: str
    hours_prepared: int
    hours_teaching: int


class CalendarAnalyzer:
    def __init__(self, tags: list[str]):
        self.tags = tags

    def analyze(self, events: list[dict[str, Any]]) -> CalendarReport:
        day_tags: dict[str, dict[str, bool]] = {}
        processed_events: list[ProcessedCalendarEvent] = []
        first_day = ""
        last_day = ""
        start_date = ""
        hours_prepared = 0
        hours_teaching = 0
        event_index = 0

        for event in events:
            start = event["start"].get("dateTime", event["start"].get("date"))
            end = event["end"].get("dateTime", event["end"].get("date"))
            summary = event.get("summary", "(kein Titel)")
            day = start[:10]

            description = event.get("description", "")
            start_dt = parser.parse(start)
            end_dt = parser.parse(end)
            start_date = start_dt.strftime("%d.%m.%Y")

            if event_index == 0:
                first_day = start_date

            if not any(tag in summary for tag in self.tags):
                continue

            if day not in day_tags:
                day_tags[day] = {"vor": False, "pro": False}
            if "#vor" in summary or "#Vor" in summary:
                day_tags[day]["vor"] = True
            if "#pro" in summary or "#Pro" in summary:
                day_tags[day]["pro"] = True

            last_day = start_date
            duration = end_dt - start_dt
            decimal_hours = duration.total_seconds() / 3600
            total_minutes = int(duration.total_seconds() // 60)
            hours = total_minutes // 60

            if "#vor" in summary or "#Vor" in summary:
                hours_prepared += 1
            if "#pro" in summary or "#Pro" in summary:
                hours_teaching += hours

            processed_events.append(
                ProcessedCalendarEvent(
                    start_date=start_date,
                    decimal_hours=decimal_hours,
                    description=description,
                    first_day=first_day,
                    last_day=last_day,
                )
            )
            event_index += 1

        return CalendarReport(
            events=processed_events,
            day_tags=day_tags,
            first_day=first_day,
            last_day=last_day,
            start_date=start_date,
            hours_prepared=hours_prepared,
            hours_teaching=hours_teaching,
        )
