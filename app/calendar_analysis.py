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


@dataclass
class _AnalysisState:
    day_tags: dict[str, dict[str, bool]]
    events: list[ProcessedCalendarEvent]
    first_day: str = ""
    last_day: str = ""
    start_date: str = ""
    hours_prepared: int = 0
    hours_teaching: int = 0


class CalendarAnalyzer:
    def __init__(self, tags: list[str]):
        self.tags = tags

    def analyze(self, events: list[dict[str, Any]]) -> CalendarReport:
        state = _AnalysisState(day_tags={}, events=[])
        for event in events:
            self._process_event(event, state)

        return CalendarReport(
            events=state.events,
            day_tags=state.day_tags,
            first_day=state.first_day,
            last_day=state.last_day,
            start_date=state.start_date,
            hours_prepared=state.hours_prepared,
            hours_teaching=state.hours_teaching,
        )

    def _process_event(
        self,
        event: dict[str, Any],
        state: _AnalysisState,
    ) -> None:
        start = event["start"].get("dateTime", event["start"].get("date"))
        end = event["end"].get("dateTime", event["end"].get("date"))
        summary = event.get("summary", "(kein Titel)")
        day = start[:10]
        start_dt = parser.parse(start)
        end_dt = parser.parse(end)
        state.start_date = start_dt.strftime("%d.%m.%Y")

        event_is_tagged = self._event_is_tagged(summary)
        if not event_is_tagged:
            return

        self._process_tagged_event(event, summary, day, start_dt, end_dt, state)

    def _event_is_tagged(self, summary: str) -> bool:
        tag_matches: list[bool] = []
        for tag in self.tags:
            tag_matches.append(tag in summary)

        return True in tag_matches

    def _set_first_day(self, state: _AnalysisState) -> None:
        first_day_is_missing = not state.first_day
        if first_day_is_missing:
            state.first_day = state.start_date

    def _process_tagged_event(
        self,
        event: dict[str, Any],
        summary: str,
        day: str,
        start_dt: Any,
        end_dt: Any,
        state: _AnalysisState,
    ) -> None:
        self._set_first_day(state)
        self._ensure_day_tags(day, state)
        self._set_preparation_tag(summary, day, state)
        self._set_teaching_tag(summary, day, state)

        state.last_day = state.start_date
        duration = end_dt - start_dt
        decimal_hours = duration.total_seconds() / 3600
        total_minutes = int(duration.total_seconds() // 60)
        hours = total_minutes // 60

        self._add_preparation_hours(summary, state)
        self._add_teaching_hours(summary, hours, state)

        state.events.append(
            ProcessedCalendarEvent(
                start_date=state.start_date,
                decimal_hours=decimal_hours,
                description=event.get("description", ""),
                first_day=state.first_day,
                last_day=state.last_day,
            )
        )

    def _ensure_day_tags(self, day: str, state: _AnalysisState) -> None:
        day_is_missing = day not in state.day_tags
        if day_is_missing:
            state.day_tags[day] = {"vor": False, "pro": False}

    def _set_preparation_tag(
        self, summary: str, day: str, state: _AnalysisState
    ) -> None:
        has_preparation_tag = "#vor" in summary or "#Vor" in summary
        if has_preparation_tag:
            state.day_tags[day]["vor"] = True

    def _set_teaching_tag(
        self, summary: str, day: str, state: _AnalysisState
    ) -> None:
        has_teaching_tag = "#pro" in summary or "#Pro" in summary
        if has_teaching_tag:
            state.day_tags[day]["pro"] = True

    def _add_preparation_hours(
        self, summary: str, state: _AnalysisState
    ) -> None:
        has_preparation_tag = "#vor" in summary or "#Vor" in summary
        if has_preparation_tag:
            state.hours_prepared += 1

    def _add_teaching_hours(
        self, summary: str, hours: int, state: _AnalysisState
    ) -> None:
        has_teaching_tag = "#pro" in summary or "#Pro" in summary
        if has_teaching_tag:
            state.hours_teaching += hours
