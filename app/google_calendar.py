import calendar
from datetime import date, datetime
from typing import Any
from zoneinfo import ZoneInfo

from google.oauth2 import service_account
from googleapiclient.discovery import build


class GoogleCalendarClient:
    def __init__(
        self,
        calendar_id: str,
        scopes: list[str],
        credentials_info: dict[str, Any],
    ):
        credentials = service_account.Credentials.from_service_account_info(
            credentials_info, scopes=scopes
        )
        self.calendar_id = calendar_id
        self.service = build("calendar", "v3", credentials=credentials)

    def fetch_current_month_events(
        self,
        report_month: date | None = None,
    ) -> list[dict[str, Any]]:
        berlin = ZoneInfo("Europe/Berlin")
        now = datetime.now(berlin)
        selected_year = now.year
        selected_month = now.month

        report_month_was_given = report_month is not None
        if report_month_was_given:
            selected_year = report_month.year
            selected_month = report_month.month

        first_local = datetime(selected_year, selected_month, 1, 0, 0, 0, tzinfo=berlin)
        last_local = datetime(
            selected_year,
            selected_month,
            calendar.monthrange(selected_year, selected_month)[1],
            23,
            59,
            59,
            tzinfo=berlin,
        )

        first_utc = first_local.astimezone(ZoneInfo("UTC"))
        last_utc = last_local.astimezone(ZoneInfo("UTC"))

        time_min = first_utc.isoformat().replace("+00:00", "Z")
        time_max = last_utc.isoformat().replace("+00:00", "Z")

        events_result = (
            self.service.events()
            .list(
                calendarId=self.calendar_id,
                timeMin=time_min,
                timeMax=time_max,
                singleEvents=True,
                orderBy="startTime",
                timeZone="Europe/Berlin",
            )
            .execute()
        )
        return events_result.get("items", [])
