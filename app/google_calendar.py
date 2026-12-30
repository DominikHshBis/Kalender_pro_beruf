import calendar
from datetime import datetime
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

    def fetch_current_month_events(self) -> list[dict[str, Any]]:
        berlin = ZoneInfo("Europe/Berlin")
        now = datetime.now(berlin)

        first_local = datetime(now.year, now.month, 1, 0, 0, 0, tzinfo=berlin)
        last_local = datetime(
            now.year,
            now.month,
            calendar.monthrange(now.year, now.month)[1],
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
