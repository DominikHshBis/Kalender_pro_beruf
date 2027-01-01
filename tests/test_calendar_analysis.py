import unittest

from app.calendar_analysis import CalendarAnalyzer


class CalendarAnalyzerTests(unittest.TestCase):
    def test_analyze_preserves_tagged_event_totals_and_dates(self):
        events = [
            {
                "start": {"dateTime": "2026-05-01T09:00:00+02:00"},
                "end": {"dateTime": "2026-05-01T10:00:00+02:00"},
                "summary": "Other event",
            },
            {
                "start": {"dateTime": "2026-05-02T09:00:00+02:00"},
                "end": {"dateTime": "2026-05-02T10:00:00+02:00"},
                "summary": "#Vor Vorbereitung",
                "description": "Vorbereitung",
            },
            {
                "start": {"dateTime": "2026-05-03T09:00:00+02:00"},
                "end": {"dateTime": "2026-05-03T11:30:00+02:00"},
                "summary": "#Pro Unterricht",
            },
        ]

        report = CalendarAnalyzer(tags=["#"]).analyze(events)

        self.assertEqual(report.first_day, "02.05.2026")
        self.assertEqual(report.last_day, "03.05.2026")
        self.assertEqual(report.hours_prepared, 1)
        self.assertEqual(report.hours_teaching, 2)
        decimal_hours: list[float] = []
        for event in report.events:
            decimal_hours.append(event.decimal_hours)

        self.assertEqual(decimal_hours, [1.0, 2.5])
        self.assertEqual(report.events[0].description, "Vorbereitung")
        self.assertEqual(report.day_tags["2026-05-02"], {"vor": True, "pro": False})
        self.assertEqual(report.day_tags["2026-05-03"], {"vor": False, "pro": True})

    def test_analyze_empty_events_returns_empty_report(self):
        report = CalendarAnalyzer(tags=["#"]).analyze([])

        self.assertEqual(report.events, [])
        self.assertEqual(report.day_tags, {})
        self.assertEqual(report.first_day, "")
        self.assertEqual(report.last_day, "")
        self.assertEqual(report.start_date, "")
        self.assertEqual(report.hours_prepared, 0)
        self.assertEqual(report.hours_teaching, 0)


if __name__ == "__main__":
    unittest.main()
