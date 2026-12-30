import unittest

from app.configuration import _parse_scopes, _parse_string_value


class ScopeParsingTests(unittest.TestCase):
    def test_parse_json_encoded_scope_string(self):
        self.assertEqual(
            _parse_scopes('"https://www.googleapis.com/auth/calendar"'),
            ["https://www.googleapis.com/auth/calendar"],
        )

    def test_parse_json_scope_list(self):
        self.assertEqual(
            _parse_scopes(
                '["https://www.googleapis.com/auth/calendar",'
                '"https://www.googleapis.com/auth/calendar.readonly"]'
            ),
            [
                "https://www.googleapis.com/auth/calendar",
                "https://www.googleapis.com/auth/calendar.readonly",
            ],
        )

    def test_parse_comma_separated_scopes(self):
        self.assertEqual(
            _parse_scopes(
                "https://www.googleapis.com/auth/calendar,"
                "https://www.googleapis.com/auth/calendar.readonly"
            ),
            [
                "https://www.googleapis.com/auth/calendar",
                "https://www.googleapis.com/auth/calendar.readonly",
            ],
        )


class EnvironmentStringParsingTests(unittest.TestCase):
    def test_parse_json_quoted_value(self):
        self.assertEqual(
            _parse_string_value('"calendar@example.com"', "CALENDAR_ID"),
            "calendar@example.com",
        )

    def test_preserve_unquoted_value(self):
        self.assertEqual(
            _parse_string_value("primary", "CALENDAR_ID"),
            "primary",
        )


if __name__ == "__main__":
    unittest.main()
