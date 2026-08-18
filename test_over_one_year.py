import importlib.util
import unittest
from unittest import mock
from pathlib import Path


SCRIPT = Path(__file__).with_name(
    "Python-Graph-OverOneYearMastersCheck-Delegated.py"
)
SPEC = importlib.util.spec_from_file_location("over_one_year", SCRIPT)
over_one_year = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(over_one_year)


def event(recurrence_range, pattern=None):
    return {
        "recurrence": {
            "range": recurrence_range,
            "pattern": pattern or {"type": "daily", "interval": 1},
        }
    }


class SpansMoreThanOneYearTests(unittest.TestCase):
    def test_end_date_must_be_later_than_calendar_anniversary(self):
        exact_year = event(
            {"type": "endDate", "startDate": "2024-02-29", "endDate": "2025-02-28"}
        )
        over_year = event(
            {"type": "endDate", "startDate": "2024-02-29", "endDate": "2025-03-01"}
        )

        self.assertFalse(over_one_year.spans_more_than_one_year(exact_year))
        self.assertTrue(over_one_year.spans_more_than_one_year(over_year))

    def test_no_end_series_is_over_one_year(self):
        recurring_event = event({"type": "noEnd", "startDate": "2025-01-01"})

        self.assertTrue(over_one_year.spans_more_than_one_year(recurring_event))

    def test_numbered_weekly_series_counts_each_selected_day(self):
        pattern = {
            "type": "weekly",
            "interval": 1,
            "daysOfWeek": ["monday", "wednesday"],
            "firstDayOfWeek": "sunday",
        }
        within_year = event(
            {
                "type": "numbered",
                "startDate": "2025-01-06",
                "numberOfOccurrences": 105,
            },
            pattern,
        )
        over_year = event(
            {
                "type": "numbered",
                "startDate": "2025-01-06",
                "numberOfOccurrences": 106,
            },
            pattern,
        )

        self.assertFalse(over_one_year.spans_more_than_one_year(within_year))
        self.assertTrue(over_one_year.spans_more_than_one_year(over_year))

    def test_invalid_relative_pattern_does_not_raise_index_error(self):
        self.assertFalse(
            over_one_year.is_relative_day(
                over_one_year.date(2025, 1, 1), set(), "last"
            )
        )


class GraphRequestTests(unittest.TestCase):
    def test_uses_public_client_delegated_scope_and_events_endpoint(self):
        self.assertEqual(
            over_one_year.CLIENT_ID, "14d82eec-204b-4c2f-b7e8-296a70dab67e"
        )
        self.assertEqual(
            over_one_year.SCOPE, "https://graph.microsoft.com/Calendars.Read"
        )
        self.assertIn("/me/events?", over_one_year.EVENTS_URL)
        self.assertNotIn("calendarView", over_one_year.EVENTS_URL)

    @mock.patch.object(over_one_year, "request_json")
    def test_pages_events_with_bearer_token(self, request_json):
        token = "opaque-value"
        request_json.side_effect = [
            {
                "value": [{"id": "first"}],
                "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/events?$skip=1",
            },
            {"value": [{"id": "second"}]},
        ]

        results = list(over_one_year.get_series_masters(token))

        self.assertEqual(results, [{"id": "first"}, {"id": "second"}])
        self.assertEqual(request_json.call_count, 2)
        for call in request_json.call_args_list:
            self.assertEqual(
                call.kwargs["headers"]["Authorization"].split(), ["Bearer", token]
            )


if __name__ == "__main__":
    unittest.main()
