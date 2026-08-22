import datetime
import unittest
from types import SimpleNamespace

import app as app_module


class StatusNormalizationTests(unittest.TestCase):
    def test_normalizes_legacy_canvas_variants(self):
        self.assertEqual(app_module.normalize_bid_status('For Canvas'), 'For Canvass')
        self.assertEqual(app_module.normalize_bid_status('for canvassing'), 'For Canvass')
        self.assertEqual(app_module.normalize_bid_status('for canvass'), 'For Canvass')

    def test_status_options_use_single_canonical_value(self):
        options = app_module.get_bid_status_options(['For Canvas', 'For Canvassing'])
        self.assertIn('For Canvass', options)
        self.assertNotIn('For Canvas', options)
        self.assertNotIn('For Canvassing', options)

    def test_parses_datetime_with_seconds_and_z_suffix(self):
        parsed = app_module.parse_datetime_input_value('2026-07-15T10:30:00Z')
        self.assertEqual(parsed, datetime.datetime(2026, 7, 15, 10, 30))

    def test_groups_weekly_items_by_calendar_week(self):
        bids = [
            SimpleNamespace(date_monitored=datetime.date(2026, 7, 15), date_added=datetime.date(2026, 7, 15)),
            SimpleNamespace(date_monitored=datetime.date(2026, 7, 16), date_added=datetime.date(2026, 7, 16)),
            SimpleNamespace(date_monitored=datetime.date(2026, 7, 8), date_added=datetime.date(2026, 7, 8)),
        ]

        grouped = app_module.group_bids_into_weeks(bids)

        self.assertEqual(list(grouped.keys()), ['Week of 2026-07-06', 'Week of 2026-07-13'])
        self.assertEqual(len(grouped['Week of 2026-07-13']), 2)
        self.assertEqual(len(grouped['Week of 2026-07-06']), 1)


if __name__ == '__main__':
    unittest.main()
