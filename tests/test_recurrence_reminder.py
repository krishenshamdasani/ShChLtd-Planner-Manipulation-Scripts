"""Keeps the parked Plan B (parked/recurrence_reminder.py) working while it isn't wired in."""
import unittest
from datetime import date
from pathlib import Path

import todo_to_planner as w
from parked.recurrence_reminder import add_recurrence_reminder
from tests.test_todo_to_planner import FakeGraph, task


class RecurrenceReminderTests(unittest.TestCase):
    def test_starred_daily_reminder_linked_to_planner(self):
        fake = FakeGraph([])
        cfg = w.Config(client_id="c", tenant_id="t", plan_id="PLAN", data_dir=Path("."))
        t = task("T1", "Pay VAT", recurrence={"pattern": {"type": "weekly", "interval": 1,
                                                          "daysOfWeek": ["saturday"]}})
        add_recurrence_reminder(w.Graph(lambda: "tok", session=fake), cfg, date(2026, 11, 28),
                                t, "Pay VAT", "P1")
        [r] = fake.reminders
        url = "https://tasks.office.com/t/Home/Task/P1"
        self.assertEqual(r["title"], "Make a planned entry recurring weekly: Pay VAT")
        self.assertEqual(r["importance"], "high")
        self.assertEqual(r["recurrence"]["pattern"], {"type": "daily", "interval": 1})
        self.assertEqual(r["dueDateTime"]["dateTime"], "2026-11-28T00:00:00")
        self.assertEqual(r["linkedResources"][0]["webUrl"], url)
        self.assertIn(url, r["body"]["content"])
        self.assertIn("weekly on Saturday", r["body"]["content"])
