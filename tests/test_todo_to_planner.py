import base64
import json
import tempfile
import unittest
from datetime import date
from pathlib import Path
from urllib.parse import unquote

import todo_to_planner as w

LIST_ID = "LIST1"
BASE = f"/me/todo/lists/{LIST_ID}/tasks"


class FakeResponse:
    def __init__(self, status=200, payload=None, content=None, headers=None):
        self.status_code = status
        self.ok = 200 <= status < 300
        self._payload = payload
        if content is not None:
            self.content = content
        else:
            self.content = b"" if payload is None else json.dumps(payload).encode()
        self.text = self.content.decode(errors="replace")
        self.headers = headers or {}

    def json(self):
        if self._payload is None:
            raise ValueError("no body")
        return self._payload


class FakeGraph:
    """In-memory To Do list, Planner plan and SharePoint drive behind a requests-like session."""

    def __init__(self, tasks, steps=None, attachments=None, fail_details_patch=0, fail_recurrence=0,
                 recurrence_status=400, ignore_recurrence=False):
        self.tasks = {t["id"]: t for t in tasks}
        self.steps = steps or {}
        self.attachments = attachments or {}
        self.planner = {}
        self.details = {}
        self.files = {}
        self.fail_details_patch = fail_details_patch
        self.fail_recurrence = fail_recurrence
        self.recurrence = {}
        self.recurrence_status = recurrence_status
        self.ignore_recurrence = ignore_recurrence
        self.reminders = []
        self.copies = {}
        self.calls = []

    def request(self, method, url, headers=None, params=None, data=None, timeout=None):
        path = url.replace(w.GRAPH, "")
        body = json.loads(data) if data and headers.get("Content-Type", "").startswith("application/json") else None
        self.calls.append((method, path, params, body))
        if method == "GET" and path == "/me/todo/lists":
            return FakeResponse(200, {"value": [{"id": "DEF", "displayName": "Tasks",
                                                 "wellknownListName": "defaultList"},
                                                {"id": "X", "displayName": "Groceries"},
                                                {"id": "KEEP", "displayName": "From Thoughts App"},
                                                {"id": LIST_ID, "displayName": "Move to planner"}]})
        if method == "GET" and path == BASE:
            assert params == {"$filter": "status ne 'completed'"}
            return FakeResponse(200, {"value": [t for t in self.tasks.values() if t["status"] != "completed"]})
        if path.startswith(BASE + "/"):
            rest = path[len(BASE) + 1:].split("/")
            tid = rest[0]
            if method == "GET" and rest[1:] == ["checklistItems"]:
                return FakeResponse(200, {"value": self.steps.get(tid, [])})
            if method == "GET" and rest[1:] == ["attachments"]:
                return FakeResponse(200, {"value": self.attachments.get(tid, [])})
            if method == "GET" and len(rest) == 4 and rest[3] == "$value":
                return FakeResponse(200, content=f"bytes-of-{rest[2]}".encode())
            if method == "PATCH" and len(rest) == 1:
                self.tasks[tid].update(body)
                return FakeResponse(200, self.tasks[tid])
            if method == "DELETE" and len(rest) == 1:
                del self.tasks[tid]
                return FakeResponse(204)
        if path.startswith(w.GRAPH_BETA + "/planner/tasks/"):
            pid = path.split("/")[-1]
            if method == "GET":
                return FakeResponse(200, {"id": pid, "@odata.etag": 'W/"t"',
                                          "recurrence": self.recurrence.get(pid)})
            if method == "PATCH":
                assert headers["If-Match"] == 'W/"t"'
                if self.fail_recurrence:
                    self.fail_recurrence -= 1
                    return FakeResponse(self.recurrence_status, {"error": {"message": "bad pattern"}})
                if not self.ignore_recurrence:
                    self.recurrence[pid] = body["recurrence"]
                return FakeResponse(204)
        if method == "POST" and path == "/me/todo/lists/KEEP/tasks":
            cid = f"C{len(self.copies) + 1}"
            self.copies[cid] = {**body, "steps": [], "attachments": []}
            return FakeResponse(201, {"id": cid, **body})
        if method == "POST" and path.startswith("/me/todo/lists/KEEP/tasks/"):
            kind = "attachments" if path.endswith("/attachments") else "steps"
            self.copies[path.split("/")[6]][kind].append(body)
            return FakeResponse(201, body)
        if method == "POST" and path == "/me/todo/lists/DEF/tasks":
            self.reminders.append(body)
            return FakeResponse(201, {"id": "R1", **body})
        if path.startswith("/planner/tasks/") and path.count("/") == 3:
            pid = path.split("/")[3]
            if method == "GET":
                return FakeResponse(200, {"id": pid, "@odata.etag": 'W/"p"'})
            if method == "DELETE":
                assert headers["If-Match"] == 'W/"p"'
                del self.planner[pid]
                return FakeResponse(204)
        if method == "POST" and path == "/planner/tasks":
            pid = f"P{len(self.planner) + 1}"
            self.planner[pid] = body
            self.details[pid] = {"description": "", "checklist": {}, "references": {}}
            return FakeResponse(201, {"id": pid, **body})
        if path.startswith("/planner/tasks/") and path.endswith("/details"):
            pid = path.split("/")[3]
            if method == "GET":
                return FakeResponse(200, {**self.details[pid], "@odata.etag": 'W/"1"'})
            if method == "PATCH":
                assert headers["If-Match"] == 'W/"1"'
                if self.fail_details_patch:
                    self.fail_details_patch -= 1
                    return FakeResponse(500, {"error": {"message": "boom"}})
                self.details[pid].update(body)
                return FakeResponse(204)
        if method == "GET" and path.startswith("/sites/") and path.endswith("/drive"):
            return FakeResponse(200, {"id": "DRIVE"})
        if method == "GET" and path.startswith("/sites/"):
            return FakeResponse(200, {"id": "SITE"})
        if method == "PUT" and path.startswith("/drives/DRIVE/root:/"):
            assert params == {"@microsoft.graph.conflictBehavior": "replace"}
            file_path = unquote(path[len("/drives/DRIVE/root:/"):-len(":/content")])
            self.files[file_path] = data
            return FakeResponse(201, {"webUrl": "https://t.sharepoint.com/sites/C/Shared Documents/" + file_path})
        raise AssertionError(f"unexpected {method} {path}")


def task(tid, title="Task", **extra):
    return {"id": tid, "title": title, "status": "notStarted", "importance": "normal",
            "body": {"content": "", "contentType": "text"}, "hasAttachments": False, **extra}


class MoverTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.cfg = w.Config(client_id="c", tenant_id="t", plan_id="PLAN",
                            data_dir=Path(self.tmp.name))

    def tearDown(self):
        self.tmp.cleanup()

    def mover(self, fake, today=date(2026, 11, 28), dry_run=False):
        state = w.State(self.cfg.data_dir / "state.json")
        return w.Mover(w.Graph(lambda: "tok", session=fake), self.cfg, state,
                       today=lambda: today, dry_run=dry_run)

    def test_moves_everything_from_the_screenshot_task(self):
        t = task("T1", "FEB: Start paying VAT", importance="high",
                 body={"content": "I need to start paying that.", "contentType": "text"},
                 dueDateTime={"dateTime": "2026-11-28T00:00:00.0000000", "timeZone": "UTC"},
                 recurrence={"pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["saturday"],
                                         "firstDayOfWeek": "sunday", "dayOfMonth": 0, "month": 0,
                                         "index": "first"},
                             "range": {"type": "noEnd", "startDate": "2026-11-28"}})
        steps = {"T1": [{"displayName": "transfer money from tide", "isChecked": True},
                        {"displayName": "switch DD to be from Starling", "isChecked": False}]}
        fake = FakeGraph([t], steps=steps)
        self.assertEqual(self.mover(fake).run_once(), 1)

        created = fake.planner["P1"]
        self.assertEqual(created["title"], "FEB: Start paying VAT")
        self.assertEqual(created["planId"], "PLAN")
        self.assertEqual(created["priority"], 3)
        self.assertEqual(created["dueDateTime"], "2026-11-28T12:00:00Z")
        details = fake.details["P1"]
        self.assertEqual(details["description"], "I need to start paying that.")
        items = sorted((c["title"], c["isChecked"]) for c in details["checklist"].values())
        self.assertEqual(items, [("switch DD to be from Starling", False),
                                 ("transfer money from tide", True)])
        self.assertEqual(fake.recurrence["P1"], {"schedule": {
            "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["saturday"],
                        "firstDayOfWeek": "sunday"},
            "patternStartDateTime": "2026-11-28T12:00:00Z"}})
        # The series moved to Planner, so the To Do task is deleted, not completed.
        self.assertNotIn("T1", fake.tasks)
        self.assertEqual(fake.copies, {})

    def test_other_errors_park_one_off_task_after_three_attempts(self):
        fake = FakeGraph([task("T1", "Call accountant")], fail_details_patch=99)
        with self.assertLogs("todo_to_planner", "INFO") as logs:
            for _ in range(2):
                self.assertEqual(self.mover(fake).run_once(), 0)
            self.assertEqual(fake.copies, {})
            self.assertEqual(fake.tasks["T1"]["status"], "notStarted")
            self.mover(fake).run_once()
        self.assertEqual(len(logs.output), 3)
        self.assertIn("Call accountant failed (attempt 1 of 3, will retry): Graph 500", logs.output[0])
        self.assertIn("ERROR:todo_to_planner:Sat 28-Nov-26: [FAIL MOVE] Call accountant (Graph 500",
                      logs.output[2])
        [c] = fake.copies.values()
        self.assertEqual(c["title"], "[FAIL MOVE] Call accountant")
        self.assertEqual(fake.planner, {})                      # its half-made Planner task removed
        self.assertEqual(fake.tasks["T1"]["status"], "completed")  # one-off: completed, not deleted
        self.assertNotIn(("DELETE", f"{BASE}/T1"), [c[:2] for c in fake.calls])

    def test_missing_fail_list_keeps_original(self):
        self.cfg.fail_list = "Nope"
        t = task("T1", recurrence={"pattern": {"type": "weekly", "interval": 2,
                                               "daysOfWeek": ["monday", "friday"]}})
        fake = FakeGraph([t])
        for _ in range(4):
            self.mover(fake).run_once()
        self.assertIn("T1", fake.tasks)
        self.assertEqual(fake.copies, {})

    def test_one_off_task_is_completed_not_deleted(self):
        fake = FakeGraph([task("T1")])
        self.assertEqual(self.mover(fake).run_once(), 1)
        self.assertEqual(fake.tasks["T1"]["status"], "completed")
        self.assertNotIn("DELETE", [c[0] for c in fake.calls])
        self.assertEqual(fake.recurrence, {})

    def test_recurring_task_moves_now_even_if_not_due(self):
        t = task("T1", dueDateTime={"dateTime": "2026-12-05T00:00:00.0000000"},
                 recurrence={"pattern": {"type": "absoluteMonthly", "interval": 1, "dayOfMonth": 5,
                                         "daysOfWeek": [], "index": "first", "month": 0}})
        fake = FakeGraph([t])
        self.assertEqual(self.mover(fake).run_once(), 1)
        self.assertEqual(fake.planner["P1"]["dueDateTime"], "2026-12-05T12:00:00Z")
        self.assertEqual(fake.recurrence["P1"]["schedule"],
                         {"pattern": {"type": "absoluteMonthly", "interval": 1, "dayOfMonth": 5},
                          "patternStartDateTime": "2026-12-05T12:00:00Z"})
        self.assertNotIn("T1", fake.tasks)

    def test_repeat_is_checked_and_logged(self):
        t = task("T1", "Pay VAT", recurrence={"pattern": {"type": "weekly", "interval": 1,
                                                          "daysOfWeek": ["saturday"]}})
        with self.assertLogs("todo_to_planner", "INFO") as logs:
            self.mover(FakeGraph([t])).run_once()
        self.assertEqual([l.split(":", 2)[2] for l in logs.output],
                         ["Sat 28-Nov-26: Pay VAT (repeat OK: weekly on Saturday)"])

    def test_unrepeatable_pattern_is_not_moved_but_parked_with_its_repeat(self):
        rec = {"pattern": {"type": "weekly", "interval": 3, "daysOfWeek": ["friday", "saturday"]},
               "range": {"type": "noEnd", "startDate": "2026-11-28"}}
        t = task("T1", "recurring test", recurrence=rec, hasAttachments=True,
                 dueDateTime={"dateTime": "2026-11-28T00:00:00.0000000", "timeZone": "UTC"})
        fake = FakeGraph([t], steps={"T1": [{"displayName": "a", "isChecked": False}]},
                         attachments={"T1": [{"id": "A1", "name": "x.pdf", "contentType": "application/pdf"}]})
        with self.assertLogs("todo_to_planner", "INFO") as logs:
            self.mover(fake).run_once()
        out = "\n".join(logs.output)
        self.assertEqual(len(logs.output), 1)
        self.assertIn("ERROR:todo_to_planner:Sat 28-Nov-26: [MOVE FAIL recurrence] recurring test "
                      "(Planner can't repeat every 3 weeks on 2 days; parked in 'From Thoughts App')", out)
        self.assertEqual(fake.planner, {})          # nothing created in Planner
        self.assertEqual(fake.files, {})            # nothing uploaded to SharePoint
        self.assertNotIn("T1", fake.tasks)
        [c] = fake.copies.values()
        self.assertEqual(c["title"], "[MOVE FAIL recurrence] recurring test")
        self.assertEqual(c["recurrence"], rec)      # the series carries on in From Thoughts App
        self.assertEqual(c["steps"], [{"displayName": "a", "isChecked": False}])
        self.assertEqual(c["attachments"][0]["name"], "x.pdf")
        self.assertEqual(c["attachments"][0]["contentBytes"], base64.b64encode(b"bytes-of-A1").decode())

    def test_refused_repeat_removes_own_planner_task_and_parks_series(self):
        t = task("T1", "Pay VAT", recurrence={"pattern": {"type": "weekly", "interval": 1}})
        fake = FakeGraph([t], fail_recurrence=1)
        with self.assertLogs("todo_to_planner", "INFO") as logs:
            self.mover(fake).run_once()
        self.assertEqual(len(logs.output), 1)
        self.assertIn("[MOVE FAIL recurrence] Pay VAT", logs.output[0])
        self.assertEqual(fake.planner, {})          # its own one-off Planner task removed
        self.assertNotIn("T1", fake.tasks)
        [c] = fake.copies.values()
        self.assertEqual(c["title"], "[MOVE FAIL recurrence] Pay VAT")
        self.assertEqual(fake.reminders, [])

    def test_silently_ignored_recurrence_counts_as_failed(self):
        t = task("T1", "Pay VAT", recurrence={"pattern": {"type": "daily", "interval": 1}})
        fake = FakeGraph([t], ignore_recurrence=True)
        with self.assertLogs("todo_to_planner", "INFO") as logs:
            self.mover(fake).run_once()
        self.assertIn("(Planner task has no repeat", "\n".join(logs.output))
        self.assertEqual(fake.planner, {})
        self.assertEqual([c["title"] for c in fake.copies.values()], ["[MOVE FAIL recurrence] Pay VAT"])

    def test_planner_can_repeat(self):
        self.assertTrue(w.planner_can_repeat({"type": "weekly", "interval": 3, "daysOfWeek": ["friday"]})[0])
        self.assertTrue(w.planner_can_repeat({"type": "weekly", "interval": 1,
                                              "daysOfWeek": ["monday", "friday"]})[0])
        self.assertFalse(w.planner_can_repeat({"type": "weekly", "interval": 2,
                                               "daysOfWeek": ["monday", "friday"]})[0])

    def test_repeat_word(self):
        self.assertEqual(w.repeat_word({"type": "daily", "interval": 1}), "daily")
        self.assertEqual(w.repeat_word({"type": "weekly", "interval": 1}), "weekly")
        self.assertEqual(w.repeat_word({"type": "relativeMonthly", "interval": 1}), "monthly")
        self.assertEqual(w.repeat_word({"type": "absoluteYearly", "interval": 1}), "yearly")
        self.assertEqual(w.repeat_word({"type": "weekly", "interval": 2}), "every 2 weeks")

    def test_graph_outage_on_recurrence_keeps_todo_and_resumes_without_duplicate(self):
        t = task("T1", recurrence={"pattern": {"type": "daily", "interval": 2}})
        fake = FakeGraph([t], fail_recurrence=1, recurrence_status=500)
        self.assertEqual(self.mover(fake).run_once(), 0)
        self.assertIn("T1", fake.tasks)  # series not lost while Planner has no repeat
        self.assertEqual(self.mover(fake).run_once(), 1)
        self.assertEqual(list(fake.planner), ["P1"])
        self.assertEqual(fake.recurrence["P1"]["schedule"]["pattern"], {"type": "daily", "interval": 2})
        self.assertNotIn("T1", fake.tasks)

    def test_non_recurring_future_task_moves_now(self):
        fake = FakeGraph([task("T1", dueDateTime={"dateTime": "2027-01-01T00:00:00"})])
        self.assertEqual(self.mover(fake).run_once(), 1)

    def test_each_task_gets_only_its_own_attachments(self):
        tasks = [task("AAAAAAAA1", "One", hasAttachments=True),
                 task("BBBBBBBB2", "Two", hasAttachments=True)]
        atts = {"AAAAAAAA1": [{"id": "a1", "name": "scan.pdf", "contentType": "application/pdf"}],
                "BBBBBBBB2": [{"id": "b1", "name": "scan.pdf", "contentType": "application/pdf"}]}
        fake = FakeGraph(tasks, attachments=atts)
        self.mover(fake).run_once()
        self.assertEqual(len(fake.files), 2, "same filename on two tasks must not collide")
        for pid in ("P1", "P2"):
            refs = fake.details[pid]["references"]
            self.assertEqual(len(refs), 1)
            (key, ref), = refs.items()
            self.assertEqual(ref["alias"], "scan.pdf")
            self.assertNotIn(".", key)
            self.assertNotIn(":", key)
        self.assertEqual(fake.files["Attachments from To Do move/One (AAAAAAA1)/scan.pdf"], b"bytes-of-a1")

    def test_failed_run_resumes_without_duplicate_planner_task(self):
        fake = FakeGraph([task("T1", "Resume me")], fail_details_patch=1)
        mover = self.mover(fake)
        self.assertEqual(mover.run_once(), 0)  # failure is logged, not raised
        self.assertEqual(len(fake.planner), 1)
        self.assertEqual(fake.tasks["T1"]["status"], "notStarted")
        self.assertEqual(self.mover(fake).run_once(), 1)  # fresh process, state from disk
        self.assertEqual(len(fake.planner), 1)
        self.assertEqual(fake.tasks["T1"]["status"], "completed")

    def test_dry_run_changes_nothing(self):
        fake = FakeGraph([task("T1")])
        self.mover(fake, dry_run=True).run_once()
        self.assertEqual([c[0] for c in fake.calls if c[0] != "GET"], [])

    def test_missing_list_moves_nothing(self):
        self.cfg.source_list = "Nope"
        fake = FakeGraph([task("T1")])
        self.assertEqual(self.mover(fake).run_once(), 0)


class HelperTests(unittest.TestCase):
    def test_html_notes_become_text(self):
        body = {"contentType": "html",
                "content": "<html><head><style>p{}</style></head><body><p>Hi&nbsp;there</p>"
                           "<ul><li>one</li><li>two &amp; three</li></ul></body></html>"}
        self.assertEqual(w.notes_text(body), "Hi there\n\n- one\n\n- two & three")

    def test_steps_beyond_planner_limits_go_to_description(self):
        steps = [{"displayName": f"s{i}", "isChecked": False} for i in range(21)]
        steps.append({"displayName": "x" * 101, "isChecked": True})
        checklist, overflow = w.split_steps(steps)
        self.assertEqual(len(checklist), 20)
        self.assertEqual(overflow, ["[ ] s20", "[x] " + "x" * 101])
        self.assertIn("didn't fit", w.build_description("notes", overflow))

    def test_reference_key_encoding(self):
        self.assertEqual(w.reference_key("https://a.b/c%20d#e@f"),
                         "https%3A//a%2Eb/c%2520d%23e%40f")

    def test_safe_name(self):
        self.assertEqual(w.safe_name('a/b:c*?"<>|#%.'), "a_b_c________")
        self.assertEqual(w.safe_name("..."), "untitled")

    def test_priority(self):
        self.assertEqual([w.planner_priority(i) for i in ("high", "normal", "low", None)], [3, 5, 9, 5])


if __name__ == "__main__":
    unittest.main()
