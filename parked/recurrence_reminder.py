"""
PARKED Plan B for todo_to_planner.py. Not imported by the worker; nothing here runs.

If Planner's beta recurrence API turns out not to be reliable enough, this adds a starred,
daily-repeating reminder to the default To Do list (Tasks), "Make a planned entry recurring
<weekly/monthly/...>: <title>", with a link to the one-off Planner task, so the repeat can be
set by hand. (Graph has no way to put a task in My Day.)

To switch it on, in Mover.move_task's "Repeat FAILED" branch replace the
`recurrence_failed` / `return` lines with:

    from parked.recurrence_reminder import add_recurrence_reminder
    add_recurrence_reminder(self.g, self.cfg, self.today(), task, title, planner_id)

so the code carries on to delete the To Do series. Tested in tests/test_recurrence_reminder.py.
"""

from __future__ import annotations

from datetime import date

from todo_to_planner import PLANNER_TITLE_MAX, Config, Graph, repeat_word


def planner_task_url(tenant_id: str, planner_id: str) -> str:
    return f"https://tasks.office.com/{tenant_id}/Home/Task/{planner_id}"


def add_recurrence_reminder(g: Graph, cfg: Config, today: date, task: dict, title: str,
                            planner_id: str) -> None:
    lists = g.get_all("/me/todo/lists")
    default = next((l for l in lists if l.get("wellknownListName") == "defaultList"), None)
    if default is None:
        raise RuntimeError("No default To Do list for the repeat reminder")
    pattern = (task.get("recurrence") or {}).get("pattern") or {}
    word = repeat_word(pattern)
    url = planner_task_url(cfg.tenant_id, planner_id)
    day = today.isoformat()
    days = ", ".join(d.capitalize() for d in pattern.get("daysOfWeek") or [])
    g.request("POST", f"/me/todo/lists/{default['id']}/tasks", body={
        "title": f"Make a planned entry recurring {word}: {title}"[:PLANNER_TITLE_MAX],
        "importance": "high",
        "body": {"contentType": "text", "content":
                 f"Set Repeat = {word}{' on ' + days if days else ''} on the Planner task:\n{url}\n\n"
                 "Complete this once done (it repeats daily until then)."},
        "dueDateTime": {"dateTime": f"{day}T00:00:00", "timeZone": cfg.tz_name},
        "recurrence": {"pattern": {"type": "daily", "interval": 1},
                       "range": {"type": "noEnd", "startDate": day}},
        "linkedResources": [{"webUrl": url, "applicationName": "Planner", "displayName": title}],
    })
