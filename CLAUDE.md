# ShChLtd Planner manipulation scripts

Python scripts that move and tidy tasks between Microsoft To Do, Planner and SharePoint for
ShCh Ltd, run as Railway services. More scripts will be added; keep each one a standalone
`<name>.py` at the repo root with its tests in `tests/test_<name>.py`, sharing
`requirements.txt`.

## Conventions

- Microsoft Graph, delegated permissions (signed in as the owner). The To Do API has no
  application permissions, so background scripts sign in once with the device-code flow and keep
  the MSAL token cache on the Railway volume (`WORKER_DATA_DIR`, `/data` on Railway). Never
  commit token caches, state files or `.env`.
- Dedicated Entra app registration for these scripts, separate from the LinkedIn-saved-posts app
  and the claude-mcp-m365 MCP server's apps. Public client (no secret), "Allow public client
  flows" = Yes. Add a Graph scope to the app only when a script needs it, and list it in README.
- Never delete the user's tasks; complete them instead. Only exception, at the owner's request:
  todo_to_planner.py deletes a recurring To Do task once its series is recreated in Planner.
- Tests: `python -m unittest discover -s tests`, with Graph faked (no network).
- Single user, no customers: commit and push straight to `main` (Railway deploys from it). No
  feature branches or PRs; run the tests before pushing.

## todo_to_planner.py (status: deployed on Railway, being tested)

Replaces the Power Automate flow "Bus TO DO, 'MOVE' list -> Planner v2 attachments", which was
flaky and hard to change. Decisions made with the owner:

- Runs silently in the background on Railway (always-on loop, every 15 min; `POLL_MINUTES`).
  Not exposed via MCP. Exactly one log line per task: `ddd d-mmm-yy: <title>`, plus
  ` (repeat OK: weekly on Saturday, next ...)` for recurring ones, or ERROR
  `ddd d-mmm-yy: [MOVE FAIL recurrence]|[FAIL MOVE] <title> (<reason>; parked in '<list>')`;
  a failed run that will retry logs `<title> failed (attempt n of 3, will retry): <error>`.
  Nothing on runs that move nothing.
- Carries title, notes (HTML -> text), steps -> checklist (ticked state kept; overflow beyond
  20 items / 100 chars goes in the description), due date, star -> priority Important,
  attachments -> SharePoint `/sites/Contractingtasks`, "Attachments from To Do move/<title> (<id>)/",
  linked as Planner references.
- Recurring tasks move as a whole series, immediately: the Planner task gets the same repeat
  (Planner recurrence, Graph beta; To Do end dates dropped) and the To Do task is deleted, so the
  series lives only in Planner. (Changed 28-Nov-26 from "move each occurrence when due".)
  The repeat is read back to confirm it. If Planner can't hold it (weekly, several days, every
  2+ weeks: checked up front; or refused/dropped), the task is NOT moved but parked as
  "[MOVE FAIL recurrence] <title>".
- Parking (owner's decision 28-Nov-26) is the only time a task goes to `FAIL_LIST`
  ("From Thoughts App"): for the recurrence case, and as "[FAIL MOVE] <title>" for any other
  error after `MOVE_ATTEMPTS` (3) failed runs in a row. It copies the task (repeat, notes, steps,
  star, due, attachments up to 3 MB), removes the worker's own Planner task for it, then deletes
  the original if recurring (else completes it). No list / too-big attachment: original kept. Owner is watching the beta API for a
  few weeks. Plan B is parked (not imported) in `parked/recurrence_reminder.py`, tested by
  `tests/test_recurrence_reminder.py`; wire it in only when the owner says. It adds a starred,
  daily-repeating To Do reminder "Make a planned entry recurring <word>: <title>" linked to the
  Planner task, in the default list (not the move list, or it would be moved). Graph has no My Day.
- Per-task state file makes reruns resume without duplicate Planner tasks.
- Planner plan: `PLANNER_PLAN_ID` (the old flow used plan `Zfl6utBymEy9ClrC2bM7PpgAEKnm`,
  group `7a63d853-ff33-4d84-a905-7a0f0cd8b209`); no bucket set unless `PLANNER_BUCKET_ID`.

Done 28-Nov-26: app registration, Railway service (volume `/data`), sign-in, Power Automate
flow switched off. Now: owner testing with copies of tasks, `POLL_MINUTES=1` set on Railway
for testing (remove afterwards), watching the `repeat OK` / `MOVE FAIL` log lines. The
testing "MOVED" copy was removed on 28-Nov-26.
