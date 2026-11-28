# ShChLtd Planner manipulation scripts

Scripts that move and tidy tasks between Microsoft To Do, Planner and SharePoint, run on Railway.
They call Microsoft Graph signed in as you (delegated permissions).

Setup locally:

```bash
python -m venv .venv && .venv/bin/pip install -r requirements.txt
cp .env.example .env   # fill in CLIENT_ID, TENANT_ID, PLANNER_PLAN_ID
python -m unittest discover -s tests
```

## `todo_to_planner.py`: To Do -> Planner worker

`todo_to_planner.py` replaces the Power Automate flow "Bus TO DO, 'MOVE' list -> Planner v2
attachments". It runs as a Railway service. Every 15
minutes it takes each open task in the To Do list whose name contains "Move to planner" and:

- creates a Planner task in `PLANNER_PLAN_ID` with the title, due date and priority (starred = Important);
- puts the notes (HTML turned into plain text) in the description;
- turns the steps into the Planner checklist, ticked steps staying ticked. Steps over Planner's
  limits (20 items, 100 characters) are listed in the description instead of being dropped;
- uploads attachments to `ATTACHMENTS_FOLDER/<task title> (<id>)/` on the
  `ATTACHMENTS_SITE_PATH` site and links them on the Planner task;
- marks the To Do task completed.

A recurring task moves as a whole series, straight away: the Planner task gets the same repeat
(Planner recurrence, set through the Graph beta API; To Do end dates aren't carried, Planner has
none), and the To Do task is then deleted so To Do stops creating occurrences.

After setting the repeat the worker reads the Planner task back. Each task gets one log line:
`Sat 28-Nov-26: <title>`, with ` (repeat OK: weekly on Saturday, next ...)` for recurring ones.

If Planner can't hold the repeat (weekly on several days every 2+ weeks is the known case,
caught before anything is created; or Planner refuses or drops it), the task is NOT moved: it
is copied, repeat included, into `FAIL_LIST` (default "From Thoughts App") as
"[MOVE FAIL recurrence] <title>", and the original is deleted, so the series carries on there.
Any one-off Planner task the worker made for it is removed. Its log line is
`Sat 28-Nov-26: [MOVE FAIL recurrence] <title> (<reason>; parked in 'From Thoughts App')`.

While testing, a recurring task is first copied (Graph can't move tasks between lists) into
`KEEP_COPY_LIST` (default "From Thoughts App") as "MOVED <title>". Copies carry notes, steps,
due date, star, repeat and attachments (up to 3 MB each). If the list isn't found or an
attachment is too big, the original isn't deleted and the log says why.

A Plan B is parked, not live, in `parked/recurrence_reminder.py` (with how to wire it in): on a
failure it would add a starred, daily reminder "Make a planned entry recurring <weekly/...>:
<title>" to your default To Do list, linked to the Planner task. If Graph is down (5xx),
nothing changes and the move is retried next run.

Progress is saved per task in
`todo_worker_state.json`, so a failed run resumes the same task without creating a duplicate.

The To Do API only takes delegated tokens, so the worker signs in as you (device code) and keeps
its own MSAL cache in `todo_worker_token_cache.bin` (scopes `Tasks.ReadWrite`,
`Sites.ReadWrite.All`). It refreshes itself while it runs; if the sign-in lapses, the log shows
`SIGN-IN NEEDED` with a code to enter at https://microsoft.com/devicelogin.

Railway setup:

1. Create a dedicated app registration (Entra -> App registrations -> New registration): single
   tenant, no redirect URI, no secret. Authentication -> "Allow public client flows" = Yes.
   API permissions -> Microsoft Graph -> Delegated: `Tasks.ReadWrite`, `Sites.ReadWrite.All`,
   `offline_access` -> Grant admin consent. Its Application (client) ID is `CLIENT_ID`.
2. New Railway service from this repo (it picks up `railway.toml`). Add a volume mounted at `/data`.
3. Variables: `CLIENT_ID`, `TENANT_ID`, `PLANNER_PLAN_ID`, `WORKER_DATA_DIR=/data`, and any of
   the optional ones in `.env.example`.
4. Deploy, open the logs, and complete the `SIGN-IN NEEDED` prompt within 15 minutes.
5. Turn the Power Automate flow off, so the two don't both move the same task.

Locally: `python todo_to_planner.py --dry-run --once` logs what would move without changing anything.
