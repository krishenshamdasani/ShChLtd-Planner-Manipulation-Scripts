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
- Never delete the user's tasks; complete them instead.
- Tests: `python -m unittest discover -s tests`, with Graph faked (no network).
- Single user, no customers: commit and push straight to `main` (Railway deploys from it). No
  feature branches or PRs; run the tests before pushing.

## todo_to_planner.py (status: built, not yet deployed)

Replaces the Power Automate flow "Bus TO DO, 'MOVE' list -> Planner v2 attachments", which was
flaky and hard to change. Decisions made with the owner:

- Runs silently in the background on Railway (always-on loop, every 15 min). Not exposed via MCP.
- Carries title, notes (HTML -> text), steps -> checklist (ticked state kept; overflow beyond
  20 items / 100 chars goes in the description), due date, star -> priority Important,
  attachments -> SharePoint `/sites/Contractingtasks`, "Attachments from To Do move/<title> (<id>)/",
  linked as Planner references.
- Recurring tasks move only when due, then are completed, so To Do spawns the next occurrence
  and the series stays in To Do. (The old flow deleted recurring tasks.)
- Per-task state file makes reruns resume without duplicate Planner tasks.
- Planner plan: `PLANNER_PLAN_ID` (the old flow used plan `Zfl6utBymEy9ClrC2bM7PpgAEKnm`,
  group `7a63d853-ff33-4d84-a905-7a0f0cd8b209`); no bucket set unless `PLANNER_BUCKET_ID`.

Next steps: create the dedicated app registration, create the Railway service (volume at
`/data`, variables per README), complete the `SIGN-IN NEEDED` prompt in the logs, test with a
throwaway task, then switch off the Power Automate flow.
