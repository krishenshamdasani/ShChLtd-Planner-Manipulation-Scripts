"""
Background worker: moves tasks from a Microsoft To Do list into a Planner plan.

Replaces the Power Automate flow "Bus TO DO, 'MOVE' list -> Planner v2 attachments".
Every POLL_MINUTES it reads the open tasks in the To Do list whose name contains
TODO_SOURCE_LIST and, for each one:

  1. creates a Planner task (title, due date, priority from the To Do star);
  2. uploads the task's attachments to SharePoint (one subfolder per task) and links
     them on the Planner task as references;
  3. writes the notes into the Planner description and the steps into the checklist
     (ticked steps stay ticked; steps Planner can't hold go into the description);
  4. marks the To Do task completed.

A recurring To Do task is moved as a whole series: the Planner task gets the same repeat
(Planner's recurrence, a Graph beta feature), and the To Do task is then deleted, because
completing it would make To Do spawn the next occurrence. This is the one case where the
worker deletes a To Do task, at the owner's request.

After setting the repeat the worker reads the Planner task back to check it is really there.

Tasks that can't be moved are parked in FAIL_LIST (default "From Thoughts App") instead:
  - "[MOVE FAIL recurrence] <title>": Planner can't hold the repeat (weekly on several days
    every 2+ weeks, caught up front; or Planner refuses or drops it);
  - "[FAIL MOVE] <title>": any other error, once it has failed MOVE_ATTEMPTS runs in a row.
Graph can't move tasks between lists, so parking copies the task (repeat, notes, steps, star,
due date, attachments) into FAIL_LIST, removes any Planner task the worker made for it, and
then deletes the original if it repeats (so the series carries on in FAIL_LIST only) or
completes it if not.

A parked Plan B for that case (a To Do reminder instead) is in parked/recurrence_reminder.py.

Progress per task is saved in a state file, so a run that dies half-way resumes the same
task on the next run instead of creating a second Planner task.

The To Do API only accepts delegated (signed-in user) tokens, so the worker signs in as you
once with the device-code flow and keeps the MSAL token cache on disk (a Railway volume).
If the sign-in is missing or has lapsed, the worker logs a code to enter at
https://microsoft.com/devicelogin and waits for it.

Usage:
  python todo_to_planner.py               run forever (Railway)
  python todo_to_planner.py --once        one pass, then exit
  python todo_to_planner.py --dry-run     log what would move; change nothing
  python todo_to_planner.py --login       sign in only
"""

from __future__ import annotations

import argparse
import base64
import html
import json
import logging
import os
import re
import sys
import time
import uuid
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from html.parser import HTMLParser
from pathlib import Path
from typing import Callable
from urllib.parse import quote
from zoneinfo import ZoneInfo

import msal
import requests
from dotenv import load_dotenv

HERE = Path(__file__).parent
load_dotenv(HERE / ".env")

GRAPH = "https://graph.microsoft.com/v1.0"
RECURRENCE_FAIL = "[MOVE FAIL recurrence]"
GRAPH_BETA = "https://graph.microsoft.com/beta"  # Planner task recurrence is beta-only
SCOPES = ["Tasks.ReadWrite", "Sites.ReadWrite.All"]
PLANNER_CHECKLIST_MAX = 20
PLANNER_CHECKLIST_TITLE_MAX = 100
PLANNER_TITLE_MAX = 255
MOVE_ATTEMPTS = 3  # runs in a row a task may fail before it is parked as "[FAIL MOVE]"
TODO_ATTACHMENT_MAX = 3 * 1024 * 1024  # To Do's limit for a one-shot attachment upload
STATE_KEEP_DAYS = 60

logger = logging.getLogger("todo_to_planner")


# ---------- config ----------

@dataclass
class Config:
    client_id: str
    tenant_id: str
    plan_id: str
    bucket_id: str = ""
    source_list: str = "Move to planner"
    fail_list: str = "From Thoughts App"  # where recurring tasks Planner can't repeat go
    sp_hostname: str = "krishenshamdasani.sharepoint.com"
    attachments_site_path: str = "/sites/Contractingtasks"
    attachments_folder: str = "Attachments from To Do move"
    poll_minutes: float = 15
    tz_name: str = "Europe/London"
    data_dir: Path = field(default_factory=lambda: HERE)

    @classmethod
    def from_env(cls) -> "Config":
        missing = [n for n in ("CLIENT_ID", "TENANT_ID", "PLANNER_PLAN_ID") if not os.getenv(n)]
        if missing:
            raise SystemExit("Missing environment variables: " + ", ".join(missing))
        return cls(
            client_id=os.environ["CLIENT_ID"],
            tenant_id=os.environ["TENANT_ID"],
            plan_id=os.environ["PLANNER_PLAN_ID"],
            bucket_id=os.getenv("PLANNER_BUCKET_ID", ""),
            source_list=os.getenv("TODO_SOURCE_LIST", "Move to planner"),
            fail_list=os.getenv("FAIL_LIST", "From Thoughts App"),
            sp_hostname=os.getenv("SP_SITE_HOSTNAME", "krishenshamdasani.sharepoint.com"),
            attachments_site_path=os.getenv("ATTACHMENTS_SITE_PATH", "/sites/Contractingtasks"),
            attachments_folder=os.getenv("ATTACHMENTS_FOLDER", "Attachments from To Do move"),
            poll_minutes=float(os.getenv("POLL_MINUTES", "15")),
            tz_name=os.getenv("TZ_NAME", "Europe/London"),
            data_dir=Path(os.getenv("WORKER_DATA_DIR", str(HERE))),
        )


# ---------- auth ----------

class Auth:
    """Delegated sign-in with an on-disk MSAL cache; device-code flow when it's missing."""

    def __init__(self, cfg: Config) -> None:
        self.cache_file = cfg.data_dir / "todo_worker_token_cache.bin"
        self.cache = msal.SerializableTokenCache()
        if self.cache_file.exists():
            self.cache.deserialize(self.cache_file.read_text())
        self.app = msal.PublicClientApplication(
            cfg.client_id,
            authority=f"https://login.microsoftonline.com/{cfg.tenant_id}",
            token_cache=self.cache,
        )

    def _save(self) -> None:
        if self.cache.has_state_changed:
            self.cache_file.parent.mkdir(parents=True, exist_ok=True)
            tmp = self.cache_file.with_suffix(".tmp")
            tmp.write_text(self.cache.serialize())
            os.chmod(tmp, 0o600)
            tmp.replace(self.cache_file)

    def token(self, allow_device_flow: bool = True) -> str:
        accounts = self.app.get_accounts()
        result = self.app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
        if not result:
            if not allow_device_flow:
                raise RuntimeError("Not signed in; run with --login.")
            flow = self.app.initiate_device_flow(scopes=SCOPES)
            if "user_code" not in flow:
                raise RuntimeError(f"Device flow failed to start: {flow.get('error_description', flow)}")
            # The message holds a one-time code (valid ~15 minutes) and the sign-in URL.
            logger.warning("SIGN-IN NEEDED: %s", flow["message"])
            result = self.app.acquire_token_by_device_flow(flow)
            if "access_token" in result:
                who = (result.get("id_token_claims") or {}).get("preferred_username", "?")
                logger.info("Signed in as %s; token cache saved to %s", who, self.cache_file)
        self._save()
        if "access_token" not in result:
            raise RuntimeError(f"Sign-in failed: {result.get('error')}: {result.get('error_description')}")
        return result["access_token"]


# ---------- Graph ----------

class GraphError(RuntimeError):
    def __init__(self, status: int, message: str) -> None:
        super().__init__(f"Graph {status}: {message}")
        self.status = status


class Graph:
    def __init__(self, token_provider: Callable[[], str], session=None) -> None:
        self.token_provider = token_provider
        self.session = session or requests.Session()

    def request(self, method: str, url: str, *, body=None, data: bytes | None = None,
                headers: dict | None = None, params: dict | None = None, raw: bool = False):
        if not url.startswith("http"):
            url = GRAPH + url
        for attempt in range(4):
            h = dict(headers or {})
            h["Authorization"] = f"Bearer {self.token_provider()}"
            payload = data
            if body is not None:
                h["Content-Type"] = "application/json; charset=utf-8"
                payload = json.dumps(body, ensure_ascii=False).encode("utf-8")
            r = self.session.request(method, url, headers=h, params=params, data=payload, timeout=120)
            if r.status_code in (429, 503, 504) and attempt < 3:
                wait = min(float(r.headers.get("Retry-After", 2 ** (attempt + 2))), 120)
                logger.info("Graph throttled (%s); retrying in %ss", r.status_code, wait)
                time.sleep(wait)
                continue
            if not r.ok:
                try:
                    message = r.json().get("error", {}).get("message", r.text[:300])
                except ValueError:
                    message = r.text[:300]
                raise GraphError(r.status_code, f"{method} {url.replace(GRAPH, '')}: {message}")
            if raw:
                return r.content
            return r.json() if r.content else {}
        raise AssertionError("unreachable")

    def get_all(self, url: str, params: dict | None = None) -> list[dict]:
        items: list[dict] = []
        page = self.request("GET", url, params=params)
        while True:
            items.extend(page.get("value", []))
            nxt = page.get("@odata.nextLink")
            if not nxt:
                return items
            page = self.request("GET", nxt)


# ---------- pure helpers ----------

class _TextExtractor(HTMLParser):
    BLOCK = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"}

    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("style", "script", "head"):
            self.skip += 1
        elif tag in self.BLOCK:
            self.parts.append("\n")
        if tag == "li":
            self.parts.append("- ")

    def handle_endtag(self, tag):
        if tag in ("style", "script", "head"):
            self.skip = max(0, self.skip - 1)
        elif tag in self.BLOCK:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self.skip:
            self.parts.append(data)


def notes_text(body: dict | None) -> str:
    """To Do notes as plain text (Planner descriptions don't render HTML)."""
    if not body or not body.get("content"):
        return ""
    content = body["content"]
    if (body.get("contentType") or "").lower() == "html":
        parser = _TextExtractor()
        parser.feed(content)
        content = html.unescape("".join(parser.parts)).replace("\xa0", " ")
    lines = [line.rstrip() for line in content.replace("\r\n", "\n").split("\n")]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip()


def reference_key(url: str) -> str:
    """Planner references are keyed by URL with these characters encoded (% first)."""
    for ch, enc in (("%", "%25"), ("@", "%40"), (".", "%2E"), (":", "%3A"), ("#", "%23")):
        url = url.replace(ch, enc)
    return url


def safe_name(name: str, limit: int = 120) -> str:
    """A string usable as a SharePoint file or folder name."""
    name = re.sub(r'[\\/:*?"<>|#%\x00-\x1f]', "_", name).strip().strip(".").strip()
    return (name[:limit].rstrip(" .") or "untitled")


def due_date(task: dict) -> date | None:
    dt = (task.get("dueDateTime") or {}).get("dateTime")
    return date.fromisoformat(dt[:10]) if dt else None


# Pattern fields Planner uses for each recurrence type; the docs say to leave the rest out.
PATTERN_FIELDS = {
    "daily": (),
    "weekly": ("daysOfWeek", "firstDayOfWeek"),
    "absoluteMonthly": ("dayOfMonth",),
    "relativeMonthly": ("daysOfWeek", "index"),
    "absoluteYearly": ("dayOfMonth", "month"),
    "relativeYearly": ("daysOfWeek", "index", "month"),
}


def planner_pattern(todo_pattern: dict, start: date) -> dict:
    """A To Do recurrence pattern in the shape Planner accepts. (Planner has no end date.)"""
    kind = todo_pattern.get("type")
    if kind not in PATTERN_FIELDS:
        raise ValueError(f"Unsupported To Do recurrence type {kind!r}")
    out = {"type": kind, "interval": int(todo_pattern.get("interval") or 1)}
    for name in PATTERN_FIELDS[kind]:
        if todo_pattern.get(name) not in (None, "", 0, []):
            out[name] = todo_pattern[name]
    if kind == "weekly":
        out.setdefault("daysOfWeek", [start.strftime("%A").lower()])
        out.setdefault("firstDayOfWeek", "sunday")
    return out


def repeat_word(todo_pattern: dict) -> str:
    """'daily', 'weekly', 'monthly', 'yearly', or 'every 2 weeks' etc."""
    kind = (todo_pattern.get("type") or "").lower()
    unit = ("day" if kind == "daily" else "week" if kind == "weekly"
            else "month" if kind.endswith("monthly") else "year" if kind.endswith("yearly") else "")
    if not unit:
        return "regularly"
    n = int(todo_pattern.get("interval") or 1)
    return {"day": "daily"}.get(unit, unit + "ly") if n == 1 else f"every {n} {unit}s"


def planner_can_repeat(todo_pattern: dict) -> tuple[bool, str]:
    """Planner's documented limits on recurrence patterns, checked before trying."""
    kind = todo_pattern.get("type")
    days = todo_pattern.get("daysOfWeek") or []
    n = int(todo_pattern.get("interval") or 1)
    if kind == "weekly" and len(days) > 1 and n > 1:
        return False, f"Planner can't repeat every {n} weeks on {len(days)} days"
    if kind in ("relativeMonthly", "relativeYearly") and len(days) > 1:
        return False, "Planner can't repeat a relative month/year pattern on several days"
    if kind not in PATTERN_FIELDS:
        return False, f"Planner has no {kind!r} repeat"
    return True, ""


def planner_priority(importance: str | None) -> int:
    return {"high": 3, "low": 9}.get((importance or "").lower(), 5)


def split_steps(steps: list[dict]) -> tuple[dict, list[str]]:
    """Planner checklist payload, plus steps that couldn't go in it (as description lines)."""
    checklist: dict = {}
    overflow: list[str] = []
    for step in steps:
        title = (step.get("displayName") or "").strip()
        if not title:
            continue
        done = bool(step.get("isChecked"))
        if len(checklist) < PLANNER_CHECKLIST_MAX and len(title) <= PLANNER_CHECKLIST_TITLE_MAX:
            checklist[str(uuid.uuid4())] = {
                "@odata.type": "microsoft.graph.plannerChecklistItem",
                "title": title,
                "isChecked": done,
            }
        else:
            overflow.append(f"[{'x' if done else ' '}] {title}")
    return checklist, overflow


def build_description(notes: str, overflow: list[str]) -> str:
    parts = [notes] if notes else []
    if overflow:
        parts.append("Steps that didn't fit the Planner checklist:\n" + "\n".join(overflow))
    return "\n\n".join(parts)


# ---------- state ----------

class State:
    """todo task id -> progress, saved after every step so a crash resumes cleanly."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.data: dict[str, dict] = json.loads(path.read_text()) if path.exists() else {}

    def get(self, todo_id: str) -> dict | None:
        return self.data.get(todo_id)

    def put(self, todo_id: str, **fields) -> dict:
        entry = self.data.setdefault(todo_id, {})
        entry.update(fields, updated=datetime.now(timezone.utc).isoformat())
        self.save()
        return entry

    def prune(self) -> None:
        cutoff = datetime.now(timezone.utc) - timedelta(days=STATE_KEEP_DAYS)
        old = [k for k, v in self.data.items()
               if v.get("completed") and datetime.fromisoformat(v["updated"]) < cutoff]
        for k in old:
            del self.data[k]
        if old:
            self.save()

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, indent=1))
        tmp.replace(self.path)


# ---------- the move ----------

class Mover:
    def __init__(self, graph: Graph, cfg: Config, state: State,
                 today: Callable[[], date] | None = None, dry_run: bool = False) -> None:
        self.g = graph
        self.cfg = cfg
        self.state = state
        self.dry_run = dry_run
        self.today = today or (lambda: datetime.now(ZoneInfo(cfg.tz_name)).date())
        self._drive_id: str | None = None

    # -- To Do --

    def find_list_id(self, name: str | None = None) -> str | None:
        name = name or self.cfg.source_list
        lists = self.g.get_all("/me/todo/lists")
        wanted = name.lower()
        exact = [l for l in lists if l.get("displayName", "").lower() == wanted]
        partial = [l for l in lists if wanted in l.get("displayName", "").lower()]
        match = (exact or partial or [None])[0]
        if match is None:
            logger.error("No To Do list name contains %r", name)
            return None
        return match["id"]

    def run_once(self) -> int:
        list_id = self.find_list_id()
        if not list_id:
            return 0
        base = f"/me/todo/lists/{list_id}/tasks"
        tasks = self.g.get_all(base, params={"$filter": "status ne 'completed'"})
        moved = 0
        for task in tasks:
            try:
                self.move_task(base, task)
                moved += 1
            except Exception as e:
                # One bad task must not stop the rest.
                self.handle_failure(base, task, e)
        self.state.prune()
        return moved

    def handle_failure(self, base: str, task: dict, error: Exception) -> None:
        title = (task.get("title") or "Untitled").strip()
        logger.debug("Move of %r failed", title, exc_info=error)
        if self.dry_run:
            logger.error("DRY RUN %r failed: %s", title, error)
            return
        entry = self.state.get(task["id"]) or {}
        if entry.get("move_failed"):
            # Parking itself failed (e.g. FAIL_LIST missing): keep trying; the original stays.
            logger.error("%s: could not park %s: %s", self.day_label(), title, error)
            return
        attempts = entry.get("attempts", 0) + 1
        self.state.put(task["id"], attempts=attempts)
        if attempts < MOVE_ATTEMPTS:
            logger.error("%s: %s failed (attempt %d of %d, will retry): %s",
                         self.day_label(), title, attempts, MOVE_ATTEMPTS, error)
            return
        self.state.put(task["id"], move_failed=f"{error}"[:300], fail_prefix="[FAIL MOVE]")
        try:
            self.move_task(base, task)  # now takes the parking path
        except Exception as e:
            logger.error("%s: could not park %s: %s", self.day_label(), title, e)

    def move_task(self, base: str, task: dict) -> None:
        todo_id = task["id"]
        title = (task.get("title") or "Untitled").strip()[:PLANNER_TITLE_MAX]
        task_url = f"{base}/{todo_id}"
        steps = self.g.get_all(f"{task_url}/checklistItems")
        attachments = self.g.get_all(f"{task_url}/attachments") if task.get("hasAttachments") else []

        if self.dry_run:
            logger.info("DRY RUN would move %r: %d step(s), %d attachment(s), due %s, recurring=%s",
                        title, len(steps), len(attachments), due_date(task), bool(task.get("recurrence")))
            return

        entry = self.state.get(todo_id) or {}
        recurrence = task.get("recurrence")
        if recurrence and not entry.get("move_failed"):
            ok, reason = planner_can_repeat(recurrence.get("pattern") or {})
            if not ok:
                entry = self.state.put(todo_id, move_failed=reason, fail_prefix=RECURRENCE_FAIL)
        if entry.get("move_failed"):
            self.fail_move(todo_id, task_url, task, steps, attachments, title)
            return

        planner_id = entry.get("planner_task_id")
        if not planner_id:
            new = {"planId": self.cfg.plan_id, "title": title,
                   "priority": planner_priority(task.get("importance"))}
            if self.cfg.bucket_id:
                new["bucketId"] = self.cfg.bucket_id
            due = due_date(task)
            if due:
                new["dueDateTime"] = f"{due.isoformat()}T12:00:00Z"
            planner_id = self.g.request("POST", "/planner/tasks", body=new)["id"]
            entry = self.state.put(todo_id, planner_task_id=planner_id, title=title)
            logger.debug("Created Planner task for %r", title)

        if not entry.get("details_done"):
            references = {}
            for att in attachments:
                url, name = self.upload_attachment(task_url, title, todo_id, att)
                references[reference_key(url)] = {
                    "@odata.type": "microsoft.graph.plannerExternalReference",
                    "alias": name,
                    "type": "Other",
                }
            checklist, overflow = split_steps(steps)
            patch: dict = {"description": build_description(notes_text(task.get("body")), overflow)}
            if checklist:
                patch["checklist"] = checklist
            if references:
                patch["references"] = references
            details = self.g.request("GET", f"/planner/tasks/{planner_id}/details")
            self.g.request("PATCH", f"/planner/tasks/{planner_id}/details", body=patch,
                           headers={"If-Match": details["@odata.etag"], "Prefer": "return=minimal"})
            entry = self.state.put(todo_id, details_done=True)

        if recurrence and not entry.get("recurrence_done"):
            try:
                self.set_recurrence(planner_id, recurrence, due_date(task) or self.today())
                ok, detail = self.check_recurrence(planner_id, recurrence.get("pattern") or {})
            except (GraphError, ValueError) as e:
                if isinstance(e, GraphError) and (e.status >= 500 or e.status == 429):
                    raise  # Graph having a bad moment: retry next run
                ok, detail = False, str(e)
            if ok:
                entry = self.state.put(todo_id, repeat_detail=detail)
            else:
                self.state.put(todo_id, move_failed=detail, fail_prefix=RECURRENCE_FAIL)
                self.fail_move(todo_id, task_url, task, steps, attachments, title)
                return
            entry = self.state.put(todo_id, recurrence_done=True)

        if recurrence:
            # The whole series now lives in Planner; completing would spawn the next occurrence.
            self.g.request("DELETE", task_url)
        else:
            self.g.request("PATCH", task_url, body={"status": "completed"})
        self.state.put(todo_id, completed=True)
        # The one log line per task.
        repeat = f" (repeat OK: {entry.get('repeat_detail', '?')})" if recurrence else ""
        logger.info("%s: %s%s", self.day_label(), title, repeat)

    def day_label(self) -> str:
        d = self.today()
        return f"{d.strftime('%a')} {d.day}-{d.strftime('%b-%y')}"

    def set_recurrence(self, planner_id: str, recurrence: dict, start: date) -> None:
        url = f"{GRAPH_BETA}/planner/tasks/{planner_id}"
        etag = self.g.request("GET", url)["@odata.etag"]
        schedule = {"pattern": planner_pattern(recurrence.get("pattern") or {}, start),
                    "patternStartDateTime": f"{start.isoformat()}T12:00:00Z"}
        self.g.request("PATCH", url, body={"recurrence": {"schedule": schedule}},
                       headers={"If-Match": etag, "Prefer": "return=minimal"})

    def fail_move(self, todo_id: str, task_url: str, task: dict, steps: list[dict],
                  attachments: list[dict], title: str) -> None:
        """Don't move this task; park a copy in FAIL_LIST instead."""
        entry = self.state.get(todo_id) or {}
        reason, prefix = entry["move_failed"], entry.get("fail_prefix", "[FAIL MOVE]")
        planner_id = entry.get("planner_task_id")
        if planner_id and not entry.get("planner_removed"):
            # Only ever the one-off task this worker created for this To Do task moments ago.
            try:
                etag = self.g.request("GET", f"/planner/tasks/{planner_id}")["@odata.etag"]
                self.g.request("DELETE", f"/planner/tasks/{planner_id}", headers={"If-Match": etag})
            except GraphError as e:
                if e.status != 404:
                    raise
            entry = self.state.put(todo_id, planner_removed=True)
        if not entry.get("copy_done"):
            self.copy_task(todo_id, task_url, task, steps, attachments, self.cfg.fail_list, prefix)
            self.state.put(todo_id, copy_done=True)
        if task.get("recurrence"):
            self.g.request("DELETE", task_url)  # completing would spawn the next occurrence here
        else:
            self.g.request("PATCH", task_url, body={"status": "completed"})
        self.state.put(todo_id, completed=True)
        # The one log line per task.
        logger.error("%s: %s %s (%s; parked in %r)",
                     self.day_label(), prefix, title, reason, self.cfg.fail_list)

    def copy_task(self, todo_id: str, task_url: str, task: dict, steps: list[dict],
                  attachments: list[dict], list_name: str, prefix: str) -> None:
        """Copy a To Do task (repeat, notes, steps, star, due, attachments) into another list.
        Graph can't move tasks between lists, so this is followed by deleting the original."""
        list_id = self.find_list_id(list_name)
        if not list_id:
            raise RuntimeError(f"To Do list {list_name!r} not found; original not deleted")
        copy = {"title": f"{prefix} {task.get('title') or ''}".strip()[:PLANNER_TITLE_MAX],
                "importance": task.get("importance") or "normal"}
        for key in ("body", "dueDateTime", "recurrence", "categories"):
            if task.get(key):
                copy[key] = task[key]
        base = f"/me/todo/lists/{list_id}/tasks"
        entry = self.state.get(todo_id) or {}
        new_id = entry.get("copy_id")
        if not new_id:  # a rerun after a failed step reuses the copy instead of making another
            new_id = self.g.request("POST", base, body=copy)["id"]
            entry = self.state.put(todo_id, copy_id=new_id, copy_steps=0, copy_atts=0)
        for step in steps[entry.get("copy_steps", 0):]:
            self.g.request("POST", f"{base}/{new_id}/checklistItems",
                           body={"displayName": step.get("displayName") or "",
                                 "isChecked": bool(step.get("isChecked"))})
            entry = self.state.put(todo_id, copy_steps=entry.get("copy_steps", 0) + 1)
        for att in attachments[entry.get("copy_atts", 0):]:
            content = self.g.request("GET", f"{task_url}/attachments/{att['id']}/$value", raw=True)
            if len(content) > TODO_ATTACHMENT_MAX:
                raise RuntimeError(f"Attachment {att.get('name')!r} is over 3 MB; original not deleted")
            self.g.request("POST", f"{base}/{new_id}/attachments", body={
                "@odata.type": "#microsoft.graph.taskFileAttachment",
                "name": att.get("name") or "attachment",
                "contentType": att.get("contentType") or "application/octet-stream",
                "contentBytes": base64.b64encode(content).decode("ascii"),
            })
            entry = self.state.put(todo_id, copy_atts=entry.get("copy_atts", 0) + 1)
        logger.debug("Copied to %r: %s", list_name, copy["title"])

    def check_recurrence(self, planner_id: str, todo_pattern: dict) -> tuple[bool, str]:
        """Read the Planner task back: is the repeat there and the same kind as in To Do?"""
        got = self.g.request("GET", f"{GRAPH_BETA}/planner/tasks/{planner_id}")
        schedule = (got.get("recurrence") or {}).get("schedule") or {}
        pattern = schedule.get("pattern") or {}
        if not pattern:
            return False, "Planner task has no repeat after setting it"
        days = ", ".join(d.capitalize() for d in pattern.get("daysOfWeek") or [])
        detail = repeat_word(pattern) + (f" on {days}" if days else "")
        if (pattern.get("type"), int(pattern.get("interval") or 1)) != \
                (todo_pattern.get("type"), int(todo_pattern.get("interval") or 1)):
            return False, f"Planner repeats {detail}, To Do repeated {repeat_word(todo_pattern)}"
        nxt = (schedule.get("nextOccurrenceDateTime") or "")[:10]
        return True, detail + (f", next {nxt}" if nxt else "")

    # -- SharePoint --

    def drive_id(self) -> str:
        if not self._drive_id:
            site = self.g.request("GET", f"/sites/{self.cfg.sp_hostname}:{self.cfg.attachments_site_path}")
            self._drive_id = self.g.request("GET", f"/sites/{site['id']}/drive")["id"]
        return self._drive_id

    def upload_attachment(self, task_url: str, title: str, todo_id: str, att: dict) -> tuple[str, str]:
        content = self.g.request("GET", f"{task_url}/attachments/{att['id']}/$value", raw=True)
        name = safe_name(att.get("name") or "attachment")
        # One folder per To Do task: same-named files on different tasks can't collide, and
        # replace makes a resumed run overwrite its own half-finished upload, not duplicate it.
        folder = f"{safe_name(title, 60)} ({todo_id[-8:]})"
        path = "/".join(quote(p, safe="") for p in (self.cfg.attachments_folder, folder, name))
        item = self.g.request(
            "PUT", f"/drives/{self.drive_id()}/root:/{path}:/content",
            data=content, params={"@microsoft.graph.conflictBehavior": "replace"},
            headers={"Content-Type": att.get("contentType") or "application/octet-stream"},
        )
        return item["webUrl"], name


# ---------- main ----------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--once", action="store_true", help="one pass, then exit")
    parser.add_argument("--dry-run", action="store_true", help="log what would move; change nothing")
    parser.add_argument("--login", action="store_true", help="sign in and exit")
    args = parser.parse_args(argv)

    logging.basicConfig(level=os.getenv("LOG_LEVEL", "INFO"), stream=sys.stdout,
                        format="%(asctime)s %(levelname)s %(message)s")
    logging.getLogger("msal").setLevel(logging.WARNING)
    cfg = Config.from_env()
    auth = Auth(cfg)
    if args.login:
        auth.token()
        logger.info("Signed in; token cache saved to %s", auth.cache_file)
        return 0

    mover = Mover(Graph(auth.token), cfg, State(cfg.data_dir / "todo_worker_state.json"),
                  dry_run=args.dry_run)
    logger.info("To Do -> Planner worker started (list contains %r, every %s min%s)",
                cfg.source_list, cfg.poll_minutes, ", DRY RUN" if args.dry_run else "")
    while True:
        try:
            moved = mover.run_once()
            logger.debug("Run finished: %d task(s) %s", moved, "checked" if args.dry_run else "moved")
        except Exception:
            logger.exception("Run failed; trying again next interval")
            if args.once:
                return 1
        if args.once:
            return 0
        time.sleep(cfg.poll_minutes * 60)


if __name__ == "__main__":
    sys.exit(main())
