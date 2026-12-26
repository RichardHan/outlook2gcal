"""Work out and apply the differences between Outlook and the Google calendar."""

import hashlib
import json
import re
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import UTC, date, datetime, time, timedelta
from html import escape

from .config import BUSY, FULL
from .google_calendar import TAG, GoogleClient, is_tagged
from .graph import Details, Event

# Google silently cuts longer descriptions. A long attendee list may always use this much.
MAX_DESCRIPTION = 8192
MAX_ATTENDEES = 2500
SHORTENED = "[Shortened by outlook2gcal]"
WORKERS = 4
# Deleting more than this many events, and more than this share, needs --force.
MAX_DELETES = 5
MAX_DELETE_SHARE = 0.25


class TooManyDeletes(Exception):
    """The run would delete an unusually large share of the events."""


@dataclass(frozen=True)
class Plan:
    create: list[dict] = field(default_factory=list)
    update: list[dict] = field(default_factory=list)
    delete: list[str] = field(default_factory=list)
    unchanged: int = 0


def to_google(event: Event, mode: str) -> dict:
    """Build the whole Google event. Nothing else from Outlook is copied.

    People are listed as text in the description. They must never be set as Google
    attendees, because Google could then send them invitations.
    """
    if event.all_day:
        start, end = {"date": event.start.isoformat()}, {"date": event.end.isoformat()}
    else:
        start, end = {"dateTime": event.start.isoformat()}, {"dateTime": event.end.isoformat()}
    body = {
        "summary": "Busy" if mode == BUSY else event.title or "(No title)",
        "start": start,
        "end": end,
        "transparency": "transparent" if event.free else "opaque",
        "status": "confirmed",
        "reminders": {"useDefault": False},
    }
    if mode == FULL and event.details:
        body["location"] = event.details.location[:1024]
        body["description"] = describe(event.details)
    content = hashlib.sha256(json.dumps(body, sort_keys=True).encode()).hexdigest()
    body["extendedProperties"] = {"private": {TAG: "1", "contentHash": content}}
    # A fixed ID makes a repeated create harmless. Google allows the characters 0-9 and a-v.
    body["id"] = hashlib.sha256(event.id.encode()).hexdigest()
    return body


def describe(details: Details) -> str:
    """Build the description. Google reads it as HTML, so the text is escaped."""
    head = []
    if details.join_url:
        head.append(f"Join: {details.join_url}")
    if details.organizer:
        head.append(f"Organizer: {details.organizer}")
    if details.web_link:
        head.append(f"Open in Outlook: {details.web_link}")
    people = ""
    if details.attendees:
        people = "\n".join([f"Attendees ({len(details.attendees)}):", *details.attendees])
    text = re.sub(r"\n\s*\n\s*", "\n\n", details.body.replace("\r\n", "\n")).strip()

    gap = "<br><br>"
    top = _to_html("\n".join(head), MAX_DESCRIPTION // 2)
    room = MAX_DESCRIPTION - len(top) - 2 * len(gap)
    # The body gets the space first, but a long one still leaves some for the attendees.
    people = _to_html(people, max(MAX_ATTENDEES, room - len(_to_html(text, room))))
    parts = [top, _to_html(text, room - len(people)), people]
    return gap.join(part for part in parts if part)


def _to_html(text: str, limit: int) -> str:
    """Escape text, cutting it so that the result fits and no entity is split."""
    pieces = ["<br>" if char == "\n" else escape(char, quote=False) for char in text]
    if sum(map(len, pieces)) <= limit:
        return "".join(pieces)
    end = f"<br>{SHORTENED}"
    kept, size = [], len(end)
    for piece in pieces:
        size += len(piece)
        if size > limit:
            break
        kept.append(piece)
    return "".join(kept) + end


def count_shortened(plan: Plan) -> int:
    return sum(SHORTENED in body.get("description", "") for body in plan.create + plan.update)


def make_plan(
    source: list[Event], existing: list[dict], start: datetime, end: datetime, mode: str
) -> Plan:
    """Compare a complete Outlook window with the Google events around it."""
    wanted = {body["id"]: body for body in (to_google(event, mode) for event in source)}
    current = {item["id"]: item for item in existing if is_tagged(item)}
    create, update, unchanged = [], [], 0
    for event_id, body in wanted.items():
        if event_id not in current:
            create.append(body)
        elif _hash(current[event_id]) != _hash(body):
            update.append(body)
        else:
            unchanged += 1
    delete = [
        event_id
        for event_id, item in current.items()
        if event_id not in wanted and _surely_inside(item, start, end)
    ]
    return Plan(create, update, delete, unchanged)


def check_deletes(plan: Plan) -> None:
    deletes = len(plan.delete)
    known = deletes + len(plan.update) + plan.unchanged
    if deletes > MAX_DELETES and deletes > known * MAX_DELETE_SHARE:
        raise TooManyDeletes(
            f"This would delete {deletes} of {known} events, so nothing was changed. "
            "If that is right, run again with --force"
        )


def apply_plan(client: GoogleClient, calendar_id: str, plan: Plan) -> None:
    """Apply the changes. After an interruption, the next run finishes the rest."""
    for action, values in (
        (client.create_event, plan.create),
        (client.update_event, plan.update),
        (client.delete_event, plan.delete),
    ):
        with ThreadPoolExecutor(WORKERS) as pool:
            jobs = [pool.submit(action, calendar_id, value) for value in values]
            try:
                for job in jobs:
                    job.result()
            except BaseException:
                pool.shutdown(cancel_futures=True)  # stop at the first failure
                raise


def _hash(item: dict) -> str | None:
    return item["extendedProperties"]["private"].get("contentHash")


def _surely_inside(item: dict, start: datetime, end: datetime) -> bool:
    """Whether Outlook would have returned this event if it still existed.

    Events outside the window are kept: missing from the result says nothing about them.
    """
    margin = timedelta(0)
    if "date" in item["start"]:
        # An all-day event covers different hours in each time zone, up to 14 hours apart.
        margin = timedelta(hours=14)
    return _moment(item["end"]) - margin > start and _moment(item["start"]) + margin < end


def _moment(value: dict) -> datetime:
    if "date" in value:
        return datetime.combine(date.fromisoformat(value["date"]), time(), UTC)
    return datetime.fromisoformat(value["dateTime"])
