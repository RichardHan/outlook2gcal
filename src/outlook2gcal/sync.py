"""Work out and apply the differences between Outlook and the Google calendar."""

import hashlib
import json
from dataclasses import dataclass, field
from datetime import UTC, date, datetime, time, timedelta

from .google_calendar import TAG, GoogleClient, is_tagged
from .graph import Event

BUSY, TITLE = "busy", "title"
MODES = (BUSY, TITLE)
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
    """Build the whole Google event. Nothing else from Outlook is copied."""
    if event.all_day:
        start, end = {"date": event.start.isoformat()}, {"date": event.end.isoformat()}
    else:
        start, end = {"dateTime": event.start.isoformat()}, {"dateTime": event.end.isoformat()}
    body = {
        "summary": (event.title or "(No title)") if mode == TITLE else "Busy",
        "start": start,
        "end": end,
        "transparency": "transparent" if event.free else "opaque",
        "status": "confirmed",
        "reminders": {"useDefault": False},
    }
    content = hashlib.sha256(json.dumps(body, sort_keys=True).encode()).hexdigest()
    body["extendedProperties"] = {"private": {TAG: "1", "contentHash": content}}
    # A fixed ID makes a repeated create harmless. Google allows the characters 0-9 and a-v.
    body["id"] = hashlib.sha256(event.id.encode()).hexdigest()
    return body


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
    for body in plan.create:
        client.create_event(calendar_id, body)
    for body in plan.update:
        client.update_event(calendar_id, body)
    for event_id in plan.delete:
        client.delete_event(calendar_id, event_id)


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
