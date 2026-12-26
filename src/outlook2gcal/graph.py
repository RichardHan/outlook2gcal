"""Read-only Microsoft Graph calendar client."""

import time
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import UTC, date, datetime
from urllib.parse import urlparse

import requests

from .config import BUSY, FULL, TITLE
from .http import RequestFailed, send

BASE_URL = "https://graph.microsoft.com/v1.0"
# Private fields are requested only in the modes that copy them.
FIELDS = "id,start,end,isAllDay,isCancelled,responseStatus,showAs"
MODE_FIELDS = {
    BUSY: FIELDS,
    TITLE: f"{FIELDS},subject",
    FULL: f"{FIELDS},subject,body,location,organizer,attendees,onlineMeeting,webLink",
}
PAGE_SIZE = 50


class GraphError(Exception):
    """The calendar could not be read completely."""


@dataclass(frozen=True)
class Details:
    """Copied in full mode only."""

    location: str = ""
    join_url: str = ""
    organizer: str = ""
    attendees: tuple[str, ...] = ()
    body: str = ""
    web_link: str = ""


@dataclass(frozen=True)
class Event:
    """Timed events use aware UTC datetimes; all-day events use dates. The end is exclusive."""

    id: str
    start: datetime | date
    end: datetime | date
    all_day: bool
    free: bool = False
    title: str | None = field(default=None, repr=False)
    details: Details | None = field(default=None, repr=False)


@dataclass(frozen=True)
class ReadResult:
    events: list[Event]
    pages: int
    cancelled: int
    declined: int


class GraphClient:
    def __init__(self, token: str, session=None, sleep: Callable[[float], None] = time.sleep):
        self._headers = {
            "Authorization": f"Bearer {token}",
            "Prefer": 'outlook.timezone="UTC", outlook.body-content-type="text"',
        }
        self._session = session or requests.Session()
        self._sleep = sleep

    def read_events(self, start: datetime, end: datetime, *, mode: str = BUSY) -> ReadResult:
        """Read every page in the window, or raise. Never returns a partial result."""
        url = f"{BASE_URL}/me/calendarView"
        params = {
            "startDateTime": _utc_text(start),
            "endDateTime": _utc_text(end),
            "$select": MODE_FIELDS[mode],
            "$top": str(PAGE_SIZE),
        }
        events: dict[str, Event] = {}
        cancelled: set[str] = set()
        declined: set[str] = set()
        seen: set[str] = set()
        while url:
            if url in seen:
                raise GraphError("Graph returned the same page link twice")
            seen.add(url)
            page = self._get(url, params)
            try:
                for item in page["value"]:
                    if item.get("isCancelled"):
                        cancelled.add(item["id"])
                    elif (item.get("responseStatus") or {}).get("response") == "declined":
                        declined.add(item["id"])
                    else:
                        event = _parse_event(item, mode)
                        events[event.id] = event
            except (KeyError, TypeError, ValueError, AttributeError) as exc:
                raise GraphError("Graph returned an event in an unexpected format") from exc
            url = page.get("@odata.nextLink")
            if url and not _is_graph_url(url):
                raise GraphError("Graph returned a page link to an unexpected host")
            params = None  # nextLink already contains the query
        return ReadResult(list(events.values()), len(seen), len(cancelled), len(declined))

    def _get(self, url: str, params: dict | None) -> dict:
        try:
            return send(
                self._session, "GET", url, params=params, headers=self._headers, sleep=self._sleep
            )
        except RequestFailed as exc:
            raise GraphError(f"Reading the calendar failed: {exc}") from exc


def _is_graph_url(url: str) -> bool:
    parts = urlparse(url)
    return parts.scheme == "https" and parts.netloc == "graph.microsoft.com"


def _utc_text(value: datetime) -> str:
    return value.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def _person(value: dict | None) -> str:
    address = (value or {}).get("emailAddress") or {}
    name, email = address.get("name") or "", address.get("address") or ""
    return f"{name} <{email}>" if name and email and name != email else name or email


def _attendee(value: dict) -> str:
    notes = [value["type"]] if value.get("type") in ("optional", "resource") else []
    response = (value.get("status") or {}).get("response")
    if response and response != "none":
        notes.append(response)
    return f"{_person(value)} ({', '.join(notes)})" if notes else _person(value)


def _parse_details(item: dict) -> Details:
    return Details(
        location=(item.get("location") or {}).get("displayName") or "",
        join_url=(item.get("onlineMeeting") or {}).get("joinUrl") or "",
        organizer=_person(item.get("organizer")),
        attendees=tuple(_attendee(value) for value in item.get("attendees") or []),
        body=(item.get("body") or {}).get("content") or "",
        web_link=item.get("webLink") or "",
    )


def _parse_event(item: dict, mode: str) -> Event:
    start, end = _parse_time(item["start"]), _parse_time(item["end"])
    all_day = bool(item.get("isAllDay"))
    extra = {
        "free": item.get("showAs") == "free",
        "title": item.get("subject"),
        "details": _parse_details(item) if mode == FULL else None,
    }
    if all_day:
        # Graph gives midnight to midnight for all-day events. They are calendar dates,
        # so converting them to a local zone would move them to another day.
        return Event(item["id"], start.date(), end.date(), True, **extra)
    return Event(item["id"], start, end, False, **extra)


def _parse_time(value: dict) -> datetime:
    if value["timeZone"] != "UTC":
        raise ValueError("expected UTC")
    # Graph sends seven fractional digits and no offset.
    return datetime.fromisoformat(value["dateTime"].split(".")[0]).replace(tzinfo=UTC)
