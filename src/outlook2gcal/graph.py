"""Read-only Microsoft Graph calendar client."""

import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, date, datetime
from email.utils import parsedate_to_datetime
from urllib.parse import urlparse

import requests

BASE_URL = "https://graph.microsoft.com/v1.0"
# Titles, bodies, attendees and locations are never requested.
FIELDS = "id,start,end,isAllDay,isCancelled,responseStatus"
PAGE_SIZE = 50
MAX_ATTEMPTS = 5
MAX_WAIT = 300
RETRY_STATUSES = {429, 500, 502, 503, 504}


class GraphError(Exception):
    """The calendar could not be read completely."""


@dataclass(frozen=True)
class Event:
    """Timed events use aware UTC datetimes; all-day events use dates. The end is exclusive."""

    id: str
    start: datetime | date
    end: datetime | date
    all_day: bool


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
            "Prefer": 'outlook.timezone="UTC"',
        }
        self._session = session or requests.Session()
        self._sleep = sleep

    def read_events(self, start: datetime, end: datetime) -> ReadResult:
        """Read every page in the window, or raise. Never returns a partial result."""
        url = f"{BASE_URL}/me/calendarView"
        params = {
            "startDateTime": _utc_text(start),
            "endDateTime": _utc_text(end),
            "$select": FIELDS,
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
                        event = _parse_event(item)
                        events[event.id] = event
            except (KeyError, TypeError, ValueError, AttributeError) as exc:
                raise GraphError("Graph returned an event in an unexpected format") from exc
            url = page.get("@odata.nextLink")
            if url and not _is_graph_url(url):
                raise GraphError("Graph returned a page link to an unexpected host")
            params = None  # nextLink already contains the query
        return ReadResult(list(events.values()), len(seen), len(cancelled), len(declined))

    def _get(self, url: str, params: dict | None) -> dict:
        for attempt in range(1, MAX_ATTEMPTS + 1):
            response = None
            try:
                response = self._session.get(
                    url, params=params, headers=self._headers, timeout=30, allow_redirects=False
                )
            except (requests.ConnectionError, requests.Timeout):
                failure = "network error"
            else:
                if response.status_code == 200:
                    try:
                        return response.json()
                    except ValueError as exc:
                        raise GraphError("Graph returned invalid JSON") from exc
                failure = f"HTTP {response.status_code}"
                if response.status_code not in RETRY_STATUSES:
                    break
            if attempt < MAX_ATTEMPTS:
                wait = _retry_after(response)
                wait = 2 ** (attempt - 1) if wait is None else wait
                if wait > MAX_WAIT:
                    raise GraphError(f"Graph asked to wait {wait:.0f}s ({failure}); try later")
                self._sleep(wait)
        raise GraphError(f"Reading the calendar failed: {failure}")


def _retry_after(response) -> float | None:
    """Seconds to wait. The header is either a number or an HTTP date."""
    value = response.headers.get("Retry-After") if response is not None else None
    if not value:
        return None
    if value.isdigit():
        return float(value)
    try:
        return max(0.0, (parsedate_to_datetime(value) - datetime.now(UTC)).total_seconds())
    except (TypeError, ValueError):
        return None


def _is_graph_url(url: str) -> bool:
    parts = urlparse(url)
    return parts.scheme == "https" and parts.netloc == "graph.microsoft.com"


def _utc_text(value: datetime) -> str:
    return value.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def _parse_event(item: dict) -> Event:
    start, end = _parse_time(item["start"]), _parse_time(item["end"])
    all_day = bool(item.get("isAllDay"))
    if all_day:
        # Graph gives midnight to midnight for all-day events. They are calendar dates,
        # so converting them to a local zone would move them to another day.
        return Event(item["id"], start.date(), end.date(), True)
    return Event(item["id"], start, end, False)


def _parse_time(value: dict) -> datetime:
    if value["timeZone"] != "UTC":
        raise ValueError("expected UTC")
    # Graph sends seven fractional digits and no offset.
    return datetime.fromisoformat(value["dateTime"].split(".")[0]).replace(tzinfo=UTC)
