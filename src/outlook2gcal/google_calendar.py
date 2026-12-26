"""The dedicated Google calendar."""

import json
import time
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timedelta
from urllib.parse import quote

import requests

from .config import config_dir, read_private, write_private
from .http import RequestFailed, send

BASE_URL = "https://www.googleapis.com/calendar/v3"
DEFAULT_NAME = "Outlook"
TAG = "outlook2gcal"  # private property on every event this tool creates


CALENDAR_GONE = (
    "The calendar from an earlier run was not found. It may be deleted, or you signed in with "
    "another account. To make a new one, run: outlook2gcal setup-google --recreate"
)


class GoogleError(Exception):
    """A Google Calendar request failed."""


@dataclass(frozen=True)
class Calendar:
    id: str
    name: str
    created: bool


class GoogleClient:
    def __init__(self, token: str, session=None, sleep: Callable[[float], None] = time.sleep):
        self._headers = {"Authorization": f"Bearer {token}"}
        self._session = session or requests.Session()
        self._sleep = sleep

    def ensure_calendar(self, name: str = DEFAULT_NAME, *, recreate: bool = False) -> Calendar:
        """Return the calendar from an earlier run, or create it on the first run."""
        calendar_id = load_calendar_id()
        if calendar_id:
            try:
                found = self._send("GET", f"/calendars/{quote(calendar_id, safe='')}")
                return Calendar(calendar_id, found.get("summary", ""), created=False)
            except RequestFailed as exc:
                if exc.status not in (404, 410):
                    raise _explain(exc) from None
                if not recreate:
                    raise GoogleError(CALENDAR_GONE) from None
        try:
            made = self._send("POST", "/calendars", json={"summary": name}, repeatable=False)
        except RequestFailed as exc:
            if exc.status is None or exc.status >= 500 or 200 <= exc.status < 300:
                raise GoogleError(
                    f"Creating the calendar failed ({exc}), but it may exist. Check Google "
                    f'Calendar and delete any new "{name}" calendar before trying again'
                ) from None
            raise _explain(exc) from None
        save_calendar_id(made["id"])
        return Calendar(made["id"], made.get("summary", name), created=True)

    def list_events(self, calendar_id: str, start: datetime, end: datetime) -> list[dict]:
        """Read every tagged event in the window and two days around it, or raise."""
        params = {
            "timeMin": (start - timedelta(days=2)).isoformat(),
            "timeMax": (end + timedelta(days=2)).isoformat(),
            "privateExtendedProperty": f"{TAG}=1",
            "singleEvents": "true",
            "maxResults": "2500",
        }
        items: list[dict] = []
        while True:
            try:
                page = self._send("GET", _events_path(calendar_id), params=params)
            except RequestFailed as exc:
                if exc.status in (404, 410):
                    raise GoogleError(CALENDAR_GONE) from None
                raise _explain(exc) from None
            items += page.get("items", [])
            if not page.get("nextPageToken"):
                return items
            params = {**params, "pageToken": page["nextPageToken"]}

    def create_event(self, calendar_id: str, body: dict) -> None:
        try:
            self._send("POST", _events_path(calendar_id), json=body)
        except RequestFailed as exc:
            if exc.status != 409:
                raise _explain(exc) from None
            # The ID exists: an earlier attempt worked, it is outside the window that was
            # listed, or it was deleted in Google. Updating covers all three.
            self.update_event(calendar_id, body)

    def update_event(self, calendar_id: str, body: dict) -> None:
        try:
            self._send("PUT", _events_path(calendar_id, body["id"]), json=body)
        except RequestFailed as exc:
            raise _explain(exc) from None

    def delete_event(self, calendar_id: str, event_id: str) -> None:
        try:
            self._send("DELETE", _events_path(calendar_id, event_id))
        except RequestFailed as exc:
            if exc.status not in (404, 410):  # already gone
                raise _explain(exc) from None

    def _send(self, method: str, path: str, **kwargs) -> dict:
        return send(
            self._session,
            method,
            BASE_URL + path,
            headers=self._headers,
            sleep=self._sleep,
            **kwargs,
        )


def is_tagged(item: dict) -> bool:
    return item.get("extendedProperties", {}).get("private", {}).get(TAG) == "1"


def _events_path(calendar_id: str, event_id: str | None = None) -> str:
    path = f"/calendars/{quote(calendar_id, safe='')}/events"
    return f"{path}/{quote(event_id, safe='')}" if event_id else path


def _explain(exc: RequestFailed) -> GoogleError:
    if exc.reason == "accessNotConfigured":
        return GoogleError("The Google Calendar API is not enabled. See docs/google-setup.md")
    return GoogleError(f"Google Calendar request failed: {exc}")


def load_calendar_id() -> str | None:
    stored = read_private(config_dir() / "state.json")
    if not stored:
        return None
    try:
        return json.loads(stored)["google_calendar_id"]
    except (ValueError, KeyError, TypeError):
        # Creating another calendar here could leave a duplicate behind.
        raise GoogleError(f"{config_dir() / 'state.json'} is damaged") from None


def save_calendar_id(calendar_id: str) -> None:
    write_private(config_dir() / "state.json", json.dumps({"google_calendar_id": calendar_id}))
