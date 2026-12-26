import json

import pytest
import requests

from outlook2gcal.config import config_dir
from outlook2gcal.google_calendar import GoogleClient, GoogleError, save_calendar_id

MADE = {"id": "made-up@calendar.example", "summary": "Outlook"}


class FakeResponse:
    headers = {}

    def __init__(self, status=200, body=None):
        self.status_code = status
        self._body = body

    def json(self):
        if self._body is None:
            raise ValueError
        return self._body


def error(status, reason):
    return FakeResponse(
        status, {"error": {"errors": [{"reason": reason}], "message": "project 12345"}}
    )


class FakeGoogle:
    def __init__(self, *responses):
        self.responses = list(responses)
        self.calls = []
        self.waits = []

    def request(self, method, url, **kwargs):
        self.calls.append((method, url.removeprefix("https://www.googleapis.com/calendar/v3")))
        self.body = kwargs["json"]
        response = self.responses.pop(0)
        if isinstance(response, Exception):
            raise response
        return response

    def ensure(self, *args, **kwargs):
        client = GoogleClient("fake-token", session=self, sleep=self.waits.append)
        return client.ensure_calendar(*args, **kwargs)


def test_creates_once_then_reuses():
    google = FakeGoogle(FakeResponse(body=MADE), FakeResponse(body=MADE))
    assert google.ensure("Work").created
    assert google.body == {"summary": "Work"}
    state = config_dir() / "state.json"
    assert json.loads(state.read_text()) == {"google_calendar_id": MADE["id"]}
    assert state.stat().st_mode & 0o777 == 0o600

    assert not google.ensure().created
    assert google.calls == [
        ("POST", "/calendars"),
        ("GET", "/calendars/made-up%40calendar.example"),
    ]


@pytest.mark.parametrize("failure", [requests.Timeout(), FakeResponse(503), FakeResponse(200)])
def test_unclear_create_is_not_repeated(failure):
    google = FakeGoogle(failure)
    with pytest.raises(GoogleError, match="may exist"):
        google.ensure()
    assert len(google.calls) == 1
    assert not (config_dir() / "state.json").exists()


def test_rate_limited_create_is_retried():
    google = FakeGoogle(error(403, "rateLimitExceeded"), FakeResponse(429), FakeResponse(body=MADE))
    assert google.ensure().created
    assert google.waits == [1, 2]


def test_missing_calendar_needs_recreate():
    save_calendar_id("old")
    google = FakeGoogle(error(404, "notFound"))
    with pytest.raises(GoogleError, match="--recreate"):
        google.ensure()
    assert google.calls == [("GET", "/calendars/old")]

    google = FakeGoogle(error(404, "notFound"), FakeResponse(body=MADE))
    assert google.ensure(recreate=True).created


def test_recreate_keeps_a_calendar_that_still_exists():
    save_calendar_id("old")
    assert not FakeGoogle(FakeResponse(body=MADE)).ensure(recreate=True).created


def test_forbidden_fails_at_once_without_google_message():
    google = FakeGoogle(error(403, "accessNotConfigured"))
    with pytest.raises(GoogleError, match="API is not enabled") as raised:
        google.ensure()
    assert "12345" not in str(raised.value)
    assert google.waits == []


def test_damaged_state_does_not_create_another_calendar():
    (config_dir()).mkdir(parents=True)
    state = config_dir() / "state.json"
    state.write_text("{")
    state.chmod(0o600)
    google = FakeGoogle()
    with pytest.raises(GoogleError, match="damaged"):
        google.ensure()
    assert google.calls == []
