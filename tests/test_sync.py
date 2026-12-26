import re
import threading
from datetime import UTC, date, datetime, timedelta
from urllib.parse import unquote

import pytest

from outlook2gcal import cli
from outlook2gcal.config import ConfigError, load_mode, sync_lock
from outlook2gcal.google_calendar import GoogleClient, GoogleError, save_calendar_id
from outlook2gcal.graph import Details, Event, GraphError, ReadResult
from outlook2gcal.sync import (
    MAX_DESCRIPTION,
    SHORTENED,
    TooManyDeletes,
    apply_plan,
    check_deletes,
    describe,
    make_plan,
    to_google,
)

START = datetime(2030, 1, 1, 12, tzinfo=UTC)
END = datetime(2030, 3, 1, 12, tzinfo=UTC)


class Response:
    headers = {}

    def __init__(self, status=200, body=None):
        self.status_code = status
        self.body = body

    def json(self):
        return self.body


class FakeCalendar:
    """An in-memory Google calendar behind the HTTP session interface."""

    def __init__(self):
        self.items = {}
        self.writes = []
        self.fail_after = None
        self.page_size = 2
        self.lock = threading.Lock()

    def request(self, method, url, **kwargs):
        with self.lock:
            return self.handle(method, url, **kwargs)

    def handle(self, method, url, *, params, json, **kwargs):
        event_id = unquote(url.split("/events")[1].strip("/"))
        if method == "GET":
            assert params["privateExtendedProperty"] == "outlook2gcal=1"
            live = [i for i in self.items.values() if i["status"] != "cancelled"]
            first = int(params.get("pageToken", 0))
            page = {"items": live[first : first + self.page_size]}
            if first + self.page_size < len(live):
                page["nextPageToken"] = str(first + self.page_size)
            return Response(body=page)
        if self.fail_after is not None and len(self.writes) >= self.fail_after:
            return Response(400, {})
        self.writes.append(method)
        if method == "POST":
            if json["id"] in self.items:
                return Response(409, {})
            self.items[json["id"]] = json
        elif method == "PUT":
            self.items[event_id] = json
        elif method == "DELETE":
            if self.items[event_id]["status"] == "cancelled":
                return Response(410, {})
            self.items[event_id]["status"] = "cancelled"
            return Response(204)
        return Response(body=json)

    def sync(self, events, mode="busy", start=START, end=END):
        self.writes = []
        client = GoogleClient("fake-token", session=self, sleep=lambda s: None)
        plan = make_plan(events, client.list_events("cal", start, end), start, end, mode)
        apply_plan(client, "cal", plan)
        return len(plan.create), len(plan.update), len(plan.delete), plan.unchanged

    def live(self):
        return [i for i in self.items.values() if i["status"] != "cancelled"]


def event(id, day=7, title="Made-up title", **extra):
    start = datetime(2030, 1, day, 9, tzinfo=UTC)
    return Event(id, start, start + timedelta(hours=1), False, title=title, **extra)


def test_second_run_writes_nothing():
    google = FakeCalendar()
    events = [event(str(n), day=n + 5) for n in range(5)]
    assert google.sync(events) == (5, 0, 0, 0)
    assert google.sync(events) == (0, 0, 0, 5)
    assert google.writes == []


def test_only_differences_are_written():
    google = FakeCalendar()
    # Occurrences of one recurring meeting arrive as separate events.
    google.sync([event("series-1", 7), event("series-2", 14), event("gone", 8)])
    assert google.sync([event("series-1", 7), event("series-2", 15), event("new", 9)]) == (
        1,
        1,
        1,
        1,
    )
    assert sorted(google.writes) == ["DELETE", "POST", "PUT"]
    assert sorted(i["start"]["dateTime"][:10] for i in google.live()) == [
        "2030-01-07",
        "2030-01-09",
        "2030-01-15",
    ]


def test_busy_mode_never_contains_the_title():
    body = to_google(event("a"), "busy")
    assert body["summary"] == "Busy"
    assert "Made-up" not in str(body)


def test_title_mode_and_switching_back():
    google = FakeCalendar()
    google.sync([event("a")], "title")
    assert google.live()[0]["summary"] == "Made-up title"
    assert google.sync([event("a")], "busy") == (0, 1, 0, 0)
    assert "Made-up" not in str(google.items)
    assert to_google(event("a", title=""), "title")["summary"] == "(No title)"


DETAILS = Details(
    location="Room 1",
    join_url="https://meet.example/?a=1&copy=2",
    organizer="Ada Example <ada@example.com>",
    web_link="https://outlook.example/1",
    attendees=("Bo Example <bo@example.com>",),
    body="Agenda\r\n\r\n\r\nLink<https://docs.example>",
)


def test_full_mode_copies_details_as_text():
    body = to_google(event("a", details=DETAILS), "full")
    assert body["location"] == "Room 1"
    assert body["description"] == (
        "Join: https://meet.example/?a=1&amp;copy=2<br>"
        "Organizer: Ada Example &lt;ada@example.com&gt;<br>"
        "Open in Outlook: https://outlook.example/1<br><br>"
        "Agenda<br><br>Link&lt;https://docs.example&gt;<br><br>"
        "Attendees (1):<br>Bo Example &lt;bo@example.com&gt;"
    )
    # Real Google attendees could receive invitations.
    assert "attendees" not in body


@pytest.mark.parametrize("mode", ["busy", "title"])
def test_details_stay_out_of_other_modes(mode):
    body = to_google(event("a", details=DETAILS), mode)
    assert not {"location", "description"} & set(body)
    assert "example" not in str(body)


def test_leaving_full_mode_removes_details():
    google = FakeCalendar()
    google.sync([event("a", details=DETAILS)], "full")
    assert google.sync([event("a")], "busy") == (0, 1, 0, 0)
    assert "example" not in str(google.items)


def test_long_descriptions_fit_and_say_so():
    people = tuple(f"Person {n} <person{n}@example.com>" for n in range(500))
    text = describe(
        Details(join_url="https://meet.example/1", attendees=people, body="<&\n" * 9000)
    )
    assert len(text) <= MAX_DESCRIPTION
    assert text.startswith("Join: https://meet.example/1")
    assert "Attendees (500)" in text
    assert text.count(SHORTENED) == 2
    assert not re.search(r"&(?!amp;|lt;|gt;)", text)


def test_long_attendee_list_is_kept_when_it_fits():
    people = tuple(f"Person {n} <person{n}@example.com>" for n in range(130))
    text = describe(Details(attendees=people, body="Agenda"))
    assert 2500 < len(text) <= MAX_DESCRIPTION
    assert SHORTENED not in text
    assert "person129@" in text


def test_only_expected_fields_are_sent():
    body = to_google(event("source/ID+=", free=True), "title")
    assert set(body) == {
        "id",
        "summary",
        "start",
        "end",
        "transparency",
        "status",
        "reminders",
        "extendedProperties",
    }
    assert body["transparency"] == "transparent"
    assert re.fullmatch("[0-9a-v]{5,1024}", body["id"])
    assert "source/ID" not in str(body)


def test_multi_day_all_day_event_keeps_exclusive_end():
    body = to_google(Event("trip", date(2030, 1, 7), date(2030, 1, 9), True), "busy")
    assert (body["start"], body["end"]) == ({"date": "2030-01-07"}, {"date": "2030-01-09"})


def test_untagged_events_are_never_touched():
    google = FakeCalendar()
    mine = {
        "id": "mine",
        "status": "confirmed",
        "start": {"dateTime": "2030-01-07T09:00:00Z"},
        "end": {"dateTime": "2030-01-07T10:00:00Z"},
    }
    google.items["mine"] = dict(mine)
    assert google.sync([]) == (0, 0, 0, 0)
    assert google.items["mine"] == mine


def test_events_outside_the_window_are_kept():
    google = FakeCalendar()
    google.sync([event("old", 2), event("current", 20)])
    later = datetime(2030, 1, 10, tzinfo=UTC)
    assert google.sync([event("current", 20)], start=later) == (0, 0, 0, 1)
    assert len(google.live()) == 2


def test_all_day_event_at_the_edge_is_kept():
    google = FakeCalendar()
    edge = Event("edge", date(2030, 1, 1), date(2030, 1, 2), True)
    inside = Event("inside", date(2030, 1, 5), date(2030, 1, 6), True)
    google.sync([edge, inside])
    assert google.sync([]) == (0, 0, 1, 0)
    assert google.live()[0]["start"] == {"date": "2030-01-01"}


def test_event_deleted_in_google_comes_back():
    google = FakeCalendar()
    google.sync([event("a")])
    next(iter(google.items.values()))["status"] = "cancelled"
    assert google.sync([event("a")]) == (1, 0, 0, 0)
    assert google.writes == ["POST", "PUT"]
    assert len(google.live()) == 1


def test_interrupted_run_is_finished_by_the_next():
    google = FakeCalendar()
    events = [event(str(n), day=n + 5) for n in range(5)]
    google.fail_after = 2
    with pytest.raises(GoogleError):
        google.sync(events)
    google.fail_after = None
    assert google.sync(events) == (3, 0, 0, 2)
    assert len(google.live()) == 5


def test_large_deletion_is_stopped():
    google = FakeCalendar()
    events = [event(str(n), day=n + 5) for n in range(20)]
    google.sync(events)
    existing = google.live()
    with pytest.raises(TooManyDeletes, match="6 of 20"):
        check_deletes(make_plan(events[6:], existing, START, END, "busy"))
    check_deletes(make_plan(events[5:], existing, START, END, "busy"))


@pytest.fixture
def commands(monkeypatch):
    """Run the real sync command against fakes."""
    google = FakeCalendar()
    outlook = {"events": []}
    now = datetime.now(UTC)
    outlook["events"] = [
        Event(str(n), now + timedelta(days=n + 1), now + timedelta(days=n + 1, hours=1), False)
        for n in range(8)
    ]

    class Graph:
        def __init__(self, token):
            pass

        def read_events(self, start, end, mode):
            outlook["mode"] = mode
            if isinstance(outlook["events"], Exception):
                raise outlook["events"]
            return ReadResult(outlook["events"], 1, 0, 0)

    monkeypatch.setattr(cli, "load_microsoft_config", lambda: None)
    monkeypatch.setattr(cli, "get_token", lambda config, allow_browser: "token")
    monkeypatch.setattr(cli, "get_google_token", lambda allow_browser: "token")
    monkeypatch.setattr(cli, "GraphClient", Graph)
    monkeypatch.setattr(cli, "GoogleClient", lambda token: GoogleClient(token, session=google))
    save_calendar_id("cal")
    return google, outlook


def test_sync_command(commands, capsys):
    google, outlook = commands
    assert cli.main(["sync", "--dry-run"]) == 0
    assert capsys.readouterr().out.startswith("Dry run, nothing changed: 8 created")
    assert google.writes == []

    assert cli.main(["sync"]) == 0
    assert capsys.readouterr().out == ("8 created, 0 updated, 0 deleted, 0 unchanged (busy mode)\n")
    assert outlook["mode"] == "busy"

    google.writes = []
    outlook["events"] = []
    assert cli.main(["sync"]) == 1
    assert "--force" in capsys.readouterr().err
    assert google.writes == []
    assert cli.main(["sync", "--force"]) == 0
    assert google.live() == []


def test_two_syncs_cannot_overlap(commands, capsys):
    google, _ = commands
    with sync_lock():
        assert cli.main(["sync"]) == 4
    assert "Another sync" in capsys.readouterr().err
    assert google.writes == []
    assert cli.main(["sync"]) == 0


def test_incomplete_outlook_read_changes_nothing(commands):
    google, outlook = commands
    cli.main(["sync"])
    google.writes = []
    outlook["events"] = GraphError("page 2 failed")
    assert cli.main(["sync", "--force"]) == 1
    assert google.writes == []


def test_mode_setting(commands, monkeypatch, capsys):
    _, outlook = commands
    monkeypatch.setenv("OUTLOOK2GCAL_MODE", "title")
    assert cli.main(["sync", "--dry-run"]) == 0
    assert outlook["mode"] == "title"
    assert cli.main(["sync", "--dry-run", "--mode", "busy"]) == 0
    assert outlook["mode"] == "busy"
    monkeypatch.setenv("OUTLOOK2GCAL_MODE", "everything")
    with pytest.raises(ConfigError):
        load_mode()


def test_sync_needs_a_calendar(capsys):
    assert cli.main(["sync"]) == 1
    assert "setup-google" in capsys.readouterr().err
