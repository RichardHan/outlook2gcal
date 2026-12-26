import time
from datetime import UTC, date, datetime

import pytest

from outlook2gcal import cli
from outlook2gcal.auth import SignInRequired
from outlook2gcal.google_calendar import Calendar
from outlook2gcal.graph import Event, GraphError, ReadResult

RESULT = ReadResult(
    events=[
        Event(
            "b", datetime(2030, 1, 7, 9, tzinfo=UTC), datetime(2030, 1, 7, 10, tzinfo=UTC), False
        ),
        Event("a", date(2030, 1, 5), date(2030, 1, 6), True),
        Event("c", date(2030, 1, 8), date(2030, 1, 10), True),
    ],
    pages=2,
    cancelled=1,
    declined=4,
)
SUMMARY = "3 events (2 all day) from 2 pages; skipped 1 cancelled, 4 declined"


@pytest.fixture
def fake_read(monkeypatch):
    monkeypatch.setenv("TZ", "Asia/Tokyo")
    time.tzset()
    windows = []

    class Client:
        def __init__(self, token):
            pass

        def read_events(self, start, end, mode):
            assert mode == "busy"
            windows.append((end - start).days)
            return RESULT

    monkeypatch.setattr(cli, "load_microsoft_config", lambda: None)
    monkeypatch.setattr(cli, "get_token", lambda config, allow_browser: "token")
    monkeypatch.setattr(cli, "GraphClient", Client)
    yield windows
    monkeypatch.undo()
    time.tzset()


def test_version(capsys):
    with pytest.raises(SystemExit) as exit_info:
        cli.main(["--version"])
    assert exit_info.value.code == 0
    assert "0.1.0" in capsys.readouterr().out


def test_read_prints_count_and_local_slots(fake_read, capsys):
    assert cli.main(["read"]) == 0
    assert capsys.readouterr().out.splitlines() == [
        SUMMARY,
        "2030-01-05 all day",
        "2030-01-07 18:00 to 19:00",
        "2030-01-08 to 2030-01-09 all day",
    ]
    assert fake_read == [67]


def test_count_only_and_window(fake_read, capsys):
    assert cli.main(["read", "--count-only", "--days-back", "0", "--days-ahead", "7"]) == 0
    assert capsys.readouterr().out.splitlines() == [SUMMARY]
    assert fake_read == [7]


@pytest.mark.parametrize(("error", "code"), [(SignInRequired("sign in"), 3), (GraphError("x"), 1)])
def test_errors_set_exit_code(fake_read, monkeypatch, capsys, error, code):
    def fail(config, allow_browser):
        raise error

    monkeypatch.setattr(cli, "get_token", fail)
    assert cli.main(["read", "--no-browser"]) == code
    captured = capsys.readouterr()
    assert captured.out == "" and captured.err


def test_setup_google(monkeypatch, capsys):
    calls = []

    class Client:
        def __init__(self, token):
            pass

        def ensure_calendar(self, name, recreate):
            calls.append((name, recreate))
            return Calendar("private-id", name, created=True)

    monkeypatch.setattr(cli, "get_google_token", lambda: "token")
    monkeypatch.setattr(cli, "GoogleClient", Client)
    assert cli.main(["setup-google", "--name", "Work"]) == 0
    assert capsys.readouterr().out == 'Created the Google calendar "Work"\n'
    assert calls == [("Work", False)]
