from datetime import UTC, date, datetime

import pytest
import requests

from outlook2gcal.graph import Details, Event, GraphClient, GraphError
from outlook2gcal.http import MAX_ATTEMPTS

START = datetime(2030, 1, 1, tzinfo=UTC)
END = datetime(2030, 2, 1, tzinfo=UTC)
NEXT = "https://graph.microsoft.com/v1.0/me/calendarView?$skip=1"


class FakeResponse:
    def __init__(self, body=None, status=200, headers=None):
        self.status_code = status
        self.headers = headers or {}
        self._body = body

    def json(self):
        return self._body


class FakeGraph:
    """Stands in for requests.Session, so real paging and retry code runs."""

    def __init__(self, *responses):
        self.responses = list(responses)
        self.calls = []
        self.waits = []

    def request(self, method, url, **kwargs):
        assert method == "GET"
        self.calls.append((url, kwargs))
        response = self.responses.pop(0)
        if isinstance(response, Exception):
            raise response
        return response

    def read(self):
        return GraphClient("fake-token", session=self, sleep=self.waits.append).read_events(
            START, END
        )


def item(id, start="2030-01-07T09:00:00", end="2030-01-07T09:30:00", **extra):
    return {
        "id": id,
        "start": {"dateTime": f"{start}.0000000", "timeZone": "UTC"},
        "end": {"dateTime": f"{end}.0000000", "timeZone": "UTC"},
        "isAllDay": False,
        "isCancelled": False,
        "responseStatus": {"response": "accepted"},
        **extra,
    }


def page(*items, next=None):
    return FakeResponse({"value": list(items), **({"@odata.nextLink": next} if next else {})})


def test_follows_every_page():
    graph = FakeGraph(page(item("a"), next=NEXT), page(next=NEXT + "2"), page(item("b")))
    result = graph.read()
    assert [e.id for e in result.events] == ["a", "b"]
    assert result.pages == 3
    assert [url for url, _ in graph.calls[1:]] == [NEXT, NEXT + "2"]
    assert graph.calls[1][1]["params"] is None


def test_requests_utc_window_without_private_fields():
    graph = FakeGraph(page(item("a")))
    event = graph.read().events[0]
    _, kwargs = graph.calls[0]
    assert kwargs["params"]["startDateTime"] == "2030-01-01T00:00:00Z"
    assert kwargs["params"]["endDateTime"] == "2030-02-01T00:00:00Z"
    fields = set(kwargs["params"]["$select"].split(","))
    assert not fields & {"subject", "body", "attendees", "organizer", "location", "onlineMeeting"}
    assert event.start == datetime(2030, 1, 7, 9, tzinfo=UTC)


def test_titles_are_requested_only_when_asked():
    graph = FakeGraph(page(item("a", subject="Made-up title", showAs="free")))
    client = GraphClient("fake-token", session=graph)
    event = client.read_events(START, END, mode="title").events[0]
    assert "subject" in graph.calls[0][1]["params"]["$select"].split(",")
    assert (event.title, event.free) == ("Made-up title", True)
    assert "Made-up title" not in repr(event)


def test_full_mode_reads_details():
    ada = {"emailAddress": {"name": "Ada Example", "address": "ada@example.com"}}
    graph = FakeGraph(
        page(
            item(
                "a",
                subject="Made-up title",
                body={"contentType": "text", "content": "Agenda"},
                location={"displayName": "Room 1"},
                organizer=ada,
                attendees=[
                    {**ada, "type": "required", "status": {"response": "none"}},
                    {**ada, "type": "optional", "status": {"response": "accepted"}},
                ],
                onlineMeeting={"joinUrl": "https://meet.example/1"},
            ),
            item("b", body=None, location=None, organizer=None, attendees=None, onlineMeeting=None),
        )
    )
    client = GraphClient("fake-token", session=graph)
    full, empty = client.read_events(START, END, mode="full").events
    assert full.details == Details(
        location="Room 1",
        join_url="https://meet.example/1",
        organizer="Ada Example <ada@example.com>",
        attendees=(
            "Ada Example <ada@example.com>",
            "Ada Example <ada@example.com> (optional, accepted)",
        ),
        body="Agenda",
    )
    assert empty.details == Details()
    assert "Agenda" not in repr(full)
    assert 'outlook.body-content-type="text"' in graph.calls[0][1]["headers"]["Prefer"]


def test_failed_later_page_raises_instead_of_returning_part():
    graph = FakeGraph(page(item("a"), next=NEXT), FakeResponse(status=403))
    with pytest.raises(GraphError, match="403"):
        graph.read()


@pytest.mark.parametrize("link", ["https://example.com/next", "http://graph.microsoft.com/next"])
def test_token_is_not_sent_to_another_host(link):
    graph = FakeGraph(page(next=link))
    with pytest.raises(GraphError, match="unexpected host"):
        graph.read()
    assert len(graph.calls) == 1


def test_repeated_page_link_raises():
    with pytest.raises(GraphError, match="twice"):
        FakeGraph(page(next=NEXT), page(next=NEXT)).read()


def test_429_waits_for_retry_after():
    graph = FakeGraph(FakeResponse(status=429, headers={"Retry-After": "17"}), page(item("a")))
    assert len(graph.read().events) == 1
    assert graph.waits == [17]


def test_429_accepts_http_date():
    past = {"Retry-After": "Wed, 21 Oct 2015 07:28:00 GMT"}
    graph = FakeGraph(FakeResponse(status=429, headers=past), page())
    graph.read()
    assert graph.waits == [0]


def test_temporary_failures_back_off():
    graph = FakeGraph(FakeResponse(status=503), requests.ConnectionError(), page(item("a")))
    assert len(graph.read().events) == 1
    assert graph.waits == [1, 2]


def test_gives_up_after_max_attempts():
    graph = FakeGraph(*[FakeResponse(status=429) for _ in range(MAX_ATTEMPTS)])
    with pytest.raises(GraphError, match="429"):
        graph.read()
    assert len(graph.waits) == MAX_ATTEMPTS - 1


def test_very_long_retry_after_stops():
    graph = FakeGraph(FakeResponse(status=429, headers={"Retry-After": "9999"}))
    with pytest.raises(GraphError, match="try later"):
        graph.read()
    assert graph.waits == []


def test_skips_cancelled_and_declined():
    result = FakeGraph(
        page(
            item("cancelled", isCancelled=True),
            item("declined", responseStatus={"response": "declined"}),
            item("tentative", responseStatus={"response": "tentativelyAccepted"}),
            item("no-status", responseStatus=None),
        )
    ).read()
    assert [e.id for e in result.events] == ["tentative", "no-status"]
    assert (result.cancelled, result.declined) == (1, 1)


def test_all_day_events_stay_on_their_dates():
    result = FakeGraph(
        page(item("trip", "2030-01-07T00:00:00", "2030-01-09T00:00:00", isAllDay=True))
    ).read()
    assert result.events == [Event("trip", date(2030, 1, 7), date(2030, 1, 9), True)]


def test_unexpected_time_zone_raises():
    bad = item("a", start="2030-01-07T09:00:00")
    bad["start"]["timeZone"] = "Tokyo Standard Time"
    with pytest.raises(GraphError, match="unexpected format"):
        FakeGraph(page(bad)).read()
