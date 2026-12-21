"""Every message and event carries `link`, the item in Outlook on the web as Graph gives it (webLink), so a
person can open it and answer themselves. Only an http(s) address is passed on."""

import pytest

BERLIN = "W. Europe Standard Time"
MAIL_LINK = "https://outlook.office365.com/owa/?ItemID=AAMkAD%2Fx%3D&exvsurl=1&viewmodel=ReadMessageItem"
EVENT_LINK = "https://outlook.office365.com/owa/?itemid=AAMkEv%3D&exvsurl=1&path=/calendar/item"


@pytest.fixture(autouse=True)
def berlin(graph):
    graph.on("GET", "/me/mailboxSettings/timeZone", {"value": BERLIN})


def message(link=MAIL_LINK):
    return {
        "id": "m1",
        "subject": "Budget",
        "from": {"emailAddress": {"name": "Bo", "address": "bo@x.test"}},
        "receivedDateTime": "2026-10-20T10:00:00Z",
        "isRead": False,
        "webLink": link,
    }


def event(link=EVENT_LINK):
    me = {"emailAddress": {"name": "Me", "address": "me@x.test"}}
    return {
        "id": "e1",
        "subject": "Planning",
        "isOrganizer": True,
        "organizer": me,
        "attendees": [],
        "start": {"dateTime": "2026-10-23T13:00:00.0000000", "timeZone": "UTC"},
        "end": {"dateTime": "2026-10-23T14:00:00.0000000", "timeZone": "UTC"},
        "type": "singleInstance",
        "isCancelled": False,
        "responseStatus": {"response": "organizer"},
        "webLink": link,
    }


async def test_a_listed_message_carries_its_link(graph, invoke):
    graph.on("GET", "/me/messages", {"value": [message()]})
    r = await invoke("list_messages")
    assert not r.error, r.text
    assert r.data["items"][0]["link"] == MAIL_LINK
    assert "webLink" in graph.calls("GET", "/me/messages")[0].params["$select"].split(",")


async def test_an_opened_message_carries_its_link(graph, invoke):
    graph.on("GET", "/me/messages/m1", {**message(), "body": {"contentType": "html", "content": "<p>hi</p>"}})
    r = await invoke("get_message", id="m1")
    assert not r.error, r.text
    assert r.data["link"] == MAIL_LINK


@pytest.mark.parametrize("value", ["javascript:alert(1)", "/owa/?ItemID=x", "", None])
async def test_only_a_web_address_is_passed_on_as_a_link(graph, invoke, value):
    graph.on("GET", "/me/messages", {"value": [message(value)]})
    graph.on("GET", "/me/calendarView", {"value": [event(value)]})
    r = await invoke("list_messages")
    assert not r.error, r.text
    assert "link" not in r.data["items"][0]
    r = await invoke("list_events", start="2026-10-23", end="2026-10-24")
    assert not r.error, r.text
    assert "link" not in r.data["items"][0]


async def test_a_listed_event_carries_its_link(graph, invoke):
    graph.on("GET", "/me/calendarView", {"value": [event()]})
    r = await invoke("list_events", start="2026-10-23", end="2026-10-24")
    assert not r.error, r.text
    assert r.data["items"][0]["link"] == EVENT_LINK
    assert "webLink" in graph.calls("GET", "/me/calendarView")[0].params["$select"].split(",")


async def test_an_opened_event_carries_its_link(graph, invoke):
    graph.on("GET", "/me/events/e1", event())
    r = await invoke("get_event", id="e1")
    assert not r.error, r.text
    assert r.data["link"] == EVENT_LINK
