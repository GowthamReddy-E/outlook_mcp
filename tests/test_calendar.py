"""Calendar and insight tools, Graph mocked with respx."""

import json

import httpx
import respx

from tests.helpers import TZ, G, addr, call, call_error

WH = {"daysOfWeek": ["monday", "tuesday", "wednesday", "thursday", "friday"],
      "startTime": "09:00:00.0000000", "endTime": "17:00:00.0000000", "timeZone": {"name": TZ}}


def ev(id_, start, end, **kw):
    return {"id": id_, "subject": id_, "start": {"dateTime": f"{start}.0000000", "timeZone": TZ},
            "end": {"dateTime": f"{end}.0000000", "timeZone": TZ}, "showAs": "busy",
            "isAllDay": False, "isCancelled": False, "type": "singleInstance",
            "responseStatus": {"response": "accepted"}, **kw}


@respx.mock
async def test_list_events_uses_local_day_bounds_and_compacts():
    route = respx.get(f"{G}/me/calendar/calendarView").mock(return_value=httpx.Response(
        200, json={"value": [ev("Standup", "2026-01-31T09:00:00", "2026-01-31T09:15:00",
                                location={"displayName": "Room 1"},
                                onlineMeeting={"joinUrl": "https://teams/x"})]}))
    out = await call("list_events", {"start": "2026-01-31", "end": "2026-02-01"})
    p = route.calls[0].request.url.params
    assert (p["startDateTime"], p["endDateTime"]) == ("2026-01-30T18:30:00Z",
                                                      "2026-02-01T18:30:00Z")
    assert out == [{"id": "Standup", "subject": "Standup", "start": f"2026-01-31T09:00:00 {TZ}",
                    "end": f"2026-01-31T09:15:00 {TZ}", "location": "Room 1",
                    "joinUrl": "https://teams/x", "myResponse": "accepted"}]


async def test_bad_dates_are_explained():
    assert "use ISO 8601" in await call_error("list_events", {"start": "next tuesday"})
    assert "must be after start" in await call_error("list_events", {"start": "2026-02-02",
                                                                     "end": "2026-02-01T10:00"})


@respx.mock
async def test_search_events_matches_subject_and_location():
    respx.get(f"{G}/me/calendar/calendarView").mock(return_value=httpx.Response(200, json={
        "value": [ev("Design review", "2026-01-31T10:00:00", "2026-01-31T11:00:00"),
                  ev("Lunch", "2026-01-31T12:00:00", "2026-01-31T13:00:00",
                     location={"displayName": "Design studio"}),
                  ev("1:1", "2026-01-31T14:00:00", "2026-01-31T14:30:00")]}))
    out = await call("search_events", {"query": "design", "start": "2026-01-31"})
    assert [e["subject"] for e in out] == ["Design review", "Lunch"]


@respx.mock
async def test_get_event_attendees():
    respx.get(f"{G}/me/events/e1").mock(return_value=httpx.Response(200, json={
        **ev("Sync", "2026-01-31T10:00:00", "2026-01-31T11:00:00"),
        "body": {"contentType": "text", "content": " Agenda "},
        "attendees": [{**addr("ann@x.com", "Ann"), "type": "required",
                       "status": {"response": "declined"}}]}))
    out = await call("get_event", {"event_id": "e1"})
    assert out["body"] == "Agenda"
    assert out["attendees"] == [{"who": "Ann <ann@x.com>", "type": "required",
                                 "response": "declined"}]


@respx.mock
async def test_create_event_local_times_attendees_and_teams():
    route = respx.post(f"{G}/me/calendar/events").mock(return_value=httpx.Response(201, json={
        **ev("Plan", "2026-02-02T15:00:00", "2026-02-02T15:30:00"), "webLink": "https://o/e"}))
    out = await call("create_event", {"subject": "Plan", "start": "2026-02-02T15:00",
                                      "end": "2026-02-02T15:30", "attendees": ["ann@x.com"],
                                      "online_meeting": True})
    body = json.loads(route.calls[0].request.content)
    assert body["start"] == {"dateTime": "2026-02-02T15:00:00", "timeZone": TZ}
    assert body["attendees"] == [{"emailAddress": {"address": "ann@x.com"}, "type": "required"}]
    assert body["onlineMeetingProvider"] == "teamsForBusiness"
    assert out["invited"] == 1 and out["webLink"] == "https://o/e"


@respx.mock
async def test_create_event_converts_offsets_and_checks_domains():
    route = respx.post(f"{G}/me/calendar/events").mock(return_value=httpx.Response(201, json={}))
    await call("create_event", {"subject": "X", "start": "2026-02-02T10:00Z",
                                "end": "2026-02-02T11:00Z"})
    assert json.loads(route.calls[0].request.content)["start"]["dateTime"] == "2026-02-02T15:30:00"
    assert "outside" in await call_error(
        "create_event", {"subject": "X", "start": "2026-02-02T10:00", "end": "2026-02-02T11:00",
                         "attendees": ["x@gmail.com"]}, allowed_recipient_domains="x.com")


@respx.mock
async def test_update_event_adds_attendees_without_duplicates():
    respx.get(f"{G}/me/events/e1").mock(return_value=httpx.Response(200, json={
        "attendees": [{**addr("ann@x.com"), "type": "required"}]}))
    route = respx.patch(f"{G}/me/events/e1").mock(return_value=httpx.Response(200, json={}))
    await call("update_event", {"event_id": "e1", "add_attendees": ["ANN@x.com", "bob@x.com"]})
    sent = json.loads(route.calls[0].request.content)["attendees"]
    assert [a["emailAddress"]["address"] for a in sent] == ["ann@x.com", "bob@x.com"]
    assert "both start and end" in await call_error("update_event", {"event_id": "e1",
                                                                     "start": "2026-02-02T10:00"})


@respx.mock
async def test_respond_and_cancel():
    r = respx.post(f"{G}/me/events/e1/tentativelyAccept").mock(return_value=httpx.Response(202))
    await call("respond_to_event", {"event_id": "e1", "response": "tentativelyAccept"})
    assert json.loads(r.calls[0].request.content) == {"comment": "", "sendResponse": True}
    c = respx.post(f"{G}/me/events/e1/cancel").mock(return_value=httpx.Response(202))
    assert (await call("cancel_event", {"event_id": "e1"}))["status"] == "cancelled"
    assert c.called


@respx.mock
async def test_find_free_time_intersects_calendars_within_working_hours():
    respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={"mail": "me@x.com"}))
    route = respx.post(f"{G}/me/calendar/getSchedule").mock(return_value=httpx.Response(
        200, json={"value": [
            {"scheduleId": "me@x.com", "workingHours": WH, "scheduleItems": [
                {"status": "busy", "start": {"dateTime": "2026-02-02T10:00:00"},
                 "end": {"dateTime": "2026-02-02T11:00:00"}}]},
            {"scheduleId": "ann@x.com", "scheduleItems": [
                {"status": "busy", "start": {"dateTime": "2026-02-02T10:30:00"},
                 "end": {"dateTime": "2026-02-02T12:00:00"}},
                {"status": "tentative", "start": {"dateTime": "2026-02-02T14:00:00"},
                 "end": {"dateTime": "2026-02-02T15:00:00"}},
                {"status": "free", "start": {"dateTime": "2026-02-02T15:00:00"},
                 "end": {"dateTime": "2026-02-02T16:00:00"}}]},
            {"scheduleId": "ext@y.com", "error": {"message": "not found"}}]}))
    out = await call("find_free_time", {"attendees": ["ann@x.com", "ext@y.com"],
                                        "duration_minutes": 60, "start": "2026-02-02",
                                        "end": "2026-02-02"})
    assert json.loads(route.calls[0].request.content)["schedules"] == [
        "me@x.com", "ann@x.com", "ext@y.com"]
    assert out["slots"] == [
        {"start": "2026-02-02T09:00", "end": "2026-02-02T10:00", "minutes": 60},
        {"start": "2026-02-02T12:00", "end": "2026-02-02T14:00", "minutes": 120},
        {"start": "2026-02-02T15:00", "end": "2026-02-02T17:00", "minutes": 120}]
    assert out["unknown"] == ["ext@y.com"]
    assert out["working_hours"] == "09:00-17:00 mon,tue,wed,thu,fri"


@respx.mock
async def test_inbox_summary():
    respx.get(f"{G}/me/mailFolders/inbox").mock(return_value=httpx.Response(200, json={
        "unreadItemCount": 42}))

    def messages(request):
        if "flag/flagStatus" in request.url.params["$filter"]:
            return httpx.Response(200, json={"value": [{"id": "f1", "subject": "Todo"}]})
        return httpx.Response(200, json={"value": [
            {"id": "1", "from": addr("a@x.com", "Ann"), "importance": "normal"},
            {"id": "2", "from": addr("b@x.com", "Bob"), "importance": "high"},
            {"id": "3", "from": addr("a@x.com", "Ann"), "importance": "normal"}]})

    respx.get(f"{G}/me/mailFolders/inbox/messages").mock(side_effect=messages)
    out = await call("inbox_summary", {"hours": 8})
    assert out["unread_in_inbox"] == 42 and out["unread_last_8h"] == 3
    assert [m["id"] for m in out["unread"]] == ["2", "1", "3"]  # high importance first
    assert out["top_senders"][0] == "Ann (2)"
    assert out["flagged"] == [{"id": "f1", "subject": "Todo"}]


@respx.mock
async def test_my_day():
    respx.get(f"{G}/me/calendar/calendarView").mock(return_value=httpx.Response(200, json={
        "value": [ev("Standup", "2026-02-02T09:00:00", "2026-02-02T09:30:00"),
                  ev("Review", "2026-02-02T13:00:00", "2026-02-02T14:00:00",
                     responseStatus={"response": "notResponded"}),
                  ev("Gone", "2026-02-02T15:00:00", "2026-02-02T16:00:00", isCancelled=True)]}))
    respx.get(f"{G}/me/mailFolders/inbox").mock(return_value=httpx.Response(200, json={
        "unreadItemCount": 3}))
    respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=httpx.Response(
        200, json={"value": [{"id": "f"}]}))
    out = await call("my_day", {"date": "2026-02-02"})
    assert [m["subject"] for m in out["meetings"]] == ["Standup", "Review"]
    assert out["needs_response"][0]["subject"] == "Review"
    assert out["free_30min_plus"] == [
        {"start": "2026-02-02T09:30", "end": "2026-02-02T13:00", "minutes": 210},
        {"start": "2026-02-02T14:00", "end": "2026-02-02T17:00", "minutes": 180}]
    assert out["unread_in_inbox"] == 3 and out["flagged"] == 1
