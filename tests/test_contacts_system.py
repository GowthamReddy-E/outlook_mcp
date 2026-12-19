import json

import httpx
import respx

from tests.helpers import G, call


@respx.mock
async def test_find_people_flattens_emails():
    route = respx.get(f"{G}/me/people").mock(return_value=httpx.Response(200, json={"value": [
        {"displayName": "Ann Lee", "scoredEmailAddresses": [{"address": "ann@x.com",
                                                             "relevanceScore": 9}],
         "phones": [], "jobTitle": None}]}))
    assert await call("find_people", {"query": "ann"}) == [{"displayName": "Ann Lee",
                                                            "emails": ["ann@x.com"]}]
    assert route.calls[0].request.url.params["$search"] == '"ann"'


@respx.mock
async def test_list_contacts_escapes_query():
    route = respx.get(f"{G}/me/contacts").mock(return_value=httpx.Response(200, json={
        "value": []}))
    await call("list_contacts", {"query": "O'Brien"})
    assert "startswith(displayName,'O''Brien')" in route.calls[0].request.url.params["$filter"]


@respx.mock
async def test_whoami_and_auto_reply():
    respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={
        "displayName": "Me", "mail": "me@x.com"}))
    out = await call("whoami")
    assert out["mail"] == "me@x.com" and out["server"]["read_only"] is False
    assert out["timezone"] == "India Standard Time"
    route = respx.patch(f"{G}/me/mailboxSettings").mock(return_value=httpx.Response(200,
                                                                                    json={}))
    out = await call("set_auto_reply", {"enabled": True, "internal_message": "Away",
                                        "start": "2026-02-02", "end": "2026-02-06"})
    s = json.loads(route.calls[0].request.content)["automaticRepliesSetting"]
    assert out == {"automaticReplies": "scheduled"} and s["externalReplyMessage"] == "Away"
    assert s["scheduledEndDateTime"]["dateTime"] == "2026-02-07T00:00:00"  # end date inclusive


@respx.mock
async def test_timezone_comes_from_mailbox_when_not_configured():
    respx.get(f"{G}/me/mailboxSettings/timeZone").mock(return_value=httpx.Response(
        200, json={"value": "Pacific Standard Time"}))
    respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={"mail": "me@x.com"}))
    assert (await call("whoami", timezone=""))["timezone"] == "Pacific Standard Time"
