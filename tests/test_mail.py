"""Mail tools end-to-end through an MCP client, Microsoft Graph mocked with respx."""

import base64
import json

import httpx
import respx

from tests.helpers import G, addr, call, call_error


@respx.mock
async def test_list_messages_filters_sorts_and_compacts():
    route = respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=httpx.Response(
        200, json={"@odata.context": "x", "value": [{
            "@odata.etag": "W/1", "id": "AAMk1", "subject": "Budget", "isRead": False,
            "from": addr("ann@contoso.com", "Ann Lee"), "flag": {"flagStatus": "flagged"},
            "importance": "normal", "hasAttachments": False, "bodyPreview": "Hi",
            "receivedDateTime": "2026-01-31T09:00:00Z"}]}))
    msgs = await call("list_messages", {"unread_only": True, "from_address": "ann@contoso.com",
                                        "since": "2026-01-31"})
    assert msgs == [{"id": "AAMk1", "subject": "Budget", "isRead": False,
                     "from": "Ann Lee <ann@contoso.com>", "flagged": True, "bodyPreview": "Hi",
                     "hasAttachments": False, "receivedDateTime": "2026-01-31T09:00:00Z"}]
    p = route.calls[0].request.url.params
    # midnight India time = 18:30 UTC the day before; the $orderby property leads the $filter
    assert p["$filter"] == ("receivedDateTime ge 2026-01-30T18:30:00Z and isRead eq false and "
                            "from/emailAddress/address eq 'ann@contoso.com'")
    assert p["$orderby"] == "receivedDateTime desc"
    assert 'outlook.timezone="India Standard Time"' in route.calls[0].request.headers["Prefer"]


@respx.mock
async def test_list_follows_next_link_up_to_limit():
    respx.get(f"{G}/me/mailFolders/inbox/messages", params={"$skip": "2"}).mock(
        return_value=httpx.Response(200, json={"value": [{"id": "c"}, {"id": "d"}]}))
    respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=httpx.Response(200, json={
        "value": [{"id": "a"}, {"id": "b"}],
        "@odata.nextLink": f"{G}/me/mailFolders/inbox/messages?$skip=2"}))
    msgs = await call("list_messages", {"limit": 3})
    assert [m["id"] for m in msgs] == ["a", "b", "c"]


@respx.mock
async def test_next_link_to_another_host_is_refused():
    respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=httpx.Response(200, json={
        "value": [{"id": "a"}], "@odata.nextLink": "https://evil.example/steal"}))
    assert "Refusing to follow" in await call_error("list_messages", {"limit": 5})


@respx.mock
async def test_errors_reach_the_model_with_hints():
    respx.get(url__startswith=f"{G}/me/messages/nope").mock(return_value=httpx.Response(
        404, json={"error": {"code": "ErrorItemNotFound", "message": "Not found."}}))
    respx.get(url__startswith=f"{G}/me/messages/nope/attachments").mock(
        return_value=httpx.Response(200, json={"value": []}))
    msg = await call_error("get_message", {"message_id": "nope"})
    assert "404 ErrorItemNotFound" in msg and "IDs come from list/search tools" in msg


async def test_invalid_ids_are_rejected_before_any_request():
    assert "Invalid message_id" in await call_error("get_message", {"message_id": "../me?x"})


@respx.mock
async def test_throttling_is_retried(monkeypatch):
    from outlook_mcp import client

    async def no_sleep(_):
        return None

    monkeypatch.setattr(client.asyncio, "sleep", no_sleep)
    respx.get(f"{G}/me/mailFolders").mock(side_effect=[
        httpx.Response(429, headers={"Retry-After": "1"}),
        httpx.Response(200, json={"value": [{"id": "f", "displayName": "Inbox"}]})])
    assert await call("list_mail_folders") == [{"id": "f", "displayName": "Inbox"}]


@respx.mock
async def test_search_uses_kql():
    route = respx.get(f"{G}/me/messages").mock(return_value=httpx.Response(200, json={"value": []}))
    await call("search_messages", {"query": 'from:ann "q3"'})
    assert route.calls[0].request.url.params["$search"] == '"from:ann \\"q3\\""'


@respx.mock
async def test_get_message_text_body_and_attachments():
    m = respx.get(f"{G}/me/messages/m1").mock(return_value=httpx.Response(200, json={
        "id": "m1", "subject": "Hi", "from": addr("a@x.com"), "toRecipients": [addr("me@x.com")],
        "ccRecipients": [], "body": {"contentType": "text", "content": "Hello " * 100}}))
    respx.get(f"{G}/me/messages/m1/attachments").mock(return_value=httpx.Response(200, json={
        "value": [{"id": "at1", "name": "a.csv", "contentType": "text/csv", "size": 10}]}))
    out = await call("get_message", {"message_id": "m1", "max_body_chars": 200})
    assert out["from"] == "a@x.com" and out["toRecipients"] == ["me@x.com"]
    assert "ccRecipients" not in out
    assert out["body"].startswith("Hello") and "truncated" in out["body"]
    assert out["attachments"][0]["name"] == "a.csv"
    assert 'body-content-type="text"' in m.calls[0].request.headers["Prefer"]


@respx.mock
async def test_get_attachment_text_and_binary():
    base = f"{G}/me/messages/m1/attachments"
    respx.get(f"{base}/t").mock(side_effect=[
        httpx.Response(200, json={"id": "t", "name": "a.csv", "contentType": "text/csv",
                                  "size": 9}),
        httpx.Response(200, json={"contentBytes": base64.b64encode(b"a,b\n1,2").decode()})])
    out = await call("get_attachment", {"message_id": "m1", "attachment_id": "t"})
    assert out["content"] == "a,b\n1,2"
    respx.get(f"{base}/p").mock(return_value=httpx.Response(200, json={
        "id": "p", "name": "x.pdf", "contentType": "application/pdf", "size": 9}))
    out = await call("get_attachment", {"message_id": "m1", "attachment_id": "p"})
    assert "content" not in out and "Binary" in out["note"]


@respx.mock
async def test_send_email_payload():
    route = respx.post(f"{G}/me/sendMail").mock(return_value=httpx.Response(202))
    out = await call("send_email", {"to": ["Ann Lee <ann@contoso.com>"], "subject": "S",
                                    "body": "B", "cc": ["bob@contoso.com"]})
    assert out["status"] == "sent"
    sent = json.loads(route.calls[0].request.content)
    assert sent["saveToSentItems"] is True
    assert sent["message"]["toRecipients"] == [
        {"emailAddress": {"address": "ann@contoso.com", "name": "Ann Lee"}}]
    assert sent["message"]["body"] == {"contentType": "Text", "content": "B"}


@respx.mock
async def test_allowed_domains_block_sending_outside():
    route = respx.post(f"{G}/me/sendMail").mock(return_value=httpx.Response(202))
    msg = await call_error("send_email", {"to": ["x@gmail.com"], "subject": "S", "body": "B"},
                           allowed_recipient_domains="contoso.com")
    assert "outside OUTLOOK_ALLOWED_RECIPIENT_DOMAINS" in msg and "Nothing was sent" in msg
    assert not route.called


@respx.mock
async def test_reply_all_checks_every_recipient_domain():
    respx.get(f"{G}/me/messages/m1").mock(return_value=httpx.Response(200, json={
        "from": addr("ann@contoso.com"), "toRecipients": [addr("me@contoso.com")],
        "ccRecipients": [addr("ext@other.org")]}))
    respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={"mail": "me@contoso.com"}))
    route = respx.post(f"{G}/me/messages/m1/replyAll").mock(return_value=httpx.Response(202))
    respx.post(f"{G}/me/messages/m1/reply").mock(return_value=httpx.Response(202))
    kw = {"allowed_recipient_domains": "contoso.com"}
    assert "ext@other.org" in await call_error(
        "reply", {"message_id": "m1", "comment": "ok", "reply_all": True}, **kw)
    assert not route.called
    assert (await call("reply", {"message_id": "m1", "comment": "ok"}, **kw))["status"] == "sent"


@respx.mock
async def test_create_draft_and_reply_draft():
    respx.post(f"{G}/me/messages").mock(return_value=httpx.Response(201, json={
        "id": "d1", "webLink": "https://outlook/d1"}))
    out = await call("create_draft", {"subject": "S", "body": "B", "to": ["a@x.com"]})
    assert out == {"id": "d1", "webLink": "https://outlook/d1", "status": "draft saved"}
    r = respx.post(f"{G}/me/messages/m1/createReplyAll").mock(return_value=httpx.Response(
        201, json={"id": "d2", "subject": "RE: S", "toRecipients": [addr("a@x.com")]}))
    out = await call("create_reply_draft", {"message_id": "m1", "comment": "Thanks",
                                            "reply_all": True})
    assert out["to"] == ["a@x.com"] and json.loads(r.calls[0].request.content) == {
        "comment": "Thanks"}


@respx.mock
async def test_send_draft_requires_a_draft():
    respx.get(f"{G}/me/messages/m1").mock(return_value=httpx.Response(200, json={
        "isDraft": False}))
    assert "not a draft" in await call_error("send_draft", {"message_id": "m1"})


@respx.mock
async def test_mark_read_reports_partial_failures():
    respx.patch(f"{G}/me/messages/a").mock(return_value=httpx.Response(200, json={}))
    respx.patch(f"{G}/me/messages/b").mock(return_value=httpx.Response(404, json={}))
    out = await call("mark_read", {"message_ids": ["a", "b"]})
    assert out["updated"] == 1 and list(out["failed"]) == ["b"]


@respx.mock
async def test_delete_moves_to_deleted_items_and_is_audited(_isolated_state):
    route = respx.post(f"{G}/me/messages/m1/move").mock(return_value=httpx.Response(
        201, json={"id": "m1-new"}))
    out = await call("delete_message", {"message_id": "m1"})
    assert out["status"] == "moved to Deleted Items"
    assert json.loads(route.calls[0].request.content) == {"destinationId": "deleteditems"}
    entry = json.loads(_isolated_state.read_text().splitlines()[-1])
    assert entry["tool"] == "delete_message" and entry["outcome"] == "ok"
    assert entry["mailbox"] == "/me"


@respx.mock
async def test_app_only_uses_the_users_mailbox():
    route = respx.get(f"{G}/users/bot@contoso.com/mailFolders").mock(
        return_value=httpx.Response(200, json={"value": []}))
    await call("list_mail_folders", user="bot@contoso.com")
    assert route.called
