"""Tool registration: read-only mode, annotations, toolsets, prompts."""

from mcp import Client

from tests.helpers import server, tool_names

SENDING = {"send_email", "send_draft", "reply", "forward", "cancel_event", "delete_event",
           "delete_message", "delete_contact"}


async def test_read_only_mode_keeps_exactly_the_read_only_tools():
    async with Client(server()) as c:
        tools = (await c.list_tools()).tools
    read_tools = {t.name for t in tools if t.annotations.read_only_hint}
    assert SENDING.isdisjoint(read_tools)
    assert await tool_names(read_only=True) == read_tools
    assert len(read_tools) == 19 and len(tools) == 38


async def test_read_only_is_the_default():
    from outlook_mcp.config import Settings

    assert Settings(_env_file=None, access_token="t").read_only is True


async def test_every_tool_is_annotated_and_sending_is_destructive():
    async with Client(server()) as c:
        tools = {t.name: t.annotations for t in (await c.list_tools()).tools}
    assert all(a is not None and a.read_only_hint is not None for a in tools.values())
    for name in SENDING:
        assert tools[name].destructive_hint is True, name
    assert tools["create_draft"].destructive_hint is False


async def test_toolsets_filter():
    assert await tool_names(toolsets="contacts,system") == {
        "find_people", "list_contacts", "create_contact", "delete_contact", "whoami",
        "get_mailbox_settings", "set_auto_reply"}


async def test_prompts_need_insights_and_mail():
    async with Client(server()) as c:
        assert {p.name for p in (await c.list_prompts()).prompts} == {
            "triage_inbox", "daily_briefing", "draft_reply"}
    async with Client(server(toolsets="calendar")) as c:
        assert (await c.list_prompts()).prompts == []


async def test_instructions_warn_about_untrusted_content():
    async with Client(server()) as c:
        assert "untrusted" in (c.instructions or "")
