"""Account and mailbox settings."""

from __future__ import annotations

from typing import Literal

from mcp.server.mcpserver import Context

from outlook_mcp import __version__
from outlook_mcp.timeutil import graph_dt, parse_local
from outlook_mcp.tools._common import Registrar, graph_from


def register(t: Registrar) -> None:
    @t.read
    async def whoami(ctx: Context) -> dict:
        """The signed-in mailbox (name, email, title) and how this server is configured.
        Also a quick connectivity/sign-in check."""
        g = graph_from(ctx)
        me = await g.get(g.mailbox, {"$select": "displayName,mail,userPrincipalName,jobTitle,"
                                     "department,officeLocation"})
        s = g.settings
        return {**me, "timezone": await g.timezone(), "server": {
            "version": __version__, "read_only": s.read_only,
            "auth": "app-only" if s.app_only else "delegated",
            "allowed_recipient_domains": s.allowed_domains or "any"}}

    @t.read
    async def get_mailbox_settings(ctx: Context) -> dict:
        """Time zone, language, working hours and automatic-reply (out of office) status."""
        g = graph_from(ctx)
        return await g.get(g.mb("/mailboxSettings"), {
            "$select": "timeZone,language,workingHours,automaticRepliesSetting,dateFormat,"
                       "timeFormat"})

    @t.write
    async def set_auto_reply(
        ctx: Context, enabled: bool, internal_message: str = "", external_message: str = "",
        start: str = "", end: str = "",
        external_audience: Literal["none", "contactsOnly", "all"] = "all",
    ) -> dict:
        """Turn the out-of-office automatic reply on or off. With start and end (local time)
        it is scheduled; otherwise it stays on until turned off. external_message defaults to
        internal_message."""
        g = graph_from(ctx)
        tz = await g.timezone()
        setting: dict = {"status": "disabled"}
        if enabled:
            setting = {"status": "alwaysEnabled", "externalAudience": external_audience,
                       "internalReplyMessage": internal_message,
                       "externalReplyMessage": external_message or internal_message}
            if start and end:
                setting["status"] = "scheduled"
                setting["scheduledStartDateTime"] = graph_dt(parse_local(start, tz), tz)
                setting["scheduledEndDateTime"] = graph_dt(
                    parse_local(end, tz, end_of_day=len(end.strip()) == 10), tz)
        await g.patch(g.mb("/mailboxSettings"), {"automaticRepliesSetting": setting})
        return {"automaticReplies": setting["status"]}
