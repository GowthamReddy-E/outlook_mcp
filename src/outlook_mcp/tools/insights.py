"""One-call tools that answer common questions with a single request from the model."""

from __future__ import annotations

import datetime as dt
from collections import Counter

from mcp.server.mcpserver import Context

from outlook_mcp.client import GraphError
from outlook_mcp.timeutil import (
    graph_dt,
    now_local,
    parse_graph_dt,
    range_or_default,
    to_utc_iso,
)
from outlook_mcp.tools._common import Registrar, clamp, gather_limited, graph_from, recipients
from outlook_mcp.tools.calendars import list_events_between
from outlook_mcp.tools.mail import LIST_FIELDS, summarize

DAY_NAMES = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]
DEFAULT_WORKING_HOURS = {"daysOfWeek": DAY_NAMES[:5], "startTime": "09:00:00",
                         "endTime": "17:00:00"}


def _sender(m: dict) -> str:
    e = (m.get("from") or {}).get("emailAddress") or {}
    return e.get("name") or e.get("address") or "?"


async def _mine(ctx: Context) -> str:
    g = graph_from(ctx)
    me = await g.get(g.mailbox, {"$select": "mail,userPrincipalName"})
    return me.get("mail") or me.get("userPrincipalName")


def merge(intervals: list[tuple[dt.datetime, dt.datetime]]) -> list[tuple[dt.datetime,
                                                                          dt.datetime]]:
    out: list[tuple[dt.datetime, dt.datetime]] = []
    for s, e in sorted(intervals):
        if out and s <= out[-1][1]:
            out[-1] = (out[-1][0], max(out[-1][1], e))
        else:
            out.append((s, e))
    return out


def free_slots(busy: list[tuple[dt.datetime, dt.datetime]], start: dt.datetime, end: dt.datetime,
               working_hours: dict, duration: dt.timedelta, limit: int) -> list[dict]:
    """Free windows of at least `duration` inside working hours between start and end."""
    days = {d.lower() for d in working_hours.get("daysOfWeek") or DAY_NAMES[:5]}
    wh_start = dt.time.fromisoformat((working_hours.get("startTime") or "09:00:00")[:8])
    wh_end = dt.time.fromisoformat((working_hours.get("endTime") or "17:00:00")[:8])
    busy = merge(busy)
    slots: list[dict] = []
    day = start.date()
    while day <= end.date() and len(slots) < limit:
        if DAY_NAMES[day.weekday()] in days:
            lo = max(start, dt.datetime.combine(day, wh_start))
            hi = min(end, dt.datetime.combine(day, wh_end))
            cursor = lo
            for bs, be in busy + [(hi, hi)]:
                if be <= cursor:
                    continue
                bs = min(hi, bs)
                if bs - cursor >= duration:
                    slots.append({"start": cursor.isoformat(timespec="minutes"),
                                  "end": bs.isoformat(timespec="minutes"),
                                  "minutes": int((bs - cursor).total_seconds() // 60)})
                    if len(slots) >= limit:
                        break
                cursor = max(cursor, be)
                if cursor >= hi:
                    break
        day += dt.timedelta(days=1)
    return slots


def register(t: Registrar) -> None:
    @t.read
    async def inbox_summary(ctx: Context, hours: int = 24, limit: int = 15) -> dict:
        """What needs attention in the inbox: unread count, the newest unread messages
        (high importance first), flagged messages, and who sent the most unread mail in the
        last `hours`. Start here for 'what's in my inbox?'."""
        g = graph_from(ctx)
        tz = await g.timezone()
        since = to_utc_iso(now_local(tz) - dt.timedelta(hours=clamp(hours, 1, 24 * 30)), tz)
        folder, unread, flagged = await gather_limited([
            g.get(g.mb("/mailFolders/inbox"), {"$select": "unreadItemCount,totalItemCount"}),
            g.get_list(g.mb("/mailFolders/inbox/messages"), {
                "$select": LIST_FIELDS, "$orderby": "receivedDateTime desc",
                "$filter": f"receivedDateTime ge {since} and isRead eq false"}, limit=100),
            g.get_list(g.mb("/mailFolders/inbox/messages"), {
                "$select": "id,subject,from,receivedDateTime",
                "$filter": "flag/flagStatus eq 'flagged'"}, limit=10),
        ])
        unread.sort(key=lambda m: m.get("importance") != "high")  # stable: keeps newest first
        return {
            "unread_in_inbox": folder.get("unreadItemCount"),
            f"unread_last_{hours}h": len(unread),
            "top_senders": [f"{n} ({c})" for n, c in Counter(map(_sender, unread)).most_common(5)],
            "unread": [summarize(m) for m in unread[:clamp(limit, hi=50)]],
            "flagged": [summarize(m) for m in flagged],
        }

    @t.read
    async def my_day(ctx: Context, date: str = "") -> dict:
        """Briefing for one day (default: today): meetings with times and join links,
        invitations not answered yet, free time between meetings, and unread/flagged mail
        counts. Start here for 'what's my day like?'."""
        g = graph_from(ctx)
        tz = await g.timezone()
        if date:
            day_start, day_end = range_or_default(date, date, tz)
        else:
            day_start = now_local(tz).replace(hour=0, minute=0, second=0)
            day_end = day_start + dt.timedelta(days=1)
        events, folder, flagged = await gather_limited([
            list_events_between(ctx, day_start.isoformat(), day_end.isoformat(), limit=100),
            g.get(g.mb("/mailFolders/inbox"), {"$select": "unreadItemCount"}),
            g.get_list(g.mb("/mailFolders/inbox/messages"), {
                "$select": "id", "$filter": "flag/flagStatus eq 'flagged'"}, limit=100),
        ])
        events = [e for e in events if not e.get("isCancelled")]
        timed = [e for e in events if not e.get("isAllDay")]
        busy = []
        for e in timed:
            if e.get("showAs") == "free":
                continue
            s, en = parse_graph_dt(e["start"]["dateTime"]), parse_graph_dt(e["end"]["dateTime"])
            busy.append((s, en))
        wh = DEFAULT_WORKING_HOURS
        free = free_slots(busy, max(day_start, now_local(tz)) if date == "" else day_start,
                          day_end, wh, dt.timedelta(minutes=30), 10)
        return {
            "date": day_start.date().isoformat(), "timezone": tz,
            "meetings": events,
            "needs_response": [{"id": e["id"], "subject": e.get("subject"),
                                "start": e.get("start")} for e in events
                               if e.get("myResponse") == "notResponded"],
            "free_30min_plus": free,
            "unread_in_inbox": folder.get("unreadItemCount"),
            "flagged": len(flagged),
        }

    @t.read
    async def find_free_time(
        ctx: Context, attendees: list[str], duration_minutes: int = 30, start: str = "",
        end: str = "", tentative_is_busy: bool = True, limit: int = 10,
    ) -> dict:
        """Find times when you and the attendees are all free, within your working hours.
        start/end: local time of the mailbox (default: from now, the next 7 days). Returns
        free windows of at least duration_minutes; people whose calendar can't be read are
        listed under `unknown`."""
        g = graph_from(ctx)
        tz = await g.timezone()
        s, e = range_or_default(start, end, tz)
        if not start:
            now = now_local(tz)
            s = now.replace(minute=0, second=0) + dt.timedelta(
                minutes=15 * -(-now.minute // 15))  # round up to the next quarter hour
        others = [r["emailAddress"]["address"] for r in recipients(attendees)][:19]
        me = await _mine(ctx)
        r = await g.post(g.mb("/calendar/getSchedule"), {
            "schedules": [me, *others], "startTime": graph_dt(s, tz), "endTime": graph_dt(e, tz),
            "availabilityViewInterval": 15}, headers={"Prefer": f'outlook.timezone="{tz}"'})
        schedules = r.get("value", [])
        if not schedules:
            raise GraphError("getSchedule returned no calendars.")
        statuses = {"busy", "oof"} | ({"tentative"} if tentative_is_busy else set())
        busy, unknown = [], []
        for sch in schedules:
            if sch.get("error"):
                unknown.append(sch.get("scheduleId"))
                continue
            for i in sch.get("scheduleItems") or []:
                if i.get("status") in statuses:
                    busy.append((parse_graph_dt(i["start"]["dateTime"]),
                                 parse_graph_dt(i["end"]["dateTime"])))
        wh = schedules[0].get("workingHours") or {}
        wh_tz = (wh.get("timeZone") or {}).get("name")
        if not wh.get("startTime") or (wh_tz and wh_tz != tz):
            wh = DEFAULT_WORKING_HOURS  # can't safely convert another zone's hours
        slots = free_slots(busy, s, e, wh, dt.timedelta(minutes=clamp(duration_minutes, 5, 1440)),
                           clamp(limit, hi=50))
        return {"timezone": tz, "working_hours": f"{wh['startTime'][:5]}-{wh['endTime'][:5]} "
                f"{','.join(d[:3] for d in wh.get('daysOfWeek', []))}",
                "slots": slots, "unknown": unknown}
