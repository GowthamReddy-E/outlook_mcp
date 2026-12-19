"""Calendar: calendars, events, free/busy, creating and answering meetings."""

from __future__ import annotations

from typing import Literal

from mcp.server.mcpserver import Context

from outlook_mcp.client import GraphError
from outlook_mcp.timeutil import graph_dt, parse_local, range_or_default, to_utc_iso
from outlook_mcp.tools._common import Registrar, clamp, gid, graph_from, recipients, truncate

EVENT_FIELDS = ("id,subject,start,end,isAllDay,location,organizer,showAs,isCancelled,"
                "isOnlineMeeting,onlineMeeting,responseStatus,seriesMasterId,type,"
                "bodyPreview,importance,sensitivity")
FULL_EVENT_FIELDS = EVENT_FIELDS + ",attendees,body,webLink,categories,recurrence"


def summarize_event(e: dict) -> dict:
    out = dict(e)
    loc = out.pop("location", None) or {}
    if loc.get("displayName"):
        out["location"] = loc["displayName"]
    om = out.pop("onlineMeeting", None) or {}
    if om.get("joinUrl"):
        out["joinUrl"] = om["joinUrl"]
    rs = out.pop("responseStatus", None) or {}
    if rs.get("response") and rs["response"] != "none":
        out["myResponse"] = rs["response"]
    for k, default in (("showAs", "busy"), ("importance", "normal"), ("sensitivity", "normal"),
                       ("type", "singleInstance")):
        if out.get(k) == default:
            out.pop(k)
    for k in ("isAllDay", "isCancelled", "isOnlineMeeting"):
        if out.get(k) is False:
            out.pop(k)
    if out.get("bodyPreview"):
        out["bodyPreview"] = truncate(out["bodyPreview"], 200)
    return out


def summarize_attendees(attendees: list) -> list[dict]:
    out = []
    for a in attendees or []:
        email = a.get("emailAddress") or {}
        name = email.get("name") or ""
        addr = email.get("address") or ""
        item = {"who": f"{name} <{addr}>" if name and addr and name != addr else addr or name,
                "type": a.get("type")}
        resp = (a.get("status") or {}).get("response")
        if resp and resp != "none":
            item["response"] = resp
        out.append(item)
    return out


async def list_events_between(ctx: Context, start: str, end: str, calendar_id: str = "",
                              limit: int = 50) -> list[dict]:
    """calendarView between two local times (expands recurring meetings into occurrences)."""
    g = graph_from(ctx)
    tz = await g.timezone()
    s, e = range_or_default(start, end, tz)
    base = f"/calendars/{gid(calendar_id, 'calendar_id')}" if calendar_id else "/calendar"
    events = await g.get_list(
        g.mb(f"{base}/calendarView"),
        {"startDateTime": to_utc_iso(s, tz), "endDateTime": to_utc_iso(e, tz),
         "$select": EVENT_FIELDS, "$orderby": "start/dateTime"},
        limit=clamp(limit, hi=200),
    )
    return [summarize_event(x) for x in events]


def event_times(start: str, end: str, tz: str, all_day: bool) -> tuple[dict, dict]:
    s = parse_local(start, tz)
    e = parse_local(end, tz, end_of_day=all_day and len(end.strip()) == 10) if end else None
    if e is None:
        raise GraphError("end is required")
    if e <= s:
        raise GraphError("end must be after start")
    if all_day and (s.time() != s.time().min or e.time() != e.time().min):
        raise GraphError("All-day events need dates (YYYY-MM-DD) for start and end.")
    return graph_dt(s, tz), graph_dt(e, tz)


def register(t: Registrar) -> None:
    @t.read
    async def list_calendars(ctx: Context) -> list[dict]:
        """Calendars you can see (yours and shared ones), with their IDs."""
        g = graph_from(ctx)
        return await g.get_list(g.mb("/calendars"),
                                {"$select": "id,name,isDefaultCalendar,canEdit,owner"}, limit=100)

    @t.read
    async def list_events(ctx: Context, start: str = "", end: str = "", calendar_id: str = "",
                          limit: int = 50) -> list[dict]:
        """Events between start and end (local time of the mailbox; ISO dates or datetimes;
        a date-only end is inclusive). Default: today and the next 6 days. Recurring
        meetings appear as individual occurrences."""
        return await list_events_between(ctx, start, end, calendar_id, limit)

    @t.read
    async def search_events(ctx: Context, query: str, start: str = "", end: str = "",
                            limit: int = 25) -> list[dict]:
        """Find events whose subject, location or organizer contains `query` (case-insensitive)
        in a date range (default: today and the next 6 days; at most 62 days)."""
        q = query.strip().lower()
        if not q:
            raise GraphError("query must not be empty")
        events = await list_events_between(ctx, start, end, limit=200)
        hits = [e for e in events if q in " ".join(
            str(e.get(k) or "") for k in ("subject", "location", "organizer")).lower()]
        return hits[:clamp(limit)]

    @t.read
    async def get_event(ctx: Context, event_id: str, max_body_chars: int = 4000) -> dict:
        """One event with attendees and their responses, description, join link, recurrence."""
        g = graph_from(ctx)
        e = await g.get(g.mb(f"/events/{gid(event_id, 'event_id')}"),
                        {"$select": FULL_EVENT_FIELDS})
        body = (e.pop("body", None) or {}).get("content") or ""
        attendees = e.pop("attendees", None)
        out = summarize_event(e)
        out.pop("bodyPreview", None)
        out["body"] = truncate(body.strip(), clamp(max_body_chars, 200, 50_000))
        out["attendees"] = summarize_attendees(attendees)
        return out

    @t.read
    async def get_schedule(ctx: Context, emails: list[str], start: str = "", end: str = "",
                           interval_minutes: int = 30) -> list[dict]:
        """Free/busy of people (colleagues or rooms) between start and end (default: today
        and the next 6 days). availabilityView has one digit per interval:
        0 free, 1 tentative, 2 busy, 3 out of office, 4 working elsewhere."""
        g = graph_from(ctx)
        tz = await g.timezone()
        s, e = range_or_default(start, end, tz)
        addrs = [r["emailAddress"]["address"] for r in recipients(emails)][:20]
        r = await g.post(g.mb("/calendar/getSchedule"), {
            "schedules": addrs, "startTime": graph_dt(s, tz), "endTime": graph_dt(e, tz),
            "availabilityViewInterval": clamp(interval_minutes, 5, 1440)},
            headers={"Prefer": f'outlook.timezone="{tz}"'})
        out = []
        for sch in r.get("value", []):
            out.append({
                "email": sch.get("scheduleId"),
                "availabilityView": sch.get("availabilityView"),
                "busy": [{"start": i.get("start"), "end": i.get("end"), "status": i.get("status"),
                          "subject": i.get("subject")} for i in sch.get("scheduleItems") or []
                         if i.get("status") != "free"],
                "error": (sch.get("error") or {}).get("message"),
            })
        return out

    # ---- write -----------------------------------------------------------------------------

    @t.write
    async def create_event(
        ctx: Context, subject: str, start: str, end: str, attendees: list[str] | None = None,
        optional_attendees: list[str] | None = None, location: str = "", body: str = "",
        online_meeting: bool = False, all_day: bool = False, calendar_id: str = "",
        show_as: Literal["free", "tentative", "busy", "oof", "workingElsewhere"] = "busy",
        reminder_minutes: int = 15,
    ) -> dict:
        """Create an event in your calendar (local time of the mailbox; ISO 8601 such as
        2026-01-31T14:00). With attendees, Outlook sends them invitations: confirm with the
        user first. online_meeting=true adds a Teams link (work/school accounts)."""
        g = graph_from(ctx)
        tz = await g.timezone()
        s, e = event_times(start, end, tz, all_day)
        d = g.settings.allowed_domains
        people = ([{**r, "type": "required"} for r in recipients(attendees, d)]
                  + [{**r, "type": "optional"} for r in recipients(optional_attendees, d)])
        ev: dict = {"subject": subject, "start": s, "end": e, "isAllDay": all_day,
                    "showAs": show_as, "attendees": people,
                    "isReminderOn": reminder_minutes >= 0,
                    "reminderMinutesBeforeStart": max(reminder_minutes, 0)}
        if location:
            ev["location"] = {"displayName": location}
        if body:
            ev["body"] = {"contentType": "Text", "content": body}
        if online_meeting:
            ev["isOnlineMeeting"] = True
            ev["onlineMeetingProvider"] = "teamsForBusiness"
        base = f"/calendars/{gid(calendar_id, 'calendar_id')}" if calendar_id else "/calendar"
        r = await g.post(g.mb(f"{base}/events"), ev)
        out = summarize_event(r)
        out["webLink"] = r.get("webLink")
        out["invited"] = len(people)
        return out

    @t.write
    async def update_event(
        ctx: Context, event_id: str, subject: str | None = None, start: str | None = None,
        end: str | None = None, location: str | None = None, body: str | None = None,
        add_attendees: list[str] | None = None,
        show_as: Literal["free", "tentative", "busy", "oof", "workingElsewhere"] | None = None,
    ) -> dict:
        """Change an event you organize. Only the given fields change; start and end must be
        given together. Attendees get an update. add_attendees invites more people."""
        g = graph_from(ctx)
        tz = await g.timezone()
        eid = gid(event_id, "event_id")
        patch: dict = {}
        if subject is not None:
            patch["subject"] = subject
        if (start is None) != (end is None):
            raise GraphError("Give both start and end to move an event.")
        if start is not None and end is not None:
            cur = await g.get(g.mb(f"/events/{eid}"), {"$select": "isAllDay"})
            patch["start"], patch["end"] = event_times(start, end, tz, bool(cur.get("isAllDay")))
        if location is not None:
            patch["location"] = {"displayName": location}
        if body is not None:
            patch["body"] = {"contentType": "Text", "content": body}
        if show_as is not None:
            patch["showAs"] = show_as
        if add_attendees:
            cur = await g.get(g.mb(f"/events/{eid}"), {"$select": "attendees"})
            existing = cur.get("attendees") or []
            known = {(a.get("emailAddress") or {}).get("address", "").lower() for a in existing}
            new = [{**r, "type": "required"}
                   for r in recipients(add_attendees, g.settings.allowed_domains)
                   if r["emailAddress"]["address"].lower() not in known]
            patch["attendees"] = existing + new
        if not patch:
            raise GraphError("Nothing to change.")
        r = await g.patch(g.mb(f"/events/{eid}"), patch)
        return summarize_event(r)

    @t.write
    async def respond_to_event(ctx: Context, event_id: str,
                               response: Literal["accept", "tentativelyAccept", "decline"],
                               comment: str = "", send_response: bool = True) -> dict:
        """Accept, tentatively accept or decline a meeting invitation."""
        g = graph_from(ctx)
        await g.post(g.mb(f"/events/{gid(event_id, 'event_id')}/{response}"),
                     {"comment": comment, "sendResponse": send_response})
        return {"id": event_id, "response": response, "sent": send_response}

    @t.destructive
    async def cancel_event(ctx: Context, event_id: str, comment: str = "") -> dict:
        """Cancel a meeting you organize: attendees get a cancellation and it is removed."""
        g = graph_from(ctx)
        await g.post(g.mb(f"/events/{gid(event_id, 'event_id')}/cancel"), {"comment": comment})
        return {"id": event_id, "status": "cancelled"}

    @t.destructive
    async def delete_event(ctx: Context, event_id: str) -> dict:
        """Delete an event from your calendar. For meetings you organize, prefer cancel_event
        (which notifies attendees)."""
        g = graph_from(ctx)
        await g.delete(g.mb(f"/events/{gid(event_id, 'event_id')}"))
        return {"id": event_id, "status": "deleted"}
