"""Time handling. Graph reports mailbox time zones as Windows names ("India Standard Time") or
IANA names ("Europe/Berlin"); tools accept dates in the mailbox's local time."""

from __future__ import annotations

import datetime as dt
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from outlook_mcp.client import GraphError

# Most common Windows zone names (CLDR windowsZones, territory 001).
WINDOWS_TO_IANA = {
    "UTC": "UTC", "Coordinated Universal Time": "UTC", "GMT Standard Time": "Europe/London",
    "Greenwich Standard Time": "Atlantic/Reykjavik", "W. Europe Standard Time": "Europe/Berlin",
    "Central Europe Standard Time": "Europe/Budapest", "Romance Standard Time": "Europe/Paris",
    "Central European Standard Time": "Europe/Warsaw", "E. Europe Standard Time": "Europe/Chisinau",
    "FLE Standard Time": "Europe/Kiev", "GTB Standard Time": "Europe/Bucharest",
    "Russian Standard Time": "Europe/Moscow", "Turkey Standard Time": "Europe/Istanbul",
    "Israel Standard Time": "Asia/Jerusalem", "South Africa Standard Time": "Africa/Johannesburg",
    "Egypt Standard Time": "Africa/Cairo", "Arabian Standard Time": "Asia/Dubai",
    "Arab Standard Time": "Asia/Riyadh", "Pakistan Standard Time": "Asia/Karachi",
    "India Standard Time": "Asia/Kolkata", "Sri Lanka Standard Time": "Asia/Colombo",
    "Nepal Standard Time": "Asia/Kathmandu", "Bangladesh Standard Time": "Asia/Dhaka",
    "SE Asia Standard Time": "Asia/Bangkok", "Singapore Standard Time": "Asia/Singapore",
    "China Standard Time": "Asia/Shanghai", "Taipei Standard Time": "Asia/Taipei",
    "Tokyo Standard Time": "Asia/Tokyo", "Korea Standard Time": "Asia/Seoul",
    "W. Australia Standard Time": "Australia/Perth", "AUS Eastern Standard Time": "Australia/Sydney",
    "E. Australia Standard Time": "Australia/Brisbane", "Cen. Australia Standard Time":
    "Australia/Adelaide", "New Zealand Standard Time": "Pacific/Auckland",
    "Hawaiian Standard Time": "Pacific/Honolulu", "Alaskan Standard Time": "America/Anchorage",
    "Pacific Standard Time": "America/Los_Angeles", "US Mountain Standard Time": "America/Phoenix",
    "Mountain Standard Time": "America/Denver", "Central Standard Time": "America/Chicago",
    "Eastern Standard Time": "America/New_York", "Atlantic Standard Time": "America/Halifax",
    "Canada Central Standard Time": "America/Regina", "Mexico Standard Time": "America/Mexico_City",
    "Central Standard Time (Mexico)": "America/Mexico_City", "SA Pacific Standard Time":
    "America/Bogota", "E. South America Standard Time": "America/Sao_Paulo",
    "Argentina Standard Time": "America/Buenos_Aires", "Pacific SA Standard Time":
    "America/Santiago", "Morocco Standard Time": "Africa/Casablanca",
    "W. Central Africa Standard Time": "Africa/Lagos", "E. Africa Standard Time": "Africa/Nairobi",
}


def zone(name: str) -> dt.tzinfo:
    """tzinfo for an IANA or Windows zone name; unknown names fall back to this machine's zone."""
    for candidate in (name, WINDOWS_TO_IANA.get(name)):
        if candidate:
            try:
                return ZoneInfo(candidate)
            except (ZoneInfoNotFoundError, ValueError):
                pass
    return dt.datetime.now().astimezone().tzinfo or dt.UTC


def now_local(tz_name: str) -> dt.datetime:
    """Current time in the mailbox's zone, as a naive datetime (Graph's dateTime style)."""
    return dt.datetime.now(zone(tz_name)).replace(tzinfo=None, microsecond=0)


def parse_local(value: str, tz_name: str, *, end_of_day: bool = False) -> dt.datetime:
    """ISO date or datetime -> naive local datetime. 'YYYY-MM-DD' means midnight (or the next
    midnight with end_of_day). Values with an offset ('Z', '+05:30') are converted."""
    v = (value or "").strip()
    try:
        if len(v) == 10:
            d = dt.datetime.fromisoformat(v)
            return d + dt.timedelta(days=1) if end_of_day else d
        parsed = dt.datetime.fromisoformat(v)
    except ValueError as e:
        raise GraphError(f"Invalid date/time {value!r}: use ISO 8601, e.g. 2026-01-31 or "
                         "2026-01-31T14:30") from e
    if parsed.tzinfo is not None:
        parsed = parsed.astimezone(zone(tz_name)).replace(tzinfo=None)
    return parsed.replace(microsecond=0)


def to_utc_iso(local: dt.datetime, tz_name: str) -> str:
    """Naive local datetime -> '2026-01-31T08:00:00Z' (for calendarView bounds)."""
    aware = local.replace(tzinfo=zone(tz_name))
    return aware.astimezone(dt.UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def graph_dt(local: dt.datetime, tz_name: str) -> dict:
    """Naive local datetime -> Graph dateTimeTimeZone."""
    return {"dateTime": local.strftime("%Y-%m-%dT%H:%M:%S"), "timeZone": tz_name}


def range_or_default(start: str, end: str, tz_name: str, days: int = 7
                     ) -> tuple[dt.datetime, dt.datetime]:
    """Local [start, end): defaults to today 00:00 .. +days. Date-only `end` is inclusive."""
    s = parse_local(start, tz_name) if start else now_local(tz_name).replace(hour=0, minute=0,
                                                                              second=0)
    e = parse_local(end, tz_name, end_of_day=True) if end else s + dt.timedelta(days=days)
    if e <= s:
        raise GraphError(f"End ({e}) must be after start ({s}).")
    if e - s > dt.timedelta(days=62):
        raise GraphError("Date range too large: at most 62 days per call.")
    return s, e


def parse_graph_dt(value: str) -> dt.datetime:
    """Graph '2026-01-31T09:30:00.0000000' -> naive datetime."""
    return dt.datetime.fromisoformat(value[:19])
