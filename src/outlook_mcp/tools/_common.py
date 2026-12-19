"""Shared helpers for tool modules."""

from __future__ import annotations

import asyncio
import functools
import re
import time
from collections.abc import Awaitable, Callable, Iterable
from typing import Any, TypeVar
from urllib.parse import quote

from mcp.server.mcpserver import Context, MCPServer
from mcp_types import ToolAnnotations

from outlook_mcp.audit import AuditLog
from outlook_mcp.client import GraphClient, GraphError

MAX_BODY_CHARS = 8_000
MAX_LIST = 100
MAX_PARALLEL_REQUESTS = 6

_READ = ToolAnnotations(read_only_hint=True, open_world_hint=True)
_WRITE = ToolAnnotations(read_only_hint=False, destructive_hint=False, open_world_hint=True)
_DESTRUCTIVE = ToolAnnotations(read_only_hint=False, destructive_hint=True, open_world_hint=True)

T = TypeVar("T")

_ID_RX = re.compile(r"^[A-Za-z0-9\-_=+/.]{1,512}$")
_ADDR_RX = re.compile(r"^\s*(?:\"?([^\"<]*?)\"?\s*<)?([^\s<>@,;]+@[^\s<>@,;]+\.[^\s<>@,;]+)>?\s*$")


def graph_from(ctx: Context) -> GraphClient:
    """The shared GraphClient from the server lifespan context."""
    return ctx.request_context.lifespan_context.graph


def gid(value: str, what: str = "id") -> str:
    """Validate a Graph ID (messages, events, folders...) and escape it for a URL path."""
    if not value or not _ID_RX.match(value):
        raise GraphError(f"Invalid {what}: {value[:80]!r}. Use an ID returned by a list/search tool.")
    return quote(value, safe="")


def clamp(n: int, lo: int = 1, hi: int = MAX_LIST) -> int:
    return max(lo, min(int(n), hi))


def truncate(text: str, max_chars: int = MAX_BODY_CHARS) -> str:
    if len(text) <= max_chars:
        return text
    return text[:max_chars] + f"\n...[truncated {len(text) - max_chars} chars]..."


def odata_str(value: str) -> str:
    """Quote a value for an OData $filter string literal."""
    return "'" + value.replace("'", "''") + "'"


# ---- recipients -------------------------------------------------------------------------------

def parse_address(value: str) -> dict:
    """'a@b.com' or 'Ann Lee <a@b.com>' -> Graph recipient."""
    m = _ADDR_RX.match(value or "")
    if not m:
        raise GraphError(f"Invalid email address: {value[:100]!r}")
    addr: dict[str, str] = {"address": m.group(2)}
    if m.group(1):
        addr["name"] = m.group(1).strip()
    return {"emailAddress": addr}


def recipients(values: list[str] | str | None, allowed_domains: list[str] | None = None) -> list[dict]:
    if not values:
        return []
    if isinstance(values, str):
        values = [v for v in re.split(r"[;,]", values) if v.strip()]
    out = [parse_address(v) for v in values]
    if allowed_domains:
        blocked = [r["emailAddress"]["address"] for r in out
                   if r["emailAddress"]["address"].rsplit("@", 1)[1].lower() not in allowed_domains]
        if blocked:
            raise GraphError(
                f"Recipients outside OUTLOOK_ALLOWED_RECIPIENT_DOMAINS "
                f"({', '.join(allowed_domains)}): {', '.join(blocked)}. Nothing was sent."
            )
    return out


# ---- compact output ---------------------------------------------------------------------------

def _fmt_address(v: dict) -> str:
    name, addr = v.get("name") or "", v.get("address") or ""
    if name and addr and name.lower() != addr.lower():
        return f"{name} <{addr}>"
    return addr or name


def compact(value: Any) -> Any:
    """Shrink Graph data before it reaches the model (fewer tokens, same information):
    drop @odata.* keys and empty values; {"emailAddress": {...}} -> "Name <addr>";
    {"dateTime", "timeZone"} -> "2026-01-31T09:30:00 Europe/Berlin"; body -> its text (bounded).
    """
    if isinstance(value, dict):
        if set(value) <= {"emailAddress", "@odata.type"} and isinstance(value.get("emailAddress"),
                                                                       dict):
            return _fmt_address(value["emailAddress"])
        if "dateTime" in value and "timeZone" in value and len(value) == 2:
            return f"{(value['dateTime'] or '')[:19]} {value['timeZone']}".strip()
        if set(value) == {"contentType", "content"}:
            return truncate((value.get("content") or "").strip())
        out: dict[str, Any] = {}
        for k, v in value.items():
            if k.startswith("@odata") or k.endswith("@odata.navigationLink"):
                continue
            v = compact(v)
            if v is None or v == "" or v == {} or v == []:
                continue
            out[k] = v
        return out
    if isinstance(value, list):
        items = (compact(v) for v in value)
        return [v for v in items if v is not None and v != {}]
    return value


def _compacting(fn: Callable[..., Awaitable[Any]]) -> Callable[..., Awaitable[Any]]:
    @functools.wraps(fn)
    async def wrapper(*args: Any, **kwargs: Any) -> Any:
        result = await fn(*args, **kwargs)
        return compact(result) if isinstance(result, (dict, list)) else result

    return wrapper


def _audited(fn: Callable[..., Awaitable[Any]], audit: AuditLog) -> Callable[..., Awaitable[Any]]:
    """Record every call (arguments, outcome, duration) of a tool that changes the mailbox."""
    @functools.wraps(fn)
    async def wrapper(*args: Any, **kwargs: Any) -> Any:
        call_args = {k: v for k, v in kwargs.items() if not isinstance(v, Context)}
        start = time.monotonic()
        try:
            result = await fn(*args, **kwargs)
        except Exception as e:
            audit.record(fn.__name__, call_args, outcome="error", error=str(e),
                         duration_ms=round((time.monotonic() - start) * 1000))
            raise
        audit.record(fn.__name__, call_args, outcome="ok",
                     duration_ms=round((time.monotonic() - start) * 1000))
        return result

    return wrapper


async def gather_limited(
    coros: Iterable[Awaitable[T]], limit: int = MAX_PARALLEL_REQUESTS, return_exceptions: bool = False
) -> list[T | BaseException]:
    """Like asyncio.gather (results in input order) with at most `limit` requests in flight,
    to stay under Graph's per-mailbox concurrency limit."""
    sem = asyncio.Semaphore(limit)

    async def run(c: Awaitable[T]) -> T:
        async with sem:
            return await c

    return await asyncio.gather(*(run(c) for c in coros), return_exceptions=return_exceptions)


# ---- registration -----------------------------------------------------------------------------

class Registrar:
    """Registers tools with the right annotations and compact output; skips write tools in
    read-only mode; audits every write/destructive call."""

    def __init__(self, mcp: MCPServer, read_only: bool, audit: AuditLog | None = None) -> None:
        self._mcp = mcp
        self._read_only = read_only
        self._audit = audit

    def _add(self, fn: Callable[..., Any], annotations: ToolAnnotations,
             audited: bool = False) -> Callable[..., Any]:
        wrapped = _audited(fn, self._audit) if audited and self._audit else fn
        self._mcp.tool(annotations=annotations)(_compacting(wrapped))
        return fn

    def read(self, fn: Callable[..., Any]) -> Callable[..., Any]:
        return self._add(fn, _READ)

    def write(self, fn: Callable[..., Any]) -> Callable[..., Any]:
        return fn if self._read_only else self._add(fn, _WRITE, audited=True)

    def destructive(self, fn: Callable[..., Any]) -> Callable[..., Any]:
        return fn if self._read_only else self._add(fn, _DESTRUCTIVE, audited=True)
