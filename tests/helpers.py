import json

from mcp import Client

from outlook_mcp.config import Settings
from outlook_mcp.server import create_server

G = "https://graph.microsoft.com/v1.0"
TZ = "India Standard Time"


def settings(**kw) -> Settings:
    kw.setdefault("read_only", False)
    kw.setdefault("timezone", TZ)
    return Settings(_env_file=None, access_token="t", **kw)


def server(**kw):
    return create_server(settings(**kw))


async def call(name: str, args: dict | None = None, **kw):
    async with Client(server(**kw)) as c:
        r = await c.call_tool(name, args or {})
    if r.is_error:
        raise AssertionError(r.content[0].text)
    sc = r.structured_content
    if sc is not None:
        return sc.get("result", sc) if set(sc) == {"result"} else sc
    return json.loads(r.content[0].text) if r.content[0].text[:1] in "[{" else r.content[0].text


async def call_error(name: str, args: dict | None = None, **kw) -> str:
    async with Client(server(**kw)) as c:
        r = await c.call_tool(name, args or {})
    assert r.is_error, r.content
    return r.content[0].text


async def tool_names(**kw) -> set[str]:
    async with Client(server(**kw)) as c:
        return {t.name for t in (await c.list_tools()).tools}


def addr(address: str, name: str = "") -> dict:
    return {"emailAddress": {"address": address, "name": name or address}}
