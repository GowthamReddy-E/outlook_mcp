"""Thin async wrapper around Microsoft Graph (mail, calendar, contacts)."""

from __future__ import annotations

import asyncio
import ssl
from typing import Any

import httpx
import truststore
from mcp.server.mcpserver.exceptions import ToolError

from outlook_mcp.auth import TokenProvider
from outlook_mcp.config import Settings

MAX_RETRIES = 3
MAX_RETRY_WAIT = 30.0


class GraphError(ToolError):
    """Raised when Graph returns an error or cannot be reached.

    Subclasses the SDK's ToolError so the message (with its hints) reaches the model.
    """

    def __init__(self, message: str, *, status: int | None = None, code: str = "") -> None:
        super().__init__(message)
        self.status = status
        self.code = code


def build_ssl_verify(settings: Settings) -> ssl.SSLContext | bool:
    """OS trust store (default, so company proxies' CAs work), plus an optional CA bundle, or off."""
    if not settings.verify_ssl:
        return False
    ctx = truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    if settings.ca_bundle:
        ctx.load_verify_locations(cafile=str(settings.ca_bundle))
    return ctx


class GraphClient:
    def __init__(self, settings: Settings, tokens: TokenProvider | None = None) -> None:
        self.settings = settings
        self.base_url = settings.graph_url.rstrip("/")
        self.mailbox = settings.mailbox_path
        self._tokens = tokens or TokenProvider(settings)
        self._timezone: str | None = settings.timezone or None
        self._client = httpx.AsyncClient(
            base_url=self.base_url, verify=build_ssl_verify(settings), timeout=settings.timeout,
        )

    async def close(self) -> None:
        await self._client.aclose()

    def mb(self, path: str) -> str:
        """Path inside the mailbox: mb('/messages') -> '/me/messages'."""
        return self.mailbox + path

    async def _request(self, method: str, path: str, *, headers: dict | None = None,
                       **kwargs: Any) -> httpx.Response:
        url = path  # relative to graph_url, or an absolute @odata.nextLink
        if url.startswith("https://") and not url.startswith(self.base_url + "/"):
            raise GraphError(f"Refusing to follow a link outside {self.base_url}: {url[:100]}")
        token = await self._tokens.get_token()
        hdrs = {"Authorization": f"Bearer {token}", **(headers or {})}
        for attempt in range(MAX_RETRIES + 1):
            try:
                resp = await self._client.request(method, url, headers=hdrs, **kwargs)
            except httpx.ConnectError as e:
                raise GraphError(f"Cannot reach {self.base_url} ({e}). Check the network/proxy; "
                                 "for TLS errors see OUTLOOK_CA_BUNDLE.") from e
            except httpx.TimeoutException as e:
                raise GraphError(f"Timed out talking to Microsoft Graph ({e})") from e
            if resp.status_code in (429, 503, 504) and attempt < MAX_RETRIES:
                try:
                    wait = float(resp.headers.get("Retry-After", 2 ** attempt))
                except ValueError:
                    wait = 2.0 ** attempt
                await asyncio.sleep(min(wait, MAX_RETRY_WAIT))
                continue
            break
        if resp.status_code >= 400:
            code, msg = "", resp.text[:300]
            try:
                err = resp.json().get("error", {})
                code, msg = err.get("code", ""), err.get("message", msg)
            except ValueError:
                pass
            hint = {
                401: " (token rejected: run `outlook-mcp login` again)",
                403: " (missing permission: the app registration or sign-in lacks the scope "
                     "for this; with read-only off, sign in again to grant write scopes)",
                404: " (not found: check the ID; IDs come from list/search tools)",
                429: " (throttled by Microsoft Graph; try again shortly)",
            }.get(resp.status_code, "")
            raise GraphError(f"{method} {path.split('?')[0]} failed: {resp.status_code} {code}: "
                             f"{msg}{hint}", status=resp.status_code, code=code)
        return resp

    async def get(self, path: str, params: dict | None = None, *, text_body: bool = True,
                  headers: dict | None = None) -> Any:
        hdrs = dict(headers or {})
        prefer = []
        if text_body:
            prefer.append('outlook.body-content-type="text"')
        prefer.append(f'outlook.timezone="{await self.timezone()}"')
        hdrs["Prefer"] = ", ".join(prefer)
        resp = await self._request("GET", path, params=params, headers=hdrs)
        return resp.json() if resp.content else {}

    async def get_list(self, path: str, params: dict | None = None, *, limit: int = 25,
                       headers: dict | None = None, text_body: bool = True) -> list[dict]:
        """GET a collection, following @odata.nextLink until `limit` items."""
        params = dict(params or {})
        params.setdefault("$top", min(limit, 100))
        items: list[dict] = []
        data = await self.get(path, params, headers=headers, text_body=text_body)
        while True:
            items.extend(data.get("value", []))
            nxt = data.get("@odata.nextLink")
            if len(items) >= limit or not nxt:
                return items[:limit]
            data = await self.get(nxt, headers=headers, text_body=text_body)

    async def post(self, path: str, json: Any = None, *, headers: dict | None = None) -> Any:
        resp = await self._request("POST", path, json=json if json is not None else {},
                                   headers=headers)
        return resp.json() if resp.content else {}

    async def patch(self, path: str, json: Any) -> Any:
        resp = await self._request("PATCH", path, json=json)
        return resp.json() if resp.content else {}

    async def delete(self, path: str) -> None:
        await self._request("DELETE", path)

    async def timezone(self) -> str:
        """Time zone used for event times: OUTLOOK_TIMEZONE, else the mailbox setting, else UTC."""
        if self._timezone is None:
            self._timezone = "UTC"  # set first: the lookup below goes through get() too
            try:
                resp = await self._request("GET", self.mb("/mailboxSettings/timeZone"))
                self._timezone = resp.json().get("value") or "UTC"
            except (GraphError, ValueError):
                pass
        return self._timezone
