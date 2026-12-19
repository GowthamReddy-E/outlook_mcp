"""Access tokens for Microsoft Graph via MSAL.

Three modes, picked from the settings:
- delegated (default): you sign in once with `outlook-mcp login` (device code or browser); MSAL
  keeps a refresh token in OUTLOOK_TOKEN_CACHE (mode 0600) and the server renews tokens silently.
- app-only: OUTLOOK_CLIENT_SECRET set; client-credentials flow for the mailbox in OUTLOOK_USER.
- static: OUTLOOK_ACCESS_TOKEN set; used as-is (testing / tokens minted elsewhere).
"""

from __future__ import annotations

import asyncio
import os
import sys
import threading
from pathlib import Path
from typing import Any

from mcp.server.mcpserver.exceptions import ToolError

from outlook_mcp.config import Settings

APP_ONLY_SCOPES = ["https://graph.microsoft.com/.default"]


class AuthError(ToolError):
    """Sign-in problem; the message tells the user what to run or fix."""


class _FileCache:
    """MSAL token cache persisted to a 0600 JSON file."""

    def __init__(self, path: Path) -> None:
        import msal

        self.path = path
        self.cache = msal.SerializableTokenCache()
        if path.is_file():
            self.cache.deserialize(path.read_text(encoding="utf-8"))

    def save(self) -> None:
        if not self.cache.has_state_changed:
            return
        self.path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
        fd = os.open(self.path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(self.cache.serialize())
        self.cache.has_state_changed = False

    def clear(self) -> bool:
        existed = self.path.exists()
        self.path.unlink(missing_ok=True)
        return existed


class TokenProvider:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings
        self._lock = threading.Lock()
        self._app: Any = None
        self._cache: _FileCache | None = None

    @property
    def mode(self) -> str:
        s = self._settings
        if s.access_token and s.access_token.get_secret_value():
            return "static"
        return "app-only" if s.app_only else "delegated"

    @property
    def authority(self) -> str:
        return f"{self._settings.authority_host.rstrip('/')}/{self._settings.tenant_id}"

    def _get_app(self) -> Any:
        import msal  # imported lazily: not needed with a static token

        if self._app is None:
            s = self._settings
            # MSAL talks to login.microsoftonline.com via `requests`, which ignores the OS trust
            # store: use it too, so sign-in works behind TLS-inspecting company proxies.
            verify: bool | str = str(s.ca_bundle) if s.ca_bundle else s.verify_ssl
            if verify is True:
                import truststore

                truststore.inject_into_ssl()
            if s.app_only:
                self._app = msal.ConfidentialClientApplication(
                    s.client_id, client_credential=s.client_secret.get_secret_value(),
                    authority=self.authority, verify=verify,
                )
            else:
                self._cache = _FileCache(Path(s.token_cache).expanduser())
                self._app = msal.PublicClientApplication(
                    s.client_id, authority=self.authority, token_cache=self._cache.cache,
                    verify=verify,
                )
        return self._app

    def _save(self) -> None:
        if self._cache is not None:
            self._cache.save()

    # ---- used by the server --------------------------------------------------------------------

    async def get_token(self) -> str:
        s = self._settings
        if self.mode == "static":
            return s.access_token.get_secret_value()
        return await asyncio.to_thread(self._get_token_sync)

    def _get_token_sync(self) -> str:
        with self._lock:
            app = self._get_app()
            if self.mode == "app-only":
                result = app.acquire_token_for_client(scopes=APP_ONLY_SCOPES)
            else:
                accounts = app.get_accounts()
                result = app.acquire_token_silent(self._settings.scopes, account=accounts[0]) \
                    if accounts else None
                self._save()
                if not result:
                    raise AuthError(
                        "Not signed in to Outlook"
                        + (" with the scopes this mode needs (read-only is off, so sending/"
                           "changing needs Mail.Send etc.)" if accounts else "")
                        + ". Ask the user to run `outlook-mcp login` in a terminal (same "
                        "OUTLOOK_* settings as the MCP server), then retry."
                    )
            if "access_token" not in result:
                raise AuthError(
                    f"Microsoft sign-in failed: {result.get('error')}: "
                    f"{(result.get('error_description') or '')[:300]}"
                )
            return result["access_token"]

    # ---- used by the CLI -----------------------------------------------------------------------

    def login(self, use_browser: bool = False) -> dict:
        """Interactive sign-in (device code by default). Returns the ID-token claims."""
        if self.mode != "delegated":
            raise AuthError(f"No sign-in needed in {self.mode} mode.")
        app = self._get_app()
        scopes = self._settings.scopes
        if use_browser:
            result = app.acquire_token_interactive(scopes=scopes, prompt="select_account")
        else:
            flow = app.initiate_device_flow(scopes=scopes)
            if "user_code" not in flow:
                raise AuthError(f"Could not start device sign-in: {flow.get('error_description')}")
            print(flow["message"], file=sys.stderr, flush=True)
            result = app.acquire_token_by_device_flow(flow)
        if "access_token" not in result:
            raise AuthError(f"Sign-in failed: {result.get('error')}: "
                            f"{result.get('error_description')}")
        self._save()
        return result.get("id_token_claims") or {}

    def logout(self) -> bool:
        if self.mode != "delegated":
            return False
        self._get_app()
        assert self._cache is not None
        self._app = None
        return self._cache.clear()

    def signed_in_account(self) -> str | None:
        if self.mode != "delegated":
            return None
        accounts = self._get_app().get_accounts()
        return accounts[0].get("username") if accounts else None
