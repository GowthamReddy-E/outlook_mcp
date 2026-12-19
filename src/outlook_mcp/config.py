"""Configuration loaded from environment variables (or a .env file)."""

from __future__ import annotations

import re
from functools import lru_cache
from pathlib import Path

from pydantic import SecretStr, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

# Delegated Microsoft Graph permissions requested at sign-in. Read-only mode asks only for the
# read scopes, so a read-only token cannot send or change anything even if a tool tried to.
READ_SCOPES = ["User.Read", "Mail.Read", "Calendars.Read", "Contacts.Read", "People.Read",
               "MailboxSettings.Read"]
WRITE_SCOPES = ["User.Read", "Mail.ReadWrite", "Mail.Send", "Calendars.ReadWrite",
                "Contacts.ReadWrite", "People.Read", "MailboxSettings.ReadWrite"]

_DOMAIN_RX = re.compile(r"^[a-z0-9.-]+\.[a-z]{2,}$")


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_prefix="OUTLOOK_", env_file=".env", extra="ignore")

    # Microsoft Entra ID (Azure AD) app registration. See README "Register an app".
    client_id: str | None = None
    tenant_id: str = "common"  # "common", "organizations", "consumers" or your tenant ID/domain
    # Set a client secret for app-only access (daemon / automation) instead of signing in as a
    # user. App-only access needs OUTLOOK_USER (whose mailbox to use) and admin-consented
    # *application* permissions.
    client_secret: SecretStr | None = None
    # Mailbox to act on: empty = the signed-in user (/me). With app-only access: a UPN or ID.
    user: str | None = None
    # Advanced/testing: a ready-made Graph access token (skips MSAL entirely).
    access_token: SecretStr | None = None
    # Where MSAL keeps the signed-in user's tokens (file mode 0600).
    token_cache: str = "~/.outlook-mcp/token_cache.json"

    graph_url: str = "https://graph.microsoft.com/v1.0"
    authority_host: str = "https://login.microsoftonline.com"
    timeout: float = 30.0
    verify_ssl: bool = True
    ca_bundle: Path | None = None

    # Read-only is the default: email can't be unsent. Set false to load the tools that send
    # mail, change events, etc. (and sign in again so the token gets the write scopes).
    read_only: bool = True
    # Comma-separated tool groups and/or presets (empty = all). Groups: insights, mail,
    # calendar, contacts, system. Presets: all.
    toolsets: str = ""
    # Optional guard for tools that send mail or invitations: comma-separated domains that
    # recipients must belong to, e.g. "contoso.com,contoso.co.uk". Empty = no restriction.
    allowed_recipient_domains: str = ""
    # Time zone for event times, e.g. "Europe/Berlin" or "India Standard Time". Empty = the
    # mailbox's own setting (falls back to UTC).
    timezone: str = ""
    # Audit log (JSON lines) of every tool call that changes the mailbox; "off" disables the file.
    audit_log: str = "~/.outlook-mcp/audit.jsonl"

    @model_validator(mode="after")
    def _check(self) -> Settings:
        has_token = bool(self.access_token and self.access_token.get_secret_value())
        if not has_token and not self.client_id:
            raise ValueError(
                "Set OUTLOOK_CLIENT_ID (your Entra ID app registration; see README) "
                "or OUTLOOK_ACCESS_TOKEN."
            )
        if self.app_only and not self.user:
            raise ValueError("App-only access (OUTLOOK_CLIENT_SECRET) needs OUTLOOK_USER, "
                             "the mailbox to use (e.g. someone@contoso.com).")
        if self.app_only and self.tenant_id in ("common", "organizations", "consumers"):
            raise ValueError("App-only access needs OUTLOOK_TENANT_ID set to your tenant ID "
                             "or domain, not 'common'.")
        from outlook_mcp.tools import PRESETS, TOOLSETS  # local import: avoid import cycle

        unknown = set(self.toolset_list) - set(TOOLSETS)
        if unknown:
            raise ValueError(
                f"Unknown OUTLOOK_TOOLSETS {sorted(unknown)}; groups: {', '.join(TOOLSETS)}; "
                f"presets: {', '.join(PRESETS)}"
            )
        bad = [d for d in self.allowed_domains if not _DOMAIN_RX.match(d)]
        if bad:
            raise ValueError(f"Invalid OUTLOOK_ALLOWED_RECIPIENT_DOMAINS entries: {bad}")
        if self.ca_bundle is not None and not self.ca_bundle.is_file():
            raise ValueError(f"OUTLOOK_CA_BUNDLE file not found: {self.ca_bundle}")
        return self

    @property
    def app_only(self) -> bool:
        return bool(self.client_secret and self.client_secret.get_secret_value())

    @property
    def scopes(self) -> list[str]:
        return READ_SCOPES if self.read_only else WRITE_SCOPES

    @property
    def mailbox_path(self) -> str:
        """URL prefix of the mailbox: '/me' or '/users/<id>'."""
        from urllib.parse import quote

        return f"/users/{quote(self.user, safe='@.')}" if self.user else "/me"

    @property
    def allowed_domains(self) -> list[str]:
        return [d.strip().lower().lstrip("@") for d in self.allowed_recipient_domains.split(",")
                if d.strip()]

    @property
    def toolset_list(self) -> list[str]:
        """Selected tool groups with presets expanded (empty list = all groups)."""
        from outlook_mcp.tools import expand_toolsets  # local import: avoid import cycle

        return expand_toolsets([x.strip().lower() for x in self.toolsets.split(",") if x.strip()])


@lru_cache
def get_settings() -> Settings:
    return Settings()
