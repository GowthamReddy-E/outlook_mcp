import json
import sys

import pytest
from pydantic import ValidationError

from outlook_mcp.audit import AuditLog
from outlook_mcp.auth import AuthError, TokenProvider
from outlook_mcp.config import READ_SCOPES, WRITE_SCOPES, Settings
from outlook_mcp.tools._common import compact, recipients


def S(**kw):
    return Settings(_env_file=None, **kw)


def test_needs_client_id_or_token():
    with pytest.raises(ValidationError, match="OUTLOOK_CLIENT_ID"):
        S()
    assert S(client_id="abc").tenant_id == "common"


def test_app_only_needs_user_and_tenant():
    with pytest.raises(ValidationError, match="OUTLOOK_USER"):
        S(client_id="a", client_secret="s", tenant_id="contoso.com")
    with pytest.raises(ValidationError, match="not 'common'"):
        S(client_id="a", client_secret="s", user="bot@contoso.com")
    s = S(client_id="a", client_secret="s", user="bot@contoso.com", tenant_id="contoso.com")
    assert s.app_only and s.mailbox_path == "/users/bot@contoso.com"


def test_scopes_follow_read_only():
    assert S(client_id="a").scopes == READ_SCOPES
    assert "Mail.Send" not in READ_SCOPES and "Mail.Send" in WRITE_SCOPES
    assert S(client_id="a", read_only=False).scopes == WRITE_SCOPES


def test_toolsets_and_domains_are_validated():
    with pytest.raises(ValidationError, match="Unknown OUTLOOK_TOOLSETS"):
        S(client_id="a", toolsets="mail,teams")
    with pytest.raises(ValidationError, match="ALLOWED_RECIPIENT_DOMAINS"):
        S(client_id="a", allowed_recipient_domains="contoso")
    assert S(client_id="a", allowed_recipient_domains=" @Contoso.com, x.org").allowed_domains == [
        "contoso.com", "x.org"]
    assert S(client_id="a", toolsets="assistant").toolset_list == [
        "insights", "mail", "calendar", "contacts"]


async def test_not_signed_in_tells_the_user_what_to_run(tmp_path):
    tp = TokenProvider(S(client_id="00000000-0000-0000-0000-000000000000",
                         token_cache=str(tmp_path / "c.json")))
    tp._app = type("App", (), {"get_accounts": lambda self: []})()
    tp._cache = None
    with pytest.raises(AuthError, match="outlook-mcp login"):
        await tp.get_token()


async def test_static_token():
    assert await TokenProvider(S(access_token="tok")).get_token() == "tok"


def test_compact():
    assert compact({"@odata.etag": "x", "from": {"emailAddress": {"name": "A", "address": "a@x"}},
                    "to": [{"emailAddress": {"name": "b@x", "address": "b@x"}}], "cc": [],
                    "start": {"dateTime": "2026-01-31T09:00:00.0000000", "timeZone": "UTC"},
                    "body": {"contentType": "text", "content": " hi "}, "n": None}) == {
        "from": "A <a@x>", "to": ["b@x"], "start": "2026-01-31T09:00:00 UTC", "body": "hi"}


def test_recipients_parsing():
    assert recipients("a@x.com; Ann Lee <ann@y.org>") == [
        {"emailAddress": {"address": "a@x.com"}},
        {"emailAddress": {"address": "ann@y.org", "name": "Ann Lee"}}]
    with pytest.raises(AuthError.__mro__[1], match="Invalid email"):
        recipients(["not-an-address"])


def test_audit_redacts_and_hashes_long_bodies(tmp_path):
    log = AuditLog(str(tmp_path / "a.jsonl"), "/me", None)
    log.record("send_email", {"body": "x" * 600, "token": "secret", "to": ["a@x.com"]},
               outcome="ok", duration_ms=1)
    entry = json.loads((tmp_path / "a.jsonl").read_text())
    assert entry["args"]["token"] == "***" and entry["args"]["body"].startswith("<600 chars")
    if sys.platform != "win32":  # Windows has no POSIX file modes
        assert (tmp_path / "a.jsonl").stat().st_mode & 0o777 == 0o600
