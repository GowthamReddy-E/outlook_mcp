import pytest


@pytest.fixture(autouse=True)
def _isolated_state(tmp_path, monkeypatch):
    """Never touch the developer's real ~/.outlook-mcp (audit log, token cache) or .env."""
    for k in list(__import__("os").environ):
        if k.startswith("OUTLOOK_"):
            monkeypatch.delenv(k)
    path = tmp_path / "audit.jsonl"
    monkeypatch.setenv("OUTLOOK_AUDIT_LOG", str(path))
    monkeypatch.setenv("OUTLOOK_TOKEN_CACHE", str(tmp_path / "token_cache.json"))
    return path
