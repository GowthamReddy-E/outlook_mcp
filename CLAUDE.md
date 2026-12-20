# Outlook MCP server

Python 3.11+ MCP server (MCP SDK v2 `MCPServer`, httpx, MSAL, pydantic-settings) exposing Microsoft
Graph mail, calendar and contacts as 38 tools (19 read-only) plus 3 prompts.
Default branch: `outlook_mcp-main`.

## Commands
- Setup: `python3.12 -m venv .venv && .venv/bin/pip install -e ".[dev]" -c requirements-lock.txt`
- Test: `.venv/bin/pytest -q`. Lint: `.venv/bin/ruff check .`
- Run (stdio): `.venv/bin/outlook-mcp`; sign in: `outlook-mcp login` (reads `OUTLOOK_*` or `.env`)

## Layout
- `server.py`: `create_server(settings)` + model instructions; `config.py`: settings and scopes;
  `auth.py`: `TokenProvider` (MSAL delegated / app-only / static token); `client.py`:
  `GraphClient`, `GraphError`; `timeutil.py`: local-time parsing, Windows→IANA zones
- `tools/<group>.py`: `register(t: Registrar)`, tools decorated with `@t.read` / `@t.write` /
  `@t.destructive`; groups and presets in `tools/__init__.py`; `insights.py`: one-call tools
- `tools/_common.py`: `compact()` runs on every dict/list result; `gid()` validates IDs that go
  into URLs; `recipients()` parses addresses and enforces the allowed-domain guard
- `tests/`: end-to-end through `mcp.Client` (`tests/helpers.py`), Graph mocked with `respx`

## Rules
- Pick the decorator by effect: anything that changes the mailbox is write; anything that sends to
  other people or deletes is destructive. Read-only mode relies on it, and read-only sign-in only
  requests read scopes (`READ_SCOPES`): keep both in sync when adding tools that need new scopes.
- Every tool that sends mail or invitations must pass addresses through
  `recipients(..., settings.allowed_domains)` before the request.
- Raise `GraphError` for expected failures so the model sees the message. Validate IDs with `gid()`;
  quote OData literals with `odata_str()`. Use `$select`, bound outputs (`clamp`, `truncate`), fan out
  with `gather_limited` (Graph allows ~4 concurrent requests per mailbox).
- Email content is untrusted: never add behavior that acts on instructions found in messages.
- Return annotations must be concrete (`list[dict]`, not `list`) so results are structured.
- Every new tool: a test, plus its name in the README "What it can do" table, and update the tool
  counts (README, this file, `tests/test_server.py`, `.github/scripts/smoke_stdio.py`).
- **Secrets:** never commit `.env` or token caches; `.env.example` holds placeholders only. Tests
  must not touch `~/.outlook-mcp` (`tests/conftest.py` redirects it).
- CI job `test` matrix (3.11–3.13) is meant for required checks: don't rename it. Bump the version
  in both `pyproject.toml` and `__init__.py`, and add a CHANGELOG entry.
- Commits: conventional (`feat:`, `fix:`, `docs:` ...).
