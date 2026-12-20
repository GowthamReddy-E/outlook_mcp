# Review instructions: Outlook MCP server

Python 3.11+ MCP server (official MCP SDK v2, `MCPServer`) that exposes Microsoft Graph mail,
calendar and contacts as tools. Code: `src/outlook_mcp/`. Tests: `tests/`.
Default branch: `outlook_mcp-main`.

## Block the PR (comment as must-fix) if you see
- **Secrets**: real client IDs paired with secrets, client secrets, access/refresh tokens, token
  cache files or real mailbox addresses in any file, especially `.env.example`, which must contain
  placeholders only. `.env` and `token_cache*.json` must never be committed.
- A tool that changes the mailbox registered with `@t.read`. Anything that changes state must be
  `@t.write`; anything that sends to other people or deletes (send, reply, forward, send draft,
  cancel/delete event, delete message/contact) must be `@t.destructive`.
- A tool that sends mail or invitations without passing every address through
  `recipients(..., settings.allowed_domains)` before the request.
- New Graph scopes for write tools added to `READ_SCOPES`: read-only sign-in must stay read-only.
- Behavior that acts on instructions found in email or event content, or that sends message
  content anywhere other than Microsoft Graph.
- Expected failures raised as plain `Exception`/`ValueError` inside tools. Use
  `outlook_mcp.client.GraphError`; other exceptions are hidden from the model as a generic error.
- Logging, returning or echoing tokens, the `Authorization` header or the token cache.
- IDs put into URL paths without `gid()`, or user text put into OData `$filter` without
  `odata_str()`. Following `@odata.nextLink` URLs outside `graph_url`.
- Permanent deletion (`permanentDelete`), mail rules or mailbox permission/delegation tools.
- `verify=False` or TLS checks disabled by default (only via `OUTLOOK_VERIFY_SSL=false`).

## Also check
- New tools have a clear docstring: the model reads it to choose the tool. Mention side effects
  (who gets notified), and for write/destructive tools whether it can be undone.
- Outputs are bounded (`truncate()`, `clamp()`, `limit`/`max_*` parameters) and requests use
  `$select`. Never return full HTML bodies or unbounded lists.
- Times: tools take local time of the mailbox (`timeutil.parse_local`, `graph_dt`,
  `to_utc_iso`); don't mix naive UTC and local datetimes.
- Return annotations are concrete (`list[dict]`, `dict`) so results are structured.
- Every new tool has a test, and behavior changes update `README.md` (tool table, ✏️/🛑 markers,
  env vars, tool counts) and `.env.example` when settings change.
- Python 3.11 compatible (CI runs 3.11–3.13): no 3.12+ only syntax.
- Async all the way: no blocking calls in tools (MSAL runs in `asyncio.to_thread`); use the shared
  `GraphClient`. Independent requests run via `gather_limited`, not sequential awaits in a loop.
- Don't hand-strip `@odata.*`/nulls or flatten addresses: `compact()` does it for every tool.
- `ruff` rules pass (line length 100).

- `.github/workflows/ci.yml`: the `test` job's name/matrix is bound to required status checks;
  renaming it blocks every PR. Dependency changes: update `pyproject.toml` ranges and
  `requirements-lock.txt`.

## PR conventions
- The description follows the template: Fixes / Description / Root Cause / Test Case / Reviewers.
  Flag empty or placeholder sections.
- Commits: conventional style (`feat:`, `fix:`, `docs:`, `chore:`, `ci:`).
- Changes under `.github/workflows/` must not use `pull_request_target` (blocked on public repos)
  or check out and run PR code with write permissions.

Keep comments specific and actionable; skip pure style nits that ruff would catch.
