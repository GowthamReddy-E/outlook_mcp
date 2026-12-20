---
applyTo: "tests/**"
---
# Test rules

- Never call real Microsoft Graph or login.microsoftonline.com: mock HTTP with `respx`
  (`@respx.mock`) against `G` from `tests/helpers.py`; use a static token (`access_token="t"`).
- Test tools end to end through the MCP client: `call(...)`, `call_error(...)`, `tool_names(...)`
  and `server(...)` in `tests/helpers.py` use `mcp.Client` against `create_server(Settings(...))`.
- Build settings with `Settings(_env_file=None, ...)` so a developer's local `.env` can't leak in.
  `tests/conftest.py` clears `OUTLOOK_*` and redirects the audit log and token cache to tmp.
- For write tools, assert the exact request (path, query params, JSON body), not just that it
  succeeded. For sending tools, also test that the allowed-domain guard blocks before any request.
  For errors, assert `is_error` and that the helpful message reaches the client.
- Times: set a fixed `timezone` (helpers use `India Standard Time`) and assert UTC conversion.
- No real names, addresses, tenant IDs or message content from real mailboxes in fixtures.
