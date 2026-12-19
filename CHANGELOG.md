# Changelog

## 0.1.0 (2026-12-20)

First release.

- 38 tools over Microsoft Graph (19 read-only): mail (list, search, read, threads, attachments,
  drafts, send, reply, forward, organize), calendar (events, search, free/busy, create, update,
  respond, cancel), contacts and people search, mailbox settings and out-of-office.
- One-call insights: `inbox_summary`, `my_day`, `find_free_time`.
- Prompts: `triage_inbox`, `daily_briefing`, `draft_reply`.
- Sign-in with MSAL (`outlook-mcp login`, device code or browser), persistent 0600 token cache;
  app-only mode with a client secret.
- Read-only by default, with read-only sign-in scopes; optional allowed-recipient-domain guard;
  audit log of every write/destructive call.
