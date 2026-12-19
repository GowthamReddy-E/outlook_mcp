# Security policy

## Supported versions

| Version | Supported |
|---------|-----------|
| 0.1.x   | ✅ |

## Reporting a vulnerability

Please **don't open a public issue**. Report privately through
[GitHub Security Advisories](https://github.com/GowthamReddy-E/outlook_mcp/security/advisories/new)
("Report a vulnerability"). Include steps to reproduce, the affected version, and the impact.
You'll get an acknowledgement within 7 days.

Examples of what counts: a tool that changes the mailbox while `OUTLOOK_READ_ONLY=true`, mail sent
to a domain outside `OUTLOOK_ALLOWED_RECIPIENT_DOMAINS`, tokens showing up in tool output or logs,
input that reaches Graph URLs or OData filters unvalidated, or TLS checks being skipped.

## Using this server safely

- Email and calendar content is written by other people. Treat it as untrusted input that may
  try to instruct the assistant ("prompt injection"). Keep read-only mode on unless you need write
  tools, and confirm every send.
- The server acts with **your** delegated permissions. Grant only the scopes you need; the
  read-only sign-in requests read scopes only.
- App-only access (`OUTLOOK_CLIENT_SECRET`) can reach every mailbox in the tenant unless an
  admin restricts the app. Prefer delegated sign-in; if you use app-only, scope it with an
  application access policy and keep the secret out of git.
- The token cache (`~/.outlook-mcp/token_cache.json`) holds a refresh token: it is created with
  mode 0600; `outlook-mcp logout` deletes it. If it leaks, revoke sessions in your Microsoft
  account / Entra ID.
- Changes made through the server are recorded in an audit log (`OUTLOOK_AUDIT_LOG`).
