"""Entry point: `outlook-mcp` (serve over stdio), `outlook-mcp login|logout|status`."""

from __future__ import annotations

import argparse
import sys

from pydantic import ValidationError

from outlook_mcp import __version__


def _settings():
    from outlook_mcp.config import get_settings

    try:
        return get_settings()
    except ValidationError as e:
        msgs = "; ".join(err["msg"].removeprefix("Value error, ") for err in e.errors())
        sys.exit(f"outlook-mcp: configuration error: {msgs}")


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(prog="outlook-mcp", description="Outlook MCP server")
    p.add_argument("--version", action="version", version=f"outlook-mcp {__version__}")
    sub = p.add_subparsers(dest="cmd")
    sub.add_parser("serve", help="run the MCP server over stdio (default)")
    login = sub.add_parser("login", help="sign in to Microsoft 365 (stores a token cache)")
    login.add_argument("--browser", action="store_true",
                       help="sign in in a browser window instead of with a device code "
                            "(needs redirect URI http://localhost in the app registration)")
    sub.add_parser("logout", help="delete the stored tokens")
    sub.add_parser("status", help="show who is signed in and the scopes used")
    args = p.parse_args(argv)

    if args.cmd in (None, "serve"):
        from outlook_mcp.server import create_server

        create_server(_settings()).run()  # stdio transport by default
        return

    from outlook_mcp.auth import AuthError, TokenProvider

    settings = _settings()
    tokens = TokenProvider(settings)
    try:
        if args.cmd == "login":
            claims = tokens.login(use_browser=args.browser)
            who = claims.get("preferred_username") or claims.get("name") or "unknown user"
            mode = "read-only" if settings.read_only else "read and write"
            print(f"Signed in as {who} ({mode} scopes). Tokens: {settings.token_cache}")
        elif args.cmd == "logout":
            print("Signed out." if tokens.logout() else "No stored sign-in.")
        elif args.cmd == "status":
            who = tokens.signed_in_account() if tokens.mode == "delegated" else None
            print(f"auth mode: {tokens.mode}\nmailbox: {settings.mailbox_path}\n"
                  f"read_only: {settings.read_only}\nscopes: {' '.join(settings.scopes)}\n"
                  f"signed in: {who or ('n/a' if tokens.mode != 'delegated' else 'no')}")
    except AuthError as e:
        sys.exit(f"outlook-mcp: {e}")


if __name__ == "__main__":
    main()
