# Contributing

1. Fork and branch from `outlook_mcp-main`.
2. `python3.12 -m venv .venv && .venv/bin/pip install -e ".[dev]" -c requirements-lock.txt`
3. Make your change with a test (`tests/`, Graph mocked with `respx`); see the rules in
   [CLAUDE.md](CLAUDE.md) (decorators by effect, scopes, recipient guard, README table).
4. `.venv/bin/pytest -q && .venv/bin/ruff check .`
5. Open a PR using the template. Conventional commit messages (`feat:`, `fix:`, `docs:` ...).
