# Description

`microsoft-tool` reads Microsoft 365 data from the command line.

# Boundaries

- `DESIGN.md` specifies behavior.
- `src/microsoft_tool/` contains the implementation.
- `skills/xv-microsoft/SKILL.md` explains how to use the command.
- `README.md`, `INSTALL.md` and `HOW_IT_WORKS.md` are for human readers.

# Guidelines

Update `DESIGN.md` first when the contract changes. A purely internal refactor or
bug fix may be code-only.

## Commands

```bash
make dev               # uv sync into .venv/, with dev tools
make lint              # Check lint, formatting and types without editing files.
make test              # unit tests, offline
make test-integration  # against Graph with a signed-in account; targets in integration.json
make publish           # mirror to the public repo; Shayan runs this, never the agent
```

`bin/microsoft-tool` runs the CLI straight from this folder. Credentials and tokens live only in `$XDG_STATE_HOME/microsoft-tool/` (default `~/.local/state/microsoft-tool/`); never add them to the repository or print token values.

## Limits

Do not widen what the tool can do without Shayan asking: no sending or changing mail, no new scopes, no Teams chat. The limits are in [DESIGN.md](DESIGN.md#limits), and `tests/test_cli.py` checks them.

## Conventions

- Imports at module level. Exception: tests that monkeypatch may import inside the test.
- A `_` prefix is file-private: never imported by another module.
- Public functions at the top, private helpers at the bottom after a `# ── Private ──` comment.
- `__main__.py` only parses arguments, calls the service modules and prints; behavior lives in the modules, which other code imports directly.
- Tests use pytest's `tmp_path`, never real state: `conftest.py` points `MICROSOFT_TOOL_STATE_DIR` at a temp folder.
- Each user-visible change bumps the version in `pyproject.toml` and adds a concise entry at the top of `CHANGELOG.md` (a test checks they match).

## Safe to publish

This folder is mirrored to the public repo `shayanhoshyari/microsoft-agent-tool` by `make publish`, without `plans/`; xiaoverse is the source of truth. Keep everything else safe to publish, including the skill and tests: no organization's app IDs, tenant IDs, tenant hosts, site names, people's addresses or internal processes, and no personal paths. Use the placeholder tenant `contoso` in examples and tests. Integration tests take their organization-specific targets from `integration.json` in the state folder.
