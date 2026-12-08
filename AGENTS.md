# Microsoft Tool development notes

`src/DESIGN.md` is the source of truth: change it first, then the code in `src/microsoft_tool/`, then `skills/xv-microsoft/SKILL.md` (what an agent needs to use the command) and the user docs (`README.md`, `INSTALL.md`, `HOW_IT_WORKS.md`), which follow the spec where they disagree. A purely internal change (refactor, bug fix) may be code-only.

## Commands

```bash
make dev               # uv sync into .venv/, with dev tools
make lint              # ruff fix + format, ty
make test              # unit tests, offline
make test-integration  # against Graph with a signed-in account; targets in integration.json
make publish           # mirror to the public repo; Shayan runs this, never the agent
```

`bin/microsoft-tool` runs the CLI straight from this folder. Credentials and tokens live only in `$XDG_STATE_HOME/microsoft-tool/` (default `~/.local/state/microsoft-tool/`); never add them to the repository or print token values.

## Limits

Do not widen what the tool can do without Shayan asking: no sending or changing mail, no new scopes, no Teams chat. The limits are in [src/DESIGN.md](src/DESIGN.md#limits), and `tests/test_cli.py` checks them.

## Conventions

- Imports at module level. Exception: tests that monkeypatch may import inside the test.
- A `_` prefix is file-private: never imported by another module.
- Public functions at the top, private helpers at the bottom after a `# ── Private ──` comment.
- `__main__.py` only parses arguments, calls the service modules and prints; behavior lives in the modules, which other code imports directly.
- Tests use pytest's `tmp_path`, never real state: `conftest.py` points `MICROSOFT_TOOL_STATE_DIR` at a temp folder.
- Each user-visible change bumps the version in `pyproject.toml` and adds a concise entry at the top of `CHANGELOG.md` (a test checks they match).
- New work starts as a plan in `plans/NN-slug.md`, numbered after the last one in `plans/` or `plans/archive/`. Once done, it gets a short status line at the top and moves to `plans/archive/`, which search and `md-viewer` checks skip. Live files never link into `archive/`.

## Safe to publish

This folder is mirrored to the public repo `shayanhoshyari/microsoft-agent-tool` by `make publish`, without `plans/`; xiaoverse is the source of truth. Keep everything else safe to publish, including the skill and tests: no organization's app IDs, tenant IDs, tenant hosts, site names, people's addresses or internal processes, and no personal paths. Use the placeholder tenant `contoso` in examples and tests. Integration tests take their organization-specific targets from `integration.json` in the state folder.
