# Microsoft Tool — development Makefile. uv is required for all targets.
# Use bin/microsoft-tool to run the CLI; ./install puts it on PATH.

UV := $(shell command -v uv 2>/dev/null)

.PHONY: dev test test-integration lint publish _check_uv

dev: _check_uv
	$(UV) sync

test: _check_uv
	$(UV) run pytest -v

test-integration: _check_uv
	$(UV) run pytest -v -m integration

lint: _check_uv
	$(UV) run --locked ruff check .
	$(UV) run --locked ruff format --check .
	$(UV) run --locked ty check src/ scripts/install.py

# ── Private ───────────────────────────────────────────────────────────────

publish: _check_uv
	$(UV) run --script scripts/publish.py

_check_uv:
ifndef UV
	$(error uv not found. Install it: https://docs.astral.sh/uv/getting-started/installation/)
endif
