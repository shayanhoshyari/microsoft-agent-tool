"""Pytest configuration: unit tests get a throwaway config; integration tests need a real sign-in."""

import json

import pytest

from microsoft_tool import auth, sharepoint


@pytest.fixture(autouse=True)
def _isolated_config(
    request: pytest.FixtureRequest, tmp_path_factory: pytest.TempPathFactory, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Point unit tests at a temp config folder holding a placeholder app, so they never touch real state."""
    sharepoint._my_drive_id.cache_clear()
    if request.node.get_closest_marker("integration"):
        return
    monkeypatch.setenv("MICROSOFT_TOOL_STATE_DIR", str(tmp_path_factory.mktemp("config")))
    auth.configure("00000000-0000-0000-0000-000000000000", "contoso.onmicrosoft.com")


@pytest.hookimpl(trylast=True)
def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    """Check auth before running integration tests. Error out if not set up."""
    if not any(item.get_closest_marker("integration") for item in items):
        return
    state_file = auth.config_dir() / "state.json"
    if not state_file.exists() or not json.loads(state_file.read_text()).get("access_token"):
        pytest.exit(
            f"Integration tests need a signed-in account ({state_file}).\n"
            "Run `microsoft-tool configure ...` and `microsoft-tool auth`, then retry.",
            returncode=1,
        )
