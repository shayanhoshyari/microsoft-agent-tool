"""Tests for CHANGELOG.md: the top entry matches the package version."""

import re
import tomllib
from pathlib import Path

ROOT = Path(__file__).parent.parent


def test_top_entry_matches_version() -> None:
    version = tomllib.loads((ROOT / "pyproject.toml").read_text())["project"]["version"]
    match = re.search(r"^## v(\S+) ", (ROOT / "CHANGELOG.md").read_text(), re.MULTILINE)
    assert match, "CHANGELOG.md has no '## vX.Y (date)' entry"
    assert match.group(1) == version, f"CHANGELOG top entry v{match.group(1)} != pyproject version {version}"
