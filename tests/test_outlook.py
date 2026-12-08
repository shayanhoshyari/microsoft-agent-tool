"""Unit tests for outlook.py — input validation, and attachments against a mocked Graph."""

import tempfile
from pathlib import Path

import pytest

from microsoft_tool import outlook
from microsoft_tool.outlook import create_event, update_event


class TestCategories:
    def test_update_rejects_unknown_category(self) -> None:
        with pytest.raises(ValueError, match="Magenta"):
            update_event("evt", categories=["Red", "Magenta"])

    def test_create_rejects_long_form_name(self) -> None:
        with pytest.raises(ValueError, match="Red category"):
            create_event("s", "2026-12-25T10:00:00", "2026-12-25T10:30:00", categories=["Red category"])


# ── Attachments (mocked Graph) ────────────────────────────────────────────

_FILE = "#microsoft.graph.fileAttachment"


class _Response:
    def __init__(self, payload: dict | None = None, content: bytes = b"") -> None:
        self._payload = payload or {}
        self.content = content

    def json(self) -> dict:
        return self._payload

    def raise_for_status(self) -> None:
        pass


def _attachment(att_id: str, name: str, kind: str = _FILE, content_type: str = "application/pdf") -> dict:
    return {"@odata.type": kind, "id": att_id, "name": name, "size": 3, "contentType": content_type, "isInline": False}


@pytest.fixture
def graph(monkeypatch: pytest.MonkeyPatch) -> dict:
    """Fake Graph: a message `msg1` with attachments and their bytes; records requested paths."""
    state: dict = {
        "message": {"id": "msg1", "subject": "Scan", "hasAttachments": True},
        "attachments": [_attachment("a1", "scan.pdf"), _attachment("a2", "logo.png", content_type="image/png")],
        "content": {"a1": b"PDF", "a2": b"PNG"},
        "calls": [],
    }

    def fake_get(path: str, *, beta: bool = False, params: dict | None = None) -> _Response:
        state["calls"].append((path, params))
        if path == "/me/messages/msg1":
            return _Response(state["message"])
        if path == "/me/messages/msg1/attachments":
            return _Response({"value": state["attachments"]})
        prefix = "/me/messages/msg1/attachments/"
        if path.startswith(prefix) and path.endswith("/$value"):
            return _Response(content=state["content"][path[len(prefix) : -len("/$value")]])
        raise AssertionError(f"unexpected Graph path {path}")

    monkeypatch.setattr(outlook, "graph_get", fake_get)
    return state


class TestReadEmailAttachments:
    def test_lists_attachments_without_content(self, graph: dict) -> None:
        result = outlook.read_email("msg1")
        assert result["attachments"] == [
            {"name": "scan.pdf", "size": 3, "contentType": "application/pdf", "isInline": False},
            {"name": "logo.png", "size": 3, "contentType": "image/png", "isInline": False},
        ]
        assert graph["calls"][1] == (
            "/me/messages/msg1/attachments",
            {"$select": "id,name,size,contentType,isInline"},
        )

    def test_no_attachment_call_without_attachments(self, graph: dict) -> None:
        graph["message"]["hasAttachments"] = False
        result = outlook.read_email("msg1")
        assert "attachments" not in result
        assert len(graph["calls"]) == 1


class TestDownloadAttachment:
    def test_selects_by_name_into_default_cache(
        self, graph: dict, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
        result = outlook.download_attachment("msg1", "logo.png")
        expected = tmp_path / "microsoft-tool" / "outlook" / "msg1" / "logo.png"
        assert result == {"path": str(expected), "size": 3, "content_type": "image/png"}
        assert expected.read_bytes() == b"PNG"
        assert expected.stat().st_mode & 0o777 == 0o600
        assert graph["calls"][-1][0] == "/me/messages/msg1/attachments/a2/$value"

    def test_default_cache_overwrites(self, graph: dict, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
        outlook.download_attachment("msg1", "scan.pdf")
        graph["content"]["a1"] = b"NEW"
        result = outlook.download_attachment("msg1", "scan.pdf")
        assert Path(result["path"]).read_bytes() == b"NEW"

    def test_not_found_lists_names(self, graph: dict, tmp_path: Path) -> None:
        with pytest.raises(ValueError, match="No attachment named 'missing.pdf'.*'scan.pdf', 'logo.png'"):
            outlook.download_attachment("msg1", "missing.pdf", path=str(tmp_path))

    def test_ambiguous_name_fails(self, graph: dict, tmp_path: Path) -> None:
        graph["attachments"].append(_attachment("a3", "scan.pdf"))
        with pytest.raises(ValueError, match="2 attachments are named 'scan.pdf'"):
            outlook.download_attachment("msg1", "scan.pdf", path=str(tmp_path))
        assert list(tmp_path.iterdir()) == []

    @pytest.mark.parametrize(
        ("kind", "message"),
        [
            ("#microsoft.graph.itemAttachment", "attached email or event"),
            ("#microsoft.graph.referenceAttachment", "link to a cloud file"),
        ],
    )
    def test_non_file_attachment_fails(self, graph: dict, tmp_path: Path, kind: str, message: str) -> None:
        graph["attachments"].append(_attachment("a3", "Fwd: hello", kind=kind))
        with pytest.raises(ValueError, match=message):
            outlook.download_attachment("msg1", "Fwd: hello", path=str(tmp_path))
        assert not any(path.endswith("/$value") for path, _ in graph["calls"])

    def test_explicit_directory(self, graph: dict, tmp_path: Path) -> None:
        result = outlook.download_attachment("msg1", "scan.pdf", path=str(tmp_path))
        assert result["path"] == str(tmp_path / "scan.pdf")
        assert (tmp_path / "scan.pdf").read_bytes() == b"PDF"

    def test_trailing_slash_creates_directory(self, graph: dict, tmp_path: Path) -> None:
        result = outlook.download_attachment("msg1", "scan.pdf", path=f"{tmp_path}/new/dir/")
        assert result["path"] == str(tmp_path / "new" / "dir" / "scan.pdf")
        assert (tmp_path / "new").stat().st_mode & 0o777 == 0o700

    def test_explicit_file_path(self, graph: dict, tmp_path: Path) -> None:
        target = tmp_path / "renamed.pdf"
        result = outlook.download_attachment("msg1", "scan.pdf", path=str(target))
        assert result["path"] == str(target)
        assert target.read_bytes() == b"PDF"

    def test_relative_path_rejected(self, graph: dict) -> None:
        with pytest.raises(ValueError, match="absolute"):
            outlook.download_attachment("msg1", "scan.pdf", path="downloads/scan.pdf")

    def test_refuses_overwrite(self, graph: dict, tmp_path: Path) -> None:
        existing = tmp_path / "scan.pdf"
        existing.write_bytes(b"OLD")
        with pytest.raises(ValueError, match="already exists"):
            outlook.download_attachment("msg1", "scan.pdf", path=str(tmp_path))
        assert existing.read_bytes() == b"OLD"
        assert not any(path.endswith("/$value") for path, _ in graph["calls"])

    def test_overwrite_true_replaces(self, graph: dict, tmp_path: Path) -> None:
        existing = tmp_path / "scan.pdf"
        existing.write_bytes(b"OLD")
        result = outlook.download_attachment("msg1", "scan.pdf", path=str(existing), overwrite=True)
        assert existing.read_bytes() == b"PDF"
        assert result["size"] == 3

    def test_unsafe_name_sanitized(self, graph: dict, tmp_path: Path) -> None:
        graph["attachments"].append(_attachment("a3", "../evil.pdf"))
        graph["content"]["a3"] = b"BAD"
        result = outlook.download_attachment("msg1", "../evil.pdf", path=str(tmp_path))
        assert result["path"] == str(tmp_path / ".._evil.pdf")
