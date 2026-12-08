"""Tests for the CLI (__main__.py): commands, argument mapping, output, errors, and the limits it keeps."""

import json
import subprocess
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
import requests

from microsoft_tool import auth
from microsoft_tool.__main__ import build_parser, main
from microsoft_tool.auth import AuthError

COMMANDS = {
    "configure",
    "auth",
    "search-files",
    "list-files",
    "list-shared-files",
    "download-file",
    "upload-file",
    "list-emails",
    "read-email",
    "read-emails",
    "download-attachment",
    "list-events",
    "create-event",
    "update-event",
    "delete-event",
    "delete-events",
    "respond-to-event",
    "respond-to-events",
    "get-meeting-transcript",
}


def _commands() -> set[str]:
    action = next(a for a in build_parser()._actions if a.dest == "command")
    return set(action.choices)  # type: ignore[arg-type]


def _run(capsys: pytest.CaptureFixture[str], *argv: str) -> tuple[int, str, str]:
    try:
        main(list(argv))
        code = 0
    except SystemExit as exc:
        code = int(exc.code or 0)
    out, err = capsys.readouterr()
    return code, out, err


class TestCommands:
    def test_command_set(self) -> None:
        assert _commands() == COMMANDS

    def test_no_mail_writing_command(self) -> None:
        for name in _commands():
            assert not any(word in name for word in ("send", "reply", "forward", "draft", "move", "delete-email"))

    def test_no_mail_send_scope(self) -> None:
        assert not any(scope.startswith("Mail.Send") for scope in auth.SCOPES)
        assert not any(scope.startswith("Chat.") for scope in auth.SCOPES)

    @pytest.mark.parametrize("name", sorted(COMMANDS))
    def test_help(self, name: str, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, _ = _run(capsys, name, "--help")
        assert code == 0
        assert "usage: microsoft-tool" in out

    def test_module_entry_point(self) -> None:
        proc = subprocess.run(
            [sys.executable, "-m", "microsoft_tool", "--help"], capture_output=True, text=True, timeout=30
        )
        assert proc.returncode == 0
        assert "list-events" in proc.stdout


class TestOutput:
    @patch("microsoft_tool.outlook.list_events", return_value=[{"id": "e1", "subject": "Café"}])
    def test_json_output(self, mock_list: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, err = _run(capsys, "list-events", "--start", "2026-12-01", "--attendee", "a@contoso.com")
        assert code == 0 and not err
        assert json.loads(out) == [{"id": "e1", "subject": "Café"}]
        mock_list.assert_called_once_with(start="2026-12-01", end=None, top=50, search=None, attendee="a@contoso.com")

    @patch("microsoft_tool.sharepoint.download_file", return_value="/tmp/m365_x.docx")
    def test_download_file_prints_path(self, mock_dl: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, _ = _run(capsys, "download-file", "https://contoso.sharepoint.com/x.docx")
        assert code == 0
        assert out == "/tmp/m365_x.docx\n"

    @patch("microsoft_tool.outlook.list_emails", side_effect=AuthError("Not signed in to Microsoft 365."))
    def test_auth_error_to_stderr(self, mock_list: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, err = _run(capsys, "list-emails")
        assert code == 1
        assert out == ""
        assert err == "microsoft-tool: Not signed in to Microsoft 365.\n"

    def test_http_error_includes_graph_body(self, capsys: pytest.CaptureFixture[str]) -> None:
        response = requests.Response()
        response.status_code = 403
        response._content = b'{"error": {"code": "accessDenied"}}'
        with patch("microsoft_tool.outlook.read_email", side_effect=requests.HTTPError("403", response=response)):
            code, _, err = _run(capsys, "read-email", "m1")
        assert code == 1
        assert "accessDenied" in err

    @patch("microsoft_tool.transcripts.get_meeting_transcript", return_value={"error": "No recording found for 'x'"})
    def test_transcript_error_exits_nonzero(self, mock_get: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, err = _run(capsys, "get-meeting-transcript", "--title", "x")
        assert code == 1
        assert out == ""
        assert "No recording found" in err

    def test_not_configured(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        env = {"MICROSOFT_TOOL_STATE_DIR": str(tmp_path / "empty"), "PATH": "/usr/bin:/bin"}
        proc = subprocess.run(
            [sys.executable, "-m", "microsoft_tool", "list-events"], capture_output=True, text=True, env=env, timeout=30
        )
        assert proc.returncode == 1
        assert proc.stdout == ""
        assert "microsoft-tool configure" in proc.stderr

    def test_not_signed_in(self, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, err = _run(capsys, "list-emails")
        assert code == 1
        assert out == ""
        assert "microsoft-tool auth" in err


class TestArguments:
    @patch("microsoft_tool.outlook.create_event", return_value={"status": "created"})
    def test_create_event(self, mock_create: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        argv = ["create-event", "Sync", "--start", "2026-12-25T10:00:00", "--end", "2026-12-25T10:30:00"]
        argv += ["--recurrence", "weekly", "--days-of-week", "monday", "friday", "--categories", "Red", "Blue"]
        argv += ["--required-attendees", "a@contoso.com;b@contoso.com", "--all-day", "--reminder", "5"]
        code, _, _ = _run(capsys, *argv)
        assert code == 0
        kwargs = mock_create.call_args.kwargs
        assert kwargs["subject"] == "Sync"
        assert kwargs["days_of_week"] == ["monday", "friday"]
        assert kwargs["categories"] == ["Red", "Blue"]
        assert kwargs["required_attendees"] == "a@contoso.com;b@contoso.com"
        assert kwargs["is_all_day"] is True
        assert kwargs["reminder"] == 5
        assert kwargs["optional_attendees"] is None

    @patch("microsoft_tool.outlook.update_event", return_value={"status": "updated"})
    def test_update_event_partial(self, mock_update: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, _, _ = _run(capsys, "update-event", "evt", "--location", "Room 1", "--no-all-day", "--categories")
        assert code == 0
        kwargs = mock_update.call_args.kwargs
        assert kwargs["location"] == "Room 1"
        assert kwargs["is_all_day"] is False
        assert kwargs["categories"] == []
        assert kwargs["subject"] is None and kwargs["body"] is None and kwargs["reminder"] is None

    def test_unknown_category_rejected(self, capsys: pytest.CaptureFixture[str]) -> None:
        code, _, err = _run(capsys, "update-event", "evt", "--categories", "Magenta")
        assert code == 2
        assert "invalid choice" in err

    def test_unknown_response_rejected(self, capsys: pytest.CaptureFixture[str]) -> None:
        code, _, _ = _run(capsys, "respond-to-event", "evt", "--response", "maybe")
        assert code == 2

    @patch("microsoft_tool.outlook.respond_to_events", return_value={"results": []})
    def test_batch_respond(self, mock_respond: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, _, _ = _run(capsys, "respond-to-events", "e1", "e2", "--response", "decline", "--comment", "Sorry")
        assert code == 0
        mock_respond.assert_called_once_with(event_ids=["e1", "e2"], response="decline", comment="Sorry")

    @patch("microsoft_tool.outlook.download_attachment", return_value={"path": "p"})
    def test_attachment_relative_path_made_absolute(
        self, mock_dl: MagicMock, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        monkeypatch.chdir(tmp_path)
        _run(capsys, "download-attachment", "m1", "scan.pdf", "--path", "out/")
        assert mock_dl.call_args.kwargs == {
            "message_id": "m1",
            "filename": "scan.pdf",
            "path": f"{tmp_path.resolve()}/out/",
            "overwrite": False,
        }

    @patch("microsoft_tool.sharepoint.upload_file", return_value={"status": "uploaded"})
    def test_upload_order(self, mock_up: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        _run(capsys, "upload-file", "/tmp/a.docx", "Documents/a.docx")
        mock_up.assert_called_once_with(path="Documents/a.docx", local_path="/tmp/a.docx", site_url=None)


class TestBatchLimit:
    @patch("microsoft_tool.outlook.graph_delete")
    def test_delete_events_first_50(self, mock_delete: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        code, out, _ = _run(capsys, "delete-events", *[f"e{i}" for i in range(60)])
        assert code == 0
        assert mock_delete.call_count == 50
        assert len(json.loads(out)["results"]) == 50

    @patch("microsoft_tool.outlook.graph_get")
    def test_read_emails_first_50(self, mock_get: MagicMock, capsys: pytest.CaptureFixture[str]) -> None:
        mock_get.return_value.json.return_value = {"subject": "s"}
        _run(capsys, "read-emails", *[f"m{i}" for i in range(55)])
        assert mock_get.call_count == 50
