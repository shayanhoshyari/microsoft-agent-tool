"""Tests for auth.py — AuthError, token state management, callback server lifecycle."""

import socket
import threading
import time
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

from microsoft_tool import auth
from microsoft_tool.auth import AuthError, _create_callback_server, _get_port_owner, get_token


class TestAuthError:
    def test_message(self) -> None:
        e = AuthError("test message")
        assert str(e) == "test message"

    def test_is_exception(self) -> None:
        e = AuthError("test")
        assert isinstance(e, Exception)


class TestPortBusyDetection:
    def test_port_busy_raises_auth_error(self) -> None:
        blocker = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        blocker.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        blocker.bind(("127.0.0.1", auth.REDIRECT_PORT))
        blocker.listen(1)
        try:
            with pytest.raises(AuthError, match="already in use"):
                _create_callback_server("state1")
        finally:
            blocker.close()

    def test_get_port_owner_returns_string(self) -> None:
        blocker = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        blocker.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        blocker.bind(("127.0.0.1", auth.REDIRECT_PORT))
        blocker.listen(1)
        try:
            owner = _get_port_owner(auth.REDIRECT_PORT)
            assert isinstance(owner, str)
            assert len(owner) > 0
            assert "PID" in owner or "another process" in owner
        finally:
            blocker.close()


class TestGetToken:
    @patch("microsoft_tool.auth._load_state", return_value={"refresh_token": "expired"})
    @patch("microsoft_tool.auth.webbrowser")
    @patch("microsoft_tool.auth.requests.post")
    def test_azure_error_shown_in_auth_error(
        self, mock_post: MagicMock, mock_wb: MagicMock, mock_state: MagicMock
    ) -> None:
        mock_post.return_value.status_code = 400
        mock_post.return_value.json.return_value = {
            "error": "invalid_grant",
            "error_description": "AADSTS70043: The refresh token has expired",
        }
        with pytest.raises(AuthError) as exc_info:
            get_token()
        msg = str(exc_info.value)
        assert msg.startswith("Silent token refresh failed: invalid_grant: AADSTS70043")
        assert "microsoft-tool auth" in msg
        mock_wb.open.assert_not_called()

    @patch("microsoft_tool.auth._load_state", return_value={})
    @patch("microsoft_tool.auth.webbrowser")
    def test_not_signed_in_names_auth_command(self, mock_wb: MagicMock, mock_state: MagicMock) -> None:
        with pytest.raises(AuthError) as exc_info:
            get_token()
        assert str(exc_info.value).startswith("Not signed in to Microsoft 365")
        assert "microsoft-tool auth" in str(exc_info.value)
        mock_wb.open.assert_not_called()

    @patch("microsoft_tool.auth._load_state", return_value={"access_token": "cached", "expires_at": time.time() + 600})
    def test_cached_token_returned(self, mock_state: MagicMock) -> None:
        assert get_token() == "cached"

    @patch("microsoft_tool.auth._save_state")
    @patch("microsoft_tool.auth._load_state", return_value={"access_token": "old", "refresh_token": "r"})
    @patch("microsoft_tool.auth.requests.post")
    def test_refresh_saves_new_tokens(self, mock_post: MagicMock, mock_state: MagicMock, mock_save: MagicMock) -> None:
        mock_post.return_value.json.return_value = {"access_token": "new", "refresh_token": "r2", "expires_in": 3600}
        assert get_token() == "new"
        assert mock_save.call_args.args[0]["refresh_token"] == "r2"


class TestCallbackServerIntegration:
    def test_callback_receives_code(self) -> None:
        server, code_holder, error_holder = _create_callback_server("test_state")
        thread = threading.Thread(target=server.handle_request, daemon=True)
        thread.start()

        time.sleep(0.1)

        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        sock.connect(("127.0.0.1", auth.REDIRECT_PORT))
        sock.sendall(b"GET /callback?code=abc123&state=test_state HTTP/1.1\r\nHost: localhost\r\n\r\n")
        response = sock.recv(4096)
        sock.close()

        thread.join(timeout=5)
        server.server_close()

        assert code_holder == ["abc123"]
        assert not error_holder
        assert b"200" in response


class TestConfigure:
    def test_missing_config_names_configure_command(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setenv("MICROSOFT_TOOL_STATE_DIR", str(tmp_path / "empty"))
        with pytest.raises(AuthError, match="microsoft-tool configure --client-id"):
            get_token()

    def test_state_dir_follows_xdg(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.delenv("MICROSOFT_TOOL_STATE_DIR")
        monkeypatch.setenv("XDG_STATE_HOME", str(tmp_path))
        assert auth.config_dir() == tmp_path / "microsoft-tool"
        monkeypatch.delenv("XDG_STATE_HOME")
        assert auth.config_dir() == Path.home() / ".local" / "state" / "microsoft-tool"

    def test_auth_url_uses_configured_app(self) -> None:
        url = auth._build_auth_url("challenge", "state")
        assert url.startswith("https://login.microsoftonline.com/contoso.onmicrosoft.com/oauth2/v2.0/authorize?")
        assert "client_id=00000000-0000-0000-0000-000000000000" in url

    def test_files_are_private(self) -> None:
        path = auth.configure("app", "tenant")
        assert path.stat().st_mode & 0o777 == 0o600
        assert path.parent.stat().st_mode & 0o777 == 0o700

    def test_new_app_drops_tokens_same_app_keeps_them(self) -> None:
        auth.configure("app", "tenant")
        auth._save_state({"access_token": "t"})
        auth.configure("app", "tenant")
        assert auth._load_state() == {"access_token": "t"}
        auth.configure("other-app", "tenant")
        assert auth._load_state() == {}

    @pytest.mark.parametrize("value", ["", "has space", "a/b"])
    def test_rejects_bad_ids(self, value: str) -> None:
        with pytest.raises(ValueError):
            auth.configure(value, "tenant")
