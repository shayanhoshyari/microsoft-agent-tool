"""Tests for graph.py — retry logic, URL construction."""

from unittest.mock import MagicMock, patch

from microsoft_tool.graph import _BASE_BETA, _BASE_V1, _request


class TestRequest:
    @patch("microsoft_tool.graph.get_token", return_value="fake-token")
    @patch("microsoft_tool.graph._request_with_retry")
    def test_v1_url(self, mock_retry: MagicMock, mock_token: MagicMock) -> None:
        mock_retry.return_value = MagicMock(status_code=200)
        _request("GET", "/me")
        call_args = mock_retry.call_args
        assert call_args[0][1] == f"{_BASE_V1}/me"

    @patch("microsoft_tool.graph.get_token", return_value="fake-token")
    @patch("microsoft_tool.graph._request_with_retry")
    def test_beta_url(self, mock_retry: MagicMock, mock_token: MagicMock) -> None:
        mock_retry.return_value = MagicMock(status_code=200)
        _request("GET", "/me", beta=True)
        call_args = mock_retry.call_args
        assert call_args[0][1] == f"{_BASE_BETA}/me"

    @patch("microsoft_tool.graph.get_token", return_value="fake-token")
    @patch("microsoft_tool.graph._request_with_retry")
    def test_bearer_token(self, mock_retry: MagicMock, mock_token: MagicMock) -> None:
        mock_retry.return_value = MagicMock(status_code=200)
        _request("GET", "/me")
        call_args = mock_retry.call_args
        headers = call_args[1]["headers"]
        assert headers["Authorization"] == "Bearer fake-token"
