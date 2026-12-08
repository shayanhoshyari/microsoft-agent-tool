"""Tests for sharepoint.py — URL vs site-relative path routing."""

from unittest.mock import MagicMock, patch

import pytest

from microsoft_tool import sharepoint
from microsoft_tool.utils import encode_sharing_url

URL = "https://contoso.sharepoint.com/:x:/s/Team/EaBcD?e=xyz"


def _response(body: dict) -> MagicMock:
    r = MagicMock()
    r.json.return_value = body
    return r


class TestUrlRouting:
    @patch("microsoft_tool.sharepoint.resolve_drive_id")
    @patch("microsoft_tool.sharepoint.graph_get")
    def test_list_files_url_uses_shares(self, mock_get: MagicMock, mock_drive: MagicMock) -> None:
        mock_get.return_value = _response({"value": [{"name": "a.xlsx", "webUrl": "https://x/a.xlsx"}]})
        result = sharepoint.list_files(URL, site_url="https://ignored")
        assert mock_get.call_args[0][0].startswith(f"/shares/{encode_sharing_url(URL)}/driveItem/children")
        mock_drive.assert_not_called()
        assert result[0]["path"] == "https://x/a.xlsx"

    @patch("microsoft_tool.sharepoint.resolve_drive_id", return_value="D1")
    @patch("microsoft_tool.sharepoint.graph_get")
    def test_list_files_relative_path_uses_site_drive(self, mock_get: MagicMock, mock_drive: MagicMock) -> None:
        mock_get.return_value = _response({"value": []})
        sharepoint.list_files("Shared Documents/sub", site_url="https://contoso.sharepoint.com/sites/Team")
        assert mock_get.call_args[0][0].startswith("/drives/D1/root:/Shared Documents/sub:/children")

    @patch("microsoft_tool.sharepoint.graph_get")
    def test_download_folder_url_points_to_list_files_command(self, mock_get: MagicMock) -> None:
        mock_get.return_value = _response({"name": "Reports", "folder": {"childCount": 3}})
        with pytest.raises(RuntimeError, match="use list-files"):
            sharepoint.download_file(URL)
        assert mock_get.call_args[0][0] == f"/shares/{encode_sharing_url(URL)}/driveItem"


class TestMyDrive:
    @patch("microsoft_tool.sharepoint.graph_get")
    def test_no_site_url_uses_me_drive_once(self, mock_get: MagicMock) -> None:
        mock_get.side_effect = lambda path: _response({"id": "MY"} if path == "/me/drive" else {"value": []})
        sharepoint.list_files()
        sharepoint.list_files("sub")
        drive_calls = [c for c in mock_get.call_args_list if c.args[0] == "/me/drive"]
        assert len(drive_calls) == 1
        assert mock_get.call_args.args[0].startswith("/drives/MY/root:/sub:/children")

    @patch("microsoft_tool.sharepoint.graph_get")
    def test_site_url_resolves_site_drive(self, mock_get: MagicMock) -> None:
        mock_get.side_effect = [_response({"id": "SITE"}), _response({"id": "D2"})]
        assert sharepoint.resolve_drive_id("https://contoso.sharepoint.com/sites/Team") == "D2"
        assert mock_get.call_args_list[0].args[0] == "/sites/contoso.sharepoint.com:/sites/Team"
