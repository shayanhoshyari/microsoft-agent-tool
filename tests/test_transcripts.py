"""Tests for transcripts.py — VTT parsing and URL routing."""

from unittest.mock import MagicMock, patch

from microsoft_tool.transcripts import _download_transcripts, _parse_vtt, get_meeting_transcript


class TestParseVtt:
    def test_basic_vtt(self) -> None:
        vtt = """WEBVTT

00:00:10.000 --> 00:00:15.000
<v John Doe>Hello everyone, welcome to the meeting.</v>

00:00:16.000 --> 00:00:20.000
<v Jane Smith>Thanks John, let me share my screen.</v>
"""
        entries = _parse_vtt(vtt)
        assert len(entries) == 2
        assert entries[0]["speaker"] == "John Doe"
        assert entries[0]["text"] == "Hello everyone, welcome to the meeting."
        assert entries[0]["start"] == "00:00:10.000"
        assert entries[0]["end"] == "00:00:15.000"
        assert entries[1]["speaker"] == "Jane Smith"

    def test_no_speaker_tag(self) -> None:
        vtt = """WEBVTT

00:00:10.000 --> 00:00:15.000
Plain text without speaker tag.
"""
        entries = _parse_vtt(vtt)
        assert len(entries) == 1
        assert entries[0]["speaker"] == "Unknown"
        assert entries[0]["text"] == "Plain text without speaker tag."

    def test_empty_vtt(self) -> None:
        entries = _parse_vtt("WEBVTT\n\n")
        assert entries == []


class TestGetMeetingTranscript:
    def test_no_input(self) -> None:
        result = get_meeting_transcript()
        assert "error" in result

    def test_unrecognized_url(self) -> None:
        result = get_meeting_transcript(url="https://example.com/something")
        assert "error" in result
        assert "Unrecognized" in result["error"]


class TestDownloadTranscripts:
    @patch("microsoft_tool.transcripts.graph_get")
    def test_join_url_not_double_encoded(self, mock_graph_get: MagicMock) -> None:
        """Verify the joinUrl is passed raw in the OData filter, not percent-encoded."""
        mock_response = MagicMock()
        mock_response.ok = True
        mock_response.json.return_value = {"value": []}
        mock_graph_get.return_value = mock_response

        join_url = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%22Tid%22%3a%22abc%22%7d"
        _download_transcripts(join_url)

        mock_graph_get.assert_called_once()
        call_args = mock_graph_get.call_args
        assert call_args[0][0] == "/me/onlineMeetings"
        filter_value = call_args[1]["params"]["$filter"]
        assert join_url in filter_value
        assert "%25" not in filter_value
