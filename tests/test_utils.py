"""Tests for utils.py — URL parsing and content truncation."""

import base64

from microsoft_tool.utils import (
    encode_sharing_url,
    is_url,
    parse_recap_url,
    parse_sharepoint_url,
    truncate_content,
)


class TestParseSharepointUrl:
    def test_sharing_url_with_prefix(self) -> None:
        url = (
            "https://contoso.sharepoint.com/:x:/r/sites/Marketing"
            "/Shared%20Documents/12%20Reports/file.xlsx?d=wf1f990fc&csf=1&web=1&e=iXitav"
        )
        result = parse_sharepoint_url(url)
        assert result["site_url"] == "https://contoso.sharepoint.com/sites/Marketing"
        assert result["file_path"] == "/Shared Documents/12 Reports/file.xlsx"
        assert result["file_name"] == "file.xlsx"

    def test_stream_aspx_recording_url(self) -> None:
        url = (
            "https://contoso-my.sharepoint.com/personal/alexw_contoso_com"
            "/_layouts/15/stream.aspx?id=%2Fpersonal%2Falexw%5Fcontoso%5Fcom"
            "%2FDocuments%2FRecordings%2FMeeting%2Emp4&referrer=StreamWebApp"
        )
        result = parse_sharepoint_url(url)
        assert result["site_url"] == "https://contoso-my.sharepoint.com/personal/alexw_contoso_com"
        assert result["file_path"] == "/Documents/Recordings/Meeting.mp4"
        assert result["file_name"] == "Meeting.mp4"

    def test_direct_url(self) -> None:
        url = "https://contoso.sharepoint.com/sites/Marketing/Shared Documents/test.txt"
        result = parse_sharepoint_url(url)
        assert result["site_url"] == "https://contoso.sharepoint.com/sites/Marketing"
        assert result["file_path"] == "/Shared Documents/test.txt"
        assert result["file_name"] == "test.txt"

    def test_personal_onedrive_url(self) -> None:
        url = "https://contoso-my.sharepoint.com/personal/jdoe_contoso_com/Documents/Attachments/file.pdf"
        result = parse_sharepoint_url(url)
        assert result["site_url"] == "https://contoso-my.sharepoint.com/personal/jdoe_contoso_com"
        assert result["file_path"] == "/Documents/Attachments/file.pdf"
        assert result["file_name"] == "file.pdf"

    def test_word_sharing_prefix(self) -> None:
        url = "https://contoso.sharepoint.com/:w:/r/sites/Team/Shared%20Documents/doc.docx?d=w123"
        result = parse_sharepoint_url(url)
        assert result["site_url"] == "https://contoso.sharepoint.com/sites/Team"
        assert result["file_name"] == "doc.docx"

    def test_powerpoint_sharing_prefix(self) -> None:
        url = "https://contoso.sharepoint.com/:p:/r/sites/Team/Shared%20Documents/deck.pptx?d=w123"
        result = parse_sharepoint_url(url)
        assert result["file_name"] == "deck.pptx"


class TestParseRecapUrl:
    def test_extracts_all_params(self) -> None:
        url = (
            "https://teams.microsoft.com/l/meetingrecap?"
            "driveId=b%21abc123&driveItemId=01XYZ"
            "&masterICalUid=040000008200"
            "&iCalUid=040000008201"
            "&threadId=19%3Ameeting_abc%40thread.v2"
            "&organizerId=user-123"
        )
        result = parse_recap_url(url)
        assert result["driveId"] == "b!abc123"
        assert result["driveItemId"] == "01XYZ"
        assert result["masterICalUid"] == "040000008200"
        assert result["iCalUid"] == "040000008201"
        assert result["threadId"] == "19:meeting_abc@thread.v2"
        assert result["organizerId"] == "user-123"

    def test_empty_url(self) -> None:
        result = parse_recap_url("https://teams.microsoft.com/l/meetingrecap")
        assert result == {}


class TestTruncateContent:
    def test_short_content_unchanged(self) -> None:
        assert truncate_content("hello", max_chars=100) == "hello"

    def test_exact_boundary(self) -> None:
        content = "a" * 100
        assert truncate_content(content, max_chars=100) == content

    def test_truncation_with_note(self) -> None:
        content = "a" * 200
        result = truncate_content(content, max_chars=100)
        assert result.startswith("a" * 100)
        assert "[Content truncated" in result
        assert "200" in result

    def test_default_max(self) -> None:
        assert truncate_content("short") == "short"


class TestSharingUrl:
    def test_is_url(self) -> None:
        assert is_url("https://contoso.sharepoint.com/sites/X/file.xlsx")
        assert not is_url("Shared Documents/file.xlsx")

    def test_encode_sharing_url(self) -> None:
        url = "https://contoso.sharepoint.com/sites/X/Some Library/a b.xlsx?d=w1"
        encoded = encode_sharing_url(url)
        assert encoded.startswith("u!")
        assert "=" not in encoded and "+" not in encoded and "/" not in encoded
        payload = encoded[2:]
        assert base64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)).decode() == url
