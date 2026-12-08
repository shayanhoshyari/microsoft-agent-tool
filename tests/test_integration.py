"""Integration tests — hit Graph API. Require authenticated tokens.

Run with: uv run pytest tests/test_integration.py -v
Skip with: uv run pytest tests/ -v -k "not integration"

They write to your own OneDrive (folder `__microsoft_tool_tests__`) and calendar (events on
2026-12-25, deleted afterwards). Tests that need targets in your organization read them from
`integration.json` in the state folder (`$XDG_STATE_HOME/microsoft-tool/`), and skip when a key
is missing:

    {
      "team_site": "https://contoso.sharepoint.com/sites/Team",
      "team_site_folder": "__tests__/you",
      "attendees": ["alice@contoso.com", "bob@contoso.com"],
      "docx_url": "https://contoso-my.sharepoint.com/personal/... any .docx you can read",
      "transcript_title": "A recorded meeting you attended"
    }
"""

import hashlib
import json
import time
import uuid
from pathlib import Path

import docx
import pytest
import requests

from microsoft_tool.auth import config_dir
from microsoft_tool.outlook import (
    create_event,
    delete_event,
    list_emails,
    list_events,
    read_email,
    respond_to_event,
    update_event,
)
from microsoft_tool.sharepoint import download_file, list_files, search_files, upload_file
from microsoft_tool.transcripts import get_meeting_transcript

pytestmark = pytest.mark.integration

PERSONAL_TEST_PATH = "__microsoft_tool_tests__"


def _target(key: str) -> object:
    """A value from integration.json; skip the test when it is not set."""
    path = config_dir() / "integration.json"
    targets = json.loads(path.read_text()) if path.exists() else {}
    if key not in targets:
        pytest.skip(f"set {key!r} in {path} to run this test")
    return targets[key]


# ── SharePoint ────────────────────────────────────────────────────────────


class TestSharePoint:
    def test_list_files_personal(self) -> None:
        files = list_files()
        assert isinstance(files, list)
        assert len(files) > 0, "Expected at least one file in personal OneDrive root"

    def test_search_files(self) -> None:
        results = search_files("Meeting Recording")
        assert isinstance(results, list)
        assert len(results) > 0, "Tenant-wide search for 'Meeting Recording' should return results"

    def test_upload_download_cycle_personal(self, tmp_path: Path) -> None:
        binary_data = bytes(range(256))
        original_hash = hashlib.sha256(binary_data).hexdigest()

        local_file = tmp_path / "test.bin"
        local_file.write_bytes(binary_data)

        ts = int(time.time())
        path = f"{PERSONAL_TEST_PATH}/{ts}.bin"

        result = upload_file(path=path, local_path=str(local_file))
        assert result["status"] == "uploaded"
        assert result["size"] == 256

        downloaded_path = download_file(path=path)
        downloaded = Path(downloaded_path).read_bytes()
        assert hashlib.sha256(downloaded).hexdigest() == original_hash

    def test_upload_readme_to_test_folder(self, tmp_path: Path) -> None:
        """Upload a README.txt so people browsing the folder know what it is."""
        readme = tmp_path / "README.txt"
        readme.write_text(
            "This folder is used by automation integration tests.\n"
            "Files here are auto-generated as part of test and safe to delete.\n"
            "The test does not do auto-cleanup in case some bug in the test wipes the whole folder.\n"
        )

        folder = str(_target("team_site_folder")).rsplit("/", 1)[0]
        result = upload_file(path=f"{folder}/README.txt", local_path=str(readme), site_url=str(_target("team_site")))
        assert result["status"] == "uploaded"

    def test_upload_list_download_team_site(self, tmp_path: Path) -> None:
        """Upload to team site, verify it appears in list_files, download and verify checksum."""
        team_site, team_folder = str(_target("team_site")), str(_target("team_site_folder"))
        binary_data = bytes(range(256))
        original_hash = hashlib.sha256(binary_data).hexdigest()

        local_file = tmp_path / "test.bin"
        local_file.write_bytes(binary_data)

        ts = int(time.time())
        filename = f"{ts}.bin"
        path = f"{team_folder}/{filename}"

        result = upload_file(path=path, local_path=str(local_file), site_url=team_site)
        assert result["status"] == "uploaded"
        assert result["size"] == 256

        files = list_files(path=team_folder, site_url=team_site)
        assert isinstance(files, list)
        assert any(filename in f.get("name", "") for f in files), "Uploaded file not found in list_files"

        downloaded_path = download_file(path=path, site_url=team_site)
        downloaded = Path(downloaded_path).read_bytes()
        assert hashlib.sha256(downloaded).hexdigest() == original_hash


# ── Email ─────────────────────────────────────────────────────────────────


class TestEmail:
    def test_list_emails(self) -> None:
        emails = list_emails(top=2)
        assert isinstance(emails, list)
        assert len(emails) >= 1
        assert "subject" in emails[0]

    def test_read_email(self) -> None:
        emails = list_emails(top=1)
        assert len(emails) > 0
        email = read_email(emails[0]["id"])
        assert "subject" in email

    def test_search_emails(self) -> None:
        words = [w for w in list_emails(top=1)[0]["subject"].split() if w.isalnum() and len(w) > 3]
        if not words:
            pytest.skip("latest email's subject has no plain word to search for")
        searched = list_emails(search=words[0], top=5)
        assert len(searched) > 0, f"Expected at least one email matching {words[0]!r}"


# ── Calendar ──────────────────────────────────────────────────────────────


class TestCalendar:
    def test_list_events(self) -> None:
        events = list_events()
        assert isinstance(events, list)

    def test_list_events_with_search(self) -> None:
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test search {tag}", start="2026-12-25T11:00:00", end="2026-12-25T11:30:00"
        )
        try:
            time.sleep(3)
            events = list_events(start="2026-12-25T00:00:00Z", end="2026-12-25T23:59:59Z", search=tag)
            assert [e["subject"] for e in events] == [f"v2 integration test search {tag}"]
        finally:
            delete_event(result["id"])

    def test_create_delete_event(self) -> None:
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test {tag}",
            start="2026-12-25T10:00:00",
            end="2026-12-25T10:30:00",
        )
        assert result["status"] == "created"
        assert result["id"]
        delete_event(result["id"])

    def test_create_event_with_attendees(self) -> None:
        attendee_1, attendee_2 = (str(a) for a in _target("attendees"))  # type: ignore[union-attr]
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test fields {tag}",
            start="2026-12-25T10:00:00",
            end="2026-12-25T10:30:00",
            required_attendees=attendee_1,
            optional_attendees=attendee_2,
            body="[TEST] Automated v2 testing - please ignore.",
            timezone="US/Pacific",
            location="Room 42",
            importance="High",
            show_as="busy",
            reminder=30,
        )
        assert result["status"] == "created"
        event_id = result["id"]

        try:
            events = list_events(start="2026-12-25T00:00:00Z", end="2026-12-25T23:59:59Z")
            match = [e for e in events if tag in e["subject"]]
            assert len(match) == 1
            e = match[0]
            assert attendee_1 in e["required_attendees"]
            assert attendee_2 in e["optional_attendees"]
        finally:
            delete_event(event_id)

    def test_respond_to_event(self) -> None:
        """Verify respond API call is well-formed. As organizer we get a 400 (can't accept own event)."""
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test respond {tag}",
            start="2026-12-25T10:00:00",
            end="2026-12-25T10:30:00",
        )
        event_id = result["id"]

        try:
            raised = False
            try:
                respond_to_event(event_id, "accept")
            except requests.exceptions.HTTPError as e:
                raised = True
                assert e.response is not None
                assert "organizer" in e.response.text.lower()
            assert raised, "Expected HTTPError for organizer self-accept"
        finally:
            delete_event(event_id)

    def test_update_event(self) -> None:
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test before {tag}",
            start="2026-12-25T14:00:00",
            end="2026-12-25T14:30:00",
            timezone="US/Pacific",
        )
        event_id = result["id"]

        try:
            update_result = update_event(
                event_id=event_id,
                subject=f"v2 integration test after {tag}",
                location="Room 7",
            )
            assert update_result["status"] == "updated"

            time.sleep(3)
            events = list_events(start="2026-12-25T00:00:00Z", end="2026-12-25T23:59:59Z")
            match = [e for e in events if f"after {tag}" in e["subject"]]
            assert len(match) == 1
            assert match[0]["categories"] == []

            update_event(event_id=event_id, categories=["Red", "Blue"])
            time.sleep(3)
            events = list_events(start="2026-12-25T00:00:00Z", end="2026-12-25T23:59:59Z")
            match = [e for e in events if f"after {tag}" in e["subject"]]
            assert sorted(match[0]["categories"]) == ["Blue", "Red"]
        finally:
            delete_event(event_id)

    def test_create_recurring_event(self) -> None:
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test recur {tag}",
            start="2026-12-25T16:00:00",
            end="2026-12-25T16:30:00",
            timezone="US/Pacific",
            recurrence="weekly",
            number_of_occurrences=2,
        )
        assert result["status"] == "created"
        series_id = result["id"]

        try:
            events = list_events(start="2026-12-25T00:00:00Z", end="2027-01-15T23:59:59Z", top=200)
            match = [e for e in events if tag in e["subject"]]
            assert len(match) == 2, f"Expected 2 recurring instances, got {len(match)}"
        finally:
            delete_event(series_id)

    def test_create_all_day_event(self) -> None:
        tag = uuid.uuid4().hex[:6]
        result = create_event(
            subject=f"v2 integration test allday {tag}",
            start="2026-12-25T00:00:00",
            end="2026-12-26T00:00:00",
            timezone="US/Pacific",
            is_all_day=True,
        )
        assert result["status"] == "created"
        event_id = result["id"]

        try:
            events = list_events(start="2026-12-25T00:00:00Z", end="2026-12-26T23:59:59Z")
            match = [e for e in events if tag in e["subject"]]
            assert len(match) == 1
            assert match[0]["is_all_day"] is True
        finally:
            delete_event(event_id)


# ── SharePoint — docx ────────────────────────────────────────────────────


class TestDocx:
    def test_download_docx_binary(self) -> None:
        """Download a real .docx by URL and verify python-docx can read it."""
        downloaded_path = download_file(path=str(_target("docx_url")))
        local = Path(downloaded_path)
        assert local.stat().st_size > 10000, "File too small — download may have failed"

        doc = docx.Document(str(local))
        assert len(doc.paragraphs) > 0, "No paragraphs in docx"


# ── Transcripts ───────────────────────────────────────────────────────────


class TestTranscripts:
    def test_get_meeting_transcript_by_title(self) -> None:
        result = get_meeting_transcript(title=str(_target("transcript_title")))
        assert "transcript" in result, f"Expected transcript, got: {result}"
        assert result["entry_count"] > 0
        assert len(result["speakers"]) > 0
