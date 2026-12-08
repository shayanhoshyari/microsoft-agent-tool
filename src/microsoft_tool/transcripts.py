"""Meeting transcript access via Microsoft Graph API.

Three input modes:
  A) Teams meetingrecap URL → masterICalUid → calendar → joinUrl → transcripts
  B) SharePoint recording URL → driveItem metadata → calendar → joinUrl → transcripts
  C) Title + optional date + optional owner → search → calendar → joinUrl → transcripts
"""

import re
import urllib.parse

from microsoft_tool.graph import graph_get
from microsoft_tool.sharepoint import tenant_search
from microsoft_tool.utils import parse_recap_url, parse_sharepoint_url

# ── Public API ────────────────────────────────────────────────────────────


def get_meeting_transcript(
    title: str | None = None,
    url: str | None = None,
    date: str | None = None,
    owner: str | None = None,
) -> dict:
    """Get a meeting transcript. Accepts title, URL (recap or recording), or both."""
    if url:
        if "meetingrecap" in url:
            return _transcript_from_recap_url(url)
        if "sharepoint.com" in url:
            return _transcript_from_recording_url(url)
        return {"error": f"Unrecognized URL format: {url[:80]}"}

    if title:
        return _transcript_by_title(title, date=date, owner=owner)

    return {"error": "Provide either a title or a URL."}


# ── Private — Path A: meetingrecap URL ────────────────────────────────────


def _transcript_from_recap_url(url: str) -> dict:
    params = parse_recap_url(url)
    ical_uid = params.get("masterICalUid") or params.get("iCalUid")
    if not ical_uid:
        return {"error": "meetingrecap URL missing masterICalUid and iCalUid"}

    join_url = _join_url_from_ical_uid(ical_uid)
    if not join_url:
        return {"error": f"Could not find calendar event for iCalUid: {ical_uid[:30]}..."}

    return _download_transcripts(join_url)


# ── Private — Path B: SharePoint recording URL ───────────────────────────


def _transcript_from_recording_url(url: str) -> dict:
    parsed = parse_sharepoint_url(url)
    site_url = parsed["site_url"]
    file_path = parsed["file_path"]

    site_id = _resolve_site_id_for_transcript(site_url)
    if not site_id:
        return {"error": f"Could not resolve site: {site_url}"}

    r = graph_get(f"/sites/{site_id}/drive")
    if not r.ok:
        return {"error": f"Could not get drive for site: {r.text[:200]}"}
    drive_id = r.json().get("id")

    clean_path = file_path.lstrip("/")
    r = graph_get(f"/drives/{drive_id}/root:/{clean_path}", beta=True)
    if not r.ok:
        return {"error": f"Could not get recording metadata: {r.text[:200]}"}

    item = r.json()
    source = item.get("source", {})
    recording_name = item.get("name", "")

    ical_uid = source.get("iCalUid")
    if ical_uid:
        join_url = _join_url_from_ical_uid(ical_uid)
        if join_url:
            result = _download_transcripts(join_url)
            result["recording"] = recording_name
            return result

    title = recording_name.split("-")[0].strip() if "-" in recording_name else recording_name
    return _transcript_by_title(title)


# ── Private — Path C: title + date + owner ────────────────────────────────


def _transcript_by_title(title: str, date: str | None = None, owner: str | None = None) -> dict:
    items = tenant_search(f"{title} Meeting Recording", size=10)
    recordings = [i for i in items if "Recording" in i.get("name", "") or i.get("name", "").endswith(".mp4")]

    if not recordings:
        return {"error": f"No recording found for '{title}'"}

    if owner:
        owner_lower = owner.lower()
        filtered = [
            i
            for i in recordings
            if owner_lower in str(i.get("createdBy", {}).get("user", {}).get("displayName", "")).lower()
            or owner_lower in str(i.get("createdBy", {}).get("user", {}).get("email", "")).lower()
            or owner_lower in str(i.get("parentReference", {}).get("siteId", "")).lower()
        ]
        if filtered:
            recordings = filtered

    item = recordings[0]
    drive_id = item.get("parentReference", {}).get("driveId")
    item_id = item.get("id")

    if drive_id and item_id:
        r = graph_get(f"/drives/{drive_id}/items/{item_id}", beta=True)
        if r.ok:
            source = r.json().get("source", {})
            ical_uid = source.get("iCalUid")
            if ical_uid:
                join_url = _join_url_from_ical_uid(ical_uid)
                if join_url:
                    result = _download_transcripts(join_url)
                    result["recording"] = item.get("name", "")
                    return result

    return {"error": f"Found recording '{item.get('name')}' but could not resolve meeting for transcript"}


# ── Private — Common helpers ──────────────────────────────────────────────


def _join_url_from_ical_uid(ical_uid: str) -> str | None:
    """Look up a calendar event by iCalUId and return its onlineMeeting.joinUrl."""
    r = graph_get("/me/events", params={"$filter": f"iCalUId eq '{ical_uid}'", "$select": "id,onlineMeeting"})
    if not r.ok:
        return None
    events = r.json().get("value", [])
    if not events:
        return None
    om = events[0].get("onlineMeeting")
    if om:
        return om.get("joinUrl")
    return None


def _download_transcripts(join_url: str) -> dict:
    """Given a JoinWebUrl, look up the online meeting and download transcripts."""
    r = graph_get("/me/onlineMeetings", params={"$filter": f"JoinWebUrl eq '{join_url}'"})
    if not r.ok:
        return {"error": f"Meeting lookup failed: {r.text[:200]}"}

    meetings = r.json().get("value", [])
    if not meetings:
        return {"error": "No online meeting found for this join URL"}

    meeting_id = meetings[0]["id"]
    r = graph_get(f"/me/onlineMeetings/{meeting_id}/transcripts")
    if not r.ok:
        return {"error": f"Transcript listing failed: {r.text[:200]}"}

    transcripts = r.json().get("value", [])
    if not transcripts:
        return {"error": "Meeting found but no transcripts available (transcription may not have been enabled)"}

    t = transcripts[0]
    t_id = t["id"]
    r = graph_get(f"/me/onlineMeetings/{meeting_id}/transcripts/{t_id}/content?$format=text/vtt")
    if not r.ok:
        return {"error": f"Transcript download failed: {r.text[:200]}"}

    vtt_content = r.text
    parsed = _parse_vtt(vtt_content)

    return {
        "language": t.get("languageTag", ""),
        "speakers": list({e["speaker"] for e in parsed}),
        "entry_count": len(parsed),
        "transcript": parsed,
    }


_VTT_SPEAKER_RE = re.compile(r"<v ([^>]+)>(.+?)</v>")


def _parse_vtt(vtt: str) -> list[dict]:
    """Parse WebVTT transcript into structured entries with speaker names."""
    entries = []
    lines = vtt.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if "-->" in line:
            parts = line.split("-->")
            start_time = parts[0].strip()
            end_time = parts[1].strip()
            i += 1
            text_lines = []
            while i < len(lines) and lines[i].strip():
                text_lines.append(lines[i].strip())
                i += 1
            full_text = " ".join(text_lines)
            match = _VTT_SPEAKER_RE.search(full_text)
            if match:
                speaker = match.group(1)
                text = match.group(2)
            else:
                speaker = "Unknown"
                text = full_text
            entries.append(
                {
                    "speaker": speaker,
                    "text": text,
                    "start": start_time,
                    "end": end_time,
                }
            )
        i += 1
    return entries


def _resolve_site_id_for_transcript(site_url: str) -> str | None:
    parsed = urllib.parse.urlparse(site_url)
    hostname = parsed.netloc
    site_path = parsed.path.rstrip("/")
    r = graph_get(f"/sites/{hostname}:{site_path}")
    if not r.ok:
        return None
    return r.json().get("id")
