"""Email and calendar operations via Microsoft Graph API."""

import os
import re
import tempfile
from datetime import UTC, datetime, timedelta
from pathlib import Path

from microsoft_tool.graph import graph_delete, graph_get, graph_patch, graph_post

_VALID_RESPONSES = {"accept", "decline", "tentativelyAccept"}
# Default Outlook color categories. Arbitrary names would show uncolored, and
# reading the user's master category list needs MailboxSettings.Read.
EVENT_CATEGORIES = ["Blue", "Green", "Orange", "Purple", "Red", "Yellow"]

# ── Email operations ──────────────────────────────────────────────────────


def list_emails(
    folder: str | None = None,
    top: int = 10,
    search: str | None = None,
) -> list[dict]:
    """List or search emails."""
    folder_path = folder or "Inbox"
    params: dict = {
        "$top": str(top),
        "$select": "id,subject,from,receivedDateTime,bodyPreview,isRead",
    }
    if search:
        params["$search"] = f'"{search}"'
    else:
        params["$orderby"] = "receivedDateTime desc"

    r = graph_get(f"/me/mailFolders/{folder_path}/messages", params=params)
    r.raise_for_status()
    items = r.json().get("value", [])
    return [
        {
            "id": e.get("id", ""),
            "subject": e.get("subject", ""),
            "from": e.get("from", {}).get("emailAddress", {}).get("address", ""),
            "receivedDateTime": e.get("receivedDateTime", ""),
            "bodyPreview": e.get("bodyPreview", ""),
            "isRead": e.get("isRead", ""),
        }
        for e in items
    ]


def read_email(message_id: str) -> dict:
    """Read a full email by ID, listing its attachments (without content) when it has any."""
    r = graph_get(f"/me/messages/{message_id}")
    r.raise_for_status()
    message = r.json()
    if message.get("hasAttachments"):
        message["attachments"] = [
            {
                "name": a.get("name", ""),
                "size": a.get("size", 0),
                "contentType": a.get("contentType", ""),
                "isInline": a.get("isInline", False),
            }
            for a in _list_attachments(message_id)
        ]
    return message


def download_attachment(
    message_id: str,
    filename: str,
    path: str | None = None,
    overwrite: bool = False,
) -> dict:
    """Save one file attachment of an email, selected by name, to local disk."""
    attachments = _list_attachments(message_id)
    matches = [a for a in attachments if a.get("name") == filename]
    if len(matches) != 1:
        names = ", ".join(repr(a.get("name", "")) for a in attachments) or "none"
        problem = "No attachment" if not matches else f"{len(matches)} attachments are"
        raise ValueError(f"{problem} named {filename!r}; attachments: {names}")
    attachment = matches[0]
    kind = attachment.get("@odata.type", "")
    if kind != _FILE_ATTACHMENT:
        what = _ATTACHMENT_KINDS.get(kind, f"a {kind or 'non-file'} attachment")
        raise ValueError(f"{filename!r} is {what}, not a file; only file attachments can be downloaded")

    name = _safe_name(filename, "attachment")
    cache = Path(tempfile.gettempdir()) / "microsoft-tool" / "outlook" / _safe_name(message_id, "message")
    destination = _target(path, cache, name, overwrite)

    r = graph_get(f"/me/messages/{message_id}/attachments/{attachment['id']}/$value")
    r.raise_for_status()
    size = _atomic_write(destination, r.content)
    return {"path": str(destination), "size": size, "content_type": attachment.get("contentType", "")}


def read_emails(message_ids: list[str]) -> dict:
    """Batch read multiple emails by ID."""
    results = []
    for mid in message_ids[:50]:
        try:
            r = graph_get(f"/me/messages/{mid}")
            r.raise_for_status()
            results.append({"id": mid, "status": "success", "data": r.json()})
        except Exception:
            results.append({"id": mid, "status": "failed"})
    return {"results": results}


# ── Calendar operations ───────────────────────────────────────────────────


def list_events(
    start: str | None = None,
    end: str | None = None,
    top: int = 50,
    search: str | None = None,
    attendee: str | None = None,
) -> list[dict]:
    """List calendar events in a date range (includes recurring event instances)."""
    if not start:
        start = datetime.now(UTC).strftime("%Y-%m-%dT00:00:00Z")
    if not end:
        end = (datetime.now(UTC) + timedelta(days=1)).strftime("%Y-%m-%dT23:59:59Z")

    params: dict = {
        "startDateTime": start,
        "endDateTime": end,
        "$top": str(top),
        "$orderby": "start/dateTime desc",
        "$select": "id,subject,start,end,organizer,location,bodyPreview,isAllDay,"
        "responseStatus,responseRequested,attendees,importance,showAs,reminderMinutesBeforeStart,categories",
    }
    r = graph_get("/me/calendarView", params=params)
    r.raise_for_status()
    items = r.json().get("value", [])

    events = [_normalize_event(e) for e in items]

    if search:
        needle = search.lower()
        events = [e for e in events if needle in e["subject"].lower()]

    if attendee:
        needle = attendee.lower()
        events = [
            e
            for e in events
            if needle in str(e["required_attendees"]).lower()
            or needle in str(e["optional_attendees"]).lower()
            or needle in str(e["organizer_email"]).lower()
        ]

    return events


def create_event(
    subject: str,
    start: str,
    end: str,
    required_attendees: str | None = None,
    optional_attendees: str | None = None,
    body: str | None = None,
    timezone: str | None = None,
    location: str | None = None,
    recurrence: str | None = None,
    recurrence_end: str | None = None,
    number_of_occurrences: int | None = None,
    days_of_week: list[str] | None = None,
    is_all_day: bool | None = None,
    importance: str | None = None,
    show_as: str | None = None,
    reminder: int | None = None,
    categories: list[str] | None = None,
) -> dict:
    """Create a calendar event."""
    tz = _to_windows_tz(timezone) if timezone else "Pacific Standard Time"
    payload: dict = {
        "subject": subject,
        "start": {"dateTime": start, "timeZone": tz},
        "end": {"dateTime": end, "timeZone": tz},
    }

    if body:
        payload["body"] = {"contentType": "text", "content": body}
    if required_attendees:
        payload["attendees"] = payload.get("attendees", []) + _parse_attendees(required_attendees, "required")
    if optional_attendees:
        payload["attendees"] = payload.get("attendees", []) + _parse_attendees(optional_attendees, "optional")
    if location:
        payload["location"] = {"displayName": location}
    if is_all_day is not None:
        payload["isAllDay"] = is_all_day
    if importance:
        payload["importance"] = importance.lower()
    if show_as:
        payload["showAs"] = show_as
    if reminder is not None:
        payload["reminderMinutesBeforeStart"] = reminder
    if categories is not None:
        payload["categories"] = _validate_categories(categories)

    if recurrence and recurrence != "none":
        payload["recurrence"] = _build_recurrence(
            recurrence,
            start,
            tz,
            recurrence_end,
            number_of_occurrences,
            days_of_week,
        )

    r = graph_post("/me/events", json=payload)
    r.raise_for_status()
    d = r.json()
    return {
        "status": "created",
        "id": d.get("id", ""),
        "subject": d.get("subject", subject),
    }


def update_event(
    event_id: str,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    required_attendees: str | None = None,
    optional_attendees: str | None = None,
    body: str | None = None,
    timezone: str | None = None,
    location: str | None = None,
    is_all_day: bool | None = None,
    importance: str | None = None,
    show_as: str | None = None,
    reminder: int | None = None,
    categories: list[str] | None = None,
) -> dict:
    """Update an existing calendar event. Only provided fields are changed."""
    tz = _to_windows_tz(timezone) if timezone else None
    payload: dict = {}

    if subject is not None:
        payload["subject"] = subject
    if start is not None:
        payload["start"] = {"dateTime": start, "timeZone": tz or "Pacific Standard Time"}
    if end is not None:
        payload["end"] = {"dateTime": end, "timeZone": tz or "Pacific Standard Time"}
    if body is not None:
        payload["body"] = {"contentType": "text", "content": body}
    if required_attendees is not None or optional_attendees is not None:
        need_current = required_attendees is None or optional_attendees is None
        current = _get_current_attendees(event_id) if need_current else {}
        req = (
            _parse_attendees(required_attendees, "required")
            if required_attendees is not None
            else current.get("required", [])
        )
        opt = (
            _parse_attendees(optional_attendees, "optional")
            if optional_attendees is not None
            else current.get("optional", [])
        )
        payload["attendees"] = req + opt
    if location is not None:
        payload["location"] = {"displayName": location}
    if is_all_day is not None:
        payload["isAllDay"] = is_all_day
    if importance is not None:
        payload["importance"] = importance.lower()
    if show_as is not None:
        payload["showAs"] = show_as
    if reminder is not None:
        payload["reminderMinutesBeforeStart"] = reminder
    if categories is not None:
        payload["categories"] = _validate_categories(categories)

    r = graph_patch(f"/me/events/{event_id}", json=payload)
    r.raise_for_status()
    d = r.json()
    return {
        "status": "updated",
        "id": d.get("id", event_id),
        "subject": d.get("subject", subject or ""),
    }


def respond_to_event(event_id: str, response: str, comment: str | None = None) -> dict:
    """Accept, decline, or tentatively accept a calendar event instance."""
    if response not in _VALID_RESPONSES:
        raise ValueError(f"response must be one of {sorted(_VALID_RESPONSES)}, got {response!r}")

    payload: dict = {"sendResponse": True}
    if comment:
        payload["comment"] = comment

    r = graph_post(f"/me/events/{event_id}/{response}", json=payload)
    r.raise_for_status()
    status_map = {"accept": "accepted", "decline": "declined", "tentativelyAccept": "tentatively_accepted"}
    return {"status": status_map[response], "event_id": event_id}


def delete_event(event_id: str) -> dict:
    """Delete a calendar event."""
    r = graph_delete(f"/me/events/{event_id}")
    r.raise_for_status()
    return {"status": "deleted"}


# ── Bulk operations ───────────────────────────────────────────────────────


def respond_to_events(event_ids: list[str], response: str, comment: str | None = None) -> dict:
    """Batch accept/decline/tentatively accept multiple calendar events."""
    if response not in _VALID_RESPONSES:
        raise ValueError(f"response must be one of {sorted(_VALID_RESPONSES)}, got {response!r}")

    results = []
    for eid in event_ids[:50]:
        try:
            result = respond_to_event(eid, response, comment)
            results.append({"id": eid, "status": result["status"]})
        except Exception:
            results.append({"id": eid, "status": "failed"})
    return {"results": results}


def delete_events(event_ids: list[str]) -> dict:
    """Batch delete multiple calendar events."""
    results = []
    for eid in event_ids[:50]:
        try:
            delete_event(eid)
            results.append({"id": eid, "status": "deleted"})
        except Exception:
            results.append({"id": eid, "status": "failed"})
    return {"results": results}


# ── Private ───────────────────────────────────────────────────────────────

_FILE_ATTACHMENT = "#microsoft.graph.fileAttachment"
_ATTACHMENT_KINDS = {
    "#microsoft.graph.itemAttachment": "an attached email or event",
    "#microsoft.graph.referenceAttachment": "a link to a cloud file",
}
_MAX_FILENAME_CHARS = 200


def _list_attachments(message_id: str) -> list[dict]:
    """List a message's attachments (metadata only, no content)."""
    r = graph_get(
        f"/me/messages/{message_id}/attachments",
        params={"$select": "id,name,size,contentType,isInline"},
    )
    r.raise_for_status()
    return r.json().get("value", [])


def _safe_name(name: str, fallback: str) -> str:
    """Make a remote name safe to use as a single local path component."""
    cleaned = "".join("_" if c in "/\\" or ord(c) < 32 or ord(c) == 127 else c for c in name)
    cleaned = cleaned.strip()[:_MAX_FILENAME_CHARS]
    return cleaned if cleaned and cleaned not in {".", ".."} else fallback


def _target(path: str | None, cache: Path, filename: str, overwrite: bool) -> Path:
    """Resolve where to save a download; the default cache is always overwritten."""
    if path is None:
        return cache / filename
    expanded = os.path.expanduser(path)
    if not os.path.isabs(expanded):
        raise ValueError(f"path must be absolute (after ~ expansion), got {path!r}")
    as_directory = expanded.endswith("/") or os.path.isdir(expanded)
    base = Path(os.path.normpath(expanded))
    resolved = base / filename if as_directory else base
    if os.path.lexists(resolved) and not overwrite:
        raise ValueError(f"{resolved} already exists; pass --overwrite to replace it")
    return resolved


def _make_directories(directory: Path) -> None:
    """Create missing directories with mode 0700."""
    missing: list[Path] = []
    current = directory
    while not current.exists():
        missing.append(current)
        current = current.parent
    for created in reversed(missing):
        created.mkdir(mode=0o700, exist_ok=True)
        os.chmod(created, 0o700)


def _atomic_write(destination: Path, data: bytes) -> int:
    """Write data (mode 0600) to a temp file next to destination, then rename it into place."""
    _make_directories(destination.parent)
    descriptor, temporary = tempfile.mkstemp(dir=destination.parent, prefix=".microsoft-tool-", suffix=".part")
    try:
        with os.fdopen(descriptor, "wb") as handle:
            handle.write(data)
        os.chmod(temporary, 0o600)
        os.replace(temporary, destination)
    except BaseException:
        Path(temporary).unlink(missing_ok=True)
        raise
    return len(data)


_IANA_TO_WINDOWS_TZ: dict[str, str] = {
    "America/Los_Angeles": "Pacific Standard Time",
    "America/Denver": "Mountain Standard Time",
    "America/Chicago": "Central Standard Time",
    "America/New_York": "Eastern Standard Time",
    "America/Anchorage": "Alaskan Standard Time",
    "Pacific/Honolulu": "Hawaiian Standard Time",
    "America/Phoenix": "US Mountain Standard Time",
    "America/Toronto": "Eastern Standard Time",
    "America/Vancouver": "Pacific Standard Time",
    "Europe/London": "GMT Standard Time",
    "Europe/Paris": "Romance Standard Time",
    "Europe/Berlin": "W. Europe Standard Time",
    "Europe/Amsterdam": "W. Europe Standard Time",
    "Asia/Tokyo": "Tokyo Standard Time",
    "Asia/Shanghai": "China Standard Time",
    "Asia/Kolkata": "India Standard Time",
    "Asia/Dubai": "Arabian Standard Time",
    "Australia/Sydney": "AUS Eastern Standard Time",
    "UTC": "UTC",
    "US/Pacific": "Pacific Standard Time",
    "US/Mountain": "Mountain Standard Time",
    "US/Central": "Central Standard Time",
    "US/Eastern": "Eastern Standard Time",
    "US/Hawaii": "Hawaiian Standard Time",
}

_HTML_TAG_RE = re.compile(r"<[^>]+>")

_DAY_MAP: dict[str, str] = {
    "mon": "monday",
    "monday": "monday",
    "tue": "tuesday",
    "tuesday": "tuesday",
    "wed": "wednesday",
    "wednesday": "wednesday",
    "thu": "thursday",
    "thursday": "thursday",
    "fri": "friday",
    "friday": "friday",
    "sat": "saturday",
    "saturday": "saturday",
    "sun": "sunday",
    "sunday": "sunday",
}


def _to_windows_tz(tz: str) -> str:
    return _IANA_TO_WINDOWS_TZ.get(tz, tz)


def _strip_html(text: str) -> str:
    return _HTML_TAG_RE.sub("", text).strip()


def _normalize_event(e: dict) -> dict:
    attendees = e.get("attendees", [])
    required = ";".join(a.get("emailAddress", {}).get("address", "") for a in attendees if a.get("type") == "required")
    optional = ";".join(a.get("emailAddress", {}).get("address", "") for a in attendees if a.get("type") == "optional")
    response_status = e.get("responseStatus", {})

    return {
        "id": e.get("id", ""),
        "subject": e.get("subject", ""),
        "start": e.get("start", {}).get("dateTime", ""),
        "end": e.get("end", {}).get("dateTime", ""),
        "organizer_email": e.get("organizer", {}).get("emailAddress", {}).get("address", ""),
        "location": e.get("location", {}).get("displayName", ""),
        "body_preview": _strip_html(str(e.get("bodyPreview", "")))[:200],
        "is_all_day": e.get("isAllDay", False),
        "response_status": _normalize_response_type(response_status.get("response", "")),
        "response_requested": bool(e.get("responseRequested", False)),
        "required_attendees": required,
        "optional_attendees": optional,
        "importance": e.get("importance", "normal"),
        "show_as": e.get("showAs", ""),
        "reminder": e.get("reminderMinutesBeforeStart", ""),
        "categories": e.get("categories", []),
    }


_RESPONSE_TYPE_MAP: dict[str, str] = {
    "organizer": "organizer",
    "accepted": "accepted",
    "tentativelyAccepted": "tentativelyAccepted",
    "declined": "declined",
    "notResponded": "notResponded",
    "none": "none",
}


def _validate_categories(categories: list[str]) -> list[str]:
    invalid = [c for c in categories if c not in EVENT_CATEGORIES]
    if invalid:
        raise ValueError(f"categories must be from {EVENT_CATEGORIES}, got {invalid!r}")
    return categories


def _normalize_response_type(raw: str) -> str:
    return _RESPONSE_TYPE_MAP.get(raw, raw.lower() if raw else "unknown")


def _parse_attendees(semicolon_list: str, attendee_type: str) -> list[dict]:
    return [
        {"emailAddress": {"address": a.strip()}, "type": attendee_type} for a in semicolon_list.split(";") if a.strip()
    ]


def _get_current_attendees(event_id: str) -> dict:
    """Fetch current attendees for an event, grouped by type."""
    r = graph_get(f"/me/events/{event_id}", params={"$select": "attendees"})
    if not r.ok:
        return {}
    attendees = r.json().get("attendees", [])
    return {
        "required": [a for a in attendees if a.get("type") == "required"],
        "optional": [a for a in attendees if a.get("type") == "optional"],
    }


def _build_recurrence(
    pattern: str,
    start: str,
    _timezone: str,
    recurrence_end: str | None,
    number_of_occurrences: int | None,
    days_of_week: list[str] | None,
) -> dict:
    """Build a Graph API recurrence object."""
    start_date = start.split("T")[0]

    recurrence_pattern: dict = {"type": pattern, "interval": 1}

    if pattern == "weekly":
        if days_of_week:
            recurrence_pattern["daysOfWeek"] = [
                _DAY_MAP.get(d.lower().strip(), d.lower().strip()) for d in days_of_week
            ]
        else:
            from datetime import date

            d = date.fromisoformat(start_date)
            recurrence_pattern["daysOfWeek"] = [d.strftime("%A").lower()]

    recurrence_range: dict = {"type": "noEnd", "startDate": start_date}
    if recurrence_end:
        recurrence_range = {"type": "endDate", "startDate": start_date, "endDate": recurrence_end.split("T")[0]}
    elif number_of_occurrences:
        recurrence_range = {"type": "numbered", "startDate": start_date, "numberOfOccurrences": number_of_occurrences}

    return {"pattern": recurrence_pattern, "range": recurrence_range}
