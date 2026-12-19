"""CLI and module entry point: `microsoft-tool <command>`. See src/DESIGN.md#commands."""

import argparse
import json
import os
import sys
from collections.abc import Callable

import requests

from microsoft_tool import auth, outlook, sharepoint, transcripts
from microsoft_tool.auth import AuthError

RESPONSES = ["accept", "decline", "tentativelyAccept"]


def build_parser() -> argparse.ArgumentParser:
    """The argument parser for every command; each subparser sets `run`, a function of the parsed args."""
    parser = argparse.ArgumentParser(
        epilog="Agents: load the xv-microsoft skill first; it is the usage guide.",
        prog="microsoft-tool",
        description="Microsoft 365 through the Graph API: SharePoint/OneDrive files, Outlook mail and calendar,"
        " Teams meeting transcripts. Prints JSON; errors go to stderr with exit status 1.",
    )
    commands = parser.add_subparsers(dest="command", required=True, metavar="COMMAND")

    def command(name: str, help: str, run: Callable[[argparse.Namespace], object]) -> argparse.ArgumentParser:
        sub = commands.add_parser(name, help=help, description=help)
        sub.set_defaults(run=run)
        return sub

    # Setup
    sub = command("configure", "Save your Entra ID app's client ID and tenant ID", _configure)
    sub.add_argument("--client-id", required=True, help="Application (client) ID")
    sub.add_argument("--tenant-id", required=True, help="Directory (tenant) ID, or a domain like contoso.com")
    command("auth", "Sign in in the browser and save the tokens (waits up to 2 minutes)", _auth)

    # SharePoint / OneDrive
    sub = command(
        "search-files",
        "Tenant-wide search for files by name or content (all OneDrives and SharePoint sites)",
        lambda a: sharepoint.search_files(query=a.query, site_url=a.site_url),
    )
    sub.add_argument("query")
    _site_url(sub)
    sub = command(
        "list-files",
        "List files in a SharePoint/OneDrive folder",
        lambda a: sharepoint.list_files(path=a.path, site_url=a.site_url),
    )
    sub.add_argument(
        "path",
        nargs="?",
        help="Folder URL or sharing link (preferred), or folder path relative to the site's default drive"
        " (default: the drive root)",
    )
    _site_url(sub)
    sub = command(
        "list-shared-files",
        "List files others have shared with you",
        lambda a: sharepoint.list_shared_files(shared_by=a.shared_by),
    )
    sub.add_argument("--shared-by", help="Filter by sharer name or email")
    sub = command(
        "download-file",
        "Download a file to a local temp path and print the path (binary-safe, up to 250 MB)",
        lambda a: _Text(sharepoint.download_file(path=a.path, site_url=a.site_url)),
    )
    sub.add_argument(
        "path",
        help="File URL or sharing link, e.g. a search-files result path (preferred), or file path relative to the"
        " site's default drive",
    )
    _site_url(sub)
    sub = command(
        "upload-file",
        "Upload a local file to SharePoint/OneDrive (binary-safe, up to 250 MB); replaces a file at that path",
        lambda a: sharepoint.upload_file(path=a.path, local_path=a.local_path, site_url=a.site_url),
    )
    sub.add_argument("local_path", help="Local file to upload")
    sub.add_argument("path", help="Destination path relative to the drive root, including the file name")
    _site_url(sub)

    # Email (read-only)
    sub = command(
        "list-emails",
        "List or search emails, newest first",
        lambda a: outlook.list_emails(folder=a.folder, top=a.top, search=a.search),
    )
    sub.add_argument("--folder", help="Mail folder (default: Inbox)")
    sub.add_argument("--top", type=int, default=10, help="Max results (default: 10)")
    sub.add_argument("--search", help="Free-text search across subject, body and sender, e.g. 'from:alice'")
    sub = command(
        "read-email",
        "Read one email in full; lists its attachments (name, size, type) when it has any",
        lambda a: outlook.read_email(a.message_id),
    )
    sub.add_argument("message_id", help="Message ID from list-emails")
    sub = command(
        "read-emails",
        "Read several emails in full (first 50 IDs); does not list attachments",
        lambda a: outlook.read_emails(message_ids=a.message_ids),
    )
    sub.add_argument("message_ids", nargs="+", metavar="message_id")
    sub = command(
        "download-attachment",
        "Save one file attachment of an email to local disk; prints path, size, content_type",
        lambda a: outlook.download_attachment(
            message_id=a.message_id, filename=a.filename, path=_absolute(a.path), overwrite=a.overwrite
        ),
    )
    sub.add_argument("message_id", help="Message ID from list-emails")
    sub.add_argument("filename", help="Attachment name, exactly as read-email lists it")
    sub.add_argument(
        "--path",
        help="Existing directory (or ending in /) to save under the attachment name, or a full file path"
        " (default: $TMPDIR/microsoft-tool/outlook/<message_id>/, overwritten)",
    )
    sub.add_argument("--overwrite", action="store_true", help="Replace an existing file at --path")

    # Calendar
    sub = command(
        "list-events",
        "List calendar events in a date range, recurring instances included",
        lambda a: outlook.list_events(start=a.start, end=a.end, top=a.top, search=a.search, attendee=a.attendee),
    )
    sub.add_argument("--start", help="Start, ISO 8601 (default: today 00:00 UTC)")
    sub.add_argument("--end", help="End, ISO 8601 (default: tomorrow 23:59 UTC)")
    sub.add_argument("--top", type=int, default=50, help="Max events (default: 50)")
    sub.add_argument("--search", help="Subject contains this (case-insensitive)")
    sub.add_argument("--attendee", help="An attendee or the organizer email contains this (case-insensitive)")

    sub = command("create-event", "Create a calendar event", _create_event)
    sub.add_argument("subject")
    sub.add_argument("--start", required=True, help="Start, ISO 8601, e.g. 2026-12-25T10:00:00")
    sub.add_argument("--end", required=True, help="End, ISO 8601")
    _event_fields(sub, all_day_off=False)
    sub.add_argument("--recurrence", choices=["none", "daily", "weekly", "monthly", "yearly"], help="Repeat pattern")
    sub.add_argument("--recurrence-end", help="Last date of the recurrence, ISO 8601")
    sub.add_argument("--number-of-occurrences", type=int, help="Number of occurrences (instead of --recurrence-end)")
    sub.add_argument(
        "--days-of-week", nargs="+", metavar="DAY", help="Days for weekly recurrence, e.g. wednesday friday"
    )

    sub = command("update-event", "Update an event; only the fields given change (no recurrence changes)", _update)
    sub.add_argument("event_id", help="Event ID from list-events")
    sub.add_argument("--subject")
    sub.add_argument("--start", help="Start, ISO 8601")
    sub.add_argument("--end", help="End, ISO 8601")
    _event_fields(sub, all_day_off=True)

    sub = command("delete-event", "Delete a calendar event", lambda a: outlook.delete_event(a.event_id))
    sub.add_argument("event_id", help="Event ID from list-events")
    sub = command(
        "delete-events",
        "Delete several calendar events (first 50 IDs)",
        lambda a: outlook.delete_events(event_ids=a.event_ids),
    )
    sub.add_argument("event_ids", nargs="+", metavar="event_id")
    sub = command(
        "respond-to-event",
        "Accept, decline or tentatively accept an event; the organizer is notified",
        lambda a: outlook.respond_to_event(event_id=a.event_id, response=a.response, comment=a.comment),
    )
    sub.add_argument("event_id", help="Event ID from list-events")
    _response(sub)
    sub = command(
        "respond-to-events",
        "Respond to several events (first 50 IDs); the organizers are notified",
        lambda a: outlook.respond_to_events(event_ids=a.event_ids, response=a.response, comment=a.comment),
    )
    sub.add_argument("event_ids", nargs="+", metavar="event_id")
    _response(sub)

    # Transcripts
    sub = command(
        "get-meeting-transcript",
        "Get a Teams meeting transcript by title, meeting recap URL or recording URL",
        _transcript,
    )
    sub.add_argument("--title", help="Meeting title (or part of it)")
    sub.add_argument("--url", help="Teams meetingrecap URL or SharePoint recording URL")
    sub.add_argument("--date", help="Meeting date, ISO 8601, to narrow a title search")
    sub.add_argument("--owner", help="Organizer name or email, to narrow a title search")
    return parser


def main(argv: list[str] | None = None) -> None:
    args = build_parser().parse_args(argv)
    try:
        result = args.run(args)
    except (AuthError, ValueError, RuntimeError, OSError, requests.RequestException) as exc:
        print(f"microsoft-tool: {_describe(exc)}", file=sys.stderr)
        raise SystemExit(1) from exc
    if isinstance(result, _Text):
        print(result.text)
    elif result is not None:
        print(json.dumps(result, indent=2, ensure_ascii=False))


# ── Private ───────────────────────────────────────────────────────────────


class _Text:
    """A command result printed as plain text instead of JSON."""

    def __init__(self, text: str) -> None:
        self.text = text


def _configure(args: argparse.Namespace) -> None:
    path = auth.configure(args.client_id, args.tenant_id)
    print(f"Saved {path}")
    print("Next: microsoft-tool auth")


def _auth(_args: argparse.Namespace) -> None:
    state = auth.authenticate_interactive()
    print(f"Signed in; tokens saved in {auth.config_dir()}.")
    if not state.get("refresh_token"):
        print("Warning: no refresh token received; you may need to sign in again within the hour.")


def _create_event(a: argparse.Namespace) -> dict:
    return outlook.create_event(
        subject=a.subject,
        start=a.start,
        end=a.end,
        recurrence=a.recurrence,
        recurrence_end=a.recurrence_end,
        number_of_occurrences=a.number_of_occurrences,
        days_of_week=a.days_of_week,
        **_event_kwargs(a),
    )


def _update(a: argparse.Namespace) -> dict:
    return outlook.update_event(event_id=a.event_id, subject=a.subject, start=a.start, end=a.end, **_event_kwargs(a))


def _transcript(a: argparse.Namespace) -> dict:
    result = transcripts.get_meeting_transcript(title=a.title, url=a.url, date=a.date, owner=a.owner)
    if "error" in result:
        raise RuntimeError(result["error"])
    return result


def _event_kwargs(a: argparse.Namespace) -> dict:
    return {
        "required_attendees": a.required_attendees,
        "optional_attendees": a.optional_attendees,
        "body": a.body,
        "timezone": a.timezone,
        "location": a.location,
        "is_all_day": a.all_day,
        "importance": a.importance,
        "show_as": a.show_as,
        "reminder": a.reminder,
        "categories": a.categories,
    }


def _event_fields(sub: argparse.ArgumentParser, *, all_day_off: bool) -> None:
    replaces = " (replaces existing)" if all_day_off else ""
    sub.add_argument("--required-attendees", metavar="EMAILS", help=f"Semicolon-separated emails{replaces}")
    sub.add_argument("--optional-attendees", metavar="EMAILS", help=f"Semicolon-separated emails{replaces}")
    sub.add_argument("--body", help="Description, plain text")
    sub.add_argument(
        "--timezone",
        help="e.g. US/Pacific, Europe/London, or a Windows ID like 'Pacific Standard Time' (the default)",
    )
    sub.add_argument("--location")
    if all_day_off:
        sub.add_argument("--all-day", action=argparse.BooleanOptionalAction, default=None, help="All-day event")
    else:
        sub.add_argument("--all-day", action="store_true", default=None, help="All-day event")
    sub.add_argument("--importance", choices=["Low", "Normal", "High"])
    sub.add_argument("--show-as", help="free, tentative, busy, oof or workingElsewhere")
    sub.add_argument("--reminder", type=int, metavar="MINUTES", help="Reminder, minutes before the start")
    sub.add_argument(
        "--categories",
        nargs="*",
        choices=outlook.EVENT_CATEGORIES,
        metavar="CATEGORY",
        help=f"Color categories, from {', '.join(outlook.EVENT_CATEGORIES)}; replaces existing, none clears",
    )


def _site_url(sub: argparse.ArgumentParser) -> None:
    sub.add_argument("--site-url", help="SharePoint site URL (default: your OneDrive)")


def _response(sub: argparse.ArgumentParser) -> None:
    sub.add_argument("--response", required=True, choices=RESPONSES)
    sub.add_argument("--comment", help="Message to the organizer")


def _absolute(path: str | None) -> str | None:
    """Resolve a --path against the current directory, keeping a trailing / (it marks a directory)."""
    if path is None:
        return None
    expanded = os.path.expanduser(path)
    absolute = os.path.abspath(expanded)
    return absolute + "/" if expanded.endswith("/") and not absolute.endswith("/") else absolute


def _describe(exc: Exception) -> str:
    """The error message, with Graph's error body for an HTTP error."""
    if isinstance(exc, requests.HTTPError) and exc.response is not None:
        return f"{exc}\n{exc.response.text[:1000]}"
    return str(exc)


if __name__ == "__main__":
    main()
