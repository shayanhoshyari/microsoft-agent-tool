# Microsoft Tool — App Design

## What It Does

A command-line tool, `microsoft-tool`, for programmatic access to Microsoft 365, for any organization: SharePoint/OneDrive files, Outlook email and calendar, and Teams meeting transcripts. All access goes through the **Microsoft Graph API**. Agents use it through the `xv-microsoft` skill in `skills/`.

## Architecture

```
agent or terminal → microsoft-tool → Graph API → SharePoint/Outlook/Teams
```

Each organization brings its own Entra ID app registration with the delegated permissions in [Auth Flow](#auth-flow). Nothing about an organization is built in: the app's client ID and tenant ID come from local config, and tenant hosts, sites and email domains come from the user or from Graph.

The package `microsoft_tool` holds one module per service (`sharepoint`, `outlook`, `transcripts`) over a shared `graph` and `auth` layer; the CLI in `__main__.py` only parses arguments and prints. Other code may import the modules directly as a library.

### Running

`bin/microsoft-tool` runs the CLI from the source tree with `uv run --quiet --frozen --no-dev --project <tool folder> microsoft-tool`, so edits are live and nothing is installed; the first run builds `.venv/`. Link it onto `PATH` to call it as `microsoft-tool`: `./install` links it and the skill, `./uninstall` removes them (xiaoverse's `tools/structure/bin/repo-install` exposes the command and the skill through repository-local links). `python -m microsoft_tool` is the same CLI.

### Configuration

`microsoft-tool configure --client-id <id> --tenant-id <id>` writes `config.json` in the state folder, `$XDG_STATE_HOME/microsoft-tool/` (default `~/.local/state/microsoft-tool/`; `MICROSOFT_TOOL_STATE_DIR` overrides it). The folder is mode `0700` and its files `0600`, written atomically (temp file + rename). If the client ID or tenant ID changes, `state.json` is deleted, since tokens belong to one app.

```
$XDG_STATE_HOME/microsoft-tool/
  config.json        # client ID and tenant ID
  state.json         # OAuth tokens (access + refresh)
  integration.json   # optional: organization-specific targets for integration tests
```

Every Graph call goes through `get_token()`, which first reads `config.json`. If it is missing, the command fails with an `AuthError` that names the `configure` command and points to `INSTALL.md`; no sign-in is attempted.

## Commands

Every command prints JSON to stdout, except `download-file`, which prints the local path. Errors go to stderr as `microsoft-tool: <message>` with exit status 1; this includes Graph HTTP errors, auth errors, and a transcript lookup that finds nothing (the library returns `{"error": ...}`). Batch commands exit 0 and report each item's `status` (`failed` for one that failed).

| Command | Arguments | Description |
|---|---|---|
| **Setup** | | |
| `configure` | `--client-id`, `--tenant-id` | Save the Entra ID app. See [Configuration](#configuration) |
| `auth` | | Interactive sign-in in the browser; blocks until the callback or 120 s |
| **SharePoint / OneDrive** | | |
| `search-files` | `QUERY`, `--site-url` | Tenant-wide search by name or content (all OneDrives + SharePoint sites) |
| `list-files` | `[PATH]`, `--site-url` | List files in a folder. `PATH` may be a folder URL/sharing link (resolved via `/shares`) |
| `list-shared-files` | `--shared-by` | List files others have shared with the user |
| `download-file` | `PATH`, `--site-url` | Download a file to a local temp path (binary-safe); prints the path. `PATH` may be a file URL/sharing link (resolved via `/shares`) |
| `upload-file` | `LOCAL_PATH`, `PATH`, `--site-url` | Upload a local file (binary-safe) to `PATH` on the drive |
| **Email** | | |
| `list-emails` | `--folder`, `--top` (10), `--search` | List or search emails. `--search` is free-text across subject, body, and sender (e.g. `from:alice`, `subject:Q3`) |
| `read-email` | `MESSAGE_ID` | Read full email body, plus `attachments` when it has any |
| `read-emails` | `MESSAGE_ID...` | Batch read emails (first 50) |
| `download-attachment` | `MESSAGE_ID`, `FILENAME`, `--path`, `--overwrite` | Save one file attachment to local disk. See [Attachments](#attachments) |
| **Calendar** | | |
| `list-events` | `--start`, `--end`, `--top` (50), `--search`, `--attendee` | List events in a date range |
| `create-event` | `SUBJECT`, `--start`, `--end`, `--required-attendees`, `--optional-attendees`, `--body`, `--timezone`, `--location`, `--recurrence`, `--recurrence-end`, `--number-of-occurrences`, `--days-of-week`, `--all-day`, `--importance`, `--show-as`, `--reminder`, `--categories` | Create a calendar event |
| `update-event` | `EVENT_ID`, `--subject`, `--start`, `--end`, `--required-attendees`, `--optional-attendees`, `--body`, `--timezone`, `--location`, `--all-day`/`--no-all-day`, `--importance`, `--show-as`, `--reminder`, `--categories` | Update an existing event (partial update — no recurrence changes) |
| `delete-event` | `EVENT_ID` | Delete a calendar event |
| `delete-events` | `EVENT_ID...` | Batch delete (first 50) |
| `respond-to-event` | `EVENT_ID`, `--response`, `--comment` | Accept, decline, or tentatively accept |
| `respond-to-events` | `EVENT_ID...`, `--response`, `--comment` | Batch respond (first 50) |
| **Transcripts** | | |
| `get-meeting-transcript` | `--title`, `--url`, `--date`, `--owner` | Get transcript by title, recap URL, or recording URL |

Attendee flags take semicolon-separated emails. `--days-of-week` and `--categories` take several values; `--categories` with none clears them.

## Limits

- Email is read-only: no command sends, changes, moves or deletes mail, and `Mail.Send` is not requested. There is no Teams chat access.
- Batch commands act on the first 50 IDs given.
- Downloads and uploads are capped at 250 MB.
- Event categories are limited to the default color categories (see [Create/Update Event Fields](#createupdate-event-fields)).
- `download-attachment` never replaces an existing file at `--path` without `--overwrite`.

## Auth Flow

Authorization code flow with PKCE via a local HTTP callback server on port 8400.

**Sign-in:** `microsoft-tool auth` generates a PKCE pair, binds the callback server, opens the browser (and prints the sign-in URL, for when it does not open), waits up to 120 seconds for the redirect, exchanges the code and saves the tokens. The callback page tells the user to close the tab and return to the terminal.

**Token lifecycle:** On each `get_token()` call, in order:

1. Return the cached access token if still valid
2. Silently refresh using the stored refresh token, and save the new tokens
3. Otherwise raise `AuthError` naming `microsoft-tool auth`. If a refresh failed, the message starts with the reason (Azure's `error` and `error_description`, e.g. `AADSTS70043` for a conditional-access sign-in frequency limit, or the network error)

No command other than `auth` starts a sign-in.

**Robustness:**

- **Port-busy detection:** If port 8400 is held by another process, `AuthError` reports the process name and PID (via `psutil`).
- **Curl fallback:** For remote/SSH use, `auth` prints that if the browser shows "connection refused" after sign-in, the redirect URL from the address bar can be `curl`ed on the machine running `auth`.
- **Redirect URI:** The app registration must list `http://localhost:8400/callback`; the port is fixed.

**Scopes requested:** `User.Read Files.ReadWrite.All Sites.ReadWrite.All OnlineMeetings.Read OnlineMeetingTranscript.Read.All Mail.ReadWrite Calendars.ReadWrite offline_access`

## SharePoint Operations

All operations use Graph API `/sites/...` and `/drives/...` endpoints. No SharePoint REST API.

**Default drive:** With no `--site-url`, file commands use the user's own OneDrive: `GET /me/drive` → drive ID, fetched once per process and cached (a failed lookup is not cached).

**Site resolution:** With a `--site-url`, `GET /sites/{hostname}:/{sitePath}` → site ID → `GET /sites/{siteId}/drive` → drive ID.

**URL resolution:** When `PATH` is an `http(s)` URL, `download-file` and `list-files` skip site resolution and use `GET /shares/u!{base64url(url)}/driveItem` (`/children` for folders). This works for sharing links, `Doc.aspx` links and plain `webUrl`s, for non-default document libraries, and for files shared individually where the user lacks site-level access (where `/sites/{siteId}/drive` returns 403). `--site-url` is ignored for URLs. Every file result (`search-files`, `list-files`, `list-shared-files`, `upload-file`) returns `path` as the item's `webUrl`, so any returned `path` can be passed back to `download-file` or `list-files` unchanged. `download-file` on a folder fails with a message pointing to `list-files`. `upload-file` takes a destination path relative to the site's default drive.

| Operation | Graph API |
|---|---|
| Search files | `POST /search/query` with KQL (tenant-wide across all OneDrives and SharePoint sites) |
| List files | `GET /drives/{driveId}/root:/{path}:/children` |
| List shared files | `GET /me/drive/sharedWithMe` (filtered client-side by sharer name/email) |
| Download file | `GET /drives/{driveId}/root:/{path}` → `@microsoft.graph.downloadUrl` → direct download |
| Upload file | `PUT /drives/{driveId}/root:/{path}:/content` (binary body, up to 250 MB) |

## Email Operations

| Operation | Graph API |
|---|---|
| List/search emails | `GET /me/mailFolders/{folder}/messages?$top=...&$search=...` |
| Read email | `GET /me/messages/{id}` |
| Batch read | Sequential `GET /me/messages/{id}` for each ID (max 50) |
| List attachments | `GET /me/messages/{id}/attachments?$select=id,name,size,contentType,isInline` |
| Download attachment | `GET /me/messages/{id}/attachments/{attachmentId}/$value` (raw bytes) |

Email is **read-only** — `Mail.Send` is not among the requested scopes.

### Attachments

`read-email` returns Graph's message plus `attachments` when `hasAttachments` is true: a list of `name`, `size` (bytes), `contentType`, `isInline`, never the content. Graph's `hasAttachments` ignores inline images, so a message with only inline images lists none. `read-emails` does not list attachments.

`download-attachment` lists the message's attachments and picks the one whose `name` equals `FILENAME` exactly. It fails before any write, listing the available names, when none matches or several do. Only file attachments (`#microsoft.graph.fileAttachment`) can be saved; an item attachment (an attached email or event) or a reference attachment (a cloud file link) fails with a message saying so. The bytes come from `$value`, so large files are not base64-encoded in JSON. It returns `path` (absolute), `size` (bytes written) and `content_type`. Downloaded content is untrusted data.

Path rules:

- Without `--path`: save to `$TMPDIR/microsoft-tool/outlook/<message_id>/<filename>`, always overwriting. This directory is the tool's own cache.
- With `--path`: `~` is expanded and a relative path is taken from the current directory (the library function itself takes only absolute paths). If it is an existing directory or ends with `/`, save as `<path>/<filename>`; otherwise it is the full file path. Missing parent directories are created. The download is refused if the target exists, unless `--overwrite` is given.
- `<filename>` is the attachment name with `/`, `\` and control characters replaced by `_`, capped at 200 characters (fallback `attachment`, also for `.` and `..`). The message ID gets the same treatment as a directory name.
- Files are written with mode `0600` and created directories with `0700`; content goes to a temporary file in the same directory, then is renamed into place.

## Calendar Operations

| Operation | Graph API |
|---|---|
| List events | `GET /me/calendarView?startDateTime=...&endDateTime=...` |
| Create event | `POST /me/events` |
| Update event | `PATCH /me/events/{id}` (partial update — only send changed fields) |
| Delete event | `DELETE /me/events/{id}` |
| Respond | `POST /me/events/{id}/{accept\|decline\|tentativelyAccept}` |
| Batch respond | Sequential respond calls (max 50) |
| Batch delete | Sequential delete calls (max 50) |

### Create/Update Event Fields

Graph API accepts native JSON structures:

| Field | Graph JSON | Notes |
|---|---|---|
| Subject | `"subject": "..."` | |
| Start/End | `"start": {"dateTime": "...", "timeZone": "..."}` | Windows timezone IDs (IANA names mapped internally) |
| Body | `"body": {"contentType": "text", "content": "..."}` | |
| Attendees | `"attendees": [{"emailAddress": {"address": "..."}, "type": "required"}]` | Semicolon-separated on the command line, split into array |
| Location | `"location": {"displayName": "..."}` | |
| Recurrence | `"recurrence": {"pattern": {...}, "range": {...}}` | See [Recurrence](#recurrence) |
| Importance | `"importance": "low\|normal\|high"` | |
| ShowAs | `"showAs": "free\|tentative\|busy\|oof\|workingElsewhere"` | |
| Reminder | `"reminderMinutesBeforeStart": N` | |
| Categories | `"categories": ["Red", ...]` | Restricted to the default color categories `Blue`, `Green`, `Orange`, `Purple`, `Red`, `Yellow` (no `MailboxSettings` scope to read the user's master list). Replaces existing; `[]` clears |
| AllDay | `"isAllDay": true/false` | |

For `update-event`, only provided fields are sent — Graph supports true partial updates.

### Recurrence

Graph recurrence uses a `pattern` + `range` structure:

```json
{
  "pattern": { "type": "weekly", "interval": 1, "daysOfWeek": ["wednesday", "friday"] },
  "range": { "type": "numbered", "startDate": "2026-12-25", "numberOfOccurrences": 10 }
}
```

- **Pattern types:** `daily`, `weekly`, `monthly`, `yearly`
- **Weekly requires `daysOfWeek`** — if not specified by user, defaults to the start date's day of week
- **Range types:** `noEnd`, `endDate` (with `endDate`), `numbered` (with `numberOfOccurrences`)

### Response Formats

`list-events` returns normalized flat objects:

```json
{
  "id": "AAMk...",
  "subject": "Meeting Title",
  "start": "2026-04-07T18:00:00.0000000",
  "end": "2026-04-07T19:00:00.0000000",
  "organizer_email": "jdoe@contoso.com",
  "location": "Room 101",
  "body_preview": "Agenda: ...",
  "is_all_day": false,
  "response_status": "notResponded",
  "response_requested": true,
  "required_attendees": "alice@contoso.com;bob@contoso.com",
  "optional_attendees": "",
  "importance": "normal",
  "show_as": "busy",
  "reminder": 15,
  "categories": ["Red"]
}
```

## Transcript Operations

Three input modes, all resolving to the same Graph endpoint chain:

```
calendar event → onlineMeeting.joinUrl → /me/onlineMeetings → transcripts → VTT
```

### Path A — Meeting Recap URL

Input: `https://teams.microsoft.com/l/meetingrecap?...&masterICalUid=...`

1. Parse URL → extract `masterICalUid`
2. `GET /me/events?$filter=iCalUId eq '{uid}'` → `onlineMeeting.joinUrl`
3. `GET /me/onlineMeetings?$filter=JoinWebUrl eq '{url}'` → meeting ID
4. `GET /me/onlineMeetings/{id}/transcripts` → list
5. `GET .../transcripts/{id}/content?$format=text/vtt` → VTT with speaker names

### Path B — SharePoint Recording URL

Input: `https://contoso-my.sharepoint.com/.../Recording.mp4`

1. Resolve site → drive → item via Graph
2. `GET /drives/{driveId}/items/{itemId}` (beta) → `source.iCalUid`
3. Calendar lookup → same as Path A steps 2–5

### Path C — Title + Optional Date + Owner

Input: `microsoft-tool get-meeting-transcript --title "Weekly Sync" --owner alice@contoso.com`

1. `POST /search/query` with KQL `{title} Meeting Recording` (tenant-wide)
2. Filter by owner if provided (substring of the recording's `createdBy` name or email, or `parentReference.siteId`)
3. `GET /drives/{driveId}/items/{itemId}` (beta) → `source.iCalUid` → calendar lookup → same as Path A steps 2–5

### VTT Parsing

Transcripts arrive as WebVTT with speaker tags:

```
00:07:10.452 --> 00:07:14.932
<v John Doe>Hello everyone, welcome to the meeting.</v>
```

Parsed into: `{"speaker": "John Doe", "text": "Hello...", "start": "00:07:10.452", "end": "00:07:14.932"}`
