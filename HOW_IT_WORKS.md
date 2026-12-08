# How It Works

## Architecture

```
agent or terminal → microsoft-tool → Microsoft Graph API → SharePoint / Outlook / Teams
```

Each command is a short-lived local process. It makes direct HTTPS calls to `https://graph.microsoft.com/v1.0/...` using an OAuth access token and prints the result as JSON. A coding agent learns the commands from the `xv-microsoft` skill in `skills/`.

## Authentication

The tool signs in through your organization's own Entra ID app registration, whose client ID
and tenant ID you save once with `microsoft-tool configure` (see [INSTALL.md](INSTALL.md)). It uses
the OAuth 2.0 authorization code flow with PKCE, so the app needs no client secret:

1. **Sign-in:** `microsoft-tool auth` opens your browser for Microsoft sign-in and prints the sign-in URL. If the browser doesn't open (e.g. SSH), use the URL directly.
2. **Token storage:** Access and refresh tokens are saved to `~/.local/state/microsoft-tool/state.json` (under `$XDG_STATE_HOME` if set), readable only by you
3. **Silent refresh:** On each command, the tool checks token expiry and refreshes automatically using the stored refresh token
4. **Re-auth:** If the refresh token expires or your organization's sign-in policy requires it, commands fail with a message that says why the silent refresh failed and names `microsoft-tool auth`
5. **Remote/SSH users:** If the browser shows "connection refused" after sign-in, copy the full URL from the address bar and run `curl "<url>"` on the machine running `microsoft-tool auth`

## Permissions

| Scope | Purpose |
|---|---|
| `User.Read` | User profile |
| `Files.ReadWrite.All` | SharePoint/OneDrive file operations |
| `Sites.ReadWrite.All` | SharePoint site access |
| `OnlineMeetings.Read` | Meeting lookup |
| `OnlineMeetingTranscript.Read.All` | Transcript download |
| `Mail.ReadWrite` | Email read (no `Mail.Send`) |
| `Calendars.ReadWrite` | Calendar CRUD |

All permissions are **delegated** — the app acts on behalf of the signed-in user and can only access what that user themselves can access. It has no application-level permissions and cannot access another user's data beyond what the user already has access to.

**Notable omissions:** `Mail.Send` (no sending email) and `Chat.Read` (no Teams chat access).

## What It Can Do

| Area | Capabilities |
|---|---|
| **SharePoint/OneDrive** | Search, list, download, upload files |
| **Email** | List and read emails, save attachments to local disk (read-only) |
| **Calendar** | List, create, update, delete, respond to events. Advanced recurrence (specific days of week). Bulk operations. |
| **Transcripts** | Get meeting transcripts by title, recap URL, or recording URL |
