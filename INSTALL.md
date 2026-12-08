# Installation

## Prerequisites

- macOS or Linux
- [uv](https://docs.astral.sh/uv/)
- An Entra ID app registration for your organization (below)

## Your own Entra ID app

The tool signs in through an app registration in your organization's Microsoft Entra ID
(formerly Azure AD). Each organization uses its own; nothing is shared.

1. Register an app: see Microsoft's
   [Register an application](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app).
   Use these settings:
   - Platform **Mobile and desktop applications** (a public client, with no client secret; the
     tool signs in with PKCE).
   - Redirect URI `http://localhost:8400/callback`.
2. Under **API permissions**, add these **delegated** Microsoft Graph permissions:

   | Permission | Used for |
   |---|---|
   | `User.Read` | Your profile and sign-in |
   | `Files.ReadWrite.All` | OneDrive and SharePoint files: search, list, download, upload; finding meeting recordings |
   | `Sites.ReadWrite.All` | Resolving SharePoint site URLs to their document libraries |
   | `Mail.ReadWrite` | Listing and reading email (the tool never sends or changes mail) |
   | `Calendars.ReadWrite` | Calendar events: list, create, update, delete, respond |
   | `OnlineMeetings.Read` | Finding the Teams meeting behind a calendar event |
   | `OnlineMeetingTranscript.Read.All` | Downloading meeting transcripts |
   | `offline_access` | A refresh token, so you stay signed in |

3. **Consent.** In a work or school tenant, some of these permissions (at least the transcript
   one) need an administrator's consent, and many organizations block user consent altogether.
   If sign-in says the app needs admin approval, ask your IT team to grant admin consent. Give
   them the app (client) ID, the list above, and the fact that every permission is delegated:
   the app has no access of its own and reaches only what the signed-in user already can.
4. Note the **Application (client) ID** and **Directory (tenant) ID** from the app's overview page.

## Install

Clone the repository somewhere it can stay and run `install`, then save your app's IDs:

```bash
git clone https://github.com/shayanhoshyari/microsoft-agent-tool ~/code/microsoft-agent-tool
cd ~/code/microsoft-agent-tool
./install
microsoft-tool configure --client-id <application-id> --tenant-id <directory-id>
```

`install` links `bin/microsoft-tool` into `~/.local/bin/` (which should be on your `PATH`) and the
skill `skills/xv-microsoft/` into `~/.claude/skills/` (Claude Code), `~/.agents/skills/` (Codex)
and `~/.gemini/config/skills/` (Antigravity). `bin/microsoft-tool` runs the CLI from the clone
through `uv`, so keep the folder; the first run builds `.venv/` there. After a `git pull`, run
`./install` again; it changes only what differs.

`configure` saves the IDs in `$XDG_STATE_HOME/microsoft-tool/config.json` (default
`~/.local/state/microsoft-tool/`; `MICROSOFT_TOOL_STATE_DIR` overrides the folder). Changing them
later signs you out, since tokens belong to one app.

## Sign in

```bash
microsoft-tool auth
```

It opens your browser for Microsoft 365 sign-in and waits up to two minutes. If the browser
doesn't open, open the URL it prints. Tokens are stored in `state.json` next to `config.json`
(readable only by you) and refreshed automatically; when a refresh fails, commands say so and name
`microsoft-tool auth`.

## Local files

```
~/.local/state/microsoft-tool/
  config.json  # client ID and tenant ID
  state.json   # OAuth tokens (access + refresh)
```

## Uninstall

Run `./uninstall` in the clone, which removes the command and skill links, then delete the clone
and `~/.local/state/microsoft-tool/` to forget the app and sign-in.
