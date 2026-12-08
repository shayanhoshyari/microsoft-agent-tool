# Changelog

## v4.0 (2026-12-07)

A command-line tool plus an agent skill instead of an MCP server.

- **Breaking:** renamed to `microsoft-tool` (package `microsoft_tool`). Every former MCP tool is a `microsoft-tool` command of the same name in kebab-case (`list_events` is `list-events`), printing JSON; errors go to stderr with exit status 1. The skill `skills/xv-microsoft/` tells an agent how to use it
- **Breaking:** the MCP server, `serve`, and the installer that made a venv and registered it with clients (with the `excel` companion) are gone. `bin/microsoft-tool` runs the CLI from the source folder with `uv`
- `./install` links the command into `~/.local/bin/` and the skill for Claude Code, Codex and Antigravity; `./uninstall` removes them
- **Breaking:** config and tokens live in `$XDG_STATE_HOME/microsoft-tool/` (default `~/.local/state/microsoft-tool/`); `MICROSOFT_TOOL_STATE_DIR` overrides it. Move an existing `config.json` and `state.json` there to keep your sign-in
- Commands no longer start a sign-in; without a valid token they fail with a message naming `microsoft-tool auth`
- `download-attachment --path` may be relative to the current directory; the default cache is `$TMPDIR/microsoft-tool/outlook/`
- `python-docx` is a development dependency only

## v3.2 (2026-12-03)

- `read_email` lists a message's attachments (`name`, `size`, `contentType`, `isInline`)
- New `download_attachment` saves an email's file attachment to local disk, by name: to `$TMPDIR/microsoft_mcp/outlook/<message_id>/` by default, or to an absolute `path` (directory or file), refusing to replace an existing file unless `overwrite` is true

## v3.1 (2026-12-03)

- `make install-only` (`scripts/install.py --no-register`) installs the venv without registering with any MCP client; `PROJECT=<dir>` (`--project <dir>`) also adds `microsoft-mcp` (and `excel`, if absent) to `<dir>/.mcp.json`. `make uninstall-only [PROJECT=<dir>]` undoes it

## v3.0 (2026-11-30)

Renamed to `microsoft-mcp` and made generic: any organization can use it with its own Entra ID app.

- **Breaking:** package, CLI and MCP server name are now `microsoft-mcp` (tools are `mcp__microsoft-mcp__*`); install folder is `~/.claude/microsoft_mcp/`
- **Breaking:** the app's client ID and tenant ID are no longer built in. Run `microsoft-mcp configure --client-id ... --tenant-id ...` once; until then tools say so. [INSTALL.md](INSTALL.md) explains registering the app and which permissions it needs
- New `microsoft-mcp` CLI with `configure`, `auth`, and `serve` (`make auth` is gone: sign in with `microsoft-mcp auth`); `make uninstall` removes the registration from every client and deletes the venv, keeping config and tokens
- File tools default to your own OneDrive through `/me/drive` (fetched once per session) instead of a URL built from your sign-in name
- `attendee` and transcript `owner` take full email addresses (owner also matches the recording creator's email)
- Tokens and config are stored readable only by you
- Integration tests take organization-specific targets from `integration.json`; `make test` runs unit tests only

## v2.5 (2026-11-30)

- `download_file` and `list_files` accept any SharePoint/OneDrive URL (sharing link, `Doc.aspx` link, or a `path` returned by another file tool) as `path`. Fixes 403 errors for individually shared files and files outside a site's default document library
- When silent token refresh fails, the sign-in message starts with Azure's reason (e.g. `AADSTS70043` sign-in frequency limit) instead of hiding it
- `create_event` / `update_event` accept `categories` (default Outlook color categories); `list_events` returns them
- `make install` registers the MCP server with Codex as well as Claude Code and Cursor
- `make install` also registers the MCP server with OpenCode
- `make dev` installs pytest, ruff, and ty (dev tools moved to a uv dependency group)

## v2.3 (2026-05-02)

- Two-phase PKCE auth: non-blocking auth flow that returns the sign-in URL to the user instead of hanging
- Stale callback server cleanup: automatically closes leftover servers from interrupted auth attempts
- Port-busy detection with process name/PID via `psutil`
- Curl fallback instructions for remote/SSH users where browser redirect doesn't reach the server
- Auth error messages are now plain text (no ANSI codes) and include the full sign-in URL

## v2.2 (2026-05-02)

- Improved `list_emails` search parameter description with syntax examples (`from:`, `subject:`)

## v2.1 (2026-05-02)

Initial release.

- 16 MCP tools: SharePoint (search/list/download/upload/shared), email (list/read), calendar (CRUD + respond + bulk), transcripts
- Tenant-wide file search via Microsoft Search API
- Automatic browser auth on first use, silent token refresh
- 250 MB file size limit (binary PUT, no base64)
- Advanced weekly recurrence with `days_of_week`
- Meeting transcripts by title, recap URL, or recording URL
