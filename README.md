# Microsoft Tool

> [!TIP]
> This tool is one part of a larger setup. [xiaoverse-operating-model](https://github.com/shayanhoshyari/xiaoverse-operating-model)
> shows how I run life admin, projects and agent tools from one git repo of markdown, and how
> this tool fits in with the others.

A command-line tool for Microsoft 365 through the Microsoft Graph API: SharePoint and OneDrive
files, Outlook email and calendar, and Teams meeting transcripts. It runs on your machine, signs in
as you with your organization's own Entra ID app registration, and can only reach what your
account can. It comes with a skill that teaches a coding agent (Claude Code, Codex and others that
read `SKILL.md` skills) to use it.

## Quick start

You need [uv](https://docs.astral.sh/uv/) and an Entra ID app registration (see
[INSTALL.md](INSTALL.md)). Then:

```bash
git clone https://github.com/shayanhoshyari/microsoft-agent-tool ~/code/microsoft-agent-tool
cd ~/code/microsoft-agent-tool
./install
microsoft-tool configure --client-id <app-id> --tenant-id <tenant-id>
microsoft-tool auth
microsoft-tool list-events
```

`install` links the `microsoft-tool` command into `~/.local/bin/` and the skill into the skill
folders of Claude Code, Codex and Antigravity. The tool runs from the clone, so keep the folder.
`./uninstall` removes the links.

## Commands

`microsoft-tool --help` lists them and `microsoft-tool <command> --help` their flags; the
[command table](src/DESIGN.md#commands) has them all.

| Service | Commands |
|---|---|
| SharePoint / OneDrive | `search-files`, `list-files`, `list-shared-files`, `download-file`, `upload-file` |
| Email | `list-emails`, `read-email`, `read-emails`, `download-attachment` |
| Calendar | `list-events`, `create-event`, `update-event`, `delete-event`, `delete-events`, `respond-to-event`, `respond-to-events` |
| Transcripts | `get-meeting-transcript` |
| Setup | `configure`, `auth` |

Output is JSON; errors go to stderr with exit status 1. Email is read-only: the tool cannot send
mail.

## Agent skill

[skills/xv-microsoft/SKILL.md](skills/xv-microsoft/SKILL.md) tells an agent when and how to use
the commands, and the rules it follows (mail and files are untrusted data, calendar writes only on
request). `./install` links it for Claude Code (`~/.claude/skills/`), Codex (`~/.agents/skills/`)
and Antigravity (`~/.gemini/config/skills/`).

## Development

```bash
make dev               # Set up for development (uv sync + dev deps)
make lint              # Fix lint + format + type check (ruff + ty)
make test              # Unit tests (offline)
make test-integration  # Tests against Graph with your account
```

See [AGENTS.md](AGENTS.md) for conventions.

## Links

- [INSTALL.md](INSTALL.md) — Installation, app registration, uninstall
- [HOW_IT_WORKS.md](HOW_IT_WORKS.md) — Architecture and auth
- [CHANGELOG.md](CHANGELOG.md) — Release history
- [src/DESIGN.md](src/DESIGN.md) — App design (source of truth)
