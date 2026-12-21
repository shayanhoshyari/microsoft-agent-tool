# /// script
# requires-python = ">=3.12"
# dependencies = []
# ///
"""
Make the tool in this folder available on this machine, to Claude Code, Codex and Antigravity
(agy). ./install runs this script. The tool runs from this folder, so keep it; re-run after
pulling a change that adds or removes a command, skill, MCP server or daemon. ./uninstall
(./install --uninstall) undoes it.

  bin/<cmd>               linked to ~/.local/bin/<cmd>
  skills/<name>/          linked to ~/.claude/skills/<name>, ~/.agents/skills/<name> (Codex)
                          and ~/.gemini/config/skills/<name> (Antigravity)
  mcp/<server>.json       registered as MCP server <server> with each harness whose CLI is on
                          PATH and whose config folder exists: Claude Code at user scope, Codex,
                          Antigravity. The file is {"command": ..., "args": [...], "env": {...}};
                          a bare command that is one of the bin/ commands is registered as
                          ~/.local/bin/<cmd>, so it does not depend on the harness's PATH.
  launchd/<label>.plist   a LaunchAgent template; its placeholders {{HOME}}, {{DIR}} (this
                          folder), {{REPO}} (--repo), {{UV}} and {{PATH}} (the folders of uv and
                          claude, then the system ones) are filled in, and the result is copied to
                          ~/Library/LaunchAgents/<label>.plist and loaded. It is reloaded only
                          when the file changed or the job is not loaded.

A link of the same name as one it makes is repointed here; a link that points into this folder
but is no longer wanted is removed. Real files and folders, and other links, are never touched.
An MCP registration is changed only when it differs from the file.

--uninstall reverses it: it unloads and deletes the LaunchAgents, unregisters each MCP server
whose entry is the one install writes or whose command lies in this folder, and removes the
links that point into this folder. Anything else is left alone.

It runs none of the tool's own scripts: any one-time setup (a sign-in, say) is in README.md.
Safe to re-run. HOME is honoured; --no-mcp and --no-launchd leave the harness configs and launchd
alone, for trying it against a temporary HOME.
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parents[1]  # the tool folder
HOME = Path.home()
BIN_DST = HOME / ".local" / "bin"
SKILL_DSTS = [
    HOME / ".claude" / "skills",
    HOME / ".agents" / "skills",  # Codex
    HOME / ".gemini" / "config" / "skills",  # Antigravity
]
LAUNCHD_DST = HOME / "Library" / "LaunchAgents"
SYSTEM_PATH = ["/usr/bin", "/bin", "/usr/sbin", "/sbin"]

Spec = dict[str, Any]  # an MCP server entry: {"command": str, "args": [str], "env": {str: str}}

changed = False
errors: list[str] = []


def say(msg: str) -> None:
    global changed
    changed = True
    print(msg)


def error(msg: str) -> None:
    errors.append(msg)
    print(f"error: {msg}", file=sys.stderr)


# ---- what this folder has ------------------------------------------------------------------


def wanted_bins() -> dict[str, Path]:
    return {cmd.name: cmd for cmd in sorted((HERE / "bin").glob("*"))}


def wanted_skills() -> dict[str, Path]:
    return {s.name: s for s in sorted((HERE / "skills").glob("*")) if (s / "SKILL.md").is_file()}


def wanted_servers() -> dict[str, Spec]:
    bins = wanted_bins()
    servers: dict[str, Spec] = {}
    for spec_file in sorted((HERE / "mcp").glob("*.json")):
        try:
            spec = json.loads(spec_file.read_text())
            command, args, env = spec["command"], list(spec.get("args", [])), dict(spec.get("env", {}))
        except (ValueError, KeyError, TypeError) as e:
            error(f"{spec_file}: {e!r}")
            continue
        if "/" not in command and command in bins:
            command = str(BIN_DST / command)
        servers[spec_file.stem] = {"command": command, "args": args, "env": env}
    return servers


def templates() -> list[Path]:
    return sorted((HERE / "launchd").glob("*.plist"))


def points_here(path: str | Path) -> bool:
    """Whether path (a link target or a command) lies in this folder, before or after resolving."""
    p = Path(os.path.normpath(path))
    return p.is_absolute() and (p.is_relative_to(HERE) or Path(os.path.realpath(p)).is_relative_to(HERE))


def link_points_here(link_path: Path) -> bool:
    return points_here(link_path.parent / os.readlink(link_path))


# ---- links -----------------------------------------------------------------------------------


def link(src: Path, dst: Path) -> None:
    """Point dst at src, replacing an old symlink but never a real file or folder."""
    if dst.is_symlink():
        if os.readlink(dst) == str(src):
            return
        dst.unlink()
    elif dst.exists():
        error(f"{dst} exists and is not a symlink; not linking {src}")
        return
    dst.symlink_to(src)
    say(f"linked {dst} -> {src}")


def sync_links(folder: Path, wanted: dict[str, Path]) -> None:
    if not wanted and not folder.is_dir():
        return
    folder.mkdir(parents=True, exist_ok=True)
    for name, src in wanted.items():
        link(src, folder / name)
    for entry in sorted(folder.iterdir()):
        if entry.is_symlink() and entry.name not in wanted and link_points_here(entry):
            target = os.readlink(entry)
            entry.unlink()
            say(f"removed stale link {entry} -> {target}")


def remove_links() -> None:
    for folder in [BIN_DST, *SKILL_DSTS]:
        if not folder.is_dir():
            continue
        for entry in sorted(folder.iterdir()):
            if entry.is_symlink() and link_points_here(entry):
                target = os.readlink(entry)
                entry.unlink()
                say(f"removed link {entry} -> {target}")


# ---- MCP servers -----------------------------------------------------------------------------


def run(*cmd: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(cmd, check=False, capture_output=True, text=True)


def run_checked(*cmd: str) -> bool:
    r = run(*cmd)
    if r.returncode != 0:
        error(f"{' '.join(cmd[:3])} ... failed: {(r.stderr or r.stdout).strip()}")
    return r.returncode == 0


def norm(command: str | None, args: list[str] | None, env: dict[str, str] | None) -> Spec:
    return {"command": command, "args": list(args or []), "env": dict(env or {})}


def env_flags(flag: str, env: dict[str, str]) -> list[str]:
    return [x for k, v in env.items() for x in (flag, f"{k}={v}")]


def claude_current(name: str) -> Spec | None:
    try:
        entry = json.loads((HOME / ".claude.json").read_text()).get("mcpServers", {}).get(name)
    except (OSError, ValueError):
        return None
    return entry and norm(entry.get("command"), entry.get("args"), entry.get("env"))


def claude_register(name: str, spec: Spec, exists: bool) -> None:
    if exists:
        run("claude", "mcp", "remove", "-s", "user", name)
    run_checked("claude", "mcp", "add-json", "-s", "user", name, json.dumps({"type": "stdio", **spec}))


def claude_remove(name: str) -> None:
    run_checked("claude", "mcp", "remove", "-s", "user", name)


def codex_current(name: str) -> Spec | None:
    r = run("codex", "mcp", "get", name, "--json")
    if r.returncode != 0:
        return None
    t = json.loads(r.stdout).get("transport", {})
    return norm(t.get("command"), t.get("args"), t.get("env"))


def codex_register(name: str, spec: Spec, exists: bool) -> None:
    if exists:
        run("codex", "mcp", "remove", name)
    run_checked("codex", "mcp", "add", name, *env_flags("--env", spec["env"]), "--", spec["command"], *spec["args"])


def codex_remove(name: str) -> None:
    run_checked("codex", "mcp", "remove", name)


def agy_current(name: str) -> Spec | None:
    try:
        config = json.loads((HOME / ".gemini" / "config" / "mcp_config.json").read_text())
        entry = config.get("mcpServers", {}).get(name)
    except (OSError, ValueError):
        return None
    return entry and norm(entry.get("command"), entry.get("args"), entry.get("env"))


def agy_register(name: str, spec: Spec, exists: bool) -> None:
    # agy mcp add replaces an existing entry of the same name.
    run_checked("agy", "mcp", "add", *env_flags("--env", spec["env"]), name, "--", spec["command"], *spec["args"])


def agy_remove(name: str) -> None:
    run_checked("agy", "mcp", "remove", name)


HARNESSES = [
    # (label, CLI, config folder, read current entry, register, remove)
    ("Claude Code", "claude", HOME / ".claude", claude_current, claude_register, claude_remove),
    ("Codex", "codex", HOME / ".codex", codex_current, codex_register, codex_remove),
    ("Antigravity", "agy", HOME / ".gemini", agy_current, agy_register, agy_remove),
]


Current = Callable[[str], Spec | None]
Register = Callable[[str, Spec, bool], None]
Remove = Callable[[str], None]


def present_harnesses() -> Iterator[tuple[str, Current, Register, Remove]]:
    for label, cli, config_dir, current, register, remove in HARNESSES:
        if shutil.which(cli) is not None and config_dir.is_dir():
            yield label, current, register, remove
        else:
            print(f"note: {label} skipped for MCP ({cli} or {config_dir} missing)")


def register_mcp(servers: dict[str, Spec]) -> None:
    if not servers:
        return
    for label, current, register, _ in present_harnesses():
        for name, spec in servers.items():
            now = current(name)
            if now == spec:
                continue
            register(name, spec, now is not None)
            if current(name) == spec:
                cmdline = " ".join([spec["command"], *spec["args"]])
                say(f"{'updated' if now is not None else 'registered'} MCP server {name} in {label}: {cmdline}")
            else:
                error(f"MCP server {name} in {label} still differs after registering it")


def unregister_mcp(servers: dict[str, Spec]) -> None:
    if not servers:
        return
    for label, current, _, remove in present_harnesses():
        for name, spec in servers.items():
            now = current(name)
            if now is None:
                continue
            if now != spec and not (now["command"] and points_here(now["command"])):
                print(f"note: left MCP server {name} in {label}, which runs {now['command']}, not this folder")
                continue
            remove(name)
            if current(name) is None:
                say(f"unregistered MCP server {name} in {label}")
            else:
                error(f"MCP server {name} in {label} is still there after removing it")


# ---- launchd ---------------------------------------------------------------------------------


def launchd_values(repo: Path) -> dict[str, str]:
    uv = shutil.which("uv")
    if uv is None:
        sys.exit("uv not found on PATH")
    claude = shutil.which("claude")
    if claude is None:
        print("warning: claude not found on PATH; LaunchAgents won't find it", file=sys.stderr)
    dirs = [str(Path(uv).parent), *([str(Path(claude).parent)] if claude is not None else []), *SYSTEM_PATH]
    return {
        "HOME": str(HOME),
        "DIR": str(HERE),
        "REPO": str(repo),
        "UV": uv,
        "PATH": ":".join(dict.fromkeys(dirs)),
    }


def install_launchd(repo: Path) -> None:
    if not templates():
        return
    values = launchd_values(repo)
    domain = f"gui/{os.getuid()}"
    LAUNCHD_DST.mkdir(parents=True, exist_ok=True)
    for template in templates():
        label = template.stem
        text = template.read_text()
        for key, value in values.items():
            text = text.replace("{{" + key + "}}", value)
        dst = LAUNCHD_DST / template.name
        loaded = run("launchctl", "print", f"{domain}/{label}").returncode == 0
        if loaded and dst.is_file() and dst.read_text() == text:
            continue
        dst.write_text(text)
        if loaded:
            run("launchctl", "bootout", f"{domain}/{label}")
        r = run("launchctl", "bootstrap", domain, str(dst))
        for _ in range(9):  # bootout finishes asynchronously; bootstrap fails until it has
            if r.returncode == 0:
                break
            time.sleep(0.5)
            r = run("launchctl", "bootstrap", domain, str(dst))
        if r.returncode != 0:
            error(f"failed to load {label}: {r.stderr.strip()}")
            continue
        say(f"loaded {label} from {dst}")


def uninstall_launchd() -> None:
    domain = f"gui/{os.getuid()}"
    for template in templates():
        label = template.stem
        if run("launchctl", "print", f"{domain}/{label}").returncode == 0:
            if run_checked("launchctl", "bootout", f"{domain}/{label}"):
                say(f"stopped {label}")
        dst = LAUNCHD_DST / template.name
        if dst.is_file():
            dst.unlink()
            say(f"removed {dst}")


def main() -> None:
    parser = argparse.ArgumentParser(
        prog="install", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--repo", help="the folder filled in for {{REPO}}; needed when a LaunchAgent uses it")
    parser.add_argument("--no-mcp", action="store_true", help="do not read or change any harness's MCP servers")
    parser.add_argument("--no-launchd", action="store_true", help="do not install or reload LaunchAgents")
    parser.add_argument("--uninstall", action="store_true", help="undo the install (what ./uninstall runs)")
    args = parser.parse_args()

    if args.uninstall:
        if not args.no_launchd:
            uninstall_launchd()
        if not args.no_mcp:
            unregister_mcp(wanted_servers())
        remove_links()
        if errors:
            sys.exit(f"{len(errors)} error(s); see above")
        if not changed:
            print("nothing to remove")
        return

    repo = None
    if not args.no_launchd:
        needs_repo = [t.name for t in templates() if "{{REPO}}" in t.read_text()]
        if needs_repo and not args.repo:
            sys.exit(f"launchd/{needs_repo[0]} needs --repo PATH; see README.md")
        if args.repo:
            repo = Path(args.repo).expanduser().resolve()
            if not repo.is_dir():
                sys.exit(f"--repo {repo} is not a folder")

    bins = wanted_bins()
    skills = wanted_skills()
    sync_links(BIN_DST, bins)
    for folder in SKILL_DSTS:
        sync_links(folder, skills)
    if not args.no_mcp:
        register_mcp(wanted_servers())
    if not args.no_launchd:
        install_launchd(repo or HERE)

    if errors:
        sys.exit(f"{len(errors)} error(s); see above")
    if not changed:
        print(f"up to date: {len(bins)} commands, {len(skills)} skills")


if __name__ == "__main__":
    main()
