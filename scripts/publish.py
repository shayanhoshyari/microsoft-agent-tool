# /// script
# requires-python = ">=3.13"
# dependencies = []
# ///
"""Mirror the committed state of this folder to the public repo as one snapshot commit.

xiaoverse stays the source of truth; never edit the public repo directly. `plans/` stays private.
`--remote` pushes somewhere else instead (e.g. a local bare repo, for testing).
"""

import argparse
import io
import os
import shutil
import subprocess
import sys
import tarfile
import tempfile
from pathlib import Path

REPO = "shayanhoshyari/microsoft-agent-tool"
HERE = Path(__file__).resolve().parent.parent
PRIVATE = ("plans",)  # top-level entries never published
GIT_ENV = {k: v for k, v in os.environ.items() if k != "GITHUB_TOKEN"}


def git(*args: str, cwd: Path, capture: bool = False) -> str:
    result = subprocess.run(
        ["git", *args], cwd=cwd, env=GIT_ENV, check=True, stdout=subprocess.PIPE if capture else None
    )
    return result.stdout.decode().strip() if capture else ""


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--remote", default=f"https://github.com/{REPO}.git", help="repo to push to")
    remote = parser.parse_args().remote

    if git("status", "--porcelain", "--", ".", cwd=HERE, capture=True):
        print(f"Uncommitted changes in {HERE}; commit them first (publish uses HEAD).", file=sys.stderr)
        return 1

    root = Path(git("rev-parse", "--show-toplevel", cwd=HERE, capture=True))
    prefix = git("rev-parse", "--show-prefix", cwd=HERE, capture=True)
    sha = git("rev-parse", "--short", "HEAD", cwd=HERE, capture=True)
    archive = subprocess.run(
        ["git", "archive", f"HEAD:{prefix}"], cwd=root, env=GIT_ENV, check=True, stdout=subprocess.PIPE
    ).stdout

    with tempfile.TemporaryDirectory() as tmp:
        repo = Path(tmp) / "repo"
        git("clone", "--quiet", "--no-checkout", remote, str(repo), cwd=Path(tmp))
        # Build on origin/main whatever the remote's HEAD says; an empty remote starts a new main.
        has_main = subprocess.run(
            ["git", "rev-parse", "--verify", "--quiet", "origin/main"], cwd=repo, stdout=subprocess.DEVNULL
        )
        if has_main.returncode == 0:
            git("checkout", "--quiet", "-B", "main", "origin/main", cwd=repo)
        else:
            git("checkout", "--quiet", "--orphan", "main", cwd=repo)
        for entry in repo.iterdir():
            if entry.name != ".git":
                shutil.rmtree(entry) if entry.is_dir() and not entry.is_symlink() else entry.unlink()
        with tarfile.open(fileobj=io.BytesIO(archive)) as tar:
            public = [m for m in tar.getmembers() if m.name.split("/")[0] not in PRIVATE]
            tar.extractall(repo, members=public, filter="data")
        git("add", "-A", cwd=repo)

        if subprocess.run(["git", "diff", "--cached", "--quiet"], cwd=repo).returncode == 0:
            print(f"{remote} already matches xiaoverse@{sha}.")
            return 0

        git("commit", "--quiet", "-m", f"Sync from xiaoverse@{sha}", cwd=repo)
        git("push", "--quiet", "origin", "main", cwd=repo)
    print(f"Published xiaoverse@{sha} to {remote}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
