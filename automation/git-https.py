#!/usr/bin/env python3
"""Run git against github.com from this workspace.

Why this exists: `origin` is stored in SSH form (`git@github.com:...`), but this
machine's SSH route to github.com is dead. The script rewrites the remote to
HTTPS and retries the transient connection failures that plague this network
(`connection was reset`, `could not connect`), so the same long invocation is
not retyped for every fetch/push/tag.

Auth: by default the system credential manager (gcm) supplies the credential.
`.env.local` holds a read-only PAT for GitHub API calls; pass `--token` to use it
for git as well, which only works once that token has contents:write.

Dry-run by default: prints the command and exits 0. `--apply` runs it.

Usage:
    python automation/git-https.py fetch origin --prune
    python automation/git-https.py --apply push origin main
    python automation/git-https.py --apply push origin v0.1.0
    python automation/git-https.py ls-remote origin refs/heads/main
    python automation/git-https.py --apply --token push origin main

Options must come before the git arguments; everything after is forwarded.
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ENV_FILE = ROOT / ".env.local"
HELPER = '!f() { echo "username=x-access-token"; echo "password=$GITHUB_TOKEN"; }; f'

# Failures this network produces that a plain retry fixes.
TRANSIENT = (
    "Connection was reset",
    "Connection reset by peer",
    "Could not connect to server",
    "Recv failure",
    "early EOF",
    "RPC failed",
    "Operation timed out",
    "server closed abruptly",
    "missing close_notify",
    "Failed to connect",
)


def load_token() -> str:
    """Read GITHUB_TOKEN from the environment, then from .env.local."""
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    if token:
        return token
    if ENV_FILE.is_file():
        for raw in ENV_FILE.read_text(encoding="utf-8-sig", errors="replace").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            if key.strip() == "GITHUB_TOKEN":
                return value.strip().strip('"').strip("'")
    return ""


def git_command(repo: Path, git_args: list[str], use_token: bool) -> list[str]:
    """Build the git argv: HTTPS rewrite, HTTP/1.1, and the chosen credential source."""
    command = [
        "git",
        "-C",
        str(repo),
        "-c",
        "url.https://github.com/.insteadOf=git@github.com:",
        "-c",
        "http.version=HTTP/1.1",
    ]
    if use_token:
        command += ["-c", "credential.helper=", "-c", f"credential.helper={HELPER}"]
    return command + git_args


def run(repo: Path, git_args: list[str], use_token: bool, token: str, retries: int) -> int:
    env = dict(os.environ)
    env["GIT_TERMINAL_PROMPT"] = "0"
    if use_token:
        env["GITHUB_TOKEN"] = token
    command = git_command(repo, git_args, use_token)

    for attempt in range(1, retries + 1):
        completed = subprocess.run(command, env=env, capture_output=True, text=True, errors="replace")
        if completed.stdout:
            print(completed.stdout, end="")
        if completed.returncode == 0:
            return 0
        if completed.stderr:
            print(completed.stderr, end="", file=sys.stderr)
        transient = any(marker in (completed.stderr or "") for marker in TRANSIENT)
        if not transient or attempt == retries:
            return completed.returncode
        print(f"transient network failure, retry {attempt}/{retries - 1}...", file=sys.stderr)
        time.sleep(2 * attempt)
    return 1


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--repo",
        default=".",
        help="repository path relative to the workspace root (default: '.', this repo itself)",
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="actually run git (default: dry-run, print only)",
    )
    parser.add_argument(
        "--token",
        action="store_true",
        help="authenticate with the .env.local PAT instead of the system credential manager",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=3,
        help="attempts for transient network failures (default: 3)",
    )
    parser.add_argument("git_args", nargs=argparse.REMAINDER, help="git subcommand and arguments")
    args = parser.parse_args()

    if not args.git_args:
        parser.print_help()
        return 2
    repo = Path(args.repo)
    if not repo.is_absolute():
        repo = ROOT / repo
    repo = repo.resolve()
    if not repo.is_dir():
        print(f"repo not found: {repo}", file=sys.stderr)
        return 2

    token = ""
    if args.token:
        token = load_token()
        if not token:
            print("--token given but GITHUB_TOKEN is missing (environment or .env.local)", file=sys.stderr)
            return 2

    mode = "apply" if args.apply else "dry-run"
    credential = "env PAT" if args.token else "system credential manager"
    printable = " ".join(["git", "-C", args.repo, f"<https rewrite, {credential}>", *args.git_args])
    print(f"{mode}: {printable}")
    if not args.apply:
        return 0
    return run(repo, args.git_args, args.token, token, max(1, args.retries))


if __name__ == "__main__":
    raise SystemExit(main())
