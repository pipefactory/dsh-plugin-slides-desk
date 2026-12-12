#!/usr/bin/env python3
"""Run git against github.com over HTTPS with the workspace token.

This machine has no SSH key and the SSH route to github.com is unreliable, so
every push/fetch/tag goes through HTTPS with a token credential helper. This
script injects that configuration so the same long git invocation is not
retyped for every operation, and so the token stays out of the remote URL and
the command line.

Dry-run by default: prints the git command and exits 0. Pass --apply to run it.
The token is read from GITHUB_TOKEN (environment or .env.local) and reaches git
only through the credential helper's environment; it is never printed.

Usage:
    python automation/git-https.py fetch origin --prune
    python automation/git-https.py --apply push origin issue/1-scaffold
    python automation/git-https.py --apply push origin v0.1.0
    python automation/git-https.py ls-remote origin refs/heads/main

Options must come before the git arguments; everything after is forwarded.
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ENV_FILE = ROOT / ".env.local"
HELPER = '!f() { echo "username=x-access-token"; echo "password=$GITHUB_TOKEN"; }; f'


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


def git_command(repo: Path, git_args: list[str]) -> list[str]:
    """Build the git argv with the HTTPS rewrite and token helper."""
    return [
        "git",
        "-C",
        str(repo),
        "-c",
        "url.https://github.com/.insteadOf=git@github.com:",
        "-c",
        "http.version=HTTP/1.1",
        "-c",
        "credential.helper=",
        "-c",
        f"credential.helper={HELPER}",
        *git_args,
    ]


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
    token = load_token()
    if not token:
        print("GITHUB_TOKEN missing (environment or .env.local)", file=sys.stderr)
        return 2

    mode = "apply" if args.apply else "dry-run"
    printable = " ".join(["git", "-C", args.repo, "<https+token config>", *args.git_args])
    print(f"{mode}: {printable}")
    if not args.apply:
        return 0

    env = dict(os.environ)
    env["GITHUB_TOKEN"] = token
    env["GIT_TERMINAL_PROMPT"] = "0"
    completed = subprocess.run(git_command(repo, args.git_args), env=env)
    return completed.returncode


if __name__ == "__main__":
    raise SystemExit(main())
