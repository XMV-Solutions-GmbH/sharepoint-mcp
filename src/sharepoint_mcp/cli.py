# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Command-line entry point.

Commands:

- `mcp-server-sharepoint login [--profile NAME]` — interactive Device Code
  flow, persists the resulting tokens to the configured TokenStore.
  Run once per profile; subsequent MCP-server starts use the cached
  refresh token silently.
- `mcp-server-sharepoint logout [--profile NAME]` — clears cached credentials.
- `mcp-server-sharepoint setup` — installs the Chromium a web profile needs.
- `mcp-server-sharepoint` (no command) — starts the MCP server on stdio.
  This is what `.mcp.json` invokes.

On a web profile (`SP_CONNECTION=web`) `login` opens a browser window instead,
and `logout` is refused because other servers share the browser profile.

The login/logout subcommands deliberately mirror the `gh auth
login` / `gh auth logout` pattern: auth setup is out-of-band, the
running MCP process never blocks for human interaction.
"""

from __future__ import annotations

import argparse
from collections.abc import Sequence

from sharepoint_mcp import __version__


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="mcp-server-sharepoint",
        description=(
            "MCP server for SharePoint document libraries with audit-preserving checkout/checkin."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    subparsers = parser.add_subparsers(dest="command")

    login_p = subparsers.add_parser(
        "login",
        help="Sign in via Microsoft Device Code flow and cache the refresh token.",
    )
    login_p.add_argument(
        "--profile",
        default="default",
        help="Profile name (namespace for token cache + working dir). Default: 'default'.",
    )

    logout_p = subparsers.add_parser(
        "logout",
        help="Remove cached credentials for a profile.",
    )
    logout_p.add_argument(
        "--profile",
        default="default",
        help="Profile name. Default: 'default'.",
    )

    subparsers.add_parser(
        "setup",
        help="Install the Chromium browser that a web profile (SP_CONNECTION=web) needs.",
    )

    return parser


def _web_command(command: str, profile: str) -> int:
    """Run `setup`, or `login` / `logout` for a web profile."""
    import subprocess
    import sys

    from sharepoint_mcp.connection import SharepointConnectionError, load_web_config
    from sharepoint_mcp.web.browser import import_playwright, profile_in_use
    from sharepoint_mcp.web.errors import WebError
    from sharepoint_mcp.web.login import has_display, run_window

    try:
        if command == "logout":
            raise WebError("unsupported", "Other servers share the browser profile.")
        import_playwright()
        if command == "setup":
            return subprocess.call([sys.executable, "-m", "playwright", "install", "chromium"])
        cfg = load_web_config(profile)
        if not has_display():
            raise WebError("setup_missing", "A display is needed to show the sign-in window.")
        if profile_in_use(cfg.browser_profile):
            raise WebError("profile_busy", "The browser profile is in use.")
        cfg.browser_profile.mkdir(parents=True, exist_ok=True, mode=0o700)
        return 0 if run_window(str(cfg.browser_profile), cfg.site_origin) else 1
    except (SharepointConnectionError, WebError) as err:
        sys.stderr.write(f"{err}\n")
        return 2


def main(argv: Sequence[str] | None = None) -> int:
    """Parse CLI arguments and dispatch to the right subcommand.

    Returns the process exit code.

    For both `login` and the default server-start path, validates the
    consent env var (`SP_ALLOW_WRITES`) up-front — if unset or has a
    non-`true`/`false` value, prints the help text and exits 2. The
    CLI `logout` subcommand skips this check because clearing a
    cached token doesn't depend on the operator's write decision.
    """
    import sys

    from sharepoint_mcp.auth.flow import (
        SharepointConsentNotConfiguredError,
        validate_consent_config,
    )

    parser = _build_parser()
    args = parser.parse_args(argv)

    if args.command == "setup":
        return _web_command("setup", "default")

    if args.command != "logout":
        try:
            validate_consent_config()
        except SharepointConsentNotConfiguredError as err:
            sys.stderr.write(str(err) + "\n")
            return 2

    from sharepoint_mcp.connection import SharepointConnectionError, connection_type

    try:
        web = connection_type() == "web"
    except SharepointConnectionError as err:
        sys.stderr.write(f"{err}\n")
        return 2
    if web and args.command:
        return _web_command(args.command, args.profile)

    if args.command == "login":
        from sharepoint_mcp.auth import interactive_login

        interactive_login(profile=args.profile)
        return 0

    if args.command == "logout":
        from sharepoint_mcp.auth.store import get_token_store

        get_token_store().delete(args.profile)
        return 0

    # No subcommand — start the MCP server on stdio.
    from sharepoint_mcp.server import run

    run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
