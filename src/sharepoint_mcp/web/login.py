# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Interactive sign-in for a web profile.

Opens a normal browser window on the profile and closes it once SharePoint accepts the
session. It runs as its own process, so the MCP server never blocks on the operator:
`python -m sharepoint_mcp.web.login <profile folder> <site origin>`.
"""

from __future__ import annotations

import os
import subprocess
import sys
import time
from typing import Any

from sharepoint_mcp.connection import WebConfig
from sharepoint_mcp.web.browser import import_playwright, profile_in_use
from sharepoint_mcp.web.client import WebClient
from sharepoint_mcp.web.errors import WebError

TIMEOUT_S = 15 * 60


def has_display() -> bool:
    """Whether a browser window can be shown."""
    return sys.platform in ("darwin", "win32") or bool(
        os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY")
    )


def begin(cfg: WebConfig) -> dict[str, Any]:
    """Start the sign-in and return at once."""
    if profile_in_use(cfg.browser_profile):
        return _view(cfg, "pending", "A browser is already open on this profile.")
    import_playwright()
    if not has_display():
        return _view(
            cfg,
            "none",
            "This machine has no display. Sign in through the Outlook or Teams server that "
            "uses the same browser profile (owa_login or teams_login); SharePoint shares that "
            "sign-in. Then call sp_auth_status.",
        )
    cfg.browser_profile.mkdir(parents=True, exist_ok=True, mode=0o700)
    subprocess.Popen(
        [sys.executable, "-m", __name__, str(cfg.browser_profile), cfg.site_origin],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
    )
    return _view(
        cfg,
        "pending",
        "A browser window has opened. Sign in to Microsoft and choose 'Stay signed in'. The "
        "window closes by itself; then call sp_auth_status.",
    )


def status(cfg: WebConfig, client: WebClient) -> dict[str, Any]:
    """Check the session with a light request."""
    try:
        return _view(cfg, "signed_in", None, user=client.signed_in_user())
    except WebError as err:
        if err.kind == "profile_busy":
            return _view(cfg, "pending", "A browser is still open on this profile.")
        if err.kind == "auth_expired":
            return _view(cfg, "none", None, error=str(err))
        raise


def _view(
    cfg: WebConfig,
    state: str,
    instructions: str | None,
    *,
    user: str | None = None,
    error: str | None = None,
) -> dict[str, Any]:
    return {
        "status": state,
        "profile": cfg.profile,
        "connection": "web",
        "signed_in_user_upn": user,
        "instructions": instructions,
        "error": error,
    }


def run_window(profile: str, origin: str) -> bool:
    """Show the window until the operator is signed in; True on success."""
    sync_api = import_playwright()
    with sync_api.sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            profile, headless=False, no_viewport=True
        )
        try:
            page = context.pages[0] if context.pages else context.new_page()
            page.goto(f"{origin}/", wait_until="domcontentloaded", timeout=60_000)
            deadline = time.monotonic() + TIMEOUT_S
            while time.monotonic() < deadline:
                probe = context.request.get(f"{origin}/_api/web/currentuser", max_redirects=0)
                if probe.status == 200:
                    return True
                page.wait_for_timeout(3000)
            return False
        except sync_api.Error:
            return False  # the operator closed the window
        finally:
            context.close()


if __name__ == "__main__":
    raise SystemExit(0 if run_window(sys.argv[1], sys.argv[2]) else 1)
