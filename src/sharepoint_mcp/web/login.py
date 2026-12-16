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
from pathlib import Path
from typing import Any

from sharepoint_mcp.connection import WebConfig
from sharepoint_mcp.web.browser import browser_error, import_playwright, profile_in_use
from sharepoint_mcp.web.client import WebClient
from sharepoint_mcp.web.errors import WebError

TIMEOUT_S = 15 * 60
START_WAIT_S = 10.0
SETTLE_S = 1.0
_EXIT_SETUP_MISSING = 3


def has_display() -> bool:
    """Whether a browser window can be shown."""
    return sys.platform in ("darwin", "win32") or bool(
        os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY")
    )


def begin(cfg: WebConfig) -> dict[str, Any]:
    """Start the sign-in and return as soon as its browser runs.

    Must run on the browser worker thread: waiting there keeps this server from starting a
    second browser on the profile before the window shows up in the process list.
    """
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
    window = subprocess.Popen(
        [sys.executable, "-m", __name__, str(cfg.browser_profile), cfg.site_origin],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
    )
    if not _await_start(window, cfg.browser_profile):
        return _view(
            cfg, "pending", "The sign-in has already finished. Call sp_auth_status to confirm."
        )
    return _view(
        cfg,
        "pending",
        "A browser window has opened. Sign in to Microsoft and choose 'Stay signed in'. The "
        "window closes by itself; then call sp_auth_status.",
    )


def _await_start(window: subprocess.Popen[bytes], profile: Path) -> bool:
    """Wait until the browser runs and stays up.

    Returns False if the sign-in has already succeeded and the window is closed again;
    raises if the window did not open or died at once.
    """
    can_see = Path("/proc/self/cmdline").exists()
    deadline = time.monotonic() + (START_WAIT_S if can_see else 2.0)
    while window.poll() is None and not profile_in_use(profile) and time.monotonic() < deadline:
        time.sleep(0.1)
    # A browser without a usable display starts and dies: look again a moment later.
    time.sleep(SETTLE_S)
    while can_see and window.poll() is None and not profile_in_use(profile):
        if time.monotonic() > deadline:
            raise WebError("transport", "The sign-in window did not open in time.")
        time.sleep(0.1)
    code = window.poll()
    if code == _EXIT_SETUP_MISSING:
        raise browser_error(RuntimeError("Executable doesn't exist"))
    if code:
        raise WebError("transport", "The sign-in window did not open or was closed at once.")
    return code is None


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
        try:
            context = playwright.chromium.launch_persistent_context(
                profile, headless=False, no_viewport=True
            )
        except sync_api.Error as err:
            raise browser_error(err) from None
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
    try:
        raise SystemExit(0 if run_window(sys.argv[1], sys.argv[2]) else 1)
    except WebError as failure:
        raise SystemExit(_EXIT_SETUP_MISSING if failure.kind == "setup_missing" else 1) from None
