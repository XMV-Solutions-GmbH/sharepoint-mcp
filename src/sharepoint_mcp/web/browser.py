# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Runs work against the persistent browser profile.

Only the browser gives access to the profile's cookies, so each piece of work starts a
headless Chromium, sends its requests through it and closes it again.
"""

from __future__ import annotations

import time
from collections.abc import Callable, Mapping
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol, TypeVar
from urllib.parse import urlparse

from sharepoint_mcp.web.errors import WebError, safe_message

T = TypeVar("T")
BUSY_WAIT_S = 60.0

# Playwright's sync API needs a thread without an event loop; a single worker also makes
# sure this process never starts two browsers on the profile.
_WORKER = ThreadPoolExecutor(max_workers=1, thread_name_prefix="sharepoint-web")


@dataclass(frozen=True)
class Response:
    """The parts of an HTTP response the client needs."""

    status: int
    body: bytes = b""
    headers: Mapping[str, str] = field(default_factory=dict)


class Http(Protocol):
    """Sends requests with the cookies of the browser profile."""

    def send(
        self, method: str, url: str, headers: Mapping[str, str], data: bytes | None = None
    ) -> Response: ...

    def sign_in(self, origin: str) -> bool:
        """Open `origin` so single sign-on renews its cookies; True if it stayed there."""
        ...


Runner = Callable[[Callable[[Http], Any]], Any]


def profile_in_use(profile: Path, proc: Path = Path("/proc")) -> bool:
    """Whether a browser runs on `profile` (Linux only, elsewhere False).

    Headless Chromium leaves no SingletonLock, so a second start would succeed and both
    would write the same cookie store. The processes tell the truth.
    """
    wanted = f"--user-data-dir={profile}".encode()
    for cmdline in proc.glob("[0-9]*/cmdline"):
        try:
            if wanted in cmdline.read_bytes().split(b"\0"):
                return True
        except OSError:
            continue  # ended meanwhile, or another user's process
    return False


def import_playwright() -> Any:
    """Import Playwright's sync API, which only the `web` extra installs."""
    try:
        from playwright import sync_api
    except ImportError:
        raise WebError(
            "setup_missing",
            "Playwright is missing: install mcp-server-sharepoint[web] and run "
            "`mcp-server-sharepoint setup`.",
        ) from None
    return sync_api


def browser_error(err: BaseException) -> WebError:
    """Translate a Playwright error."""
    if "Executable doesn't exist" in str(err):
        return WebError(
            "setup_missing", "Chromium is missing: run `mcp-server-sharepoint setup` once."
        )
    return WebError("transport", f"Browser: {safe_message(err)}")


class _BrowserHttp:
    def __init__(self, context: Any) -> None:
        self._context = context

    def send(
        self, method: str, url: str, headers: Mapping[str, str], data: bytes | None = None
    ) -> Response:
        # Redirects are not followed here: the client checks the target host first.
        res = self._context.request.fetch(
            url, method=method, headers=dict(headers), data=data, max_redirects=0, timeout=120_000
        )
        out = Response(res.status, res.body(), res.headers)
        res.dispose()
        return out

    def sign_in(self, origin: str) -> bool:
        page = self._context.new_page()
        try:
            page.goto(f"{origin}/", wait_until="domcontentloaded", timeout=60_000)
            for _ in range(15):
                if _origin(page.url) == origin:
                    return True
                page.wait_for_timeout(1000)
        except Exception:
            return False
        finally:
            page.close()
        return False


def _origin(url: str) -> str:
    parts = urlparse(url)
    return f"{parts.scheme}://{parts.netloc}"


def in_worker(task: Callable[[], T]) -> T:
    """Run `task` on the one thread that may start browsers, after those before it."""
    return _WORKER.submit(task).result()


def browser_runner(profile: Path, *, wait_s: float = BUSY_WAIT_S) -> Runner:
    """Return a function that runs work with an `Http` on the browser profile."""

    def once(work: Callable[[Http], T]) -> T:
        if not profile.is_dir():
            raise WebError("auth_expired", "The browser profile does not exist yet.")
        sync_api = import_playwright()
        deadline = time.monotonic() + wait_s
        while profile_in_use(profile):
            if time.monotonic() > deadline:
                raise WebError("profile_busy", "The browser profile is in use.")
            time.sleep(0.5)
        try:
            with sync_api.sync_playwright() as playwright:
                context = playwright.chromium.launch_persistent_context(
                    str(profile), headless=True, service_workers="block"
                )
                try:
                    return work(_BrowserHttp(context))
                finally:
                    context.close()
        except sync_api.Error as err:
            raise browser_error(err) from None

    return lambda work: in_worker(lambda: once(work))
