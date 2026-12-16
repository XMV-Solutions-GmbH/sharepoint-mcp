# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for starting the browser, with a fake Playwright."""

from __future__ import annotations

import threading
import time
from collections.abc import Iterator
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

from sharepoint_mcp.web import browser, login
from sharepoint_mcp.web.errors import WebError

from .conftest import CFG, MY, SITE


class FakePlaywright:
    """Stands in for `playwright.sync_api` and records what it is asked to do."""

    class Error(Exception):
        pass

    def __init__(self) -> None:
        self.requests: list[dict[str, Any]] = []
        self.launches = 0
        self.launch_error: Exception | None = None
        self.request_error: Exception | None = None
        self.probe_status = 200
        self.closed = 0

    @contextmanager
    def sync_playwright(self) -> Iterator[Any]:
        yield SimpleNamespace(chromium=self)

    def launch_persistent_context(self, profile: str, **_: Any) -> Any:
        self.launches += 1
        if self.launch_error:
            raise self.launch_error
        page = SimpleNamespace(goto=lambda *_a, **_k: None, wait_for_timeout=lambda _ms: None)
        return SimpleNamespace(
            request=SimpleNamespace(fetch=self._fetch, get=self._fetch),
            pages=[page],
            close=self._close,
        )

    def _close(self) -> None:
        self.closed += 1

    def _fetch(self, url: str, **kwargs: Any) -> Any:
        self.requests.append({"url": url, **kwargs})
        if self.request_error:
            raise self.request_error
        return SimpleNamespace(
            status=self.probe_status, headers={}, body=lambda: b"", dispose=lambda: None
        )


@pytest.fixture
def playwright(monkeypatch: pytest.MonkeyPatch) -> FakePlaywright:
    fake = FakePlaywright()
    monkeypatch.setattr(browser, "import_playwright", lambda: fake)
    monkeypatch.setattr(login, "import_playwright", lambda: fake)
    return fake


def test_requests_never_follow_redirects(playwright: FakePlaywright, tmp_path: Path) -> None:
    browser.browser_runner(tmp_path)(lambda http: http.send("GET", SITE, {}))
    assert playwright.requests[0]["max_redirects"] == 0
    assert playwright.closed == 1


@pytest.mark.parametrize(
    ("landed_on", "expected"),
    [
        (f"{SITE}/SitePages/Home.aspx", True),
        ("https://login.microsoftonline.com/common/oauth2", False),
        (f"https://evil.com/?x={SITE}", False),
    ],
)
def test_sign_in_succeeds_only_on_the_wanted_origin(landed_on: str, expected: bool) -> None:
    page = SimpleNamespace(
        url=landed_on,
        goto=lambda *_a, **_k: None,
        wait_for_timeout=lambda _ms: None,
        close=lambda: None,
    )
    http = browser._BrowserHttp(SimpleNamespace(new_page=lambda: page))
    assert http.sign_in(SITE) is expected


def test_login_probe_never_follows_redirects(playwright: FakePlaywright) -> None:
    assert login.run_window("/p", MY) is True
    assert playwright.requests[0]["max_redirects"] == 0


def test_browser_errors_are_stripped_of_secrets(playwright: FakePlaywright, tmp_path: Path) -> None:
    playwright.request_error = playwright.Error("failed https://h/d?t=SECRET\n cookie: SECRET")
    with pytest.raises(WebError, match="transport") as caught:
        browser.browser_runner(tmp_path)(lambda http: http.send("GET", SITE, {}))
    assert "SECRET" not in str(caught.value)
    assert playwright.closed == 1


def test_missing_chromium_names_the_setup_command(
    playwright: FakePlaywright, tmp_path: Path
) -> None:
    playwright.launch_error = playwright.Error("Executable doesn't exist at /secret/path\n")
    for start in (
        lambda: browser.browser_runner(tmp_path)(lambda http: None),
        lambda: login.run_window(str(tmp_path), SITE),
    ):
        with pytest.raises(WebError, match=r"setup_missing.*mcp-server-sharepoint setup") as caught:
            start()
        assert "/secret/path" not in str(caught.value)


def test_start_waits_while_the_profile_is_in_use(
    playwright: FakePlaywright, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    launches_when_asked: list[int] = []

    def in_use(_: Path) -> bool:
        launches_when_asked.append(playwright.launches)
        return len(launches_when_asked) < 3

    monkeypatch.setattr(browser, "profile_in_use", in_use)
    monkeypatch.setattr("time.sleep", lambda _s: None)
    browser.browser_runner(tmp_path)(lambda http: None)
    assert launches_when_asked == [0, 0, 0]
    assert playwright.launches == 1


def test_start_gives_up_on_a_busy_profile(
    playwright: FakePlaywright, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(browser, "profile_in_use", lambda _: True)
    with pytest.raises(WebError, match="profile_busy"):
        browser.browser_runner(tmp_path, wait_s=-1)(lambda http: None)
    assert playwright.launches == 0


def test_only_one_browser_runs_at_a_time(playwright: FakePlaywright, tmp_path: Path) -> None:
    lock = threading.Lock()
    running = 0
    most = 0

    def work(_: Any) -> None:
        nonlocal running, most
        with lock:
            running += 1
            most = max(most, running)
        time.sleep(0.05)
        with lock:
            running -= 1

    runners = [browser.browser_runner(tmp_path) for _ in range(4)]
    with ThreadPoolExecutor(4) as callers:
        list(callers.map(lambda run: run(work), runners))
    assert playwright.launches == 4
    assert most == 1


# ── sp_auth_begin ─────────────────────────────────────────────────────────


@pytest.fixture
def window(monkeypatch: pytest.MonkeyPatch, playwright: FakePlaywright, tmp_path: Path) -> Any:
    """A sign-in process whose exit code and visibility the test controls."""
    state = SimpleNamespace(exit_code=None, polls=0, visible_after=3, code_after_settling=None)

    def poll() -> int | None:
        state.polls += 1
        return state.exit_code  # type: ignore[no-any-return]

    def in_use(_: Path) -> bool:
        return bool(state.polls >= state.visible_after)

    def sleep(seconds: float) -> None:
        if seconds == login.SETTLE_S and state.code_after_settling is not None:
            state.visible_after = float("inf")
            state.exit_code = state.code_after_settling

    monkeypatch.setattr(login, "has_display", lambda: True)
    monkeypatch.setattr(login, "profile_in_use", in_use)
    monkeypatch.setattr("subprocess.Popen", lambda *_a, **_k: SimpleNamespace(poll=poll))
    monkeypatch.setattr("time.sleep", sleep)
    state.cfg = type(CFG)("test", tmp_path / "new", SITE, MY)
    return state


def test_begin_returns_once_the_window_is_visible(window: Any) -> None:
    assert "has opened" in login.begin(window.cfg)["instructions"]
    assert window.polls >= 3


def test_begin_notices_a_browser_that_dies_at_once(window: Any) -> None:
    window.code_after_settling = 1
    with pytest.raises(WebError, match="did not open or was closed at once"):
        login.begin(window.cfg)


def test_begin_tells_when_the_sign_in_has_already_finished(window: Any) -> None:
    window.code_after_settling = 0
    assert "already finished" in login.begin(window.cfg)["instructions"]


def test_begin_reports_a_window_that_did_not_open(window: Any) -> None:
    window.exit_code = 1
    with pytest.raises(WebError, match="did not open"):
        login.begin(window.cfg)
    window.polls = 0
    window.exit_code = 3
    with pytest.raises(WebError, match="setup_missing"):
        login.begin(window.cfg)


def test_begin_runs_on_the_browser_thread(monkeypatch: pytest.MonkeyPatch) -> None:
    import asyncio

    from sharepoint_mcp import server
    from sharepoint_mcp.web.server import WebFastMCP

    names: list[str] = []

    def begin(_: Any) -> dict[str, Any]:
        names.append(threading.current_thread().name)
        return {}

    monkeypatch.setattr(login, "begin", begin)
    mcp = WebFastMCP("t", CFG, writes=False)
    server.register_auth_tools(mcp)
    asyncio.run(mcp.call_tool("sp_auth_begin", {}))
    assert names[0].startswith("sharepoint-web")
