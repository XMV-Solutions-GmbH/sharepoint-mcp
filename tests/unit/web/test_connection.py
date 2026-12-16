# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for the connection type and the tool surface of a web profile."""

from __future__ import annotations

import asyncio
from pathlib import Path
from typing import Any

import pytest

from sharepoint_mcp import cli, server
from sharepoint_mcp.connection import SharepointConnectionError, connection_type, load_web_config
from sharepoint_mcp.web import browser, login
from sharepoint_mcp.web.errors import WebError
from sharepoint_mcp.web.server import WebFastMCP

from .conftest import CFG, SITE, FakeTenant

WEB_ONLY = {"sp_share_received_list", "sp_drive_item_resolve"}


def _tools(mcp: Any) -> dict[str, Any]:
    return {t.name: t for t in asyncio.run(mcp.list_tools())}


@pytest.fixture
def web_env(monkeypatch: pytest.MonkeyPatch) -> pytest.MonkeyPatch:
    monkeypatch.setenv("SP_CONNECTION", "web")
    monkeypatch.setenv("SP_WEB_HOST", "contoso.sharepoint.com")
    monkeypatch.setenv("SP_ALLOW_WRITES", "true")
    monkeypatch.delenv("SP_TOOL_GROUPS", raising=False)
    return monkeypatch


def test_graph_is_the_default() -> None:
    assert connection_type({}) == "graph"
    assert connection_type({"SP_CONNECTION": " WEB "}) == "web"
    with pytest.raises(SharepointConnectionError, match="SP_CONNECTION"):
        connection_type({"SP_CONNECTION": "browser"})


def test_web_config_reads_host_and_profile_folder() -> None:
    cfg = load_web_config("acme", {"SP_WEB_HOST": "Contoso.sharepoint.com"})
    assert cfg.my_origin == "https://contoso-my.sharepoint.com"
    assert cfg.browser_profile == Path.home() / ".synca" / "profiles" / "acme"
    env = {"SP_WEB_HOST": "contoso.sharepoint.com", "SP_BROWSER_PROFILE": "/p/x"}
    assert load_web_config("acme", env).browser_profile == Path("/p/x")


@pytest.mark.parametrize(
    "env",
    [
        {},
        {"SP_WEB_HOST": "https://contoso.sharepoint.com"},
        {"SP_WEB_HOST": "contoso-my.sharepoint.com"},
        {"SP_WEB_HOST": "contoso.sharepoint.com.evil.com"},
        {"SP_WEB_HOST": "contoso.sharepoint.com", "SP_BROWSER_PROFILE": "relative"},
    ],
)
def test_web_config_refuses_bad_settings(env: dict[str, str]) -> None:
    with pytest.raises(SharepointConnectionError):
        load_web_config("acme", env)


def test_both_connections_offer_the_same_tools(web_env: pytest.MonkeyPatch) -> None:
    web = _tools(server._build_server())
    web_env.setenv("SP_CONNECTION", "graph")
    graph = _tools(server._build_server())
    assert set(web) - set(graph) == WEB_ONLY
    assert set(graph) <= set(web)
    for name, tool in graph.items():
        assert web[name].inputSchema == tool.inputSchema
        assert web[name].annotations == tool.annotations


def test_write_tools_need_the_write_switch(web_env: pytest.MonkeyPatch) -> None:
    web_env.setenv("SP_ALLOW_WRITES", "false")
    tools = _tools(server._build_server())
    assert "sp_drive_file_upload" not in tools
    assert all(t.annotations.readOnlyHint for name, t in tools.items() if name != "sp_auth_begin")


def test_calls_reach_the_web_client_or_explain_themselves(tenant: FakeTenant) -> None:
    tenant.answers[f"GET {SITE}/teams/a/_api/v2.0/drives"] = {"value": [{"name": "Documents"}]}
    mcp = WebFastMCP("t", CFG, writes=False, runner=lambda work: work(tenant))
    server.register_site_tools(mcp)

    async def call(name: str, args: dict[str, Any]) -> str:
        return str(await mcp.call_tool(name, args))

    assert "Documents" in asyncio.run(call("sp_site_drive_list", {"site_url": f"{SITE}/teams/a"}))
    with pytest.raises(Exception, match=r"unsupported.*SP_CONNECTION=graph"):
        asyncio.run(call("sp_site_trash_list", {"site_url": f"{SITE}/teams/a"}))
    assert _tools(mcp)["sp_site_trash_list"].description.startswith("NOT AVAILABLE")


def test_auth_status_and_begin(tenant: FakeTenant, monkeypatch: pytest.MonkeyPatch) -> None:
    assert login.status(CFG, tenant.client())["signed_in_user_upn"] == "ext-jane.doe@contoso.com"
    monkeypatch.setattr(login, "import_playwright", lambda: None)
    monkeypatch.setattr(login, "has_display", lambda: False)
    started: list[Any] = []
    monkeypatch.setattr("subprocess.Popen", lambda *a, **_: started.append(a))
    assert login.begin(CFG)["status"] == "none"
    assert started == []


def test_missing_extra_is_explained(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setitem(__import__("sys").modules, "playwright", None)
    with pytest.raises(WebError, match=r"mcp-server-sharepoint\[web\]"):
        browser.import_playwright()


def test_cli_never_signs_out_a_shared_browser_profile(
    web_env: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    assert cli.main(["logout"]) == 2
    assert "share the browser profile" in capsys.readouterr().err
    web_env.setenv("SP_CONNECTION", "nonsense")
    assert cli.main([]) == 2
