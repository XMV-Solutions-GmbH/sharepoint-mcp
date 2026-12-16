# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for the write restriction of the web connection."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from sharepoint_mcp.web.errors import WebError
from sharepoint_mcp.web.guard import OwnDrive, assert_own_item, assert_write_request, own_base_url

from .conftest import MY, OWN, PROPS, SITE, FakeTenant

DRIVE = OwnDrive(OWN, "b!own")
LOGIN = "i:0#.f|membership|ext-jane.doe@contoso.com"
PUT = f"{OWN}/_api/v2.0/drive/items/01ABC:/a%20b.txt:/content?@name.conflictBehavior=fail"


def test_own_base_url_accepts_the_own_onedrive() -> None:
    assert own_base_url(f"{OWN}/", LOGIN, MY) == OWN


@pytest.mark.parametrize(
    ("url", "login"),
    [
        (f"{MY}/personal/john_roe_contoso_com/", LOGIN),
        ("https://evil-my.sharepoint.com/personal/ext-jane_doe_contoso_com/", LOGIN),
        (f"{SITE}/personal/ext-jane_doe_contoso_com/", LOGIN),
        ("", LOGIN),
        (OWN, ""),
    ],
)
def test_own_base_url_refuses_everything_else(url: str, login: str) -> None:
    with pytest.raises(WebError, match="write_forbidden"):
        own_base_url(url, login, MY)


@pytest.mark.parametrize(
    ("method", "url"),
    [
        ("POST", f"{OWN}/_api/contextinfo"),
        ("PUT", PUT),
        ("DELETE", f"{OWN}/_api/v2.0/drive/items/01ABC"),
    ],
)
def test_guard_allows_the_three_shapes(method: str, url: str) -> None:
    assert_write_request(method, url, writes=True, own=DRIVE)
    with pytest.raises(WebError, match="write_disabled"):
        assert_write_request(method, url, writes=False, own=DRIVE)
    with pytest.raises(WebError, match="write_forbidden"):
        assert_write_request(method, url, writes=True, own=None)


@pytest.mark.parametrize(
    ("method", "url"),
    [
        ("PUT", PUT.replace("ext-jane_doe", "john_roe")),
        ("PUT", PUT.replace("-my.", ".")),
        ("PUT", PUT.replace("contoso_com/", "contoso_com2/")),
        ("PUT", PUT.replace("=fail", "=replace")),
        ("PUT", PUT.split("?")[0]),
        ("PUT", PUT.replace("a%20b.txt", "%2e%2e")),
        ("PUT", PUT.replace("/_api", "/../john_roe/_api")),
        ("DELETE", f"{OWN}/_api/v2.0/drives/other/items/01ABC"),
        ("DELETE", f"{OWN}/_api/v2.0/drive/root"),
        ("DELETE", f"{OWN}/_api/web"),
        ("DELETE", f"{OWN}/_api/v2.0/drive/items/01ABC/permissions/1"),
        ("DELETE", f"{OWN}/_api/v2.0/drive/items/01ABC\n"),
        ("PATCH", f"{OWN}/_api/v2.0/drive/items/01ABC"),
        ("POST", f"{OWN}/_api/v2.0/drive/items/01ABC/createLink"),
        ("POST", f"{OWN}/_api/v2.0/drive/items/01ABC/checkout"),
    ],
)
def test_guard_refuses_any_other_write(method: str, url: str) -> None:
    with pytest.raises(WebError, match="write_forbidden"):
        assert_write_request(method, url, writes=True, own=DRIVE)


@pytest.mark.parametrize(
    "raw",
    [
        {"parentReference": {"driveId": "b!other"}},
        {"parentReference": {"driveId": "b!own"}, "remoteItem": {"id": "1"}},
        {},
    ],
)
def test_own_item_refuses_foreign_items(raw: dict[str, Any]) -> None:
    assert_own_item({"parentReference": {"driveId": "b!own"}}, DRIVE)
    with pytest.raises(WebError, match="write_forbidden"):
        assert_own_item(raw, DRIVE)


# ── through the client ────────────────────────────────────────────────────


@pytest.fixture
def local_file(tmp_path: Path) -> str:
    path = tmp_path / "t.txt"
    path.write_text("hello")
    return str(path)


def test_upload_goes_to_the_own_onedrive_with_a_digest(tenant: FakeTenant, local_file: str) -> None:
    put = f"PUT {OWN}/_api/v2.0/drive/items/ROOT:/t.txt:/content?@name.conflictBehavior=fail"
    tenant.answers[put] = {"name": "t.txt", "size": 5}
    assert tenant.client().upload(local_file, OWN)["size"] == 5
    assert [key for key, _ in tenant.writes] == [f"POST {OWN}/_api/contextinfo", put]
    assert tenant.writes[1][1]["x-requestdigest"] == "digest"


def test_nothing_is_sent_while_writes_are_off(tenant: FakeTenant, local_file: str) -> None:
    client = tenant.client(writes=False)
    with pytest.raises(WebError, match="write_disabled"):
        client.upload(local_file, OWN)
    with pytest.raises(WebError, match="write_disabled"):
        client.delete_file(OWN, "t.txt")
    assert tenant.calls == []


def test_upload_refuses_a_team_site(tenant: FakeTenant, local_file: str) -> None:
    tenant.answers[f"GET {SITE}/teams/a/_api/v2.0/drive/root"] = {
        "id": "R",
        "folder": {},
        "parentReference": {"driveId": "b!team"},
    }
    with pytest.raises(WebError, match="write_forbidden"):
        tenant.client().upload(local_file, f"{SITE}/teams/a")
    assert tenant.writes == []


def test_writes_stop_when_the_profile_names_another_onedrive(tenant: FakeTenant) -> None:
    tenant.answers[PROPS] = {"PersonalUrl": f"{MY}/personal/john_roe_contoso_com/"}
    with pytest.raises(WebError, match="write_forbidden"):
        tenant.client().delete_file(OWN, "t.txt")
    assert tenant.writes == []


def test_delete_takes_one_own_file_by_id_and_version(tenant: FakeTenant) -> None:
    root = f"GET {OWN}/_api/v2.0/drive/root:"
    own = {"eTag": '"v1"', "parentReference": {"driveId": "b!own"}}
    tenant.answers[f"{root}/d/t.txt"] = {"id": "F1", "file": {}, **own}
    tenant.answers[f"{root}/d"] = {"id": "D1", "folder": {}, **own}
    tenant.answers[f"DELETE {OWN}/_api/v2.0/drive/items/F1"] = {}
    client = tenant.client()
    for site, path, kind in (
        (OWN, "d", "bad_input"),
        (OWN, "../x", "bad_input"),
        (OWN, "", "bad_input"),
        (f"{SITE}/teams/a", "t.txt", "write_forbidden"),
    ):
        with pytest.raises(WebError, match=kind):
            client.delete_file(site, path)
    assert tenant.writes == []
    assert client.delete_file(OWN, "d/t.txt") == {
        "deleted": True,
        "path": "d/t.txt",
    }
    key, headers = tenant.writes[1]
    assert key == f"DELETE {OWN}/_api/v2.0/drive/items/F1"
    assert headers["if-match"] == '"v1"'
