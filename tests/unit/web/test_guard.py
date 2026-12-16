# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for the write restriction of the web connection."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from sharepoint_mcp.web import client as client_module
from sharepoint_mcp.web.browser import Response
from sharepoint_mcp.web.client import MAX_BYTES, _Session
from sharepoint_mcp.web.errors import WebError
from sharepoint_mcp.web.guard import (
    OwnDrive,
    assert_own_item,
    assert_write_request,
    odata_literal,
    own_base_url,
)

from .conftest import CFG, MY, OWN, PROPS, SITE, FakeTenant

LIBRARY = "/personal/ext-jane_doe_contoso_com/Documents"
DRIVE = OwnDrive(OWN, "b!own", LIBRARY)
LOGIN = "i:0#.f|membership|ext-jane.doe@contoso.com"
UID = "0a1b2c3d-0000-4000-8000-00000000000f"


def _add(folder: str = LIBRARY, name: str = "t.txt") -> str:
    return (
        f"{OWN}/_api/web/GetFolderByServerRelativeUrl('{folder}')"
        f"/Files/add(url='{name}',overwrite=false)"
    )


ADD = _add()
RECYCLE = f"{OWN}/_api/web/GetFileById('{UID}')/recycle()"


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
    "url",
    [
        f"{OWN}/_api/contextinfo",
        ADD,
        _add(f"{LIBRARY}/a%20b", "it%27%27s%20%28new%29.txt"),
        RECYCLE,
    ],
)
def test_guard_allows_the_three_shapes(url: str) -> None:
    assert_write_request("POST", url, writes=True, own=DRIVE)
    with pytest.raises(WebError, match="write_disabled"):
        assert_write_request("POST", url, writes=False, own=DRIVE)
    with pytest.raises(WebError, match="write_forbidden"):
        assert_write_request("POST", url, writes=True, own=None)
    for method in ("PUT", "DELETE", "PATCH"):
        with pytest.raises(WebError, match="write_forbidden"):
            assert_write_request(method, url, writes=True, own=DRIVE)


@pytest.mark.parametrize(
    "url",
    [
        ADD.replace(OWN, f"{MY}/personal/john_roe_contoso_com", 1),
        ADD.replace(OWN, f"{SITE}/teams/a", 1),
        ADD.replace("overwrite=false", "overwrite=true"),
        ADD.replace(",overwrite=false", ""),
        _add("/personal/john_roe_contoso_com/Documents"),
        _add("/personal/ext-jane_doe_contoso_com/Style%20Library"),
        _add(f"{LIBRARY}2"),
        _add(f"{LIBRARY}/../../john_roe_contoso_com/Documents"),
        _add(f"{LIBRARY}/%2e%2e/Other"),
        _add(f"{LIBRARY}%27)/Files/add(url=%27x"),
        _add(name="%2e%2e"),
        _add(name="a%2fb.txt"),
        _add(name="a%27b.txt"),
        _add(name="a%2525.txt"),
        RECYCLE.replace("/recycle()", ""),
        RECYCLE.replace("GetFileById", "GetFolderById"),
        RECYCLE.replace(UID, "x"),
        RECYCLE + "\n",
        f"{OWN}/_api/web/GetFileById('{UID}')/CheckOut()",
        f"{OWN}/_api/v2.0/drive/items/01ABC/createLink",
        f"{OWN}/_api/web",
    ],
)
def test_guard_refuses_any_other_write(url: str) -> None:
    with pytest.raises(WebError, match="write_forbidden"):
        assert_write_request("POST", url, writes=True, own=DRIVE)


def test_odata_literal_escapes_quotes_and_refuses_ambiguous_names() -> None:
    assert_write_request("POST", _add(name=odata_literal("it's (1) ä.txt")), writes=True, own=DRIVE)
    for name in ("a#b", "100%"):
        with pytest.raises(WebError, match="bad_input"):
            odata_literal(name)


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


LOOKUP = f"GET {OWN}/_api/web/GetFileByServerRelativeUrl('{LIBRARY}/{{}}')"
SELECT = "?$select=UniqueId,ServerRelativeUrl"


def test_upload_goes_to_the_own_onedrive_with_a_digest(tenant: FakeTenant, local_file: str) -> None:
    tenant.answers[f"POST {ADD}"] = {
        "Name": "t.txt",
        "Length": "5",
        "ServerRelativeUrl": f"{LIBRARY}/t.txt",
    }
    result = tenant.client().upload(local_file, OWN)
    assert (result["size"], result["web_url"]) == (5, f"{OWN}/Documents/t.txt")
    assert [key for key, _ in tenant.writes] == [f"POST {OWN}/_api/contextinfo", f"POST {ADD}"]
    assert tenant.writes[1][1]["x-requestdigest"] == "digest"


def test_upload_never_overwrites(tenant: FakeTenant, local_file: str) -> None:
    body = b'{"odata.error":{"code":"-2130575257, SPException","message":{"value":"exists"}}}'
    tenant.answers[f"POST {ADD}"] = Response(400, body)
    with pytest.raises(WebError, match="conflict"):
        tenant.client().upload(local_file, OWN)
    tenant.calls.clear()
    tenant.answers[LOOKUP.format("t.txt") + SELECT] = {"UniqueId": UID}
    with pytest.raises(WebError, match="conflict"):
        tenant.client().upload(local_file, OWN)
    assert tenant.writes == []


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


def test_delete_recycles_one_own_file(tenant: FakeTenant) -> None:
    root = f"GET {OWN}/_api/v2.0/drive/root:"
    own = {"parentReference": {"driveId": "b!own"}}
    tenant.answers[f"{root}/d/t.txt"] = {"id": "F1", "file": {}, **own}
    tenant.answers[f"{root}/d"] = {"id": "D1", "folder": {}, **own}
    tenant.answers[LOOKUP.format("d/t.txt") + SELECT] = {"UniqueId": UID}
    tenant.answers[f"POST {RECYCLE}"] = {"value": UID}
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
    assert client.delete_file(OWN, "d/t.txt") == {"deleted": True, "path": "d/t.txt"}
    assert [key for key, _ in tenant.writes] == [f"POST {OWN}/_api/contextinfo", f"POST {RECYCLE}"]


# ── a write refused by SharePoint ─────────────────────────────────────────

PERMISSIONS = f"GET {OWN}/_api/web/GetList(@l)/EffectiveBasePermissions?@l='{LIBRARY}'"
DENIED = Response(
    403, b'{"odata.error":{"code":"-2147024891, Denied","message":{"value":"Access denied."}}}'
)
ORIGINAL = r"status 403: -2147024891, Denied Access denied\."


@pytest.mark.parametrize(
    ("permissions", "expected"),
    [
        # View only, then a full set without "add items" (0x2): the exact bit counts.
        ({"High": "0", "Low": "1"}, "no_write_permission.*You have no write permission here"),
        ({"High": "0", "Low": "4294705149"}, "no_write_permission.*You have no write permission"),
        (
            {"High": "2147483647", "Low": "4294705151"},
            "write_refused.*You have write permission, but SharePoint refused this request",
        ),
        (Response(403), "write_refused.*could not be read, so the cause is unknown"),
        (Response(200, b"<html>"), "write_refused.*could not be read, so the cause is unknown"),
        ({}, "write_refused.*could not be read, so the cause is unknown"),
    ],
)
def test_refused_upload_names_the_cause(
    tenant: FakeTenant, local_file: str, permissions: Any, expected: str
) -> None:
    tenant.answers[f"POST {ADD}"] = DENIED
    tenant.answers[PERMISSIONS] = permissions
    with pytest.raises(WebError, match=rf"{expected}.*{ORIGINAL}"):
        tenant.client().upload(local_file, OWN)


def test_refused_delete_checks_the_delete_permission(tenant: FakeTenant) -> None:
    tenant.answers[f"GET {OWN}/_api/v2.0/drive/root:/t.txt"] = {
        "file": {},
        "parentReference": {"driveId": "b!own"},
    }
    tenant.answers[LOOKUP.format("t.txt") + SELECT] = {"UniqueId": UID}
    tenant.answers[f"POST {RECYCLE}"] = DENIED
    for low, expected in (("7", "no_write_permission"), ("8", "write_refused.*You have write")):
        tenant.answers[PERMISSIONS] = {"High": "0", "Low": low}
        with pytest.raises(WebError, match=rf"{expected}.*{ORIGINAL}"):
            tenant.client().delete_file(OWN, "t.txt")


def test_refused_form_digest_is_explained_too(tenant: FakeTenant, local_file: str) -> None:
    tenant.answers[f"POST {OWN}/_api/contextinfo"] = DENIED
    tenant.answers[PERMISSIONS] = {"High": "0", "Low": "15"}
    with pytest.raises(WebError, match=r"write_refused.*You have write permission"):
        tenant.client().upload(local_file, OWN)


# ── each check is wired in on its own ─────────────────────────────────────


def test_a_forbidden_write_is_refused_before_the_form_digest(tenant: FakeTenant) -> None:
    with pytest.raises(WebError, match="write_forbidden"):
        _Session(tenant, CFG, writes=True).write("/_api/web", 2)
    assert tenant.writes == []


def test_every_single_post_passes_the_guard(
    tenant: FakeTenant, local_file: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    sent_when_checked: list[tuple[str, int]] = []

    def spy(method: str, url: str, **kwargs: Any) -> None:
        sent_when_checked.append((f"{method} {url}", len(tenant.writes)))
        assert_write_request(method, url, **kwargs)

    monkeypatch.setattr(client_module, "assert_write_request", spy)
    tenant.answers[f"POST {ADD}"] = {"Name": "t.txt"}
    tenant.client().upload(local_file, OWN)
    # The n-th request was checked when n-1 had been sent, that is directly before it.
    for index, (key, _) in enumerate(tenant.writes):
        assert (key, index) in sent_when_checked


SHORTCUT = {"webUrl": f"{OWN}/Documents/link", "parentReference": {"driveId": "b!own"}}


def test_upload_refuses_a_shortcut_that_looks_like_an_own_folder(
    tenant: FakeTenant, local_file: str
) -> None:
    raw = {**SHORTCUT, "folder": {}, "remoteItem": {"id": "theirs"}}
    tenant.answers[f"GET {OWN}/_api/v2.0/drive/root"] = raw
    tenant.answers[f"POST {_add(f'{LIBRARY}/link')}"] = {"Name": "t.txt"}
    with pytest.raises(WebError, match="write_forbidden"):
        tenant.client().upload(local_file, OWN)
    assert tenant.writes == []


def test_delete_refuses_a_shortcut_that_looks_like_an_own_file(tenant: FakeTenant) -> None:
    raw = {**SHORTCUT, "file": {}, "remoteItem": {"id": "theirs"}}
    tenant.answers[f"GET {OWN}/_api/v2.0/drive/root:/link"] = raw
    tenant.answers[LOOKUP.format("link") + SELECT] = {"UniqueId": UID}
    tenant.answers[f"POST {RECYCLE}"] = {"value": UID}
    with pytest.raises(WebError, match="write_forbidden"):
        tenant.client().delete_file(OWN, "link")
    assert tenant.writes == []


def test_upload_names_size_and_limit(tenant: FakeTenant, tmp_path: Path) -> None:
    big = tmp_path / "big.bin"
    with big.open("wb") as file:
        file.truncate(MAX_BYTES + 1024 * 1024)
    tenant.answers[f"POST {_add(name='big.bin')}"] = {"Name": "big.bin"}
    with pytest.raises(WebError, match=r"bad_input.*26\.0 MB; the limit is 25 MB"):
        tenant.client().upload(str(big), OWN)
    assert tenant.calls == []


# ── the answer to a write is lost ─────────────────────────────────────────


class _LosesAnswers(FakeTenant):
    lost = ADD

    def send(self, method: str, url: str, *args: Any, **kwargs: Any) -> Response:
        if url == self.lost:
            raise RuntimeError("Timeout 120000ms exceeded.\n  cookie: FedAuth=SECRET")
        return super().send(method, url, *args, **kwargs)


def test_a_lost_answer_leaves_the_outcome_open(local_file: str) -> None:
    with pytest.raises(WebError, match=r"outcome_unknown.*List the folder first") as caught:
        _LosesAnswers().client().upload(local_file, OWN)
    assert "SECRET" not in str(caught.value)
    assert "Retry once" not in str(caught.value)


@pytest.mark.parametrize("answer", [Response(504), Response(500), Response(200, b"<html>")])
def test_a_useless_answer_leaves_the_outcome_open(
    tenant: FakeTenant, local_file: str, answer: Response
) -> None:
    tenant.answers[f"POST {ADD}"] = answer
    with pytest.raises(WebError, match="outcome_unknown"):
        tenant.client().upload(local_file, OWN)


def test_a_failure_before_the_write_is_no_open_outcome(tenant: FakeTenant, local_file: str) -> None:
    tenant.answers[f"POST {OWN}/_api/contextinfo"] = Response(503)
    with pytest.raises(WebError, match="transport"):
        tenant.client().upload(local_file, OWN)
