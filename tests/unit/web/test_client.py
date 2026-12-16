# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for reading over the web connection and for its parsing helpers."""

from __future__ import annotations

import base64
from pathlib import Path
from typing import Any

import pytest

from sharepoint_mcp.web.browser import Response, profile_in_use
from sharepoint_mcp.web.client import (
    MAX_BYTES,
    build_kql,
    checked_name,
    share_id,
    site_base,
    tenant_origin,
)
from sharepoint_mcp.web.errors import WebError, safe_message

from .conftest import CFG, MY, PROPS, SITE, WHO, FakeTenant

ROOT = f"GET {SITE}/teams/a/_api/v2.0/drive/root"


@pytest.mark.parametrize(
    "url",
    [
        "https://evil.com/x",
        "http://contoso.sharepoint.com/",
        "https://contoso.sharepoint.com.evil.com/",
        "https://a@contoso.sharepoint.com/",
        "x",
    ],
)
def test_urls_outside_the_tenant_are_refused(url: str) -> None:
    with pytest.raises(WebError, match="bad_input"):
        tenant_origin(url, CFG)


def test_site_base_tells_sites_from_items() -> None:
    assert site_base(f"{SITE}/") == SITE
    assert site_base(f"{SITE}/teams/a/") == f"{SITE}/teams/a"
    assert site_base(f"{SITE}/sites/a/SitePages/Home.aspx") == f"{SITE}/sites/a"
    assert site_base(f"{SITE}/teams/a/Shared%20Documents") is None
    assert site_base(f"{SITE}/:f:/g/personal/abc") is None


def test_share_id_round_trips() -> None:
    link = f"{SITE}/:f:/r/teams/ä/A%20-%20B?e=5%3aab&at=9"
    encoded = share_id(link)
    assert encoded.startswith("u!") and "=" not in encoded
    padded = encoded[2:] + "=" * (-len(encoded[2:]) % 4)
    assert base64.urlsafe_b64decode(padded).decode() == link


def test_build_kql_scopes_and_refuses_injection() -> None:
    kql = build_kql(
        "plan", CFG, site=f"{SITE}/teams/a", folder="/Docs/x y", file_type=".docx",
        modified_after="2026-01-02",
    )  # fmt: skip
    assert kql == (
        "(plan) AND (IsDocument:true OR IsContainer:true)"
        f' AND path:"{SITE}/teams/a" AND path:"{SITE}/teams/a/Docs/x y"'
        " AND filetype:docx AND LastModifiedTime>=2026-01-02"
    )
    with pytest.raises(WebError):
        build_kql("a", CFG, file_type="x OR y")
    with pytest.raises(WebError):
        build_kql("a", CFG, modified_after="yesterday")
    with pytest.raises(WebError):
        build_kql("a", CFG, site="https://evil.com")


@pytest.mark.parametrize("name", ["", "..", "a/b", "a\\b", "a:b", " a", "a.", "~$a.docx"])
def test_bad_names_are_refused(name: str) -> None:
    with pytest.raises(WebError):
        checked_name(name)


def test_safe_message_drops_call_log_and_query() -> None:
    err = RuntimeError("failed https://h/d?tempauth=SECRET x\n - cookie: FedAuth=SECRET")
    assert safe_message(err) == "failed https://h/d?... x"


def test_list_folder_pages_up_to_the_limit(tenant: FakeTenant) -> None:
    tenant.answers[ROOT] = {"id": "r", "folder": {}, "parentReference": {"driveId": "b!d"}}
    url = f"{SITE}/_api/v2.0/drives/b!d/items/r/children?$top=3"
    remote = {"webUrl": "theirs", "folder": {}}
    tenant.answers[f"GET {url}"] = {
        "value": [{"name": "1", "file": {}}, {"name": "2", "webUrl": "own", "remoteItem": remote}],
        "@odata.nextLink": f"{url}&p=2",
    }
    tenant.answers[f"GET {url}&p=2"] = {"value": [{"name": "3"}, {"name": "4"}]}
    items = tenant.client().list_folder(f"{SITE}/teams/a", limit=3)
    assert [i["name"] for i in items] == ["1", "2", "3"]
    assert (items[1]["type"], items[1]["web_url"]) == ("folder", "theirs")


def test_list_folder_refuses_a_foreign_paging_link(tenant: FakeTenant) -> None:
    tenant.answers[ROOT] = {"id": "r", "folder": {}, "parentReference": {"driveId": "b!d"}}
    evil = "https://evil.com/next"
    tenant.answers[f"GET {SITE}/_api/v2.0/drives/b!d/items/r/children?$top=100"] = {
        "value": [{"name": "1", "file": {}}],
        "@odata.nextLink": evil,
    }
    # Both the probe and the page would succeed there, so only the host check can refuse.
    tenant.answers[f"GET https://evil.com{WHO}"] = {"LoginName": "x"}
    tenant.answers[f"GET {evil}"] = {"value": [{"name": "2", "file": {}}]}
    with pytest.raises(WebError, match="bad_input"):
        tenant.client().list_folder(f"{SITE}/teams/a")
    assert not any("evil.com" in key for key, _ in tenant.calls)


def test_read_file_follows_redirects_inside_the_tenant_only(tenant: FakeTenant) -> None:
    content = f"GET {SITE}/_api/v2.0/drives/b!d/items/f/content"
    tenant.answers[ROOT] = {
        "id": "f", "name": "x.txt", "file": {}, "parentReference": {"driveId": "b!d"},
    }  # fmt: skip
    tenant.answers[content] = Response(302, headers={"location": f"{SITE}/dl?t=1"})
    tenant.answers[f"GET {SITE}/dl?t=1"] = Response(200, b"ok")
    path = Path(tenant.client().read_file(f"{SITE}/teams/a"))
    try:
        assert path.suffix == ".txt"
        assert path.read_bytes() == b"ok"
    finally:
        path.unlink()
    tenant.answers[content] = Response(302, headers={"location": "https://evil.com/"})
    with pytest.raises(WebError, match="outside the tenant"):
        tenant.client().read_file(f"{SITE}/teams/a")
    assert not any("evil.com" in key for key, _ in tenant.calls)


def test_expired_session_refusal_and_missing_file_differ(tenant: FakeTenant) -> None:
    denied = b'{"error":{"code":"accessDenied","message":"Blocked"}}'
    missing = b'{"error":{"code":"accessDenied","message":"(HRESULT: 0x80070002)"}}'
    tenant.answers[ROOT] = Response(403, denied)
    with pytest.raises(WebError, match=r"access_denied.*status 403: accessDenied Blocked"):
        tenant.client().resolve_item(f"{SITE}/teams/a")
    tenant.answers[ROOT] = Response(403, missing)
    with pytest.raises(WebError, match="not_found"):
        tenant.client().resolve_item(f"{SITE}/teams/a")
    tenant.answers[f"GET {SITE}{WHO}"] = Response(401)
    tenant.sign_in_works = False
    with pytest.raises(WebError, match="auth_expired"):
        tenant.client().resolve_item(f"{SITE}/teams/a")


def test_profile_in_use_reads_the_process_list(tmp_path: Path) -> None:
    (tmp_path / "12").mkdir()
    (tmp_path / "12" / "cmdline").write_bytes(b"chrome\0--user-data-dir=/p/one\0")
    assert profile_in_use(Path("/p/one"), tmp_path)
    assert not profile_in_use(Path("/p/on"), tmp_path)


# ── what may be saved as the file ─────────────────────────────────────────

CONTENT = f"GET {SITE}/_api/v2.0/drives/b!d/items/f/content"
DOWNLOAD = f"{SITE}/teams/a/_layouts/15/download.aspx?UniqueId=1"


def _file(name: str = "x.txt", size: int | None = None) -> dict[str, Any]:
    raw = {"id": "f", "name": name, "file": {}, "parentReference": {"driveId": "b!d"}}
    return raw if size is None else {**raw, "size": size}


@pytest.mark.parametrize(
    ("location", "expected"),
    [
        ("/_layouts/15/AccessDenied.aspx?Source=x", "access_denied"),
        ("/_layouts/15/Authenticate.aspx?Source=x", "auth_expired"),
        ("/_forms/default.aspx", "auth_expired"),
        ("https://login.microsoftonline.com/common", "auth_expired"),
        ("/teams/a/SitePages/Home.aspx", "instead of the file"),
        ("/_layouts/15/other", "instead of the file"),
        ("", "without a target"),
    ],
)
def test_read_file_refuses_redirects_to_pages(
    tenant: FakeTenant, location: str, expected: str
) -> None:
    tenant.answers[ROOT] = _file()
    tenant.answers[CONTENT] = Response(302, headers={"location": location} if location else {})
    with pytest.raises(WebError, match=expected):
        tenant.client().read_file(f"{SITE}/teams/a")
    assert tenant.calls[-1][0] == CONTENT


@pytest.mark.parametrize(
    ("raw", "answer", "expected"),
    [
        (_file(size=9), Response(200, b"short"), "5 of 9 bytes"),
        (_file("x.docx", 9), Response(200, b"short", {"content-length": "8"}), "8 announced"),
        (_file(size=3), Response(200, b"short", {"content-length": "4"}), "4 announced"),
        (_file("x.docx", 9), Response(200, b""), "0 of 9 bytes"),
        (_file(), Response(200, b"<html>", {"content-type": "text/html; charset=utf-8"}), "page"),
        # Accepted: a protected PDF grows on download.
        (_file("x.pdf", 3), Response(200, b"short"), None),
        (_file("x.pdf", 3), Response(200, b"short", {"content-length": "5"}), None),
        # Accepted: SharePoint may list an Office file with a slightly different size.
        (_file("x.docx", 9), Response(200, b"short"), None),
        (_file("x.html", 6), Response(200, b"<html>", {"content-type": "text/html"}), None),
        (_file(size=0), Response(200, b""), None),
        (_file(size=5), Response(200, b"short", {"content-length": "5"}), None),
    ],
)
def test_read_file_checks_what_it_received(
    tenant: FakeTenant, raw: dict[str, Any], answer: Response, expected: str | None
) -> None:
    tenant.answers[ROOT] = raw
    tenant.answers[CONTENT] = Response(302, headers={"location": DOWNLOAD})
    tenant.answers[f"GET {DOWNLOAD}"] = answer
    if expected:
        with pytest.raises(WebError, match=rf"transport.*{expected}"):
            tenant.client().read_file(f"{SITE}/teams/a")
    else:
        path = Path(tenant.client().read_file(f"{SITE}/teams/a"))
        assert path.read_bytes() == answer.body
        path.unlink()


def test_read_file_names_size_and_limit(tenant: FakeTenant) -> None:
    tenant.answers[ROOT] = _file(size=MAX_BYTES + 1024 * 1024)
    tenant.answers[CONTENT] = Response(200, b"x")
    with pytest.raises(WebError, match=r"bad_input.*26\.0 MB; the limit is 25 MB"):
        tenant.client().read_file(f"{SITE}/teams/a")
    assert CONTENT not in [key for key, _ in tenant.calls]


# ── session probe ─────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("probe", "expected"),
    [
        (Response(429), "transport.*429"),
        (Response(500), "transport.*500"),
        (Response(503), "transport.*503"),
        (Response(302, headers={"location": f"{SITE}/elsewhere"}), "transport.*302"),
        (Response(401), "auth_expired"),
        (Response(403), "auth_expired"),
        (Response(302, headers={"location": f"{SITE}/_forms/default.aspx"}), "auth_expired"),
    ],
)
def test_only_a_missing_session_is_called_expired(
    tenant: FakeTenant, probe: Response, expected: str
) -> None:
    tenant.answers[f"GET {SITE}{WHO}"] = probe
    tenant.sign_in_works = False
    with pytest.raises(WebError, match=expected):
        tenant.client().drives(f"{SITE}/teams/a")


def test_sites_work_without_access_to_the_root_site(tenant: FakeTenant) -> None:
    tenant.answers[f"GET {SITE}{WHO}"] = Response(403)
    tenant.answers[f"GET {SITE}/teams/a/_api/v2.0/drives"] = {"value": [{"name": "Documents"}]}
    assert tenant.client().drives(f"{SITE}/teams/a")[0]["name"] == "Documents"
    assert tenant.client().signed_in_user() == "ext-jane.doe@contoso.com"
    tenant.answers[f"GET {MY}{WHO}"] = Response(403)
    with pytest.raises(WebError, match="access_denied"):
        tenant.client().signed_in_user()


def test_shared_list_works_without_a_confirmed_own_onedrive() -> None:
    class Searchable(FakeTenant):
        def send(self, method: str, url: str, *args: Any, **kwargs: Any) -> Response:
            res = super().send(method, url, *args, **kwargs)
            return Response(200, b"{}") if "/_api/search/query" in url else res

    tenant = Searchable()
    shared = f"GET {MY}/_api/v2.0/me/drive/sharedWithMe"
    tenant.answers[shared] = {"value": [{"name": "a.txt", "file": {}}]}
    assert tenant.client().shared_with_me()["note"] is None
    assert sum("-path" in key for key, _ in tenant.calls) == 2
    tenant.calls.clear()
    tenant.answers[PROPS] = {"PersonalUrl": f"{MY}/personal/someone_else/"}
    result = tenant.client().shared_with_me()
    assert [item["name"] for item in result["shared_list"]] == ["a.txt"]
    assert "own items are included" in result["note"]
    assert not any("-path" in key for key, _ in tenant.calls)


@pytest.mark.parametrize("status", [429, 503])
def test_shared_list_does_not_hide_other_failures(tenant: FakeTenant, status: int) -> None:
    tenant.answers[PROPS] = Response(status)
    with pytest.raises(WebError, match=f"transport.*{status}"):
        tenant.client().shared_with_me()
    assert not any("/_api/search/query" in key for key, _ in tenant.calls)
