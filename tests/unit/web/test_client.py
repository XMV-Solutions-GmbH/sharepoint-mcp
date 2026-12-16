# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Unit tests for reading over the web connection and for its parsing helpers."""

from __future__ import annotations

import base64
from pathlib import Path

import pytest

from sharepoint_mcp.web.browser import Response, profile_in_use
from sharepoint_mcp.web.client import build_kql, checked_name, share_id, site_base, tenant_origin
from sharepoint_mcp.web.errors import WebError, safe_message

from .conftest import CFG, SITE, WHO, FakeTenant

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
    with pytest.raises(WebError, match="bad_input"):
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
