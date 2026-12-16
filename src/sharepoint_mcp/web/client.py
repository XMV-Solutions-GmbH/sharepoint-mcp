# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""SharePoint operations of the web connection.

They use the REST endpoints SharePoint's own web client calls: `/_api/v2.0` (the same
driveItem model as Microsoft Graph) and `/_api/search`. Results have the same shape as
those of the Graph tools.
"""

from __future__ import annotations

import base64
import json
import re
from pathlib import Path, PurePosixPath
from typing import Any
from urllib.parse import quote, unquote, urljoin, urlparse

from sharepoint_mcp.connection import WebConfig
from sharepoint_mcp.tools._common import parse_sharepoint_url
from sharepoint_mcp.tools.list_folder import _extract_items
from sharepoint_mcp.tools.read import _write_temp
from sharepoint_mcp.tools.sites import _one_drive
from sharepoint_mcp.web.browser import Http, Response, Runner
from sharepoint_mcp.web.errors import WebError, safe_message
from sharepoint_mcp.web.guard import (
    OwnDrive,
    assert_own_item,
    assert_write_request,
    odata_literal,
    own_base_url,
)

# Transfers through the browser are slow and block the server meanwhile.
MAX_MB = 25
MAX_BYTES = MAX_MB * 1024 * 1024
# SharePoint writes properties into these files, so the listed size can differ slightly.
_OFFICE = re.compile(r"\.(doc|dot|xls|xlt|xlsb|ppt|pot|pps|vsd|one)[a-z]?$", re.IGNORECASE)
_JSON = {"accept": "application/json;odata=nometadata"}
_HIT_PROPS = "Title,Path,IsContainer,Size,LastModifiedTime,Author"
# Bits of SharePoint's EffectiveBasePermissions, low half.
_ADD_ITEMS = 0x2
_DELETE_ITEMS = 0x8
_SITE = re.compile(r"/(sites|teams|portals|personal)/[^/:]+", re.IGNORECASE)
_BAD_NAME = re.compile(r'["*:<>?/\\|\x00-\x1f]|^[\s.]|[\s.]$|^~\$|^$')


# ── pure helpers ──────────────────────────────────────────────────────────


def tenant_origin(url: str, cfg: WebConfig) -> str:
    """Return the origin of `url`; refuse anything outside the tenant.

    The session's cookies and the users' file URLs go to these two hosts only.
    """
    parts = urlparse(url.strip())
    origin = f"{parts.scheme}://{parts.netloc}".lower()
    if origin not in (cfg.site_origin, cfg.my_origin):
        raise WebError("bad_input", f"The URL must be on {cfg.site_origin} or {cfg.my_origin}.")
    return origin


def site_base(url: str) -> str | None:
    """Return the site's URL if `url` names a site or its home page, else None."""
    parts = urlparse(url.strip())
    path = re.sub(r"/SitePages/[^/]*\.aspx$", "", parts.path, flags=re.IGNORECASE).rstrip("/")
    if path and not _SITE.fullmatch(path):
        return None
    return f"{parts.scheme}://{parts.netloc}{path}"


def share_id(url: str) -> str:
    """Encode a URL or sharing link for the `shares` endpoint."""
    return "u!" + base64.urlsafe_b64encode(url.encode()).rstrip(b"=").decode()


def build_kql(
    query: str,
    cfg: WebConfig,
    *,
    site: str | None = None,
    folder: str | None = None,
    file_type: str | None = None,
    modified_after: str | None = None,
) -> str:
    """Build the file search query; the filters cannot break out of their clause."""
    parts = [f"({query.strip()})", "(IsDocument:true OR IsContainer:true)"]
    if folder and folder.startswith("/"):
        folder = (site or cfg.site_origin).rstrip("/") + folder
    for scope in (site, folder):
        if scope:
            tenant_origin(scope, cfg)
            path = unquote(scope.strip().split("?")[0]).replace('"', "").rstrip("/")
            parts.append(f'path:"{path}"')
    if file_type:
        if not re.fullmatch(r"\.?[A-Za-z0-9]{1,10}", file_type):
            raise WebError("bad_input", "file_type must be an extension such as docx.")
        parts.append(f"filetype:{file_type.lstrip('.')}")
    if modified_after:
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}(T[\d:.]+Z?)?", modified_after):
            raise WebError("bad_input", "modified_after must be an ISO date.")
        parts.append(f"LastModifiedTime>={modified_after}")
    return " AND ".join(parts)


def search_rows(payload: dict[str, Any]) -> tuple[int, list[dict[str, str]]]:
    """Turn a search response into its total and one dict per hit."""
    result = (payload.get("PrimaryQueryResult") or {}).get("RelevantResults") or {}
    rows = (result.get("Table") or {}).get("Rows") or []
    cells = [{c["Key"]: c.get("Value") or "" for c in row.get("Cells") or []} for row in rows]
    return int(result.get("TotalRows") or 0), cells


def _hit(row: dict[str, str]) -> dict[str, Any]:
    url = row.get("Path", "")
    folder = row.get("IsContainer") == "true"
    return {
        "name": url.rsplit("/", 1)[-1] or row.get("Title"),
        "type": "folder" if folder else "file",
        "path": urlparse(url).path or None,
        "web_url": url,
        "last_modified": row.get("LastModifiedTime") or None,
        "author": row.get("Author") or None,
        # The index reports 0 for every folder.
        "size": int(row["Size"]) if row.get("Size") and not folder else None,
    }


def _item(raw: dict[str, Any]) -> dict[str, Any]:
    """Map a driveItem; one that only points into another drive is shown by its target."""
    return _extract_items({"value": [{**raw, **(raw.get("remoteItem") or {})}]})[0]


def server_path(url: str) -> str:
    """Return the decoded server-relative path of a folder URL."""
    return unquote(urlparse(url).path).rstrip("/")


def checked_name(name: str) -> str:
    """Return `name` if it is one plain path segment allowed in OneDrive."""
    if len(name) > 200 or _BAD_NAME.search(name):
        raise WebError("bad_input", "Not an allowed file name.")
    return name


def check_size(size: int) -> None:
    """Raise if a file is too large to transfer."""
    if size > MAX_BYTES:
        raise WebError(
            "bad_input", f"The file has {size / 1024 / 1024:.1f} MB; the limit is {MAX_MB} MB."
        )


def _is_sign_in(location: str) -> bool:
    parts = urlparse(location)
    path = parts.path.lower()
    return (
        (parts.hostname or "").startswith("login.")
        or path.endswith("/authenticate.aspx")
        or "/_forms/" in path
    )


def _wants_sign_in(res: Response) -> bool:
    """Whether an answer means that the session is missing or not accepted."""
    if 300 <= res.status < 400:
        return _is_sign_in(res.headers.get("location", ""))
    return res.status in (401, 403)


def download_target(res: Response, current: str, cfg: WebConfig) -> str:
    """Return where a download redirects to; refuse anything that is not file content.

    SharePoint also redirects to pages (access denied, sign-in) that answer with status
    200, which would otherwise be saved as the file.
    """
    location = res.headers.get("location", "")
    if not location:
        raise WebError("transport", f"SharePoint sent a redirect without a target ({res.status}).")
    target = urljoin(current, location)
    if _is_sign_in(target):
        raise WebError("auth_expired", "SharePoint asked for a sign-in instead of the file.")
    path = urlparse(target).path.lower()
    if path.endswith("/accessdenied.aspx"):
        raise WebError("access_denied", "SharePoint denied access to the file content.")
    is_page = path.endswith(".aspx") or "/_layouts/" in path
    if is_page and not path.endswith("/_layouts/15/download.aspx"):
        raise WebError("transport", "SharePoint redirected to a page instead of the file.")
    if f"{urlparse(target).scheme}://{urlparse(target).netloc}" not in (
        cfg.site_origin,
        cfg.my_origin,
    ):
        raise WebError("transport", "Refused: the download leads to a host outside the tenant.")
    return target


def checked_content(res: Response, raw: dict[str, Any]) -> bytes:
    """Return the body if it can be the file `raw` describes."""
    name = str(raw.get("name") or "")
    page = res.headers.get("content-type", "").lower().startswith("text/html")
    if page and not re.search(r"\.(x?html?|aspx|mht)$", name, re.IGNORECASE):
        raise WebError("transport", "SharePoint sent a web page instead of the file.")
    received = len(res.body)
    listed = raw.get("size")
    # More than listed is fine: SharePoint can change a file on download, e.g. to protect it.
    too_short = isinstance(listed, int) and received < listed
    if too_short and (not _OFFICE.search(name) or not received):
        raise WebError("transport", f"Incomplete file: {received} of {listed} bytes received.")
    announced = res.headers.get("content-length", "")
    if announced.isdigit() and "content-encoding" not in res.headers and int(announced) != received:
        raise WebError(
            "transport", f"Damaged download: {received} bytes received, {announced} announced."
        )
    return res.body


def _parse(res: Response) -> dict[str, Any]:
    try:
        payload = json.loads(res.body)
    except ValueError:
        payload = None
    if not isinstance(payload, dict):
        raise WebError("transport", "SharePoint did not answer with JSON.")
    return payload


def _check(res: Response) -> Response:
    if 200 <= res.status < 300:
        return res
    try:
        error = json.loads(res.body)
        error = error.get("error") or error.get("odata.error") or {}
        message = error.get("message")
        text = message.get("value") if isinstance(message, dict) else message
        detail = " ".join(str(part) for part in (error.get("code"), text) if part)
    except (ValueError, AttributeError):
        detail = ""
    # The classic API reports an existing file with this code and status 400.
    exists = "-2130575257" in detail
    # SharePoint reports a missing file as 403 with the HRESULT for "file not found".
    if res.status == 404 or "0x80070002" in detail:
        kind = "not_found"
    else:
        kinds = {401: "access_denied", 403: "access_denied", 409: "conflict", 412: "conflict"}
        kind = "conflict" if exists else kinds.get(res.status, "transport")
    detail = detail.rstrip(".") or "no detail"
    raise WebError(kind, f"SharePoint answered with status {res.status}: {detail}.")


# ── one tool call ─────────────────────────────────────────────────────────


class _Session:
    """The requests of one tool call: host check, session renewal, write guard."""

    def __init__(self, http: Http, cfg: WebConfig, *, writes: bool) -> None:
        self._http = http
        self._cfg = cfg
        self._writes = writes
        self._ready: set[str] = set()
        self._own: OwnDrive | None = None

    def _ensure(self, origin: str) -> None:
        """Renew the cookies of `origin` once, if it does not accept the present ones."""
        if origin in self._ready:
            return
        probe = f"{origin}/_api/web/currentuser?$select=LoginName"
        res = self._http.send("GET", probe, _JSON)
        if _wants_sign_in(res):
            arrived = self._http.sign_in(origin)
            res = self._http.send("GET", probe, _JSON)
            # Signed in, but without access to the root site: the request itself decides.
            no_root_access = arrived and res.status == 403
            if _wants_sign_in(res) and not no_root_access:
                raise WebError(
                    "auth_expired", f"{origin} did not accept the session (status {res.status})."
                )
            if no_root_access:
                self._ready.add(origin)
                return
        _check(res)
        self._ready.add(origin)

    def get(self, url: str) -> Response:
        self._ensure(tenant_origin(url, self._cfg))
        return self._http.send("GET", url, _JSON)

    def json(self, url: str) -> dict[str, Any]:
        return _parse(_check(self.get(url)))

    def login_name(self, origin: str) -> str:
        return str(self.json(f"{origin}/_api/web/currentuser?$select=LoginName").get("LoginName"))

    def own_drive(self) -> OwnDrive:
        if self._own is None:
            my = self._cfg.my_origin
            url = f"{my}/_api/SP.UserProfiles.PeopleManager/GetMyProperties?$select=PersonalUrl"
            personal = str(self.json(url).get("PersonalUrl") or "")
            base = own_base_url(personal, self.login_name(my), my)
            drive = self.json(f"{base}/_api/v2.0/drive")
            library = server_path(str(drive.get("webUrl") or ""))
            self._own = OwnDrive(base, str(drive.get("id") or ""), library)
        return self._own

    def write(self, path: str, needed: int, data: bytes | None = None) -> Response:
        """POST to `path` below the user's own OneDrive site.

        `needed` is the permission bit the write requires; it explains a refusal.
        """
        own = self.own_drive()

        def post(url: str, extra: dict[str, str], body: bytes | None) -> Response:
            assert_write_request("POST", url, writes=self._writes, own=own)
            changes_something = url == own.base_url + path
            try:
                res = self._http.send("POST", url, {**_JSON, **extra}, body)
            except Exception as err:
                if not changes_something:
                    raise
                raise WebError(
                    "outcome_unknown", f"The answer to the write was lost: {safe_message(err)}"
                ) from None
            if changes_something and (res.status >= 500 or res.status == 408):
                raise WebError(
                    "outcome_unknown", f"SharePoint failed during the write (status {res.status})."
                )
            try:
                return _check(res)
            except WebError as err:
                if res.status == 403 and err.kind == "access_denied":
                    raise self._explain_refusal(err, own, needed) from None
                raise

        # Check the real write before even asking for the form digest.
        assert_write_request("POST", own.base_url + path, writes=self._writes, own=own)
        digest = _parse(post(f"{own.base_url}/_api/contextinfo", {}, None))
        headers = {"x-requestdigest": str(digest.get("FormDigestValue") or "")}
        return post(own.base_url + path, headers, data)

    def _explain_refusal(self, refusal: WebError, own: OwnDrive, needed: int) -> WebError:
        """Tell a missing permission from a refusal for another reason."""
        original = refusal.message
        try:
            payload = self.json(
                f"{own.base_url}/_api/web/GetList(@l)/EffectiveBasePermissions"
                f"?@l='{odata_literal(own.library)}'"
            )
            granted = int(payload["Low"])
        except Exception:  # whatever goes wrong here must not hide the refusal
            return WebError(
                "write_refused",
                "SharePoint refused the write. Your permissions could not be read, so the cause "
                f"is unknown. {original}",
            )
        if granted & needed:
            return WebError(
                "write_refused",
                f"You have write permission, but SharePoint refused this request. {original}",
            )
        return WebError("no_write_permission", f"You have no write permission here. {original}")

    def own_file(self, path: str) -> dict[str, Any] | None:
        """Look up a file in the own OneDrive by server-relative path; None if missing."""
        url = f"{self.own_drive().base_url}/_api/web/GetFileByServerRelativeUrl('"
        try:
            return self.json(f"{url}{odata_literal(path)}')?$select=UniqueId,ServerRelativeUrl")
        except WebError as err:
            if err.kind == "not_found":
                return None
            raise

    def resolve(self, url: str) -> tuple[dict[str, Any], str]:
        """Resolve a site, library, folder or file URL or a sharing link to its driveItem."""
        origin = tenant_origin(url, self._cfg)
        base = site_base(url)
        if base:
            return self.json(f"{base}/_api/v2.0/drive/root"), origin
        return self.json(f"{origin}/_api/v2.0/shares/{share_id(url.strip())}/driveItem"), origin

    def search(self, kql: str, rows: int, start: int = 0) -> tuple[int, list[dict[str, str]]]:
        literal = quote(kql.replace("'", "''"), safe="")
        return search_rows(
            self.json(
                f"{self._cfg.site_origin}/_api/search/query?querytext='{literal}'"
                f"&startrow={start}&rowlimit={rows}&trimduplicates=false"
                f"&selectproperties='{_HIT_PROPS}'"
            )
        )


def _item_url(origin: str, raw: dict[str, Any]) -> str:
    drive_id = (raw.get("parentReference") or {}).get("driveId") or ""
    return f"{origin}/_api/v2.0/drives/{quote(drive_id, safe='!')}/items/{raw.get('id')}"


class WebClient:
    """The tools a web profile offers. Parameters match those of the Graph tools."""

    def __init__(self, cfg: WebConfig, runner: Runner, *, writes: bool = False) -> None:
        self._cfg = cfg
        self._runner = runner
        self._writes = writes

    def _run(self, work: Any) -> Any:
        return self._runner(lambda http: work(_Session(http, self._cfg, writes=self._writes)))

    def signed_in_user(self) -> str:
        """Return the user name; raises `auth_expired` without a session."""

        def work(s: _Session) -> str:
            name = ""
            refusal: WebError | None = None
            for origin in (self._cfg.my_origin, self._cfg.site_origin):
                try:
                    name = s.login_name(origin)
                except WebError as err:
                    if err.kind != "access_denied":
                        raise
                    refusal = err  # no access to this root site; the other one may tell
            if not name and refusal:
                raise refusal
            return name.split("|")[-1]

        return str(self._run(work))

    def sites(self, query: str | None = None) -> list[dict[str, Any]]:
        needle = (query or "").strip().lower()

        def work(s: _Session) -> list[dict[str, Any]]:
            rows: list[dict[str, str]] = []
            while len(rows) < 2000:
                total, page = s.search("contentclass:STS_Site", 200, len(rows))
                rows += page
                if not page or len(rows) >= total:
                    break
            return [
                {
                    "id": "",
                    "name": r.get("Title", ""),
                    "web_url": r.get("Path", ""),
                    "description": "",
                    "last_modified": r.get("LastModifiedTime", ""),
                }
                for r in rows
                if needle in f"{r.get('Title')} {r.get('Path')}".lower()
            ]

        return list(self._run(work))

    def drives(self, site_url: str) -> list[dict[str, Any]]:
        tenant_origin(site_url, self._cfg)
        base = site_base(site_url)
        if base is None:
            raise WebError("bad_input", "site_url must be the URL of a site.")
        payload = self._run(lambda s: s.json(f"{base}/_api/v2.0/drives"))
        return [_one_drive(d) for d in payload.get("value") or []]

    def list_folder(self, url: str, limit: int = 100) -> list[dict[str, Any]]:
        if limit <= 0:
            raise WebError("bad_input", "limit must be positive.")

        def work(s: _Session) -> list[dict[str, Any]]:
            raw, origin = s.resolve(url)
            if "folder" not in raw:
                raise WebError("bad_input", "The URL points to a file, not to a folder.")
            items: list[dict[str, Any]] = []
            following = f"{_item_url(origin, raw)}/children?$top={min(limit, 200)}"
            while following and len(items) < limit:
                page = s.json(following)
                items += [_item(child) for child in page.get("value") or []]
                following = str(page.get("@odata.nextLink") or "")
            return items[:limit]

        return list(self._run(work))

    def resolve_item(self, url: str) -> dict[str, Any]:
        return dict(self._run(lambda s: _item(s.resolve(url)[0])))

    def read_file(self, url: str) -> str:
        def work(s: _Session) -> str:
            raw, origin = s.resolve(url)
            if "file" not in raw:
                raise WebError("bad_input", "The URL points to a folder, not to a file.")
            check_size(int(raw.get("size") or 0))
            address = f"{_item_url(origin, raw)}/content"
            res = s.get(address)
            for _ in range(3):
                if not 300 <= res.status < 400:
                    break
                address = download_target(res, address, self._cfg)
                res = s.get(address)
            suffix = PurePosixPath(str(raw.get("name") or "")).suffix
            return _write_temp(checked_content(_check(res), raw), suffix=suffix)

        return str(self._run(work))

    def search(
        self,
        query: str,
        site: str | None = None,
        folder: str | None = None,
        file_type: str | None = None,
        modified_after: str | None = None,
        limit: int = 25,
    ) -> list[dict[str, Any]]:
        if not query.strip() or limit <= 0:
            raise WebError("bad_input", "query must not be empty and limit must be positive.")
        kql = build_kql(
            query,
            self._cfg,
            site=site,
            folder=folder,
            file_type=file_type,
            modified_after=modified_after,
        )
        return [_hit(row) for row in self._run(lambda s: s.search(kql, min(limit, 500)))[1]]

    def shared_with_me(self, limit: int = 50) -> dict[str, Any]:
        """Combine two sources, because neither is complete.

        SharePoint's own list holds mostly files. The search index knows what the user can
        read in other people's OneDrives, folders included.
        """
        if limit <= 0:
            raise WebError("bad_input", "limit must be positive.")
        cfg = self._cfg

        def work(s: _Session) -> dict[str, Any]:
            others = f'path:"{cfg.my_origin}/personal/"'
            note = None
            try:
                others += f' AND -path:"{s.own_drive().base_url}"'
            except WebError as err:
                if err.kind not in ("write_forbidden", "not_found", "access_denied"):
                    raise
                note = "Your own OneDrive could not be identified, so your own items are included."
            shared = s.json(f"{cfg.my_origin}/_api/v2.0/me/drive/sharedWithMe").get("value") or []
            folders, files = (
                s.search(f"{others} AND {kind}:true", min(limit, 500))[1]
                for kind in ("IsContainer", "IsDocument")
            )
            return {
                "shared_list": [_item(raw) for raw in shared[:limit]],
                "folders_in_other_onedrives": [_hit(row) for row in folders],
                "files_in_other_onedrives": [_hit(row) for row in files],
                "note": note,
            }

        return dict(self._run(work))

    # ── write: the user's own OneDrive only ───────────────────────────────

    def _require_writes(self) -> None:
        if not self._writes:
            raise WebError("write_disabled", "Writing is switched off.")

    def upload(
        self, local_path: str, target_folder_url: str, name: str | None = None
    ) -> dict[str, Any]:
        self._require_writes()
        source = Path(local_path)
        if not source.is_file():
            raise WebError("bad_input", "local_path is not a file.")
        check_size(source.stat().st_size)
        target = checked_name(name or source.name)
        data = source.read_bytes()

        def work(s: _Session) -> dict[str, Any]:
            parent = s.resolve(target_folder_url)[0]
            assert_own_item(parent, s.own_drive())
            if "folder" not in parent:
                raise WebError("bad_input", "target_folder_url is not a folder.")
            folder = server_path(str(parent.get("webUrl") or ""))
            if s.own_file(f"{folder}/{target}") is not None:
                raise WebError("conflict", f"{target} already exists.")
            # overwrite=false covers a file created since the check.
            res = s.write(
                f"/_api/web/GetFolderByServerRelativeUrl('{odata_literal(folder)}')"
                f"/Files/add(url='{odata_literal(target)}',overwrite=false)",
                _ADD_ITEMS,
                data,
            )
            try:
                item = _parse(res)
            except WebError:
                raise WebError(
                    "outcome_unknown", "SharePoint accepted the upload but sent no usable answer."
                ) from None
            created = str(item.get("ServerRelativeUrl") or f"{folder}/{target}")
            return {
                "name": str(item.get("Name") or target),
                "web_url": self._cfg.my_origin + quote(created, safe="/"),
                "etag": str(item.get("ETag") or ""),
                "size": int(item.get("Length") or 0),
                "last_modified": str(item.get("TimeLastModified") or ""),
            }

        return dict(self._run(work))

    def delete_file(self, site_url: str, path: str) -> dict[str, Any]:
        self._require_writes()
        tenant_origin(site_url, self._cfg)
        host, site_path, item_path = parse_sharepoint_url(site_url)
        relative = [checked_name(p) for p in (item_path or path).split("/") if p]
        if not relative:
            raise WebError("bad_input", "path must name a file.")

        def work(s: _Session) -> dict[str, Any]:
            own = s.own_drive()
            if f"https://{host}{site_path}".lower() != own.base_url:
                raise WebError("write_forbidden", "Refused: not the user's own OneDrive.")
            encoded = "/".join(quote(p, safe="") for p in relative)
            raw = s.json(f"{own.base_url}/_api/v2.0/drive/root:/{encoded}")
            assert_own_item(raw, own)
            if "file" not in raw:
                raise WebError("bad_input", "A web profile deletes single files only.")
            found = s.own_file(f"{own.library}/{'/'.join(relative)}")
            if found is None or not found.get("UniqueId"):
                raise WebError("not_found", "The file was not found, so nothing was deleted.")
            s.write(f"/_api/web/GetFileById('{found['UniqueId']}')/recycle()", _DELETE_ITEMS)
            return {"deleted": True, "path": "/".join(relative)}

        return dict(self._run(work))
