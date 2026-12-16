# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Write restriction of the web connection.

Every request other than GET passes `assert_write_request`. It knows exactly three
shapes (form digest, upload that never overwrites, move to the recycle bin), all below
the signed-in user's own OneDrive site, and relies neither on checks
in the tools nor on the permissions the user may have elsewhere.

The writes use SharePoint's classic REST API: `/_api/v2.0` reads with a browser session
but refuses its writes with 403, even for the owner.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any
from urllib.parse import quote, unquote

from sharepoint_mcp.web.errors import WebError

_LITERAL = r"[^'/?#&()]+"
_CONTEXT = re.compile(r"/_api/contextinfo")
_ADD = re.compile(
    r"/_api/web/GetFolderByServerRelativeUrl\('(?P<folder>[^'?#&()]+)'\)"
    rf"/Files/add\(url='(?P<name>{_LITERAL})',overwrite=false\)"
)
_RECYCLE = re.compile(
    r"/_api/web/GetFileById\('[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}'\)/recycle\(\)"
)


@dataclass(frozen=True)
class OwnDrive:
    """The signed-in user's OneDrive."""

    base_url: str
    drive_id: str
    library: str
    """Server-relative path of the document library, e.g. /personal/jane/Documents."""


def own_base_url(personal_url: str, login_name: str, my_origin: str) -> str:
    """Return the OneDrive site URL, if it provably belongs to the signed-in user.

    It must be on the tenant's OneDrive host and named after the login name. This fails
    closed, also for the rare site whose name got a suffix.
    """
    upn = login_name.split("|")[-1].lower()
    expected = f"{my_origin}/personal/{re.sub(r'[^a-z0-9-]', '_', upn)}"
    if "@" not in upn or personal_url.rstrip("/").lower() != expected:
        raise WebError("write_forbidden", "The user's own OneDrive could not be confirmed.")
    return expected


def odata_literal(text: str) -> str:
    """Encode `text` for use between the quotes of an OData string literal.

    `#` and `%` are refused: the URL-based methods used here misread them.
    """
    if "#" in text or "%" in text:
        raise WebError("bad_input", "Names with # or % are not supported on a web profile.")
    # Encode parentheses too, so the guard's patterns stay strict.
    return quote(text.replace("'", "''"), safe="/")


def _decoded(literal: str) -> str | None:
    """Decode an OData literal; None if it could break out of its quotes or climb up."""
    text = unquote(literal)
    plain = text.replace("''", "")
    if any(char in plain for char in "'%#\\\0") or {".", ".."} & set(text.split("/")):
        return None
    return text.replace("''", "'")


def _inside_library(folder: str, library: str) -> bool:
    return bool(library) and f"{folder}/".casefold().startswith(f"{library}/".casefold())


def assert_write_request(method: str, url: str, *, writes: bool, own: OwnDrive | None) -> None:
    """Raise unless the request is an allowed write in the user's own OneDrive."""
    if not writes:
        raise WebError("write_disabled", "Writing is switched off.")
    if own is not None and method == "POST" and url.startswith(f"{own.base_url}/"):
        rest = url[len(own.base_url) :]
        if _CONTEXT.fullmatch(rest) or _RECYCLE.fullmatch(rest):
            return
        if match := _ADD.fullmatch(rest):
            folder, name = _decoded(match["folder"]), _decoded(match["name"])
            if folder and name and "/" not in name and _inside_library(folder, own.library):
                return
    raise WebError("write_forbidden", "Refused: not a write in the user's own OneDrive.")


def assert_own_item(raw: dict[str, Any], own: OwnDrive) -> None:
    """Raise unless the item lies in the user's own drive.

    A shortcut to someone else's folder appears in the own OneDrive but points elsewhere.
    """
    drive_id = (raw.get("parentReference") or {}).get("driveId")
    if raw.get("remoteItem") or not own.drive_id or drive_id != own.drive_id:
        raise WebError("write_forbidden", "Refused: the item is not in the user's own OneDrive.")
