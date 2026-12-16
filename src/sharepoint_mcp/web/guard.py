# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Write restriction of the web connection.

Every request other than GET passes `assert_write_request`. It knows exactly three
shapes, all below the signed-in user's own OneDrive site, and relies neither on checks
in the tools nor on the permissions the user may have elsewhere.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

from sharepoint_mcp.web.errors import WebError

_ID = r"[A-Za-z0-9]+"
_NAME = r"[^/:?#]+"
_ALLOWED = (
    ("POST", re.compile(r"/_api/contextinfo")),
    (
        "PUT",
        re.compile(
            rf"/_api/v2\.0/drive/items/{_ID}:/{_NAME}:/content\?@name\.conflictBehavior=fail"
        ),
    ),
    ("DELETE", re.compile(rf"/_api/v2\.0/drive/items/{_ID}")),
)
_TRAVERSAL = re.compile(r"(^|/)(\.|%2e){1,2}(/|:|$)", re.IGNORECASE)


@dataclass(frozen=True)
class OwnDrive:
    """The signed-in user's OneDrive."""

    base_url: str
    drive_id: str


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


def assert_write_request(method: str, url: str, *, writes: bool, own: OwnDrive | None) -> None:
    """Raise unless the request is an allowed write in the user's own OneDrive."""
    if not writes:
        raise WebError("write_disabled", "Writing is switched off.")
    if own is not None and url.startswith(f"{own.base_url}/"):
        rest = url[len(own.base_url) :]
        if not _TRAVERSAL.search(rest) and any(
            method == allowed and pattern.fullmatch(rest) for allowed, pattern in _ALLOWED
        ):
            return
    raise WebError("write_forbidden", "Refused: not a write in the user's own OneDrive.")


def assert_own_item(raw: dict[str, Any], own: OwnDrive) -> None:
    """Raise unless the item lies in the user's own drive.

    A shortcut to someone else's folder appears in the own OneDrive but points elsewhere.
    """
    drive_id = (raw.get("parentReference") or {}).get("driveId")
    if raw.get("remoteItem") or not own.drive_id or drive_id != own.drive_id:
        raise WebError("write_forbidden", "Refused: the item is not in the user's own OneDrive.")
