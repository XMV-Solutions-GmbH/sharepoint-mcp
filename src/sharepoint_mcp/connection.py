# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Connection type of a profile: `graph` (default) or `web`.

A `graph` profile uses Microsoft Graph with the Device Code sign-in. A `web`
profile uses the operator's own signed-in browser profile, for tenants where no
Graph app is consented. One server process serves one profile.
"""

from __future__ import annotations

import os
import re
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

CONNECTION_ENV = "SP_CONNECTION"
WEB_HOST_ENV = "SP_WEB_HOST"
BROWSER_PROFILE_ENV = "SP_BROWSER_PROFILE"

_HOST = re.compile(r"^([a-z0-9][a-z0-9-]*)\.sharepoint\.com$")


class SharepointConnectionError(ValueError):
    """Raised on startup when the connection settings are missing or wrong."""


@dataclass(frozen=True)
class WebConfig:
    """Settings of a `web` profile."""

    profile: str
    browser_profile: Path
    site_origin: str
    my_origin: str


def connection_type(env: Mapping[str, str] | None = None) -> str:
    """Return `graph` or `web`; unset means `graph`."""
    source = os.environ if env is None else env
    value = source.get(CONNECTION_ENV, "").strip().lower() or "graph"
    if value not in ("graph", "web"):
        raise SharepointConnectionError(
            f"{CONNECTION_ENV} must be 'graph' or 'web', got {value!r}."
        )
    return value


def load_web_config(profile: str, env: Mapping[str, str] | None = None) -> WebConfig:
    """Read and check the settings of the web profile `profile`."""
    source = os.environ if env is None else env
    host = source.get(WEB_HOST_ENV, "").strip().lower()
    match = _HOST.match(host)
    if match is None or match[1].endswith("-my"):
        raise SharepointConnectionError(
            f"{WEB_HOST_ENV} must name the tenant's SharePoint host for a web profile, "
            f"e.g. contoso.sharepoint.com (got {host!r})."
        )
    folder = source.get(BROWSER_PROFILE_ENV, "").strip()
    if not folder and not re.fullmatch(r"[\w-]+", profile):
        raise SharepointConnectionError(f"Not a usable profile name: {profile!r}.")
    # Default shared with the sibling Outlook and Teams servers, so one sign-in serves all.
    path = Path(folder) if folder else Path.home() / ".synca" / "profiles" / profile
    if not path.is_absolute():
        raise SharepointConnectionError(f"{BROWSER_PROFILE_ENV} must be an absolute path.")
    return WebConfig(profile, path, f"https://{host}", f"https://{match[1]}-my.sharepoint.com")
