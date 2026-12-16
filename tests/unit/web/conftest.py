# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Fakes for the web connection: a tenant that answers from a table."""

from __future__ import annotations

import json
from collections.abc import Mapping
from pathlib import Path
from typing import Any

import pytest

from sharepoint_mcp.connection import WebConfig
from sharepoint_mcp.web.browser import Response
from sharepoint_mcp.web.client import WebClient

SITE = "https://contoso.sharepoint.com"
MY = "https://contoso-my.sharepoint.com"
OWN = f"{MY}/personal/ext-jane_doe_contoso_com"
CFG = WebConfig("test", Path("/nonexistent"), SITE, MY)
WHO = "/_api/web/currentuser?$select=LoginName"
PROPS = f"GET {MY}/_api/SP.UserProfiles.PeopleManager/GetMyProperties?$select=PersonalUrl"

Answer = dict[str, Any] | Response


class FakeTenant:
    """Answers from `answers`, keyed `METHOD url`, and records every request."""

    def __init__(self) -> None:
        user = {"LoginName": "i:0#.f|membership|ext-jane.doe@contoso.com"}
        self.answers: dict[str, Answer] = {
            f"GET {SITE}{WHO}": user,
            f"GET {MY}{WHO}": user,
            PROPS: {"PersonalUrl": f"{OWN}/"},
            f"GET {OWN}/_api/v2.0/drive": {"id": "b!own", "webUrl": f"{OWN}/Documents"},
            f"GET {OWN}/_api/v2.0/drive/root": {
                "id": "ROOT",
                "webUrl": f"{OWN}/Documents",
                "folder": {},
                "parentReference": {"driveId": "b!own"},
            },
            f"POST {OWN}/_api/contextinfo": {"FormDigestValue": "digest"},
        }
        self.calls: list[tuple[str, Mapping[str, str]]] = []
        self.sign_in_works = True

    def send(
        self, method: str, url: str, headers: Mapping[str, str], data: bytes | None = None
    ) -> Response:
        key = f"{method} {url}"
        self.calls.append((key, headers))
        answer = self.answers.get(key, Response(404, b'{"error":{"code":"itemNotFound"}}'))
        return (
            answer if isinstance(answer, Response) else Response(200, json.dumps(answer).encode())
        )

    def sign_in(self, origin: str) -> bool:
        return self.sign_in_works

    def client(self, *, writes: bool = True) -> WebClient:
        return WebClient(CFG, lambda work: work(self), writes=writes)

    @property
    def writes(self) -> list[tuple[str, Mapping[str, str]]]:
        return [call for call in self.calls if not call[0].startswith("GET ")]


@pytest.fixture
def tenant() -> FakeTenant:
    return FakeTenant()
