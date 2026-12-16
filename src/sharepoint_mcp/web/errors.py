# SPDX-License-Identifier: MIT OR Apache-2.0
# SPDX-FileCopyrightText: 2026 XMV Solutions GmbH
# SPDX-FileContributor: David Koller <david.koller@xmv.de>
"""Typed errors of the web connection, each with one next step for the agent."""

from __future__ import annotations

import re

NEXT_STEP = {
    "auth_expired": (
        "Call sp_auth_begin, relay its instructions to the operator, then check sp_auth_status."
    ),
    "access_denied": (
        "The tenant or the owner refuses this with a live session. Report it; do not look for "
        "a way around it."
    ),
    "not_found": "Check the URL; sp_search_query and sp_drive_folder_list return valid ones.",
    "bad_input": "Correct the input.",
    "conflict": "Nothing was changed. Choose another name, or list the folder again and retry.",
    "profile_busy": "Another server is using the browser profile. Retry in a minute.",
    "write_disabled": "Only the operator can enable writing, with SP_ALLOW_WRITES=true.",
    "write_forbidden": "A web profile writes only to the signed-in user's own OneDrive.",
    "no_write_permission": "Ask the operator to get write permission for this location.",
    "write_refused": (
        "Report the status, code and message to the operator; do not look for a way around it."
    ),
    "outcome_unknown": (
        "List the folder first to see whether the write happened; repeat it only if it did not."
    ),
    "unsupported": "Use a profile with SP_CONNECTION=graph for this tool.",
    "setup_missing": "Ask the operator to install what the message names.",
    "transport": "Retry once; if it keeps failing, report the message.",
}


class WebError(RuntimeError):
    """A failure on the web connection; `kind` is a key of `NEXT_STEP`."""

    def __init__(self, kind: str, message: str) -> None:
        self.kind = kind
        self.message = message
        super().__init__(f"({kind}) {message} {NEXT_STEP[kind]}")


def safe_message(err: BaseException) -> str:
    """Shorten an error text to what may be shown.

    Playwright appends a call log with the request headers, cookies included, and download
    URLs carry a token in their query. Keep the first line and drop every query string.
    """
    first = (str(err).splitlines() or [""])[0]
    return re.sub(r"(https?://[^\s?\"']+)\?[^\s\"']*", r"\1?...", first)[:500]
