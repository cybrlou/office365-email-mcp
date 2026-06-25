#!/usr/bin/env python3
"""MCP server for sending email through Microsoft 365 (Office 365).

Authentication uses the OAuth2 *client-credentials* (app-only) flow against
Microsoft Entra ID, and mail is sent through the Microsoft Graph
``/users/{sender}/sendMail`` endpoint. No interactive login is required at
runtime, which makes this suitable for headless / automated use.

Required environment variables:
    O365_TENANT_ID      Directory (tenant) ID of the Entra app registration.
    O365_CLIENT_ID      Application (client) ID of the app registration.
    O365_CLIENT_SECRET  A client secret created for the app registration.

Optional environment variables:
    O365_SENDER         Default sender mailbox (UPN/email). Can be overridden
                        per call with the ``sender`` parameter. The app must
                        have ``Mail.Send`` (Application) permission with admin
                        consent for the mailbox(es) it sends as.
"""

from __future__ import annotations

import asyncio
import base64
import mimetypes
import os
from pathlib import Path
from typing import Any, Optional

import httpx
import msal
from mcp.server.fastmcp import FastMCP
from pydantic import BaseModel, ConfigDict, Field, field_validator

mcp = FastMCP("office365_email_mcp")

# --- Constants ---------------------------------------------------------------

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
AUTHORITY_TEMPLATE = "https://login.microsoftonline.com/{tenant_id}"

# Microsoft Graph rejects a single sendMail request whose total payload exceeds
# ~4 MB. Attachments are base64-encoded (~33% larger), so guard the raw bytes
# below that to leave headroom for the JSON envelope.
MAX_TOTAL_ATTACHMENT_BYTES = 3 * 1024 * 1024

_EMAIL_PATTERN = r"^[^@\s]+@[^@\s]+\.[^@\s]+$"

# --- Auth --------------------------------------------------------------------

_msal_app: Optional[msal.ConfidentialClientApplication] = None


class ConfigError(RuntimeError):
    """Raised when required configuration is missing or invalid."""


def _require_env(name: str) -> str:
    value = os.environ.get(name, "").strip()
    if not value:
        raise ConfigError(
            f"Missing required environment variable {name}. "
            "Set O365_TENANT_ID, O365_CLIENT_ID and O365_CLIENT_SECRET "
            "(see README for the Entra app registration steps)."
        )
    return value


def _get_msal_app() -> msal.ConfidentialClientApplication:
    """Return a cached MSAL confidential-client app (one per process)."""
    global _msal_app
    if _msal_app is None:
        tenant_id = _require_env("O365_TENANT_ID")
        client_id = _require_env("O365_CLIENT_ID")
        client_secret = _require_env("O365_CLIENT_SECRET")
        _msal_app = msal.ConfidentialClientApplication(
            client_id=client_id,
            client_credential=client_secret,
            authority=AUTHORITY_TEMPLATE.format(tenant_id=tenant_id),
        )
    return _msal_app


def _acquire_token_sync() -> str:
    """Acquire an app-only access token (MSAL caches & refreshes internally)."""
    app = _get_msal_app()
    # MSAL serves a still-valid token from its in-memory cache when possible.
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    if "access_token" not in result:
        err = result.get("error", "unknown_error")
        desc = result.get("error_description", "No description provided.")
        raise ConfigError(
            f"Failed to acquire token from Microsoft Entra ID ({err}). {desc}"
        )
    return result["access_token"]


async def _get_access_token() -> str:
    """Async wrapper so the blocking MSAL call doesn't stall the event loop."""
    return await asyncio.to_thread(_acquire_token_sync)


# --- Input models ------------------------------------------------------------


class SendEmailInput(BaseModel):
    """Validated input for sending an email through Microsoft Graph."""

    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    to: list[str] = Field(
        ...,
        description="Primary recipient email addresses (e.g. ['alice@contoso.com']).",
        min_length=1,
        max_length=100,
    )
    subject: str = Field(
        ..., description="Email subject line.", min_length=1, max_length=255
    )
    body: str = Field(
        ..., description="Email body content (plain text or HTML).", min_length=1
    )
    is_html: bool = Field(
        default=False,
        description="If true, 'body' is treated as HTML; otherwise plain text.",
    )
    cc: Optional[list[str]] = Field(
        default=None, description="CC recipient email addresses.", max_length=100
    )
    bcc: Optional[list[str]] = Field(
        default=None, description="BCC recipient email addresses.", max_length=100
    )
    sender: Optional[str] = Field(
        default=None,
        description=(
            "Mailbox to send from (UPN/email). Overrides the O365_SENDER "
            "environment variable. The app registration must have Mail.Send "
            "(Application) permission for this mailbox."
        ),
    )
    attachments: Optional[list[str]] = Field(
        default=None,
        description=(
            "Local file paths to attach. Total raw size must stay under ~3 MB "
            "(Graph's single-request sendMail limit)."
        ),
        max_length=20,
    )
    save_to_sent_items: bool = Field(
        default=True,
        description="Whether to keep a copy in the sender's Sent Items folder.",
    )

    @field_validator("to", "cc", "bcc")
    @classmethod
    def _validate_recipient_lists(
        cls, v: Optional[list[str]]
    ) -> Optional[list[str]]:
        if v is None:
            return v
        import re

        cleaned: list[str] = []
        for addr in v:
            addr = addr.strip()
            if not re.match(_EMAIL_PATTERN, addr):
                raise ValueError(f"Invalid email address: {addr!r}")
            cleaned.append(addr)
        return cleaned

    @field_validator("sender")
    @classmethod
    def _validate_sender(cls, v: Optional[str]) -> Optional[str]:
        if v is None:
            return v
        import re

        if not re.match(_EMAIL_PATTERN, v):
            raise ValueError(f"Invalid sender address: {v!r}")
        return v


# --- Helpers -----------------------------------------------------------------


def _resolve_sender(sender: Optional[str]) -> str:
    resolved = (sender or os.environ.get("O365_SENDER", "")).strip()
    if not resolved:
        raise ConfigError(
            "No sender mailbox specified. Pass 'sender' or set the O365_SENDER "
            "environment variable."
        )
    return resolved


def _recipients(addresses: Optional[list[str]]) -> list[dict[str, Any]]:
    return [{"emailAddress": {"address": a}} for a in (addresses or [])]


def _build_attachments(paths: Optional[list[str]]) -> list[dict[str, Any]]:
    """Read files from disk and build Graph fileAttachment objects."""
    if not paths:
        return []

    attachments: list[dict[str, Any]] = []
    total = 0
    for raw_path in paths:
        path = Path(raw_path).expanduser()
        if not path.is_file():
            raise ConfigError(f"Attachment not found: {path}")
        data = path.read_bytes()
        total += len(data)
        if total > MAX_TOTAL_ATTACHMENT_BYTES:
            raise ConfigError(
                "Total attachment size exceeds the ~3 MB single-request limit. "
                "Send fewer/smaller files or use a share link instead."
            )
        content_type = (
            mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        )
        attachments.append(
            {
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": path.name,
                "contentType": content_type,
                "contentBytes": base64.b64encode(data).decode("ascii"),
            }
        )
    return attachments


def _handle_error(e: Exception) -> str:
    """Format exceptions into clear, actionable messages for the agent."""
    if isinstance(e, ConfigError):
        return f"Error: {e}"
    if isinstance(e, httpx.HTTPStatusError):
        status = e.response.status_code
        try:
            detail = e.response.json().get("error", {}).get("message", "")
        except Exception:
            detail = e.response.text[:300]
        if status == 401:
            return (
                "Error: Authentication failed (401). Check the client secret has "
                "not expired and tenant/client IDs are correct. " + detail
            )
        if status == 403:
            return (
                "Error: Permission denied (403). The app needs the Mail.Send "
                "(Application) permission with admin consent for this mailbox. "
                + detail
            )
        if status == 404:
            return (
                "Error: Sender mailbox not found (404). Verify the sender address "
                "is a real, licensed mailbox in the tenant. " + detail
            )
        if status == 429:
            return "Error: Rate limited by Microsoft Graph (429). Retry later. " + detail
        return f"Error: Graph request failed with status {status}. {detail}"
    if isinstance(e, httpx.TimeoutException):
        return "Error: Request to Microsoft Graph timed out. Please try again."
    return f"Error: Unexpected {type(e).__name__}: {e}"


# --- Tools -------------------------------------------------------------------


@mcp.tool(
    name="office365_send_email",
    annotations={
        "title": "Send Office 365 Email",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": True,
    },
)
async def office365_send_email(params: SendEmailInput) -> str:
    """Send an email through Microsoft 365 via the Microsoft Graph API.

    Uses the app-only (client-credentials) OAuth2 flow, so no user is signed in;
    mail is sent from the mailbox given by ``sender`` or the O365_SENDER env var.
    Supports plain-text or HTML bodies, CC/BCC, and local file attachments.

    Args:
        params (SendEmailInput): Validated parameters containing:
            - to (list[str]): Primary recipient addresses (required).
            - subject (str): Subject line (required).
            - body (str): Body content, plain text or HTML (required).
            - is_html (bool): Treat body as HTML when true (default False).
            - cc (Optional[list[str]]): CC recipients.
            - bcc (Optional[list[str]]): BCC recipients.
            - sender (Optional[str]): From mailbox; overrides O365_SENDER.
            - attachments (Optional[list[str]]): Local file paths (<~3 MB total).
            - save_to_sent_items (bool): Keep a Sent Items copy (default True).

    Returns:
        str: A human-readable confirmation, e.g.
            "Email sent from finance@contoso.com to 2 recipient(s): 'Subject'."
        On failure, a string beginning with "Error: " describing the problem
        and how to fix it (auth, permissions, mailbox, rate limits, etc.).

    Examples:
        - "Email the Q3 report to alice@contoso.com" -> to=['alice@contoso.com'],
          subject='Q3 report', body='...', attachments=['/path/q3.pdf'].
        - Don't use to read or search mail; this tool only sends.
    """
    try:
        sender = _resolve_sender(params.sender)
        message: dict[str, Any] = {
            "subject": params.subject,
            "body": {
                "contentType": "HTML" if params.is_html else "Text",
                "content": params.body,
            },
            "toRecipients": _recipients(params.to),
        }
        if params.cc:
            message["ccRecipients"] = _recipients(params.cc)
        if params.bcc:
            message["bccRecipients"] = _recipients(params.bcc)
        attachments = _build_attachments(params.attachments)
        if attachments:
            message["attachments"] = attachments

        payload = {"message": message, "saveToSentItems": params.save_to_sent_items}

        token = await _get_access_token()
        async with httpx.AsyncClient() as client:
            response = await client.post(
                f"{GRAPH_BASE_URL}/users/{sender}/sendMail",
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                },
                json=payload,
                timeout=60.0,
            )
            response.raise_for_status()

        total_recipients = len(params.to) + len(params.cc or []) + len(params.bcc or [])
        note = f" with {len(attachments)} attachment(s)" if attachments else ""
        return (
            f"Email sent from {sender} to {total_recipients} recipient(s){note}: "
            f"{params.subject!r}."
        )
    except Exception as e:  # noqa: BLE001 - surfaced as actionable message
        return _handle_error(e)


@mcp.tool(
    name="office365_test_connection",
    annotations={
        "title": "Test Office 365 Connection",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": True,
    },
)
async def office365_test_connection() -> str:
    """Verify OAuth2 configuration by acquiring an app-only Graph token.

    Performs no email send and reads no data. It only checks that the
    O365_TENANT_ID / O365_CLIENT_ID / O365_CLIENT_SECRET environment variables
    are present and valid enough to obtain an access token from Microsoft Entra
    ID. Use this first when diagnosing setup problems.

    Returns:
        str: "OK: ..." on success (token acquired), including whether a default
        O365_SENDER is configured; otherwise a string beginning with "Error: "
        explaining what is misconfigured.
    """
    try:
        await _get_access_token()
        default_sender = os.environ.get("O365_SENDER", "").strip()
        sender_note = (
            f"Default sender: {default_sender}."
            if default_sender
            else "No O365_SENDER set; pass 'sender' per call."
        )
        return f"OK: acquired a Microsoft Graph app-only token. {sender_note}"
    except Exception as e:  # noqa: BLE001
        return _handle_error(e)


def main() -> None:
    """Console-script entry point: run the server over stdio."""
    mcp.run()


if __name__ == "__main__":
    main()
