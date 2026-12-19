"""
Core mail tools for mcp-microsoft.

All tools use the Microsoft Graph API via the async graph client.

Implemented:
  - list_emails
  - read_email
  - search_emails
  - filter_emails
  - send_email
  - reply_email
  - forward_email
  - mark_as_read
  - mark_as_unread
  - move_email
  - trash_email
  - delete_email
  - bulk_move_emails
  - bulk_trash_emails
  - bulk_delete_emails
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import hmac
import re
import secrets
from typing import Any, Callable, Literal, Optional
from urllib.parse import unquote, urlsplit

from fastmcp.server.context import Context
from mcp.types import InputRequiredResult
from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from mcp_microsoft.common.confirmation import (
    ConfirmationDenied,
    ConfirmationGranted,
    request_confirmation,
)
from mcp_microsoft.common.mail_folders import (
    FOLDER_REFERENCE_DESCRIPTION,
    DESTRUCTIVE_FOLDER_DESCRIPTION,
    ResolvedMailFolder,
    require_destructive_folder_reference,
    resolve_mail_folder,
    resolve_optional_mail_folder,
    safe_folder_path_segment,
)
from mcp_microsoft.common.mail_utils import (
    format_mail_datetime,
    parse_recipients,
    recipient_values,
)
from mcp_microsoft.models import (
    AttachmentInfo,
    BulkDeleteEmailsResponse,
    BulkEmailFailure,
    BulkMovedEmail,
    BulkMoveEmailsResponse,
    BulkTrashEmailsResponse,
    DeleteEmailResponse,
    DisplayAddress,
    ForwardEmailResponse,
    ListEmailsResponse,
    MarkEmailReadResponse,
    MessageSummary,
    MoveEmailResponse,
    ReadEmailResponse,
    ReadEmailSummaryResponse,
    ReplyEmailResponse,
    SearchEmailsResponse,
    SendEmailResponse,
    TrashEmailResponse,
)
from mcp_microsoft.common.request_model import ToolRequestModel
from mcp_microsoft.common.text import strip_html
from mcp_microsoft.common.tooling import (
    DESTRUCTIVE_TOOL,
    IDEMPOTENT_WRITE_TOOL,
    READ_ONLY_TOOL,
    WRITE_TOOL,
    register_tool,
)
from mcp_microsoft.feature_flags import is_deletion_disabled
from mcp_microsoft.graph_types import (
    GraphAttachment,
    GraphItemBody,
    GraphMessage,
    GraphRecipient,
    GraphSender,
    parse_graph_collection,
)
from mcp_microsoft.graph import GraphRequestError, get_graph, sanitize_batch_error_message

# ---------------------------------------------------------------------------
# Confirmation helpers
# ---------------------------------------------------------------------------


def _confirmation_binding(action: str, params: BaseModel, *extra: object) -> str:
    """Describe the exact action a confirmation approves (see common.confirmation)."""
    parts = [action, params.model_dump_json(), *(str(item) for item in extra)]
    return "\n".join(parts)


class _BatchRequestEntry(BaseModel):
    id: str
    method: str
    url: str
    body: dict[str, Any] | None = None
    headers: dict[str, str] | None = None


class _BatchOperation(BaseModel):
    method: str
    url_template: str
    body: dict[str, Any] | None = None


class _BatchRequestPlan(BaseModel):
    requests: list[_BatchRequestEntry] = Field(default_factory=list)
    message_ids_by_batch_id: dict[str, str] = Field(default_factory=dict)


class _BatchErrorBody(BaseModel):
    code: str | None = None
    message: str | None = None


class _BatchResponseBody(BaseModel):
    error: _BatchErrorBody | None = None


class _BatchResponseEntry(BaseModel):
    id: str = ""
    status: int = 0
    body: dict[str, Any] | None = None


class _BatchExecutionResult(BaseModel):
    succeeded_message_ids: list[str] = Field(default_factory=list)
    failures: list[BulkEmailFailure] = Field(default_factory=list)
    response_messages: dict[str, GraphMessage] = Field(default_factory=dict)


# ---------------------------------------------------------------------------
# Private helpers
# ---------------------------------------------------------------------------

BodyType = Literal["text", "html"]


_MESSAGE_SUMMARY_SELECT = (
    "id,subject,from,receivedDateTime,isRead,bodyPreview,hasAttachments,"
    "importance,parentFolderId"
)


class ListEmailsInput(ToolRequestModel):
    folder: str = Field(
        default="inbox",
        description=f"Folder to list. Defaults to 'inbox'. {FOLDER_REFERENCE_DESCRIPTION}",
    )
    max_results: int = 10
    unread_only: bool = False
    sort_order: Literal["newest", "oldest"] = "newest"
    skip_token: str | None = None
    profile: str | None = None


class ReadEmailInput(ToolRequestModel):
    message_id: str
    summary_mode: bool = False
    profile: str | None = None


class SearchEmailsInput(ToolRequestModel):
    query: str
    max_results: int = 10
    folder: str | None = Field(
        default=None,
        description=(
            "Optional folder to search. Omit to search the entire mailbox, "
            "including system folders such as Sent Items, Drafts, Junk, and Deleted Items. "
            f"{FOLDER_REFERENCE_DESCRIPTION}"
        ),
    )
    profile: str | None = None


class FilterEmailsInput(ToolRequestModel):
    model_config = ConfigDict(extra="forbid")

    from_address: str | None = None
    to_address: str | None = Field(
        default=None,
        min_length=3,
        max_length=320,
        pattern=r'^[^\s"():<>]+@[^\s"():<>]+$',
        description=(
            "Recipient email address. Uses Microsoft Graph's documented to: search "
            "rather than OData filtering and cannot be combined with other filter "
            "criteria. Up to 1,000 matching messages can be paged."
        ),
    )
    subject_contains: str | None = None
    received_after: str | None = None
    received_before: str | None = None
    has_attachments: bool | None = None
    importance: Literal["low", "normal", "high"] | None = None
    folder: str | None = Field(
        default=None,
        description=(
            "Optional folder to filter. Omit to filter the entire mailbox, "
            "including system folders such as Sent Items, Drafts, Junk, and Deleted Items. "
            f"{FOLDER_REFERENCE_DESCRIPTION}"
        ),
    )
    max_results: int = 50
    sort_order: Literal["newest", "oldest"] = "newest"
    skip_token: str | None = None
    profile: str | None = None

    @model_validator(mode="after")
    def validate_recipient_search(self) -> FilterEmailsInput:
        if self.to_address and any(
            value is not None
            for value in (
                self.from_address,
                self.subject_contains,
                self.received_after,
                self.received_before,
                self.has_attachments,
                self.importance,
            )
        ):
            raise ValueError(
                "to_address cannot be combined with other filter criteria; "
                "Microsoft Graph does not support combining message $search and $filter"
            )
        return self


class SendEmailInput(ToolRequestModel):
    to: str | list[str]
    subject: str
    body: str
    cc: str | list[str] | None = None
    bcc: str | list[str] | None = None
    body_type: BodyType = "text"
    save_to_sent: bool = True
    reply_to: str | list[str] | None = None
    profile: str | None = None
    confirm: bool = Field(
        default=False,
        description="Prompt for confirmation before sending when the client supports elicitation.",
    )


class ReplyEmailInput(ToolRequestModel):
    message_id: str
    body: str
    reply_all: bool = False
    body_type: BodyType = Field(
        default="text",
        deprecated=True,
        description=(
            "Deprecated compatibility field. Microsoft Graph immediate replies "
            "use a comment string so Graph can retain quoted history; the reply "
            "and replyAll APIs do not expose a content-type selector for comment, "
            "so 'text' and 'html' behave identically."
        ),
    )
    profile: str | None = None
    confirm: bool = Field(
        default=False,
        description="Prompt for confirmation before sending the reply.",
    )


class ForwardEmailInput(ToolRequestModel):
    message_id: str
    to: str | list[str]
    comment: str | None = None
    profile: str | None = None
    confirm: bool = Field(
        default=False,
        description="Prompt for confirmation before sending the forwarded message.",
    )


class MarkAsReadInput(ToolRequestModel):
    message_id: str
    profile: str | None = None


class MarkAsUnreadInput(ToolRequestModel):
    message_id: str
    profile: str | None = None


class MoveEmailInput(ToolRequestModel):
    message_id: str
    destination_folder: str = Field(
        description=f"Folder to move the message to. {FOLDER_REFERENCE_DESCRIPTION}",
    )
    profile: str | None = None


class TrashEmailInput(ToolRequestModel):
    message_id: str
    profile: str | None = None


class DeleteEmailInput(ToolRequestModel):
    message_id: str
    profile: str | None = None
    confirm: bool = False


class BulkMoveEmailsInput(ToolRequestModel):
    message_ids: list[str] | None = None
    destination_folder: str = Field(
        default="",
        description=f"Folder to move the messages to (required). {FOLDER_REFERENCE_DESCRIPTION}",
    )
    source_folder: str | None = Field(
        default=None,
        description=(
            "Move every message in this folder instead of passing message_ids. "
            f"{FOLDER_REFERENCE_DESCRIPTION}"
        ),
    )
    profile: str | None = None


class BulkTrashEmailsInput(ToolRequestModel):
    message_ids: list[str] | None = None
    folder: str | None = Field(
        default=None,
        description=f"Trash every message in this folder instead of passing message_ids. {DESTRUCTIVE_FOLDER_DESCRIPTION}",
    )
    profile: str | None = None
    confirm: bool = False


class BulkDeleteEmailsInput(ToolRequestModel):
    message_ids: list[str] | None = None
    folder: str | None = Field(
        default=None,
        description=(
            "Permanently delete every message in this folder instead of passing message_ids. "
            f"{DESTRUCTIVE_FOLDER_DESCRIPTION}"
        ),
    )
    profile: str | None = None
    confirm: bool = False


def _body_text(body: GraphItemBody) -> str:
    """Convert a Graph message body into readable plain text when needed."""
    if body.content_type.lower() == "html":
        return strip_html(body.content)
    return body.content


def _fmt_date(iso: Optional[str]) -> str:
    """Format an ISO 8601 date string to a human-readable form."""
    return format_mail_datetime(iso)


def _fmt_sender(sender_obj: GraphSender | None) -> str:
    """Format a Graph sender/from object as 'Name <email>' or just 'email'."""
    if not sender_obj:
        return "unknown"
    ea = sender_obj.email_address
    name = ea.name
    addr = ea.address or "unknown"
    return f"{name} <{addr}>" if name else addr


def _fmt_recipients(recipients: list[GraphRecipient]) -> str:
    """Format a list of Graph recipient objects as a comma-separated string."""
    parts = []
    for r in recipients or []:
        ea = r.email_address
        name = ea.name
        addr = ea.address
        parts.append(f"{name} <{addr}>" if name else addr)
    return ", ".join(parts)


def _display_address_from_sender(sender_obj: GraphSender | None) -> DisplayAddress:
    """Normalize a Graph sender into a typed address model."""
    email_address = sender_obj.email_address if sender_obj else None
    return DisplayAddress(
        display=_fmt_sender(sender_obj),
        name=email_address.name if email_address else "",
        address=email_address.address if email_address else "",
    )


def _message_summary(msg: GraphMessage) -> MessageSummary:
    """Normalize a Graph message into a summary payload."""
    return MessageSummary(
        id=msg.id,
        subject=msg.subject or "(no subject)",
        from_=_display_address_from_sender(msg.from_),
        received_at=msg.received_date_time,
        received_at_display=_fmt_date(msg.received_date_time),
        is_read=msg.is_read,
        has_attachments=msg.has_attachments,
        importance=msg.importance,
        preview=msg.body_preview.replace("\n", " ")[:120],
        parent_folder_id=msg.parent_folder_id,
    )


def _folder_messages_path(folder: ResolvedMailFolder) -> str:
    return f"/me/mailFolders/{safe_folder_path_segment(folder.folder_id)}/messages"


def _attachment_info(att: GraphAttachment) -> AttachmentInfo:
    size_kb = att.size // 1024
    return AttachmentInfo(
        id=att.id,
        name=att.name or "unnamed",
        content_type=att.content_type,
        size_bytes=att.size,
        size_kb=size_kb,
    )


def _graph_message_from_payload(payload: dict[str, Any] | None) -> GraphMessage | None:
    """Parse a Graph message response body when the operation returns one."""
    if not isinstance(payload, dict):
        return None
    return GraphMessage.model_validate(payload)


# ---------------------------------------------------------------------------
# list_emails
# ---------------------------------------------------------------------------


async def list_emails(
    params: ListEmailsInput,
) -> ListEmailsResponse:
    """
    List emails from a mail folder.

    Args:
        folder: Well-known folder name (inbox, sentitems, drafts,
                deleteditems, junkemail, archive, ...), folder ID, slash path
                from the mailbox root ('Inbox/Projects/2026'; the first
                segment may be a well-known name), or exact display name.
                Ambiguous or unknown names raise an error listing the
                candidate paths. Defaults to 'inbox'.
        max_results: Maximum number of messages to return (1-100). Defaults to 10.
        unread_only: When True, return only unread messages. Defaults to False.
        sort_order: 'newest' (default) or 'oldest' first.
        skip_token: Opaque pagination cursor returned as next_page_token from a
                    previous call. Omit for the first page.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured message summaries (each with parent_folder_id) with
        pagination metadata and the resolved folder ID. When has_more is
        True, pass next_page_token as skip_token to retrieve the next page.
    """
    from urllib.parse import parse_qs, urlparse

    g = get_graph(params.profile)
    folder = await resolve_mail_folder(g, params.folder)
    order = "receivedDateTime asc" if params.sort_order == "oldest" else "receivedDateTime desc"
    query: dict[str, Any] = {
        "$top": params.max_results,
        "$select": _MESSAGE_SUMMARY_SELECT,
        "$orderby": order,
    }
    if params.unread_only:
        # Graph requires an $orderby property to appear first in $filter.
        query["$filter"] = (
            "receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false"
        )
    if params.skip_token is not None:
        query["$skiptoken"] = params.skip_token

    result = await g.get(_folder_messages_path(folder), params=query)

    messages = parse_graph_collection(result, GraphMessage)
    next_link = result.get("@odata.nextLink", "")

    next_page_token: str | None = None
    if next_link:
        qs = parse_qs(urlparse(next_link).query)
        next_page_token = qs.get("$skiptoken", [None])[0]

    return ListEmailsResponse(
        folder=params.folder,
        resolved_folder_id=folder.folder_id,
        count=len(messages),
        messages=[_message_summary(msg) for msg in messages],
        next_page_token=next_page_token,
        has_more=(next_page_token is not None),
    )


# ---------------------------------------------------------------------------
# read_email
# ---------------------------------------------------------------------------


async def read_email(
    params: ReadEmailInput,
) -> ReadEmailResponse | ReadEmailSummaryResponse:
    """
    Fetch a full email message by ID.

    Args:
        message_id: The Graph message ID.
        summary_mode: When True, return only subject, from, date, and body preview
                      instead of the full body.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured message details.
    """
    g = get_graph(params.profile)
    query = {
        "$select": (
            "id,subject,from,toRecipients,ccRecipients,receivedDateTime,"
            "body,bodyPreview,attachments,isRead,conversationId,importance"
        ),
        "$expand": "attachments($select=id,name,size,contentType)",
    }

    msg = GraphMessage.model_validate(await g.get(f"/me/messages/{params.message_id}", params=query))

    subject = msg.subject or "(no subject)"
    to_str = _fmt_recipients(msg.to_recipients)
    cc_str = _fmt_recipients(msg.cc_recipients)
    date = _fmt_date(msg.received_date_time)
    is_read = msg.is_read
    conv_id = msg.conversation_id

    if params.summary_mode:
        return ReadEmailSummaryResponse(
            id=params.message_id,
            subject=subject,
            from_=_display_address_from_sender(msg.from_),
            received_at=msg.received_date_time,
            received_at_display=date,
            is_read=is_read,
            preview=msg.body_preview.replace("\n", " "),
        )

    return ReadEmailResponse(
        id=params.message_id,
        subject=subject,
        from_=_display_address_from_sender(msg.from_),
        to=recipient_values(msg.to_recipients),
        to_display=to_str,
        cc=recipient_values(msg.cc_recipients),
        cc_display=cc_str,
        received_at=msg.received_date_time,
        received_at_display=date,
        is_read=is_read,
        conversation_id=conv_id,
        importance=msg.importance,
        body=_body_text(msg.body),
        body_content_type=msg.body.content_type.lower(),
        attachments=[_attachment_info(att) for att in msg.attachments],
    )


# ---------------------------------------------------------------------------
# search_emails
# ---------------------------------------------------------------------------


_QUOTED_SEARCH_TERM_PATTERN = re.compile(r'"(?P<value>(?:\\.|[^"\\])*)"')
_SUBJECT_SEARCH_PATTERN = re.compile(
    r'^subject\s*:\s*"(?P<subject>(?:\\.|[^"\\])*)"$',
    flags=re.IGNORECASE,
)
_RECIPIENT_SEARCH_MAX_RESULTS = 1_000
_RECIPIENT_SEARCH_CURSOR_PREFIX = "m1."
_RECIPIENT_SEARCH_CURSOR_MAX_LENGTH = 1_024
_MAIL_FILTER_CURSOR_PREFIX = "mf2."
_MAIL_FILTER_CURSOR_MAX_LENGTH = 16_384
_GRAPH_MAIL_CONTINUATION_MAX_LENGTH = 12_000
# Continuation links can contain sensitive mailbox query state. A process-local
# key keeps that state tamper-evident without introducing another deployment
# secret. Cursors intentionally expire when the server process restarts.
_MAIL_FILTER_CURSOR_SIGNING_KEY = secrets.token_bytes(32)


class _RecipientSearchCursorState(BaseModel):
    """Versioned state for paging a bounded recipient search."""

    model_config = ConfigDict(extra="forbid")

    version: Literal[1] = 1
    fingerprint: str = Field(pattern=r"^[0-9a-f]{64}$")
    offset: int = Field(ge=1, le=_RECIPIENT_SEARCH_MAX_RESULTS)


class _MailFilterCursorState(BaseModel):
    """Versioned state containing a validated Graph continuation link."""

    model_config = ConfigDict(extra="forbid")

    version: Literal[2] = 2
    fingerprint: str = Field(pattern=r"^[0-9a-f]{64}$")
    page_link: str = Field(min_length=1, max_length=_GRAPH_MAIL_CONTINUATION_MAX_LENGTH)


def _normalize_email_search_query(query: str) -> str:
    """Build the quoted message-search expression required by Graph."""
    query = query.strip()
    if not query or any(ord(character) < 0x20 for character in query):
        raise ValueError("email search query must contain printable text")

    # Graph documents one enclosing quote pair for message $search values,
    # including property restrictions such as ``to:alias@example.com``.
    # A caller that already supplied that complete envelope can pass it through.
    complete_envelope = _QUOTED_SEARCH_TERM_PATTERN.fullmatch(query)
    if complete_envelope:
        if not complete_envelope.group("value"):
            raise ValueError("email search query must not be empty")
        return query

    quote_open = False
    escaped_character = False
    for character in query:
        if escaped_character:
            escaped_character = False
        elif character == "\\":
            escaped_character = True
        elif character == '"':
            quote_open = not quote_open
    if quote_open:
        raise ValueError("email search query contains unbalanced quotes")

    # Graph requires an enclosing quote pair for message searches. Preserve
    # KQL phrase quotes by escaping them inside that envelope instead of
    # deleting the phrase semantics or rejecting multiword phrases.
    escaped_query = query.replace("\\", "\\\\").replace('"', '\\"')
    return f'"{escaped_query}"'


def _subject_search_filter(query: str) -> str | None:
    """Convert a standalone subject phrase to Graph's supported OData filter."""
    match = _SUBJECT_SEARCH_PATTERN.fullmatch(query.strip())
    if not match:
        return None
    subject = match.group("subject").replace(r'\"', '"').replace("'", "''")
    return f"contains(subject, '{subject}')"


def _mail_collection_path(folder: ResolvedMailFolder | None) -> str:
    if folder is not None:
        return _folder_messages_path(folder)
    return "/me/messages"


def _mail_filter_fingerprint(
    params: FilterEmailsInput, folder: ResolvedMailFolder | None = None
) -> str:
    # The cursor binds the folder the reference *resolved to*, not only the
    # text the caller typed: if a name resolves to a different folder on a
    # later page (renamed or moved folder), the cursor is rejected instead of
    # silently continuing a listing of another folder.
    material = "\0".join(
        (
            params.folder or "",
            folder.folder_id if folder is not None else "",
            params.from_address or "",
            params.subject_contains or "",
            params.received_after or "",
            params.received_before or "",
            "" if params.has_attachments is None else str(params.has_attachments),
            params.importance or "",
            params.sort_order,
            str(params.max_results),
            params.profile or "",
        )
    )
    return hashlib.sha256(material.encode()).hexdigest()


def _graph_mail_continuation_request(next_link: str, expected_path: str) -> str:
    if not next_link or len(next_link) > _GRAPH_MAIL_CONTINUATION_MAX_LENGTH:
        raise ValueError("Microsoft Graph returned an invalid mail continuation link")

    parsed = urlsplit(next_link)
    if not parsed.path.casefold().startswith("/v1.0/"):
        raise ValueError("Microsoft Graph returned an invalid mail continuation link")

    decoded_path = unquote(parsed.path)
    expected_versioned_path = f"/v1.0{expected_path}"
    path_matches = decoded_path.casefold() == expected_versioned_path.casefold()

    # A request that uses a well-known folder name can return a nextLink whose
    # path contains the folder's opaque ID instead. Graph also documents the
    # OData parenthesis form: /me/mailFolders('ID')/messages. Accept either
    # canonical folder-message collection shape, but no other Graph resource.
    expected_folder_prefix = "/me/mailfolders/"
    expected_folder_suffix = "/messages"
    expected_path_folded = expected_path.casefold()
    if (
        not path_matches
        and expected_path_folded.startswith(expected_folder_prefix)
        and expected_path_folded.endswith(expected_folder_suffix)
    ):
        decoded_path_folded = decoded_path.casefold()
        direct_prefix = "/v1.0/me/mailfolders/"
        parenthesized_prefix = "/v1.0/me/mailfolders("
        direct_middle = (
            decoded_path_folded[len(direct_prefix) : -len(expected_folder_suffix)]
            if decoded_path_folded.startswith(direct_prefix)
            and decoded_path_folded.endswith(expected_folder_suffix)
            else ""
        )
        parenthesized_middle = (
            decoded_path_folded[
                len(parenthesized_prefix) : -len(")/messages")
            ]
            if decoded_path_folded.startswith(parenthesized_prefix)
            and decoded_path_folded.endswith(")/messages")
            else ""
        )
        path_matches = (
            bool(direct_middle)
            and "/" not in direct_middle
            and "\\" not in direct_middle
        ) or (
            len(parenthesized_middle) >= 2
            and parenthesized_middle.startswith("'")
            and parenthesized_middle.endswith("'")
            and "/" not in parenthesized_middle
            and "\\" not in parenthesized_middle
        )

    if (
        parsed.scheme.casefold() != "https"
        or parsed.netloc.casefold() != "graph.microsoft.com"
        or not path_matches
        or not parsed.query
        or parsed.fragment
    ):
        raise ValueError("Microsoft Graph returned an invalid mail continuation link")

    return f"{parsed.path[len('/v1.0'):]}?{parsed.query}"


def _encode_mail_filter_cursor(
    *,
    fingerprint: str,
    page_link: str,
    expected_path: str,
) -> str:
    _graph_mail_continuation_request(page_link, expected_path)
    state = _MailFilterCursorState(
        fingerprint=fingerprint,
        page_link=page_link,
    )
    payload = state.model_dump_json().encode()
    encoded_payload = base64.urlsafe_b64encode(payload).rstrip(b"=")
    signature = hmac.digest(_MAIL_FILTER_CURSOR_SIGNING_KEY, payload, "sha256")
    encoded_signature = base64.urlsafe_b64encode(signature).rstrip(b"=")
    cursor = (
        f"{_MAIL_FILTER_CURSOR_PREFIX}{encoded_payload.decode('ascii')}."
        f"{encoded_signature.decode('ascii')}"
    )
    if len(cursor) > _MAIL_FILTER_CURSOR_MAX_LENGTH:
        raise ValueError("Microsoft Graph returned an oversized mail continuation link")
    return cursor


def _decode_mail_filter_cursor(
    cursor: str,
    *,
    fingerprint: str,
    expected_path: str,
) -> str:
    try:
        if (
            len(cursor) > _MAIL_FILTER_CURSOR_MAX_LENGTH
            or not cursor.startswith(_MAIL_FILTER_CURSOR_PREFIX)
        ):
            raise ValueError
        encoded_payload, encoded_signature = cursor.removeprefix(
            _MAIL_FILTER_CURSOR_PREFIX
        ).split(".")
        payload_padding = "=" * (-len(encoded_payload) % 4)
        payload = base64.b64decode(
            f"{encoded_payload}{payload_padding}",
            altchars=b"-_",
            validate=True,
        )
        signature_padding = "=" * (-len(encoded_signature) % 4)
        signature = base64.b64decode(
            f"{encoded_signature}{signature_padding}",
            altchars=b"-_",
            validate=True,
        )
        expected_signature = hmac.digest(
            _MAIL_FILTER_CURSOR_SIGNING_KEY,
            payload,
            "sha256",
        )
        if not hmac.compare_digest(signature, expected_signature):
            raise ValueError
        state = _MailFilterCursorState.model_validate_json(payload)
    except (binascii.Error, UnicodeError, ValidationError, ValueError):
        raise ValueError("mail filter cursor is invalid or expired") from None

    if not hmac.compare_digest(state.fingerprint, fingerprint):
        raise ValueError("mail filter cursor does not match this query or folder")
    return _graph_mail_continuation_request(state.page_link, expected_path)


def _recipient_search_fingerprint(
    params: FilterEmailsInput, folder: ResolvedMailFolder | None = None
) -> str:
    material = "\0".join(
        (
            (params.folder or "").casefold(),
            folder.folder_id if folder is not None else "",
            (params.to_address or "").casefold(),
            params.sort_order,
            params.profile or "",
        )
    )
    return hashlib.sha256(material.encode()).hexdigest()


def _encode_recipient_search_cursor(*, fingerprint: str, offset: int) -> str:
    state = _RecipientSearchCursorState(fingerprint=fingerprint, offset=offset)
    payload = base64.urlsafe_b64encode(state.model_dump_json().encode()).rstrip(b"=")
    cursor = f"{_RECIPIENT_SEARCH_CURSOR_PREFIX}{payload.decode('ascii')}"
    if len(cursor) > _RECIPIENT_SEARCH_CURSOR_MAX_LENGTH:
        raise ValueError("recipient search cursor is too large")
    return cursor


def _decode_recipient_search_cursor(cursor: str, *, fingerprint: str) -> int:
    try:
        if (
            len(cursor) > _RECIPIENT_SEARCH_CURSOR_MAX_LENGTH
            or not cursor.startswith(_RECIPIENT_SEARCH_CURSOR_PREFIX)
        ):
            raise ValueError
        encoded = cursor.removeprefix(_RECIPIENT_SEARCH_CURSOR_PREFIX)
        padding = "=" * (-len(encoded) % 4)
        payload = base64.b64decode(
            f"{encoded}{padding}",
            altchars=b"-_",
            validate=True,
        )
        state = _RecipientSearchCursorState.model_validate_json(payload)
    except (binascii.Error, UnicodeError, ValidationError, ValueError):
        raise ValueError("recipient search cursor is invalid or expired") from None

    if not hmac.compare_digest(state.fingerprint, fingerprint):
        raise ValueError("recipient search cursor does not match this query or folder")
    return state.offset


async def _filter_emails_by_recipient(
    params: FilterEmailsInput,
) -> ListEmailsResponse:
    """Run the documented recipient KQL search and page its bounded result set."""
    g = get_graph(params.profile)
    folder = await resolve_optional_mail_folder(g, params.folder)
    fingerprint = _recipient_search_fingerprint(params, folder)
    offset = 0
    if params.skip_token:
        offset = _decode_recipient_search_cursor(
            params.skip_token,
            fingerprint=fingerprint,
        )

    query = {
        "$top": _RECIPIENT_SEARCH_MAX_RESULTS,
        "$select": _MESSAGE_SUMMARY_SELECT,
        "$search": _normalize_email_search_query(f"to:{params.to_address}"),
    }
    result = await g.get(_mail_collection_path(folder), params=query)
    messages = parse_graph_collection(result, GraphMessage)
    messages.sort(
        key=lambda message: message.received_date_time or "",
        reverse=params.sort_order == "newest",
    )

    page_size = min(max(1, params.max_results), 100)
    page = messages[offset : offset + page_size]
    next_offset = offset + len(page)
    next_page_token = None
    if next_offset < len(messages):
        next_page_token = _encode_recipient_search_cursor(
            fingerprint=fingerprint,
            offset=next_offset,
        )

    return ListEmailsResponse(
        folder=params.folder,
        resolved_folder_id=folder.folder_id if folder is not None else None,
        count=len(page),
        messages=[_message_summary(message) for message in page],
        next_page_token=next_page_token,
        has_more=next_page_token is not None,
    )


async def search_emails(
    params: SearchEmailsInput,
) -> SearchEmailsResponse:
    """
    Search messages using Graph KQL $search syntax.

    Note: Graph $search and $filter cannot be combined in the same request.
    This read-only tool returns at most 25 results per request and requires a
    delegated Microsoft Graph mail-read permission. This server requests
    ``Mail.ReadWrite`` for its combined read/write mail toolset.

    Args:
        query: KQL search string, e.g. 'from:alias@example.com' or
            'to:alias@example.com', 'recipients:alias@example.com', or
            '"project update" AND status'. Use ``to:`` for To recipients and
            ``recipients:`` for To, Cc, or Bcc recipients. Straight double
            quotes preserve exact KQL phrases; uppercase ``AND`` and ``OR``
            combine expressions.
        max_results: Maximum number of results (1-25). Values above 25 are
            capped by this tool. Defaults to 10.
        folder: Optional folder: well-known name, folder ID, slash path
            ('Inbox/Projects'), or exact display name. Omit to search the
            entire mailbox, including Sent, Drafts, Junk, and Deleted Items.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured search results; each message carries parent_folder_id, the
        ID of the folder it lives in.
    """
    g = get_graph(params.profile)
    query_params: dict[str, Any] = {
        "$top": min(params.max_results, 25),
        "$select": _MESSAGE_SUMMARY_SELECT,
    }
    subject_filter = _subject_search_filter(params.query)
    if subject_filter:
        query_params["$filter"] = subject_filter
    else:
        # Microsoft Graph requires the complete message-search expression to
        # be enclosed in one pair of double quotes.
        query_params["$search"] = _normalize_email_search_query(params.query)

    folder = await resolve_optional_mail_folder(g, params.folder)
    path = _mail_collection_path(folder)

    result = await g.get(path, params=query_params)
    messages = parse_graph_collection(result, GraphMessage)

    return SearchEmailsResponse(
        query=params.query,
        folder=params.folder,
        resolved_folder_id=folder.folder_id if folder is not None else None,
        count=len(messages),
        messages=[_message_summary(msg) for msg in messages],
    )


# ---------------------------------------------------------------------------
# filter_emails
# ---------------------------------------------------------------------------


async def filter_emails(
    params: FilterEmailsInput,
) -> ListEmailsResponse:
    """
    Find emails using supported Microsoft Graph filtering or recipient search.

    Unlike search_emails (which is limited to 25 results), this tool
    supports up to 100 results per page with full pagination — ideal for
    finding all emails from a sender, within a date range, or matching
    a subject. Recipient lookup uses Graph's documented ``to:`` search,
    scans at most 1,000 matches, and exposes those matches through opaque
    local pagination because Graph does not support filtering the message
    ``toRecipients`` collection with OData.

    OData filter parameters are combined with AND logic. ``to_address``
    cannot be combined with those parameters because Microsoft Graph does
    not support combining ``$search`` and ``$filter`` on messages. This is a
    read-only tool requiring a delegated Microsoft Graph mail-read permission;
    this server requests ``Mail.ReadWrite`` for its combined mail toolset.

    Args:
        from_address: Filter by sender email address (exact match).
        to_address: Search the To field for this email address. This is
            mutually exclusive with the other filter criteria and returns at
            most 1,000 Graph matches across local pages.
        subject_contains: Filter by subject containing this text (case-insensitive).
        received_after: Only messages received on or after this date.
            ISO 8601 format: '2026-01-01' or '2026-01-01T00:00:00Z'.
        received_before: Only messages received before this date.
            ISO 8601 format: '2026-03-31' or '2026-03-31T23:59:59Z'.
        has_attachments: When True, only messages with attachments.
            When False, only messages without.
        importance: Filter by importance level: 'low', 'normal', or 'high'.
        folder: Optional folder: well-known name, folder ID, slash path
            ('Inbox/Projects'), or exact display name. Omit to filter the
            entire mailbox, including Sent, Drafts, Junk, and Deleted Items.
            A pagination cursor is bound to the folder the name resolved to.
        max_results: Maximum number of messages to return (1-100). Defaults to 50.
        sort_order: 'newest' (default) or 'oldest' first.
        skip_token: Opaque, process-bound pagination cursor returned as
                    next_page_token from a previous call. It may expire after
                    a server restart. Omit for the first page.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured message summaries (each with parent_folder_id) with
        pagination metadata.
    """
    if params.to_address:
        return await _filter_emails_by_recipient(params)

    g = get_graph(params.profile)
    folder = await resolve_optional_mail_folder(g, params.folder)
    path = _mail_collection_path(folder)
    fingerprint = _mail_filter_fingerprint(params, folder)
    order = "receivedDateTime asc" if params.sort_order == "oldest" else "receivedDateTime desc"
    query: dict[str, Any] = {
        "$top": min(max(1, params.max_results), 100),
        "$select": _MESSAGE_SUMMARY_SELECT,
        "$orderby": order,
    }

    # Graph requires the $orderby property to appear first in $filter.
    date_clauses: list[str] = []
    if params.received_after:
        ts = params.received_after if "T" in params.received_after else f"{params.received_after}T00:00:00Z"
        date_clauses.append(f"receivedDateTime ge {ts}")
    if params.received_before:
        ts = params.received_before if "T" in params.received_before else f"{params.received_before}T23:59:59Z"
        date_clauses.append(f"receivedDateTime lt {ts}")

    clauses: list[str] = []
    if params.from_address:
        safe = params.from_address.replace("'", "''")
        clauses.append(f"from/emailAddress/address eq '{safe}'")
    if params.subject_contains:
        safe = params.subject_contains.replace("'", "''")
        clauses.append(f"contains(subject, '{safe}')")
    if params.has_attachments is not None:
        clauses.append(f"hasAttachments eq {str(params.has_attachments).lower()}")
    if params.importance:
        clauses.append(f"importance eq '{params.importance}'")

    if clauses or date_clauses:
        if not date_clauses:
            date_clauses.append("receivedDateTime ge 1900-01-01T00:00:00Z")
        query["$filter"] = " and ".join(date_clauses + clauses)

    if params.skip_token and params.skip_token.startswith(_MAIL_FILTER_CURSOR_PREFIX):
        continuation_path = _decode_mail_filter_cursor(
            params.skip_token,
            fingerprint=fingerprint,
            expected_path=path,
        )
        result = await g.get(continuation_path)
    else:
        # Accept legacy raw $skiptoken values while issuing only complete,
        # validated continuation cursors in new responses.
        if params.skip_token is not None:
            query["$skiptoken"] = params.skip_token
        result = await g.get(path, params=query)

    messages = parse_graph_collection(result, GraphMessage)
    next_link = result.get("@odata.nextLink")

    next_page_token: str | None = None
    if next_link:
        next_page_token = _encode_mail_filter_cursor(
            fingerprint=fingerprint,
            page_link=next_link,
            expected_path=path,
        )

    return ListEmailsResponse(
        folder=params.folder,
        resolved_folder_id=folder.folder_id if folder is not None else None,
        count=len(messages),
        messages=[_message_summary(msg) for msg in messages],
        next_page_token=next_page_token,
        has_more=(next_page_token is not None),
    )


# ---------------------------------------------------------------------------
# send_email
# ---------------------------------------------------------------------------


async def send_email(
    params: SendEmailInput,
    ctx: Context | None = None,
) -> SendEmailResponse | InputRequiredResult:
    """
    Send a new email message.

    Args:
        to: Recipient address(es). Comma-separated string or list.
        subject: Email subject line.
        body: Message body content.
        cc: Optional CC address(es). Comma-separated string or list.
        bcc: Optional BCC address(es). Comma-separated string or list.
        body_type: 'text' or 'html'. Defaults to 'text'.
        save_to_sent: When True (default), save a copy in Sent Items.
        reply_to: Optional reply-to address(es).
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: When True, prompt the user to confirm before sending. Defaults to False.

    Returns:
        Structured send confirmation.
    """
    to_display = params.to if isinstance(params.to, str) else ", ".join(params.to)
    preview = (
        f"To: {to_display}\n"
        f"Subject: {params.subject}\n\n"
        f"{params.body[:200]}{'...' if len(params.body) > 200 else ''}"
    )
    if params.confirm:
        outcome = await request_confirmation(
            ctx,
            message=f"Send this email?\n\n{preview}",
            binding=_confirmation_binding("send_email", params),
        )
        if isinstance(outcome, InputRequiredResult):
            return outcome
        if isinstance(outcome, ConfirmationDenied):
            return SendEmailResponse(
                success=False,
                action="send_email",
                error=outcome.reason,
            )

    g = get_graph(params.profile)
    message: dict = {
        "subject": params.subject,
        "body": {
            "contentType": "HTML" if params.body_type.lower() == "html" else "Text",
            "content": params.body,
        },
        "toRecipients": parse_recipients(params.to),
    }

    if params.cc:
        message["ccRecipients"] = parse_recipients(params.cc)
    if params.bcc:
        message["bccRecipients"] = parse_recipients(params.bcc)
    if params.reply_to:
        message["replyTo"] = parse_recipients(params.reply_to)

    payload = {
        "message": message,
        "saveToSentItems": params.save_to_sent,
    }

    await g.post("/me/sendMail", json=payload)

    return SendEmailResponse(
        success=True,
        action="send_email",
        to=[addr.get("emailAddress", {}).get("address", "") for addr in message["toRecipients"]],
        cc=[addr.get("emailAddress", {}).get("address", "") for addr in message.get("ccRecipients", [])],
        bcc=[addr.get("emailAddress", {}).get("address", "") for addr in message.get("bccRecipients", [])],
        reply_to=[addr.get("emailAddress", {}).get("address", "") for addr in message.get("replyTo", [])],
        subject=params.subject,
        body_type=params.body_type,
        saved_to_sent_items=params.save_to_sent,
    )


# ---------------------------------------------------------------------------
# reply_email
# ---------------------------------------------------------------------------


async def reply_email(
    params: ReplyEmailInput,
    ctx: Context | None = None,
) -> ReplyEmailResponse | InputRequiredResult:
    """
    Reply to an existing email message while retaining the quoted history.

    Args:
        message_id: The Graph message ID to reply to.
        body: Reply body text or HTML, inserted above Graph's quoted history.
        reply_all: When True, reply to all recipients. Defaults to False.
        body_type: Deprecated compatibility field. Graph immediate replies use
            a comment string without a content-type selector, so 'text' and
            'html' behave identically.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: When True, prompt the user before sending the reply.

    Returns:
        Structured reply confirmation.
    """
    endpoint = "replyAll" if params.reply_all else "reply"
    action = "reply_all" if params.reply_all else "reply"
    requested_body_type = params.model_dump()["body_type"]
    body_preview = f"{params.body[:200]}{'...' if len(params.body) > 200 else ''}"
    if params.confirm:
        outcome = await request_confirmation(
            ctx,
            message=(
                f"Send this {'reply-all' if params.reply_all else 'reply'} "
                f"to message {params.message_id}?\n\n{body_preview}"
            ),
            binding=_confirmation_binding(action, params),
        )
        if isinstance(outcome, InputRequiredResult):
            return outcome
        if isinstance(outcome, ConfirmationDenied):
            return ReplyEmailResponse(
                success=False,
                action=action,
                error=outcome.reason,
                message_id=params.message_id,
                body_type=requested_body_type,
            )

    g = get_graph(params.profile)
    # Graph composes ``comment`` above its generated quoted reply history.
    # Supplying ``message.body`` replaces that generated body, which leaves
    # the sent reply threaded but removes the visible conversation history.
    payload = {"comment": params.body}

    await g.post(f"/me/messages/{params.message_id}/{endpoint}", json=payload)

    return ReplyEmailResponse(
        success=True,
        action=action,
        message_id=params.message_id,
        body_type=requested_body_type,
    )


# ---------------------------------------------------------------------------
# forward_email
# ---------------------------------------------------------------------------


async def forward_email(
    params: ForwardEmailInput,
    ctx: Context | None = None,
) -> ForwardEmailResponse | InputRequiredResult:
    """
    Forward an email message to one or more recipients.

    Args:
        message_id: The Graph message ID to forward.
        to: Recipient address(es). Comma-separated string or list.
        comment: Optional comment to prepend to the forwarded message.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: When True, prompt the user before sending the forwarded message.

    Returns:
        Structured forward confirmation.
    """
    recipients = parse_recipients(params.to)
    to_addresses = [
        recipient.get("emailAddress", {}).get("address", "")
        for recipient in recipients
    ]
    to_display = ", ".join(to_addresses)
    comment_preview = params.comment or "(no comment)"
    comment_preview = (
        f"{comment_preview[:200]}{'...' if len(comment_preview) > 200 else ''}"
    )
    if params.confirm:
        outcome = await request_confirmation(
            ctx,
            message=(
                f"Forward message {params.message_id}?\n\n"
                f"To: {to_display}\nComment: {comment_preview}"
            ),
            binding=_confirmation_binding("forward", params),
        )
        if isinstance(outcome, InputRequiredResult):
            return outcome
        if isinstance(outcome, ConfirmationDenied):
            return ForwardEmailResponse(
                success=False,
                action="forward",
                error=outcome.reason,
                message_id=params.message_id,
                to=to_addresses,
                comment=params.comment or "",
            )

    g = get_graph(params.profile)
    payload: dict = {
        "toRecipients": recipients,
        "comment": params.comment or "",
    }

    await g.post(f"/me/messages/{params.message_id}/forward", json=payload)

    return ForwardEmailResponse(
        success=True,
        action="forward",
        message_id=params.message_id,
        to=[addr.get("emailAddress", {}).get("address", "") for addr in payload["toRecipients"]],
        comment=params.comment or "",
    )


# ---------------------------------------------------------------------------
# mark_as_read / mark_as_unread
# ---------------------------------------------------------------------------


async def mark_as_read(params: MarkAsReadInput) -> MarkEmailReadResponse:
    """
    Mark a message as read.

    Args:
        message_id: The Graph message ID.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured update confirmation.
    """
    g = get_graph(params.profile)
    await g.patch(f"/me/messages/{params.message_id}", json={"isRead": True})
    return MarkEmailReadResponse(success=True, action="mark_as_read", message_id=params.message_id, is_read=True)


async def mark_as_unread(params: MarkAsUnreadInput) -> MarkEmailReadResponse:
    """
    Mark a message as unread.

    Args:
        message_id: The Graph message ID.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured update confirmation.
    """
    g = get_graph(params.profile)
    await g.patch(f"/me/messages/{params.message_id}", json={"isRead": False})
    return MarkEmailReadResponse(success=True, action="mark_as_unread", message_id=params.message_id, is_read=False)


# ---------------------------------------------------------------------------
# move_email
# ---------------------------------------------------------------------------


async def move_email(params: MoveEmailInput) -> MoveEmailResponse:
    """
    Move a message to a different mail folder.

    Args:
        message_id: The Graph message ID to move.
        destination_folder: Target folder — well-known name (e.g. 'archive',
            'inbox', 'junkemail', 'deleteditems'), folder ID, slash path such
            as 'Inbox/Projects/2026', or exact display name. Ambiguous or
            unknown names fail before anything is moved.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured move confirmation, including the folder ID the destination
        resolved to.
    """
    g = get_graph(params.profile)
    destination = await resolve_mail_folder(g, params.destination_folder)
    result = await g.post(
        f"/me/messages/{params.message_id}/move",
        json={"destinationId": destination.folder_id},
    )
    moved_message = _graph_message_from_payload(result if isinstance(result, dict) else None)
    new_id = moved_message.id if moved_message and moved_message.id else params.message_id
    return MoveEmailResponse(
        success=True,
        action="move",
        message_id=params.message_id,
        new_message_id=new_id,
        destination_folder=params.destination_folder,
        resolved_destination_folder_id=destination.folder_id,
    )


# ---------------------------------------------------------------------------
# trash_email
# ---------------------------------------------------------------------------


async def trash_email(params: TrashEmailInput) -> TrashEmailResponse:
    """
    Move a message to the Deleted Items folder (soft delete / recoverable).

    To permanently delete without recovery, use delete_email instead.

    Args:
        message_id: The Graph message ID to trash.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured trash confirmation.
    """
    g = get_graph(params.profile)
    result = await g.post(
        f"/me/messages/{params.message_id}/move",
        json={"destinationId": "deleteditems"},
    )
    moved_message = _graph_message_from_payload(result if isinstance(result, dict) else None)
    new_id = moved_message.id if moved_message and moved_message.id else params.message_id
    return TrashEmailResponse(
        success=True,
        action="trash",
        message_id=params.message_id,
        new_message_id=new_id,
        destination_folder="deleteditems",
        resolved_destination_folder_id="deleteditems",
        soft_delete=True,
        profile=params.profile,
    )


# ---------------------------------------------------------------------------
# delete_email
# ---------------------------------------------------------------------------


async def delete_email(
    params: DeleteEmailInput,
    ctx: Context | None = None,
) -> DeleteEmailResponse | InputRequiredResult:
    """
    Permanently delete a message from the mailbox. This action is IRREVERSIBLE.

    The message will be hard-deleted and cannot be recovered from Deleted Items.
    For a recoverable soft delete, use trash_email instead.

    Args:
        message_id: The Graph message ID to permanently delete.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: When True, prompt the user to confirm before deleting. Defaults to False.

    Returns:
        Structured delete confirmation.
    """
    if params.confirm:
        outcome = await request_confirmation(
            ctx,
            message=(
                "Permanently delete this email? This action is IRREVERSIBLE."
                f"\n\nMessage ID: {params.message_id}"
            ),
            binding=_confirmation_binding("permanent_delete", params),
        )
        if isinstance(outcome, InputRequiredResult):
            return outcome
        if isinstance(outcome, ConfirmationDenied):
            return DeleteEmailResponse(
                success=False,
                action="permanent_delete",
                message_id=params.message_id,
                error=outcome.reason,
                irreversible=True,
            )

    g = get_graph(params.profile)
    await g.post(f"/me/messages/{params.message_id}/permanentDelete")
    return DeleteEmailResponse(
        success=True,
        action="permanent_delete",
        message_id=params.message_id,
        irreversible=True,
    )


# ---------------------------------------------------------------------------
# Batch helper (Graph $batch endpoint, max 20 requests per batch)
# ---------------------------------------------------------------------------


def _build_batch_requests(
    message_ids: list[str],
    operation: _BatchOperation,
) -> _BatchRequestPlan:
    """
    Build Graph batch request entries with synthetic IDs.

    Returns a typed plan that preserves the mapping between synthetic batch IDs
    and the original message IDs.
    """
    plan = _BatchRequestPlan()
    requests: list[_BatchRequestEntry] = []
    for idx, mid in enumerate(message_ids):
        batch_id = str(idx + 1)
        plan.message_ids_by_batch_id[batch_id] = mid
        requests.append(
            _BatchRequestEntry(
                id=batch_id,
                method=operation.method,
                url=operation.url_template.format(mid=mid),
                body=operation.body,
                headers={"Content-Type": "application/json"} if operation.body is not None else None,
            )
        )
    plan.requests = requests
    return plan


def _parse_batch_error(
    resp: _BatchResponseEntry, request: _BatchRequestEntry | None = None
) -> tuple[str | None, str]:
    """Extract error code and caller-safe message from a batch response item.

    Graph's message goes through the same sanitizer as direct requests
    (graph.py owns it): the item's URL, IDs, body values, addresses and tokens
    are removed.
    """
    status = resp.status
    if not isinstance(resp.body, dict):
        return None, f"HTTP {status}"
    body = _BatchResponseBody.model_validate(resp.body)
    if body.error is None:
        return None, f"HTTP {status}"
    message = None
    if body.error.message:
        message = sanitize_batch_error_message(
            body.error.message,
            method=request.method if request is not None else "GET",
            url=request.url if request is not None else "",
            body=request.body if request is not None else None,
        )
    return body.error.code, message or f"HTTP {status}"


async def _execute_batch(
    g: Any,
    plan: _BatchRequestPlan,
    success_parser: Callable[[dict[str, Any] | None], GraphMessage | None] | None = None,
) -> _BatchExecutionResult:
    """
    Send requests via GraphClient.batch() (which handles $batch chunking).

    Returns typed success and failure details keyed by the original message IDs.
    """
    result = _BatchExecutionResult()

    # Build a set of all expected batch IDs so we can detect missing responses.
    expected_ids = {request.id for request in plan.requests}

    try:
        responses = await g.batch([request.model_dump(exclude_none=True) for request in plan.requests])
    except Exception as exc:
        # The entire batch call failed — record a failure for every request.
        # GraphRequestError text is already caller-safe; any other exception
        # (token acquisition, transport) is reported by type only, because this
        # success-shaped response bypasses http-mode error masking.
        if isinstance(exc, GraphRequestError):
            error_text = str(exc)
            status = exc.status_code
        else:
            error_text = f"Batch request failed ({type(exc).__name__})."
            status = 0
        for req in plan.requests:
            mid = plan.message_ids_by_batch_id.get(req.id, req.id)
            result.failures.append(BulkEmailFailure(
                message_id=mid, status=status, error=error_text,
            ))
        return result

    requests_by_id = {request.id: request for request in plan.requests}
    seen_ids: set[str] = set()
    for raw_response in responses:
        resp = _BatchResponseEntry.model_validate(raw_response)
        batch_id = resp.id
        seen_ids.add(batch_id)
        mid = plan.message_ids_by_batch_id.get(batch_id, batch_id)
        status = resp.status

        if 200 <= status < 300:
            result.succeeded_message_ids.append(mid)
            if success_parser is not None:
                parsed_message = success_parser(resp.body)
                if parsed_message is not None:
                    result.response_messages[mid] = parsed_message
        else:
            code, error_msg = _parse_batch_error(resp, requests_by_id.get(batch_id))
            result.failures.append(BulkEmailFailure(
                message_id=mid, status=status, code=code, error=error_msg,
            ))

    # Detect missing responses (Graph returned fewer items than we sent).
    missing = expected_ids - seen_ids
    for batch_id in missing:
        mid = plan.message_ids_by_batch_id.get(batch_id, batch_id)
        result.failures.append(BulkEmailFailure(
            message_id=mid, status=0, error="No response from batch",
        ))

    return result


# ---------------------------------------------------------------------------
# bulk_move_emails
# ---------------------------------------------------------------------------


async def _collect_folder_message_ids(g: Any, folder: str) -> list[str]:
    """Fetch all message IDs from a mail folder, paginating as needed."""
    ids: list[str] = []
    path = f"/me/mailFolders/{folder}/messages"
    params: dict[str, Any] = {"$top": 100, "$select": "id"}
    while path:
        result = await g.get(path, params=params)
        for msg in result.get("value", []):
            parsed = GraphMessage.model_validate(msg)
            if parsed.id:
                ids.append(parsed.id)
        next_link = result.get("@odata.nextLink")
        if next_link:
            # nextLink is a full URL; extract relative path + query
            import re as _re
            m = _re.search(r"v1\.0(/.+)", next_link)
            path = m.group(1) if m else ""
            params = {}  # params are embedded in nextLink
        else:
            path = ""
    return ids


async def _bulk_confirmation(
    *,
    params: BaseModel,
    confirm: bool,
    ctx: Context | None,
    message_ids: list[str],
    folder: str | None,
    permanent: bool,
) -> ConfirmationGranted | ConfirmationDenied | InputRequiredResult:
    """Run the bulk-operation confirmation policy.

    Folder-wide operations always require ``confirm=True`` so the user sees the
    resolved message count first. The confirmation is bound to the exact set
    of message IDs resolved for this round: if the folder changes between the
    prompt and the answer (modern-era retry), the user is asked again with the
    current count instead of approving a stale one.
    """
    folder_mode = folder is not None
    if folder_mode and not confirm:
        action = "permanent deletion" if permanent else "trashing"
        return ConfirmationDenied(
            f"Folder-wide {action} requires confirm=True so the message count "
            "can be shown to the user before continuing."
        )
    if not confirm:
        return ConfirmationGranted()

    message_count = len(message_ids)
    scope = f" from '{folder}'" if folder else ""
    if permanent:
        prompt = (
            f"Permanently delete {message_count} messages{scope}? "
            "This action is IRREVERSIBLE."
        )
    else:
        prompt = f"Move {message_count} messages{scope} to Deleted Items?"
    targets = hashlib.sha256("\n".join(sorted(message_ids)).encode()).hexdigest()
    return await request_confirmation(
        ctx,
        message=prompt,
        binding=_confirmation_binding(
            "bulk_permanent_delete" if permanent else "bulk_trash",
            params,
            message_count,
            targets,
        ),
    )


async def bulk_move_emails(
    params: BulkMoveEmailsInput,
) -> BulkMoveEmailsResponse:
    """
    Move multiple messages to a destination folder in one operation.

    Uses the Graph batch API for efficiency (up to 20 per round-trip).

    Two modes:
    1. Pass message_ids explicitly.
    2. Pass source_folder to move ALL messages from that folder (e.g. 'junkemail').

    Both folder arguments accept a well-known name, a folder ID, a slash
    path such as 'Inbox/Projects/2026', or an exact display name. Both are
    resolved before any message is collected or moved; an ambiguous or
    unknown name fails without moving anything.

    Args:
        message_ids: List of Graph message IDs to move. Optional if source_folder is set.
        destination_folder: Target folder (see above), e.g. 'archive'.
        source_folder: Move all messages from this folder instead of specifying IDs.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Summary with success/failure counts, new message IDs, and failure details.
    """
    if not params.destination_folder:
        return BulkMoveEmailsResponse(success=False, action="bulk_move", error="destination_folder is required.")

    g = get_graph(params.profile)
    message_ids = params.message_ids
    destination = await resolve_mail_folder(g, params.destination_folder)
    source = None
    if params.source_folder and not message_ids:
        source = await resolve_mail_folder(g, params.source_folder)
        message_ids = await _collect_folder_message_ids(g, source.folder_id)

    if not message_ids:
        return BulkMoveEmailsResponse(
            success=True,
            action="bulk_move",
            destination_folder=params.destination_folder,
            resolved_destination_folder_id=destination.folder_id,
            resolved_source_folder_id=source.folder_id if source is not None else None,
            total=0,
            succeeded=0,
            failed=0,
        )

    plan = _build_batch_requests(
        message_ids,
        _BatchOperation(
            method="POST",
            url_template="/me/messages/{mid}/move",
            body={"destinationId": destination.folder_id},
        ),
    )

    batch_result = await _execute_batch(g, plan, success_parser=_graph_message_from_payload)

    moved = [
        BulkMovedEmail(
            source_message_id=mid,
            new_message_id=message.id,
        )
        for mid, message in batch_result.response_messages.items()
    ]

    return BulkMoveEmailsResponse(
        success=len(batch_result.failures) == 0,
        action="bulk_move",
        destination_folder=params.destination_folder,
        resolved_destination_folder_id=destination.folder_id,
        resolved_source_folder_id=source.folder_id if source is not None else None,
        total=len(message_ids),
        succeeded=len(batch_result.succeeded_message_ids),
        failed=len(batch_result.failures),
        moved=moved,
        failures=batch_result.failures,
    )


# ---------------------------------------------------------------------------
# bulk_trash_emails
# ---------------------------------------------------------------------------


async def bulk_trash_emails(
    params: BulkTrashEmailsInput,
    ctx: Context | None = None,
) -> BulkTrashEmailsResponse | InputRequiredResult:
    """
    Move multiple messages to Deleted Items (soft delete / recoverable).

    Uses the Graph batch API for efficiency (up to 20 per round-trip).
    For permanent deletion, use bulk_delete_emails instead.

    Two modes:
    1. Pass message_ids explicitly.
    2. Pass folder to trash ALL messages from that folder (e.g. 'junkemail').

    Args:
        message_ids: List of Graph message IDs to trash. Optional if folder is set.
        folder: Trash all messages from this folder instead of specifying IDs.
            Well-known names: inbox, sentitems, drafts, junkemail, archive.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: Required for folder-wide operations. Prompts with the target
            count before moving any messages.

    Returns:
        Summary with success/failure counts, new message IDs, and failure details.
    """
    folder_segment = (
        require_destructive_folder_reference(params.folder, argument="folder")
        if params.folder and not params.message_ids
        else None
    )
    g = get_graph(params.profile)
    message_ids = params.message_ids

    if folder_segment is not None:
        message_ids = await _collect_folder_message_ids(g, folder_segment)

    if not message_ids:
        return BulkTrashEmailsResponse(success=True, action="bulk_trash", total=0, succeeded=0, failed=0)

    outcome = await _bulk_confirmation(
        params=params,
        confirm=params.confirm,
        ctx=ctx,
        message_ids=message_ids,
        folder=params.folder if params.folder and not params.message_ids else None,
        permanent=False,
    )
    if isinstance(outcome, InputRequiredResult):
        return outcome
    if isinstance(outcome, ConfirmationDenied):
        return BulkTrashEmailsResponse(
            success=False,
            action="bulk_trash",
            total=len(message_ids),
            succeeded=0,
            failed=0,
            error=outcome.reason,
        )

    plan = _build_batch_requests(
        message_ids,
        _BatchOperation(
            method="POST",
            url_template="/me/messages/{mid}/move",
            body={"destinationId": "deleteditems"},
        ),
    )

    batch_result = await _execute_batch(g, plan, success_parser=_graph_message_from_payload)

    moved = [
        BulkMovedEmail(
            source_message_id=mid,
            new_message_id=message.id,
        )
        for mid, message in batch_result.response_messages.items()
    ]

    return BulkTrashEmailsResponse(
        success=len(batch_result.failures) == 0,
        action="bulk_trash",
        total=len(message_ids),
        succeeded=len(batch_result.succeeded_message_ids),
        failed=len(batch_result.failures),
        moved=moved,
        failures=batch_result.failures,
    )


# ---------------------------------------------------------------------------
# bulk_delete_emails
# ---------------------------------------------------------------------------


async def bulk_delete_emails(
    params: BulkDeleteEmailsInput,
    ctx: Context | None = None,
) -> BulkDeleteEmailsResponse | InputRequiredResult:
    """
    Permanently delete multiple messages from the mailbox. This action is IRREVERSIBLE.

    Uses the Graph batch API for efficiency (up to 20 per round-trip).
    Messages will be hard-deleted and cannot be recovered from Deleted Items.
    For a recoverable soft delete, use bulk_trash_emails instead.

    Two modes:
    1. Pass message_ids explicitly.
    2. Pass folder to permanently delete ALL messages from that folder.

    Args:
        message_ids: List of Graph message IDs to permanently delete.
            Optional if folder is set.
        folder: Permanently delete all messages from this folder instead of
            specifying IDs. Well-known names: inbox, sentitems, drafts,
            deleteditems, junkemail, archive.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
        confirm: Required for folder-wide operations. Prompts with the target
            count and irreversible-action warning before deleting anything.

    Returns:
        Summary with success/failure counts and failure details.
    """
    folder_segment = (
        require_destructive_folder_reference(params.folder, argument="folder")
        if params.folder and not params.message_ids
        else None
    )
    g = get_graph(params.profile)
    message_ids = params.message_ids

    if folder_segment is not None:
        message_ids = await _collect_folder_message_ids(g, folder_segment)

    if not message_ids:
        return BulkDeleteEmailsResponse(success=True, action="bulk_permanent_delete", total=0, succeeded=0, failed=0, irreversible=True)

    outcome = await _bulk_confirmation(
        params=params,
        confirm=params.confirm,
        ctx=ctx,
        message_ids=message_ids,
        folder=params.folder if params.folder and not params.message_ids else None,
        permanent=True,
    )
    if isinstance(outcome, InputRequiredResult):
        return outcome
    if isinstance(outcome, ConfirmationDenied):
        return BulkDeleteEmailsResponse(
            success=False,
            action="bulk_permanent_delete",
            total=len(message_ids),
            succeeded=0,
            failed=0,
            irreversible=True,
            error=outcome.reason,
        )

    plan = _build_batch_requests(
        message_ids,
        _BatchOperation(
            method="POST",
            url_template="/me/messages/{mid}/permanentDelete",
        ),
    )

    batch_result = await _execute_batch(g, plan)

    return BulkDeleteEmailsResponse(
        success=len(batch_result.failures) == 0,
        action="bulk_permanent_delete",
        total=len(message_ids),
        succeeded=len(batch_result.succeeded_message_ids),
        failed=len(batch_result.failures),
        irreversible=True,
        failures=batch_result.failures,
    )


def register(server) -> None:
    """Register all mail tools with the given FastMCP server instance."""
    register_tool(server, list_emails, annotations=READ_ONLY_TOOL)
    register_tool(server, read_email, annotations=READ_ONLY_TOOL)
    register_tool(server, search_emails, annotations=READ_ONLY_TOOL)
    register_tool(server, filter_emails, annotations=READ_ONLY_TOOL)
    from mcp_microsoft.tools.signature import signature_tool_note

    for send_tool in (send_email, reply_email, forward_email):
        register_tool(
            server,
            send_tool,
            annotations=WRITE_TOOL,
            description_note=signature_tool_note(send_tool.__name__),
        )
    register_tool(server, mark_as_read, annotations=IDEMPOTENT_WRITE_TOOL)
    register_tool(server, mark_as_unread, annotations=IDEMPOTENT_WRITE_TOOL)
    register_tool(server, move_email, annotations=WRITE_TOOL)
    register_tool(server, trash_email, annotations=WRITE_TOOL)
    register_tool(server, bulk_move_emails, annotations=WRITE_TOOL)
    register_tool(server, bulk_trash_emails, annotations=WRITE_TOOL)
    if not is_deletion_disabled():
        register_tool(server, delete_email, annotations=DESTRUCTIVE_TOOL)
        register_tool(server, bulk_delete_emails, annotations=DESTRUCTIVE_TOOL)
