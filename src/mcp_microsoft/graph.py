"""
Async httpx client wrapper for the Microsoft Graph API.

Each GraphClient obtains its Bearer token from a TokenProvider, re-fetched
per request (and per retry attempt) so MSAL can handle transparent token
refresh.  The default provider wraps ProfileManager, preserving the original
profile-bound behavior.

Usage:
    from mcp_microsoft.graph import get_graph
    g = get_graph("work")
    data = await g.get("/me/mailFolders/inbox/messages", params={"$top": 10})
"""

from __future__ import annotations

import asyncio
import http.cookiejar
import json
import logging
import re
from collections.abc import Awaitable, Callable
from http import HTTPStatus
from typing import Any
from urllib.parse import quote, quote_plus, unquote

import httpx
from fastmcp.exceptions import ToolError

from mcp_microsoft.identity import OboTokenProvider, ProfileTokenProvider, TokenProvider

logger = logging.getLogger(__name__)


class GraphRequestError(ToolError, httpx.HTTPStatusError):
    """A non-2xx Microsoft Graph response, surfaced to the caller.

    In http mode the server runs with ``mask_error_details=True``, which
    replaces every non-``ToolError`` exception with a generic message, so a
    caller could not tell a bad folder ID from a permission, throttling or
    validation error. This class is *both* a ``ToolError`` (survives masking)
    and an ``httpx.HTTPStatusError`` (existing ``except httpx.HTTPStatusError``
    handlers keep working; ``request``/``response`` stay set).

    The message is built only from the HTTP status, Graph's ``error.code`` and
    ``error.message``, and the ``request-id``/``client-request-id``. It never
    contains the request URL (query strings carry ``$search``/``$filter``
    values), request headers (the bearer token), or the request body; request
    values Graph echoes inside its own message are redacted. The structured
    fields are available as attributes for code that needs them.
    """

    def __init__(
        self,
        message: str,
        *,
        request: httpx.Request,
        response: httpx.Response,
        detail: str | None = None,
        graph_code: str | None = None,
        graph_message: str | None = None,
        request_id: str | None = None,
        client_request_id: str | None = None,
    ) -> None:
        Exception.__init__(self, message)
        # FastMCPError contract (fastmcp reads this when logging the error).
        self.log_level = logging.ERROR
        # httpx.HTTPStatusError contract.
        self.request = request
        self.response = response
        self.status_code = response.status_code
        # Caller-safe description of the Graph response without any tool
        # explanation or auth hint (used when a translator re-wraps it).
        self.detail = detail or message
        self.graph_code = graph_code
        self.graph_message = graph_message
        self.request_id = request_id
        self.client_request_id = client_request_id


class GraphAuthorizationError(GraphRequestError):
    """A Graph 401/403, with an actionable hint appended to the message.

    Auth denials name the self-service fix (reconnect, or ask an admin for
    consent) so a remote user is not left with a bare status code.
    """


_AUTH_DENIED_HINTS = {
    401: (
        "Microsoft rejected the sign-in for this request (expired or revoked "
        "session). Disconnect and reconnect the Microsoft integration, then try "
        "again."
    ),
    403: (
        "The signed-in account is missing a required permission or admin "
        "consent for this operation. Ask your Microsoft 365 administrator to "
        "grant the missing Graph permission to the app registration."
    ),
}

_RETRY_STATUSES = frozenset({429, 503})
_MAX_RETRIES = 3
_DEFAULT_RETRY_AFTER = 5  # seconds, used when Retry-After header is absent
_MAX_RETRY_AFTER = 60     # cap so a misbehaving server cannot stall forever

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
_REQUEST_TIMEOUT = 30.0
_TRANSFER_TIMEOUT = 120.0

_request_client: httpx.AsyncClient | None = None
_transfer_client: httpx.AsyncClient | None = None

# Shared, per-process GraphClient for http (multi-user) transport. Safe to
# share across all users because identity is derived per-request from the
# ambient auth context inside OboTokenProvider — nothing user-specific is
# stored on the client. Created lazily on first http-mode get_graph() call.
_obo_graph_client: GraphClient | None = None


class _NullCookieJar(http.cookiejar.CookieJar):
    """Cookie jar that silently drops every ``Set-Cookie``.

    Graph API calls never need cookies, and in http (multi-user) mode the two
    AsyncClients below are shared across every user. A default httpx client
    keeps a mutable cookie jar, so a ``Set-Cookie`` from Graph or a redirected
    download host would be stored once and replayed on a *different* user's
    request. Persisting nothing keeps the shared clients free of cross-user
    cookie state (harmless in stdio mode, so applied unconditionally).
    """

    def set_cookie(self, cookie: http.cookiejar.Cookie) -> None:
        return None


async def initialize_http_clients() -> None:
    """Initialize shared HTTP clients for Graph API traffic."""
    global _request_client, _transfer_client

    if _request_client is None:
        _request_client = httpx.AsyncClient(
            timeout=_REQUEST_TIMEOUT,
            cookies=_NullCookieJar(),
        )
    if _transfer_client is None:
        _transfer_client = httpx.AsyncClient(
            timeout=_TRANSFER_TIMEOUT,
            follow_redirects=True,
            cookies=_NullCookieJar(),
        )


async def close_http_clients() -> None:
    """Close any shared HTTP clients created for Graph API traffic."""
    global _request_client, _transfer_client

    request_client = _request_client
    transfer_client = _transfer_client
    _request_client = None
    _transfer_client = None

    if request_client is not None:
        await request_client.aclose()
    if transfer_client is not None:
        await transfer_client.aclose()


def get_request_http_client() -> httpx.AsyncClient | None:
    """Return the shared request client when the server lifespan is active."""
    return _request_client


def get_transfer_http_client() -> httpx.AsyncClient | None:
    """Return the shared transfer client when the server lifespan is active."""
    return _transfer_client


# ---------------------------------------------------------------------------
# Graph error mapping (the single owner: every non-2xx Graph response is
# turned into a GraphRequestError here)
# ---------------------------------------------------------------------------

_GRAPH_CODE_MAX_LENGTH = 120
_GRAPH_MESSAGE_MAX_LENGTH = 1_000
# Graph's raw message is cut to this before any pattern runs, so a long echo
# of caller input cannot make sanitizing slow (it runs on the event loop).
_GRAPH_MESSAGE_SCAN_LENGTH = 4_096
_REQUEST_ID_PATTERN = re.compile(r"^[A-Za-z0-9-]{1,64}$")
_CONTROL_CHARACTERS = re.compile(r"[\x00-\x1f\x7f]+")
# No leading word boundary: a token glued to other text ("Bearer%20eyJ...",
# "access_token_eyJ...") must still be caught.
# 16+ characters so Graph's own wording ("The bearer token is invalid") survives.
_BEARER_PATTERN = re.compile(r"(?i)bearer(?:\s+|%20|\+)[A-Za-z0-9._~+/=%-]{16,}")
_JWT_PATTERN = re.compile(r"eyJ[A-Za-z0-9_-]{4,}\.[A-Za-z0-9_-]{4,}\.[A-Za-z0-9_-]*")
# Any email address (or UPN), plain or URL-encoded, including international
# (non-ASCII) addresses. Graph names recipients in its messages even when the
# address was never in this request (a stored draft's recipient, for example),
# so addresses are removed by shape, not only when they match something we
# sent. OData annotations ("contentBytes@odata.mediaReadLink") are kept.
# Linear time: a match only starts at the beginning of a local-part run, and
# the atomic groups never backtrack (no label contains its own separator).
_EMAIL_PATTERN = re.compile(
    r"(?<![\w.+-])(?>[\w.+-]+)(?:@|%40)(?!odata\.)(?>[\w-]+)(?:\.(?>[\w-]+))+"
)
_QUOTED_LITERAL_PATTERN = re.compile(r"'((?:[^']|'')*)'|\"((?:[^\"\\]|\\.)*)\"")
_URL_PATTERN = re.compile(r"(?i)\bhttps?://[^\s'\"<>]+")
# ":" splits KQL property restrictions such as "to:alice@contoso.com".
_SEARCH_TOKEN_PATTERN = re.compile(r"[^\s\"'():]{4,}")
# Pieces of a Graph-relative URL carried inside a JSON body ($batch "url").
_URL_PART_SEPARATORS = re.compile(r"[/?&=]")
_WORD_VALUE = re.compile(r"^\w+$")
_REDACTED = "[redacted]"
# Request values shorter than this are not scrubbed from Graph's message:
# redacting "1" or "id" would shred the text without protecting anything.
_MIN_REDACTED_VALUE_LENGTH = 3
# Short single-word values ("text", "POST", "100") are only redacted as whole
# words, so they do not cut pieces out of Graph's own wording ("context").
_WHOLE_WORD_MAX_LENGTH = 8
_MAX_REDACTED_VALUES = 200
_MAX_SCANNED_BODY_BYTES = 256 * 1024


def _single_line(text: str, max_length: int) -> str:
    collapsed = _CONTROL_CHARACTERS.sub(" ", text).strip()
    if len(collapsed) > max_length:
        collapsed = f"{collapsed[: max_length - 1].rstrip()}…"
    return collapsed


def _collect_json_strings(value: Any, out: list[str]) -> None:
    if len(out) >= _MAX_REDACTED_VALUES:
        return
    if isinstance(value, str):
        out.append(value)
    elif isinstance(value, dict):
        for item in value.values():
            _collect_json_strings(item, out)
    elif isinstance(value, list):
        for item in value:
            _collect_json_strings(item, out)


def _add_with_literals(raw: str, values: list[str], *, tokens: bool) -> None:
    """Add *raw*, its quoted literals and (optionally) their word tokens."""
    values.append(raw)
    phrases = [
        (single or double).replace("''", "'")
        for single, double in _QUOTED_LITERAL_PATTERN.findall(raw)
    ]
    values.extend(phrases)
    # Graph may quote only part of a search phrase or literal.
    for phrase in ([raw] if tokens else []) + phrases:
        values.extend(_SEARCH_TOKEN_PATTERN.findall(phrase))


def _add_path_segments(path: str, values: list[str]) -> None:
    decoded = unquote(path)
    # Quoted literals first, from the whole path: a phrase may itself contain
    # "/" (drive "search(q='Q1/Q2 merger')").
    for single, double in _QUOTED_LITERAL_PATTERN.findall(decoded):
        phrase = (single or double).replace("''", "'")
        values.append(phrase)
        values.extend(_SEARCH_TOKEN_PATTERN.findall(phrase))
    # Path segments that are identifiers (message/folder IDs, UPNs) or carry
    # literals, not alphabetic Graph resource names such as "messages" or
    # "mailFolders".
    for segment in decoded.split("/"):
        if segment and not segment.isalpha() and segment.casefold() not in {"v1.0", "beta"}:
            _add_with_literals(segment, values, tokens=False)


def _is_json_request(request: httpx.Request) -> bool:
    content_type = request.headers.get("content-type", "")
    return "json" in content_type.casefold()


def _request_values(request: httpx.Request | None) -> list[str]:
    """Values the caller sent that Graph might echo back in its message."""
    if request is None:
        return []
    values: list[str] = []
    try:
        authorization = request.headers.get("authorization", "")
        _, _, token = authorization.partition(" ")
        if token.strip():
            values.append(token.strip())
        _add_path_segments(request.url.path, values)
        for key, raw in request.url.params.multi_items():
            _add_with_literals(raw, values, tokens=key.casefold() == "$search")
    except Exception:  # pragma: no cover - defensive; never break error mapping
        pass
    try:
        content = request.content
    except httpx.RequestNotRead:  # streamed body: nothing buffered to scan
        content = b""
    if content and len(content) <= _MAX_SCANNED_BODY_BYTES and _is_json_request(request):
        strings: list[str] = []
        try:
            _collect_json_strings(json.loads(content), strings)
        except Exception:  # malformed, or nested deep enough to hit RecursionError
            strings = []
        for value in strings:
            values.append(value)
            if "/" in value or "?" in value:
                # A Graph-relative URL inside the body ($batch "url"): its IDs
                # and query values are request values too.
                for part in _URL_PART_SEPARATORS.split(unquote(value)):
                    if part and not part.isalpha():
                        _add_with_literals(part, values, tokens=False)
    expanded: list[str] = []
    for value in values:
        expanded.extend({value, quote(value, safe=""), quote_plus(value)})
    return [
        value
        for value in expanded[: _MAX_REDACTED_VALUES * 3]
        if len(value) >= _MIN_REDACTED_VALUE_LENGTH
    ]


def _sanitize_graph_message(message: str, request: httpx.Request | None) -> str:
    text = _BEARER_PATTERN.sub(f"Bearer {_REDACTED}", message[:_GRAPH_MESSAGE_SCAN_LENGTH])
    text = _JWT_PATTERN.sub(_REDACTED, text)
    # Graph sometimes quotes the request URI; never pass a URL through.
    text = _URL_PATTERN.sub(_REDACTED, text)
    text = _EMAIL_PATTERN.sub(_REDACTED, text)
    # Longest first so a value that contains a shorter one is removed whole.
    for value in sorted(set(_request_values(request)), key=len, reverse=True):
        if len(value) > len(text):
            continue
        pattern = re.escape(value)
        if len(value) <= _WHOLE_WORD_MAX_LENGTH and _WORD_VALUE.fullmatch(value):
            pattern = rf"(?<!\w){pattern}(?!\w)"
        text = re.sub(pattern, _REDACTED, text, flags=re.IGNORECASE)
    return _single_line(text, _GRAPH_MESSAGE_MAX_LENGTH)


def _safe_graph_message(message: str, request: httpx.Request | None) -> str | None:
    """Sanitize Graph's message; if sanitizing itself fails, drop the message."""
    try:
        return _sanitize_graph_message(message, request) or None
    except Exception:  # fail closed: no message is better than an unscrubbed one
        return None


def sanitize_batch_error_message(
    message: str,
    *,
    method: str,
    url: str,
    body: Any = None,
) -> str | None:
    """Caller-safe text for one ``$batch`` item's Graph error message.

    *url* is the item's Graph-relative URL and *body* its JSON body; both are
    scrubbed from the message exactly as for a direct request. Returns None if
    nothing safe is left.
    """
    try:
        request = httpx.Request(
            method or "GET",
            f"{GRAPH_BASE}{url}" if url.startswith("/") else GRAPH_BASE,
            json=body,
        )
    except Exception:
        request = None
    return _safe_graph_message(message, request)


def _safe_request_id(*candidates: Any) -> str | None:
    for candidate in candidates:
        if isinstance(candidate, str) and _REQUEST_ID_PATTERN.fullmatch(candidate.strip()):
            return candidate.strip()
    return None


def _format_graph_error(
    status_code: int,
    *,
    graph_code: str | None,
    graph_message: str | None,
    request_id: str | None,
    client_request_id: str | None,
    note: str | None = None,
) -> str:
    try:
        reason = HTTPStatus(status_code).phrase
    except ValueError:
        reason = ""
    text = f"Microsoft Graph returned HTTP {status_code}"
    if reason:
        text += f" ({reason})"
    if note:
        text += f" {note}"
    graph_text = " — ".join(part for part in (graph_code, graph_message) if part)
    if graph_text:
        text += f": {graph_text}"
    if not text.endswith((".", "!", "?", "…")):
        text += "."
    ids = [
        f"{label}: {value}"
        for label, value in (
            ("request-id", request_id),
            ("client-request-id", client_request_id),
        )
        if value
    ]
    if ids:
        text += f" [{'; '.join(ids)}]"
    return text


def _response_request(response: httpx.Response) -> httpx.Request | None:
    try:
        return response.request
    except RuntimeError:  # a Response built without a request (tests only)
        return None


def _compose_message(status_code: int, detail: str, explanation: str | None) -> str:
    message = f"{explanation} | {detail}" if explanation else detail
    hint = _AUTH_DENIED_HINTS.get(status_code)
    if hint is not None:
        message = f"{message} | {hint}"
    return message


def _error_class_for(status_code: int) -> type[GraphRequestError]:
    return GraphAuthorizationError if status_code in _AUTH_DENIED_HINTS else GraphRequestError


def graph_error_from_response(
    response: httpx.Response,
    *,
    explanation: str | None = None,
    note: str | None = None,
) -> GraphRequestError:
    """Build the caller-safe :class:`GraphRequestError` for a non-2xx response.

    *explanation* (a tool's own wording, e.g. why an artifact is unavailable)
    is prefixed; *note* is inserted after the status (e.g. retry exhaustion).
    401/403 return :class:`GraphAuthorizationError` with the actionable hint.
    """
    request = _response_request(response)
    graph_code: str | None = None
    graph_message: str | None = None
    inner: dict[str, Any] = {}
    try:
        body = response.json()
    except Exception:
        body = None
    if isinstance(body, dict) and isinstance(body.get("error"), dict):
        error = body["error"]
        if isinstance(error.get("code"), str) and error["code"].strip():
            graph_code = _single_line(error["code"], _GRAPH_CODE_MAX_LENGTH)
        if isinstance(error.get("message"), str) and error["message"].strip():
            graph_message = _safe_graph_message(error["message"], request)
        raw_inner = error.get("innerError") or error.get("innererror")
        if isinstance(raw_inner, dict):
            inner = raw_inner

    request_id = _safe_request_id(response.headers.get("request-id"), inner.get("request-id"))
    client_request_id = _safe_request_id(
        response.headers.get("client-request-id"), inner.get("client-request-id")
    )

    detail = _format_graph_error(
        response.status_code,
        graph_code=graph_code,
        graph_message=graph_message,
        request_id=request_id,
        client_request_id=client_request_id,
        note=note,
    )
    return _error_class_for(response.status_code)(
        _compose_message(response.status_code, detail, explanation),
        # The URL is never read from the request for the message; it is only
        # kept for the httpx.HTTPStatusError contract.
        request=request or httpx.Request("GET", GRAPH_BASE),
        response=response,
        detail=detail,
        graph_code=graph_code,
        graph_message=graph_message,
        request_id=request_id,
        client_request_id=client_request_id,
    )


def graph_error_from(
    exc: httpx.HTTPStatusError, *, explanation: str | None = None
) -> GraphRequestError:
    """Re-express any Graph ``HTTPStatusError`` as a caller-safe error.

    For tool-level translators that add their own explanation: the result
    keeps the Graph detail and survives http-mode masking.
    """
    if not isinstance(exc, GraphRequestError):
        return graph_error_from_response(exc.response, explanation=explanation)
    return _error_class_for(exc.status_code)(
        _compose_message(exc.status_code, exc.detail, explanation),
        request=exc.request,
        response=exc.response,
        detail=exc.detail,
        graph_code=exc.graph_code,
        graph_message=exc.graph_message,
        request_id=exc.request_id,
        client_request_id=exc.client_request_id,
    )


_PATH_END = re.compile(r"[?#]")
_PATH_SEPARATORS = re.compile(r"[/\\]")


def ensure_safe_graph_path(path: str) -> str:
    """Refuse a Graph-relative path that contains a dot segment.

    Tools build paths from caller IDs (``/me/messages/{id}/permanentDelete``).
    An ID such as ``../mailFolders/<id>`` would be normalised away by the HTTP
    client (or by Graph, for ``$batch`` item URLs) and turn the request into a
    different, possibly destructive, one. Every request path goes through this
    check: ``.`` and ``..`` segments are refused, also percent-encoded (up to
    three times) or separated by a backslash.
    """
    candidate = _PATH_END.split(path, 1)[0]
    for _ in range(3):
        decoded = unquote(candidate)
        if decoded == candidate:
            break
        candidate = decoded
    if any(segment in {".", ".."} for segment in _PATH_SEPARATORS.split(candidate)):
        raise ToolError(
            "Refusing a Microsoft Graph request whose path contains '.' or '..' "
            "segments; check the IDs passed to this tool."
        )
    return path


def raise_for_graph_status(response: httpx.Response) -> None:
    """Raise :class:`GraphRequestError` for any non-2xx Graph response."""
    if response.is_success:
        return
    raise graph_error_from_response(response) from None


# Kept under its historical name for internal callers.
_raise_for_status_enriched = raise_for_graph_status


class GraphClient:
    """
    Thin async wrapper around httpx for Microsoft Graph REST API calls.

    The Bearer token is supplied by a TokenProvider and re-fetched on every
    request.  When no provider is given, the client defaults to a
    ProfileTokenProvider bound to *profile*, preserving the original
    ProfileManager-backed behavior.
    """

    def __init__(
        self,
        profile: str | None = None,
        *,
        token_provider: TokenProvider | None = None,
    ) -> None:
        self._profile = profile
        self._token_provider: TokenProvider = token_provider or ProfileTokenProvider(profile)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    async def _get_headers(self) -> dict[str, str]:
        """Build authenticated headers from a freshly acquired access token."""
        return {
            "Authorization": f"Bearer {await self._token_provider.get_access_token()}",
            "Content-Type": "application/json",
        }

    async def _send_with_retry(
        self,
        send: Callable[[dict[str, str]], Awaitable[httpx.Response]],
        *,
        operation_name: str = "request",
    ) -> httpx.Response:
        """Execute an authenticated HTTP call with shared retry handling."""
        for attempt in range(1, _MAX_RETRIES + 1):
            response = await send(await self._get_headers())

            if response.status_code in _RETRY_STATUSES:
                raw_retry_after = response.headers.get("Retry-After")
                try:
                    wait = min(int(raw_retry_after), _MAX_RETRY_AFTER) if raw_retry_after else _DEFAULT_RETRY_AFTER
                except ValueError:
                    wait = _DEFAULT_RETRY_AFTER

                if attempt < _MAX_RETRIES:
                    logger.warning(
                        "Graph API returned %s on %s (attempt %d/%d); retrying in %ds.",
                        response.status_code,
                        operation_name,
                        attempt,
                        _MAX_RETRIES,
                        wait,
                    )
                    await asyncio.sleep(wait)
                    continue

                retry_after_note = (
                    f"Retry-After {wait}s"
                    if raw_retry_after
                    else "no Retry-After"
                )
                raise graph_error_from_response(
                    response,
                    note=f"after {_MAX_RETRIES} attempts ({retry_after_note})",
                ) from None

            return response

        raise RuntimeError("Retry loop exited without returning or raising.")

    # ------------------------------------------------------------------
    # Internal request helper
    # ------------------------------------------------------------------

    async def _request(
        self,
        method: str,
        path: str,
        **kwargs: Any,
    ) -> Any:
        """
        Execute an authenticated HTTP request against the Graph API.

        Args:
            method: HTTP method string (GET, POST, PATCH, DELETE, PUT, ...).
            path: Graph API path starting with '/' (e.g. '/me/messages').
            **kwargs: Passed directly to httpx.AsyncClient.request().

        Returns:
            Parsed JSON response as a Python dict/list, or None for 204 No Content.

        Raises:
            GraphRequestError: on any non-2xx response (a ``ToolError`` and an
                ``httpx.HTTPStatusError``) carrying the status, Graph error
                code and message, and request IDs, never the request URL.
            RuntimeError: if auth token acquisition fails.
            ToolError: the path contains a dot segment (no request is sent).
        """
        url = f"{GRAPH_BASE}{ensure_safe_graph_path(path)}"

        # Merge caller-supplied headers (e.g. Content-Type for PUT).
        # Re-fetched on every attempt so a token refresh mid-retry is picked up.
        extra_headers: dict[str, str] = kwargs.pop("headers", {})

        client = get_request_http_client()

        async def _send(headers_from_auth: dict[str, str]) -> httpx.Response:
            headers = {**headers_from_auth, **extra_headers}
            if client is None:
                async with httpx.AsyncClient(timeout=_REQUEST_TIMEOUT) as ephemeral_client:
                    return await ephemeral_client.request(
                        method=method,
                        url=url,
                        headers=headers,
                        **kwargs,
                    )
            return await client.request(
                method=method,
                url=url,
                headers=headers,
                **kwargs,
            )

        response = await self._send_with_retry(_send, operation_name=method.upper())

        _raise_for_status_enriched(response)

        # 204 No Content — nothing to parse
        if response.status_code == 204:
            return None

        # 202 Accepted — used by copy operations. Return body + Location header.
        if response.status_code == 202:
            result: dict = {}
            try:
                result = response.json()
            except Exception:
                pass
            # Preserve the Location header (monitor URL for async operations)
            location = response.headers.get("Location", "")
            if location:
                result["_monitor_url"] = location
            return result or None

        return response.json()

    # ------------------------------------------------------------------
    # Convenience methods
    # ------------------------------------------------------------------

    async def get(
        self,
        path: str,
        params: dict[str, Any] | None = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        """GET request. Returns parsed JSON."""
        kwargs: dict[str, Any] = {"params": params}
        if headers:
            kwargs["headers"] = headers
        return await self._request("GET", path, **kwargs)

    async def post(
        self,
        path: str,
        json: Any = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        """POST request with JSON body. Returns parsed JSON."""
        kwargs: dict[str, Any] = {"json": json}
        if headers:
            kwargs["headers"] = headers
        return await self._request("POST", path, **kwargs)

    async def patch(
        self,
        path: str,
        json: Any = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        """PATCH request with JSON body. Returns parsed JSON."""
        kwargs: dict[str, Any] = {"json": json}
        if headers:
            kwargs["headers"] = headers
        return await self._request("PATCH", path, **kwargs)

    async def delete(self, path: str) -> None:
        """DELETE request. Returns None (Graph returns 204 on success)."""
        await self._request("DELETE", path)

    async def put(
        self,
        path: str,
        content: bytes,
        content_type: str = "application/octet-stream",
    ) -> Any:
        """PUT request with raw bytes body (used for OneDrive file uploads)."""
        return await self._request(
            "PUT",
            path,
            content=content,
            headers={"Content-Type": content_type},
        )

    async def batch(self, requests: list[dict]) -> list[dict]:
        """
        Execute Graph API requests via the $batch endpoint.

        Accepts up to any number of requests and automatically chunks them into
        groups of 20 (the Graph API limit per batch call).  All chunks are sent
        sequentially and their responses are combined into a single flat list.

        Each request dict must contain:
            "id"     - caller-assigned string identifier (must be unique within
                       the full list; duplicate IDs across chunks are safe because
                       each chunk is a separate HTTP call, but callers should keep
                       them unique for easy result look-up).
            "method" - HTTP method string, e.g. "GET", "POST", "DELETE".
            "url"    - Relative Graph path, e.g. "/me/messages/{id}/move".
                       Do NOT include the base URL.

        Optional keys per request dict:
            "body"    - dict to send as the JSON request body.
            "headers" - dict of additional per-request headers (e.g.
                        {"Content-Type": "application/json"} when body is set).

        Returns:
            A flat list of response dicts, one per input request, in the order
            they were returned by Graph (which may differ from input order).
            Each response dict has at minimum:
                "id"     - matches the "id" from the originating request.
                "status" - HTTP status code (int).
                "body"   - parsed JSON body dict, or {} when Graph returns none.

        Raises:
            httpx.HTTPStatusError: if the $batch POST itself fails (network or
                auth error).  Per-item failures inside a successful batch call
                are NOT raised — callers must inspect the "status" field of each
                response dict to detect them.
        """
        _BATCH_CHUNK = 20
        responses: list[dict] = []
        # Graph resolves each item URL itself; check them all before sending any.
        for request in requests:
            ensure_safe_graph_path(str(request.get("url", "")))

        for offset in range(0, len(requests), _BATCH_CHUNK):
            chunk = requests[offset : offset + _BATCH_CHUNK]
            result = await self.post("/$batch", json={"requests": chunk})
            for resp in (result or {}).get("responses", []):
                responses.append({
                    "id": resp.get("id", ""),
                    "status": resp.get("status", 0),
                    "body": resp.get("body") or {},
                })

        return responses

    async def get_raw(self, path: str) -> bytes:
        """GET request that returns raw bytes (used for file downloads)."""
        url = f"{GRAPH_BASE}{ensure_safe_graph_path(path)}"
        client = get_transfer_http_client()

        async def _send(headers_from_auth: dict[str, str]) -> httpx.Response:
            if client is None:
                async with httpx.AsyncClient(
                    timeout=_TRANSFER_TIMEOUT,
                    follow_redirects=True,
                ) as ephemeral_client:
                    return await ephemeral_client.get(url, headers=headers_from_auth)
            return await client.get(url, headers=headers_from_auth)

        response = await self._send_with_retry(_send, operation_name="get_raw")
        _raise_for_status_enriched(response)
        return response.content


def get_graph(profile: str | None = None) -> GraphClient:
    """
    Return a GraphClient for the current transport mode.

    stdio mode: uses ProfileManager's cached instances so each *profile* gets a
    single reusable GraphClient (unchanged behavior).

    http (multi-user) mode: returns a shared, lazily created GraphClient backed
    by :class:`~mcp_microsoft.identity.OboTokenProvider`. The *profile* argument
    is IGNORED — identity always comes from the caller's bearer token via the
    per-request On-Behalf-Of exchange, so one shared client serves every user.
    """
    from mcp_microsoft.config import get_app_config

    if get_app_config().transport == "http":
        global _obo_graph_client
        if _obo_graph_client is None:
            logger.debug(
                "http transport: using shared OBO-backed GraphClient; the "
                "profile argument is ignored (identity comes from the token)."
            )
            _obo_graph_client = GraphClient(token_provider=OboTokenProvider())
        return _obo_graph_client

    from mcp_microsoft.profiles import get_profile_manager

    return get_profile_manager().get_graph(profile)
