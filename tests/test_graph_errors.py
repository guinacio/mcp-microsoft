"""Graph error mapping (issue #42).

Every non-2xx Graph response becomes a ``GraphRequestError``: a ``ToolError``
(so http-mode ``mask_error_details=True`` lets it through) that is also an
``httpx.HTTPStatusError`` (existing handlers keep working). Its message holds
the HTTP status, Graph's error code and message, and the request IDs, and
never the request URL, query values, request body, or tokens.
"""

from __future__ import annotations

import httpx
import pytest
from fastmcp.exceptions import ToolError

import mcp_microsoft.graph as graph_module
from mcp_microsoft.graph import (
    GraphAuthorizationError,
    GraphClient,
    GraphRequestError,
    graph_error_from,
)

_TOKEN = "eyJhbGciOiJSUzI1NiJ9.eyJzdWIiOiJ1c2VyIn0.c2lnbmF0dXJl"


class _ConstantProvider:
    async def get_access_token(self) -> str:
        return _TOKEN


def _client(monkeypatch: pytest.MonkeyPatch, handler) -> tuple[GraphClient, httpx.AsyncClient]:
    client = httpx.AsyncClient(transport=httpx.MockTransport(handler), timeout=5.0)
    monkeypatch.setattr(graph_module, "_request_client", client)
    return GraphClient(token_provider=_ConstantProvider()), client


async def _raise_from(monkeypatch, handler, call):
    g, client = _client(monkeypatch, handler)
    try:
        with pytest.raises(GraphRequestError) as exc_info:
            await call(g)
    finally:
        await client.aclose()
    return exc_info.value


@pytest.mark.asyncio
async def test_graph_400_message_has_status_code_message_and_request_ids(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            400,
            headers={"request-id": "11111111-2222-3333-4444-555555555555"},
            json={
                "error": {
                    "code": "ErrorInvalidIdMalformed",
                    "message": "Id is malformed.",
                    "innerError": {
                        "request-id": "ignored-because-header-wins",
                        "client-request-id": "66666666-7777-8888-9999-000000000000",
                        "date": "2026-11-28T12:00:00",
                    },
                }
            },
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.post("/me/messages/msg-1/move", json={"destinationId": "x"}),
    )

    assert str(err) == (
        "Microsoft Graph returned HTTP 400 (Bad Request): ErrorInvalidIdMalformed"
        " — Id is malformed. [request-id: 11111111-2222-3333-4444-555555555555;"
        " client-request-id: 66666666-7777-8888-9999-000000000000]"
    )
    assert isinstance(err, ToolError)
    assert isinstance(err, httpx.HTTPStatusError)
    assert not isinstance(err, GraphAuthorizationError)
    assert err.status_code == 400
    assert err.response.status_code == 400
    assert err.graph_code == "ErrorInvalidIdMalformed"
    assert err.graph_message == "Id is malformed."
    assert err.request_id == "11111111-2222-3333-4444-555555555555"
    assert err.client_request_id == "66666666-7777-8888-9999-000000000000"


@pytest.mark.asyncio
async def test_graph_404_message_and_inner_error_request_id(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            404,
            json={
                "error": {
                    "code": "ErrorItemNotFound",
                    "message": "The specified object was not found in the store.",
                    "innerError": {"request-id": "abcdef01-2345-6789-abcd-ef0123456789"},
                }
            },
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.get("/me/mailFolders/inbox/messages", params={"$top": 10}),
    )

    assert str(err) == (
        "Microsoft Graph returned HTTP 404 (Not Found): ErrorItemNotFound — The "
        "specified object was not found in the store. "
        "[request-id: abcdef01-2345-6789-abcd-ef0123456789]"
    )


@pytest.mark.asyncio
async def test_error_message_never_contains_url_query_values_or_token(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        # Graph sometimes echoes parts of the request in its message.
        return httpx.Response(
            400,
            json={
                "error": {
                    "code": "BadRequest",
                    "message": (
                        "Invalid filter clause near 'quarterly-merger-plan' for "
                        "search \"confidential roadmap\" with Bearer "
                        f"{_TOKEN} and {_TOKEN}"
                    ),
                }
            },
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.get(
            "/me/messages/SENSITIVE-MESSAGE-ID",
            params={
                "$filter": "contains(subject, 'quarterly-merger-plan')",
                "$search": '"confidential roadmap"',
            },
        ),
    )

    message = str(err)
    for leaked in (
        "graph.microsoft.com",
        "/me/messages",
        "SENSITIVE-MESSAGE-ID",
        "quarterly-merger-plan",
        "confidential roadmap",
        "%24filter",
        "$filter",
        _TOKEN,
    ):
        assert leaked not in message
    assert "[redacted]" in message
    assert "BadRequest" in message
    assert "\n" not in message


@pytest.mark.asyncio
async def test_error_message_redacts_request_body_values_graph_echoes(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            400,
            json={
                "error": {
                    "code": "ErrorInvalidRecipients",
                    "message": "Recipient 'secret.person@example.com' is not valid.",
                }
            },
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.post(
            "/me/sendMail",
            json={
                "message": {
                    "subject": "Board pack",
                    "toRecipients": [{"emailAddress": {"address": "secret.person@example.com"}}],
                }
            },
        ),
    )

    assert "secret.person@example.com" not in str(err)
    assert "ErrorInvalidRecipients" in str(err)


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("status", "error_class", "hint_word"),
    [(401, GraphAuthorizationError, "reconnect"), (403, GraphAuthorizationError, "permission")],
)
async def test_auth_errors_keep_hints_and_drop_the_url(
    monkeypatch: pytest.MonkeyPatch,
    status: int,
    error_class: type,
    hint_word: str,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            status, json={"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.get("/me/messages", params={"$search": '"private topic"'}),
    )

    assert isinstance(err, error_class)
    message = str(err)
    assert hint_word in message.lower()
    assert f"HTTP {status}" in message
    assert "ErrorAccessDenied" in message
    assert "private topic" not in message
    assert "/me/messages" not in message
    assert "graph.microsoft.com" not in message


@pytest.mark.asyncio
async def test_exhausted_throttling_retries_raise_a_visible_graph_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sleeps: list[float] = []

    async def no_sleep(seconds: float) -> None:
        sleeps.append(seconds)

    monkeypatch.setattr(graph_module.asyncio, "sleep", no_sleep)

    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            429,
            headers={"Retry-After": "2", "request-id": "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee"},
            json={"error": {"code": "TooManyRequests", "message": "Please retry later."}},
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.get("/me/messages", params={"$search": '"throttled secret"'}),
    )

    assert sleeps == [2, 2]
    assert isinstance(err, ToolError)
    assert str(err) == (
        "Microsoft Graph returned HTTP 429 (Too Many Requests) after 3 attempts "
        "(Retry-After 2s): TooManyRequests — Please retry later. "
        "[request-id: aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee]"
    )


@pytest.mark.asyncio
async def test_non_json_error_body_and_bogus_request_id_are_handled(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            502,
            headers={"request-id": "<script>alert(1)</script>"},
            text="<html>upstream https://graph.microsoft.com/v1.0/me failed</html>",
        )

    err = await _raise_from(monkeypatch, handler, lambda g: g.get("/me"))

    assert str(err) == "Microsoft Graph returned HTTP 502 (Bad Gateway)."
    assert err.request_id is None


@pytest.mark.asyncio
async def test_control_characters_are_collapsed_and_long_messages_capped(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            400,
            json={"error": {"code": "Bad\nCode", "message": "line one\r\nline two" + "x" * 5000}},
        )

    err = await _raise_from(monkeypatch, handler, lambda g: g.get("/me"))

    message = str(err)
    assert "\n" not in message and "\r" not in message
    assert "Bad Code" in message
    assert "line one line two" in message
    assert len(message) < 1300


@pytest.mark.asyncio
async def test_get_raw_errors_use_the_same_mapping(monkeypatch: pytest.MonkeyPatch) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            404, json={"error": {"code": "itemNotFound", "message": "Item not found"}}
        )

    client = httpx.AsyncClient(transport=httpx.MockTransport(handler), timeout=5.0)
    monkeypatch.setattr(graph_module, "_transfer_client", client)
    g = GraphClient(token_provider=_ConstantProvider())
    try:
        with pytest.raises(GraphRequestError, match="HTTP 404.*itemNotFound"):
            await g.get_raw("/me/drive/items/secret-item/content")
    finally:
        await client.aclose()


@pytest.mark.asyncio
async def test_upload_session_errors_do_not_expose_the_preauthenticated_url(
    monkeypatch: pytest.MonkeyPatch, tmp_path
) -> None:
    from mcp_microsoft.common import transfer

    upload_url = "https://tenant.example/upload?tempauth=PREAUTH-SECRET"

    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            416, json={"error": {"code": "invalidRange", "message": "Fragment overlaps."}}
        )

    client = httpx.AsyncClient(transport=httpx.MockTransport(handler), timeout=5.0)
    monkeypatch.setattr(transfer, "get_transfer_http_client", lambda: client)
    file_path = tmp_path / "payload.bin"
    file_path.write_bytes(b"abc")
    try:
        with pytest.raises(GraphRequestError) as exc_info:
            await transfer.upload_large_file_via_session(upload_url, file_path, 3)
    finally:
        await client.aclose()

    assert "PREAUTH-SECRET" not in str(exc_info.value)
    assert "invalidRange" in str(exc_info.value)


def test_translator_wrapping_keeps_graph_detail_and_explanation() -> None:
    request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/me/onlineMeetings/x")
    response = httpx.Response(
        404,
        request=request,
        json={"error": {"code": "NotFound", "message": "Meeting not found."}},
    )
    plain = httpx.HTTPStatusError("404 for url https://graph.microsoft.com/...", request=request, response=response)

    wrapped = graph_error_from(plain, explanation="Meeting transcripts are unavailable")

    assert isinstance(wrapped, GraphRequestError)
    assert str(wrapped) == (
        "Meeting transcripts are unavailable | Microsoft Graph returned HTTP 404 "
        "(Not Found): NotFound — Meeting not found."
    )
    rewrapped = graph_error_from(wrapped, explanation="Other explanation")
    assert str(rewrapped).startswith("Other explanation | Microsoft Graph returned HTTP 404")
    assert "Meeting transcripts" not in str(rewrapped)


@pytest.mark.asyncio
async def test_echoed_urls_encoded_values_path_ids_and_partial_phrases_are_redacted(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            400,
            json={
                "error": {
                    "code": "BadRequest",
                    "message": (
                        "Invalid URI: https://graph.microsoft.com/v1.0/me/mailFolders/"
                        "AAMkSecretFolder1/messages?%24search=%22project+falcon+merger%22. "
                        "Syntax error in 'FALCON MERGER'. Segment 'AAMkSecretFolder1'. "
                        "Encoded project%20falcon%20merger."
                    ),
                }
            },
        )

    err = await _raise_from(
        monkeypatch,
        handler,
        lambda g: g.get(
            "/me/mailFolders/AAMkSecretFolder1/messages",
            params={"$search": '"project falcon merger"'},
        ),
    )

    message = str(err).casefold()
    for leaked in ("graph.microsoft.com", "aamksecretfolder1", "falcon", "merger", "%24search"):
        assert leaked not in message, leaked
    assert "badrequest" in message
