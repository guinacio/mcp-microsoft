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


# ---------------------------------------------------------------------------
# Review follow-ups: sanitizer coverage and robustness
# ---------------------------------------------------------------------------


def _graph_400(message: str):
    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(400, json={"error": {"code": "BadRequest", "message": message}})

    return handler


@pytest.mark.asyncio
async def test_deeply_nested_json_body_still_maps_to_a_graph_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """A body nested past the recursion limit must not break error mapping."""
    depth = 20_000
    nested = ("[" * depth + "]" * depth).encode()

    err = await _raise_from(
        monkeypatch,
        _graph_400("Body rejected."),
        lambda g: g.put("/me/drive/root:/nested.json:/content", nested, "application/json"),
    )

    assert "HTTP 400" in str(err)
    assert "BadRequest" in str(err)


@pytest.mark.asyncio
async def test_email_addresses_are_redacted_even_when_not_in_the_request(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """A stored draft's recipient is never in the request, but must not leak."""
    err = await _raise_from(
        monkeypatch,
        _graph_400(
            "Recipient 'stored.recipient@contoso.com' is not resolved; "
            "also other%40contoso.com and UPPER.Case@Sub.Contoso.COM."
        ),
        lambda g: g.post("/me/messages/AAMkDraftId1/send"),
    )

    message = str(err).casefold()
    for leaked in ("stored.recipient", "contoso", "other%40", "upper.case"):
        assert leaked not in message, leaked
    assert "is not resolved" in message


@pytest.mark.asyncio
async def test_kql_property_restriction_values_are_redacted(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("Cannot search for 'alice-mailbox' near subject:acquisition."),
        lambda g: g.get(
            "/me/messages", params={"$search": '"to:alice-mailbox subject:acquisition"'}
        ),
    )

    message = str(err).casefold()
    assert "alice-mailbox" not in message
    assert "acquisition" not in message


@pytest.mark.asyncio
async def test_quoted_literals_in_path_segments_are_redacted(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("The search phrase 'secret plans' is invalid."),
        lambda g: g.get("/me/drive/root/search(q='secret plans')"),
    )

    assert "secret plans" not in str(err)
    assert "search phrase" in str(err)


@pytest.mark.asyncio
async def test_ids_inside_batch_body_urls_are_redacted(monkeypatch: pytest.MonkeyPatch) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("Item AAMkBatchMessage42 could not be processed."),
        lambda g: g.post(
            "/$batch",
            json={
                "requests": [
                    {"id": "1", "method": "POST", "url": "/me/messages/AAMkBatchMessage42/move"}
                ]
            },
        ),
    )

    assert "AAMkBatchMessage42" not in str(err)


@pytest.mark.asyncio
async def test_tokens_glued_to_other_text_and_the_request_token_are_redacted(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    opaque = "EwBopaqueConsumerToken0123456789"

    class _OpaqueProvider:
        async def get_access_token(self) -> str:
            return opaque

    def handler(_request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            401,
            json={
                "error": {
                    "code": "InvalidAuthenticationToken",
                    "message": (
                        f"Header Bearer%20{_TOKEN} and access_token_{_TOKEN} "
                        f"and raw {opaque} rejected."
                    ),
                }
            },
        )

    client = httpx.AsyncClient(transport=httpx.MockTransport(handler), timeout=5.0)
    monkeypatch.setattr(graph_module, "_request_client", client)
    g = GraphClient(token_provider=_OpaqueProvider())
    try:
        with pytest.raises(GraphRequestError) as exc_info:
            await g.get("/me/messages")
    finally:
        await client.aclose()

    message = str(exc_info.value)
    assert "eyJ" not in message
    assert opaque not in message
    assert "InvalidAuthenticationToken" in message


@pytest.mark.asyncio
async def test_short_body_values_do_not_cut_pieces_out_of_graph_wording(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("The context is invalid for text content."),
        lambda g: g.post("/me/messages", json={"body": {"contentType": "text", "content": "hi"}}),
    )

    message = str(err)
    assert "The context is invalid" in message
    assert "[redacted] content" in message


def test_sanitizer_failure_drops_the_message_instead_of_passing_it_through(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def broken(_request):
        raise RuntimeError("sanitizer exploded")

    monkeypatch.setattr(graph_module, "_request_values", broken)
    request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/me/messages")
    response = httpx.Response(
        400,
        request=request,
        json={"error": {"code": "BadRequest", "message": "secret-echo value"}},
    )

    err = graph_module.graph_error_from_response(response)

    assert "secret-echo" not in str(err)
    assert "BadRequest" in str(err)
    assert err.graph_message is None


def test_batch_item_messages_use_the_same_sanitizer() -> None:
    text = graph_module.sanitize_batch_error_message(
        "Message AAMkBatchItem7 owned by someone@contoso.com cannot move to 'Secret Folder'.",
        method="POST",
        url="/me/messages/AAMkBatchItem7/move",
        body={"destinationId": "Secret Folder"},
    )

    assert text is not None
    for leaked in ("AAMkBatchItem7", "someone@contoso.com", "Secret Folder"):
        assert leaked not in text, leaked
    assert "cannot move" in text


@pytest.mark.asyncio
async def test_international_addresses_are_redacted_and_odata_annotations_kept(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400(
            "Recipient 'josé@contoso.com' and 'bob@münchen.de' are not resolved; "
            "property 'contentBytes@odata.mediaReadLink' is not supported."
        ),
        lambda g: g.post("/me/messages/AAMkDraftId2/send"),
    )

    message = str(err)
    assert "josé" not in message
    assert "münchen" not in message
    assert "contentBytes@odata.mediaReadLink" in message


@pytest.mark.asyncio
async def test_drive_search_phrase_containing_a_slash_is_redacted(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("Invalid search term 'Q1/Q2 merger'."),
        lambda g: g.get("/me/drive/root/search(q='Q1%2FQ2%20merger')"),
    )

    assert "merger" not in str(err)
    assert "Invalid search term" in str(err)


def test_sanitizing_a_huge_hostile_message_stays_fast() -> None:
    import time

    request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/me/messages")
    for hostile in ("a%40" * 50_000, "a" * 50_000 + "@" + "b" * 50_000):
        response = httpx.Response(
            400, request=request, json={"error": {"code": "BadRequest", "message": hostile}}
        )
        started = time.perf_counter()
        err = graph_module.graph_error_from_response(response)
        assert time.perf_counter() - started < 1.0
        assert len(str(err)) < 1_200


@pytest.mark.asyncio
async def test_the_word_bearer_in_graph_wording_survives(monkeypatch: pytest.MonkeyPatch) -> None:
    err = await _raise_from(
        monkeypatch,
        _graph_400("The bearer token is invalid."),
        lambda g: g.get("/me/messages"),
    )

    assert "The bearer token is invalid." in str(err)


# ---------------------------------------------------------------------------
# Request-path guard: caller IDs can never re-route a request
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "path",
    [
        "/me/messages/../mailFolders/AAMkFolder/permanentDelete",
        "/me/messages/%2e%2e/mailFolders/AAMkFolder/permanentDelete",
        "/me/messages/%252E%252E/mailFolders/AAMkFolder/permanentDelete",
        r"/me/messages/..\mailFolders\AAMkFolder/permanentDelete",
        "/me/messages/./x",
    ],
)
async def test_dot_segments_are_refused_before_any_request(
    monkeypatch: pytest.MonkeyPatch, path: str
) -> None:
    sent: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        sent.append(request)
        return httpx.Response(204)

    g, client = _client(monkeypatch, handler)
    try:
        with pytest.raises(ToolError, match="'.' or '..' segments"):
            await g.post(path)
        with pytest.raises(ToolError, match="'.' or '..' segments"):
            await g.batch([{"id": "1", "method": "POST", "url": path}])
        with pytest.raises(ToolError, match="'.' or '..' segments"):
            await g.get_raw(path)
    finally:
        await client.aclose()
    assert sent == []


def test_ordinary_graph_paths_pass_the_guard() -> None:
    for path in (
        "/me/messages/AAMkAGI2=/move",
        "/me/drive/root:/Reports/q1.final.docx:/content",
        "/me/messages?$search=%22a..b%22",
        "/me/drive/root/search(q='..')",
        "/$batch",
    ):
        assert graph_module.ensure_safe_graph_path(path) == path
