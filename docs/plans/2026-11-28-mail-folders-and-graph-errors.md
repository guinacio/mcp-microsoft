# Mail folder resolution and readable Graph errors — implementation plan

**Date:** 2026-11-28 · **Issues:** #42 (errors), #41 (folders) · **Status:** approved for implementation

Issue #40 (signatures) is out of scope.

## 1. Graph errors (#42)

### Problem

In http mode the server runs with `mask_error_details=True`. A Graph 400/404 raises a plain
`httpx.HTTPStatusError`, so the caller sees only `Error calling tool 'x'`. 401/403 already
survive as `GraphAuthorizationError` (a `ToolError`). The exhausted-retries 429/503 raise is a plain
`HTTPStatusError` too. When the message is visible (stdio), it embeds `str(httpx error)`, which
contains the full request URL, including `$search`/`$filter` values.

### Design

`graph.py` keeps sole ownership of Graph error mapping.

- `GraphRequestError(ToolError, httpx.HTTPStatusError)`: raised for **every** non-2xx Graph
  response (`_raise_for_status_enriched`, the exhausted-retry path, and the large-upload session).
  `ToolError` makes it survive masking. `HTTPStatusError` keeps every existing
  `except httpx.HTTPStatusError` handler working, and `.request`/`.response` stay set.
  `GraphAuthorizationError` becomes its 401/403 subclass (name kept) and keeps the hints.
- Structured attributes: `status_code`, `reason`, `graph_code`, `graph_message`, `request_id`,
  `client_request_id`.
- The message is built **only** from the status, the Graph `error.code`/`error.message`, and the
  `request-id`/`client-request-id` (response headers first, then `error.innerError`). The URL, the
  headers and the body we sent are never included. Hardening:
  - Control characters are collapsed so the message stays on one line, and lengths are capped.
  - Request IDs must match `[A-Za-z0-9-]{1,64}` or they are dropped.
  - Bearer tokens and JWT-shaped strings are redacted.
  - Any request query value, quoted literal inside one, or JSON body string that Graph echoed back
    in its message is replaced with `[redacted]`.
- Tool-level translators that turned Graph errors into a `RuntimeError` (Teams meeting artifacts),
  which masking would hide, now raise `GraphRequestError` with their explanation prefixed.
- Non-Graph exceptions keep today's masking.
- `tests/test_identity.py::test_graph_404_stays_a_plain_masked_http_error` is replaced by a test
  pinning the new behaviour (decision reversal, see commit 81758c0).

## 2. Mail folders (#41)

Graph facts (Microsoft Learn, v1.0):

- `GET /me/mailFolders` returns only the root's children (default page 10, `@odata.nextLink`).
  Hidden folders are excluded unless `includeHiddenFolders=true`.
- `childFolders` must be traversed per folder. `mailFolders/delta` is not relied on.
- `message/move` `destinationId` takes a folder ID or a well-known name only.
- The well-known name table has 17 names, which work regardless of mailbox locale.
- `message.parentFolderId` is a documented message property.

### New module `src/mcp_microsoft/common/mail_folders.py`

- `walk_mail_folders(g, *, recursive, max_folders)`: lists top-level folders and then, when
  `recursive` is set, child folders breadth-first.
  - It follows `@odata.nextLink` at every level and only accepts links back to the Graph v1.0 host.
  - It returns folders in pre-order with `path`, `parent_folder_id` and `depth`.
  - It is bounded by a folder cap (default 500, max 1000), a Graph request budget (300), a maximum
    depth (32) and a child-listing concurrency of 3 (Exchange allows 4 concurrent requests per mailbox).
  - Truncation is reported (`truncated`, `truncation_reason`) rather than silent.
- `resolve_mail_folder(g, value)`: one resolver, no cache (the http-mode `GraphClient` is shared by
  every user).
  1. **Well-known name** (case-insensitive, from the documented table): returned canonical, with no
     Graph call.
  2. **Folder ID** (≥ 64 chars of `[A-Za-z0-9_=+-]`, the shape of Exchange/Outlook IDs): returned
     as-is, with no Graph call.
  3. **Slash path** `A/B/C`: absolute from the mailbox root.
     - The first segment may also be a well-known name, so localised default names
       (`inbox/Projects`) work.
     - Each level is matched case-insensitively against the children of the previous level's
       candidates, so only the branches named in the path are listed.
  4. **Exact display name** (one segment): matched case-insensitively against the bounded
     recursive walk.

  A match found by a search that hit a bound is refused, not guessed: a same-named folder may sit in
  the unlisted part.
  More than one match raises `ToolError` listing the candidate paths. No match raises `ToolError`,
  and says so if the walk was truncated.

  **Escaping:** a literal `/` in a folder name is written `\/`, and a literal `\` is written `\\`.
  `list_folders` emits paths in the same form, so they round-trip.

  **Request-path safety:** every value used in a URL path is either a well-known name or matches
  the ID charset (no `/`, `.`, `?`, `#`, `%` or `\`). IDs returned by Graph are re-validated, so a
  resolved value can never alter the request path. A slash path is never inserted raw.

### Tool changes

- `list_folders`
  - Top-level listing paginates.
  - `include_child_folders=true` walks the full tree.
  - New `max_folders` input.
  - Folder items gain `path`, `parent_folder_id` and `depth`.
  - The response gains `truncated` and `truncation_reason`.
  - `display_label`/`is_child` are kept.
- Resolver used in `list_emails`, `search_emails`, `filter_emails` (both paths), `move_email`,
  `bulk_move_emails` (destination and source) and `create_folder` (parent).
  - Responses gain `resolved_*_folder_id` fields; input echoes are unchanged.
- `filter_emails` cursor: the fingerprint binds the **resolved** folder. A name that resolves to a
  different folder on a later page invalidates the cursor. The continuation path is validated
  against the resolved collection path.
- **Untouched:** `delete_folder`, `bulk_delete_emails`, `bulk_trash_emails`. A wrongly resolved name
  there destroys or moves mail.
- `MessageSummary.parent_folder_id`: `parentFolderId` is added to `$select` in list, search,
  filter and recipient search.

## QA gate

- Regression tests:
  - error text for 400 and 404, both on the client and through the http-mode server
  - no URL, query or token in the message, including 401/403 and exhausted retries
  - a three-level folder tree with pagination at every level, and truncation
  - path, well-known-prefix, display-name, ambiguity and not-found resolution
  - no Graph calls for well-known names and IDs
  - path-injection attempts
  - cursor fingerprint binding to the resolved folder
  - `parentFolderId` in every summary path
  - schema tests for the new inputs and outputs
- `uv run --frozen pytest -q` (the CI runs the full suite; there is no separate lint or type job).
- Adversarial review by a fresh subagent: data leaks in errors, destructive paths, cross-user state,
  cursor validation. Fix what is confirmed.
