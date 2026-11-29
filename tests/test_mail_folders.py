"""Mail folder tree walking and folder resolution (issue #41)."""

from __future__ import annotations

from urllib.parse import parse_qs, urlsplit

import httpx
import pytest
from fastmcp import FastMCP
from fastmcp.exceptions import ToolError

from mcp_microsoft.common import mail_folders
from mcp_microsoft.common.mail_folders import (
    escape_folder_name,
    parse_folder_path,
    resolve_mail_folder,
    walk_mail_folders,
)
from mcp_microsoft.tools import folders, mail

LONG_ID = "AAMkAGI2" + "A" * 120 + "="

# parent id -> children (id, displayName). "root" is the mailbox root.
TREE: dict[str, list[tuple[str, str]]] = {
    "root": [
        ("fld-inbox", "Inbox"),
        ("fld-archive", "Archive"),
        ("fld-sent", "Sent Items"),
        ("fld-clients", "Clients"),
        ("fld-slash", "Q1/Q2"),
    ],
    "fld-inbox": [("fld-projects", "Projects"), ("fld-reports-a", "Reports")],
    "fld-projects": [
        ("fld-2025", "2025"),
        ("fld-2026", "2026"),
        ("fld-reports-b", "Reports"),
    ],
    "fld-2026": [("fld-q1", "Q1"), ("fld-q2", "Q2"), ("fld-q3", "Q3")],
    "fld-archive": [("fld-old", "Old")],
}
WELL_KNOWN_IDS = {"inbox": "fld-inbox", "archive": "fld-archive", "sentitems": "fld-sent"}


class FakeGraph:
    """Serves TREE with two folders per page and records every call."""

    def __init__(
        self,
        tree: dict[str, list[tuple[str, str]]] | None = None,
        *,
        page_size: int = 2,
        messages: list[dict] | None = None,
        well_known: dict[str, str] | None = None,
    ) -> None:
        self.tree = tree if tree is not None else TREE
        self.page_size = page_size
        self.messages = messages if messages is not None else []
        self.well_known = WELL_KNOWN_IDS if well_known is None else well_known
        self.calls: list[tuple[str, str, object]] = []
        self.parents = {
            child_id: parent for parent, children in self.tree.items() for child_id, _ in children
        }
        self.names = {
            child_id: name for children in self.tree.values() for child_id, name in children
        }

    def _folder(self, folder_id: str) -> dict:
        return {
            "id": folder_id,
            "displayName": self.names.get(folder_id, folder_id),
            "parentFolderId": self.parents.get(folder_id, "root"),
            "childFolderCount": len(self.tree.get(folder_id, [])),
            "totalItemCount": 3,
            "unreadItemCount": 1,
        }

    def _page(self, base: str, parent: str, skip: int) -> dict:
        children = self.tree.get(parent, [])
        page = children[skip : skip + self.page_size]
        body: dict = {"value": [self._folder(child_id) for child_id, _ in page]}
        if skip + self.page_size < len(children):
            body["@odata.nextLink"] = (
                f"https://graph.microsoft.com/v1.0{base}?%24top=2&%24skip={skip + self.page_size}"
            )
        return body

    async def get(self, path: str, params: dict | None = None):
        self.calls.append(("GET", path, params))
        split = urlsplit(path)
        base = split.path
        skip = int(parse_qs(split.query).get("$skip", ["0"])[0])
        if base == "/me/mailFolders":
            return self._page(base, "root", skip)
        if base.startswith("/me/mailFolders/") and base.endswith("/childFolders"):
            parent = base[len("/me/mailFolders/") : -len("/childFolders")]
            return self._page(base, parent, skip)
        if base.startswith("/me/mailFolders/") and base.endswith("/messages"):
            return {"value": self.messages}
        if base.startswith("/me/mailFolders/"):
            name = base[len("/me/mailFolders/") :]
            if name in self.well_known:
                return self._folder(self.well_known[name])
            request = httpx.Request("GET", f"https://graph.microsoft.com/v1.0{base}")
            response = httpx.Response(
                404, request=request, json={"error": {"code": "ErrorItemNotFound"}}
            )
            raise httpx.HTTPStatusError("not found", request=request, response=response)
        if base == "/me/messages":
            return {"value": self.messages}
        raise AssertionError(f"unexpected GET {path}")

    async def post(self, path: str, json=None, headers=None):
        self.calls.append(("POST", path, json))
        if path.endswith("/move"):
            return {"id": "moved-id"}
        if path.endswith("/childFolders") or path == "/me/mailFolders":
            return {"id": "new-folder", "displayName": (json or {}).get("displayName", "")}
        raise AssertionError(f"unexpected POST {path}")

    async def batch(self, requests: list[dict]):
        self.calls.append(("BATCH", "/$batch", requests))
        return [{"id": request["id"], "status": 201, "body": {"id": f"new-{request['id']}"}} for request in requests]

    def paths(self) -> list[str]:
        return [path for _method, path, _ in self.calls]


# ---------------------------------------------------------------------------
# list_folders
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_list_folders_recursive_walks_three_levels_with_pagination(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    result = await folders.list_folders(folders.ListFoldersInput(include_child_folders=True))

    assert result.truncated is False
    assert result.truncation_reason is None
    assert [folder.path for folder in result.folders] == [
        "Inbox",
        "Inbox/Projects",
        "Inbox/Projects/2025",
        "Inbox/Projects/2026",
        "Inbox/Projects/2026/Q1",
        "Inbox/Projects/2026/Q2",
        "Inbox/Projects/2026/Q3",
        "Inbox/Projects/Reports",
        "Inbox/Reports",
        "Archive",
        "Archive/Old",
        "Sent Items",
        "Clients",
        "Q1\\/Q2",
    ]
    by_path = {folder.path: folder for folder in result.folders}
    q3 = by_path["Inbox/Projects/2026/Q3"]
    assert q3.depth == 3
    assert q3.parent_folder_id == "fld-2026"
    assert q3.is_child is True
    assert q3.display_label == "      └ Q3"
    assert by_path["Inbox"].depth == 0
    assert by_path["Inbox"].is_child is False
    assert by_path["Inbox"].child_folder_count == 2
    assert result.count == 14

    # Every level was paginated through @odata.nextLink (2 per page).
    paths = graph.paths()
    assert "/me/mailFolders?%24top=2&%24skip=4" in paths
    assert "/me/mailFolders/fld-projects/childFolders?%24top=2&%24skip=2" in paths
    assert "/me/mailFolders/fld-2026/childFolders?%24top=2&%24skip=2" in paths
    # The first page asks for the fields the tree needs.
    assert graph.calls[0][2]["$select"] == mail_folders.FOLDER_SELECT
    assert "parentFolderId" in mail_folders.FOLDER_SELECT


@pytest.mark.asyncio
async def test_list_folders_top_level_only_paginates_without_child_calls(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    result = await folders.list_folders(folders.ListFoldersInput())

    assert [folder.display_name for folder in result.folders] == [
        "Inbox",
        "Archive",
        "Sent Items",
        "Clients",
        "Q1/Q2",
    ]
    assert all("childFolders" not in path for path in graph.paths())
    assert len(graph.calls) == 3  # 5 folders, 2 per page


@pytest.mark.asyncio
async def test_list_folders_reports_truncation_at_folder_limit(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    result = await folders.list_folders(
        folders.ListFoldersInput(include_child_folders=True, max_folders=7)
    )

    assert result.count == 7
    assert result.truncated is True
    assert result.truncation_reason == "folder limit reached"
    # Breadth-first: every top-level folder is present before deeper ones.
    assert {folder.path for folder in result.folders} >= {
        "Inbox",
        "Archive",
        "Sent Items",
        "Clients",
        "Q1\\/Q2",
    }


@pytest.mark.asyncio
async def test_walk_reports_request_budget_and_depth_bounds(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(mail_folders, "MAX_GRAPH_REQUESTS", 4)
    walk = await walk_mail_folders(FakeGraph(), recursive=True)
    assert walk.truncated is True
    assert walk.truncation_reason == "Graph request budget exhausted"

    monkeypatch.setattr(mail_folders, "MAX_GRAPH_REQUESTS", 300)
    monkeypatch.setattr(mail_folders, "MAX_FOLDER_DEPTH", 2)
    walk = await walk_mail_folders(FakeGraph(), recursive=True)
    assert walk.truncated is True
    assert max(node.depth for node in walk.folders) == 1


@pytest.mark.asyncio
async def test_walk_does_not_follow_a_continuation_link_to_another_host() -> None:
    class HostileGraph(FakeGraph):
        async def get(self, path: str, params: dict | None = None):
            self.calls.append(("GET", path, params))
            return {
                "value": [{"id": "fld-a", "displayName": "A"}],
                "@odata.nextLink": "https://attacker.example/v1.0/me/mailFolders?$skip=1",
            }

    graph = HostileGraph()
    walk = await walk_mail_folders(graph, recursive=False)

    assert [node.id for node in walk.folders] == ["fld-a"]
    assert walk.truncated is True
    assert len(graph.calls) == 1


def test_list_folders_input_bounds_max_folders() -> None:
    with pytest.raises(ValueError):
        folders.ListFoldersInput(max_folders=0)
    with pytest.raises(ValueError):
        folders.ListFoldersInput(max_folders=1001)


# ---------------------------------------------------------------------------
# resolver
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("reference", "expected", "kind"),
    [
        ("inbox", "inbox", "well_known"),
        ("Inbox", "inbox", "well_known"),
        ("SentItems", "sentitems", "well_known"),
        ("msgfolderroot", "msgfolderroot", "well_known"),
        (LONG_ID, LONG_ID, "id"),
    ],
)
async def test_well_known_names_and_ids_resolve_without_graph_calls(
    reference: str, expected: str, kind: str
) -> None:
    graph = FakeGraph()
    resolved = await resolve_mail_folder(graph, reference)

    assert resolved.folder_id == expected
    assert resolved.kind == kind
    assert graph.calls == []


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("reference", "expected_id", "expected_path"),
    [
        ("Inbox/Projects/2026/Q2", "fld-q2", "Inbox/Projects/2026/Q2"),
        ("inbox/projects/2026/q2", "fld-q2", "Inbox/Projects/2026/Q2"),
        ("/Inbox/Projects", "fld-projects", "Inbox/Projects"),
        ("Archive/Old", "fld-old", "Archive/Old"),
        ("Q1\\/Q2", "fld-slash", "Q1\\/Q2"),
    ],
)
async def test_paths_and_escaped_names_resolve_case_insensitively(
    reference: str, expected_id: str, expected_path: str
) -> None:
    resolved = await resolve_mail_folder(FakeGraph(), reference)

    assert resolved.folder_id == expected_id
    assert resolved.path == expected_path


@pytest.mark.asyncio
async def test_path_first_segment_may_be_a_well_known_name_for_localised_mailboxes() -> None:
    localised = {
        "root": [("fld-inbox", "Caixa de Entrada"), ("fld-other", "Outra")],
        "fld-inbox": [("fld-projects", "Projetos")],
    }
    graph = FakeGraph(localised, well_known={"inbox": "fld-inbox"})

    resolved = await resolve_mail_folder(graph, "inbox/Projetos")

    assert resolved.folder_id == "fld-projects"
    assert resolved.path == "Caixa de Entrada/Projetos"
    assert "/me/mailFolders/inbox" in graph.paths()


@pytest.mark.asyncio
async def test_path_resolution_only_lists_the_branches_it_needs() -> None:
    graph = FakeGraph()

    await resolve_mail_folder(graph, "Inbox/Projects/2026")

    listed = {urlsplit(path).path for path in graph.paths()}
    assert "/me/mailFolders/fld-archive/childFolders" not in listed
    assert "/me/mailFolders/fld-2026/childFolders" not in listed


@pytest.mark.asyncio
async def test_unique_display_name_resolves_anywhere_in_the_tree() -> None:
    resolved = await resolve_mail_folder(FakeGraph(), "q3")

    assert resolved.folder_id == "fld-q3"
    assert resolved.kind == "display_name"
    assert resolved.path == "Inbox/Projects/2026/Q3"


@pytest.mark.asyncio
async def test_ambiguous_display_name_lists_candidate_paths() -> None:
    with pytest.raises(ToolError) as exc_info:
        await resolve_mail_folder(FakeGraph(), "Reports")

    message = str(exc_info.value)
    assert "ambiguous" in message
    assert "Inbox/Projects/Reports" in message
    assert "Inbox/Reports" in message


@pytest.mark.asyncio
async def test_first_segment_matching_a_display_name_and_a_different_well_known_folder_is_ambiguous() -> None:
    tree = {
        "root": [("fld-real-archive", "Arquivo Morto"), ("fld-custom", "Archive")],
        "fld-real-archive": [("fld-x1", "2026")],
        "fld-custom": [("fld-x2", "2026")],
    }
    graph = FakeGraph(tree, well_known={"archive": "fld-real-archive"})

    with pytest.raises(ToolError) as exc_info:
        await resolve_mail_folder(graph, "archive/2026")

    assert "Arquivo Morto/2026" in str(exc_info.value)
    assert "Archive/2026" in str(exc_info.value)


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("reference", "detail"),
    [
        ("Nonexistent", "no folder has that name"),
        ("Inbox/Nope", "no folder named 'Nope' under Inbox"),
        ("Nope/Child", "no top-level folder named 'Nope'"),
    ],
)
async def test_unknown_folder_raises_a_clear_error(reference: str, detail: str) -> None:
    with pytest.raises(ToolError) as exc_info:
        await resolve_mail_folder(FakeGraph(), reference)

    assert detail in str(exc_info.value)
    assert "list_folders" in str(exc_info.value)


@pytest.mark.asyncio
@pytest.mark.parametrize("reference", ["", "   ", "Inbox//Projects", "Inbox/", "a\x00b"])
async def test_malformed_references_are_rejected_before_graph(reference: str) -> None:
    graph = FakeGraph()
    with pytest.raises(ToolError):
        await resolve_mail_folder(graph, reference)
    assert graph.calls == []


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "reference",
    [
        "../../users/someone-else/messages",
        "inbox/../../users/other",
        "x?$expand=attachments",
        "folder%2FchildFolders",
        "..",
        "inbox#frag",
    ],
)
async def test_resolved_values_cannot_alter_the_request_path(reference: str) -> None:
    graph = FakeGraph()
    with pytest.raises(ToolError):
        await resolve_mail_folder(graph, reference)

    for path in graph.paths():
        base = urlsplit(path).path
        assert base == "/me/mailFolders" or (
            base.startswith("/me/mailFolders/") and ".." not in base and "?" not in base
        )
        assert "users" not in path


@pytest.mark.asyncio
async def test_graph_folder_id_with_path_characters_fails_closed() -> None:
    tree = {"root": [("evil/../../users/x", "Evil")]}
    with pytest.raises(ToolError, match="unexpected characters"):
        await resolve_mail_folder(FakeGraph(tree), "Evil")


def test_escape_and_parse_round_trip() -> None:
    name = "A/B\\C"
    escaped = escape_folder_name(name)
    assert escaped == "A\\/B\\\\C"
    segments, is_path = parse_folder_path(f"Inbox/{escaped}")
    assert segments == ["Inbox", name]
    assert is_path is True
    assert parse_folder_path("Plain") == (["Plain"], False)


# ---------------------------------------------------------------------------
# mail tools use the resolver
# ---------------------------------------------------------------------------

_MESSAGE = {
    "id": "msg-1",
    "subject": "Hello",
    "receivedDateTime": "2026-11-01T12:00:00Z",
    "parentFolderId": "fld-q2",
}


@pytest.mark.asyncio
async def test_list_emails_accepts_a_path_and_returns_parent_folder_id(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[_MESSAGE])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.list_emails(mail.ListEmailsInput(folder="Inbox/Projects/2026/Q2"))

    method, path, params = graph.calls[-1]
    assert path == "/me/mailFolders/fld-q2/messages"
    assert "parentFolderId" in params["$select"]
    assert result.folder == "Inbox/Projects/2026/Q2"
    assert result.resolved_folder_id == "fld-q2"
    assert result.messages[0].parent_folder_id == "fld-q2"


@pytest.mark.asyncio
async def test_list_emails_default_inbox_makes_one_graph_call(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[_MESSAGE])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    await mail.list_emails(mail.ListEmailsInput())

    assert graph.paths() == ["/me/mailFolders/inbox/messages"]


@pytest.mark.asyncio
async def test_search_emails_resolves_folder_and_selects_parent_folder_id(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[_MESSAGE])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.search_emails(mail.SearchEmailsInput(query="hello", folder="Q2"))
    _method, path, params = graph.calls[-1]
    assert path == "/me/mailFolders/fld-q2/messages"
    assert "parentFolderId" in params["$select"]
    assert result.resolved_folder_id == "fld-q2"
    assert result.messages[0].parent_folder_id == "fld-q2"

    mailbox_wide = await mail.search_emails(mail.SearchEmailsInput(query="hello"))
    assert graph.calls[-1][1] == "/me/messages"
    assert mailbox_wide.resolved_folder_id is None


@pytest.mark.asyncio
async def test_filter_emails_recipient_search_returns_parent_folder_id(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[_MESSAGE])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.filter_emails(
        mail.FilterEmailsInput(to_address="someone@example.com", folder="Inbox/Projects/2026/Q2")
    )

    _method, path, params = graph.calls[-1]
    assert path == "/me/mailFolders/fld-q2/messages"
    assert "parentFolderId" in params["$select"]
    assert result.messages[0].parent_folder_id == "fld-q2"
    assert result.resolved_folder_id == "fld-q2"


@pytest.mark.asyncio
async def test_filter_emails_cursor_is_bound_to_the_resolved_folder(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class PagingGraph(FakeGraph):
        async def get(self, path: str, params: dict | None = None):
            if urlsplit(path).path.endswith("/messages"):
                self.calls.append(("GET", path, params))
                return {
                    "value": [_MESSAGE],
                    "@odata.nextLink": (
                        "https://graph.microsoft.com/v1.0/me/mailFolders/fld-q2/messages"
                        "?%24skip=1"
                    ),
                }
            return await super().get(path, params)

    graph = PagingGraph()
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)
    first = await mail.filter_emails(
        mail.FilterEmailsInput(folder="Q2", subject_contains="status", max_results=1)
    )
    assert first.next_page_token and first.next_page_token.startswith("mf2.")
    assert first.messages[0].parent_folder_id == "fld-q2"

    # Same name, same folder: the cursor continues.
    await mail.filter_emails(
        mail.FilterEmailsInput(
            folder="Q2", subject_contains="status", max_results=1, skip_token=first.next_page_token
        )
    )
    assert graph.calls[-1][1] == "/me/mailFolders/fld-q2/messages?%24skip=1"

    # The name now resolves to another folder: the cursor is rejected.
    moved_tree = {
        "root": [("fld-inbox", "Inbox"), ("fld-new-q2", "Q2")],
    }
    other = PagingGraph(moved_tree)
    monkeypatch.setattr(mail, "get_graph", lambda _profile: other)
    with pytest.raises(ValueError, match="does not match"):
        await mail.filter_emails(
            mail.FilterEmailsInput(
                folder="Q2",
                subject_contains="status",
                max_results=1,
                skip_token=first.next_page_token,
            )
        )


@pytest.mark.asyncio
async def test_move_email_resolves_destination_to_an_id(monkeypatch: pytest.MonkeyPatch) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.move_email(
        mail.MoveEmailInput(message_id="msg-1", destination_folder="inbox/Projects/2026")
    )

    assert graph.calls[-1] == ("POST", "/me/messages/msg-1/move", {"destinationId": "fld-2026"})
    assert result.destination_folder == "inbox/Projects/2026"
    assert result.resolved_destination_folder_id == "fld-2026"


@pytest.mark.asyncio
async def test_move_email_ambiguous_destination_moves_nothing(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    with pytest.raises(ToolError, match="ambiguous"):
        await mail.move_email(mail.MoveEmailInput(message_id="msg-1", destination_folder="Reports"))

    assert all(method != "POST" for method, _path, _ in graph.calls)


@pytest.mark.asyncio
async def test_bulk_move_resolves_source_and_destination(monkeypatch: pytest.MonkeyPatch) -> None:
    graph = FakeGraph(messages=[{"id": "m1"}, {"id": "m2"}])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.bulk_move_emails(
        mail.BulkMoveEmailsInput(source_folder="Archive/Old", destination_folder="Q3")
    )

    assert "/me/mailFolders/fld-old/messages" in graph.paths()
    batch = next(payload for method, _path, payload in graph.calls if method == "BATCH")
    assert {request["body"]["destinationId"] for request in batch} == {"fld-q3"}
    assert result.resolved_destination_folder_id == "fld-q3"
    assert result.resolved_source_folder_id == "fld-old"
    assert result.succeeded == 2


@pytest.mark.asyncio
async def test_bulk_move_unknown_destination_fails_before_collecting_messages(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[{"id": "m1"}])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    with pytest.raises(ToolError, match="No mail folder matches"):
        await mail.bulk_move_emails(
            mail.BulkMoveEmailsInput(source_folder="inbox", destination_folder="Nowhere")
        )

    assert not any(path.endswith("/messages") for path in graph.paths())
    assert all(method != "BATCH" for method, _path, _ in graph.calls)


@pytest.mark.asyncio
async def test_create_folder_resolves_parent(monkeypatch: pytest.MonkeyPatch) -> None:
    graph = FakeGraph()
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    result = await folders.create_folder(
        folders.CreateFolderInput(display_name="Q4", parent_folder_id="Inbox/Projects/2026")
    )

    assert graph.calls[-1] == ("POST", "/me/mailFolders/fld-2026/childFolders", {"displayName": "Q4"})
    assert result.parent_folder_id == "Inbox/Projects/2026"
    assert result.resolved_parent_folder_id == "fld-2026"

    await folders.create_folder(folders.CreateFolderInput(display_name="Top"))
    assert graph.calls[-1] == ("POST", "/me/mailFolders", {"displayName": "Top"})


# ---------------------------------------------------------------------------
# destructive tools are deliberately NOT resolved
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_destructive_folder_arguments_are_not_name_resolved(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[])
    deleted: list[str] = []

    async def delete(path: str) -> None:
        deleted.append(path)

    graph.delete = delete  # type: ignore[attr-defined]
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    await mail.bulk_trash_emails(mail.BulkTrashEmailsInput(folder="Q2", confirm=True))
    await mail.bulk_delete_emails(mail.BulkDeleteEmailsInput(folder="Q2", confirm=True))
    await folders.delete_folder(folders.DeleteFolderInput(folder_id="Q2"))

    # The raw value is used as given: no folder listing, no name lookup.
    assert graph.paths() == ["/me/mailFolders/Q2/messages", "/me/mailFolders/Q2/messages"]
    assert deleted == ["/me/mailFolders/Q2"]


# ---------------------------------------------------------------------------
# schemas
# ---------------------------------------------------------------------------


async def _tools() -> dict:
    mcp = FastMCP("test-server")
    mail.register(mcp)
    folders.register(mcp)
    return {tool.name: tool for tool in await mcp.list_tools(run_middleware=False)}


@pytest.mark.asyncio
async def test_folder_tool_schemas_expose_tree_fields_and_bounds() -> None:
    tools = await _tools()

    list_folders_tool = tools["list_folders"]
    max_folders = list_folders_tool.parameters["properties"]["max_folders"]
    assert max_folders["minimum"] == 1
    assert max_folders["maximum"] == 1000
    output = list_folders_tool.output_schema
    assert {"truncated", "truncation_reason", "folders"} <= set(output["properties"])
    folder_schema = output["$defs"]["MailFolderInfo"]["properties"]
    assert {"path", "parent_folder_id", "depth"} <= set(folder_schema)

    parent = tools["create_folder"].parameters["properties"]["parent_folder_id"]
    assert "slash path" in parent["description"]
    assert "resolved_parent_folder_id" in tools["create_folder"].output_schema["properties"]


@pytest.mark.asyncio
async def test_mail_tool_schemas_document_folder_references_and_parent_folder_id() -> None:
    tools = await _tools()

    for name, field in [
        ("list_emails", "folder"),
        ("search_emails", "folder"),
        ("filter_emails", "folder"),
        ("move_email", "destination_folder"),
        ("bulk_move_emails", "destination_folder"),
        ("bulk_move_emails", "source_folder"),
    ]:
        description = tools[name].parameters["properties"][field]["description"]
        assert "slash path" in description, (name, field)
        assert "ambiguous" in description.lower(), (name, field)

    for name in ("list_emails", "search_emails", "filter_emails"):
        summary = tools[name].output_schema["$defs"]["MessageSummary"]["properties"]
        assert "parent_folder_id" in summary, name
        assert "resolved_folder_id" in tools[name].output_schema["properties"], name

    assert "resolved_destination_folder_id" in tools["move_email"].output_schema["properties"]
    bulk_output = tools["bulk_move_emails"].output_schema["properties"]
    assert {"resolved_destination_folder_id", "resolved_source_folder_id"} <= set(bulk_output)

    # Destructive tools keep their original, unresolved contracts.
    for name in ("bulk_trash_emails", "bulk_delete_emails"):
        description = tools[name].parameters["properties"]["folder"].get("description", "")
        assert "slash path" not in description, name
    assert "slash path" not in tools["delete_folder"].parameters["properties"]["folder_id"].get(
        "description", ""
    )


@pytest.mark.asyncio
async def test_child_listing_graph_error_propagates_unwrapped() -> None:
    from mcp_microsoft.graph import GraphRequestError, graph_error_from_response

    class FailingGraph(FakeGraph):
        async def get(self, path: str, params: dict | None = None):
            if "fld-archive/childFolders" in path:
                request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/x")
                raise graph_error_from_response(
                    httpx.Response(
                        403,
                        request=request,
                        json={"error": {"code": "ErrorAccessDenied", "message": "Denied."}},
                    )
                )
            return await super().get(path, params)

    with pytest.raises(GraphRequestError, match="ErrorAccessDenied"):
        await walk_mail_folders(FailingGraph(), recursive=True)


@pytest.mark.asyncio
async def test_truncated_search_never_returns_a_guessed_unique_match(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    # With a tiny request budget only part of the tree is listed: "Reports"
    # has one visible match but another one sits in the unlisted part.
    monkeypatch.setattr(mail_folders, "MAX_GRAPH_REQUESTS", 5)

    with pytest.raises(ToolError, match="cut short") as exc_info:
        await resolve_mail_folder(FakeGraph(), "Reports")
    assert "Inbox/Reports" in str(exc_info.value)

    # Path resolution: the top-level listing is cut by the folder limit, yet
    # the path still matches; a hidden same-named top-level folder could
    # exist, so the match is refused rather than guessed.
    monkeypatch.setattr(mail_folders, "MAX_GRAPH_REQUESTS", 300)
    monkeypatch.setattr(mail_folders, "MAX_FOLDERS_LIMIT", 4)
    with pytest.raises(ToolError, match="matched Inbox/Projects, but the folder search was cut short"):
        await resolve_mail_folder(FakeGraph(), "Inbox/Projects")


@pytest.mark.asyncio
async def test_bulk_move_with_truncated_source_search_moves_nothing(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(mail_folders, "MAX_GRAPH_REQUESTS", 5)
    graph = FakeGraph(messages=[{"id": "m1"}])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    with pytest.raises(ToolError, match="cut short"):
        await mail.bulk_move_emails(
            mail.BulkMoveEmailsInput(source_folder="Reports", destination_folder="archive")
        )

    assert all(method != "BATCH" for method, _path, _ in graph.calls)


# ---------------------------------------------------------------------------
# Review follow-ups: destructive folder arguments and batch error text
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
@pytest.mark.parametrize("folder", ["..", "../messages", "Inbox/Projects", "a?b", "x%2F..", "a#b"])
@pytest.mark.parametrize("tool", ["bulk_trash_emails", "bulk_delete_emails"])
async def test_destructive_bulk_folder_rejects_path_altering_values_before_any_call(
    monkeypatch: pytest.MonkeyPatch, tool: str, folder: str
) -> None:
    graph = FakeGraph(messages=[{"id": "m1"}])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)
    model = mail.BulkTrashEmailsInput if tool == "bulk_trash_emails" else mail.BulkDeleteEmailsInput

    with pytest.raises(ToolError, match="do not resolve folder names or paths"):
        await getattr(mail, tool)(model(folder=folder, confirm=True))

    assert graph.calls == []


@pytest.mark.asyncio
async def test_destructive_bulk_folder_accepts_well_known_names_and_ids_unresolved(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = FakeGraph(messages=[{"id": "m1"}])
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    async def granted(**_kwargs):
        from mcp_microsoft.common.confirmation import ConfirmationGranted

        return ConfirmationGranted()

    monkeypatch.setattr(mail, "_bulk_confirmation", granted)

    await mail.bulk_trash_emails(mail.BulkTrashEmailsInput(folder="JunkEmail", confirm=True))
    await mail.bulk_trash_emails(mail.BulkTrashEmailsInput(folder=LONG_ID, confirm=True))

    message_paths = [path for path in graph.paths() if path.endswith("/messages")]
    assert message_paths == [
        "/me/mailFolders/junkemail/messages",
        f"/me/mailFolders/{LONG_ID}/messages",
    ]
    # No folder listing: destructive tools never resolve names.
    assert not any(path.endswith("/childFolders") or path == "/me/mailFolders" for path in graph.paths())


@pytest.mark.asyncio
@pytest.mark.parametrize("folder_id", ["..", "../../me", "Inbox/Projects", "id?x=1"])
async def test_delete_folder_rejects_path_altering_ids(
    monkeypatch: pytest.MonkeyPatch, folder_id: str
) -> None:
    class RecordingGraph:
        calls: list[str] = []

        async def delete(self, path: str) -> None:
            self.calls.append(path)

    graph = RecordingGraph()
    monkeypatch.setattr(folders, "get_graph", lambda _profile: graph)

    with pytest.raises(ToolError, match="do not resolve folder names or paths"):
        await folders.delete_folder(folders.DeleteFolderInput(folder_id=folder_id))
    assert graph.calls == []


@pytest.mark.asyncio
async def test_bulk_move_batch_item_errors_are_sanitized(monkeypatch: pytest.MonkeyPatch) -> None:
    class FailingBatchGraph(FakeGraph):
        async def batch(self, requests: list[dict]):
            self.calls.append(("BATCH", "/$batch", requests))
            return [
                {
                    "id": request["id"],
                    "status": 404,
                    "body": {
                        "error": {
                            "code": "ErrorItemNotFound",
                            "message": (
                                f"Message {request['url'].split('/')[3]} for owner@contoso.com "
                                "was not found."
                            ),
                        }
                    },
                }
                for request in requests
            ]

    graph = FailingBatchGraph()
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.bulk_move_emails(
        mail.BulkMoveEmailsInput(message_ids=["AAMkSecretMessage1"], destination_folder="archive")
    )

    failure = result.failures[0]
    assert failure.code == "ErrorItemNotFound"
    assert "AAMkSecretMessage1" not in failure.error
    assert "owner@contoso.com" not in failure.error
    assert "was not found" in failure.error


@pytest.mark.asyncio
async def test_non_graph_batch_exception_text_is_not_returned(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class BrokenBatchGraph(FakeGraph):
        async def batch(self, requests: list[dict]):
            raise RuntimeError("token cache at C:/secret/path for someone@contoso.com")

    graph = BrokenBatchGraph()
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)

    result = await mail.bulk_move_emails(
        mail.BulkMoveEmailsInput(message_ids=["m1"], destination_folder="archive")
    )

    assert result.failures[0].error == "Batch request failed (RuntimeError)."


@pytest.mark.asyncio
async def test_destructive_and_reference_descriptions_state_their_rules() -> None:
    tools = await _tools()

    for name in ("bulk_trash_emails", "bulk_delete_emails"):
        description = tools[name].parameters["properties"]["folder"]["description"]
        assert "never resolve folder names or paths" in description, name
    assert "not resolved" in tools["delete_folder"].parameters["properties"]["folder_id"]["description"]
    move = tools["move_email"].parameters["properties"]["destination_folder"]["description"]
    assert "well-known name always means that system folder" in move


@pytest.mark.asyncio
async def test_delete_email_message_id_cannot_reach_folder_permanent_delete(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """``../mailFolders/<id>`` would normalise to the folder-level permanentDelete."""
    from mcp_microsoft.graph import GraphClient
    import mcp_microsoft.graph as graph_module

    sent: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        sent.append(request)
        return httpx.Response(204)

    class _Token:
        async def get_access_token(self) -> str:
            return "token"

    client = httpx.AsyncClient(transport=httpx.MockTransport(handler), timeout=5.0)
    monkeypatch.setattr(graph_module, "_request_client", client)
    graph = GraphClient(token_provider=_Token())
    monkeypatch.setattr(mail, "get_graph", lambda _profile: graph)
    try:
        with pytest.raises(ToolError, match="'.' or '..' segments"):
            await mail.delete_email(mail.DeleteEmailInput(message_id=f"../mailFolders/{LONG_ID}"))
    finally:
        await client.aclose()
    assert sent == []
