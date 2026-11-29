"""Mail folder tree walking and folder-reference resolution.

One module owns how a caller-supplied folder reference becomes the value a
Graph request uses, so every mail tool accepts the same forms:

1. **Well-known name** (``inbox``, ``sentitems``, ... from the documented
   table, case-insensitive). Used as-is; no Graph call. Well-known names work
   regardless of the mailbox locale, and take precedence over a custom folder
   with the same display name (as Graph's own ``destinationId`` does); such a
   folder is addressed by path or ID.
2. **Folder ID** (64+ characters of ``A-Z a-z 0-9 _ - = +``, the shape of
   Exchange/Outlook folder IDs). Used as-is; no Graph call.
3. **Slash path** (``Inbox/Projects/2026``): absolute from the mailbox root,
   each segment matched case-insensitively against display names. The first
   segment may also be a well-known name (``inbox/Projects``) because default
   folder display names are localised. A literal ``/`` inside a folder name is
   written ``\\/`` and a literal backslash ``\\\\``; ``list_folders`` emits
   paths in the same form, so they can be copied back verbatim.
4. **Exact display name** (one segment, case-insensitive) anywhere in the
   folder tree, found with a bounded recursive walk.

More than one match raises a ``ToolError`` listing the candidate paths; no
match raises a ``ToolError`` too. Nothing is cached: in http mode one
GraphClient serves every user, and folder trees change.

Every value this module hands back for use in a request path is either a
well-known name or matches the folder-ID character set (no ``/``, ``.``,
``?``, ``#``, ``%`` or ``\\``), including IDs returned by Graph, so a resolved
value can never alter the request path.

Graph references (v1.0): ``GET /me/mailFolders`` lists only the root's
children (default page size 10, ``@odata.nextLink`` paging, hidden folders
excluded); every child folder must be traversed separately with
``GET /me/mailFolders/{id}/childFolders``.
"""

from __future__ import annotations

import asyncio
import re
from typing import Any, Literal

import httpx
from fastmcp.exceptions import ToolError
from pydantic import BaseModel, Field

from mcp_microsoft.graph import GRAPH_BASE
from mcp_microsoft.graph_types import GraphMailFolder, parse_graph_collection

# Microsoft Learn, mailFolder resource type, "Well-known folder names".
WELL_KNOWN_MAIL_FOLDERS: frozenset[str] = frozenset(
    {
        "archive",
        "clutter",
        "conflicts",
        "conversationhistory",
        "deleteditems",
        "drafts",
        "inbox",
        "junkemail",
        "localfailures",
        "msgfolderroot",
        "outbox",
        "recoverableitemsdeletions",
        "scheduled",
        "searchfolders",
        "sentitems",
        "serverfailures",
        "syncissues",
    }
)

_FOLDER_ID_PATTERN = re.compile(r"^[A-Za-z0-9_=+-]{64,512}$")
_SAFE_PATH_SEGMENT = re.compile(r"^[A-Za-z0-9_=+-]{1,512}$")

FOLDER_SELECT = (
    "id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount"
)
_PAGE_SIZE = 100

DEFAULT_MAX_FOLDERS = 500
MAX_FOLDERS_LIMIT = 1_000
MAX_FOLDER_DEPTH = 32
MAX_GRAPH_REQUESTS = 300
# Exchange allows 4 concurrent requests per app per mailbox; leave headroom
# for the caller's other in-flight calls.
_CHILD_LISTING_CONCURRENCY = 3
_MAX_LISTED_CANDIDATES = 10
_MAX_REFERENCE_LENGTH = 2_048

FolderReferenceKind = Literal["well_known", "id", "path", "display_name"]

FOLDER_REFERENCE_DESCRIPTION = (
    "Folder as a well-known name (inbox, sentitems, drafts, deleteditems, junkemail, "
    "archive, ...), a folder ID, a slash path from the mailbox root such as "
    "'Inbox/Projects/2026' (the first segment may be a well-known name; write a "
    r"literal '/' in a name as '\/'), or an exact display name (case-insensitive). "
    "Ambiguous or unknown names fail with the candidate paths instead of guessing; "
    "names and paths cost Graph lookups, well-known names and IDs do not. "
    "A well-known name always means that system folder, even if a custom folder has "
    "the same display name; address such a custom folder by its path or folder ID."
)

DESTRUCTIVE_FOLDER_DESCRIPTION = (
    "A well-known folder name (inbox, junkemail, deleteditems, ...) or a folder ID from "
    "list_folders only: destructive operations never resolve folder names or paths."
)


class MailFolderNode(BaseModel):
    """One folder found by :func:`walk_mail_folders`."""

    id: str
    display_name: str = ""
    parent_folder_id: str = ""
    path: str
    depth: int = Field(ge=0)
    child_folder_count: int = 0
    total_item_count: int = 0
    unread_item_count: int = 0


class MailFolderWalk(BaseModel):
    """Folders in pre-order (each parent followed by its subtree)."""

    folders: list[MailFolderNode] = Field(default_factory=list)
    truncated: bool = False
    truncation_reason: str | None = None


class ResolvedMailFolder(BaseModel):
    """A caller folder reference resolved to a request-safe Graph value."""

    reference: str
    folder_id: str = Field(
        description="Well-known name or folder ID, safe for a request path or destinationId."
    )
    kind: FolderReferenceKind
    path: str | None = None


# ---------------------------------------------------------------------------
# Path syntax
# ---------------------------------------------------------------------------


def escape_folder_name(name: str) -> str:
    """Escape one display name for use as a path segment."""
    return name.replace("\\", "\\\\").replace("/", "\\/")


def join_folder_path(parent_path: str, name: str) -> str:
    segment = escape_folder_name(name)
    return f"{parent_path}/{segment}" if parent_path else segment


def parse_folder_path(reference: str) -> tuple[list[str], bool]:
    """Split a folder reference into unescaped segments.

    Returns ``(segments, is_path)`` where *is_path* is true when the
    reference contained an unescaped ``/``. One leading ``/`` is allowed
    (``/Inbox/Projects`` equals ``Inbox/Projects``); empty segments are
    rejected.
    """
    text = reference[1:] if reference.startswith("/") else reference
    is_path = reference.startswith("/")
    segments: list[str] = []
    current: list[str] = []
    index = 0
    while index < len(text):
        character = text[index]
        if character == "\\" and index + 1 < len(text) and text[index + 1] in "/\\":
            current.append(text[index + 1])
            index += 2
            continue
        if character == "/":
            is_path = True
            segments.append("".join(current))
            current = []
        else:
            current.append(character)
        index += 1
    segments.append("".join(current))
    if any(not segment.strip() for segment in segments):
        raise ToolError(
            f"Folder path {reference!r} has an empty segment. Separate folder names "
            "with a single '/', and write a literal '/' inside a name as '\\/'."
        )
    return [segment.strip() for segment in segments], is_path


# ---------------------------------------------------------------------------
# Request-path safety and Graph paging
# ---------------------------------------------------------------------------


def safe_folder_path_segment(folder_id: str) -> str:
    """Return *folder_id* if it cannot alter a request path, else fail closed."""
    if folder_id.casefold() in WELL_KNOWN_MAIL_FOLDERS or _SAFE_PATH_SEGMENT.fullmatch(folder_id):
        return folder_id
    raise ToolError(
        "Microsoft Graph returned a mail folder ID with unexpected characters; "
        "refusing to use it in a request."
    )


def require_destructive_folder_reference(reference: str, *, argument: str) -> str:
    """Validate a folder argument of a destructive tool, without resolving it.

    Destructive tools (``delete_folder``, folder-wide ``bulk_trash_emails`` and
    ``bulk_delete_emails``) never resolve names or paths: a wrong match there
    destroys or moves mail. They take a well-known name or a folder ID only,
    and the value must not be able to alter the request path (``..``, ``/``,
    ``?``, ``%`` and similar fail closed before any Graph call).
    """
    value = reference.strip()
    if value.casefold() in WELL_KNOWN_MAIL_FOLDERS:
        return value.casefold()
    if _SAFE_PATH_SEGMENT.fullmatch(value):
        return value
    raise ToolError(
        f"{argument} must be a well-known folder name or a folder ID from list_folders. "
        "Destructive tools do not resolve folder names or paths."
    )


def _relative_next_link(next_link: Any) -> str | None:
    """Turn an ``@odata.nextLink`` back into a Graph-relative path, or None."""
    if not isinstance(next_link, str):
        return None
    prefix = f"{GRAPH_BASE}/"
    if not next_link[: len(prefix)].casefold() == prefix.casefold():
        return None
    relative = next_link[len(GRAPH_BASE):]
    if "#" in relative:
        return None
    return relative


class _RequestBudget:
    def __init__(self, limit: int) -> None:
        self.remaining = limit

    def take(self) -> bool:
        if self.remaining <= 0:
            return False
        self.remaining -= 1
        return True


_REASON_FOLDER_LIMIT = "folder limit reached"
_REASON_REQUEST_BUDGET = "Graph request budget exhausted"
_REASON_DEPTH = f"folders nested deeper than {MAX_FOLDER_DEPTH} levels were not listed"
_REASON_BAD_LINK = "Microsoft Graph returned an unexpected continuation link"


async def _list_folder_collection(
    g: Any,
    path: str,
    *,
    budget: _RequestBudget,
    limit: int,
) -> tuple[list[GraphMailFolder], str | None]:
    """List one folder collection, following ``@odata.nextLink`` within bounds.

    Returns ``(folders, truncation_reason)``.
    """
    folders: list[GraphMailFolder] = []
    next_path: str | None = path
    params: dict[str, Any] | None = {"$top": _PAGE_SIZE, "$select": FOLDER_SELECT}
    while next_path is not None:
        if len(folders) >= limit:
            return folders[:limit], _REASON_FOLDER_LIMIT
        if not budget.take():
            return folders, _REASON_REQUEST_BUDGET
        result = await g.get(next_path, params=params)
        result = result if isinstance(result, dict) else {}
        folders.extend(parse_graph_collection(result, GraphMailFolder))
        raw_link = result.get("@odata.nextLink")
        if not raw_link:
            break
        next_path = _relative_next_link(raw_link)
        if next_path is None:
            return folders[:limit], _REASON_BAD_LINK
        params = None  # the continuation link carries the query
    if len(folders) > limit:
        return folders[:limit], _REASON_FOLDER_LIMIT
    return folders, None


def _children_path(folder_id: str) -> str:
    return f"/me/mailFolders/{safe_folder_path_segment(folder_id)}/childFolders"


def _node(folder: GraphMailFolder, *, parent: MailFolderNode | None) -> MailFolderNode:
    return MailFolderNode(
        id=safe_folder_path_segment(folder.id),
        display_name=folder.display_name,
        parent_folder_id=folder.parent_folder_id or (parent.id if parent else ""),
        path=join_folder_path(parent.path if parent else "", folder.display_name),
        depth=parent.depth + 1 if parent else 0,
        child_folder_count=folder.child_folder_count or 0,
        total_item_count=folder.total_item_count or 0,
        unread_item_count=folder.unread_item_count or 0,
    )


async def walk_mail_folders(
    g: Any,
    *,
    recursive: bool,
    max_folders: int = DEFAULT_MAX_FOLDERS,
) -> MailFolderWalk:
    """List the mailbox's folders, optionally the whole tree, within bounds.

    Top-level folders are listed first (paginated); with *recursive*, child
    folders are then listed breadth-first, so when a bound is hit the
    shallower levels are complete. Bounds: *max_folders* (at most
    ``MAX_FOLDERS_LIMIT``), ``MAX_GRAPH_REQUESTS`` Graph calls,
    ``MAX_FOLDER_DEPTH`` levels, and ``_CHILD_LISTING_CONCURRENCY`` child
    listings in flight. A cut walk says so in ``truncated`` and
    ``truncation_reason``.
    """
    max_folders = max(1, min(max_folders, MAX_FOLDERS_LIMIT))
    budget = _RequestBudget(MAX_GRAPH_REQUESTS)
    truncation: str | None = None

    top_level, truncation = await _list_folder_collection(
        g, "/me/mailFolders", budget=budget, limit=max_folders
    )
    roots: list[MailFolderNode] = []
    seen: set[str] = set()
    for folder in top_level:
        if folder.id and folder.id not in seen:
            seen.add(folder.id)
            roots.append(_node(folder, parent=None))

    children: dict[str, list[MailFolderNode]] = {}
    total = len(roots)
    frontier = [node for node in roots if node.child_folder_count > 0] if recursive else []
    semaphore = asyncio.Semaphore(_CHILD_LISTING_CONCURRENCY)

    async def list_children(parent: MailFolderNode, limit: int):
        async with semaphore:
            return await _list_folder_collection(
                g, _children_path(parent.id), budget=budget, limit=limit
            )

    while frontier and truncation is None:
        if frontier[0].depth + 1 >= MAX_FOLDER_DEPTH:
            truncation = _REASON_DEPTH
            break
        remaining = max_folders - total
        if remaining <= 0:
            truncation = _REASON_FOLDER_LIMIT
            break
        tasks = [
            asyncio.ensure_future(list_children(parent, remaining)) for parent in frontier
        ]
        try:
            results = await asyncio.gather(*tasks)
        except BaseException:
            # Stop sibling listings (no Graph calls after the tool failed) but
            # re-raise the original error: a TaskGroup would wrap it in an
            # ExceptionGroup, which http-mode masking would then hide.
            for task in tasks:
                task.cancel()
            raise
        next_frontier: list[MailFolderNode] = []
        for parent, (child_folders, child_truncation) in zip(frontier, results):
            if child_truncation is not None and truncation is None:
                truncation = child_truncation
            for folder in child_folders:
                if not folder.id or folder.id in seen:
                    continue
                if total >= max_folders:
                    truncation = _REASON_FOLDER_LIMIT
                    break
                seen.add(folder.id)
                node = _node(folder, parent=parent)
                children.setdefault(parent.id, []).append(node)
                total += 1
                if node.child_folder_count > 0:
                    next_frontier.append(node)
        frontier = next_frontier

    ordered: list[MailFolderNode] = []
    stack = list(reversed(roots))
    while stack:
        node = stack.pop()
        ordered.append(node)
        stack.extend(reversed(children.get(node.id, [])))

    return MailFolderWalk(
        folders=ordered,
        truncated=truncation is not None,
        truncation_reason=truncation,
    )


# ---------------------------------------------------------------------------
# Resolution
# ---------------------------------------------------------------------------


def _same_name(left: str, right: str) -> bool:
    """Case-insensitive display-name equality (path segments are trimmed)."""
    return left.strip().casefold() == right.strip().casefold()


def _ambiguous(reference: str, paths: list[str]) -> ToolError:
    shown = sorted(paths)[:_MAX_LISTED_CANDIDATES]
    more = len(paths) - len(shown)
    listing = "; ".join(shown) + (f"; and {more} more" if more > 0 else "")
    return ToolError(
        f"Folder {reference!r} is ambiguous: it matches {len(paths)} folders ({listing}). "
        "Pass the full path or the folder ID from list_folders(include_child_folders=true)."
    )


def _incomplete(reference: str, paths: list[str], truncated: str) -> ToolError:
    """A match was found, but the search did not see every folder.

    Returning the one match would be a guess: a same-named folder may sit in
    the part that was not listed, and a move would then act on the wrong
    folder. Fail closed and ask for an unambiguous reference instead.
    """
    shown = "; ".join(sorted(paths)[:_MAX_LISTED_CANDIDATES])
    return ToolError(
        f"Folder {reference!r} matched {shown}, but the folder search was cut short "
        f"({truncated}), so other folders with the same name may exist. Pass the "
        "folder ID from list_folders, or a full path, instead."
    )


def _not_found(reference: str, detail: str, truncated: str | None) -> ToolError:
    message = f"No mail folder matches {reference!r}: {detail}."
    if truncated:
        message += (
            f" The folder search was cut short ({truncated}); pass the folder path "
            "or ID instead."
        )
    message += (
        " Use list_folders(include_child_folders=true) to see folder paths and IDs, "
        "or a well-known name such as 'inbox' or 'archive'."
    )
    return ToolError(message)


async def _well_known_node(g: Any, name: str) -> MailFolderNode | None:
    try:
        raw = await g.get(
            f"/me/mailFolders/{name}",
            params={"$select": FOLDER_SELECT},
        )
    except httpx.HTTPStatusError as exc:
        if exc.response is not None and exc.response.status_code == 404:
            return None  # e.g. no archive folder in this mailbox
        raise
    folder = GraphMailFolder.model_validate(raw or {})
    if not folder.id:
        return None
    return _node(folder, parent=None)


async def _resolve_path(
    g: Any, reference: str, segments: list[str]
) -> ResolvedMailFolder:
    budget = _RequestBudget(MAX_GRAPH_REQUESTS)
    first = segments[0]
    top_level, truncation = await _list_folder_collection(
        g, "/me/mailFolders", budget=budget, limit=MAX_FOLDERS_LIMIT
    )
    candidates: dict[str, MailFolderNode] = {}
    for folder in top_level:
        if folder.id and _same_name(folder.display_name, first):
            node = _node(folder, parent=None)
            candidates.setdefault(node.id, node)
    if first.casefold() in WELL_KNOWN_MAIL_FOLDERS:
        well_known = await _well_known_node(g, first.casefold())
        if well_known is not None:
            candidates.setdefault(well_known.id, well_known)
    if not candidates:
        raise _not_found(reference, f"no top-level folder named {first!r}", truncation)

    for segment in segments[1:]:
        next_candidates: dict[str, MailFolderNode] = {}
        for parent in list(candidates.values())[:_MAX_LISTED_CANDIDATES]:
            child_folders, child_truncation = await _list_folder_collection(
                g, _children_path(parent.id), budget=budget, limit=MAX_FOLDERS_LIMIT
            )
            truncation = truncation or child_truncation
            for folder in child_folders:
                if folder.id and _same_name(folder.display_name, segment):
                    node = _node(folder, parent=parent)
                    next_candidates.setdefault(node.id, node)
        if not next_candidates:
            under = " or ".join(sorted(node.path for node in candidates.values()))
            raise _not_found(
                reference, f"no folder named {segment!r} under {under}", truncation
            )
        candidates = next_candidates

    if len(candidates) > 1:
        raise _ambiguous(reference, [node.path for node in candidates.values()])
    if truncation is not None:
        raise _incomplete(reference, [node.path for node in candidates.values()], truncation)
    match = next(iter(candidates.values()))
    return ResolvedMailFolder(reference=reference, folder_id=match.id, kind="path", path=match.path)


async def _resolve_display_name(g: Any, reference: str, name: str) -> ResolvedMailFolder:
    walk = await walk_mail_folders(g, recursive=True, max_folders=MAX_FOLDERS_LIMIT)
    matches = [
        node
        for node in walk.folders
        if _same_name(node.display_name, name) or node.id == reference
    ]
    if not matches:
        raise _not_found(reference, "no folder has that name", walk.truncation_reason)
    if len(matches) > 1:
        raise _ambiguous(reference, [node.path for node in matches])
    if walk.truncation_reason is not None:
        raise _incomplete(reference, [node.path for node in matches], walk.truncation_reason)
    match = matches[0]
    return ResolvedMailFolder(
        reference=reference, folder_id=match.id, kind="display_name", path=match.path
    )


def classify_without_graph(reference: str) -> ResolvedMailFolder | None:
    """Resolve well-known names and folder IDs without any Graph call."""
    folded = reference.casefold()
    if folded in WELL_KNOWN_MAIL_FOLDERS:
        return ResolvedMailFolder(reference=reference, folder_id=folded, kind="well_known")
    if _FOLDER_ID_PATTERN.fullmatch(reference):
        return ResolvedMailFolder(reference=reference, folder_id=reference, kind="id")
    return None


async def resolve_mail_folder(g: Any, reference: str) -> ResolvedMailFolder:
    """Resolve a caller folder reference (see the module docstring for forms).

    Raises:
        ToolError: the reference is empty, malformed, ambiguous, or matches no
            folder. Graph failures propagate as ``GraphRequestError``.
    """
    reference = reference.strip()
    if not reference:
        raise ToolError("Folder must not be empty.")
    if len(reference) > _MAX_REFERENCE_LENGTH:
        raise ToolError(f"Folder reference is longer than {_MAX_REFERENCE_LENGTH} characters.")
    if any(ord(character) < 0x20 or ord(character) == 0x7F for character in reference):
        raise ToolError("Folder reference must not contain control characters.")

    resolved = classify_without_graph(reference)
    if resolved is not None:
        return resolved

    segments, is_path = parse_folder_path(reference)
    if is_path:
        return await _resolve_path(g, reference, segments)
    return await _resolve_display_name(g, reference, segments[0])


async def resolve_optional_mail_folder(
    g: Any, reference: str | None
) -> ResolvedMailFolder | None:
    if reference is None or not reference.strip():
        return None
    return await resolve_mail_folder(g, reference)
