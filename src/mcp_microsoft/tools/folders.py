"""
Mail folder tools for mcp-microsoft.

All tools use the Microsoft Graph API via the async graph client.

Implemented:
  - list_folders
  - create_folder
  - delete_folder
"""

from __future__ import annotations

from pydantic import Field

from mcp_microsoft.common.mail_folders import (
    DEFAULT_MAX_FOLDERS,
    FOLDER_REFERENCE_DESCRIPTION,
    MAX_FOLDERS_LIMIT,
    require_destructive_folder_reference,
    resolve_optional_mail_folder,
    safe_folder_path_segment,
    walk_mail_folders,
)
from mcp_microsoft.common.request_model import ToolRequestModel
from mcp_microsoft.common.tooling import DESTRUCTIVE_TOOL, READ_ONLY_TOOL, WRITE_TOOL, register_tool
from mcp_microsoft.feature_flags import is_deletion_disabled
from mcp_microsoft.graph import get_graph
from mcp_microsoft.graph_types import GraphMailFolder
from mcp_microsoft.models import (
    CreateFolderResponse,
    DeleteFolderResponse,
    ListFoldersResponse,
    MailFolderInfo,
)

# ---------------------------------------------------------------------------
# list_folders
# ---------------------------------------------------------------------------

class ListFoldersInput(ToolRequestModel):
    include_child_folders: bool = Field(
        default=False,
        description=(
            "When true, list the whole folder tree (every depth). When false, list "
            "only top-level folders."
        ),
    )
    max_folders: int = Field(
        default=DEFAULT_MAX_FOLDERS,
        ge=1,
        le=MAX_FOLDERS_LIMIT,
        description=(
            f"Maximum number of folders to return (1-{MAX_FOLDERS_LIMIT}). The response "
            "sets truncated=true when the mailbox has more."
        ),
    )
    profile: str | None = None


class CreateFolderInput(ToolRequestModel):
    display_name: str
    parent_folder_id: str | None = Field(
        default=None,
        description=(
            "Parent folder. Omit to create a top-level folder. "
            + FOLDER_REFERENCE_DESCRIPTION
        ),
    )
    profile: str | None = None


class DeleteFolderInput(ToolRequestModel):
    folder_id: str = Field(
        description=(
            "Opaque Graph folder ID from list_folders. Display names and paths are not "
            "resolved for this destructive operation."
        ),
    )
    profile: str | None = None


async def list_folders(params: ListFoldersInput) -> ListFoldersResponse:
    """
    List mail folders in the mailbox, optionally the whole folder tree.

    Top-level folders are always paginated to the end. With
    include_child_folders=true every level below is listed too (Graph has no
    single call for the whole tree, so each folder's children are fetched
    separately and paginated). Hidden folders are not included, matching
    Microsoft Graph's default.

    The walk is bounded: at most max_folders folders, 300 Graph requests and
    32 levels. When a bound stops it, truncated is true and truncation_reason
    says which; shallower levels are always complete before deeper ones.
    Read-only; requires a delegated Graph mail permission (this server
    requests Mail.ReadWrite).

    Well-known folder names accepted by other tools:
        inbox, sentitems, drafts, deleteditems, junkemail, archive, outbox,
        msgfolderroot, and the rest of Graph's well-known name table.

    Args:
        include_child_folders: When True, list folders at every depth.
            Defaults to False (top-level only).
        max_folders: Maximum folders to return (1-1000, default 500).
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Folders in tree order (each folder followed by its subfolders), each
        with id, path (usable as a folder argument by the mail tools),
        parent_folder_id, depth and counts, plus truncation status.
    """
    g = get_graph(params.profile)
    walk = await walk_mail_folders(
        g,
        recursive=params.include_child_folders,
        max_folders=params.max_folders,
    )

    items = [
        MailFolderInfo(
            id=node.id,
            display_name=node.display_name,
            display_label=(
                f"{'  ' * node.depth}└ {node.display_name}" if node.depth else node.display_name
            ),
            path=node.path,
            parent_folder_id=node.parent_folder_id,
            depth=node.depth,
            unread_count=node.unread_item_count,
            total_count=node.total_item_count,
            child_folder_count=node.child_folder_count,
            is_child=node.depth > 0,
        )
        for node in walk.folders
    ]

    return ListFoldersResponse(
        count=len(items),
        include_child_folders=params.include_child_folders,
        folders=items,
        truncated=walk.truncated,
        truncation_reason=walk.truncation_reason,
    )


# ---------------------------------------------------------------------------
# create_folder
# ---------------------------------------------------------------------------


async def create_folder(
    params: CreateFolderInput,
) -> CreateFolderResponse:
    """
    Create a new mail folder in the mailbox (not OneDrive — use create_drive_folder for files).

    Args:
        display_name: The name for the new folder.
        parent_folder_id: Optional parent folder: a well-known name (e.g.
            'inbox'), a folder ID, a slash path such as 'Inbox/Projects', or an
            exact display name. Ambiguous or unknown names fail without
            creating anything. When omitted, the folder is created at the top
            level of the mailbox (under the root).
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured folder creation confirmation, including the folder ID the
        parent resolved to.
    """
    g = get_graph(params.profile)
    payload = {"displayName": params.display_name}

    parent = await resolve_optional_mail_folder(g, params.parent_folder_id)
    if parent is not None:
        raw_result = await g.post(
            f"/me/mailFolders/{safe_folder_path_segment(parent.folder_id)}/childFolders",
            json=payload,
        )
    else:
        raw_result = await g.post("/me/mailFolders", json=payload)
    result = GraphMailFolder.model_validate(raw_result or {})

    return CreateFolderResponse(
        success=True,
        action="create_folder",
        folder_id=result.id or "unknown",
        display_name=result.display_name or params.display_name,
        parent_folder_id=params.parent_folder_id,
        resolved_parent_folder_id=parent.folder_id if parent is not None else None,
    )


# ---------------------------------------------------------------------------
# delete_folder
# ---------------------------------------------------------------------------


async def delete_folder(params: DeleteFolderInput) -> DeleteFolderResponse:
    """
    Delete a mail folder and all its contents.

    WARNING: This action is permanent. All messages and sub-folders inside
    the deleted folder are also permanently removed. Unlike deleting individual
    messages, the folder and its contents are NOT moved to Deleted Items first —
    they are immediately and irreversibly destroyed. Well-known system folders
    (inbox, drafts, sentitems, etc.) cannot be deleted via this API.

    Args:
        folder_id: The opaque Graph ID of the folder to delete. This is NOT a
            display name or well-known name — use list_folders first to obtain
            the folder ID by its display name.
        profile: Microsoft 365 profile to use. Omit to use the default profile.

    Returns:
        Structured delete confirmation.
    """
    folder_segment = require_destructive_folder_reference(params.folder_id, argument="folder_id")
    g = get_graph(params.profile)
    await g.delete(f"/me/mailFolders/{folder_segment}")
    return DeleteFolderResponse(
        success=True,
        action="delete_folder",
        folder_id=params.folder_id,
        irreversible=True,
    )


def register(server) -> None:
    """Register all folder tools with the given FastMCP server instance."""
    register_tool(server, list_folders, annotations=READ_ONLY_TOOL)
    register_tool(server, create_folder, annotations=WRITE_TOOL)
    if not is_deletion_disabled():
        register_tool(server, delete_folder, annotations=DESTRUCTIVE_TOOL)
