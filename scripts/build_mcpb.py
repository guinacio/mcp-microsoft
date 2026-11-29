"""Build the two MCPB bundles attached to every GitHub release.

    python scripts/build_mcpb.py [--ref REF] [--out DIR]

Produces, from the files tracked at REF (default ``HEAD``):

- ``mcp-microsoft.mcpb``: the repository ``manifest.json`` as-is.
- ``mcp-microsoft-nodelete.mcpb``: the same code with a derived manifest that
  never registers permanent-delete tools (see :func:`derive_nodelete_manifest`).

The sources come from ``git archive``, so untracked or uncommitted files never
end up in a bundle. Packing uses the pinned ``@anthropic-ai/mcpb`` CLI through
``npx`` (Node.js required). The SHA-256 of each bundle is printed at the end.

Standard library only, so it runs with any Python 3.11+ without the project
environment.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import shutil
import subprocess
import sys
import tarfile
import tempfile
from pathlib import Path
from typing import Any

MCPB_CLI = "@anthropic-ai/mcpb@2.1.2"
REPO_ROOT = Path(__file__).resolve().parent.parent

# Tools the server stops registering when MCP_DISABLE_DELETION_TOOLS is true.
# tests/test_build_mcpb.py pins this set to the server's actual behaviour.
PERMANENT_DELETE_TOOLS: frozenset[str] = frozenset(
    {
        "delete_email",
        "bulk_delete_emails",
        "delete_event",
        "delete_contact",
        "delete_folder",
        "delete_drive_item",
        "delete_list_item",
        "remove_ms_profile",
    }
)

NODELETE_NAME = "mcp-microsoft-nodelete"
NODELETE_DISPLAY_NAME = "Microsoft 365 (No Delete)"
NODELETE_DESCRIPTION = (
    "Mail, Calendar, OneDrive, SharePoint, Contacts, and Teams via Microsoft Graph API. "
    "Permanent-delete tools are disabled in this build; only recoverable variants "
    "(e.g. trash_email) are exposed."
)
_CONTACTS_LINE = "List, search, create, update, and delete contacts; manage contact folders and photos"
_CONTACTS_LINE_NODELETE = "List, search, create, update, and manage contact folders and photos"
_DELETION_TOGGLE = "disable_deletion_tools"
_DELETION_ENV = "MCP_DISABLE_DELETION_TOOLS"


class ManifestDriftError(RuntimeError):
    """The repository manifest no longer has the shape this script derives from."""


def derive_nodelete_manifest(manifest: dict[str, Any]) -> dict[str, Any]:
    """Return the no-delete variant of *manifest* (the input is not modified).

    - name, display name and description identify the variant, so it installs
      side by side with the main bundle;
    - the permanent-delete tools are removed from ``tools`` and the tool count
      in ``long_description`` is lowered to match;
    - ``MCP_DISABLE_DELETION_TOOLS`` is hard-coded to ``"true"`` and the
      user-facing toggle is removed, so it cannot be switched back on.

    Raises:
        ManifestDriftError: an expected manifest element is missing, so the
            variant would be wrong; update this function with the manifest.
    """
    derived = copy.deepcopy(manifest)
    tools = derived.get("tools", [])
    names = {tool.get("name") for tool in tools}
    missing = PERMANENT_DELETE_TOOLS - names
    if missing:
        raise ManifestDriftError(f"manifest tools lack permanent-delete tools {sorted(missing)}")

    long_description = derived.get("long_description", "")
    count = f"**{len(tools)} tools**"
    if count not in long_description:
        raise ManifestDriftError(
            f"long_description does not state {count} (the manifest lists {len(tools)} tools)"
        )
    if _CONTACTS_LINE not in long_description:
        raise ManifestDriftError("long_description lost the Contacts line this script rewrites")

    env = derived.get("server", {}).get("mcp_config", {}).get("env", {})
    if _DELETION_ENV not in env:
        raise ManifestDriftError(f"server.mcp_config.env lacks {_DELETION_ENV}")
    if _DELETION_TOGGLE not in derived.get("user_config", {}):
        raise ManifestDriftError(f"user_config lacks {_DELETION_TOGGLE}")

    derived["tools"] = [tool for tool in tools if tool.get("name") not in PERMANENT_DELETE_TOOLS]
    derived["name"] = NODELETE_NAME
    derived["display_name"] = NODELETE_DISPLAY_NAME
    derived["description"] = NODELETE_DESCRIPTION
    derived["long_description"] = long_description.replace(
        count, f"**{len(derived['tools'])} tools**"
    ).replace(_CONTACTS_LINE, _CONTACTS_LINE_NODELETE)
    env[_DELETION_ENV] = "true"
    del derived["user_config"][_DELETION_TOGGLE]
    return derived


def _export_tree(ref: str, destination: Path) -> None:
    archive = subprocess.run(
        ["git", "-C", str(REPO_ROOT), "archive", "--format=tar", ref],
        check=True,
        capture_output=True,
    ).stdout
    with tarfile.open(fileobj=io.BytesIO(archive)) as tar:
        tar.extractall(destination, filter="data")


def _pack(npx: str, source: Path, output: Path) -> None:
    subprocess.run([npx, "--yes", MCPB_CLI, "validate", str(source / "manifest.json")], check=True)
    subprocess.run([npx, "--yes", MCPB_CLI, "pack", str(source), str(output)], check=True)


def build(ref: str, out_dir: Path) -> list[Path]:
    npx = shutil.which("npx")
    if npx is None:
        raise SystemExit("npx not found: install Node.js to pack MCPB bundles.")
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="mcpb-build-") as temp:
        main_src = Path(temp) / "main"
        nodelete_src = Path(temp) / "nodelete"
        main_src.mkdir()
        _export_tree(ref, main_src)
        shutil.copytree(main_src, nodelete_src)

        manifest = json.loads((main_src / "manifest.json").read_text(encoding="utf-8"))
        nodelete = derive_nodelete_manifest(manifest)
        (nodelete_src / "manifest.json").write_text(
            json.dumps(nodelete, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
        )

        outputs = [out_dir / "mcp-microsoft.mcpb", out_dir / f"{NODELETE_NAME}.mcpb"]
        _pack(npx, main_src, outputs[0])
        _pack(npx, nodelete_src, outputs[1])
    return outputs


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--ref", default="HEAD", help="git ref to build from (default: HEAD)")
    parser.add_argument(
        "--out", type=Path, default=REPO_ROOT / "dist", help="output directory (default: dist/)"
    )
    args = parser.parse_args(argv)
    try:
        outputs = build(args.ref, args.out)
    except ManifestDriftError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    for output in outputs:
        digest = hashlib.sha256(output.read_bytes()).hexdigest()
        print(f"{digest}  {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
