"""The release bundle builder (scripts/build_mcpb.py).

The no-delete bundle's manifest is derived from ``manifest.json``. These tests
pin the derivation to the server's real behaviour: the tools it drops must be
exactly the tools ``MCP_DISABLE_DELETION_TOOLS`` stops registering.
"""

from __future__ import annotations

import copy
import importlib.util
import json
import sys
from pathlib import Path

import pytest

from mcp_microsoft.runtime import reset_runtime_state

REPO_ROOT = Path(__file__).resolve().parent.parent


def _load_script():
    path = REPO_ROOT / "scripts" / "build_mcpb.py"
    spec = importlib.util.spec_from_file_location("build_mcpb", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules.setdefault("build_mcpb", module)
    spec.loader.exec_module(module)
    return module


build_mcpb = _load_script()


def _manifest() -> dict:
    return json.loads((REPO_ROOT / "manifest.json").read_text(encoding="utf-8"))


async def _registered_tools(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, *, nodelete: bool) -> set[str]:
    import mcp_microsoft.server as server_mod

    monkeypatch.setenv("MS365_CREDENTIALS_DIR", str(tmp_path))
    monkeypatch.setenv("MS365_CLIENT_ID", "client-id")
    monkeypatch.setenv("MS365_TENANT_ID", "common")
    # Every optional service on, so every deletable tool is registered.
    for flag in (
        "MCP_ENABLE_TEAMS",
        "MCP_ENABLE_SHAREPOINT",
        "MCP_ENABLE_TEAMS_MEETING_ARTIFACTS",
        "MCP_ENABLE_TEAMS_AI_INSIGHTS",
    ):
        monkeypatch.setenv(flag, "1")
    if nodelete:
        monkeypatch.setenv("MCP_DISABLE_DELETION_TOOLS", "1")
    else:
        monkeypatch.delenv("MCP_DISABLE_DELETION_TOOLS", raising=False)
    reset_runtime_state()
    server = server_mod.get_mcp_server(reset=True)
    return {tool.name for tool in await server.list_tools(run_middleware=False)}


@pytest.mark.asyncio
async def test_dropped_tools_are_exactly_what_the_kill_switch_removes(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    full = await _registered_tools(monkeypatch, tmp_path, nodelete=False)
    without_deletes = await _registered_tools(monkeypatch, tmp_path, nodelete=True)
    reset_runtime_state()

    assert full - without_deletes == build_mcpb.PERMANENT_DELETE_TOOLS


def test_nodelete_manifest_is_derived_from_the_repository_manifest() -> None:
    manifest = _manifest()
    original = copy.deepcopy(manifest)

    derived = build_mcpb.derive_nodelete_manifest(manifest)

    assert manifest == original, "the input manifest must not be modified"
    assert derived["name"] == "mcp-microsoft-nodelete"
    assert derived["display_name"] == "Microsoft 365 (No Delete)"
    assert derived["version"] == manifest["version"]
    names = [tool["name"] for tool in derived["tools"]]
    assert set(names).isdisjoint(build_mcpb.PERMANENT_DELETE_TOOLS)
    assert names == [
        tool["name"]
        for tool in manifest["tools"]
        if tool["name"] not in build_mcpb.PERMANENT_DELETE_TOOLS
    ]
    assert f"**{len(names)} tools**" in derived["long_description"]
    assert "and delete contacts" not in derived["long_description"]
    assert derived["server"]["mcp_config"]["env"]["MCP_DISABLE_DELETION_TOOLS"] == "true"
    assert "disable_deletion_tools" not in derived["user_config"]
    # Everything else is the same manifest.
    for key in ("server", "user_config", "tools", "name", "display_name", "description", "long_description"):
        derived.pop(key)
        original.pop(key)
    assert derived == original


@pytest.mark.parametrize(
    "drift",
    [
        lambda m: m["tools"].pop(next(i for i, t in enumerate(m["tools"]) if t["name"] == "delete_email")),
        lambda m: m.update(long_description=m["long_description"].replace("tools**", "tool**")),
        lambda m: m.update(long_description=m["long_description"].replace("and delete contacts", "")),
        lambda m: m["server"]["mcp_config"]["env"].pop("MCP_DISABLE_DELETION_TOOLS"),
        lambda m: m["user_config"].pop("disable_deletion_tools"),
    ],
)
def test_manifest_drift_fails_loudly_instead_of_building_a_wrong_variant(drift) -> None:
    manifest = _manifest()
    drift(manifest)

    with pytest.raises(build_mcpb.ManifestDriftError):
        build_mcpb.derive_nodelete_manifest(manifest)
