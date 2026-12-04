"""The Claude Desktop bundle (packaging/mcpb) stays in step with the package."""

from __future__ import annotations

import importlib.util
import json
import tomllib
from pathlib import Path

import anyio
from mcp import Client

from office_mcp.server import ServerConfig, build_server

ROOT = Path(__file__).resolve().parents[1]
BUNDLE = ROOT / "packaging" / "mcpb"


def _manifest() -> dict:
    return json.loads((BUNDLE / "manifest.json").read_text(encoding="utf-8"))


def _project_version() -> str:
    return tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"][
        "version"
    ]


def _shim():
    spec = importlib.util.spec_from_file_location("bundle_server", BUNDLE / "src" / "server.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_bundle_version_and_pin_match_the_package():
    version = _project_version()
    bundle = tomllib.loads((BUNDLE / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    assert _manifest()["version"] == version
    assert bundle["version"] == version
    assert bundle["dependencies"] == [f"msoffice-mcp=={version}"]


def test_manifest_lists_every_tool_the_server_has():
    async def names():
        async with Client(build_server(ServerConfig())) as client:
            return sorted(t.name for t in (await client.list_tools()).tools)

    assert sorted(t["name"] for t in _manifest()["tools"]) == anyio.run(names)


def test_folder_lists_become_repeated_flags():
    flags = _shim()._flags
    assert flags(["--save-dirs", "C:\\out", "D:\\pdf"]) == [
        "--save-dir",
        "C:\\out",
        "--save-dir",
        "D:\\pdf",
    ]
    assert flags(["--save-dirs", "C:\\out", "--apps", "word"]) == [
        "--save-dir",
        "C:\\out",
        "--apps",
        "word",
    ]


def test_an_empty_folder_setting_is_dropped():
    flags = _shim()._flags
    assert flags(["--save-dirs", "${user_config.save_dirs}"]) == []
    assert flags(["--save-dirs", ""]) == []
    assert flags(["--save-dirs"]) == []


def test_registry_entry_matches_the_release():
    version = _project_version()
    entry = json.loads((ROOT / "server.json").read_text(encoding="utf-8"))
    assert entry["version"] == version
    assert len(entry["description"]) <= 100  # the registry rejects longer ones
    for package in entry["packages"]:
        assert package["version"] == version
    pypi = next(p for p in entry["packages"] if p["registryType"] == "pypi")
    mcpb = next(p for p in entry["packages"] if p["registryType"] == "mcpb")
    assert pypi["identifier"] == "msoffice-mcp"
    assert f"/v{version}/" in mcpb["identifier"]


def test_readme_carries_the_registry_ownership_marker():
    name = json.loads((ROOT / "server.json").read_text(encoding="utf-8"))["name"]
    assert f"<!-- mcp-name: {name} -->" in (ROOT / "README.md").read_text(encoding="utf-8")
