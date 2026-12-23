"""Tests that the MCP SDK is an optional extra and the server runs on mcp 2.x."""

import asyncio
import os
import subprocess
import sys
import tomllib

from mcp.server.mcpserver import MCPServer

from gslides_api.mcp import server

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

EXPECTED_TOOLS = {
    "get_presentation",
    "get_slide",
    "get_element",
    "get_slide_thumbnail",
    "read_element_markdown",
    "write_element_markdown",
    "replace_element_image",
    "copy_slide",
    "move_slide",
    "delete_slide",
}

# Makes any `import mcp...` fail, as if the extra were not installed.
BLOCK_MCP = "import sys; sys.modules['mcp'] = None; "


def _load_pyproject() -> dict:
    with open(os.path.join(REPO_ROOT, "pyproject.toml"), "rb") as f:
        return tomllib.load(f)


def _run_python(code: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        cwd=REPO_ROOT,
    )


def test_mcp_is_optional_core_dependency():
    mcp_dep = _load_pyproject()["tool"]["poetry"]["dependencies"]["mcp"]
    assert mcp_dep["optional"] is True
    assert mcp_dep["version"] == ">=2.3,<3"


def test_mcp_extra_installs_sdk():
    assert _load_pyproject()["tool"]["poetry"]["extras"]["mcp"] == ["mcp"]


def test_console_script_points_at_server_main():
    scripts = _load_pyproject()["tool"]["poetry"]["scripts"]
    assert scripts["gslides-mcp"] == "gslides_api.mcp.server:main"


def test_server_is_mcp2_mcpserver():
    assert isinstance(server.mcp, MCPServer)


def test_server_registers_all_tools():
    tools = asyncio.run(server.mcp.list_tools())
    assert {t.name for t in tools} == EXPECTED_TOOLS


def test_optional_params_are_nullable_in_tool_schema():
    tools = {t.name: t for t in asyncio.run(server.mcp.list_tools())}
    how = tools["get_presentation"].input_schema["properties"]["how"]
    assert {"type": "null"} in how["anyOf"]
    index = tools["copy_slide"].input_schema["properties"]["insertion_index"]
    assert {"type": "null"} in index["anyOf"]


def test_core_library_imports_without_mcp():
    result = _run_python(
        BLOCK_MCP
        + "import gslides_api; from gslides_api.presentation import Presentation"
    )
    assert result.returncode == 0, result.stderr


def test_server_without_mcp_names_the_extra():
    result = _run_python(BLOCK_MCP + "from gslides_api.mcp.server import main")
    assert result.returncode != 0
    last_line = result.stderr.strip().splitlines()[-1]
    assert last_line.startswith("ImportError:")
    assert "gslides-api[mcp]" in last_line
    assert server.MISSING_MCP_EXTRA_MESSAGE in last_line
