"""Real in-memory MCP ClientSession tests and stdio JSON-RPC cleanliness smoke test."""

from __future__ import annotations

import json
import shutil
import subprocess
from pathlib import Path

import pytest
from mcp.shared.memory import create_connected_server_and_client_session

from officepilot.contracts import AuditManifest
from officepilot.mcp_server import create_server

REPO_ROOT = Path(__file__).resolve().parent.parent
SAMPLES_DIR = REPO_ROOT / "samples"
CLEAN_SRC = SAMPLES_DIR / "acme_q3_2026_clean.xlsx"
BROKEN_SRC = SAMPLES_DIR / "acme_q3_2026_broken.xlsx"


def _extract_payload(result: object) -> dict[str, object]:
    """Extract structured dict from MCP CallToolResult across text/structuredContent."""
    structured = getattr(result, "structuredContent", None)
    if isinstance(structured, dict):
        return structured
    content = getattr(result, "content", [])
    assert content, "Empty MCP tool response content"
    return json.loads(content[0].text)  # type: ignore[no-any-return]


@pytest.mark.asyncio
async def test_mcp_lists_four_tools_with_schemas(tmp_path: Path) -> None:
    server = create_server(allowed_root=tmp_path)
    async with create_connected_server_and_client_session(server) as session:
        listing = await session.list_tools()
        names = {t.name for t in listing.tools}
        assert names == {
            "inspect_workbook",
            "validate_workbook",
            "lock_kpi_mapping",
            "compile_board_deck",
        }
        for tool in listing.tools:
            assert tool.description and tool.description.strip()
            assert tool.inputSchema.get("type") == "object"


@pytest.mark.asyncio
async def test_mcp_full_four_step_workflow_clean(tmp_path: Path) -> None:
    wb_copy = tmp_path / "acme_q3_2026_clean.xlsx"
    shutil.copy2(CLEAN_SRC, wb_copy)
    out_dir = tmp_path / "out"
    out_dir.mkdir()

    server = create_server(allowed_root=tmp_path)
    async with create_connected_server_and_client_session(server) as session:
        # 1. inspect_workbook
        inspected = await session.call_tool(
            "inspect_workbook",
            {"workbook_path": str(wb_copy)},
        )
        assert not inspected.isError
        insp_data = _extract_payload(inspected)
        assert insp_data["validation_summary"]["passed"] is True  # type: ignore[index]
        draft_json = json.dumps(insp_data["proposed_manifest"])

        # 2. lock_kpi_mapping
        locked_res = await session.call_tool(
            "lock_kpi_mapping",
            {"workbook_path": str(wb_copy), "manifest_json": draft_json},
        )
        assert not locked_res.isError
        locked_data = _extract_payload(locked_res)
        assert locked_data["locked"] is True
        locked_json = json.dumps(locked_data)

        # 3. validate_workbook
        val_res = await session.call_tool(
            "validate_workbook",
            {"workbook_path": str(wb_copy), "manifest_json": locked_json},
        )
        assert not val_res.isError
        val_data = _extract_payload(val_res)
        assert val_data["passed"] is True
        assert val_data["blocker_count"] == 0

        # 4. compile_board_deck
        comp_res = await session.call_tool(
            "compile_board_deck",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": locked_json,
                "output_dir": str(out_dir),
                "deck_filename": "q3_board_deck.pptx",
            },
        )
        assert not comp_res.isError
        comp_data = _extract_payload(comp_res)
        assert comp_data["passed"] is True
        assert comp_data["override_watermark_applied"] is False
        assert comp_data["slide_count"] == 5

        pptx_path = Path(str(comp_data["output_pptx_path"]))
        json_path = Path(str(comp_data["audit_json_path"]))
        html_path = Path(str(comp_data["audit_html_path"]))
        assert pptx_path.is_file()
        assert json_path.is_file()
        assert html_path.is_file()
        manifest = AuditManifest.model_validate_json(json_path.read_text(encoding="utf-8"))
        assert manifest.validation_report.passed is True


@pytest.mark.asyncio
async def test_mcp_blocks_broken_workbook_and_supports_override(tmp_path: Path) -> None:
    wb_copy = tmp_path / "acme_q3_2026_broken.xlsx"
    shutil.copy2(BROKEN_SRC, wb_copy)
    out_dir = tmp_path / "out"
    out_dir.mkdir()

    server = create_server(allowed_root=tmp_path)
    async with create_connected_server_and_client_session(server) as session:
        inspected = await session.call_tool("inspect_workbook", {"workbook_path": str(wb_copy)})
        assert not inspected.isError
        insp_data = _extract_payload(inspected)
        locked_res = await session.call_tool(
            "lock_kpi_mapping",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": json.dumps(insp_data["proposed_manifest"]),
            },
        )
        assert not locked_res.isError
        locked_json = json.dumps(_extract_payload(locked_res))

        # Blocked by default
        blocked_res = await session.call_tool(
            "compile_board_deck",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": locked_json,
                "output_dir": str(out_dir),
                "deck_filename": "broken.pptx",
                "allow_blocked": False,
            },
        )
        assert blocked_res.isError is True
        err_text = blocked_res.content[0].text
        assert "blocker" in err_text.lower()
        assert not (out_dir / "broken.pptx").exists()

        # Override produces watermarked draft + reports with passed=False
        override_res = await session.call_tool(
            "compile_board_deck",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": locked_json,
                "output_dir": str(out_dir),
                "deck_filename": "broken_draft.pptx",
                "allow_blocked": True,
            },
        )
        assert not override_res.isError
        ov_data = _extract_payload(override_res)
        assert ov_data["passed"] is False
        assert ov_data["override_watermark_applied"] is True
        assert Path(str(ov_data["output_pptx_path"])).is_file()
        assert Path(str(ov_data["audit_html_path"])).is_file()


@pytest.mark.asyncio
async def test_mcp_security_sandbox_and_traversal_blocked(tmp_path: Path) -> None:
    sandbox = tmp_path / "sandbox"
    sandbox.mkdir()
    wb_copy = sandbox / "clean.xlsx"
    shutil.copy2(CLEAN_SRC, wb_copy)

    server = create_server(allowed_root=sandbox)
    async with create_connected_server_and_client_session(server) as session:
        # Reading outside allowed_root is blocked
        outside = await session.call_tool(
            "inspect_workbook",
            {"workbook_path": str(CLEAN_SRC)},
        )
        assert outside.isError is True
        assert "escapes allowed root" in outside.content[0].text

        inspected = await session.call_tool("inspect_workbook", {"workbook_path": str(wb_copy)})
        insp_data = _extract_payload(inspected)
        locked_res = await session.call_tool(
            "lock_kpi_mapping",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": json.dumps(insp_data["proposed_manifest"]),
            },
        )
        locked_json = json.dumps(_extract_payload(locked_res))

        # deck_filename traversal is blocked
        escape_res = await session.call_tool(
            "compile_board_deck",
            {
                "workbook_path": str(wb_copy),
                "manifest_json": locked_json,
                "output_dir": str(sandbox),
                "deck_filename": "../escape.pptx",
            },
        )
        assert escape_res.isError is True
        assert "traversal" in escape_res.content[0].text.lower() or (
            "separators" in escape_res.content[0].text.lower()
        )


def test_stdio_subprocess_emits_clean_jsonrpc_only() -> None:
    init_req = {
        "jsonrpc": "2.0",
        "id": 1,
        "method": "initialize",
        "params": {
            "protocolVersion": "2024-11-05",
            "capabilities": {},
            "clientInfo": {"name": "officepilot-smoke", "version": "0.1.0"},
        },
    }
    officepilot_bin = shutil.which("officepilot")
    assert officepilot_bin is not None, "officepilot CLI entrypoint not found on PATH"

    proc = subprocess.run(  # noqa: S603 - resolved local console script, shell=False
        [officepilot_bin, "--help"],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert proc.returncode == 0
    assert "serve" in proc.stdout and "demo" in proc.stdout

    server_proc = subprocess.Popen(  # noqa: S603 - resolved local console script, shell=False
        [officepilot_bin],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    try:
        assert server_proc.stdin is not None and server_proc.stdout is not None
        server_proc.stdin.write(json.dumps(init_req) + "\n")
        server_proc.stdin.flush()
        line = server_proc.stdout.readline()
        err_out = server_proc.stderr.read() if (not line.strip() and server_proc.stderr) else ""
        assert line.strip(), f"No stdout JSON-RPC response; stderr={err_out}"
        parsed = json.loads(line)
        assert parsed.get("jsonrpc") == "2.0"
        assert parsed.get("id") == 1
        assert "result" in parsed
        assert parsed["result"]["serverInfo"]["name"] == "officepilot"
    finally:
        server_proc.terminate()
        server_proc.wait(timeout=10)
