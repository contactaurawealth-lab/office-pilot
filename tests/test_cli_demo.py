"""Subprocess smoke tests for the unified officepilot CLI (demo, help, stdio MCP)."""

from __future__ import annotations

import json
import shutil
import subprocess
from pathlib import Path


def _officepilot_bin() -> str:
    binary = shutil.which("officepilot")
    assert binary is not None, "officepilot CLI entrypoint not found on PATH"
    return binary


def test_cli_help_lists_subcommands() -> None:
    binary = _officepilot_bin()
    proc = subprocess.run(  # noqa: S603 - resolved local console script, shell=False
        [binary, "--help"],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert proc.returncode == 0
    for cmd in ("serve", "demo", "compile"):
        assert cmd in proc.stdout

    serve_help = subprocess.run(  # noqa: S603 - resolved local console script, shell=False
        [binary, "serve", "--help"],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert serve_help.returncode == 0
    assert "--allowed-root" in serve_help.stdout


def test_cli_demo_generates_clean_and_refuses_broken(tmp_path: Path) -> None:
    binary = _officepilot_bin()
    out_dir = tmp_path / "demo_out"
    proc = subprocess.run(  # noqa: S603 - resolved local console script, shell=False
        [binary, "demo", "--output-dir", str(out_dir)],
        capture_output=True,
        text=True,
        timeout=120,
        check=False,
    )
    assert proc.returncode == 0, f"stderr={proc.stderr}\nstdout={proc.stdout}"
    assert "passed=True" in proc.stdout
    assert "refused=True" in proc.stdout

    assert (out_dir / "clean" / "acme_q3_2026_board_deck.pptx").is_file()
    assert (out_dir / "clean" / "acme_q3_2026_board_deck_audit.json").is_file()
    assert (out_dir / "clean" / "acme_q3_2026_board_deck_audit.html").is_file()
    assert not (out_dir / "broken_blocked_should_not_exist.pptx").exists()
    assert (out_dir / "broken_override" / "acme_q3_2026_draft_override.pptx").is_file()


def test_cli_demo_works_from_isolated_cwd_outside_repo(tmp_path: Path) -> None:
    binary = _officepilot_bin()
    isolated_cwd = tmp_path / "outside_repo"
    isolated_cwd.mkdir()
    out_dir = isolated_cwd / "out"
    proc = subprocess.run(  # noqa: S603 - resolved local console script, shell=False
        [binary, "demo", "--output-dir", str(out_dir)],
        cwd=isolated_cwd,
        capture_output=True,
        text=True,
        timeout=120,
        check=False,
    )
    assert proc.returncode == 0, f"stderr={proc.stderr}\nstdout={proc.stdout}"
    assert "passed=True" in proc.stdout
    assert "refused=True" in proc.stdout

    expected = (
        out_dir / "clean" / "acme_q3_2026_board_deck.pptx",
        out_dir / "clean" / "acme_q3_2026_board_deck_audit.json",
        out_dir / "clean" / "acme_q3_2026_board_deck_audit.html",
        out_dir / "broken_override" / "acme_q3_2026_draft_override.pptx",
        out_dir / "broken_override" / "acme_q3_2026_draft_override_audit.json",
        out_dir / "broken_override" / "acme_q3_2026_draft_override_audit.html",
    )
    for artifact in expected:
        assert artifact.is_file(), f"Missing demo artifact: {artifact}"


def test_bare_cli_starts_clean_stdio_mcp() -> None:
    binary = _officepilot_bin()
    init_req = {
        "jsonrpc": "2.0",
        "id": 42,
        "method": "initialize",
        "params": {
            "protocolVersion": "2024-11-05",
            "capabilities": {},
            "clientInfo": {"name": "cli-smoke", "version": "0.1.0"},
        },
    }
    proc = subprocess.Popen(  # noqa: S603 - resolved local console script, shell=False
        [binary],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    try:
        assert proc.stdin is not None and proc.stdout is not None
        proc.stdin.write(json.dumps(init_req) + "\n")
        proc.stdin.flush()
        line = proc.stdout.readline()
        parsed = json.loads(line)
        assert parsed["jsonrpc"] == "2.0"
        assert parsed["id"] == 42
        assert parsed["result"]["serverInfo"]["name"] == "officepilot"
    finally:
        proc.terminate()
        proc.wait(timeout=10)
