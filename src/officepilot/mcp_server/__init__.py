"""MCP server entrypoint for OfficePilot."""

from __future__ import annotations

import argparse
from pathlib import Path

from officepilot.mcp_server.server import create_server

__all__ = ["create_server", "main"]


def main() -> None:
    """Launch the OfficePilot FastMCP server over stdio."""
    parser = argparse.ArgumentParser(
        prog="officepilot",
        description="Run the OfficePilot MCP financial reporting compiler over stdio.",
    )
    parser.add_argument(
        "--allowed-root",
        type=Path,
        default=None,
        help="Optional root directory sandboxing all workbook reads and artifact writes.",
    )
    args = parser.parse_args()
    server = create_server(allowed_root=args.allowed_root)
    server.run(transport="stdio")
