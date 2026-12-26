"""Phase 0 smoke tests verifying package setup, imports, skills, and docs."""

from __future__ import annotations

import importlib
import shutil
from pathlib import Path

import pytest

import officepilot

REPO_ROOT = Path(__file__).resolve().parent.parent

REQUIRED_SKILLS = (
    "design-anti-slop",
    "humanize-copy",
    "security-hardening",
    "testing-and-tdd",
    "loophole-hunter",
    "anti-ai-code-slop",
)

CORE_MODULES = (
    "mcp.server.fastmcp",
    "openpyxl",
    "pptx",
    "pydantic",
    "jinja2",
    "xlcalculator",
    "defusedxml",
)


def _parse_frontmatter(text: str) -> dict[str, str]:
    """Extract simple key: value pairs from leading YAML frontmatter."""
    if not text.startswith("---\n"):
        return {}
    end = text.find("\n---\n", 4)
    if end == -1:
        return {}
    meta: dict[str, str] = {}
    for line in text[4:end].splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or ":" not in stripped:
            continue
        key, value = stripped.split(":", 1)
        meta[key.strip()] = value.strip().strip("\"'")
    return meta


def test_package_version() -> None:
    assert officepilot.__version__ == "0.1.0"


@pytest.mark.parametrize("module_name", CORE_MODULES)
def test_core_library_imports(module_name: str) -> None:
    mod = importlib.import_module(module_name)
    assert mod is not None


@pytest.mark.parametrize("skill_name", REQUIRED_SKILLS)
def test_skill_files_exist_with_frontmatter(skill_name: str) -> None:
    skill_path = REPO_ROOT / ".agents" / "skills" / skill_name / "SKILL.md"
    assert skill_path.is_file(), f"Missing skill file: {skill_path}"
    content = skill_path.read_text(encoding="utf-8")
    assert content.strip(), f"Empty skill file: {skill_path}"
    frontmatter = _parse_frontmatter(content)
    assert frontmatter.get("name") == skill_name
    assert frontmatter.get("description"), f"Missing description in {skill_path}"


@pytest.mark.parametrize("doc_name", ("AGENTS.md", "CLAUDE.md", "THIRD_PARTY_NOTICES.md"))
def test_governance_docs_exist(doc_name: str) -> None:
    doc_path = REPO_ROOT / doc_name
    assert doc_path.is_file(), f"Missing doc: {doc_path}"
    assert doc_path.read_text(encoding="utf-8").strip(), f"Empty doc: {doc_path}"


def test_libreoffice_availability_info(capsys: pytest.CaptureFixture[str]) -> None:
    soffice = shutil.which("soffice")
    status = f"FOUND ({soffice})" if soffice else "NOT FOUND (optional; headless mode active)"
    print(f"LibreOffice (soffice): {status}")
    captured = capsys.readouterr()
    assert "LibreOffice (soffice):" in captured.out
