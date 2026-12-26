"""Release documentation, CI presence, and humanized-copy checks."""

from __future__ import annotations

from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent

RELEASE_DOCS = (
    "README.md",
    "SECURITY.md",
    "CONTRIBUTING.md",
    "CHANGELOG.md",
    "docs/launch_kit.md",
    ".github/workflows/ci.yml",
)

BANNED_BUZZWORDS = (
    "delve",
    "tapestry",
    "seamless",
    "game-changer",
    "revolutionize",
    "cutting-edge",
)


@pytest.mark.parametrize("rel_path", RELEASE_DOCS)
def test_release_doc_exists_and_free_of_ai_slop(rel_path: str) -> None:
    path = REPO_ROOT / rel_path
    assert path.is_file(), f"Missing release file: {rel_path}"
    content = path.read_text(encoding="utf-8")
    assert content.strip(), f"Empty release file: {rel_path}"
    lower = content.lower()
    for word in BANNED_BUZZWORDS:
        assert word not in lower, f"Found banned buzzword {word!r} in {rel_path}"
