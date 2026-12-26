"""Release documentation, CI presence, link integrity, and humanized-copy checks."""

from __future__ import annotations

import hashlib
import re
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

_MD_LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")


@pytest.mark.parametrize("rel_path", RELEASE_DOCS)
def test_release_doc_exists_and_free_of_ai_slop(rel_path: str) -> None:
    path = REPO_ROOT / rel_path
    assert path.is_file(), f"Missing release file: {rel_path}"
    content = path.read_text(encoding="utf-8")
    assert content.strip(), f"Empty release file: {rel_path}"
    lower = content.lower()
    for word in BANNED_BUZZWORDS:
        assert word not in lower, f"Found banned buzzword {word!r} in {rel_path}"


def test_readme_relative_links_and_images_exist() -> None:
    readme = (REPO_ROOT / "README.md").read_text(encoding="utf-8")
    missing: list[str] = []
    for raw_target in _MD_LINK_RE.findall(readme):
        target = raw_target.strip().split()[0]
        if target.startswith(("http://", "https://", "mailto:", "#")):
            continue
        rel = target.split("#", maxsplit=1)[0]
        if rel and not (REPO_ROOT / rel).exists():
            missing.append(target)
    assert not missing, f"Broken relative links/assets in README.md: {missing}"


def test_packaged_samples_match_repo_samples() -> None:
    for name in ("acme_q3_2026_clean.xlsx", "acme_q3_2026_broken.xlsx"):
        repo_file = REPO_ROOT / "samples" / name
        pkg_file = REPO_ROOT / "src" / "officepilot" / "samples" / name
        assert repo_file.is_file(), f"Missing repo sample: {repo_file}"
        assert pkg_file.is_file(), f"Missing packaged sample: {pkg_file}"
        assert hashlib.sha256(repo_file.read_bytes()).digest() == (
            hashlib.sha256(pkg_file.read_bytes()).digest()
        ), f"Packaged sample drifted from repo sample: {name}"


def test_github_pages_demo_files_exist() -> None:
    for rel in (
        "docs/.nojekyll",
        "docs/index.html",
        "docs/demo/clean_audit.html",
        "docs/demo/broken_audit.html",
    ):
        assert (REPO_ROOT / rel).is_file(), f"Missing GitHub Pages file: {rel}"
