"""Deterministic atomic JSON writer for AuditManifest artifacts."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from officepilot.contracts.audit import AuditManifest
from officepilot.exceptions import SecurityError


def validate_artifact_output_path(
    output_path: Path,
    *,
    expected_suffix: str,
    allowed_output_root: Path | None = None,
) -> Path:
    """Resolve and sandbox an output artifact path with strict extension check."""
    raw = str(output_path)
    if not raw.strip() or "\x00" in raw:
        raise SecurityError("Output path must be non-empty without null bytes.")
    resolved = output_path.expanduser().resolve()
    if allowed_output_root is not None:
        root_resolved = allowed_output_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise SecurityError(
                f"Output path escapes allowed directory {root_resolved}: {raw!r}"
            )
    if resolved.suffix.lower() != expected_suffix:
        raise SecurityError(
            f"Output file must have {expected_suffix!r} extension, got {resolved.suffix!r}."
        )
    return resolved


def write_text_atomic(content: str, resolved_path: Path, *, prefix: str) -> Path:
    """Write UTF-8 text atomically via a temp file in the destination directory."""
    resolved_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        suffix=resolved_path.suffix,
        dir=resolved_path.parent,
        prefix=prefix,
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(content)
        os.replace(tmp_path, resolved_path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise
    return resolved_path


def write_audit_json(
    manifest: AuditManifest,
    output_path: Path,
    allowed_output_root: Path | None = None,
) -> Path:
    """Serialize AuditManifest as deterministic indented JSON and write atomically."""
    resolved = validate_artifact_output_path(
        output_path,
        expected_suffix=".json",
        allowed_output_root=allowed_output_root,
    )
    payload = manifest.model_dump_json(indent=2) + "\n"
    return write_text_atomic(payload, resolved, prefix=f".{resolved.stem}_")
