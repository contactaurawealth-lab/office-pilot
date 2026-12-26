"""Security checks for workbook paths, ZIP archives, external links, and text exports."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path, PurePosixPath

from defusedxml import ElementTree as DefusedET
from defusedxml.common import DefusedXmlException

from officepilot.exceptions import SecurityError

DEFAULT_MAX_FILE_BYTES = 25 * 1024 * 1024  # 25 MB
DEFAULT_MAX_ZIP_ENTRIES = 500
DEFAULT_MAX_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MB
DEFAULT_MAX_COMPRESSION_RATIO = 100.0
_RATIO_FLOOR_BYTES = 256 * 1024  # Avoid false positives on tiny legitimate XML parts

_ALLOWED_SUFFIX = ".xlsx"
_MACRO_SUFFIXES = frozenset({".xlsm", ".xltm", ".xlam"})
_BINARY_SUFFIXES = frozenset({".xlsb", ".xls"})
_FORMULA_INJECTION_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
_EXTERNAL_FORMULA_RE = re.compile(r"\[[^\[\]]+\.(?:xlsx?|xlsm|xlsb)\]", re.IGNORECASE)
_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def validate_workbook_path(
    path: str | Path,
    *,
    allowed_root: Path | None = None,
    max_file_bytes: int = DEFAULT_MAX_FILE_BYTES,
) -> Path:
    """Resolve and validate an input .xlsx workbook path."""
    raw = str(path)
    if not raw.strip() or "\x00" in raw:
        raise SecurityError("Workbook path must be a non-empty path without null bytes.")

    candidate = Path(raw).expanduser()
    resolved = candidate.resolve()

    if allowed_root is not None:
        root_resolved = allowed_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise SecurityError(
                f"Path escapes allowed root directory {root_resolved}: {raw!r}",
                workbook=candidate.name,
            )

    suffix = resolved.suffix.lower()
    if suffix in _MACRO_SUFFIXES:
        raise SecurityError(
            f"Macro-enabled workbook format {suffix!r} is blocked; save as macro-free .xlsx.",
            workbook=resolved.name,
        )
    if suffix in _BINARY_SUFFIXES or suffix != _ALLOWED_SUFFIX:
        raise SecurityError(
            f"Unsupported workbook format {suffix!r}; only .xlsx files are accepted.",
            workbook=resolved.name,
        )

    if not resolved.exists() or not resolved.is_file():
        raise SecurityError(
            f"Workbook file does not exist or is not a regular file: {resolved}",
            workbook=resolved.name,
        )

    file_size = resolved.stat().st_size
    if file_size > max_file_bytes:
        raise SecurityError(
            f"Workbook size ({file_size:,} bytes) exceeds limit ({max_file_bytes:,} bytes).",
            workbook=resolved.name,
        )

    return resolved


def validate_xlsx_zip_safety(
    path: Path,
    *,
    max_entries: int = DEFAULT_MAX_ZIP_ENTRIES,
    max_uncompressed_bytes: int = DEFAULT_MAX_UNCOMPRESSED_BYTES,
    max_compression_ratio: float = DEFAULT_MAX_COMPRESSION_RATIO,
    ratio_floor_bytes: int = _RATIO_FLOOR_BYTES,
) -> None:
    """Reject ZIP bombs, traversal entries, encrypted archives, and embedded VBA projects."""
    try:
        with zipfile.ZipFile(path, "r") as zf:
            infos = zf.infolist()
    except (zipfile.BadZipFile, OSError) as exc:
        raise SecurityError(
            f"File is not a valid .xlsx ZIP archive: {exc}",
            workbook=path.name,
        ) from exc

    if len(infos) > max_entries:
        raise SecurityError(
            f"Archive contains {len(infos)} entries, exceeding limit {max_entries}.",
            workbook=path.name,
        )

    total_uncompressed = 0
    for info in infos:
        member = info.filename
        if member.startswith(("/", "\\")) or ".." in PurePosixPath(member).parts:
            raise SecurityError(
                f"Archive entry contains unsafe path traversal: {member!r}.",
                workbook=path.name,
            )
        if "\\" in member:
            posix_parts = member.replace("\\", "/").split("/")
            if ".." in posix_parts or member.startswith("\\"):
                raise SecurityError(
                    f"Archive entry contains unsafe path traversal: {member!r}.",
                    workbook=path.name,
                )
        if info.flag_bits & 0x1:
            raise SecurityError(
                f"Encrypted archive entry is not supported: {member!r}.",
                workbook=path.name,
            )
        if member.lower().endswith("vbaproject.bin"):
            raise SecurityError(
                f"Embedded VBA macro payload detected ({member!r}); blocked.",
                workbook=path.name,
            )
        if info.file_size > ratio_floor_bytes:
            if info.compress_size == 0:
                raise SecurityError(
                    f"Archive entry {member!r} reports invalid zero compressed size.",
                    workbook=path.name,
                )
            ratio = info.file_size / info.compress_size
            if ratio > max_compression_ratio:
                raise SecurityError(
                    f"Archive entry {member!r} compression ratio {ratio:.1f}:1 exceeds "
                    f"limit {max_compression_ratio:.1f}:1 (possible ZIP bomb).",
                    workbook=path.name,
                )
        total_uncompressed += info.file_size

    if total_uncompressed > max_uncompressed_bytes:
        raise SecurityError(
            f"Uncompressed archive size ({total_uncompressed:,} bytes) exceeds "
            f"limit ({max_uncompressed_bytes:,} bytes).",
            workbook=path.name,
        )


def scan_external_links_xml(path: Path) -> list[str]:
    """Scan OOXML package parts for external workbook links using defusedxml."""
    found: set[str] = set()
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            for name in names:
                lower = name.lower()
                if lower.startswith("xl/externallinks/") and lower.endswith(".xml"):
                    found.add(name)

            rels_name = "xl/_rels/workbook.xml.rels"
            if rels_name in names:
                rels_root = DefusedET.fromstring(zf.read(rels_name))
                for rel in rels_root:
                    rel_type = rel.attrib.get("Type", "")
                    target_mode = rel.attrib.get("TargetMode", "")
                    target = rel.attrib.get("Target", "")
                    if rel_type.endswith("/externalLink") or target_mode.lower() == "external":
                        found.add(target or rel_type)

            if "xl/workbook.xml" in names:
                wb_root = DefusedET.fromstring(zf.read("xl/workbook.xml"))
                ext_refs = wb_root.findall(f".//{{{_NS_MAIN}}}externalReference")
                for ref in ext_refs:
                    rid = next((v for k, v in ref.attrib.items() if k.endswith("id")), "")
                    found.add(f"workbook.xml externalReference ({rid or 'unknown'})")
    except (zipfile.BadZipFile, DefusedXmlException, OSError) as exc:
        raise SecurityError(
            f"Failed safe XML scan of workbook package: {exc}",
            workbook=path.name,
        ) from exc

    return sorted(found)


def has_external_workbook_ref(formula: str) -> bool:
    """Return True if a formula references another workbook file."""
    return bool(_EXTERNAL_FORMULA_RE.search(formula))


def sanitize_spreadsheet_text(value: str) -> str:
    """Neutralize CSV/spreadsheet formula injection prefixes for text exports."""
    if value and value.startswith(_FORMULA_INJECTION_PREFIXES):
        return f"'{value}"
    return value
