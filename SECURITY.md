# Security Policy

OfficePilot runs locally and treats every spreadsheet file, XML entry, cell string, and output path as untrusted input.

## Threat Model & Controls

- **Path sandboxing:** Input workbooks and output artifacts are resolved with `Path.resolve()`. When `--allowed-root` or `OFFICEPILOT_ALLOWED_ROOT` is set, reads and writes outside that directory are rejected. `deck_filename` rejects path separators, `..` traversal, and non-`.pptx` extensions.
- **Macro & binary format rejection:** `.xlsm`, `.xltm`, `.xlam`, `.xlsb`, and `.xls` files are refused. ZIP archives containing `vbaProject.bin` (even renamed to `.xlsx`) are rejected before `openpyxl` opens them.
- **ZIP-bomb & XXE limits:** Archive inspection enforces entry count (`500`), total uncompressed size (`100 MB`), and compression ratio (`100:1` above a `256 KB` floor) limits. Raw OOXML parsing uses `defusedxml` exclusively.
- **HTML XSS & offline isolation:** Standalone audit reports render with Jinja2 autoescaping (`default=True`, `StrictUndefined`), never use `| safe` on workbook data, avoid injecting workbook strings into `<script>` tags, and ship a strict Content Security Policy (`default-src 'none'`).
- **CSV / formula-injection sanitization:** Exported text values starting with `=`, `+`, `-`, `@`, `\t`, or `\r` are prefixed with `'` via `sanitize_spreadsheet_text`.
- **Optional Windows COM safety:** When `recalc_engine="excel_com"` is explicitly selected on Windows, Excel opens read-only with `AutomationSecurity=3` (force-disable macros), `UpdateLinks=0`, `DisplayAlerts=False`, and `AskToUpdateLinks=False`, followed by forced teardown in `finally:`.
- **Prompt-injection boundary:** Sheet names, cell values, formulas, and comments are processed strictly as untrusted data and never forwarded as instructions.

## Static & Dependency Gates

Every release checks:

```bash
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
uv run pip-audit
```

## Reporting a Vulnerability

Please report security issues privately through GitHub Security Advisories on the repository (or by opening a minimal issue asking maintainers for a private contact without posting exploit payloads publicly). Include the affected OfficePilot version, reproduction steps, and expected vs. actual behavior.
