# Third-Party Notices

OfficePilot references the open-source repositories below strictly for local design research and engineering comparison under `.references/` (gitignored). None of these repositories are vendored into `src/officepilot/` or imported at runtime.

## Code Reference Repositories (`.references/repos/`)

| Repository | URL | Commit | License | Reuse Role |
| --- | --- | --- | --- | --- |
| `mcp-python-sdk` | https://github.com/modelcontextprotocol/python-sdk | `528341b` | MIT (`LICENSE`, Copyright 2024 Anthropic, PBC) | Phase 3 reference: MCP server patterns, structured outputs, in-memory test client |
| `excel-mcp-server` | https://github.com/haris-musa/excel-mcp-server | `4c2c0a9` | MIT (`LICENSE`, Copyright 2025-2026 Haris Musa) | Phase 1 reference: headless `openpyxl` inspection patterns |
| `office-powerpoint-mcp-server` | https://github.com/GongRzhe/Office-PowerPoint-MCP-Server | `3631ba2` | MIT (`LICENSE`, Copyright 2025 GongRzhe) | Phase 2 reference: `python-pptx` templates, native charts, overflow handling |
| `mcp-server-excel` | https://github.com/sbroenne/mcp-server-excel | `4be1605` | MIT (`LICENSE`, Copyright 2025 Stefan Broenner) | Optional Phase 4 reference: Windows COM recalculation patterns |

## Upstream Agent Skill Repositories (`.references/skills/`)

| Repository | URL | Commit | License | Reuse Role |
| --- | --- | --- | --- | --- |
| `anthropics-skills` | https://github.com/anthropics/skills | `719bc4d` | Apache-2.0 (`skills/{pptx,xlsx,frontend-design}/LICENSE.txt`) | Distilled OOXML, chart, Excel formula, and UI principles into `design-anti-slop` |
| `obra-superpowers` | https://github.com/obra/superpowers | `522986d` | MIT (`LICENSE`, Copyright 2025 Jesse Vincent) | Distilled TDD, systematic debugging, and verification-before-completion into `testing-and-tdd` |
| `taste-skill` | https://github.com/Leonxlnx/taste-skill | `bada7b7` | MIT (`LICENSE`, Copyright 2026 Leonxlnx) | Distilled anti-AI-slop layout restraint and dashboard clarity into `design-anti-slop` |
| `impeccable` | https://github.com/pbakaus/impeccable | `baf94cc` | Apache-2.0 (`LICENSE`; MPL-2.0 applies only to `extension/walks/consent-rules.js` per upstream `NOTICE.md`) | Distilled neutral palette, typographic scale, and hierarchy discipline into `design-anti-slop` |
| `emilkowalski-skills` | https://github.com/emilkowalski/skills | `82d613b` | MIT (`LICENSE`, Copyright 2026 Emil Kowalski) | Distilled tabular numerals, spacing, and transition restraint into `design-anti-slop` |
