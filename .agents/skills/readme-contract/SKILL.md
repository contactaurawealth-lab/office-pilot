---
name: readme-contract
description: Enforce the 20 product, technical-accuracy, developer-experience, and maintenance rules whenever creating or updating README.md.
---

# README Contract (20 Rules)

Treat `README.md` as a contract with the reader: every claim creates an expectation, every command promises a working path, and every feature description promises actual implemented behavior.

## Product & Positioning
1. **Explain the product in 10 seconds:** Opening lines state what OfficePilot is, who it serves, and what problem it solves.
2. **Lead with the problem, not the technology:** Describe the reporting pain point before mentioning Python, OpenXML, COM, or MCP.
3. **Never invent capabilities:** Every feature, integration, security claim, and workflow must exist in code or be marked planned.
4. **Never exaggerate financial correctness:** Validation is not an audit; internal consistency does not prove source data, assumptions, or forecasts.
5. **Position against real alternatives:** Contrast against manual copy/paste, static templates, and basic Excel-to-PPTX scripts.

## Technical Accuracy
6. **Inspect the repository before editing:** Read `README.md`, source code, tests, config, examples, and generated outputs first.
7. **Document actual behavior, not intended behavior:** Unfinished modules or stubs do not count as working features.
8. **All commands must be verified:** Install, run, test, and troubleshooting commands must match `pyproject.toml` and CLI code.
9. **Make compatibility explicit:** State supported OSes, Python versions, Excel/LibreOffice requirements, calculation engines, and unsupported formulas.
10. **Document failure behavior:** State what happens on validation blockers, unverified formulas, malformed/unsafe archives, overrides, and layout violations.

## Developer Experience
11. **A new developer must be able to run it:** Provide a clean, reproducible quickstart.
12. **Show real inputs and outputs:** Reference genuine bundled sample workbooks, generated decks, reports, or demos.
13. **Explain architecture visually:** Use a Mermaid diagram reflecting the actual data flow.
14. **Separate features from limitations:** Clearly separate working, optional/untested, and planned items.
15. **Make contribution and testing easy:** Document test commands, lint/type/security configs, and contributor links.

## Professional Quality & Maintenance
16. **Prioritize information hierarchy:** Keep product overview, demo, and quickstart above deep architecture and security detail.
17. **Use evidence instead of marketing adjectives:** Ban unsubstantiated filler (`revolutionary`, `game-changer`, `seamless`, `enterprise-grade`, `perfectly accurate`).
18. **Keep security and privacy claims precise:** State the actual threat model, CSP, limits, and local-host privacy boundaries; never promise absolute security.
19. **Preserve useful existing information:** Never casually delete valid links, examples, or technical references.
20. **Re-verify everything after every update:** Check relative links, file paths, commands, code snippets, formatting, and test gates (`pytest tests/test_release_hygiene.py -v`).
