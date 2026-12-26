---
name: humanize-copy
description: Enforce direct, concrete finance-analyst and staff-engineer prose for OfficePilot README, slides, errors, audit reports, and MCP tool descriptions.
---

# Humanize Copy

Write like a senior finance analyst presenting to a CFO and a staff engineer reading a post-mortem. Every sentence should earn its space.

## Scope

- `README.md`, docstrings exposed as MCP tool descriptions, CLI help text
- PowerPoint slide titles, subtitles, and executive takeaways
- Validation findings, remediation messages, and HTML audit report summaries

## Banned Patterns

- Cliché filler words: `delve`, `tapestry`, `seamless`, `game-changer`, `revolutionize`, `leverage` (when `use` works), `unlock`, `robust`, `cutting-edge`, `empower`, `synergy`, `holistic`, `elevate`
- Throat-clearing openers: `in today's fast-paced world`, `it is important to note`, `in order to`, `please note that`
- Punctuation and emoji clutter: stacked em-dashes, exclamation marks in analytical findings, decorative rocket/sparkle/fire emoji

## Required Style

1. **Lead with numbers and locations.**
   - Weak: `Revenue shows robust growth across periods.`
   - Strong: `Revenue rose 14.2% YoY ($42.1M to $48.1M); see IS!C6:D6.`
2. **State exact remediation steps on errors.**
   - Weak: `Balance sheet validation encountered an issue.`
   - Strong: `BS tie-out failed in FY25 (BS!E32): Assets $112.4M != Liabilities + Equity $111.9M (delta $0.5M). Check retained earnings roll-forward in BS!E29.`
3. **Keep bullets tight.** One fact or action per bullet. Prefer verbs over nominalizations (`validate` over `perform validation of`).
4. **Preserve analytical neutrality.** Report variances, stale caches, and formula breaks plainly without hype or hedging.
5. **Match audience.** MCP tool descriptions name exact inputs, return schema highlights, and failure modes so calling agents pick the right tool on the first try.
