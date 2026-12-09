# Changelog

## 1.0.1 — 2026-12-09

First reviewed open-source version, based on the supplied 1.0.0 package.

- Preserve mixed text formatting when adding offline comments and creating tracked deletions.
- Protect field results, existing revisions, content controls, comment boundaries and document protections.
- Reject ambiguous target text, invalid comment anchors and mismatched live-document identities.
- Check offline files for external changes and Word lock files before replacement.
- Harden XML/ZIP parsing and preserve alternative OOXML comment relationship paths.
- Serialize COM operations and protect table-cell terminators and ranges inside fields.
- Keep offline mode usable on Windows when Word is not registered, while rejecting busy or inaccessible live Word instances.
- Fix unsafe UI rendering, stale document/composer state and false success notifications.
- Load comment paragraphs outside the currently visible page.
- Make installer path handling safe, validate uninstall targets, retain upgrade backups and recover failed upgrades.
- Pin the tested MCP/lxml versions and frontend dependency graph; regenerate the prebuilt UI and third-party license notices.
- Add regression tests, protocol integration tests, license and documented verification boundaries.
- Explain both core features, active-document editing without closing Word, and Antigravity App/IDE UI differences; add a generated hero and an editable workflow diagram.

Desktop Microsoft Word behavior, all Office versions and Antigravity host rendering were not verified in the review environment. See [docs/REVIEW.md](docs/REVIEW.md).

## 1.0.0

Original supplied package: live Word COM operations, offline DOCX operations, MCP server, inline and side-panel preview, and installer scripts.
