# Third-party notices

The MIT license at the repository root applies to original Word Studio code.
Third-party components retain their own licenses.

The prebuilt UI includes code from `@modelcontextprotocol/ext-apps`,
`@modelcontextprotocol/sdk`, `zod`, and `zod-to-json-schema`.
The complete license texts supplied by those packages are preserved in
[plugin/ui/THIRD_PARTY_NOTICES.md](plugin/ui/THIRD_PARTY_NOTICES.md), which is
regenerated from the locked packages by `npm run build`.

In particular, the supplied `ext-apps` license contains Apache-2.0 terms and
residual MIT terms; its package metadata alone does not describe all terms.

Python dependencies (`mcp`, `lxml`, and Windows-only `pywin32`) are installed
separately by pip. Their license files remain with their distributions.
Build and test dependencies are recorded in the frontend lockfile and are
not included in the shipped HTML except where listed in its generated notices.
