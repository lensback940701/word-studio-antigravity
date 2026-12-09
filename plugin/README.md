# Word Studio for Antigravity

Preview Word text and comments inline or in the side pane, add native comments,
and apply tracked text edits. Windows desktop Microsoft Word can remain open
while the plugin operates through COM. Local `.docx` files can also be edited
conservatively through OOXML on Windows, macOS and Linux.

## Installation

Use the complete repository's `install.ps1` (Windows) or `install.sh` (macOS/Linux)
with Python 3.10+. The installer creates the local virtual environment and
machine-specific MCP configuration. Merely copying this directory is insufficient.
No Node.js is required for normal use; the UI is prebuilt.

[Installation guide](https://github.com/lensback940701/word-studio/blob/main/安装说明.md)

## Use

- 在对话里预览当前打开的 Word 文档
- 在右侧面板打开 Word Studio
- Read the specified document's comments and apply tracked edits.

The preview is structured text, not a full Word pagination renderer. Live mode
requires Windows desktop Microsoft Word. Offline mode refuses ambiguous or
unsafe edit ranges, protected documents and files with a Word lock marker.
Review changes before accepting them. Live saving remains under user control;
offline edits write to the requested DOCX.

## Verification and privacy

Automated backend, UI and protocol tests passed during review. Real desktop Word
and Antigravity host behavior were not exercised in that environment. See the
[review report](https://github.com/lensback940701/word-studio/blob/main/docs/REVIEW.md).
The plugin has no telemetry service; document content returned to the host may
enter the conversation and model requests under the host's settings.

Original code: MIT. Bundled UI dependencies retain their own licenses in
[ui/THIRD_PARTY_NOTICES.md](ui/THIRD_PARTY_NOTICES.md).
