"""Word Studio MCP Server & MCP App host for Antigravity.

Hybrid Mode A + Mode B architecture:
- Mode A (live_com): When the target .docx is open in Microsoft Word on Windows,
  reads paragraphs/comments/revisions and applies Track Changes edits & replies
  directly inside the active Microsoft Word window without closing the file.
- Mode B (offline_docx): When the target .docx is not open in Microsoft Word,
  reads/renders the document, inserts native Word <w:comment> annotations, and
  writes native OOXML <w:ins>/<w:del> Track Changes directly to the .docx file.
"""

from __future__ import annotations

import argparse
import asyncio
import json
from html import escape
import os
import sys
from pathlib import Path
from typing import Any

# Ensure sibling modules are importable regardless of cwd
SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from mcp import types
try:
    from mcp.server.mcpserver import MCPServer
except ModuleNotFoundError as exc:
    # SDK 2.x renamed FastMCP; support the tested 1.29.x API as well.
    if exc.name not in {"mcp.server.mcpserver", "mcp.server.mcpserver.server"}:
        raise
    from mcp.server.fastmcp import FastMCP as MCPServer

import docx_offline
import word_com


APP_URI = "ui://word-studio/app.html"
UI_HTML_PATH = PLUGIN_ROOT / "ui" / "dist" / "app.html"

# Managed plugin roots can be read-only. The host's persistent data directory
# takes precedence; keep runtime history out of the source/install directory.
DATA_DIR = Path(os.environ.get("PLUGIN_DATA") or (
    Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share") / "word-studio"
))


def _recent_file_path() -> Path:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    return DATA_DIR / "recent.json"


def _load_recent() -> list[str]:
    try:
        p = _recent_file_path()
        if not p.exists():
            return []
        items = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(items, list):
            return [str(x) for x in items if isinstance(x, str) and os.path.exists(x)][:15]
    except Exception:
        pass
    return []


def _remember_recent(file_path: str | None) -> None:
    if not file_path:
        return
    if file_path.startswith("http://") or file_path.startswith("https://"):
        return
    abs_p = os.path.abspath(file_path)
    if not os.path.exists(abs_p) or not abs_p.lower().endswith(".docx"):
        return
    items = _load_recent()
    norm_new = os.path.normcase(abs_p)
    items = [x for x in items if os.path.normcase(x) != norm_new]
    items.insert(0, abs_p)
    try:
        _recent_file_path().write_text(json.dumps(items[:15], ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _resolve_target(file_path: str | None) -> tuple[str, str | None]:
    """Return ('live_com' | 'offline_docx' | 'none', resolved_path)."""
    is_open, live_path = word_com.is_open_in_word(file_path)
    if is_open:
        if live_path:
            _remember_recent(live_path)
        return "live_com", live_path

    if file_path:
        abs_p = os.path.abspath(file_path)
        if os.path.isfile(abs_p) and abs_p.lower().endswith(".docx"):
            _remember_recent(abs_p)
            return "offline_docx", abs_p

    return "none", None


def _build_ui_state(file_path: str | None = None, start_para: int = 1, max_paras: int = 100) -> dict[str, Any]:
    open_info = word_com.list_open_documents()
    doc_data: dict[str, Any] | None = None
    error: str | None = None
    try:
        mode, resolved = _resolve_target(file_path)
    except Exception as exc:
        # An inaccessible or busy Word instance must never trigger offline edits.
        mode, resolved = "none", None
        error = str(exc)

    if mode == "live_com":
        res = word_com.read_document(resolved, start_para=start_para, max_paras=max_paras, include_tables=True)
        if res.get("ok"):
            doc_data = res
        else:
            error = res.get("error")
    elif mode == "offline_docx" and resolved:
        res = docx_offline.read_document(resolved, start_para=start_para, max_paras=max_paras, include_tables=True)
        if res.get("ok"):
            doc_data = res
        else:
            error = res.get("error")
    elif file_path and error is None:
        error = f"文件不存在、不是 .docx，或未在 Word 中打开: {file_path}"

    return {
        "ok": error is None,
        "error": error,
        "mode": mode,
        "requested_path": file_path,
        "resolved_path": resolved,
        "word_running": open_info.get("word_running", False),
        "open_docs": open_info.get("documents", []),
        "recent_files": _load_recent(),
        "doc": doc_data,
    }


def _tool_result(summary: str, payload: dict[str, Any], is_error: bool = False) -> types.CallToolResult:
    # Validate the wire spelling, shared by SDK 1.x and 2.x. Their Python
    # attribute spellings differ (structuredContent vs structured_content).
    return types.CallToolResult.model_validate({
        "content": [{"type": "text", "text": summary}],
        "structuredContent": payload,
        "isError": is_error,
    })


mcp = MCPServer("word-studio")

INLINE_META = {
    "ui": {"resourceUri": APP_URI},
}

PANE_META = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Word Studio"},
            {"type": "global", "title": "Word Studio"},
        ]
    },
}

APP_ONLY_META = {"ui": {"visibility": ["app"]}}


@mcp.resource(
    APP_URI,
    name="Word Studio App",
    description="Interactive hybrid Word preview, comment manager, and live Microsoft Word COM panel.",
    mime_type="text/html;profile=mcp-app",
    meta={"ui": {"prefersBorder": False, "csp": {"connectDomains": [], "resourceDomains": []}}},
)
def word_studio_html() -> str:
    override = os.environ.get("WORD_STUDIO_APP_HTML")
    html_path = Path(override) if override else UI_HTML_PATH
    if not html_path.exists():
        return (
            "<!doctype html><html><body style='font-family:sans-serif;padding:24px'>"
            "<h3>Word Studio UI bundle not built</h3>"
            f"<p>Expected: {escape(str(html_path))}</p></body></html>"
        )
    return html_path.read_text(encoding="utf-8")


# ---------------------------------------------------------------------------
# Model-facing + UI-driving tools
# ---------------------------------------------------------------------------

@mcp.tool(
    name="open_word_studio",
    title="Word Studio",
    description=(
        "Open or refresh the Word Studio side pane for live Microsoft Word COM sync or offline .docx preview. "
        "Leave file_path empty to automatically connect to the currently active Microsoft Word document. "
        "Call again after making edits to refresh the open side pane."
    ),
    meta=PANE_META,
)
async def open_word_studio(file_path: str | None = None) -> types.CallToolResult:
    state = await asyncio.to_thread(_build_ui_state, file_path, 1, 100)
    mode = state["mode"]
    doc = state.get("doc")
    if doc:
        unresolved = sum(1 for c in doc.get("comments", []) if not c.get("resolved"))
        summary = (
            f"Word Studio opened [{mode}]: {doc.get('name')} "
            f"({doc.get('total_paragraphs')} paragraphs, {unresolved} open comments, "
            f"path: {doc.get('full_name')})."
        )
    elif state.get("error"):
        summary = f"Word Studio opened with notice: {state['error']}"
    else:
        open_n = len(state.get("open_docs", []))
        summary = (
            f"Word Studio opened (no active document selected; {open_n} open Word docs, "
            f"{len(state.get('recent_files', []))} recent files)."
        )
    return _tool_result(summary, state, is_error=not state.get("ok", False))


@mcp.tool(
    name="preview_word_inline",
    title="Preview Word Inline in Chat",
    description=(
        "Render the interactive Word Studio document preview and comments widget directly INLINE inside "
        "the normal Antigravity conversation stream (instead of the side pane). "
        "Leave file_path empty to connect automatically to the currently active Microsoft Word document."
    ),
    meta=INLINE_META,
)
async def preview_word_inline(file_path: str | None = None) -> types.CallToolResult:
    state = await asyncio.to_thread(_build_ui_state, file_path, 1, 100)
    mode = state["mode"]
    doc = state.get("doc")
    if doc:
        unresolved = sum(1 for c in doc.get("comments", []) if not c.get("resolved"))
        summary = (
            f"Word preview rendered inline [{mode}]: {doc.get('name')} "
            f"({doc.get('total_paragraphs')} paragraphs, {unresolved} open comments, "
            f"path: {doc.get('full_name')})."
        )
    elif state.get("error"):
        summary = f"Word inline preview notice: {state['error']}"
    else:
        open_n = len(state.get("open_docs", []))
        summary = (
            f"Word inline preview ready (no active document selected; {open_n} open Word docs, "
            f"{len(state.get('recent_files', []))} recent files)."
        )
    return _tool_result(summary, state, is_error=not state.get("ok", False))


@mcp.tool(
    name="list_open_word_docs",
    title="List Open Word Documents",
    description="List documents in the COM-registered Microsoft Word instance on Windows (other independently launched instances may not be visible).",
)
async def list_open_word_docs() -> str:
    res = await asyncio.to_thread(word_com.list_open_documents)
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="read_word_document",
    title="Read Word Document",
    description=(
        "Read paragraphs, tables, Track Changes, and comments from a Word document. "
        "Automatically uses live Microsoft Word COM if the file is open in Word (or if file_path is omitted "
        "and Word has an active document), otherwise reads the .docx file offline."
    ),
)
async def read_word_document(
    file_path: str | None = None,
    start_para: int = 1,
    max_paras: int = 80,
    include_tables: bool = True,
) -> str:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.read_document, resolved, start_para, max_paras, include_tables)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.read_document, resolved, start_para, max_paras, include_tables)
    else:
        res = {
            "ok": False,
            "error": (
                f"No open Word document matched and file not found: {file_path}"
                if file_path
                else "No Microsoft Word document is currently open. Provide file_path to open an offline .docx."
            ),
        }
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="read_word_comments",
    title="Read Word Comments",
    description=(
        "Read all comments (author, date, quoted anchor text, paragraph index/context, replies, resolved status) "
        "from the active Microsoft Word document (without closing it) or an offline .docx file."
    ),
)
async def read_word_comments(
    file_path: str | None = None,
    include_resolved: bool = False,
) -> str:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.read_comments, resolved, include_resolved)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.read_comments, resolved, include_resolved)
    else:
        res = {
            "ok": False,
            "error": (
                f"Document not open in Word and not found on disk: {file_path}"
                if file_path
                else "No Microsoft Word document is currently open. Provide file_path."
            ),
        }
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="apply_word_edit",
    title="Edit Word Document (Track Changes)",
    description=(
        "Apply a targeted text edit to a Word document. If open in Microsoft Word, edits directly in the live "
        "Word window without closing it; otherwise writes native OOXML to the .docx file. "
        "Track Changes is ON by default so every edit is reviewable and reversible. "
        "Can also reply to and/or resolve a comment in the same step."
    ),
)
async def apply_word_edit(
    replacement_text: str,
    file_path: str | None = None,
    target_text: str | None = None,
    comment_id: str | None = None,
    paragraph_index: int | None = None,
    track_changes: bool = True,
    author: str = "Antigravity",
    reply_to_comment: str | None = None,
    resolve_comment: bool = False,
    force_fields: bool = False,
) -> str:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(
            word_com.apply_edit,
            resolved,
            target_text,
            replacement_text,
            comment_id,
            paragraph_index,
            track_changes,
            author,
            reply_to_comment,
            resolve_comment,
            force_fields,
        )
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(
            docx_offline.apply_edit,
            resolved,
            target_text,
            replacement_text,
            comment_id,
            paragraph_index,
            track_changes,
            author,
            reply_to_comment,
            resolve_comment,
        )
    else:
        res = {
            "ok": False,
            "error": (
                f"Document not open in Word and not found on disk: {file_path}"
                if file_path
                else "No Microsoft Word document is currently open. Provide file_path."
            ),
        }
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="add_word_comment",
    title="Add Word Comment",
    description=(
        "Add a real native Word comment anchored to target_text or paragraph_index. "
        "Works both live inside an open Microsoft Word window and offline on a .docx file."
    ),
)
async def add_word_comment(
    comment_text: str,
    file_path: str | None = None,
    target_text: str | None = None,
    paragraph_index: int | None = None,
    author: str = "User",
) -> str:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.add_comment, resolved, comment_text, target_text, paragraph_index, author)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.add_comment, resolved, comment_text, target_text, paragraph_index, author)
    else:
        res = {"ok": False, "error": "No open Word document and no valid file_path provided."}
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="reply_or_resolve_comment",
    title="Reply or Resolve Word Comment",
    description="Reply to an existing Word comment and/or mark it resolved/unresolved (works in live COM and offline mode).",
)
async def reply_or_resolve_comment(
    comment_id: str,
    file_path: str | None = None,
    reply_text: str | None = None,
    resolve: bool | None = None,
    author: str = "Antigravity",
) -> str:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.reply_or_resolve_comment, resolved, comment_id, reply_text, resolve, author)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.reply_or_resolve_comment, resolved, comment_id, reply_text, resolve, author)
    else:
        res = {"ok": False, "error": "No open Word document and no valid file_path provided."}
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(
    name="save_word_document",
    title="Save Open Word Document",
    description="Save an open Microsoft Word document via COM (live_com mode only).",
)
async def save_word_document(file_path: str | None = None) -> str:
    res = await asyncio.to_thread(word_com.save_document, file_path)
    return json.dumps(res, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# App-only tools (called exclusively by the Word Studio MCP App UI)
# ---------------------------------------------------------------------------

@mcp.tool(name="app_load_state", meta=APP_ONLY_META)
async def app_load_state(
    file_path: str | None = None,
    start_para: int = 1,
    max_paras: int = 100,
) -> types.CallToolResult:
    state = await asyncio.to_thread(_build_ui_state, file_path, start_para, max_paras)
    return _tool_result("loaded" if state.get("ok") else str(state.get("error")), state, is_error=not state.get("ok", False))


@mcp.tool(name="app_add_comment", meta=APP_ONLY_META)
async def app_add_comment(
    comment_text: str,
    paragraph_index: int,
    file_path: str | None = None,
    target_text: str | None = None,
    author: str = "User",
) -> types.CallToolResult:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.add_comment, resolved, comment_text, target_text, paragraph_index, author)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.add_comment, resolved, comment_text, target_text, paragraph_index, author)
    else:
        res = {"ok": False, "error": "No document loaded."}
    state = await asyncio.to_thread(_build_ui_state, resolved or file_path, 1, 100)
    return _tool_result("comment added" if res.get("ok") else str(res.get("error")), {"action": res, "state": state}, is_error=not res.get("ok", False))


@mcp.tool(name="app_resolve_comment", meta=APP_ONLY_META)
async def app_resolve_comment(
    comment_id: str,
    resolve: bool,
    file_path: str | None = None,
) -> types.CallToolResult:
    mode, resolved = await asyncio.to_thread(_resolve_target, file_path)
    if mode == "live_com":
        res = await asyncio.to_thread(word_com.reply_or_resolve_comment, resolved, comment_id, None, resolve, None)
    elif mode == "offline_docx" and resolved:
        res = await asyncio.to_thread(docx_offline.reply_or_resolve_comment, resolved, comment_id, None, resolve, "User")
    else:
        res = {"ok": False, "error": "No document loaded."}
    state = await asyncio.to_thread(_build_ui_state, resolved or file_path, 1, 100)
    return _tool_result("updated" if res.get("ok") else str(res.get("error")), {"action": res, "state": state}, is_error=not res.get("ok", False))


@mcp.tool(name="app_focus_in_word", meta=APP_ONLY_META)
async def app_focus_in_word(
    file_path: str | None = None,
    comment_id: str | None = None,
    paragraph_index: int | None = None,
) -> types.CallToolResult:
    res = await asyncio.to_thread(word_com.focus_in_word, file_path, comment_id, paragraph_index)
    return _tool_result("focused", res, is_error=not res.get("ok", False))


@mcp.tool(name="app_open_in_word", meta=APP_ONLY_META)
async def app_open_in_word(file_path: str) -> types.CallToolResult:
    res = await asyncio.to_thread(word_com.open_in_word, file_path)
    state = await asyncio.to_thread(_build_ui_state, file_path, 1, 100)
    return _tool_result("opened in Word", {"action": res, "state": state}, is_error=not res.get("ok", False))


@mcp.tool(name="app_save_word", meta=APP_ONLY_META)
async def app_save_word(file_path: str | None = None) -> types.CallToolResult:
    res = await asyncio.to_thread(word_com.save_document, file_path)
    state = await asyncio.to_thread(_build_ui_state, file_path, 1, 100)
    return _tool_result("saved", {"action": res, "state": state}, is_error=not res.get("ok", False))


@mcp.tool(name="app_scan_docx", meta=APP_ONLY_META)
async def app_scan_docx(directory: str | None = None) -> types.CallToolResult:
    """List .docx files in a directory (defaults to Desktop & Documents) for quick picking."""
    def _scan() -> dict[str, Any]:
        targets = []
        if directory and os.path.isdir(directory):
            roots = [Path(directory)]
        else:
            home = Path.home()
            roots = [p for p in [home / "Desktop", home / "Documents"] if p.is_dir()]
        for r in roots:
            try:
                for entry in sorted(r.glob("*.docx"), key=lambda x: x.stat().st_mtime, reverse=True)[:15]:
                    if entry.name.startswith("~$"):
                        continue
                    targets.append({"name": entry.name, "path": str(entry)})
            except Exception:
                pass
        return {"ok": True, "files": targets[:25]}

    res = await asyncio.to_thread(_scan)
    return _tool_result("scanned", res)


def main() -> None:
    global DATA_DIR
    parser = argparse.ArgumentParser(description="Word Studio MCP Server")
    parser.add_argument("--data-dir", default=None, help="Persistent plugin data directory")
    args, _ = parser.parse_known_args()
    if args.data_dir:
        DATA_DIR = Path(args.data_dir)
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
