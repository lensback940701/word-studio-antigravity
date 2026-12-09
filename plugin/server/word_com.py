"""Live Microsoft Word COM automation engine for Windows.

Connects to an already-running Microsoft Word instance (without launching a
blank window) to inspect open documents, read paragraphs/comments/revisions,
add comments, focus locations in Word, and apply Track Changes edits directly
inside the active Word window without closing the document.
"""

from __future__ import annotations

import os
import threading
from functools import wraps
from urllib.parse import urlsplit, urlunsplit
from datetime import datetime
from typing import Any

try:
    import pythoncom
    import pywintypes
    import win32com.client
    HAS_COM = True
except ImportError:
    pythoncom = None  # type: ignore[assignment]
    pywintypes = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    HAS_COM = False


WD_WITH_IN_TABLE = 12
WD_REVISION_INSERT = 1
WD_REVISION_DELETE = 2
WD_MAIN_TEXT_STORY = 1
MK_E_UNAVAILABLE = -2147221021
CO_E_CLASSSTRING = -2147221005
REGDB_E_CLASSNOTREG = -2147221164
_COM_LOCK = threading.RLock()


def _serialized(func: Any) -> Any:
    """Serialize calls that temporarily modify Word's application-wide state."""
    @wraps(func)
    def call(*args: Any, **kwargs: Any) -> Any:
        with _COM_LOCK:
            return func(*args, **kwargs)
    return call


def _norm_path(path: str) -> str:
    if not path:
        return ""
    if path.lower().startswith(("http://", "https://")):
        parts = urlsplit(path.strip())
        return urlunsplit((parts.scheme.lower(), parts.netloc.lower(), parts.path, parts.query, parts.fragment))
    return os.path.normcase(os.path.abspath(path))


def _get_running_word() -> Any | None:
    """Return running Word.Application COM object, or None if not running."""
    try:
        return win32com.client.GetActiveObject("Word.Application")
    except pywintypes.com_error as exc:
        # The fixed Word.Application ProgID cannot resolve on Windows systems
        # without Word registered, even when pywin32 itself is installed. Those
        # absent-component errors, and an empty running-object table, permit
        # offline mode. Access denied / server busy must still fail closed.
        if getattr(exc, "hresult", None) in {
            MK_E_UNAVAILABLE, CO_E_CLASSSTRING, REGDB_E_CLASSNOTREG,
        }:
            return None
        raise RuntimeError(f"Cannot safely inspect Microsoft Word: {exc}") from exc


def _match_document(app: Any, file_path: str | None) -> Any | None:
    """Resolve an exact path, or an unambiguous bare name; never guess by basename."""
    count = int(app.Documents.Count)
    if count == 0:
        return None
    if not file_path:
        # An inaccessible active document must not silently become Document(1).
        return app.ActiveDocument

    requested = file_path.strip()
    target_norm = _norm_path(requested)
    bare_name = not any(char in requested for char in ("/", "\\", ":"))
    matches = []
    cloud_name_collision = False
    target_base = requested.replace("\\", "/").rsplit("/", 1)[-1]
    for i in range(1, count + 1):
        doc = app.Documents.Item(i)
        # Do not suppress inspection failures: they make an offline fallback unsafe.
        full, name = str(doc.FullName), str(doc.Name)
        if full.lower().startswith(("https://", "http://")) and name.casefold() == target_base.casefold():
            cloud_name_collision = True
        if _norm_path(full) == target_norm:
            matches.append(doc)
        elif bare_name and requested.casefold() == name.casefold():
            matches.append(doc)
    if len(matches) > 1:
        raise ValueError("Multiple open documents match this name. Provide the exact full_name returned by list_open_word_docs.")
    if not matches and cloud_name_collision:
        raise ValueError("A same-named cloud document is open in Word. Use its exact full_name from list_open_word_docs; the local/cloud mapping cannot be verified safely.")
    return matches[0] if matches else None


def _clean_word_text(text: str) -> str:
    return text.replace("\r\x07", "").replace("\x07", "").rstrip("\r\n")


def _safe_date(val: Any) -> str:
    if isinstance(val, datetime):
        return val.isoformat(timespec="seconds")
    try:
        return str(val)
    except Exception:
        return ""


def _para_index_for_pos(doc: Any, pos: int) -> int:
    """Return 1-based paragraph index containing character position `pos`."""
    try:
        end_pos = max(0, int(pos))
        doc_end = int(doc.Content.End)
        probe = min(end_pos + 1, max(doc_end - 1, 0))
        if probe <= 0:
            return 1
        return max(1, int(doc.Range(0, probe).Paragraphs.Count))
    except Exception:
        return 1


@_serialized
def list_open_documents() -> dict[str, Any]:
    """List documents in the COM-registered Microsoft Word instance."""
    if not HAS_COM:
        return {"word_running": False, "documents": []}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"word_running": False, "documents": []}

        active_full = ""
        try:
            if app.Documents.Count > 0:
                active_full = str(app.ActiveDocument.FullName)
        except Exception:
            pass

        docs = []
        for i in range(1, app.Documents.Count + 1):
            doc = app.Documents.Item(i)
            try:
                full = str(doc.FullName)
                name = str(doc.Name)
                saved = bool(doc.Saved)
                track = bool(doc.TrackRevisions)
                # Count top-level comments
                top_comments = 0
                unresolved = 0
                for c_idx in range(1, doc.Comments.Count + 1):
                    c = doc.Comments.Item(c_idx)
                    try:
                        if getattr(c, "Ancestor", None) is not None:
                            continue
                    except Exception:
                        pass
                    top_comments += 1
                    try:
                        if not bool(getattr(c, "Done", False)):
                            unresolved += 1
                    except Exception:
                        unresolved += 1
                docs.append({
                    "name": name,
                    "full_name": full,
                    "saved": saved,
                    "is_active": full == active_full,
                    "track_revisions": track,
                    "comments_count": top_comments,
                    "unresolved_comments_count": unresolved,
                    "paragraphs_count": int(doc.Paragraphs.Count),
                })
            except Exception as exc:
                docs.append({"name": f"Document {i}", "error": str(exc)})

        return {"word_running": True, "documents": docs}
    except Exception as exc:
        return {"word_running": None, "documents": [], "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def is_open_in_word(file_path: str | None) -> tuple[bool, str | None]:
    """Check if `file_path` (or any active doc if None) is currently open in Word."""
    if not HAS_COM:
        return False, None
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return False, None
        doc = _match_document(app, file_path)
        if doc is None:
            return False, None
        return True, str(doc.FullName)
    finally:
        pythoncom.CoUninitialize()


@_serialized
def open_in_word(file_path: str) -> dict[str, Any]:
    """Open a local .docx file in visible Microsoft Word."""
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is only available on Windows with pywin32 installed."}
    abs_path = os.path.abspath(file_path)
    if not os.path.isfile(abs_path) or not abs_path.lower().endswith(".docx"):
        return {"ok": False, "error": f"Expected an existing .docx file: {abs_path}"}

    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            app = win32com.client.Dispatch("Word.Application")
        app.Visible = True
        doc = _match_document(app, abs_path)
        if doc is None:
            doc = app.Documents.Open(abs_path)
        doc.Activate()
        try:
            app.Activate()
        except Exception:
            pass
        return {
            "ok": True,
            "mode": "live_com",
            "name": str(doc.Name),
            "full_name": str(doc.FullName),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


def _extract_comments_from_doc(doc: Any, include_resolved: bool = True) -> list[dict[str, Any]]:
    comments: list[dict[str, Any]] = []
    total = int(doc.Comments.Count)
    for i in range(1, total + 1):
        c = doc.Comments.Item(i)
        # Skip replies in modern threaded comments (they appear under parent.Replies)
        try:
            if getattr(c, "Ancestor", None) is not None:
                continue
        except Exception:
            pass

        done = False
        try:
            done = bool(getattr(c, "Done", False))
        except Exception:
            done = False

        if not include_resolved and done:
            continue

        try:
            quoted = _clean_word_text(str(c.Scope.Text))
            scope_start = int(c.Scope.Start)
            scope_end = int(c.Scope.End)
        except Exception:
            quoted = ""
            scope_start = 0
            scope_end = 0

        para_idx = _para_index_for_pos(doc, scope_start)
        para_context = ""
        try:
            para_context = _clean_word_text(str(doc.Paragraphs.Item(para_idx).Range.Text))
        except Exception:
            pass

        replies = []
        try:
            rep_coll = c.Replies
            for r_idx in range(1, rep_coll.Count + 1):
                rep = rep_coll.Item(r_idx)
                replies.append({
                    "comment_id": str(rep.Index),
                    "author": str(rep.Author),
                    "date": _safe_date(rep.Date),
                    "text": _clean_word_text(str(rep.Range.Text)),
                })
        except Exception:
            pass

        comments.append({
            "comment_id": str(c.Index),
            "author": str(c.Author),
            "date": _safe_date(c.Date),
            "text": _clean_word_text(str(c.Range.Text)),
            "quoted_text": quoted,
            "paragraph_index": para_idx,
            "paragraph_context": para_context[:400],
            "resolved": done,
            "scope_start": scope_start,
            "scope_end": scope_end,
            "replies": replies,
        })
    return comments


@_serialized
def read_comments(file_path: str | None = None, include_resolved: bool = False) -> dict[str, Any]:
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": f"Document is not open in Microsoft Word: {file_path or '(active)'}"}

        comments = _extract_comments_from_doc(doc, include_resolved=include_resolved)
        # Strip internal scope offsets for cleaner tool response if needed (keep useful metadata)
        cleaned = [
            {k: v for k, v in item.items() if k not in ("scope_start", "scope_end")}
            for item in comments
        ]
        return {
            "ok": True,
            "mode": "live_com",
            "name": str(doc.Name),
            "full_name": str(doc.FullName),
            "saved": bool(doc.Saved),
            "track_revisions": bool(doc.TrackRevisions),
            "comments_count": len(cleaned),
            "comments": cleaned,
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def read_document(
    file_path: str | None = None,
    start_para: int = 1,
    max_paras: int = 100,
    include_tables: bool = True,
) -> dict[str, Any]:
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": f"Document is not open in Microsoft Word: {file_path or '(active)'}"}

        total_paras = int(doc.Paragraphs.Count)
        start_idx = max(1, int(start_para))
        end_idx = min(total_paras, start_idx + min(1000, max(1, int(max_paras))) - 1)

        all_comments = _extract_comments_from_doc(doc, include_resolved=True)
        comment_spans = [
            (c["comment_id"], c["scope_start"], c["scope_end"], c["quoted_text"], c["resolved"])
            for c in all_comments
        ]

        paragraphs: list[dict[str, Any]] = []
        for idx in range(start_idx, end_idx + 1):
            p = doc.Paragraphs.Item(idx)
            rng = p.Range
            text = _clean_word_text(str(rng.Text))
            r_start = int(rng.Start)
            r_end = int(rng.End)

            try:
                style_name = str(p.Style.NameLocal)
            except Exception:
                style_name = "Normal"

            try:
                outline = int(p.OutlineLevel)
                heading_level = outline if 1 <= outline <= 9 else 0
            except Exception:
                heading_level = 0

            try:
                in_table = bool(rng.Information(WD_WITH_IN_TABLE))
            except Exception:
                in_table = False

            # Match comments overlapping this paragraph
            para_comments = []
            for cid, c_start, c_end, quoted, resolved in comment_spans:
                if r_start <= c_end and c_start <= r_end and (c_start < r_end or c_start == r_start):
                    para_comments.append({
                        "comment_id": cid,
                        "quoted_text": quoted,
                        "resolved": resolved,
                    })

            # Extract revisions in this paragraph for UI preview
            revisions = []
            try:
                rev_count = int(rng.Revisions.Count)
                if rev_count > 0:
                    for r_i in range(1, min(rev_count, 30) + 1):
                        rev = rng.Revisions.Item(r_i)
                        rtype = int(rev.Type)
                        if rtype in (WD_REVISION_INSERT, WD_REVISION_DELETE):
                            revisions.append({
                                "type": "insert" if rtype == WD_REVISION_INSERT else "delete",
                                "text": _clean_word_text(str(rev.Range.Text)),
                                "author": str(rev.Author),
                            })
            except Exception:
                pass

            paragraphs.append({
                "index": idx,
                "style": style_name,
                "heading_level": heading_level,
                "in_table": in_table,
                "text": text,
                "comments": para_comments,
                "revisions": revisions,
            })

        tables_info = []
        if include_tables:
            try:
                t_count = int(doc.Tables.Count)
                for t_i in range(1, min(t_count, 20) + 1):
                    tbl = doc.Tables.Item(t_i)
                    rows = int(tbl.Rows.Count)
                    cols = int(tbl.Columns.Count)
                    preview_rows = []
                    for r_i in range(1, min(rows, 5) + 1):
                        row_cells = []
                        for c_i in range(1, min(cols, 8) + 1):
                            try:
                                row_cells.append(_clean_word_text(str(tbl.Cell(r_i, c_i).Range.Text)))
                            except Exception:
                                row_cells.append("")
                        preview_rows.append(row_cells)
                    tables_info.append({
                        "table_index": t_i,
                        "rows": rows,
                        "cols": cols,
                        "preview": preview_rows,
                    })
            except Exception:
                pass

        return {
            "ok": True,
            "mode": "live_com",
            "name": str(doc.Name),
            "full_name": str(doc.FullName),
            "saved": bool(doc.Saved),
            "track_revisions": bool(doc.TrackRevisions),
            "total_paragraphs": total_paras,
            "start_para": start_idx,
            "end_para": end_idx,
            "has_more": end_idx < total_paras,
            "paragraphs": paragraphs,
            "tables": tables_info,
            "comments": [
                {k: v for k, v in item.items() if k not in ("scope_start", "scope_end")}
                for item in all_comments
            ],
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


def _trim_para_break(rng: Any) -> Any:
    """Keep the paragraph/cell terminator out of a replacement range."""
    dup = rng.Duplicate
    text = str(dup.Text)
    if text.endswith("\r\x07"):
        dup.End -= 2
    elif text.endswith("\r"):
        dup.End -= 1
    return dup


def _find_matches(container_rng: Any, target_text: str, limit: int = 2) -> list[Any]:
    """Find literal, case-sensitive text without inheriting Word's Find settings.

    Word interprets caret codes even with wildcards disabled. Escape carets and
    confirm the matched text; cap the query to Word's supported Find length.
    Long edits can use a paragraph/comment range instead of a search string.
    """
    if not target_text:
        raise ValueError("target_text must be nonempty when supplied.")
    query = target_text.replace("^", "^^").replace("\r", "^p").replace("\v", "^l")
    if len(query) > 255:
        raise ValueError("target_text exceeds Word's 255-character Find limit. Use paragraph_index without target_text, or select a shorter unique span.")
    matches = []
    end = int(container_rng.End)
    start = int(container_rng.Start)
    while start < end:
        search = container_rng.Duplicate
        search.Start, search.End = start, end
        find = search.Find
        find.ClearFormatting()
        find.Text = query
        find.MatchCase = True
        find.MatchWholeWord = False
        find.MatchWildcards = False
        find.MatchSoundsLike = False
        find.MatchAllWordForms = False
        find.Forward = True
        find.Wrap = 0
        find.Format = False
        # These settings can persist from the user's last interactive Find.
        for setting in ("IgnoreSpace", "IgnorePunct", "MatchPrefix", "MatchSuffix", "MatchPhrase"):
            try:
                setattr(find, setting, False)
            except Exception:
                pass  # Some older Office versions do not expose these flags.
        if not find.Execute():
            break
        left, right = int(search.Start), int(search.End)
        if left < start or right > end or right <= left:
            raise ValueError("Word Find returned an invalid range; no edit was made.")
        if str(search.Text) != target_text:
            raise ValueError("Word Find did not return an exact literal match; no edit was made.")
        matches.append(search.Duplicate)
        if len(matches) >= limit:
            break
        # Advance one Word character from the start so overlapping hits are
        # considered ambiguous too (for example 'aaa' inside 'aaaa').
        start = left + 1
    return matches


def _find_subrange_by_text(container_rng: Any, target_text: str) -> Any | None:
    matches = _find_matches(container_rng, target_text)
    if len(matches) > 1:
        raise ValueError("target_text is ambiguous inside the selected range. Include more surrounding text or a narrower comment scope.")
    return matches[0] if matches else None


def _protected_range_details(doc: Any, rng: Any) -> tuple[bool, bool]:
    """Detect complete fields AND selections contained within a field result."""
    if int(rng.StoryType) != WD_MAIN_TEXT_STORY:
        raise ValueError("Editing comments outside the main document story is not supported.")
    start, end = int(rng.Start), int(rng.End)
    has_fields = int(rng.Fields.Count) > 0
    # Range.Fields can be empty when only part of a displayed citation is
    # selected. Compare with every main-story field's code/result boundaries.
    for i in range(1, int(doc.Fields.Count) + 1):
        field = doc.Fields.Item(i)
        left = min(int(field.Code.Start), int(field.Result.Start)) - 1
        right = max(int(field.Code.End), int(field.Result.End)) + 1
        if (start < right and end > left) or (start == end and left < start < right):
            has_fields = True
            break
    has_note = "\x02" in str(rng.Text) or int(rng.Footnotes.Count) > 0 or int(rng.Endnotes.Count) > 0
    return has_fields, has_note


def _reply_to_comment_obj(comment_obj: Any, reply_text: str) -> tuple[bool, str]:
    """Reply to a Word Comment object (handles modern threaded comments)."""
    try:
        comment_obj.Replies.Add(Range=comment_obj.Scope, Text=reply_text)
        return True, "replied"
    except Exception as exc1:
        try:
            # Fallback signature on some Office builds
            comment_obj.Replies.Add(comment_obj.Scope, reply_text)
            return True, "replied"
        except Exception as exc2:
            return False, f"reply unsupported in this Word build ({exc1} / {exc2})"


@_serialized
def apply_edit(
    file_path: str | None = None,
    target_text: str | None = None,
    replacement_text: str = "",
    comment_id: str | None = None,
    paragraph_index: int | None = None,
    track_changes: bool = True,
    author: str = "Antigravity",
    reply_to_comment: str | None = None,
    resolve_comment: bool = False,
    force_fields: bool = False,
) -> dict[str, Any]:
    """Edit the open Word document live with optional Track Changes and comment reply."""
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    if target_text is not None and not target_text:
        return {"ok": False, "error": "target_text cannot be empty; omit it for an explicit full-paragraph/comment edit."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": f"Document is not open in Microsoft Word: {file_path or '(active)'}"}

        comment_obj = None
        if comment_id is not None and str(comment_id).strip():
            cid_int = int(str(comment_id).strip())
            if cid_int < 1 or cid_int > int(doc.Comments.Count):
                return {"ok": False, "error": f"Comment ID {comment_id} not found (total {doc.Comments.Count})."}
            comment_obj = doc.Comments.Item(cid_int)

        target_rng = None
        resolved_para_idx = paragraph_index

        if comment_obj is not None:
            scope = _trim_para_break(comment_obj.Scope)
            resolved_para_idx = _para_index_for_pos(doc, int(scope.Start))
            if target_text:
                target_rng = _find_subrange_by_text(scope, target_text)
                if target_rng is None:
                    return {
                        "ok": False,
                        "error": f"target_text not found inside comment #{comment_id} scope. Narrow the instruction to this anchor or use paragraph_index explicitly.",
                        "comment_scope": _clean_word_text(str(scope.Text)),
                    }
            else:
                target_rng = scope
                resolved_para_idx = _para_index_for_pos(doc, int(scope.Start))
        elif paragraph_index is not None:
            p_idx = int(paragraph_index)
            if p_idx < 1 or p_idx > int(doc.Paragraphs.Count):
                return {"ok": False, "error": f"paragraph_index {p_idx} out of range (1..{doc.Paragraphs.Count})."}
            para_rng = _trim_para_break(doc.Paragraphs.Item(p_idx).Range)
            if target_text:
                target_rng = _find_subrange_by_text(para_rng, target_text)
                if target_rng is None:
                    return {
                        "ok": False,
                        "error": f"target_text not found in paragraph {p_idx}.",
                        "paragraph_text": _clean_word_text(str(para_rng.Text)),
                    }
            else:
                target_rng = para_rng
        elif target_text:
            target_rng = _find_subrange_by_text(doc.Content, target_text)
            if target_rng is None:
                return {"ok": False, "error": "target_text not found in document."}
            resolved_para_idx = _para_index_for_pos(doc, int(target_rng.Start))
        else:
            return {"ok": False, "error": "Provide at least one of comment_id, paragraph_index, or target_text."}

        # Never replace table structural markers, even with force_fields=True.
        raw_text = str(target_rng.Text)
        old_text = _clean_word_text(raw_text)
        if "\x07" in raw_text or "\x07" in replacement_text:
            return {"ok": False, "error": "Target/replacement includes table structural markers. Edit one cell's plain text at a time."}
        if int(target_rng.StoryType) != WD_MAIN_TEXT_STORY:
            return {"ok": False, "error": "Only main document text edits are supported."}
        if not force_fields:
            # Inspection failures propagate; an unchecked range is not safe.
            has_fields, has_footnote = _protected_range_details(doc, target_rng)
            if has_fields or has_footnote:
                return {
                    "ok": False,
                    "error": (
                        "Target intersects Word fields (citations/cross-references) or footnote/endnote markers. "
                        "Narrow target_text to plain text outside the field. force_fields=True explicitly bypasses this protection."
                    ),
                    "has_fields": has_fields,
                    "has_footnote": has_footnote,
                    "range_text": old_text,
                }
            if "\x01" in raw_text or int(target_rng.InlineShapes.Count) > 0:
                return {"ok": False, "error": "Target contains an inline object/image. Narrow the edit to plain text."}

        orig_track = bool(doc.TrackRevisions)
        orig_user = None
        try:
            orig_user = str(app.UserName)
        except Exception:
            pass

        try:
            if track_changes:
                doc.TrackRevisions = True
                if author and orig_user is not None:
                    try:
                        app.UserName = author
                    except Exception:
                        pass
            else:
                doc.TrackRevisions = False

            target_rng.Text = replacement_text

            # Scroll active Word window to show the edit
            try:
                app.ActiveWindow.ScrollIntoView(target_rng, True)
            except Exception:
                pass
        finally:
            try:
                doc.TrackRevisions = orig_track
            except Exception:
                pass
            if orig_user is not None:
                try:
                    app.UserName = orig_user
                except Exception:
                    pass

        reply_status = None
        warnings = []
        resolved_state = False
        if comment_obj is not None:
            try:
                if author and orig_user is not None:
                    try:
                        app.UserName = author
                    except Exception:
                        pass
                if reply_to_comment:
                    ok_rep, msg_rep = _reply_to_comment_obj(comment_obj, reply_to_comment)
                    reply_status = msg_rep if ok_rep else f"warning: {msg_rep}"
                    if not ok_rep:
                        warnings.append(f"Text edited, but comment reply failed: {msg_rep}")
                if resolve_comment:
                    try:
                        comment_obj.Done = True
                    except Exception as exc:
                        warnings.append(f"Text edited, but resolving the comment failed: {exc}")
                try:
                    resolved_state = bool(comment_obj.Done)
                except Exception as exc:
                    warnings.append(f"Text edited, but comment state could not be read: {exc}")
            finally:
                if orig_user is not None:
                    try:
                        app.UserName = orig_user
                    except Exception:
                        pass

        return {
            "ok": True,
            "mode": "live_com",
            "name": str(doc.Name),
            "full_name": str(doc.FullName),
            "paragraph_index": resolved_para_idx,
            "track_changes_used": track_changes,
            "old_text": old_text,
            "new_text": replacement_text,
            "comment_id": comment_id,
            "reply_status": reply_status,
            "resolved": resolved_state,
            "warnings": warnings,
            "saved": bool(doc.Saved),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def add_comment(
    file_path: str | None = None,
    comment_text: str = "",
    target_text: str | None = None,
    paragraph_index: int | None = None,
    author: str | None = None,
) -> dict[str, Any]:
    """Add a comment directly inside the open Word document."""
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    if not comment_text.strip():
        return {"ok": False, "error": "comment_text cannot be empty."}

    if target_text is not None and not target_text:
        return {"ok": False, "error": "target_text cannot be empty; omit it for an explicit full-paragraph/comment edit."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": f"Document is not open in Microsoft Word: {file_path or '(active)'}"}

        if paragraph_index is not None:
            p_idx = int(paragraph_index)
            if p_idx < 1 or p_idx > int(doc.Paragraphs.Count):
                return {"ok": False, "error": f"paragraph_index {p_idx} out of range."}
            para_rng = _trim_para_break(doc.Paragraphs.Item(p_idx).Range)
            if target_text:
                rng = _find_subrange_by_text(para_rng, target_text)
                if rng is None:
                    return {"ok": False, "error": f"target_text not found in paragraph {p_idx}; no comment was added."}
            else:
                rng = para_rng
        elif target_text:
            rng = _find_subrange_by_text(doc.Content, target_text)
            if rng is None:
                return {"ok": False, "error": "target_text not found in document."}
        else:
            rng = app.Selection.Range
            if _norm_path(str(rng.Document.FullName)) != _norm_path(str(doc.FullName)):
                return {"ok": False, "error": "The current Word selection belongs to another document. Specify target_text or paragraph_index."}

        if int(rng.StoryType) != WD_MAIN_TEXT_STORY:
            return {"ok": False, "error": "Only main document text comments are supported."}

        orig_user = None
        if author:
            try:
                orig_user = str(app.UserName)
                app.UserName = author
            except Exception:
                orig_user = None

        try:
            new_c = doc.Comments.Add(Range=rng, Text=comment_text)
            cid = str(new_c.Index)
            quoted = _clean_word_text(str(new_c.Scope.Text))
            p_idx = _para_index_for_pos(doc, int(new_c.Scope.Start))
        finally:
            if orig_user is not None:
                try:
                    app.UserName = orig_user
                except Exception:
                    pass

        return {
            "ok": True,
            "mode": "live_com",
            "comment_id": cid,
            "paragraph_index": p_idx,
            "quoted_text": quoted,
            "text": comment_text,
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def reply_or_resolve_comment(
    file_path: str | None = None,
    comment_id: str = "",
    reply_text: str | None = None,
    resolve: bool | None = None,
    author: str | None = None,
) -> dict[str, Any]:
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": f"Document is not open in Microsoft Word: {file_path or '(active)'}"}

        cid_int = int(str(comment_id).strip())
        if cid_int < 1 or cid_int > int(doc.Comments.Count):
            return {"ok": False, "error": f"Comment ID {comment_id} not found."}

        c = doc.Comments.Item(cid_int)
        orig_user = None
        if author:
            try:
                orig_user = str(app.UserName)
                app.UserName = author
            except Exception:
                orig_user = None

        reply_status = None
        reply_ok = True
        try:
            if reply_text:
                reply_ok, msg_rep = _reply_to_comment_obj(c, reply_text)
                reply_status = msg_rep if reply_ok else f"warning: {msg_rep}"
            if resolve is not None:
                try:
                    c.Done = bool(resolve)
                except Exception as exc:
                    return {"ok": False, "error": f"Failed to set Done state: {exc}"}
        finally:
            if orig_user is not None:
                try:
                    app.UserName = orig_user
                except Exception:
                    pass

        return {
            "ok": reply_ok,
            "error": None if reply_ok else reply_status,
            "mode": "live_com",
            "comment_id": str(c.Index),
            "reply_status": reply_status,
            "resolved": bool(getattr(c, "Done", False)),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def focus_in_word(
    file_path: str | None = None,
    comment_id: str | None = None,
    paragraph_index: int | None = None,
) -> dict[str, Any]:
    """Bring Word to focus and scroll/select the target comment or paragraph."""
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": "Target document is not open in Word."}

        doc.Activate()
        rng = None
        if comment_id is not None and str(comment_id).strip():
            cid_int = int(str(comment_id).strip())
            if not 1 <= cid_int <= int(doc.Comments.Count):
                return {"ok": False, "error": f"Comment ID {comment_id} not found."}
            rng = doc.Comments.Item(cid_int).Scope
        elif paragraph_index is not None:
            p_idx = int(paragraph_index)
            if not 1 <= p_idx <= int(doc.Paragraphs.Count):
                return {"ok": False, "error": f"paragraph_index {p_idx} out of range."}
            rng = _trim_para_break(doc.Paragraphs.Item(p_idx).Range)

        if rng is not None:
            rng.Select()
            try:
                app.ActiveWindow.ScrollIntoView(rng, True)
            except Exception:
                pass

        try:
            app.Activate()
        except Exception:
            pass

        return {"ok": True, "mode": "live_com", "focused": True}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()


@_serialized
def save_document(file_path: str | None = None) -> dict[str, Any]:
    """Save an open Microsoft Word document."""
    if not HAS_COM:
        return {"ok": False, "error": "Live Microsoft Word COM automation is not available on this system."}
    pythoncom.CoInitialize()
    try:
        app = _get_running_word()
        if app is None:
            return {"ok": False, "error": "Microsoft Word is not running."}
        doc = _match_document(app, file_path)
        if doc is None:
            return {"ok": False, "error": "Target document is not open in Word."}
        if not str(doc.Path):
            return {"ok": False, "error": "Save this untitled document once in Word before requesting an automatic save."}
        doc.Save()
        return {
            "ok": True,
            "mode": "live_com",
            "name": str(doc.Name),
            "full_name": str(doc.FullName),
            "saved": bool(doc.Saved),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        pythoncom.CoUninitialize()
