"""Offline OOXML (.docx) reading, commenting, and Track Changes editing engine.

Operates directly on .docx ZIP/XML archives with lxml. Edits are deliberately
limited to unambiguous, contiguous plain-text runs; complex inline structures
are left intact. Produces Word <w:comment>, <w:ins>, and <w:del> markup.
"""

from __future__ import annotations

import copy
import hashlib
import io
import os
import posixpath
import re
import stat
import tempfile
import threading
import zipfile
from datetime import datetime, timezone
from functools import wraps
from typing import Any
from urllib.parse import unquote

from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_EXT_REL_TYPE = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
COMMENTS_EXT_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"

MAX_ARCHIVE_BYTES = 512 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 512 * 1024 * 1024
MAX_XML_BYTES = 32 * 1024 * 1024
MAX_ARCHIVE_ENTRIES = 20000

# Keep the complete load/edit/save transaction indivisible between MCP worker
# threads. A save-only lock would still allow two callers to edit stale copies.
# Digest and Word-lock checks separately guard against external writers.
_OFFLINE_TRANSACTION_LOCK = threading.RLock()


def _parse_xml(raw: bytes) -> etree._Element:
    """Do not load DTDs, resolve entities, or permit network access."""
    root = etree.fromstring(raw, parser=etree.XMLParser(
        resolve_entities=False, load_dtd=False, no_network=True,
    ))
    if root.getroottree().docinfo.doctype:
        raise ValueError("DOCX XML containing a DTD is not supported.")
    return root


class _DocxParts(dict):
    """Archive parts plus the original bytes' digest for a lost-update check."""

    source_path: str
    source_digest: bytes
    source_mode: int


def _assert_not_locked(file_path: str) -> None:
    lock_path = os.path.join(os.path.dirname(file_path), "~$" + os.path.basename(file_path))
    if os.path.exists(lock_path):
        raise ValueError("A Word lock file exists. Use live Word mode or close the document before offline editing.")


def _offline_api(func):
    @wraps(func)
    def wrapped(*args, **kwargs):
        try:
            with _OFFLINE_TRANSACTION_LOCK:
                return func(*args, **kwargs)
        except (OSError, ValueError, KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
            return {"ok": False, "mode": "offline_docx", "error": str(exc)}
    return wrapped


def _document_body(root: etree._Element) -> etree._Element:
    body = root.find(_w("body"))
    if root.tag != _w("document") or body is None:
        raise ValueError("Unsupported document XML; offline mode requires transitional WordprocessingML.")
    return body


def _related_part(parts: dict[str, bytes], relation_type: str, default: str) -> str:
    """Resolve package relationships instead of assuming Word's usual filenames."""
    raw = parts.get("word/_rels/document.xml.rels")
    if not raw:
        return default
    rels = [rel for rel in _parse_xml(raw) if rel.get("Type") == relation_type]
    if not rels:
        return default
    if len(rels) != 1 or rels[0].get("TargetMode", "Internal") != "Internal":
        raise ValueError("Unsupported or ambiguous comments relationship.")
    target = unquote(rels[0].get("Target", ""))
    path = posixpath.normpath(target.lstrip("/") if target.startswith("/") else "word/" + target)
    if not target or path.startswith("../") or "\\" in path or ":" in path:
        raise ValueError("Invalid comments package relationship target.")
    if path not in parts:
        raise ValueError("A referenced comments package part is missing.")
    return path


def _store_comments(parts: dict[str, bytes], comments_root: etree._Element, ext_root: etree._Element) -> None:
    comments_key = _related_part(parts, COMMENTS_REL_TYPE, "word/comments.xml")
    extended_key = _related_part(parts, COMMENTS_EXT_REL_TYPE, "word/commentsExtended.xml")
    parts[comments_key] = etree.tostring(comments_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts[extended_key] = etree.tostring(ext_root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _w14(tag: str) -> str:
    return f"{{{W14_NS}}}{tag}"


def _w15(tag: str) -> str:
    return f"{{{W15_NS}}}{tag}"


def _now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _load_docx_parts(file_path: str) -> dict[str, bytes]:
    path = os.path.realpath(file_path)
    if not path.lower().endswith(".docx"):
        raise ValueError("Offline mode supports .docx files only.")
    if os.path.getsize(path) > MAX_ARCHIVE_BYTES:
        raise ValueError("DOCX archive exceeds the 512 MiB offline size limit.")
    with open(path, "rb") as source:
        raw = source.read(MAX_ARCHIVE_BYTES + 1)
        source_mode = stat.S_IMODE(os.fstat(source.fileno()).st_mode)
    if len(raw) > MAX_ARCHIVE_BYTES:
        raise ValueError("DOCX archive exceeds the 512 MiB offline size limit.")
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
        entries = zf.infolist()
        if len(entries) > MAX_ARCHIVE_ENTRIES:
            raise ValueError("DOCX archive contains too many entries.")
        names = [entry.filename for entry in entries]
        if len(set(names)) != len(names):
            raise ValueError("DOCX contains duplicate archive entries.")
        if sum(entry.file_size for entry in entries) > MAX_UNCOMPRESSED_BYTES:
            raise ValueError("DOCX uncompressed content exceeds the 512 MiB offline limit.")
        for entry in entries:
            if (entry.filename.startswith(("/", "\\")) or "\\" in entry.filename
                    or ".." in entry.filename.split("/")):
                raise ValueError("DOCX contains an invalid package part path.")
            if entry.filename.endswith((".xml", ".rels")) and entry.file_size > MAX_XML_BYTES:
                raise ValueError("A DOCX XML part exceeds the 32 MiB offline limit.")
        parts = _DocxParts((entry.filename, zf.read(entry)) for entry in entries)
    if "word/document.xml" not in parts or "[Content_Types].xml" not in parts:
        raise ValueError("This file is not a supported WordprocessingML DOCX package.")
    parts.source_path = path
    parts.source_digest = hashlib.sha256(raw).digest()
    parts.source_mode = source_mode
    return parts


def _assert_editable(file_path: str, parts: dict[str, bytes]) -> None:
    _assert_not_locked(os.path.realpath(file_path))
    if not (os.stat(file_path).st_mode & 0o222):
        raise ValueError("The DOCX file is read-only; offline editing is disabled.")
    if any(name.startswith("_xmlsignatures/") for name in parts):
        raise ValueError("Digitally signed DOCX files cannot be edited offline without invalidating their signature.")
    settings = parts.get("word/settings.xml")
    if settings:
        protection = _parse_xml(settings).find(_w("documentProtection"))
        if protection is not None and protection.get(_w("enforcement"), "").lower() in {"1", "true", "on"}:
            raise ValueError("The document has enforced editing protection; offline editing is disabled.")


def _save_docx_parts(file_path: str, parts: dict[str, bytes]) -> None:
    abs_path = os.path.realpath(file_path)
    _assert_editable(abs_path, parts)
    parent = os.path.dirname(abs_path) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".word_studio_", suffix=".docx", dir=parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name, data in parts.items():
                zf.writestr(name, data)
        if isinstance(parts, _DocxParts):
            if abs_path != parts.source_path:
                raise ValueError("The document path changed while editing; reload the document.")
            with open(abs_path, "rb") as source:
                current = hashlib.sha256()
                for chunk in iter(lambda: source.read(1024 * 1024), b""):
                    current.update(chunk)
            if current.digest() != parts.source_digest:
                raise ValueError("The document changed on disk while editing. Reload it and retry.")
            os.chmod(tmp_path, parts.source_mode)
        _assert_not_locked(abs_path)
        os.replace(tmp_path, abs_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        raise


def _paragraph_nodes(p_el: etree._Element):
    """Walk this paragraph without double-counting nested textbox paragraphs."""
    for child in p_el:
        if child.tag == _w("p"):
            continue
        yield child
        yield from _paragraph_nodes(child)


def _node_visible_text(node: etree._Element, p_el: etree._Element) -> str:
    anc = node.getparent()
    while anc is not None and anc is not p_el:
        if anc.tag in {_w("del"), _w("moveFrom")}:
            return ""
        anc = anc.getparent()
    if node.tag == _w("t"):
        return node.text or ""
    return {_w("tab"): "\t", _w("br"): "\n", _w("cr"): "\n",
            _w("noBreakHyphen"): "\u2011", _w("softHyphen"): "\u00ad"}.get(node.tag, "")


def _para_visible_text(p_el: etree._Element) -> str:
    """Return text in the final view, excluding deletions and moved-from text."""
    return "".join(_node_visible_text(node, p_el) for node in _paragraph_nodes(p_el))


def _para_revisions(p_el: etree._Element) -> list[dict[str, str]]:
    revs: list[dict[str, str]] = []
    for child in p_el.iter():
        if child.tag == _w("ins"):
            txt = "".join(t.text or "" for t in child.findall(f".//{_w('t')}"))
            if txt:
                revs.append({
                    "type": "insert",
                    "text": txt,
                    "author": child.get(_w("author"), ""),
                })
        elif child.tag == _w("del"):
            txt = "".join(t.text or "" for t in child.findall(f".//{_w('delText')}"))
            if txt:
                revs.append({
                    "type": "delete",
                    "text": txt,
                    "author": child.get(_w("author"), ""),
                })
    return revs


def _heading_level_from_style(style_id: str, p_el: etree._Element) -> int:
    # Check explicit outlineLvl
    outline = p_el.find(f"{_w('pPr')}/{_w('outlineLvl')}")
    if outline is not None:
        val = outline.get(_w("val"))
        if val is not None and val.isdigit():
            lvl = int(val) + 1
            if 1 <= lvl <= 9:
                return lvl
    if style_id:
        m = re.match(r"^(?:Heading|标题)\s*(\d)$", style_id, re.IGNORECASE)
        if m:
            return int(m.group(1))
        m2 = re.match(r"^Heading(\d)$", style_id, re.IGNORECASE)
        if m2:
            return int(m2.group(1))
    return 0


def _collect_comment_ranges(body_el: etree._Element) -> dict[str, dict[str, Any]]:
    """Walk document body to extract quoted text and paragraph index per comment ID."""
    all_paras = body_el.findall(f".//{_w('p')}")
    active_ids: list[str] = []
    captured: dict[str, list[str]] = {}
    first_para: dict[str, int] = {}
    para_comments: dict[int, set[str]] = {}

    for p_idx, p_el in enumerate(all_paras, start=1):
        for cid in active_ids:
            para_comments.setdefault(p_idx, set()).add(cid)
            captured.setdefault(cid, []).append("\n")
        for node in _paragraph_nodes(p_el):
            tag = node.tag
            if tag == _w("commentRangeStart"):
                cid = node.get(_w("id"))
                if cid is not None:
                    if cid not in active_ids:
                        active_ids.append(cid)
                    captured.setdefault(cid, [])
                    first_para.setdefault(cid, p_idx)
                    para_comments.setdefault(p_idx, set()).add(cid)
            elif tag == _w("commentRangeEnd"):
                cid = node.get(_w("id"))
                if cid in active_ids:
                    active_ids.remove(cid)
            elif tag == _w("commentReference"):
                cid = node.get(_w("id"))
                if cid is not None:
                    first_para.setdefault(cid, p_idx)
                    para_comments.setdefault(p_idx, set()).add(cid)
            elif active_ids:
                text = _node_visible_text(node, p_el)
                if text:
                    for cid in active_ids:
                        captured.setdefault(cid, []).append(text)

    return {
        "quoted": {cid: "".join(parts) for cid, parts in captured.items()},
        "first_para": first_para,
        "para_comments": {k: sorted(v) for k, v in para_comments.items()},
    }


def _parse_comments_extended(parts: dict[str, bytes]) -> tuple[dict[str, bool], dict[str, str]]:
    """Return (done_by_para_id, parent_para_id_by_para_id) from commentsExtended.xml."""
    done_map: dict[str, bool] = {}
    parent_map: dict[str, str] = {}
    raw = parts.get(_related_part(parts, COMMENTS_EXT_REL_TYPE, "word/commentsExtended.xml"))
    if not raw:
        return done_map, parent_map
    root = _parse_xml(raw)
    for ex in root.findall(f".//{_w15('commentEx')}"):
        pid = ex.get(_w15("paraId"))
        if not pid:
            continue
        done_map[pid] = ex.get(_w15("done"), "").lower() in {"1", "true", "on"}
        parent_pid = ex.get(_w15("paraIdParent"))
        if parent_pid:
            parent_map[pid] = parent_pid
    return done_map, parent_map


def _extract_comments(parts: dict[str, bytes], body_el: etree._Element, include_resolved: bool = True) -> tuple[list[dict[str, Any]], dict[int, list[str]]]:
    range_info = _collect_comment_ranges(body_el)
    quoted_map: dict[str, str] = range_info["quoted"]
    first_para_map: dict[str, int] = range_info["first_para"]
    para_comments_map: dict[int, list[str]] = range_info["para_comments"]

    raw_comments = parts.get(_related_part(parts, COMMENTS_REL_TYPE, "word/comments.xml"))
    if not raw_comments:
        return [], para_comments_map

    done_map, parent_map = _parse_comments_extended(parts)
    all_paras = body_el.findall(f".//{_w('p')}")
    root = _parse_xml(raw_comments)
    if root.tag != _w("comments"):
        raise ValueError("Unsupported comments XML root.")

    # First pass: collect raw comment records with paraId
    by_para_id: dict[str, dict[str, Any]] = {}
    ordered_records: list[dict[str, Any]] = []

    for c_el in root.findall(_w("comment")):
        cid = c_el.get(_w("id"), "")
        author = c_el.get(_w("author"), "")
        date = c_el.get(_w("date"), "")
        c_paras = c_el.findall(_w("p"))
        text = "\n".join(_para_visible_text(cp) for cp in c_paras).strip()
        para_id = ""
        if c_paras:
            para_id = c_paras[-1].get(_w14("paraId"), "")

        p_idx = first_para_map.get(cid, 1)
        p_ctx = _para_visible_text(all_paras[p_idx - 1])[:400] if 1 <= p_idx <= len(all_paras) else ""

        rec = {
            "comment_id": cid,
            "author": author,
            "date": date,
            "text": text,
            "quoted_text": quoted_map.get(cid, ""),
            "paragraph_index": p_idx,
            "paragraph_context": p_ctx,
            "resolved": done_map.get(para_id, False),
            "para_id": para_id,
            "replies": [],
        }
        ordered_records.append(rec)
        if para_id:
            by_para_id[para_id] = rec

    # Second pass: nest replies under parents
    top_level: list[dict[str, Any]] = []
    for rec in ordered_records:
        pid = rec["para_id"]
        parent_pid = parent_map.get(pid) if pid else None
        if parent_pid and parent_pid in by_para_id:
            by_para_id[parent_pid]["replies"].append({
                "comment_id": rec["comment_id"],
                "author": rec["author"],
                "date": rec["date"],
                "text": rec["text"],
            })
        else:
            top_level.append(rec)

    result = []
    for rec in top_level:
        if not include_resolved and rec["resolved"]:
            continue
        result.append({k: v for k, v in rec.items() if k != "para_id"})

    return result, para_comments_map


@_offline_api
def read_comments(file_path: str, include_resolved: bool = False) -> dict[str, Any]:
    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        return {"ok": False, "error": f"File not found: {abs_path}"}

    parts = _load_docx_parts(abs_path)
    doc_root = _parse_xml(parts["word/document.xml"])
    body = _document_body(doc_root)
    comments, _ = _extract_comments(parts, body, include_resolved=include_resolved)

    return {
        "ok": True,
        "mode": "offline_docx",
        "name": os.path.basename(abs_path),
        "full_name": abs_path,
        "saved": True,
        "comments_count": len(comments),
        "comments": comments,
    }


@_offline_api
def read_document(
    file_path: str,
    start_para: int = 1,
    max_paras: int = 100,
    include_tables: bool = True,
) -> dict[str, Any]:
    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        return {"ok": False, "error": f"File not found: {abs_path}"}

    parts = _load_docx_parts(abs_path)
    doc_root = _parse_xml(parts["word/document.xml"])
    body = _document_body(doc_root)

    all_comments, para_comments_map = _extract_comments(parts, body, include_resolved=True)
    comment_by_id = {c["comment_id"]: c for c in all_comments}

    all_paras = body.findall(f".//{_w('p')}")
    total_paras = len(all_paras)
    start_idx = max(1, int(start_para))
    end_idx = min(total_paras, start_idx + max(1, int(max_paras)) - 1)

    paragraphs: list[dict[str, Any]] = []
    for idx in range(start_idx, end_idx + 1):
        p_el = all_paras[idx - 1]
        text = _para_visible_text(p_el)
        p_style_el = p_el.find(f"{_w('pPr')}/{_w('pStyle')}")
        style_name = p_style_el.get(_w("val"), "Normal") if p_style_el is not None else "Normal"
        heading_level = _heading_level_from_style(style_name, p_el)

        # Check if inside table
        in_table = False
        anc = p_el.getparent()
        while anc is not None and anc is not body:
            if anc.tag == _w("tc"):
                in_table = True
                break
            anc = anc.getparent()

        p_cids = para_comments_map.get(idx, [])
        p_comments = []
        for cid in p_cids:
            if cid in comment_by_id:
                c = comment_by_id[cid]
                p_comments.append({
                    "comment_id": cid,
                    "quoted_text": c["quoted_text"],
                    "resolved": c["resolved"],
                })

        paragraphs.append({
            "index": idx,
            "style": style_name,
            "heading_level": heading_level,
            "in_table": in_table,
            "text": text,
            "comments": p_comments,
            "revisions": _para_revisions(p_el),
        })

    tables_info = []
    if include_tables:
        for t_i, tbl_el in enumerate(body.findall(_w("tbl"))[:20], start=1):
            rows_el = tbl_el.findall(_w("tr"))
            max_cols = 0
            preview_rows = []
            for r_el in rows_el[:5]:
                cells = r_el.findall(_w("tc"))
                max_cols = max(max_cols, len(cells))
                row_vals = [
                    " ".join(_para_visible_text(cp) for cp in cell.findall(_w("p"))).strip()
                    for cell in cells[:8]
                ]
                preview_rows.append(row_vals)
            tables_info.append({
                "table_index": t_i,
                "rows": len(rows_el),
                "cols": max_cols,
                "preview": preview_rows,
            })

    return {
        "ok": True,
        "mode": "offline_docx",
        "name": os.path.basename(abs_path),
        "full_name": abs_path,
        "saved": True,
        "total_paragraphs": total_paras,
        "start_para": start_idx,
        "end_para": end_idx,
        "has_more": end_idx < total_paras,
        "paragraphs": paragraphs,
        "tables": tables_info,
        "comments": all_comments,
    }


def _next_xml_id(roots: list[etree._Element]) -> int:
    max_id = 0
    for root in roots:
        if root is None:
            continue
        for el in root.iter():
            val = el.get(_w("id"))
            if val is not None and val.isdigit():
                max_id = max(max_id, int(val))
    return max_id + 1


def _next_para_id(roots: list[etree._Element]) -> str:
    used: set[int] = set()
    for root in roots:
        if root is None:
            continue
        for el in root.iter():
            val = el.get(_w14("paraId"))
            if val:
                try:
                    used.add(int(val, 16))
                except ValueError:
                    pass
    cand = (max(used) + 1) if used else 0x10000001
    while cand == 0 or cand in used or cand >= 0x7FFFFFFF:
        cand = (cand + 1) & 0x7FFFFFFF
    return f"{cand:08X}"


def _ensure_comments_infrastructure(parts: dict[str, bytes]) -> tuple[etree._Element, etree._Element]:
    """Ensure word/comments.xml, word/commentsExtended.xml, rels, and content types exist."""
    comments_key = _related_part(parts, COMMENTS_REL_TYPE, "word/comments.xml")
    extended_key = _related_part(parts, COMMENTS_EXT_REL_TYPE, "word/commentsExtended.xml")
    if comments_key in parts:
        comments_root = _parse_xml(parts[comments_key])
    else:
        comments_root = etree.Element(
            _w("comments"),
            nsmap={"w": W_NS, "w14": W14_NS},
        )

    if extended_key in parts:
        ext_root = _parse_xml(parts[extended_key])
    else:
        ext_root = etree.Element(
            _w15("commentsEx"),
            nsmap={"w15": W15_NS},
        )

    if comments_root.tag != _w("comments") or ext_root.tag != _w15("commentsEx"):
        raise ValueError("Unsupported comments XML structure.")

    # Ensure [Content_Types].xml has overrides
    ct_root = _parse_xml(parts["[Content_Types].xml"])
    overrides = {el.get("PartName") for el in ct_root.findall(f"{{{CT_NS}}}Override")}
    if "/" + comments_key not in overrides:
        etree.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            PartName="/" + comments_key,
            ContentType=COMMENTS_CONTENT_TYPE,
        )
    if "/" + extended_key not in overrides:
        etree.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            PartName="/" + extended_key,
            ContentType=COMMENTS_EXT_CONTENT_TYPE,
        )
    parts["[Content_Types].xml"] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Ensure word/_rels/document.xml.rels has relationships
    rels_key = "word/_rels/document.xml.rels"
    if rels_key in parts:
        rels_root = _parse_xml(parts[rels_key])
    else:
        rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

    existing_types = {el.get("Type") for el in rels_root.findall(f"{{{REL_NS}}}Relationship")}
    used_rids = set()
    for el in rels_root.findall(f"{{{REL_NS}}}Relationship"):
        rid = el.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used_rids.add(int(rid[3:]))
    next_rid = (max(used_rids) + 1) if used_rids else 1

    if COMMENTS_REL_TYPE not in existing_types:
        etree.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            Id=f"rId{next_rid}",
            Type=COMMENTS_REL_TYPE,
            Target=posixpath.relpath(comments_key, "word"),
        )
        next_rid += 1
    if COMMENTS_EXT_REL_TYPE not in existing_types:
        etree.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            Id=f"rId{next_rid}",
            Type=COMMENTS_EXT_REL_TYPE,
            Target=posixpath.relpath(extended_key, "word"),
        )

    parts[rels_key] = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    # Keep newly created relationship targets resolvable before the final save.
    parts.setdefault(comments_key, etree.tostring(comments_root))
    parts.setdefault(extended_key, etree.tostring(ext_root))
    return comments_root, ext_root


def _make_run(text: str, rpr: etree._Element | None = None, deleted: bool = False) -> etree._Element:
    r = etree.Element(_w("r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    for piece in re.split(r"([\t\n])", text):
        if piece in {"\t", "\n"}:
            etree.SubElement(r, _w("tab") if piece == "\t" else _w("br"))
        elif piece:
            t = etree.SubElement(r, _w("delText") if deleted else _w("t"))
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = piece
    return r


def _plain_run_text(run: etree._Element) -> str | None:
    if run.tag != _w("r") or any(child.tag not in {_w("rPr"), _w("t")} for child in run):
        return None
    if run.find(f"{_w('rPr')}/{_w('rPrChange')}") is not None:
        return None
    return "".join(child.text or "" for child in run if child.tag == _w("t"))


def _plain_paragraph_context(p_el: etree._Element) -> bool:
    protected = {_w("sdt"), _w("ins"), _w("del"), _w("moveFrom"), _w("moveTo"), _w("fldSimple")}
    return not any(ancestor.tag in protected for ancestor in p_el.iterancestors())


def _field_runs(p_el: etree._Element) -> set[etree._Element]:
    """Protect complex-field results even when the field begins in an earlier paragraph."""
    protected: set[etree._Element] = set()
    depth = 0
    for node in p_el.getroottree().getroot().iter():
        if node.tag == _w("r") and depth:
            protected.add(node)
        if node.tag == _w("fldChar"):
            kind = node.get(_w("fldCharType"))
            if kind == "begin":
                depth += 1
            elif kind == "end":
                depth = max(0, depth - 1)
    return protected


def _direct_text_runs(p_el: etree._Element) -> list[tuple[etree._Element, str]]:
    protected = _field_runs(p_el)
    return [(child, text) for child in p_el
            if child not in protected and (text := _plain_run_text(child))]


def _match_positions(text: str, target: str) -> list[int]:
    if not target:
        return []
    positions = []
    pos = text.find(target)
    while pos >= 0:
        positions.append(pos)
        pos = text.find(target, pos + 1)
    return positions


def _comment_span_in_para(body: etree._Element, p_el: etree._Element, cid: str) -> tuple[int, int] | None:
    active = False
    for para in body.findall(f".//{_w('p')}"):
        start = 0 if active else None
        end = None
        cursor = 0
        for node in _paragraph_nodes(para):
            if node.tag == _w("commentRangeStart") and node.get(_w("id")) == cid:
                active = True
                start = cursor
            elif node.tag == _w("commentRangeEnd") and node.get(_w("id")) == cid:
                active = False
                end = cursor
            cursor += len(_node_visible_text(node, para))
        if para is p_el:
            if start is None:
                return None
            return start, cursor if end is None else end
    return None


def _locate_text_span_in_para(
    p_el: etree._Element,
    target_text: str,
    occurrence_range: tuple[int, int] | None = None,
) -> list[tuple[etree._Element, int, int]] | None:
    """Locate one exact visible occurrence, never joining runs across protected content."""
    if not _plain_paragraph_context(p_el):
        return None
    full_text = _para_visible_text(p_el)
    positions = _match_positions(full_text, target_text)
    if occurrence_range is not None:
        lo, hi = occurrence_range
        positions = [pos for pos in positions if lo <= pos and pos + len(target_text) <= hi]
    if len(positions) != 1:
        return None
    start, end = positions[0], positions[0] + len(target_text)
    safe_runs = dict(_direct_text_runs(p_el))
    slices = []
    cursor = 0
    children = list(p_el)
    for child in children:
        # A direct child may be a hyperlink, field, existing revision, or drawing.
        child_text = _node_visible_text(child, p_el) + "".join(
            _node_visible_text(node, p_el) for node in _paragraph_nodes(child)
        )
        child_end = cursor + len(child_text)
        if child_end > start and cursor < end:
            if child not in safe_runs:
                return None
            slices.append((child, max(0, start - cursor), min(len(safe_runs[child]), end - cursor)))
        cursor = child_end
    if not slices:
        return None
    first = children.index(slices[0][0])
    last = children.index(slices[-1][0])
    # Zero-width markers within a selected span must also stay in place. Refuse
    # such edits rather than silently relocating comment/bookmark/field anchors.
    if any(child not in safe_runs for child in children[first:last + 1]):
        return None
    if "".join(safe_runs[run][lo:hi] for run, lo, hi in slices) != target_text:
        return None
    return slices


def _slice_run(run: etree._Element, start: int, end: int, deleted: bool = False) -> etree._Element:
    """Retain run formatting/attributes when splitting or recording deleted text."""
    result = copy.deepcopy(run)
    cursor = 0
    for child in list(result):
        if child.tag != _w("t"):
            continue
        text = child.text or ""
        lo, hi = max(0, start - cursor), min(len(text), end - cursor)
        cursor += len(text)
        if hi <= lo:
            result.remove(child)
        else:
            child.text = text[lo:hi]
            child.set(f"{{{XML_NS}}}space", "preserve")
            if deleted:
                child.tag = _w("delText")
    return result


def _replace_span_in_para(
    p_el: etree._Element,
    target_text: str,
    replacement_text: str,
    track_changes: bool,
    author: str,
    next_id: int,
    occurrence_range: tuple[int, int] | None = None,
) -> tuple[bool, int]:
    slices = _locate_text_span_in_para(p_el, target_text, occurrence_range)
    if not slices:
        return False, next_id
    first_run, first_start, _ = slices[0]
    last_run, _, last_end = slices[-1]
    last_text = _plain_run_text(last_run) or ""
    sample_rpr = first_run.find(_w("rPr"))
    insert_idx = list(p_el).index(first_run)
    new_nodes = []
    if first_start:
        new_nodes.append(_slice_run(first_run, 0, first_start))
    if track_changes:
        del_el = etree.Element(_w("del"))
        del_el.set(_w("id"), str(next_id))
        next_id += 1
        del_el.set(_w("author"), author)
        del_el.set(_w("date"), _now_iso())
        for run, lo, hi in slices:
            del_el.append(_slice_run(run, lo, hi, deleted=True))
        new_nodes.append(del_el)
        if replacement_text:
            ins_el = etree.Element(_w("ins"))
            ins_el.set(_w("id"), str(next_id))
            next_id += 1
            ins_el.set(_w("author"), author)
            ins_el.set(_w("date"), _now_iso())
            ins_el.append(_make_run(replacement_text, sample_rpr))
            new_nodes.append(ins_el)
    elif replacement_text:
        new_nodes.append(_make_run(replacement_text, sample_rpr))
    if last_end < len(last_text):
        new_nodes.append(_slice_run(last_run, last_end, len(last_text)))
    for run, _, _ in slices:
        p_el.remove(run)
    for offset, node in enumerate(new_nodes):
        p_el.insert(insert_idx + offset, node)
    return True, next_id


def _append_comment_xml(
    comments_root: etree._Element,
    ext_root: etree._Element,
    cid: str,
    para_id: str,
    text: str,
    author: str,
    parent_para_id: str | None = None,
) -> None:
    c_el = etree.SubElement(comments_root, _w("comment"))
    c_el.set(_w("id"), cid)
    c_el.set(_w("author"), author)
    c_el.set(_w("date"), _now_iso())
    c_el.set(_w("initials"), (author[:2] or "AG").upper())

    p_el = etree.SubElement(c_el, _w("p"))
    p_el.set(_w14("paraId"), para_id)
    p_el.set(_w14("textId"), "77777777")
    p_el.append(_make_run(text))

    if parent_para_id and not any(ex.get(_w15("paraId")) == parent_para_id for ex in ext_root):
        parent_ex = etree.SubElement(ext_root, _w15("commentEx"))
        parent_ex.set(_w15("paraId"), parent_para_id)
        parent_ex.set(_w15("done"), "0")

    ex_el = etree.SubElement(ext_root, _w15("commentEx"))
    ex_el.set(_w15("paraId"), para_id)
    ex_el.set(_w15("done"), "0")
    if parent_para_id:
        ex_el.set(_w15("paraIdParent"), parent_para_id)


def _find_comment_para_id(comments_root: etree._Element, cid: str) -> str | None:
    for c_el in comments_root.findall(_w("comment")):
        if c_el.get(_w("id")) == str(cid):
            ps = c_el.findall(_w("p"))
            if ps:
                pid = ps[-1].get(_w14("paraId"))
                if pid:
                    return pid
    return None


def _set_comment_resolved(
    comments_root: etree._Element,
    ext_root: etree._Element,
    doc_root: etree._Element,
    cid: str,
    resolved: bool,
) -> bool:
    for c_el in comments_root.findall(_w("comment")):
        if c_el.get(_w("id")) == str(cid):
            ps = c_el.findall(_w("p"))
            if not ps:
                return False
            pid = ps[-1].get(_w14("paraId"))
            if not pid:
                pid = _next_para_id([doc_root, comments_root])
                ps[-1].set(_w14("paraId"), pid)
            for ex in ext_root.findall(_w15("commentEx")):
                if ex.get(_w15("paraId")) == pid:
                    ex.set(_w15("done"), "1" if resolved else "0")
                    return True
            ex_el = etree.SubElement(ext_root, _w15("commentEx"))
            ex_el.set(_w15("paraId"), pid)
            ex_el.set(_w15("done"), "1" if resolved else "0")
            return True
    return False


@_offline_api
def add_comment(
    file_path: str,
    comment_text: str,
    target_text: str | None = None,
    paragraph_index: int | None = None,
    author: str = "User",
) -> dict[str, Any]:
    if target_text == "":
        return {"ok": False, "error": "target_text cannot be an empty string; omit it to select the paragraph."}
    if not comment_text.strip():
        return {"ok": False, "error": "comment_text cannot be empty."}

    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        return {"ok": False, "error": f"File not found: {abs_path}"}

    parts = _load_docx_parts(abs_path)
    _assert_editable(abs_path, parts)
    doc_root = _parse_xml(parts["word/document.xml"])
    body = _document_body(doc_root)
    comments_root, ext_root = _ensure_comments_infrastructure(parts)

    all_paras = body.findall(f".//{_w('p')}")
    if paragraph_index is not None:
        p_idx = int(paragraph_index)
        if p_idx < 1 or p_idx > len(all_paras):
            return {"ok": False, "error": f"paragraph_index {p_idx} out of range (1..{len(all_paras)})."}
        p_el = all_paras[p_idx - 1]
    elif target_text:
        matches = [(idx, cand) for idx, cand in enumerate(all_paras, start=1)
                   if target_text in _para_visible_text(cand)]
        if not matches:
            return {"ok": False, "error": "target_text not found in document."}
        if len(matches) != 1:
            return {"ok": False, "error": "target_text matches multiple paragraphs; specify paragraph_index."}
        p_idx, p_el = matches[0]
    else:
        return {"ok": False, "error": "Specify paragraph_index or target_text."}

    if not _plain_paragraph_context(p_el):
        return {"ok": False, "error": "This paragraph is inside a content control, field, or existing revision; offline comments are disabled there."}

    cid = str(_next_xml_id([doc_root, comments_root]))
    para_id = _next_para_id([doc_root, comments_root])

    # A requested text anchor must match exactly; never silently widen its scope.
    quoted = ""
    wrapped = False
    if target_text:
        slices = _locate_text_span_in_para(p_el, target_text)
        if not slices:
            return {"ok": False, "error": "The comment target is missing, ambiguous, or crosses protected content. Select a unique plain-text span."}
        if slices:
            first_run, first_start, _ = slices[0]
            last_run, _, last_end = slices[-1]
            first_txt = "".join(t.text or "" for t in first_run.findall(_w("t")))
            last_txt = "".join(t.text or "" for t in last_run.findall(_w("t")))
            prefix_txt = first_txt[:first_start]
            suffix_txt = last_txt[last_end:]

            insert_idx = list(p_el).index(first_run)
            nodes: list[etree._Element] = []
            if prefix_txt:
                nodes.append(_slice_run(first_run, 0, first_start))
            start_el = etree.Element(_w("commentRangeStart"))
            start_el.set(_w("id"), cid)
            nodes.append(start_el)
            for run, lo, hi in slices:
                nodes.append(_slice_run(run, lo, hi))
            end_el = etree.Element(_w("commentRangeEnd"))
            end_el.set(_w("id"), cid)
            nodes.append(end_el)
            ref_run = etree.Element(_w("r"))
            ref_el = etree.SubElement(ref_run, _w("commentReference"))
            ref_el.set(_w("id"), cid)
            nodes.append(ref_run)
            if suffix_txt:
                nodes.append(_slice_run(last_run, last_end, len(last_txt)))

            for r_el, _, _ in slices:
                p_el.remove(r_el)
            for off, node in enumerate(nodes):
                p_el.insert(insert_idx + off, node)

            quoted = target_text
            wrapped = True

    if not wrapped:
        # Anchor around entire paragraph content (after pPr)
        ppr = p_el.find(_w("pPr"))
        start_pos = (list(p_el).index(ppr) + 1) if ppr is not None else 0
        start_el = etree.Element(_w("commentRangeStart"))
        start_el.set(_w("id"), cid)
        p_el.insert(start_pos, start_el)

        end_el = etree.Element(_w("commentRangeEnd"))
        end_el.set(_w("id"), cid)
        p_el.append(end_el)

        ref_run = etree.Element(_w("r"))
        ref_el = etree.SubElement(ref_run, _w("commentReference"))
        ref_el.set(_w("id"), cid)
        p_el.append(ref_run)
        quoted = _para_visible_text(p_el)

    _append_comment_xml(comments_root, ext_root, cid, para_id, comment_text, author)

    parts["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _store_comments(parts, comments_root, ext_root)
    _save_docx_parts(abs_path, parts)

    return {
        "ok": True,
        "mode": "offline_docx",
        "comment_id": cid,
        "paragraph_index": p_idx,
        "quoted_text": quoted,
        "text": comment_text,
    }


@_offline_api
def reply_or_resolve_comment(
    file_path: str,
    comment_id: str,
    reply_text: str | None = None,
    resolve: bool | None = None,
    author: str = "Antigravity",
) -> dict[str, Any]:
    if not (reply_text and reply_text.strip()) and resolve is None:
        return {"ok": False, "error": "Provide nonempty reply_text and/or resolve."}
    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        return {"ok": False, "error": f"File not found: {abs_path}"}

    parts = _load_docx_parts(abs_path)
    _assert_editable(abs_path, parts)
    doc_root = _parse_xml(parts["word/document.xml"])
    comments_root, ext_root = _ensure_comments_infrastructure(parts)

    parent_pid = _find_comment_para_id(comments_root, str(comment_id))
    # Ensure parent has a paraId if it didn't have one
    if parent_pid is None:
        for c_el in comments_root.findall(_w("comment")):
            if c_el.get(_w("id")) == str(comment_id):
                ps = c_el.findall(_w("p"))
                if ps:
                    parent_pid = _next_para_id([doc_root, comments_root])
                    ps[-1].set(_w14("paraId"), parent_pid)
                break
    if parent_pid is None:
        return {"ok": False, "error": f"Comment ID {comment_id} not found."}

    reply_id = None
    if reply_text:
        reply_id = str(_next_xml_id([doc_root, comments_root]))
        rep_pid = _next_para_id([doc_root, comments_root])
        _append_comment_xml(
            comments_root,
            ext_root,
            reply_id,
            rep_pid,
            reply_text,
            author,
            parent_para_id=parent_pid,
        )
        # Insert commentReference right after parent's commentReference in document.xml
        for ref in doc_root.findall(f".//{_w('commentReference')}"):
            if ref.get(_w("id")) == str(comment_id):
                parent_run = ref.getparent()
                container = parent_run.getparent() if parent_run is not None else None
                if container is not None:
                    new_ref_run = etree.Element(_w("r"))
                    new_ref = etree.SubElement(new_ref_run, _w("commentReference"))
                    new_ref.set(_w("id"), reply_id)
                    idx = list(container).index(parent_run)
                    container.insert(idx + 1, new_ref_run)
                break

    if resolve is not None:
        _set_comment_resolved(comments_root, ext_root, doc_root, str(comment_id), bool(resolve))

    parts["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _store_comments(parts, comments_root, ext_root)
    _save_docx_parts(abs_path, parts)

    return {
        "ok": True,
        "mode": "offline_docx",
        "comment_id": str(comment_id),
        "reply_id": reply_id,
        "resolved": resolve,
    }


@_offline_api
def apply_edit(
    file_path: str,
    target_text: str | None = None,
    replacement_text: str = "",
    comment_id: str | None = None,
    paragraph_index: int | None = None,
    track_changes: bool = True,
    author: str = "Antigravity",
    reply_to_comment: str | None = None,
    resolve_comment: bool = False,
) -> dict[str, Any]:
    if target_text == "":
        return {"ok": False, "error": "target_text cannot be an empty string; omit it to select the paragraph or comment anchor."}
    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        return {"ok": False, "error": f"File not found: {abs_path}"}

    parts = _load_docx_parts(abs_path)
    _assert_editable(abs_path, parts)
    doc_root = _parse_xml(parts["word/document.xml"])
    body = _document_body(doc_root)
    comments_root, ext_root = _ensure_comments_infrastructure(parts)

    all_paras = body.findall(f".//{_w('p')}")
    range_info = _collect_comment_ranges(body)
    resolved_para_idx = paragraph_index
    occurrence_range = None
    cid = None

    if comment_id is not None and str(comment_id).strip():
        cid = str(comment_id).strip()
        if not any(comment.get(_w("id")) == cid for comment in comments_root.findall(_w("comment"))):
            return {"ok": False, "error": f"Comment ID {cid} not found."}
        if cid not in range_info["first_para"]:
            return {"ok": False, "error": f"Comment ID {cid} has no text anchor in the document body."}
        if resolved_para_idx is None:
            resolved_para_idx = range_info["first_para"].get(cid)
        if not target_text:
            target_text = range_info["quoted"].get(cid, "")
            if not target_text:
                return {"ok": False, "error": "This comment has no quoted text. Provide an exact target_text within its anchor."}

    if resolved_para_idx is not None:
        resolved_para_idx = int(resolved_para_idx)
        if resolved_para_idx < 1 or resolved_para_idx > len(all_paras):
            return {"ok": False, "error": f"paragraph_index {resolved_para_idx} out of range (1..{len(all_paras)})."}
        p_el = all_paras[resolved_para_idx - 1]
        if not target_text:
            target_text = _para_visible_text(p_el)
    elif target_text:
        matches = [
            idx for idx, p in enumerate(all_paras, start=1)
            if target_text in _para_visible_text(p)
        ]
        if not matches:
            return {"ok": False, "error": "target_text not found in document."}
        if len(matches) > 1:
            return {
                "ok": False,
                "error": f"target_text matched multiple paragraphs ({matches[:6]}). Specify paragraph_index or comment_id.",
                "matching_paragraphs": matches[:10],
            }
        resolved_para_idx = matches[0]
        p_el = all_paras[resolved_para_idx - 1]
    else:
        return {"ok": False, "error": "Provide at least one of comment_id, paragraph_index, or target_text."}

    if cid is not None:
        occurrence_range = _comment_span_in_para(body, p_el, cid)
        if occurrence_range is None:
            return {"ok": False, "error": "The selected paragraph is outside this comment's text anchor."}

    next_id = _next_xml_id([doc_root, comments_root])
    ok_rep, next_id = _replace_span_in_para(
        p_el=p_el,
        target_text=target_text,
        replacement_text=replacement_text,
        track_changes=track_changes,
        author=author,
        next_id=next_id,
        occurrence_range=occurrence_range,
    )
    if not ok_rep:
        return {
            "ok": False,
            "error": (
                f"Could not match plain-text target in paragraph {resolved_para_idx}. "
                "The target may be ambiguous or cross a field, comment/bookmark marker, footnote, or existing revision; "
                "use a unique plain-text span inside the selected comment anchor."
            ),
            "paragraph_text": _para_visible_text(p_el),
        }

    reply_status = None
    if comment_id is not None and str(comment_id).strip():
        cid = str(comment_id).strip()
        if reply_to_comment:
            parent_pid = _find_comment_para_id(comments_root, cid)
            if parent_pid is None:
                for c_el in comments_root.findall(_w("comment")):
                    if c_el.get(_w("id")) == cid:
                        ps = c_el.findall(_w("p"))
                        if ps:
                            parent_pid = _next_para_id([doc_root, comments_root])
                            ps[-1].set(_w14("paraId"), parent_pid)
                        break
            if parent_pid:
                rep_cid = str(next_id)
                next_id += 1
                rep_pid = _next_para_id([doc_root, comments_root])
                _append_comment_xml(
                    comments_root,
                    ext_root,
                    rep_cid,
                    rep_pid,
                    reply_to_comment,
                    author,
                    parent_para_id=parent_pid,
                )
                for ref in doc_root.findall(f".//{_w('commentReference')}"):
                    if ref.get(_w("id")) == cid:
                        parent_run = ref.getparent()
                        container = parent_run.getparent() if parent_run is not None else None
                        if container is not None:
                            new_ref_run = etree.Element(_w("r"))
                            new_ref = etree.SubElement(new_ref_run, _w("commentReference"))
                            new_ref.set(_w("id"), rep_cid)
                            idx = list(container).index(parent_run)
                            container.insert(idx + 1, new_ref_run)
                        break
                reply_status = "replied"
        if resolve_comment:
            _set_comment_resolved(comments_root, ext_root, doc_root, cid, True)

    parts["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _store_comments(parts, comments_root, ext_root)
    _save_docx_parts(abs_path, parts)

    return {
        "ok": True,
        "mode": "offline_docx",
        "name": os.path.basename(abs_path),
        "full_name": abs_path,
        "paragraph_index": resolved_para_idx,
        "track_changes_used": track_changes,
        "old_text": target_text,
        "new_text": replacement_text,
        "comment_id": comment_id,
        "reply_status": reply_status,
        "resolved": resolve_comment if comment_id else False,
        "saved": True,
    }
