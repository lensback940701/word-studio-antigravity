"""Data-integrity regressions for the offline DOCX backend (no Microsoft Word required)."""

from __future__ import annotations

import importlib.util
from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
import stat
import tempfile
import threading
import unittest
from unittest import mock
import warnings
import zipfile

from lxml import etree


BACKEND = Path(__file__).resolve().parents[1] / "plugin" / "server" / "docx_offline.py"
SPEC = importlib.util.spec_from_file_location("word_studio_offline_tests", BACKEND)
ws = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ws)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
NS = {"w": W, "w14": W14, "w15": W15}
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def q(name):
    return f"{{{W}}}{name}"


def run(text, style=None):
    element = etree.Element(q("r"))
    if style:
        etree.SubElement(etree.SubElement(element, q("rPr")), q(style))
    etree.SubElement(element, q("t")).text = text
    return element


def paragraph(*children):
    result = etree.Element(q("p"))
    result.extend(children)
    return result


def marker(name, cid="7"):
    result = etree.Element(q(name))
    result.set(q("id"), cid)
    return result


def field_char(kind):
    result = etree.Element(q("r"))
    etree.SubElement(result, q("fldChar")).set(q("fldCharType"), kind)
    return result


class OfflineDocxTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.path = Path(self.temporary.name) / "document.docx"

    def make_document(self, *paragraphs, extra=None):
        root = etree.Element(q("document"), nsmap=NS)
        body = etree.SubElement(root, q("body"))
        body.extend(paragraphs or [paragraph(run("Hello world"))])
        content_types = etree.Element(f"{{{CT}}}Types", nsmap={None: CT})
        etree.SubElement(content_types, f"{{{CT}}}Override", PartName="/word/document.xml",
                         ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
        parts = {
            "word/document.xml": etree.tostring(root),
            "[Content_Types].xml": etree.tostring(content_types),
            "word/_rels/document.xml.rels": etree.tostring(etree.Element(f"{{{REL}}}Relationships", nsmap={None: REL})),
            "word/media/example.bin": b"untouched binary\x00\xff",
            "word/footnotes.xml": b'<w:footnotes xmlns:w="' + W.encode() + b'"/>',
        }
        parts.update(extra or {})
        with zipfile.ZipFile(self.path, "w") as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        return parts

    def xml(self, name="word/document.xml"):
        with zipfile.ZipFile(self.path) as archive:
            return etree.fromstring(archive.read(name))

    def assert_rejected_unchanged(self, operation, *args, **kwargs):
        original = self.path.read_bytes()
        result = operation(str(self.path), *args, **kwargs)
        self.assertFalse(result["ok"], result)
        self.assertEqual(self.path.read_bytes(), original)
        return result

    def test_comment_preserves_mixed_run_formatting(self):
        self.make_document(paragraph(run("before "), run("bold", "b"), run(" italic", "i"), run(" after")))
        result = ws.add_comment(str(self.path), "review", target_text="bold italic")
        self.assertTrue(result["ok"], result)
        document = self.xml()
        self.assertEqual(document.xpath("string(//w:r[w:rPr/w:b]/w:t)", namespaces=NS), "bold")
        self.assertEqual(document.xpath("string(//w:r[w:rPr/w:i]/w:t)", namespaces=NS), " italic")
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "before bold italic after")

    def test_tracked_deletion_retains_original_formatting(self):
        self.make_document(paragraph(run("pre "), run("bold", "b"), run(" italic", "i"), run(" post")))
        result = ws.apply_edit(str(self.path), "bold italic", "replacement")
        self.assertTrue(result["ok"], result)
        document = self.xml()
        self.assertEqual(document.xpath("string(//w:del/w:r[w:rPr/w:b]/w:delText)", namespaces=NS), "bold")
        self.assertEqual(document.xpath("string(//w:del/w:r[w:rPr/w:i]/w:delText)", namespaces=NS), " italic")
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "pre replacement post")
        self.assertEqual(document.xpath("count(//w:ins)", namespaces=NS), 1)

    def test_unrelated_package_parts_are_identical(self):
        originals = self.make_document(paragraph(run("Hello world")))
        result = ws.apply_edit(str(self.path), "world", "reader")
        self.assertTrue(result["ok"], result)
        with zipfile.ZipFile(self.path) as archive:
            for name in ["word/media/example.bin", "word/footnotes.xml"]:
                self.assertEqual(archive.read(name), originals[name])

    def test_cross_field_edit_is_rejected(self):
        p = paragraph(run("left"), field_char("begin"), field_char("separate"), run("field"), field_char("end"), run("right"))
        self.make_document(p)
        self.assert_rejected_unchanged(ws.apply_edit, "leftfieldright", "destroyed")

    def test_field_result_alone_is_rejected(self):
        self.make_document(paragraph(field_char("begin"), field_char("separate"), run("citation"), field_char("end")))
        self.assert_rejected_unchanged(ws.apply_edit, "citation", "broken reference")

    def test_field_starting_in_earlier_paragraph_is_protected(self):
        self.make_document(paragraph(field_char("begin")), paragraph(field_char("separate"), run("citation"), field_char("end")))
        self.assert_rejected_unchanged(ws.apply_edit, "citation", "broken reference", paragraph_index=2)

    def test_plain_text_next_to_field_is_editable(self):
        self.make_document(paragraph(run("intro "), field_char("begin"), field_char("separate"), run("citation"), field_char("end")))
        self.assertTrue(ws.apply_edit(str(self.path), "intro", "opening")["ok"])
        self.assertEqual(self.xml().xpath("count(//w:fldChar)", namespaces=NS), 3)

    def test_cross_hyperlink_edit_does_not_reorder_content(self):
        hyperlink = etree.Element(q("hyperlink"))
        hyperlink.append(run("middle"))
        self.make_document(paragraph(run("left"), hyperlink, run("right"), run(" leftright")))
        # A previous implementation searched concatenated direct runs and could
        # replace the first left/right across the intervening hyperlink.
        result = ws.apply_edit(str(self.path), "leftright", "safe")
        self.assertTrue(result["ok"], result)
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "leftmiddleright safe")

    def test_run_containing_tab_cannot_lose_tab(self):
        mixed = run("left")
        etree.SubElement(mixed, q("tab"))
        etree.SubElement(mixed, q("t")).text = "right"
        self.make_document(paragraph(mixed))
        self.assert_rejected_unchanged(ws.apply_edit, "left", "changed")

    def test_duplicate_occurrences_in_same_paragraph_are_rejected(self):
        self.make_document(paragraph(run("same and same")))
        self.assert_rejected_unchanged(ws.apply_edit, "same", "changed", paragraph_index=1)
        self.assert_rejected_unchanged(ws.add_comment, "review", target_text="same", paragraph_index=1)

    def test_duplicate_paragraphs_require_explicit_index(self):
        self.make_document(paragraph(run("same")), paragraph(run("same")))
        self.assert_rejected_unchanged(ws.add_comment, "review", target_text="same")
        self.assert_rejected_unchanged(ws.apply_edit, "same", "changed")

    def test_comment_target_never_silently_widens_to_paragraph(self):
        self.make_document(paragraph(run("actual text")))
        self.assert_rejected_unchanged(ws.add_comment, "review", target_text="not present", paragraph_index=1)

    def test_explicit_empty_edit_target_is_rejected_without_mutation(self):
        self.make_document()
        self.assert_rejected_unchanged(ws.apply_edit, target_text="", replacement_text="replacement", paragraph_index=1)
        # A whitespace-only exact target is meaningful and must not be stripped.
        self.assertTrue(ws.apply_edit(str(self.path), target_text=" ", replacement_text="-", paragraph_index=1)["ok"])
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "Hello-world")

    def test_explicit_empty_comment_target_is_rejected_without_mutation(self):
        self.make_document()
        self.assert_rejected_unchanged(ws.add_comment, "review", target_text="", paragraph_index=1)
        result = ws.add_comment(str(self.path), "review space", target_text=" ", paragraph_index=1)
        self.assertTrue(result["ok"], result)
        self.assertEqual(result["quoted_text"], " ")

    def test_comment_inside_hyperlink_is_refused_without_mutation(self):
        hyperlink = etree.Element(q("hyperlink"))
        hyperlink.append(run("link"))
        self.make_document(paragraph(hyperlink))
        self.assert_rejected_unchanged(ws.add_comment, "review", target_text="link", paragraph_index=1)

    def test_paragraph_comment_leaves_complex_content_intact(self):
        p = paragraph(field_char("begin"), field_char("separate"), run("citation"), field_char("end"))
        self.make_document(p)
        before = [etree.tostring(child) for child in self.xml().find(f"{q('body')}/{q('p')}")]
        result = ws.add_comment(str(self.path), "review whole paragraph", paragraph_index=1)
        self.assertTrue(result["ok"], result)
        after = self.xml().find(f"{q('body')}/{q('p')}")
        original_runs = [child for child in after if child.tag == q("r") and child.find(q("commentReference")) is None]
        self.assertEqual([etree.tostring(child) for child in original_runs], before)

    def comment_parts(self):
        comments = etree.Element(q("comments"), nsmap=NS)
        comment = etree.SubElement(comments, q("comment"))
        comment.set(q("id"), "7")
        p = paragraph(run("edit second occurrence"))
        comment.append(p)
        return {"word/comments.xml": etree.tostring(comments)}

    def test_comment_id_selects_correct_duplicate(self):
        reference = etree.Element(q("r"))
        reference.append(marker("commentReference"))
        self.make_document(paragraph(run("same and "), marker("commentRangeStart"), run("same"), marker("commentRangeEnd"), reference), extra=self.comment_parts())
        result = ws.apply_edit(str(self.path), comment_id="7", replacement_text="changed", reply_to_comment="done", resolve_comment=True)
        self.assertTrue(result["ok"], result)
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "same and changed")
        comments = ws.read_comments(str(self.path), include_resolved=True)["comments"]
        self.assertEqual(comments[0]["quoted_text"], "changed")
        self.assertTrue(comments[0]["resolved"])
        self.assertEqual(comments[0]["replies"][0]["text"], "done")

    def test_nonexistent_comment_cannot_be_combined_with_valid_target(self):
        self.make_document()
        self.assert_rejected_unchanged(ws.apply_edit, "world", "reader", comment_id="999")

    def test_existing_comment_markers_inside_edit_are_protected(self):
        self.make_document(paragraph(run("left "), marker("commentRangeStart"), run("middle"), marker("commentRangeEnd"), run(" right")), extra=self.comment_parts())
        self.assert_rejected_unchanged(ws.apply_edit, "left middle right", "replacement")

    def test_tabs_and_line_breaks_in_deleted_content_are_not_visible(self):
        deleted = etree.Element(q("del"))
        r = etree.SubElement(deleted, q("r"))
        etree.SubElement(r, q("delText")).text = "deleted"
        etree.SubElement(r, q("tab"))
        etree.SubElement(r, q("br"))
        self.make_document(paragraph(run("before"), deleted, run("after")))
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "beforeafter")

    def test_newlines_and_tabs_use_native_word_elements(self):
        self.make_document()
        result = ws.apply_edit(str(self.path), "world", "line 1\nline 2\tend")
        self.assertTrue(result["ok"], result)
        self.assertEqual(self.xml().xpath("count(//w:ins//w:br)", namespaces=NS), 1)
        self.assertEqual(self.xml().xpath("count(//w:ins//w:tab)", namespaces=NS), 1)
        self.assertEqual(ws.read_document(str(self.path))["paragraphs"][0]["text"], "Hello line 1\nline 2\tend")

    def test_word_lock_blocks_offline_mutations(self):
        self.make_document()
        (self.path.parent / ("~$" + self.path.name)).touch()
        self.assert_rejected_unchanged(ws.apply_edit, "world", "reader")
        self.assert_rejected_unchanged(ws.add_comment, "review", paragraph_index=1)
        self.assertTrue(ws.read_document(str(self.path))["ok"])

    def test_source_change_before_write_is_not_overwritten(self):
        self.make_document()
        original_save = ws._save_docx_parts
        changed_bytes = []

        def concurrent_save(path, parts):
            self.make_document(paragraph(run("changed externally")))
            changed_bytes.append(self.path.read_bytes())
            return original_save(path, parts)

        with mock.patch.object(ws, "_save_docx_parts", side_effect=concurrent_save):
            result = ws.apply_edit(str(self.path), "world", "reader")
        self.assertFalse(result["ok"], result)
        self.assertEqual(self.path.read_bytes(), changed_bytes[0])

    def test_concurrent_comment_calls_preserve_both_updates(self):
        self.make_document()
        original_load = ws._load_docx_parts
        first_loaded = threading.Event()
        second_started = threading.Event()
        second_loaded = threading.Event()
        release_first = threading.Event()
        calls_lock = threading.Lock()
        calls = 0

        def controlled_load(path):
            nonlocal calls
            parts = original_load(path)
            with calls_lock:
                calls += 1
                number = calls
            if number == 1:
                first_loaded.set()
                if not release_first.wait(timeout=5):
                    raise RuntimeError("Timed out waiting to release first transaction")
            else:
                second_loaded.set()
            return parts

        def second_comment():
            second_started.set()
            return ws.add_comment(str(self.path), "second", paragraph_index=1)

        with mock.patch.object(ws, "_load_docx_parts", side_effect=controlled_load):
            with ThreadPoolExecutor(max_workers=2) as pool:
                first = pool.submit(ws.add_comment, str(self.path), "first", paragraph_index=1)
                try:
                    self.assertTrue(first_loaded.wait(timeout=2))
                    second = pool.submit(second_comment)
                    self.assertTrue(second_started.wait(timeout=2))
                    # The second transaction must wait before reading a stale
                    # copy, rather than merely serialize the final os.replace.
                    self.assertFalse(second_loaded.wait(timeout=0.1))
                finally:
                    release_first.set()
                results = [first.result(timeout=2), second.result(timeout=2)]
        self.assertTrue(all(result["ok"] for result in results), results)
        self.assertEqual(len({result["comment_id"] for result in results}), 2)
        comments = ws.read_comments(str(self.path), include_resolved=True)["comments"]
        self.assertEqual({comment["text"] for comment in comments}, {"first", "second"})

    @unittest.skipIf(os.name == "nt", "POSIX file modes")
    def test_atomic_write_preserves_file_permissions(self):
        self.make_document()
        self.path.chmod(0o640)
        self.assertTrue(ws.apply_edit(str(self.path), "world", "reader")["ok"])
        self.assertEqual(stat.S_IMODE(self.path.stat().st_mode), 0o640)

    def test_dtd_and_entities_are_rejected(self):
        raw = b'<!DOCTYPE w:document [<!ENTITY x "injected">]><w:document xmlns:w="' + W.encode() + b'"><w:body><w:p><w:r><w:t>&x;</w:t></w:r></w:p></w:body></w:document>'
        self.make_document(extra={"word/document.xml": raw})
        self.assert_rejected_unchanged(ws.apply_edit, "injected", "replacement")
        self.assertFalse(ws.read_document(str(self.path))["ok"])

    def test_duplicate_zip_entries_are_rejected(self):
        self.make_document()
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            with zipfile.ZipFile(self.path, "a") as archive:
                archive.writestr("word/document.xml", b"<invalid/>")
        self.assertFalse(ws.read_document(str(self.path))["ok"])

    def test_size_limit_precedes_decompression(self):
        self.make_document()
        with mock.patch.object(ws, "MAX_UNCOMPRESSED_BYTES", 10):
            self.assertFalse(ws.read_document(str(self.path))["ok"])

    def test_protected_document_is_not_modified(self):
        settings = etree.Element(q("settings"))
        etree.SubElement(settings, q("documentProtection")).set(q("enforcement"), "1")
        self.make_document(extra={"word/settings.xml": etree.tostring(settings)})
        self.assert_rejected_unchanged(ws.apply_edit, "world", "reader")

    def test_signed_document_is_not_modified(self):
        self.make_document(extra={"_xmlsignatures/sig1.xml": b"<signature/>"})
        self.assert_rejected_unchanged(ws.apply_edit, "world", "reader")

    def test_alternative_comments_relationship_path_is_preserved(self):
        comments = self.comment_parts()["word/comments.xml"]
        rels = etree.Element(f"{{{REL}}}Relationships", nsmap={None: REL})
        etree.SubElement(rels, f"{{{REL}}}Relationship", Id="rId1", Type=ws.COMMENTS_REL_TYPE, Target="custom-comments.xml")
        self.make_document(paragraph(marker("commentRangeStart"), run("hello"), marker("commentRangeEnd")), extra={
            "word/custom-comments.xml": comments,
            "word/_rels/document.xml.rels": etree.tostring(rels),
        })
        result = ws.reply_or_resolve_comment(str(self.path), "7", reply_text="reviewed", resolve=True)
        self.assertTrue(result["ok"], result)
        result = ws.read_comments(str(self.path), include_resolved=True)
        self.assertTrue(result["ok"], result)
        self.assertTrue(result["comments"][0]["resolved"])
        self.assertEqual(result["comments"][0]["replies"][0]["text"], "reviewed")
        with zipfile.ZipFile(self.path) as archive:
            self.assertNotIn("word/comments.xml", archive.namelist())

    def test_legacy_parent_gets_extension_entry_when_replying(self):
        self.make_document(extra=self.comment_parts())
        result = ws.reply_or_resolve_comment(str(self.path), "7", reply_text="reply")
        self.assertTrue(result["ok"], result)
        ex = self.xml("word/commentsExtended.xml")
        parent_ids = ex.xpath("//w15:commentEx/@w15:paraIdParent", namespaces=NS)
        ids = ex.xpath("//w15:commentEx/@w15:paraId", namespaces=NS)
        self.assertEqual(len(parent_ids), 1)
        self.assertIn(parent_ids[0], ids)

    def test_existing_inserted_revision_is_not_flattened(self):
        insertion = etree.Element(q("ins"))
        insertion.append(run("inserted"))
        self.make_document(paragraph(insertion))
        self.assert_rejected_unchanged(ws.apply_edit, "inserted", "new")

    def test_run_with_formatting_revision_is_not_split(self):
        r = run("format change", "b")
        change = etree.SubElement(r.find(q("rPr")), q("rPrChange"))
        change.set(q("id"), "10")
        etree.SubElement(change, q("rPr"))
        self.make_document(paragraph(r))
        self.assert_rejected_unchanged(ws.apply_edit, "change", "replacement")

    def test_content_control_is_not_modified(self):
        control = etree.Element(q("sdt"))
        properties = etree.SubElement(control, q("sdtPr"))
        etree.SubElement(properties, q("lock")).set(q("val"), "contentLocked")
        etree.SubElement(control, q("sdtContent")).append(paragraph(run("protected text")))
        self.make_document(control)
        self.assert_rejected_unchanged(ws.apply_edit, "protected", "replacement")
        self.assert_rejected_unchanged(ws.add_comment, "review", paragraph_index=1)

    def test_read_only_document_is_not_replaced(self):
        self.make_document()
        self.path.chmod(0o400)
        try:
            self.assert_rejected_unchanged(ws.apply_edit, "world", "reader")
        finally:
            self.path.chmod(0o600)

    def test_nested_textbox_text_is_not_duplicated_in_outer_paragraph(self):
        outer = paragraph(run("outer"))
        drawing = etree.SubElement(outer, q("drawing"))
        box = etree.SubElement(drawing, q("txbxContent"))
        box.append(paragraph(run("inner")))
        self.make_document(outer)
        result = ws.read_document(str(self.path))
        self.assertEqual([p["text"] for p in result["paragraphs"]], ["outer", "inner"])


if __name__ == "__main__":
    unittest.main()
