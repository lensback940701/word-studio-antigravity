"""Safety regressions using a small fake Word object model (no Windows claims)."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path
from types import SimpleNamespace as NS
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'plugin' / 'server'))
import word_com


class Collection:
    def __init__(self, items=()):
        self.items = list(items)

    @property
    def Count(self):
        return len(self.items)

    def Item(self, index):
        return self.items[index - 1]


class FakeFind:
    def __init__(self, rng):
        self.rng = rng
        self.Forward = False
        self.MatchWholeWord = True
        self.MatchWildcards = True
        self.MatchSoundsLike = True
        self.MatchAllWordForms = True
        self.Wrap = 1
        self.Format = True

    def ClearFormatting(self):
        pass

    def Execute(self):
        # Retain enough actual Find semantics to catch literal caret regressions.
        assert self.Forward and not self.MatchWholeWord and not self.MatchWildcards
        assert not self.MatchSoundsLike and not self.MatchAllWordForms
        assert self.Wrap == 0 and not self.Format
        self.rng.doc.last_find_query = self.Text
        literal = ''
        i = 0
        while i < len(self.Text):
            if self.Text[i] == '^' and i + 1 < len(self.Text):
                literal += {'^': '^', 'p': '\r', 'l': '\v'}.get(self.Text[i+1], self.Text[i+1])
                i += 2
            else:
                literal += self.Text[i]
                i += 1
        index = self.rng.Text.find(literal)
        if index < 0:
            return False
        start = self.rng.Start + index
        self.rng.Start, self.rng.End = start, start + len(literal)
        return True


class FakeRange:
    def __init__(self, doc, start, end, story=1):
        self.doc = doc
        self.Start = start
        self.End = end
        self.StoryType = story
        self.Fields = Collection()
        self.Footnotes = Collection()
        self.Endnotes = Collection()
        self.InlineShapes = Collection()

    @property
    def Document(self):
        return self.doc

    @property
    def Text(self):
        return self.doc.text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        self.doc.edits.append((self.Start, self.End, value, self.doc.TrackRevisions))
        self.doc.text = self.doc.text[:self.Start] + value + self.doc.text[self.End:]
        self.End = self.Start + len(value)
        self.doc.Saved = False

    @property
    def Duplicate(self):
        duplicate = FakeRange(self.doc, self.Start, self.End, self.StoryType)
        duplicate.Fields = self.Fields
        duplicate.Footnotes = self.Footnotes
        duplicate.Endnotes = self.Endnotes
        duplicate.InlineShapes = self.InlineShapes
        return duplicate

    @property
    def Find(self):
        return FakeFind(self)

    @property
    def Paragraphs(self):
        count = max(1, self.Text.count('\r') + (not self.Text.endswith('\r')))
        return Collection([None] * count)


class FakeComments(Collection):
    def Add(self, Range, Text):
        comment = NS(Index=self.Count + 1, Scope=Range.Duplicate, Range=NS(Text=Text), Done=False)
        self.items.append(comment)
        return comment


class FakeDoc:
    def __init__(self, text='hello world\r', full_name='/tmp/paper.docx', name=None):
        self.text = text
        self.FullName = full_name
        self.Name = name or full_name.rsplit('/', 1)[-1]
        self.Path = full_name.rsplit('/', 1)[0] if '/' in full_name else ''
        self.TrackRevisions = False
        self.Saved = True
        self.Fields = Collection()
        self.Comments = FakeComments()
        self.edits = []
        self.last_find_query = None

    @property
    def Content(self):
        return self.Range(0, len(self.text))

    @property
    def Paragraphs(self):
        return Collection([NS(Range=self.Content)])

    def Range(self, start, end):
        return FakeRange(self, start, end)


class FakeApp:
    def __init__(self, *docs):
        self.Documents = Collection(docs)
        self.ActiveDocument = docs[0] if docs else None
        self.UserName = 'Original author'
        self.Selection = NS(Range=docs[0].Content) if docs else None
        self.ActiveWindow = NS(ScrollIntoView=lambda *_: None)


class ComConnectionTests(unittest.TestCase):
    class FakeComError(Exception):
        def __init__(self, hresult):
            self.hresult = hresult
            super().__init__(str(hresult))

    def test_definitely_no_registered_word_returns_none(self):
        error = self.FakeComError(word_com.MK_E_UNAVAILABLE)
        fake = NS(client=NS(GetActiveObject=lambda _: (_ for _ in ()).throw(error)))
        with patch.object(word_com, 'win32com', fake), patch.object(word_com, 'pywintypes', NS(com_error=self.FakeComError)):
            self.assertIsNone(word_com._get_running_word())

    def test_missing_word_com_registration_returns_none(self):
        for hresult in (word_com.CO_E_CLASSSTRING, word_com.REGDB_E_CLASSNOTREG):
            with self.subTest(hresult=hresult):
                error = self.FakeComError(hresult)
                fake = NS(client=NS(GetActiveObject=lambda _: (_ for _ in ()).throw(error)))
                with patch.object(word_com, 'win32com', fake), patch.object(word_com, 'pywintypes', NS(com_error=self.FakeComError)):
                    self.assertIsNone(word_com._get_running_word())

    def test_busy_word_is_not_treated_as_word_closed(self):
        error = self.FakeComError(-2147418111)  # RPC_E_CALL_REJECTED
        fake = NS(client=NS(GetActiveObject=lambda _: (_ for _ in ()).throw(error)))
        with patch.object(word_com, 'win32com', fake), patch.object(word_com, 'pywintypes', NS(com_error=self.FakeComError)):
            with self.assertRaisesRegex(RuntimeError, 'safely inspect'):
                word_com._get_running_word()

    def test_access_denied_is_not_treated_as_word_closed(self):
        error = self.FakeComError(-2147024891)
        fake = NS(client=NS(GetActiveObject=lambda _: (_ for _ in ()).throw(error)))
        with patch.object(word_com, 'win32com', fake), patch.object(word_com, 'pywintypes', NS(com_error=self.FakeComError)):
            with self.assertRaisesRegex(RuntimeError, 'safely inspect'):
                word_com._get_running_word()


class LiveSafetyTests(unittest.TestCase):
    def setUp(self):
        self.doc = FakeDoc()
        self.app = FakeApp(self.doc)
        self.com = NS(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        self.patches = [
            patch.object(word_com, 'HAS_COM', True),
            patch.object(word_com, 'pythoncom', self.com),
            patch.object(word_com, '_get_running_word', lambda: self.app),
        ]
        for patcher in self.patches:
            patcher.start()
            self.addCleanup(patcher.stop)

    def test_explicit_path_does_not_pick_cloud_document_with_same_basename(self):
        cloud = FakeDoc(full_name='https://example.sharepoint.com/Research/paper.docx')
        self.app = FakeApp(cloud)
        with self.assertRaisesRegex(ValueError, 'cloud document'):
            word_com._match_document(self.app, '/tmp/paper.docx')
        self.assertIs(word_com._match_document(self.app, cloud.FullName), cloud)

    def test_identical_names_require_disambiguation(self):
        self.app = FakeApp(self.doc, FakeDoc(full_name='/other/paper.docx'))
        with self.assertRaisesRegex(ValueError, 'Multiple'):
            word_com._match_document(self.app, 'paper.docx')
        self.assertIs(word_com._match_document(self.app, '/tmp/paper.docx'), self.doc)

    def test_active_document_inspection_failure_does_not_select_first(self):
        class Inaccessible:
            Documents = Collection([self.doc])
            @property
            def ActiveDocument(self):
                raise PermissionError('Word is busy')
        with self.assertRaises(PermissionError):
            word_com._match_document(Inaccessible(), None)

    def test_cell_edit_preserves_end_of_cell_marker(self):
        self.doc.text = 'Cell text\r\x07'
        result = word_com.apply_edit(self.doc.FullName, paragraph_index=1, replacement_text='New text')
        self.assertTrue(result['ok'], result)
        self.assertEqual(self.doc.text, 'New text\r\x07')
        self.assertTrue(self.doc.edits[0][3])
        self.assertFalse(self.doc.TrackRevisions)
        self.assertEqual(self.app.UserName, 'Original author')

    def test_trim_removes_only_one_paragraph_terminator(self):
        self.doc.text = 'Text\r\r'
        self.assertEqual(word_com._trim_para_break(self.doc.Content).Text, 'Text\r')

    def test_comment_missing_text_does_not_broaden_anchor(self):
        result = word_com.add_comment(self.doc.FullName, 'Comment', target_text='missing', paragraph_index=1)
        self.assertFalse(result['ok'])
        self.assertEqual(self.doc.Comments.Count, 0)

    def test_comment_duplicate_text_is_rejected(self):
        self.doc.text = 'hello hello\r'
        result = word_com.add_comment(self.doc.FullName, 'Comment', target_text='hello', paragraph_index=1)
        self.assertFalse(result['ok'])
        self.assertIn('ambiguous', result['error'])
        self.assertEqual(self.doc.Comments.Count, 0)

    def test_comment_selection_in_other_document_is_rejected(self):
        self.app.Selection = NS(Range=FakeDoc(full_name='/tmp/other.docx').Content)
        result = word_com.add_comment(self.doc.FullName, 'Comment')
        self.assertFalse(result['ok'])
        self.assertEqual(self.doc.Comments.Count, 0)

    def test_comment_scope_is_not_silently_expanded(self):
        self.doc.Comments.Add(Range=self.doc.Range(0, 5), Text='Discuss hello')
        result = word_com.apply_edit(self.doc.FullName, target_text='world', comment_id='1', replacement_text='wrong')
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.edits)

    def test_duplicate_edit_in_paragraph_is_rejected(self):
        self.doc.text = 'same same\r'
        result = word_com.apply_edit(self.doc.FullName, target_text='same', paragraph_index=1, replacement_text='new')
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.edits)

    def test_overlapping_matches_are_ambiguous(self):
        self.doc.text = 'aaaa\r'
        result = word_com.apply_edit(self.doc.FullName, target_text='aaa', replacement_text='new')
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.edits)

    def test_literal_caret_does_not_become_word_find_control_code(self):
        self.doc.text = 'literal ^p text\r'
        result = word_com.apply_edit(self.doc.FullName, target_text='^p', replacement_text='caret')
        self.assertTrue(result['ok'], result)
        self.assertEqual(self.doc.text, 'literal caret text\r')
        self.assertEqual(self.doc.last_find_query, '^^p')

    def test_partial_field_result_edit_is_rejected(self):
        self.doc.text = 'before CITATION after\r'
        self.doc.Fields = Collection([NS(Code=NS(Start=7, End=9), Result=NS(Start=10, End=15))])
        result = word_com.apply_edit(self.doc.FullName, target_text='TATION', replacement_text='bad')
        self.assertFalse(result['ok'])
        self.assertTrue(result['has_fields'])
        self.assertFalse(self.doc.edits)

    def test_plain_text_outside_field_can_be_edited(self):
        self.doc.text = 'before CITATION after\r'
        self.doc.Fields = Collection([NS(Code=NS(Start=7, End=9), Result=NS(Start=10, End=15))])
        result = word_com.apply_edit(self.doc.FullName, target_text='after', replacement_text='safe')
        self.assertTrue(result['ok'], result)
        self.assertEqual(self.doc.text, 'before CITATION safe\r')

    def test_footnote_marker_edit_is_rejected(self):
        self.doc.text = 'note\x02\r'
        result = word_com.apply_edit(self.doc.FullName, paragraph_index=1, replacement_text='new')
        self.assertFalse(result['ok'])
        self.assertTrue(result['has_footnote'])
        self.assertFalse(self.doc.edits)

    def test_internal_cell_marker_is_rejected_even_when_forced(self):
        self.doc.text = 'first\r\x07second\r\x07'
        result = word_com.apply_edit(self.doc.FullName, paragraph_index=1, replacement_text='new', force_fields=True)
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.edits)

    def test_empty_target_does_not_replace_whole_paragraph(self):
        result = word_com.apply_edit(self.doc.FullName, target_text='', paragraph_index=1, replacement_text='new')
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.edits)

    def test_word_state_restored_when_edit_fails(self):
        class FailingRange(FakeRange):
            @property
            def Text(self):
                return self.doc.text[self.Start:self.End]
            @Text.setter
            def Text(self, value):
                raise PermissionError('protected document')
        with patch.object(word_com, '_find_subrange_by_text', return_value=FailingRange(self.doc, 0, 5)):
            result = word_com.apply_edit(self.doc.FullName, target_text='hello', replacement_text='new')
        self.assertFalse(result['ok'])
        self.assertFalse(self.doc.TrackRevisions)
        self.assertEqual(self.app.UserName, 'Original author')

    def test_failed_resolve_reports_actual_state_after_successful_edit(self):
        class CannotResolve:
            Index = 1
            Scope = self.doc.Range(0, 5)
            @property
            def Done(self):
                return False
            @Done.setter
            def Done(self, value):
                raise RuntimeError('resolve unsupported')
        self.doc.Comments = Collection([CannotResolve()])
        result = word_com.apply_edit(self.doc.FullName, comment_id='1', replacement_text='new', resolve_comment=True)
        self.assertTrue(result['ok'], result)
        self.assertFalse(result['resolved'])
        self.assertTrue(result['warnings'])
        self.assertEqual(self.doc.text, 'new world\r')

    def test_reply_failure_is_not_reported_as_success(self):
        comment = self.doc.Comments.Add(Range=self.doc.Range(0, 5), Text='comment')
        with patch.object(word_com, '_reply_to_comment_obj', return_value=(False, 'unsupported')):
            result = word_com.reply_or_resolve_comment(self.doc.FullName, '1', reply_text='reply')
        self.assertFalse(result['ok'])
        self.assertIn('unsupported', result['error'])

    def test_unsaved_document_does_not_open_modal_save_dialog(self):
        self.doc.Path = ''
        result = word_com.save_document(self.doc.FullName)
        self.assertFalse(result['ok'])
        self.assertIn('once in Word', result['error'])


if __name__ == '__main__':
    unittest.main()
