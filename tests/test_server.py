"""MCP routing, protocol payload and actual stdio subprocess regressions."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from types import SimpleNamespace
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'plugin' / 'server'))
import server


def document_fixture(path):
    parts = {
        '[Content_Types].xml': '''<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>''',
        '_rels/.rels': '''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>''',
        'word/document.xml': '''<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Safety test paragraph.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>''',
    }
    with zipfile.ZipFile(path, 'w') as archive:
        for name, text in parts.items():
            archive.writestr(name, text)


def wire(result):
    return result.model_dump(by_alias=True, exclude_none=True)


class RoutingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.directory = Path(self.temp.name)
        self.data_patch = patch.object(server, 'DATA_DIR', self.directory / 'history')
        self.data_patch.start()
        self.addCleanup(self.data_patch.stop)

    def test_result_retains_structured_content_and_error_on_wire(self):
        result = wire(server._tool_result('failed', {'ok': False, 'error': 'test'}, True))
        self.assertTrue(result['isError'])
        self.assertEqual(result['structuredContent']['error'], 'test')

    def test_word_inspection_error_never_falls_back_to_disk(self):
        path = self.directory / 'paper.docx'
        document_fixture(path)
        with patch.object(server.word_com, 'is_open_in_word', side_effect=PermissionError('Word access denied')):
            with patch.object(server.docx_offline, 'apply_edit') as offline:
                with self.assertRaises(PermissionError):
                    asyncio.run(server.apply_word_edit('new', str(path), 'Safety'))
                offline.assert_not_called()

    def test_unregistered_word_still_allows_offline_preview_and_comments(self):
        class MissingWordClass(Exception):
            hresult = server.word_com.CO_E_CLASSSTRING

        def no_word(_):
            raise MissingWordClass('Invalid class string')

        path = self.directory / 'paper.docx'
        document_fixture(path)
        fake_win32com = SimpleNamespace(client=SimpleNamespace(GetActiveObject=no_word))
        fake_pythoncom = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        with patch.object(server.word_com, 'HAS_COM', True), \
                patch.object(server.word_com, 'win32com', fake_win32com), \
                patch.object(server.word_com, 'pythoncom', fake_pythoncom), \
                patch.object(server.word_com, 'pywintypes', SimpleNamespace(com_error=MissingWordClass)):
            state = server._build_ui_state(str(path))
            self.assertTrue(state['ok'], state)
            self.assertEqual(state['mode'], 'offline_docx')
            self.assertFalse(state['word_running'])
            result = wire(asyncio.run(server.app_add_comment('clarify', 1, str(path), 'Safety')))
            self.assertFalse(result['isError'], result)
            self.assertEqual(result['structuredContent']['state']['doc']['comments'][0]['text'], 'clarify')

    def test_ui_reports_word_inspection_error(self):
        with patch.object(server.word_com, 'is_open_in_word', side_effect=RuntimeError('Word busy')):
            state = server._build_ui_state('/tmp/paper.docx')
        self.assertFalse(state['ok'])
        self.assertEqual(state['mode'], 'none')
        self.assertIn('Word busy', state['error'])

    def test_directory_or_non_docx_not_routed_to_offline_backend(self):
        text = self.directory / 'document.txt'
        text.write_text('plain text')
        with patch.object(server.word_com, 'is_open_in_word', return_value=(False, None)):
            self.assertEqual(server._resolve_target(str(text)), ('none', None))
            self.assertEqual(server._resolve_target(str(self.directory)), ('none', None))

    def test_unwritable_history_does_not_block_document_read(self):
        path = self.directory / 'paper.docx'
        document_fixture(path)
        with patch.object(server, '_recent_file_path', side_effect=PermissionError('read-only')):
            state = server._build_ui_state(str(path))
        self.assertTrue(state['ok'], state)
        self.assertEqual(state['recent_files'], [])

    def test_missing_document_is_protocol_error_result(self):
        result = asyncio.run(server.app_load_state(str(self.directory / 'missing.docx')))
        data = wire(result)
        self.assertTrue(data['isError'])
        self.assertFalse(data['structuredContent']['ok'])

    def test_add_comment_failure_is_not_reported_as_success(self):
        path = self.directory / 'paper.docx'
        document_fixture(path)
        result = asyncio.run(server.app_add_comment('test', 1, str(path), 'missing'))
        data = wire(result)
        self.assertTrue(data['isError'])
        self.assertFalse(data['structuredContent']['action']['ok'])
        self.assertNotEqual(data['content'][0]['text'], 'comment added')


@contextlib.asynccontextmanager
async def stdio_session(data_dir):
    from mcp.client.stdio import StdioServerParameters
    params = StdioServerParameters(
        command=sys.executable,
        args=[str(ROOT / 'plugin' / 'server' / 'server.py'), '--data-dir', str(data_dir)],
        env={'PYTHONPATH': os.environ.get('PYTHONPATH', ''), 'PYTHONUNBUFFERED': '1'},
    )
    try:
        from mcp import Client
    except ImportError:
        from mcp import ClientSession
        from mcp.client.stdio import stdio_client
        async with stdio_client(params) as streams:
            async with ClientSession(*streams) as session:
                await session.initialize()
                yield session
    else:
        async with Client(params, read_timeout_seconds=15) as session:
            yield session


class StdioIntegrationTests(unittest.IsolatedAsyncioTestCase):
    async def test_real_subprocess_tools_resources_preview_and_comment_roundtrip(self):
        with tempfile.TemporaryDirectory() as temporary:
            directory = Path(temporary)
            path = directory / 'paper.docx'
            document_fixture(path)
            async with stdio_session(directory / 'data') as session:
                tools = await session.list_tools()
                names = {tool.name for tool in tools.tools}
                self.assertIn('preview_word_inline', names)
                self.assertIn('apply_word_edit', names)
                self.assertEqual(len(names), 16)
                resource = await session.read_resource(server.APP_URI)
                html = wire(resource)['contents'][0]
                self.assertEqual(html['mimeType'], 'text/html;profile=mcp-app')
                self.assertIn('<html', html['text'].lower())
                preview = wire(await session.call_tool('preview_word_inline', {'file_path': str(path)}))
                self.assertFalse(preview.get('isError', False), preview)
                self.assertEqual(preview['structuredContent']['mode'], 'offline_docx')
                self.assertEqual(preview['structuredContent']['doc']['paragraphs'][0]['text'], 'Safety test paragraph.')
                comment = wire(await session.call_tool('app_add_comment', {
                    'file_path': str(path), 'paragraph_index': 1,
                    'target_text': 'Safety', 'comment_text': 'Please clarify.',
                }))
                self.assertFalse(comment.get('isError', False), comment)
                comments = comment['structuredContent']['state']['doc']['comments']
                self.assertEqual(comments[0]['text'], 'Please clarify.')
                self.assertEqual(comments[0]['quoted_text'], 'Safety')
                error = wire(await session.call_tool('app_load_state', {'file_path': str(directory / 'missing.docx')}))
                self.assertTrue(error['isError'])
                self.assertFalse(error['structuredContent']['ok'])


if __name__ == '__main__':
    unittest.main()
