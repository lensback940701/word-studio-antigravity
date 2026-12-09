import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';

// Exercise the real UI against a stubbed MCP transport. No Antigravity, Word,
// network access, or private documents are used in these tests.
const source = await readFile(new URL('../src/main.ts', import.meta.url), 'utf8');
const result = await build({
  stdin: { contents: source, loader: 'ts', resolveDir: process.cwd() },
  bundle: true, write: false, format: 'iife',
  plugins: [{ name: 'mock-mcp-transport', setup(builder) {
    builder.onResolve({ filter: /^@modelcontextprotocol\/ext-apps$/ }, () => ({ path: 'mock', namespace: 'mock' }));
    builder.onLoad({ filter: /.*/, namespace: 'mock' }, () => ({ contents: `
      export class App {
        constructor() { window.__app = this; }
        async connect() { if (window.__mock.connectError) throw Error(window.__mock.connectError); }
        getHostContext() { return {}; }
        getHostCapabilities() { return window.__mock.capabilities; }
        async callServerTool(request) { window.__mock.calls.push(request); return window.__mock.tool(request); }
        async sendMessage(request) { window.__mock.messages.push(request); return window.__mock.messageResult; }
      }
      export function applyDocumentTheme() {}
      export function applyHostStyleVariables() {}
    ` }));
  } }],
});
const script = result.outputFiles[0].text;
const settle = () => new Promise((resolve) => setTimeout(resolve, 0));

function paragraph(text = 'A first paragraph.', index = 1, comments = []) {
  return { index, style: 'Normal', heading_level: 0, in_table: false, text, comments, revisions: [] };
}
function comment(overrides = {}) {
  return { comment_id: '1', author: 'Reviewer', date: '', text: 'Please clarify.', quoted_text: 'first', paragraph_index: 1, paragraph_context: '', resolved: false, replies: [], ...overrides };
}
function fixture({ path = '/documents/a.docx', mode = 'offline_docx', paragraphs = [paragraph()], comments = [], total = paragraphs.length } = {}) {
  return {
    ok: true, mode, requested_path: path, resolved_path: path, word_running: mode === 'live_com',
    open_docs: [], recent_files: ['/documents/a.docx', '/documents/b.docx'],
    doc: { name: path.split('/').pop(), full_name: path, mode, saved: false, track_revisions: true,
      total_paragraphs: total, start_para: paragraphs[0]?.index || 1, end_para: paragraphs.at(-1)?.index || 1,
      has_more: total > (paragraphs.at(-1)?.index || 1), paragraphs, comments },
  };
}
async function mount(t, state = fixture(), options = {}) {
  const dom = new JSDOM('<div id="root"></div>', { url: 'https://word-studio.invalid', runScripts: 'outside-only' });
  t.after(() => dom.window.close());
  dom.window.HTMLElement.prototype.scrollIntoView = function () { this.dataset.scrolled = 'yes'; };
  dom.window.__mock = {
    calls: [], messages: [], capabilities: { message: {}, serverTools: {} }, messageResult: {},
    tool: async () => ({ structuredContent: structuredClone(state) }), ...options,
  };
  dom.window.eval(script);
  await settle();
  if (!options.connectError) {
    dom.window.__app.ontoolresult({ structuredContent: structuredClone(state) });
  }
  const doc = dom.window.document;
  return {
    dom, doc, mock: dom.window.__mock,
    async click(selector) { const el = doc.querySelector(selector); assert.ok(el, selector); el.click(); await settle(); },
    select(para, start, end) {
      const text = doc.querySelector(`[data-para-text="${para}"]`).firstChild;
      const range = doc.createRange(); range.setStart(text, start); range.setEnd(text, end);
      const selection = dom.window.getSelection(); selection.removeAllRanges(); selection.addRange(range);
    },
    update(next) { dom.window.__app.ontoolresult({ structuredContent: structuredClone(next) }); },
  };
}

test('untrusted comment IDs and document text stay text in preview', async (t) => {
  const attack = '"><img src=x onerror="window.hacked=1">';
  const c = comment({ comment_id: attack, text: '<script>attack</script>', quoted_text: 'class' });
  const ui = await mount(t, fixture({ paragraphs: [paragraph('class & <safe>', 1, [c])], comments: [c] }));
  await ui.click('[data-tab="preview"]');
  assert.equal(ui.doc.querySelector('img,script,iframe'), null);
  assert.equal(ui.doc.querySelector('[data-para-text]').textContent, 'class & <safe>');
  assert.equal(ui.doc.querySelector('mark').dataset.jumpComment, attack);
  assert.equal(ui.dom.window.hacked, undefined);
});

test('comment highlighting never rewrites markup and skips ambiguous spans', async (t) => {
  const comments = [comment({ quoted_text: 'class', comment_id: '1' }), comment({ quoted_text: 'mark', comment_id: '2' }), comment({ quoted_text: 'again', comment_id: '3' })];
  const text = 'class mark again again';
  const ui = await mount(t, fixture({ paragraphs: [paragraph(text, 1, comments)], comments }));
  await ui.click('[data-tab="preview"]');
  assert.equal(ui.doc.querySelector('[data-para-text]').textContent, text);
  assert.deepEqual([...ui.doc.querySelectorAll('mark')].map((el) => el.textContent), ['class', 'mark']);
  assert.ok([...ui.doc.querySelectorAll('mark')].every((el) => el.className === 'c-hl'));
});

test('save, open, and resolve failures never claim success', async (t) => {
  for (const [mode, action] of [['live_com', 'save-word'], ['offline_docx', 'open-in-word'], ['offline_docx', 'toggle-resolve']]) {
    const state = fixture({ mode, comments: [comment()] });
    const ui = await mount(t, state);
    ui.mock.tool = async () => ({ isError: true, structuredContent: { action: { ok: false, error: 'Permission denied' }, state } });
    await ui.click(`[data-action="${action}"]`);
    assert.match(ui.doc.querySelector('.notice-err').textContent, /Permission denied/);
    assert.equal(ui.doc.querySelector('.notice-ok'), null);
  }
});

test('a rejected host message is reported as rejected', async (t) => {
  const ui = await mount(t, fixture({ comments: [comment()] }), { messageResult: { isError: true } });
  await ui.click('[data-action="send-comment"]');
  assert.match(ui.doc.querySelector('.notice-err').textContent, /拒绝/);
  assert.equal(ui.doc.querySelector('.notice-ok'), null);
});

test('switching documents discards a pending comment composer', async (t) => {
  const ui = await mount(t);
  await ui.click('[data-action="start-comment"]');
  assert.ok(ui.doc.querySelector('#comment-input'));
  ui.update(fixture({ path: '/documents/b.docx' }));
  assert.equal(ui.doc.querySelector('#comment-input'), null);
  assert.equal(ui.doc.querySelector('[data-action="save-comment"]'), null);
  assert.equal(ui.mock.calls.filter((c) => c.name === 'app_add_comment').length, 0);
});

test('repeated selected text is refused instead of anchoring the first occurrence', async (t) => {
  const ui = await mount(t, fixture({ paragraphs: [paragraph('same same')] }));
  ui.select(1, 5, 9);
  await ui.click('[data-action="start-comment"]');
  assert.equal(ui.doc.querySelector('#comment-input'), null);
  assert.match(ui.doc.querySelector('.notice').textContent, /唯一定位/);
});

test('a selection from another paragraph cannot anchor the current paragraph', async (t) => {
  const ui = await mount(t, fixture({ paragraphs: [paragraph('same', 1), paragraph('same', 2)] }));
  ui.select(1, 0, 4);
  await ui.click('[data-action="start-comment"][data-para="2"]');
  assert.equal(ui.doc.querySelector('#comment-input'), null);
  assert.match(ui.doc.querySelector('.notice').textContent, /当前段落/);
});

test('a valid selection keeps exact whitespace and explicit document identity', async (t) => {
  const state = fixture({ paragraphs: [paragraph('first second third')] });
  const ui = await mount(t, state);
  ui.select(1, 5, 13);
  await ui.click('[data-action="start-comment"]');
  const input = ui.doc.querySelector('#comment-input');
  input.value = 'Clarify this phrase'; input.dispatchEvent(new ui.dom.window.Event('input'));
  ui.mock.tool = async () => ({ structuredContent: { action: { ok: true, comment_id: '2' }, state } });
  await ui.click('[data-action="save-comment"]');
  const call = ui.mock.calls.find((c) => c.name === 'app_add_comment');
  assert.equal(call.arguments.target_text, ' second ');
  assert.equal(call.arguments.file_path, '/documents/a.docx');
  assert.equal(call.arguments.paragraph_index, 1);
});

test('comment navigation loads a paragraph beyond the current page', async (t) => {
  const state = fixture({ comments: [comment({ paragraph_index: 150 })], total: 200 });
  const ui = await mount(t, state);
  ui.mock.tool = async (request) => ({ structuredContent: fixture({ paragraphs: [paragraph('Target', 150)], comments: state.doc.comments, total: 200 }) });
  await ui.click('[data-action="locate-comment"]');
  const call = ui.mock.calls.find((c) => c.arguments.start_para === 130);
  assert.ok(call);
  assert.equal(ui.doc.querySelector('[data-para-idx="150"]').dataset.scrolled, 'yes');
});

test('a delayed response cannot replace a newer model-selected document', async (t) => {
  const state = fixture({ mode: 'live_com' });
  const ui = await mount(t, state);
  let complete;
  ui.mock.tool = () => new Promise((resolve) => { complete = resolve; });
  await ui.click('[data-action="save-word"]');
  ui.update(fixture({ path: '/documents/b.docx' }));
  complete({ structuredContent: { action: { ok: true }, state } });
  await settle();
  assert.match(ui.doc.querySelector('.doc-meta').textContent, /b\.docx/);
  assert.doesNotMatch(ui.doc.querySelector('.doc-meta').textContent, /a\.docx/);
});

test('connection failure displays a usable error instead of an endless spinner', async (t) => {
  const ui = await mount(t, fixture(), { connectError: 'Host unavailable' });
  assert.match(ui.doc.querySelector('.notice-err').textContent, /Host unavailable/);
  assert.doesNotMatch(ui.doc.body.textContent, /正在连接/);
});

test('global views without message capability do not expose send actions', async (t) => {
  const ui = await mount(t, fixture({ comments: [comment()] }), { capabilities: { serverTools: {} } });
  assert.equal(ui.doc.querySelector('[data-action="send-comment"], [data-action="send-all"]'), null);
});
