const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const { resolve } = require('../lib/upstream');
const context = { TextDecoder }; vm.createContext(context);
vm.runInContext(fs.readFileSync('public/markdown.js', 'utf8'), context);
vm.runInContext(fs.readFileSync('public/stream.js', 'utf8'), context);
test('HTML input and code remain inert', () => {
  const output = context.WordMarkdown.render('<img src=x onerror=alert(1)>\n\n```html\n<script>x</script>\n```');
  assert.ok(!output.includes('<img')); assert.ok(!output.includes('<script>'));
  assert.ok(output.includes('&lt;script&gt;'));
});
test('untrusted endpoints and mismatched providers are rejected', () => {
  for (const baseUrl of ['http://127.0.0.1/v1', 'https://evil.test/v1', 'https://api.openai.com.evil.test/v1', 'https://api.moonshot.cn/v1?evil']) assert.throws(() => resolve({ baseUrl, apiKey: 'example' }));
  assert.throws(() => resolve({ provider: 'openai', baseUrl: 'https://api.moonshot.cn/v1', apiKey: 'example' }));
  assert.throws(() => resolve({ provider: 'gemini', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'example' }));
  assert.equal(resolve({ provider: 'openai', apiKey: 'example', model: 'selected-model' }).base, 'https://api.openai.com/v1');
  const gemini = resolve({ provider: 'gemini', apiKey: 'g-key' });
  assert.equal(gemini.base, 'https://generativelanguage.googleapis.com/v1beta/openai');
  assert.equal(gemini.model, 'gemini-2.5-flash');
  const deepseek = resolve({ provider: 'deepseek', apiKey: 'ds-key' });
  assert.equal(deepseek.base, 'https://api.deepseek.com/v1');
  assert.equal(deepseek.model, 'deepseek-chat');
  assert.equal(resolve({ provider: 'qwen', apiKey: 'q-key' }).base, 'https://dashscope.aliyuncs.com/compatible-mode/v1');
  assert.equal(resolve({ provider: 'zhipu', apiKey: 'z-key' }).base, 'https://open.bigmodel.cn/api/paas/v4');
  assert.equal(resolve({ provider: 'siliconflow', apiKey: 's-key' }).base, 'https://api.siliconflow.cn/v1');
  assert.equal(resolve({ provider: 'openrouter', apiKey: 'o-key' }).base, 'https://openrouter.ai/api/v1');
  assert.equal(resolve({ provider: 'groq', apiKey: 'gr-key' }).base, 'https://api.groq.com/openai/v1');
});
function body(text) { const bytes = new TextEncoder().encode(text); return new ReadableStream({ start(controller) { for (const byte of bytes) controller.enqueue(Uint8Array.of(byte)); controller.close(); } }); }
test('SSE survives byte boundaries and rejects interrupted output', async () => {
  assert.equal(await context.WordStream.read(body('data: {"choices":[{"delta":{"content":"中文"}}]}\r\n\r\ndata: [DONE]\r\n\r\n'), 'kimi', () => {}), '中文');
  await assert.rejects(context.WordStream.read(body('data: {"choices":[{"delta":{"content":"partial"}}]}\n\n'), 'kimi', () => {}));
  assert.equal(await context.WordStream.read(body('data: {"type":"response.output_text.delta","delta":"ok"}\n\ndata: {"type":"response.completed"}\n\n'), 'openai', () => {}), 'ok');
  await assert.rejects(context.WordStream.read(body('data: {"type":"response.incomplete"}\n\n'), 'openai', () => {}));
});
test('local routes work and private project files are inaccessible', async () => {
  const server = require('../scripts/dev-server'); await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${server.address().port}`;
  try {
    for (const route of ['/api/chat', '/api/models']) {
      const res = await fetch(base + route, { method: 'POST', body: '{}' }); assert.equal(res.status, 400); assert.ok((await res.json()).error);
    }
    for (const route of ['/.git/config', '/package.json', '/api/chat.js', '/%2e%2e%2fpackage.json']) assert.equal((await fetch(base + route)).status, 404);
    assert.equal((await fetch(base + '/taskpane.html')).status, 200);
  } finally { await new Promise(resolve => server.close(resolve)); }
});
vm.runInContext(fs.readFileSync('public/document-context.js', 'utf8'), context);
test('retrieval can find relevant passages beyond the old 20k cutoff', () => {
  const result = context.WordDocumentContext.retrieve(('无关内容'.repeat(800) + '\n').repeat(12) + '违约责任：赔偿上限为十万元', '违约责任赔偿上限', 3000);
  assert.ok(result.text.includes('十万元')); assert.equal(result.complete, false); assert.ok(result.text.length < 3000);
});
// Extract the exact production function to exercise Word host safety without an Office installation.
const source = fs.readFileSync('public/taskpane.js', 'utf8');
const applySource = source.slice(source.indexOf('  async function applyAnchored'), source.indexOf('  async function wordReplaceSelection'));
test('anchored write uses original range and refuses changed original', async () => {
  let writes = 0;
  const range = { text: 'original', load() {}, insertText(text) { writes++; assert.equal(text, 'revised'); } };
  const host = { isWordReady: true, WordMarkdown: context.WordMarkdown, showToast() {}, Word: { InsertLocation: { replace: 'replace' }, run: async (bound, action) => { assert.equal(bound, range); await action({ sync: async () => {} }); } } };
  vm.createContext(host); vm.runInContext(applySource, host);
  await host.applyAnchored('revised', { range, expected: 'original' }); assert.equal(writes, 1);
  range.text = 'user changed text';
  await assert.rejects(host.applyAnchored('revised', { range, expected: 'original' })); assert.equal(writes, 1);
});
const directSource = source.slice(source.indexOf('  async function applyDirectEdit'), source.indexOf('  async function wordInsertAfterSelection'));
test('direct edit replaces selection in place and undo restores original safely', async () => {
  const makeRange = (text) => ({
    text,
    tracked: false,
    load() {},
    track() { this.tracked = true; },
    untrack() { this.tracked = false; },
    insertText(next) { return makeRange(next); }
  });
  const initialRange = makeRange('原始句子');
  const host = {
    isWordReady: true,
    WordMarkdown: context.WordMarkdown,
    editAnchor: initialRange,
    resultAnchor: null,
    undoState: null,
    currentSelectionText: '原始句子',
    releaseTrackedRange: async (r) => { r.untrack(); },
    updateSelectionUI(t) { host.uiText = t; },
    showToast() {},
    Word: { InsertLocation: { replace: 'replace' }, run: async (_bound, action) => action({ sync: async () => {} }) }
  };
  vm.createContext(host);
  vm.runInContext(directSource, host);
  await host.applyDirectEdit('润色后的句子', { range: initialRange, expected: '原始句子' }, '原始句子', 'plain');
  assert.equal(host.uiText, '润色后的句子');
  assert.equal(host.undoState.originalText, '原始句子');
  assert.equal(host.undoState.expectedAfter, '润色后的句子');
  assert.equal(host.undoState.range.tracked, true);

  const undone = await host.undoDirectEdit();
  assert.equal(undone, true);
  assert.equal(host.uiText, '原始句子');
  assert.equal(host.undoState, null);
  assert.equal(host.resultAnchor.expected, '原始句子');
});

// --- 2026-12-21 修复：选区同步保护、互斥提示、写回退路、无 alert ---
const uiSource = source.slice(source.indexOf('  function updateSelectionUI'), source.indexOf('  async function releaseTrackedRange'));
test('selection sync keeps unsaved manual input and manual refresh still overrides it', () => {
  const makeEl = () => ({ value: '', textContent: '', className: '', title: '', querySelector() { return { textContent: '' }; } });
  const textarea = makeEl();
  const host = {
    inputDirty: true,
    lastSyncedSelectionText: 'Word 原文',
    isWordReady: true,
    document: { activeElement: textarea, getElementById: id => (id === 'selectionText' ? textarea : makeEl()) }
  };
  vm.createContext(host); vm.runInContext(uiSource, host);
  textarea.value = '我手输的修改';
  host.updateSelectionUI('Word 新选区');
  assert.equal(textarea.value, '我手输的修改', '未提交的手输内容不得被选区同步覆盖');
  host.updateSelectionUI('Word 新选区', { force: true });
  assert.equal(textarea.value, 'Word 新选区', '显式刷新必须覆盖输入框');
  assert.equal(host.inputDirty, false);
  assert.equal(host.lastSyncedSelectionText, 'Word 新选区');
});
test('selection sync still updates a clean input box', () => {
  const makeEl = () => ({ value: '', textContent: '', className: '', title: '', querySelector() { return { textContent: '' }; } });
  const textarea = makeEl();
  const host = {
    inputDirty: false,
    lastSyncedSelectionText: '',
    isWordReady: true,
    document: { activeElement: null, getElementById: id => (id === 'selectionText' ? textarea : makeEl()) }
  };
  vm.createContext(host); vm.runInContext(uiSource, host);
  host.updateSelectionUI('Word 选区');
  assert.equal(textarea.value, 'Word 选区');
});
test('user typing keeps the dirty flag so the next Word sync cannot overwrite it', () => {
  const makeEl = () => ({ value: '', textContent: '', className: '', title: '', querySelector() { return { textContent: '' }; } });
  const textarea = makeEl();
  const host = {
    inputDirty: false,
    lastSyncedSelectionText: 'Word 原文',
    isWordReady: true,
    document: { activeElement: textarea, getElementById: id => (id === 'selectionText' ? textarea : makeEl()) }
  };
  vm.createContext(host); vm.runInContext(uiSource, host);
  host.inputDirty = true;
  textarea.value = '我手输的修改';
  host.updateSelectionUI('我手输的修改', { source: 'user' });
  assert.equal(host.inputDirty, true, '用户输入不得被当作 Word 同步而清掉脏标记');
  host.document.activeElement = null;
  host.updateSelectionUI('Word 新选区');
  assert.equal(textarea.value, '我手输的修改', '失焦后 Word 选区仍不得覆盖未提交的手输内容');
});
test('taskpane no longer uses blocking alert and reports writeback fallback', () => {
  assert.equal(source.includes('alert('), false, '不应再使用模态 alert');
  assert.ok(source.includes('resolveRetryAnchor'), '重试应走可复用锚点解析');
  assert.ok(source.includes('手动写回'), '写回失败应提示可手动写回');
  assert.ok(source.includes('已有 AI 修改任务在进行'), '互斥时应给出提示');
  assert.ok(source.includes('正在排版文档'), '排版互斥时应给出提示');
  const callKimiSource = source.slice(source.indexOf('  async function callKimi'), source.indexOf('  function initSelectionActions'));
  assert.equal(callKimiSource.includes('...config'), false, 'callKimi 不应整包展开 config 发送多余字段');
  assert.ok(source.includes("if (e.key === 'Enter' && !e.shiftKey && !e.isComposing)"), '输入框 Enter 监听应检查中文输入法 isComposing');
  assert.ok(source.includes('humanizeRulesPromise = null'), '去 AI 味规则包加载失败后应清除失败缓存以支持重试');
  assert.ok(source.includes('OPTIONAL_EMPTY_FIELDS'), '排版偏好恢复不应把合法空值（如学术论文无底色）当异常重置');
});

test('markdown renders English tables, EOF tables, code blocks, math, and snake_case cleanly', () => {
  const mdTable = '| Name | Status |\n| --- | :---: |\n| API | OK |';
  const renderedTable = context.WordMarkdown.render(mdTable);
  assert.ok(renderedTable.includes('<th>Name</th>'), '纯英文表头不应被分隔线正则吞掉');
  assert.ok(renderedTable.includes('<td>API</td>'), '文末无尾换行的表格末行应正确渲染');
  assert.ok(!renderedTable.includes('---'));

  const plainTable = context.WordMarkdown.toPlainText(mdTable);
  assert.ok(plainTable.includes('Name\tStatus'));
  assert.ok(plainTable.includes('API\tOK'));

  const codeMd = '```python\n# not a heading\n- not a list\nx = a * b * c\n```';
  const renderedCode = context.WordMarkdown.render(codeMd);
  assert.ok(!renderedCode.includes('<h1>'), '代码块内 # 不应被转成标题');
  assert.ok(!renderedCode.includes('<li>'), '代码块内 - 不应被转成列表');
  assert.ok(!renderedCode.includes('<em>'), '代码块内 * 不应被转成斜体');

  const mathMd = '总价 = 10 * 20 * 3，强调*重点*';
  const renderedMath = context.WordMarkdown.render(mathMd);
  assert.ok(renderedMath.includes('10 * 20 * 3'), '乘法算式不应被误识别为斜体');
  assert.ok(renderedMath.includes('<em>重点</em>'));

  const snakeMd = '调用 set_cell 和 foo_bar_baz，保留 _斜体_';
  const plainSnake = context.WordMarkdown.toPlainText(snakeMd);
  assert.ok(plainSnake.includes('set_cell'), 'toPlainText 不应破坏下划线标识符');
  assert.ok(plainSnake.includes('foo_bar_baz'));
  assert.ok(plainSnake.includes('斜体'));
});

test('SSE stream surfaces server error message, accepts finish_reason stop without [DONE], and handles reasoning chunks', async () => {
  await assert.rejects(
    context.WordStream.read(body('data: {"error":"请求已停止或超时"}\n\n'), 'kimi', () => {}),
    /请求已停止或超时/
  );
  assert.equal(
    await context.WordStream.read(body('data: {"choices":[{"delta":{"content":"完成"},"finish_reason":"stop"}]}\n\n'), 'gemini', () => {}),
    '完成'
  );
  const reasoningSeen = [];
  const out = await context.WordStream.read(
    body('data: {"choices":[{"delta":{"reasoning_content":"思考中"}}]}\n\ndata: {"choices":[{"delta":{"content":"答案"},"finish_reason":"stop"}]}\n\ndata: [DONE]\n\n'),
    'deepseek',
    (_full, _delta, reasoning) => { if (reasoning) reasoningSeen.push(reasoning); }
  );
  assert.equal(out, '答案');
  assert.deepEqual(reasoningSeen, ['思考中']);
});
