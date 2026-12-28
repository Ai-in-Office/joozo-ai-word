const test = require('node:test');
const assert = require('node:assert/strict');
const docChat = require('../public/doc-chat');
const { retrieve } = require('../public/document-context');

function makeWordHost(initialParagraphs, selectionText = '') {
  const list = initialParagraphs.map(text => makeParagraph(text));

  function makeParagraph(text) {
    const p = {
      text,
      insertText(next, loc = 'Replace') {
        if (loc === 'Replace') p.text = next;
        else if (loc === 'After') p.text = p.text + next;
        else if (loc === 'Before') p.text = next + p.text;
        return p;
      },
      insertParagraph(next, loc = 'After') {
        const idx = list.indexOf(p);
        const created = makeParagraph(next);
        if (loc === 'After') list.splice(idx + 1, 0, created);
        else if (loc === 'Before') list.splice(idx, 0, created);
        return created;
      },
      delete() {
        const idx = list.indexOf(p);
        if (idx !== -1) list.splice(idx, 1);
      },
      search(needle) {
        const matches = [];
        let pos = 0;
        while (needle) {
          const idx = p.text.indexOf(needle, pos);
          if (idx === -1) break;
          matches.push({
            text: needle,
            insertText(val, loc = 'Replace') {
              const cur = p.text.indexOf(needle);
              if (cur === -1) return;
              if (loc === 'Replace') p.text = p.text.slice(0, cur) + val + p.text.slice(cur + needle.length);
              else if (loc === 'After') p.text = p.text.slice(0, cur + needle.length) + val + p.text.slice(cur + needle.length);
              else if (loc === 'Before') p.text = p.text.slice(0, cur) + val + p.text.slice(cur);
            }
          });
          pos = idx + needle.length;
        }
        let loaded = false;
        return {
          load() { pending.push(() => { loaded = true; }); },
          get items() {
            if (!loaded) throw new Error("The property 'items' is not available.");
            return matches;
          }
        };
      }
    };
    return p;
  }

  const pending = [];
  const body = {
    get text() { return list.map(p => p.text).join('\n'); },
    load() {},
    insertParagraph(next, loc = 'End') {
      const created = makeParagraph(next);
      if (loc === 'Start') list.unshift(created);
      else list.push(created);
      return created;
    },
    get paragraphs() {
      let loaded = false;
      return {
        load() { pending.push(() => { loaded = true; }); },
        get items() {
          if (!loaded) throw new Error("The property 'items' is not available.");
          return list.slice();
        }
      };
    }
  };

  return {
    paragraphs: list,
    WordDocumentContext: { retrieve },
    Word: {
      run: async action => action({
        document: {
          body,
          getSelection: () => ({ text: selectionText, load() {} })
        },
        sync: async () => {
          while (pending.length) pending.shift()();
        }
      })
    }
  };
}

test('parseResponse returns pure prose when no doc-edits block exists', () => {
  const res = docChat.parseResponse('这份文档的整体结构清晰，建议重点补充**实施时间表**。');
  assert.equal(res.prose, '这份文档的整体结构清晰，建议重点补充**实施时间表**。');
  assert.deepEqual(res.edits, []);
  assert.equal(res.pendingEdits, false);
  assert.equal(res.parseError, null);
});

test('parseResponse hides streaming unclosed doc-edits block and marks pendingEdits', () => {
  const partial = '我已为你整理两处修改：\n\n```doc-edits\n{"edits":[{"op":"replace","target":"旧';
  const res = docChat.parseResponse(partial);
  assert.equal(res.prose, '我已为你整理两处修改：');
  assert.deepEqual(res.edits, []);
  assert.equal(res.pendingEdits, true);
  assert.equal(res.parseError, null);
});

test('parseResponse extracts valid structured edits and filters malformed entries', () => {
  const reply = [
    '已针对措辞和结尾进行优化：',
    '',
    '```doc-edits',
    JSON.stringify({
      edits: [
        { op: 'replace', target: '旧句子', replacement: '新句子', reason: '更简洁' },
        { op: 'delete', target: '多余废话', reason: '去除冗余' },
        { op: 'insert_after', target: '第一段', content: '补充说明', reason: '增强论据' },
        { op: 'append', content: '总结段落', reason: '补充结尾' },
        { op: 'unknown_op', target: 'x' },
        { op: 'replace', target: '' }
      ]
    }),
    '```'
  ].join('\n');
  const res = docChat.parseResponse(reply);
  assert.equal(res.prose, '已针对措辞和结尾进行优化：');
  assert.equal(res.pendingEdits, false);
  assert.equal(res.parseError, null);
  assert.equal(res.edits.length, 4);
  assert.deepEqual(res.edits.map(e => e.op), ['replace', 'delete', 'insert_after', 'append']);
});

test('parseResponse reports parseError gracefully when doc-edits JSON is broken', () => {
  const res = docChat.parseResponse('修改说明如下：\n```doc-edits\n{broken json\n```');
  assert.equal(res.prose, '修改说明如下：');
  assert.deepEqual(res.edits, []);
  assert.ok(res.parseError);
});

test('buildSystemPrompt includes document and selection context when enabled and omits when disabled', () => {
  const withDoc = docChat.buildSystemPrompt({
    includeDoc: true,
    docContext: { charCount: 20, label: '全文', text: '项目背景说明' },
    selectionText: '背景说明'
  });
  assert.ok(withDoc.includes('<document>'));
  assert.ok(withDoc.includes('项目背景说明'));
  assert.ok(withDoc.includes('<selection>'));

  const withoutDoc = docChat.buildSystemPrompt({
    includeDoc: false,
    docContext: { charCount: 20, label: '全文', text: '项目背景说明' }
  });
  assert.ok(!withoutDoc.includes('<document>'));
  assert.ok(withoutDoc.includes('纯对话模式'));
});

test('buildMessages trims conversation history to maxTurns and appends user message', () => {
  const history = [];
  for (let i = 1; i <= 20; i++) {
    history.push({ role: 'user', content: 'Q' + i });
    history.push({ role: 'assistant', content: 'A' + i });
  }
  const msgs = docChat.buildMessages(history, '最新问题', 3);
  assert.equal(msgs.length, 7);
  assert.equal(msgs[0].content, 'Q18');
  assert.equal(msgs.at(-1).content, '最新问题');
});

test('readDocumentContext reads full text for short docs and retrieves relevant chunks for long docs', async () => {
  const shortHost = makeWordHost(['第一段内容', '第二段内容'], '第一段');
  const shortCtx = await docChat.readDocumentContext(shortHost, '总结', 1000);
  assert.equal(shortCtx.complete, true);
  assert.equal(shortCtx.selectionText, '第一段');
  assert.ok(shortCtx.text.includes('第一段内容'));

  const longParas = Array.from({ length: 30 }, (_, i) => `第${i + 1}段：` + '普通描述内容。'.repeat(60));
  longParas[25] = '违约责任条款：违约金上限为人民币五十万元。';
  const longHost = makeWordHost(longParas);
  const longCtx = await docChat.readDocumentContext(longHost, '违约责任违约金上限', 3000);
  assert.equal(longCtx.complete, false);
  assert.ok(longCtx.text.includes('五十万元'));
});

test('applyEdit handles full paragraph (>255 chars), substring, multi-paragraph, insert, delete, append, prepend', async () => {
  const longPara = '这是一段超过二百五十五个字符的长段落内容，用于验证直接按段落匹配替换不会触发 Word search 长度上限。'.repeat(7);
  assert.ok(longPara.length > 255);
  const host = makeWordHost([
    '项目概述',
    longPara,
    '旧句A：甲公司负责交付。',
    '多段第一行',
    '多段第二行',
    '需要删除的废话段落'
  ]);

  // 1. Replace >255 char paragraph
  await docChat.applyEdit({ op: 'replace', target: longPara, replacement: '精简后的长段落。' }, host);
  assert.equal(host.paragraphs[1].text, '精简后的长段落。');

  // 2. Substring replace via search
  await docChat.applyEdit({ op: 'replace', target: '甲公司', replacement: '本公司' }, host);
  assert.equal(host.paragraphs[2].text, '旧句A：本公司负责交付。');

  // 3. Multi-paragraph replace
  await docChat.applyEdit({ op: 'replace', target: '多段第一行\n多段第二行', replacement: '合并后的一行' }, host);
  assert.ok(host.paragraphs.some(p => p.text === '合并后的一行'));
  assert.ok(!host.paragraphs.some(p => p.text === '多段第二行'));

  // 4. Delete paragraph
  await docChat.applyEdit({ op: 'delete', target: '需要删除的废话段落' }, host);
  assert.ok(!host.paragraphs.some(p => p.text === '需要删除的废话段落'));

  // 5. Insert after & before
  await docChat.applyEdit({ op: 'insert_after', target: '项目概述', content: '新增背景说明' }, host);
  assert.equal(host.paragraphs[1].text, '新增背景说明');
  await docChat.applyEdit({ op: 'insert_before', target: '项目概述', content: '文档导语' }, host);
  assert.equal(host.paragraphs[0].text, '文档导语');

  // 6. Append & Prepend
  await docChat.applyEdit({ op: 'append', content: '结论一\n结论二' }, host);
  assert.equal(host.paragraphs.at(-2).text, '结论一');
  assert.equal(host.paragraphs.at(-1).text, '结论二');
  await docChat.applyEdit({ op: 'prepend', content: '封面标题\n副标题' }, host);
  assert.equal(host.paragraphs[0].text, '封面标题');
  assert.equal(host.paragraphs[1].text, '副标题');
});

test('applyEdit rejects ambiguous multi-match and missing targets safely', async () => {
  const host = makeWordHost(['重复的段落', '重复的段落', '唯一内容']);
  await assert.rejects(
    docChat.applyEdit({ op: 'replace', target: '重复的段落', replacement: '新内容' }, host),
    /无法唯一定位/
  );
  await assert.rejects(
    docChat.applyEdit({ op: 'replace', target: '不存在的原文', replacement: '新内容' }, host),
    /未在当前文档中找到/
  );
});

// =========================================================================
// Agentic 2D Table Inspection, Cell Editing, Undo & Reference Navigation
// =========================================================================
function makeStrictRichHost({ paragraphs = [], tables = [], selectionText = '' } = {}) {
  const pending = [];
  const selectedTargets = [];

  function strictCollection(getter) {
    let loaded = false;
    return {
      load() { pending.push(() => { loaded = true; }); },
      get items() {
        if (!loaded) {
          throw new Error("The property 'items' is not available. Before reading the property's value, call the load method on the containing object and call \"context.sync()\" on the associated request context.");
        }
        return getter();
      }
    };
  }

  const paraList = paragraphs.map((entry, idx) => {
    const obj = typeof entry === 'string' ? { text: entry, inTable: false } : entry;
    let parentLoaded = false;
    const p = {
      id: `P${idx + 1}`,
      text: obj.text,
      style: obj.style || '',
      styleBuiltIn: obj.styleBuiltIn || 'Normal',
      parentTableOrNullObject: {
        load() { pending.push(() => { parentLoaded = true; }); },
        get isNullObject() {
          if (!parentLoaded) throw new Error("The property 'isNullObject' is not available.");
          return !obj.inTable;
        }
      },
      insertText(next, loc = 'Replace') {
        if (loc === 'Replace') p.text = next;
        else if (loc === 'After') p.text = p.text + next;
        else if (loc === 'Before') p.text = next + p.text;
        return p;
      },
      getRange() {
        return { select() { selectedTargets.push(p.id); } };
      },
      delete() {
        const i = paraList.indexOf(p);
        if (i !== -1) paraList.splice(i, 1);
      }
    };
    return p;
  });

  const tableList = tables.map((entry, tIdx) => {
    const obj = Array.isArray(entry) ? { values: entry, nested: false } : entry;
    const values = obj.values.map(r => r.slice());
    let parentLoaded = false;
    const t = {
      id: `T${tIdx + 1}`,
      get rowCount() { return values.length; },
      get values() { return values.map(r => r.slice()); },
      parentTableOrNullObject: {
        load() { pending.push(() => { parentLoaded = true; }); },
        get isNullObject() {
          if (!parentLoaded) throw new Error("The property 'isNullObject' is not available.");
          return !obj.nested;
        }
      },
      getRange() {
        return { select() { selectedTargets.push(t.id); } };
      },
      getCellOrNullObject(row, col) {
        const exists = row >= 0 && row < values.length && col >= 0 && col < values[row].length;
        let cellLoaded = false;
        let bodyLoaded = false;
        return {
          load() { pending.push(() => { cellLoaded = true; }); },
          get isNullObject() {
            if (!cellLoaded) throw new Error("The property 'isNullObject' is not available.");
            return !exists;
          },
          body: {
            load() { pending.push(() => { bodyLoaded = true; }); },
            get text() {
              if (!bodyLoaded) throw new Error("The property 'text' is not available.");
              return exists ? values[row][col] : '';
            },
            insertText(val) {
              if (exists) values[row][col] = val;
            },
            getRange() {
              return { select() { selectedTargets.push(`${t.id}:R${row}C${col}`); } };
            }
          }
        };
      },
      addRows(loc, _count, newRows) {
        if (loc === 'Start') values.unshift(...newRows.map(r => r.slice()));
        else values.push(...newRows.map(r => r.slice()));
      },
      deleteRows(rowIndex, count) {
        values.splice(rowIndex, count);
      },
      _rawValues: values
    };
    return t;
  });

  const body = {
    load() {},
    get text() {
      return paraList.map(p => p.text).join('\n') + '\n' +
        tableList.flatMap(t => t._rawValues.map(r => r.join('\t'))).join('\n');
    },
    get paragraphs() { return strictCollection(() => paraList.slice()); },
    get tables() { return strictCollection(() => tableList.slice()); },
    insertTable(_rows, _cols, loc, data) {
      const created = {
        id: `T${tableList.length + 1}`,
        _rawValues: data.map(r => r.slice()),
        get values() { return this._rawValues.map(r => r.slice()); },
        get rowCount() { return this._rawValues.length; }
      };
      if (loc === 'Start') tableList.unshift(created);
      else tableList.push(created);
      return created;
    }
  };

  return {
    paraList,
    tableList,
    selectedTargets,
    WordDocumentContext: { retrieve },
    Word: {
      run: async action => action({
        document: {
          body,
          getSelection: () => ({ text: selectionText, load() {} })
        },
        sync: async () => {
          while (pending.length) pending.shift()();
        }
      })
    }
  };
}

test('readDocumentContext extracts top-level [P#] paragraphs and 2D [T#] tables with empty cells, skipping nested tables', async () => {
  const host = makeStrictRichHost({
    paragraphs: [
      { text: '表一：分项报价表', inTable: false, styleBuiltIn: 'Heading2' },
      { text: '表格内段落应跳过', inTable: true },
      { text: '备注：含税价格。', inTable: false }
    ],
    tables: [
      {
        nested: false,
        values: [
          ['项目', '大写金额', '数字金额（元）'],
          ['合计', '', '28,000,000']
        ]
      },
      {
        nested: true,
        values: [['嵌套表格应忽略']]
      }
    ],
    selectionText: '表一：分项报价表'
  });

  const ctx = await docChat.readDocumentContext(host, '合计', 10000);
  assert.equal(ctx.complete, true);
  assert.equal(ctx.tableCount, 1);
  assert.equal(ctx.paragraphCount, 2);
  assert.ok(ctx.text.includes('[P1] 表一：分项报价表'));
  assert.ok(ctx.text.includes('[P2] 备注：含税价格。'));
  assert.ok(!ctx.text.includes('表格内段落应跳过'));
  assert.ok(ctx.text.includes('[T1] 表格 1（2 行 × 3 列）'));
  assert.ok(ctx.text.includes('C1=""'));
  assert.ok(!ctx.text.includes('嵌套表格应忽略'));
});

test('parseAgentTurn handles doc-action inspect, search, apply_edits, streaming partial block, and doc-edits', () => {
  const partial = '我会先检查表一结构。\n\n```doc-action\n{"action":"inspect_table","tableIn';
  const rPartial = docChat.parseAgentTurn(partial);
  assert.equal(rPartial.prose, '我会先检查表一结构。');
  assert.equal(rPartial.pendingBlock, true);
  assert.equal(rPartial.blockKind, 'action');

  const inspect = '先查看表一与表二。\n```doc-action\n{"action":"inspect_table","tableIndices":[1,2]}\n```';
  const rInspect = docChat.parseAgentTurn(inspect);
  assert.equal(rInspect.action, 'inspect_table');
  assert.deepEqual(rInspect.params.tableIndices, [1, 2]);
  assert.equal(rInspect.parseError, null);

  const apply = '准备填写大写合计。\n```doc-action\n{"action":"apply_edits","edits":[{"op":"set_cell","tableIndex":1,"row":1,"col":1,"value":"人民币贰佰捌拾万元整","reason":"填入大写"}]}\n```';
  const rApply = docChat.parseAgentTurn(apply);
  assert.equal(rApply.action, 'apply_edits');
  assert.equal(rApply.edits.length, 1);
  assert.equal(rApply.edits[0].op, 'set_cell');
  assert.equal(rApply.edits[0].value, '人民币贰佰捌拾万元整');
});

test('set_cell, set_cells, post-edit verification preview, and undoEdits work end-to-end (quotation scenario)', async () => {
  const host = makeStrictRichHost({
    paragraphs: ['报价说明：总价 280 万元。', '报价说明：总价 280 万元。'],
    tables: [
      [
        ['岗位', '人数', '单价', '小计'],
        ['高级开发', '2', '20,000', '1,000,000'],
        ['合计', '', '大写', '']
      ]
    ]
  });

  // 1. Fill empty cells & batch update table cells + disambiguated paragraphIndex replace
  const exec = await docChat.applyEdits([
    {
      op: 'set_cells',
      tableIndex: 1,
      cells: [
        { row: 1, col: 3, value: '2,700,000' },
        { row: 2, col: 1, value: '2,700,000' },
        { row: 2, col: 3, value: '人民币贰佰柒拾万元整' }
      ],
      reason: '按 270 万元调整报价并填入大写'
    },
    {
      op: 'replace',
      paragraphIndex: 2,
      target: '报价说明：总价 280 万元。',
      replacement: '报价说明：总价 270 万元。',
      reason: '同步更新第二处报价说明'
    }
  ], host);

  assert.equal(exec.succeeded, 2);
  assert.equal(exec.failed, 0);
  assert.equal(host.tableList[0]._rawValues[1][3], '2,700,000');
  assert.equal(host.tableList[0]._rawValues[2][3], '人民币贰佰柒拾万元整');
  assert.equal(host.paraList[0].text, '报价说明：总价 280 万元。');
  assert.equal(host.paraList[1].text, '报价说明：总价 270 万元。');
  assert.equal(exec.tablePreviews.length, 1);
  assert.equal(exec.tablePreviews[0].rows[2].cells[3].changed, true);
  assert.ok(exec.verificationOutput.includes('人民币贰佰柒拾万元整'));

  // 2. One-click undo restores every modified cell and paragraph
  const undoRes = await docChat.undoEdits(exec.undoRecords, host);
  assert.equal(undoRes.restored, 4);
  assert.equal(host.tableList[0]._rawValues[1][3], '1,000,000');
  assert.equal(host.tableList[0]._rawValues[2][1], '');
  assert.equal(host.tableList[0]._rawValues[2][3], '');
  assert.equal(host.paraList[1].text, '报价说明：总价 280 万元。');
});

test('set_cell rejects out-of-range tableIndex and merged/missing cell coordinates cleanly', async () => {
  const host = makeStrictRichHost({
    tables: [[['合计', '28,000,000']]]
  });
  await assert.rejects(
    docChat.applyEdit({ op: 'set_cell', tableIndex: 2, row: 0, col: 0, value: 'x' }, host),
    /超出范围/
  );
  await assert.rejects(
    docChat.applyEdit({ op: 'set_cell', tableIndex: 1, row: 0, col: 5, value: 'x' }, host),
    /不存在/
  );
});

test('executeAgentAction supports search_text, inspect_table, inspect_overview, add/delete rows, and insert_table', async () => {
  const host = makeStrictRichHost({
    paragraphs: ['一、项目报价汇总'],
    tables: [
      [
        ['项目', '金额'],
        ['合计', '28,000,000']
      ]
    ]
  });

  const searchRes = await docChat.executeAgentAction(
    { action: 'search_text', params: { query: '合计' } },
    host
  );
  assert.ok(searchRes.toolOutput.includes('[T1 R1,C0]'));
  assert.ok(searchRes.toolOutput.includes('28,000,000'));
  assert.equal(searchRes.tablePreviews.length, 1);

  const overview = await docChat.executeAgentAction({ action: 'inspect_overview', params: {} }, host);
  assert.ok(overview.toolOutput.includes('1 个顶层表格'));

  await docChat.applyEdit({ op: 'add_table_rows', tableIndex: 1, position: 'end', rows: [['税率', '6%']] }, host);
  assert.equal(host.tableList[0]._rawValues.length, 3);
  await docChat.applyEdit({ op: 'delete_table_rows', tableIndex: 1, rowIndex: 2, count: 1 }, host);
  assert.equal(host.tableList[0]._rawValues.length, 2);

  await docChat.applyEdit({ op: 'insert_table', position: 'end', rows: [['列A', '列B'], ['1', '2']] }, host);
  assert.equal(host.tableList.length, 2);
});

test('renderWithRefs creates clickable pills safely and navigateToRef selects target table cell or paragraph', async () => {
  const rendered = docChat.renderWithRefs('<p>请核对 [[ref:T1:R1C1|含税价格]] 与 [[ref:P1|项目报价汇总]]。</p>');
  assert.ok(rendered.includes('class="doc-ref-pill"'));
  assert.ok(rendered.includes('data-doc-ref="T1:R1C1"'));
  assert.ok(rendered.includes('含税价格'));

  // XSS characters inside ref are never matched/injected as raw tags
  const xss = docChat.renderWithRefs('<p>[[ref:T1&quot; onclick=&quot;alert(1)|&lt;img src=x&gt;]]</p>');
  assert.ok(!xss.includes('onclick="alert'));

  const host = makeStrictRichHost({
    paragraphs: ['第一段', '第二段'],
    tables: [[['A', 'B'], ['合计', '28,000,000']]]
  });
  await docChat.navigateToRef('T1:R1C1', host);
  await docChat.navigateToRef('T1', host);
  await docChat.navigateToRef('P2', host);
  assert.deepEqual(host.selectedTargets, ['T1:R1C1', 'T1', 'P2']);
});

test('applyEdits batches multiple edits into a single Word.run and supports extended undoEdits', async () => {
  const host = makeStrictRichHost({
    paragraphs: ['第一段原文', '第二段待删', '第三段末尾'],
    tables: [[['项', '值'], ['A', '100']]]
  });
  let runCount = 0;
  const origRun = host.Word.run;
  host.Word.run = async fn => { runCount++; return origRun(fn); };
  // Give mock paragraphs insertParagraph and body insertParagraph for delete/append undo
  host.paraList.forEach(p => {
    p.insertParagraph = (text, loc) => {
      const idx = host.paraList.indexOf(p);
      const created = {
        text,
        parentTableOrNullObject: { load() {}, isNullObject: true },
        insertText(next) { created.text = next; return created; },
        delete() { const i = host.paraList.indexOf(created); if (i !== -1) host.paraList.splice(i, 1); }
      };
      host.paraList.splice(loc === 'Before' ? idx : idx + 1, 0, created);
      return created;
    };
  });
  await host.Word.run(ctx => {
    ctx.document.body.insertParagraph = (text, loc) => {
      const created = {
        text,
        parentTableOrNullObject: { load() {}, isNullObject: true },
        insertText(next) { created.text = next; return created; },
        delete() { const i = host.paraList.indexOf(created); if (i !== -1) host.paraList.splice(i, 1); }
      };
      if (loc === 'Start') host.paraList.unshift(created);
      else host.paraList.push(created);
      return created;
    };
  });
  runCount = 0;

  const exec = await docChat.applyEdits([
    { op: 'set_cell', tableIndex: 1, row: 1, col: 1, value: '200' },
    { op: 'add_table_rows', tableIndex: 1, position: 'end', rows: [['B', '300']] },
    { op: 'delete', target: '第二段待删' },
    { op: 'append', content: '新增总结段落' }
  ], host);

  assert.equal(exec.succeeded, 4);
  assert.equal(exec.failed, 0);
  // 1 Word.run for all 4 edits + 1 Word.run for post-edit table snapshot verification
  assert.equal(runCount, 2);
  assert.equal(host.tableList[0]._rawValues.length, 3);
  assert.equal(host.paraList.map(p => p.text).join('|'), '第一段原文|第三段末尾|新增总结段落');

  const undoRes = await docChat.undoEdits(exec.undoRecords, host);
  assert.equal(undoRes.restored, 4);
  assert.equal(host.tableList[0]._rawValues.length, 2);
  assert.equal(host.tableList[0]._rawValues[1][1], '100');
  assert.equal(host.paraList.map(p => p.text).join('|'), '第一段原文|第二段待删|第三段末尾');
});

test('applyEdit handles >255-char substring replacement when paragraphIndex is specified', async () => {
  const longNeedle = '这是一段超过二百五十五字的定向子串目标，用于验证指定段落编号时超长子串替换也能准确命中目标段落。'.repeat(7);
  assert.ok(longNeedle.length > 255);
  const host = makeStrictRichHost({
    paragraphs: [`前缀A：${longNeedle}：后缀`, `前缀B：${longNeedle}：后缀`]
  });
  const res = await docChat.applyEdit({
    op: 'replace',
    paragraphIndex: 2,
    target: longNeedle,
    replacement: '精简片段'
  }, host);
  assert.equal(res.undoRecords.length, 1);
  assert.ok(host.paraList[0].text.includes(longNeedle));
  assert.equal(host.paraList[1].text, '前缀B：精简片段：后缀');
});
