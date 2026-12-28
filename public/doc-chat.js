/**
 * Joozo Ai - 文档多轮对话、检查与直接修改引擎（类 ChatGPT in Word Agent）
 * 支持：
 * 1. 结构化读取当前文档正文段落 ([P#]) 与二维表格 ([T#] R#,C# 含空单元格)
 * 2. 多步对话式工具循环（检查结构 / 查看表格 / 搜索定位 / 直接执行修改 / 自动复核）
 * 3. 段落与表格单元格级修改、本轮一键撤销 (undoEdits)、点击定位引用 ([[ref:...]])
 */
(function (global) {
  'use strict';

  const VALID_OPS = new Set([
    'replace',
    'delete',
    'insert_after',
    'insert_before',
    'append',
    'prepend',
    'set_cell',
    'set_cells',
    'add_table_rows',
    'delete_table_rows',
    'insert_table'
  ]);
  const READ_ACTIONS = new Set([
    'inspect_overview',
    'inspect_table',
    'inspect_paragraphs',
    'search_text'
  ]);
  const MAX_EDITS = 30;
  const MAX_CELLS_PER_EDIT = 200;
  const MAX_ROWS_PER_EDIT = 50;
  const DEFAULT_MAX_TURNS = 12;
  const DEFAULT_DOC_BUDGET = 24000;
  const MAX_TOOL_OUTPUT_CHARS = 22000;

  const OP_LABELS = {
    replace: '替换',
    delete: '删除',
    insert_after: '后方插入',
    insert_before: '前方插入',
    append: '文末追加',
    prepend: '文首插入',
    set_cell: '填写单元格',
    set_cells: '批量改表',
    add_table_rows: '新增表行',
    delete_table_rows: '删除表行',
    insert_table: '插入表格'
  };

  function escapeCellText(val) {
    return String(val == null ? '' : val).replace(/\r\n|\r|\n/g, '↵').replace(/"/g, '\\"');
  }

  function formatCellValue(val) {
    return String(val == null ? '' : val).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  function formatTableSnapshot(tableInfo, options = {}) {
    const startRow = Math.max(0, Number.isInteger(options.startRow) ? options.startRow : 0);
    const maxRows = Math.max(5, Number.isInteger(options.maxRows) ? options.maxRows : 60);
    const endRowOpt = Number.isInteger(options.endRow) ? options.endRow : null;
    const values = Array.isArray(tableInfo.values) ? tableInfo.values : [];
    const totalRows = values.length || tableInfo.rowCount || 0;
    const totalCols = values.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0);

    const lines = [`[T${tableInfo.index}] 表格 ${tableInfo.index}（${totalRows} 行 × ${totalCols} 列）`];
    if (!values.length) {
      lines.push('  （空表格或当前环境不支持读取单元格内容）');
      return lines.join('\n');
    }

    const sliceEnd = endRowOpt !== null ? Math.min(totalRows, Math.max(startRow, endRowOpt)) : totalRows;
    const span = sliceEnd - startRow;

    function formatRow(r) {
      const row = Array.isArray(values[r]) ? values[r] : [];
      const cells = row.map((cell, c) => `C${c}="${escapeCellText(formatCellValue(cell))}"`);
      return `  R${r}: ${cells.join(' | ')}`;
    }

    if (span <= maxRows) {
      for (let r = startRow; r < sliceEnd; r++) lines.push(formatRow(r));
    } else {
      const headCount = Math.min(40, Math.max(5, maxRows - 12));
      const tailCount = Math.min(10, Math.max(2, maxRows - headCount));
      for (let r = startRow; r < startRow + headCount; r++) lines.push(formatRow(r));
      const omitted = sliceEnd - (startRow + headCount) - tailCount;
      if (omitted > 0) {
        lines.push(`  ...（中间省略 ${omitted} 行，可用 inspect_table 查看完整行范围）...`);
      }
      for (let r = Math.max(startRow + headCount, sliceEnd - tailCount); r < sliceEnd; r++) {
        lines.push(formatRow(r));
      }
    }
    return lines.join('\n');
  }

  function buildTablePreview(tableInfo, changedSet = null) {
    const values = Array.isArray(tableInfo.values) ? tableInfo.values : [];
    const totalRows = values.length || tableInfo.rowCount || 0;
    const totalCols = values.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0);
    const maxPreviewRows = 8;
    const maxPreviewCols = 6;
    const rows = [];
    const rowIndices = [];

    if (totalRows <= maxPreviewRows) {
      for (let r = 0; r < totalRows; r++) rowIndices.push(r);
    } else {
      for (let r = 0; r < 5; r++) rowIndices.push(r);
      rowIndices.push(-1); // ellipsis row
      for (let r = totalRows - 2; r < totalRows; r++) rowIndices.push(r);
    }

    for (const r of rowIndices) {
      if (r === -1) {
        rows.push({ ellipsis: true, cells: [] });
        continue;
      }
      const rawRow = Array.isArray(values[r]) ? values[r] : [];
      const cols = Math.min(maxPreviewCols, Math.max(rawRow.length, 1));
      const cells = [];
      for (let c = 0; c < cols; c++) {
        const text = formatCellValue(rawRow[c]);
        cells.push({
          row: r,
          col: c,
          text: text.length > 24 ? text.slice(0, 23) + '…' : text,
          changed: !!(changedSet && changedSet.has(`${r},${c}`))
        });
      }
      rows.push({ ellipsis: false, rowIndex: r, cells, truncatedCols: rawRow.length > maxPreviewCols });
    }

    return {
      tableIndex: tableInfo.index,
      totalRows,
      totalCols,
      rows
    };
  }

  function buildSystemPrompt({ docContext, selectionText, includeDoc = true, autoApply = true, customSystemPrompt = '' } = {}) {
    const parts = [
      '你是集成在 Microsoft Word 中的智能文档助手（类 ChatGPT in Word 对话模式）。用户会直接向你提问、让你全面检查文档，或让你直接修改文档正文与表格内容。'
    ];

    if (customSystemPrompt && String(customSystemPrompt).trim()) {
      parts.push('用户偏好设定：' + String(customSystemPrompt).trim());
    }

    const editModeGuide = autoApply
      ? (
        '2. 【直接修改与复核循环（当前已开启直接改稿）】：\n' +
        '   - 当用户要求修改、填写、替换、删减、补充正文或调整表格/报价时，若需要查看未展开的表格或段落，先用 ```doc-action 读取；确认位置后，输出简短计划说明，并在末尾附上唯一一个 ```doc-action JSON 代码块执行修改：\n' +
        '     ```doc-action\n' +
        '     {"action":"apply_edits","edits":[...]}\n' +
        '     ```\n' +
        '   - 系统会立即在 Word 中执行修改，并把修改后的最新表格/段落快照返回给你。拿到返回结果后，请务必核对金额合计、大小写一致性和前后逻辑，再向用户输出简洁的最终完成说明与提醒；确认无误后不要再输出 ```doc-action 代码块。'
      )
      : (
        '2. 【手动确认模式（当前未开启直接改稿）】：\n' +
        '   - 如需进一步查表或检索文档，仍可先输出只读 ```doc-action（inspect_overview / inspect_table / inspect_paragraphs / search_text）。\n' +
        '   - 当要向用户提交修改方案时，先用 1–3 句说明调整思路，然后在末尾附上唯一一个 ```doc-edits JSON 代码块（格式：{"edits":[...]}），由用户确认后点击应用。'
      );

    parts.push(
      '工作规则：\n' +
      '1. 【问答与检查】：\n' +
      '   - 如果用户只是提问、分析、总结或检查文档，直接用清晰简洁的中文 Markdown 回答，不要输出修改指令。\n' +
      '   - 每次修改或检查文档时，主动做好一致性核对：如人民币大写与阿拉伯数字是否一致（例如 280 万元 vs 28,000,000 元）、单价×数量×人月是否等于小计、分项合计是否等于总计、多个表格之间的总价是否一致、前后称谓/日期/条款是否矛盾。如发现用户未要求改动的相邻冲突项，保持不擅自乱改，并在回复中明确提醒用户！\n' +
      editModeGuide + '\n' +
      '3. 【可用的只读检查 action（放在 ```doc-action 中）】：\n' +
      '   - {"action":"inspect_overview"}：查看文档标题大纲、段落数与全部表格概览\n' +
      '   - {"action":"inspect_table","tableIndices":[1,2],"startRow":0,"endRow":200}：查看指定表格（tableIndex 从 1 开始）的完整二维单元格（R0,C0 起）\n' +
      '   - {"action":"inspect_paragraphs","start":1,"end":50}：查看指定编号范围的正文段落（从 1 开始）\n' +
      '   - {"action":"search_text","query":"合计"}：在正文与全部表格中搜索关键词并返回整行/整段上下文\n' +
      '4. 【edits 支持的操作类型（用于 apply_edits 或 doc-edits）】：\n' +
      '   - 表格单元格填写/修改（优先用于一切表格操作，特别是空单元格！tableIndex 从 1 开始对应 [T1]，row/col 从 0 开始对应 R#/C#）：\n' +
      '     * {"op":"set_cell","tableIndex":1,"row":9,"col":1,"value":"人民币贰佰捌拾万元整","reason":"填入大写合计"}\n' +
      '     * {"op":"set_cells","tableIndex":1,"cells":[{"row":1,"col":4,"value":"25,000.00"}],"reason":"批量更新表一报价"}\n' +
      '     * {"op":"add_table_rows","tableIndex":1,"position":"end","rows":[["1","项目","100"]],"reason":"新增行"}\n' +
      '     * {"op":"delete_table_rows","tableIndex":1,"rowIndex":3,"count":1,"reason":"删除多余行"}\n' +
      '     * {"op":"insert_table","position":"end","rows":[["列1","列2"],["值1","值2"]],"reason":"插入汇总表"}\n' +
      '   - 正文段落修改（target 必须逐字复制自文档原文；遇到重复段落可附带 1-based 的 paragraphIndex 消歧）：\n' +
      '     * {"op":"replace","target":"原文片段","replacement":"修改后文字","paragraphIndex":3,"reason":"修改说明"}\n' +
      '     * {"op":"delete","target":"原文片段","paragraphIndex":3,"reason":"删除原因"}\n' +
      '     * {"op":"insert_after","target":"定位原文","content":"插入内容","reason":"补充说明"}\n' +
      '     * {"op":"insert_before","target":"定位原文","content":"插入内容","reason":"补充说明"}\n' +
      '     * {"op":"append","content":"文末追加内容","reason":"补充总结"}\n' +
      '     * {"op":"prepend","content":"文首插入内容","reason":"添加导语"}\n' +
      '5. 【可点击文档位置引用】：\n' +
      '   - 提及具体问题位置、金额或表格时，可用 [[ref:T1:R9C2|含税价格]]、[[ref:T1|表一]] 或 [[ref:P5|付款条款]] 标记，前端会渲染成可点击跳转 Word 对应位置的小标签。\n' +
      '6. 【严格约束】：\n' +
      '   - 不要捏造文档中不存在的事实或专有名词；单次最多 30 条 edit；每轮回复最多包含 1 个 ```doc-action 或 ```doc-edits 代码块。\n' +
      '   - 如果未关联文档或文档为空且用户要求改文档，请先提醒用户开启「关联当前文档」或在 Word 中打开文档。'
    );

    if (includeDoc && docContext) {
      const tablePart = docContext.tableCount ? `，含 ${docContext.tableCount} 个表格` : '';
      const status = docContext.charCount
        ? `当前文档共 ${docContext.charCount} 字${tablePart}（${docContext.label || '全文'}）`
        : '当前文档为空';
      parts.push(`【当前 Word 文档上下文】${status}`);
      if (docContext.text) {
        parts.push('<document>\n' + docContext.text + '\n</document>');
      }
      if (selectionText && String(selectionText).trim()) {
        parts.push('【用户当前在 Word 中选中的文字】\n<selection>\n' + String(selectionText).trim().slice(0, 4000) + '\n</selection>');
      }
    } else if (!includeDoc) {
      parts.push('【当前模式】未关联 Word 文档内容（纯对话模式）。');
    }

    return parts.join('\n\n');
  }

  function parsePositiveInt(v) {
    const n = Number(v);
    return Number.isInteger(n) && n >= 1 ? n : null;
  }

  function parseNonNegInt(v) {
    const n = Number(v);
    return Number.isInteger(n) && n >= 0 ? n : null;
  }

  function normalizeRowsMatrix(rawRows) {
    if (!Array.isArray(rawRows) || !rawRows.length) return null;
    const rows = [];
    for (const row of rawRows.slice(0, MAX_ROWS_PER_EDIT)) {
      if (!Array.isArray(row) || !row.length) return null;
      rows.push(row.map(cell => String(cell == null ? '' : cell)));
    }
    return rows.length ? rows : null;
  }

  function normalizeEdit(raw) {
    if (!raw || typeof raw !== 'object') return null;
    const op = typeof raw.op === 'string' ? raw.op.trim().toLowerCase() : '';
    if (!VALID_OPS.has(op)) return null;

    const target = typeof raw.target === 'string' ? raw.target.trim() : '';
    const replacement = typeof raw.replacement === 'string' ? raw.replacement : '';
    const content = typeof raw.content === 'string'
      ? raw.content
      : (typeof raw.replacement === 'string' ? raw.replacement : '');
    const reason = typeof raw.reason === 'string' ? raw.reason.trim() : '';
    const paragraphIndex = parsePositiveInt(raw.paragraphIndex);

    if (op === 'replace') {
      if (!target || typeof raw.replacement !== 'string') return null;
      const out = { op, target, replacement, reason };
      if (paragraphIndex) out.paragraphIndex = paragraphIndex;
      return out;
    }
    if (op === 'delete') {
      if (!target) return null;
      const out = { op, target, reason };
      if (paragraphIndex) out.paragraphIndex = paragraphIndex;
      return out;
    }
    if (op === 'insert_after' || op === 'insert_before') {
      if (!target || !content.trim()) return null;
      const out = { op, target, content, reason };
      if (paragraphIndex) out.paragraphIndex = paragraphIndex;
      return out;
    }
    if (op === 'append' || op === 'prepend') {
      if (!content.trim()) return null;
      return { op, content, reason };
    }
    if (op === 'set_cell') {
      const tableIndex = parsePositiveInt(raw.tableIndex);
      const row = parseNonNegInt(raw.row);
      const col = parseNonNegInt(raw.col);
      if (!tableIndex || row === null || col === null) return null;
      const value = raw.value !== undefined
        ? String(raw.value)
        : (raw.replacement !== undefined ? String(raw.replacement) : (raw.content !== undefined ? String(raw.content) : null));
      if (value === null) return null;
      return { op, tableIndex, row, col, value, reason };
    }
    if (op === 'set_cells') {
      const tableIndex = parsePositiveInt(raw.tableIndex);
      if (!tableIndex || !Array.isArray(raw.cells) || !raw.cells.length) return null;
      const cells = [];
      for (const item of raw.cells) {
        if (!item || typeof item !== 'object') continue;
        const row = parseNonNegInt(item.row);
        const col = parseNonNegInt(item.col);
        if (row === null || col === null) continue;
        const value = item.value !== undefined
          ? String(item.value)
          : (item.replacement !== undefined ? String(item.replacement) : (item.content !== undefined ? String(item.content) : null));
        if (value === null) continue;
        cells.push({ row, col, value });
        if (cells.length >= MAX_CELLS_PER_EDIT) break;
      }
      if (!cells.length) return null;
      return { op, tableIndex, cells, reason };
    }
    if (op === 'add_table_rows') {
      const tableIndex = parsePositiveInt(raw.tableIndex);
      const rows = normalizeRowsMatrix(raw.rows);
      if (!tableIndex || !rows) return null;
      const position = raw.position === 'start' ? 'start' : 'end';
      return { op, tableIndex, position, rows, reason };
    }
    if (op === 'delete_table_rows') {
      const tableIndex = parsePositiveInt(raw.tableIndex);
      const rowIndex = parseNonNegInt(raw.rowIndex);
      const count = parsePositiveInt(raw.count ?? 1);
      if (!tableIndex || rowIndex === null || !count) return null;
      return { op, tableIndex, rowIndex, count, reason };
    }
    if (op === 'insert_table') {
      const rows = normalizeRowsMatrix(raw.rows);
      if (!rows) return null;
      const position = ['start', 'end', 'after'].includes(raw.position) ? raw.position : 'end';
      if (position === 'after' && !target) return null;
      const out = { op, position, rows, reason };
      if (target) out.target = target;
      return out;
    }
    return null;
  }

  function normalizeEditList(list) {
    const edits = [];
    if (!Array.isArray(list)) return edits;
    for (const item of list) {
      const normalized = normalizeEdit(item);
      if (normalized) edits.push(normalized);
      if (edits.length >= MAX_EDITS) break;
    }
    return edits;
  }

  function parseAgentTurn(rawText) {
    const text = String(rawText || '');
    const openMatch = /```(doc-action|doc-edits)[ \t]*\r?\n?/i.exec(text);
    if (!openMatch) {
      return {
        prose: text.trim(),
        hasBlock: false,
        pendingBlock: false,
        blockKind: null,
        action: null,
        params: null,
        edits: [],
        parseError: null
      };
    }

    const kind = openMatch[1].toLowerCase() === 'doc-action' ? 'action' : 'edits';
    const before = text.slice(0, openMatch.index);
    const afterOpen = text.slice(openMatch.index + openMatch[0].length);
    const closeMatch = /\r?\n?```/.exec(afterOpen);

    if (!closeMatch) {
      return {
        prose: before.trim(),
        hasBlock: true,
        pendingBlock: true,
        blockKind: kind,
        action: null,
        params: null,
        edits: [],
        parseError: null
      };
    }

    const jsonText = afterOpen.slice(0, closeMatch.index).trim();
    const afterClose = afterOpen.slice(closeMatch.index + closeMatch[0].length);
    const prose = [before.trim(), afterClose.trim()].filter(Boolean).join('\n\n');

    if (!jsonText) {
      return {
        prose,
        hasBlock: false,
        pendingBlock: false,
        blockKind: kind,
        action: null,
        params: null,
        edits: [],
        parseError: null
      };
    }

    let parsed;
    try {
      parsed = JSON.parse(jsonText);
    } catch (_) {
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: kind,
        action: null,
        params: null,
        edits: [],
        parseError: '修改方案 JSON 解析失败，可要求 AI 重新生成'
      };
    }

    if (kind === 'edits') {
      const list = Array.isArray(parsed) ? parsed : (Array.isArray(parsed && parsed.edits) ? parsed.edits : null);
      if (!list) {
        return {
          prose,
          hasBlock: true,
          pendingBlock: false,
          blockKind: 'edits',
          action: null,
          params: null,
          edits: [],
          parseError: '修改方案缺少 edits 列表'
        };
      }
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: 'edits',
        action: 'apply_edits',
        params: { edits: normalizeEditList(list) },
        edits: normalizeEditList(list),
        parseError: null
      };
    }

    // kind === 'action'
    if (Array.isArray(parsed)) {
      const edits = normalizeEditList(parsed);
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: 'action',
        action: 'apply_edits',
        params: { edits },
        edits,
        parseError: null
      };
    }

    if (!parsed || typeof parsed !== 'object') {
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: 'action',
        action: null,
        params: null,
        edits: [],
        parseError: '文档操作指令格式无效'
      };
    }

    const rawAction = typeof parsed.action === 'string' ? parsed.action.trim().toLowerCase() : '';
    if (READ_ACTIONS.has(rawAction)) {
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: 'action',
        action: rawAction,
        params: parsed,
        edits: [],
        parseError: null
      };
    }

    if (rawAction === 'apply_edits' || (!rawAction && Array.isArray(parsed.edits))) {
      const edits = normalizeEditList(parsed.edits);
      if (!Array.isArray(parsed.edits)) {
        return {
          prose,
          hasBlock: true,
          pendingBlock: false,
          blockKind: 'action',
          action: null,
          params: null,
          edits: [],
          parseError: '修改方案缺少 edits 列表'
        };
      }
      return {
        prose,
        hasBlock: true,
        pendingBlock: false,
        blockKind: 'action',
        action: 'apply_edits',
        params: { ...parsed, edits },
        edits,
        parseError: null
      };
    }

    return {
      prose,
      hasBlock: true,
      pendingBlock: false,
      blockKind: 'action',
      action: null,
      params: parsed,
      edits: [],
      parseError: `不支持的文档操作：${rawAction || '未知'}`
    };
  }

  function parseResponse(rawText) {
    const turn = parseAgentTurn(rawText);
    return {
      prose: turn.prose,
      edits: turn.edits,
      pendingEdits: turn.pendingBlock,
      parseError: turn.parseError
    };
  }

  function buildMessages(history, userText, maxTurns = DEFAULT_MAX_TURNS) {
    const cleanHistory = Array.isArray(history)
      ? history
          .filter(m => m && (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string' && m.content.trim())
          .map(m => ({ role: m.role, content: m.content.trim() }))
      : [];
    const maxHistoryMessages = Math.max(0, maxTurns * 2);
    const trimmed = maxHistoryMessages > 0 ? cleanHistory.slice(-maxHistoryMessages) : [];
    const nextUser = String(userText || '').trim();
    if (nextUser) trimmed.push({ role: 'user', content: nextUser });
    return trimmed;
  }

  async function loadStructuredDocument(host) {
    if (!host || !host.Word || typeof host.Word.run !== 'function') {
      return {
        bodyText: '',
        selectionText: '',
        topParagraphs: [],
        topTables: []
      };
    }

    let bodyText = '';
    let selectionText = '';
    const topParagraphs = [];
    const topTables = [];

    await host.Word.run(async ctx => {
      const body = ctx.document.body;
      const selection = ctx.document.getSelection();
      body.load('text');
      selection.load('text');

      const paragraphs = body.paragraphs || null;
      if (paragraphs && typeof paragraphs.load === 'function') {
        paragraphs.load('items/text,items/style,items/styleBuiltIn');
      }
      const tables = body.tables || null;
      if (tables && typeof tables.load === 'function') {
        tables.load('items/rowCount,items/values');
      }
      await ctx.sync();

      bodyText = String(body.text || '');
      selectionText = String(selection.text || '').trim();

      const pItems = paragraphs ? (paragraphs.items || []) : [];
      const tItems = tables ? (tables.items || []) : [];

      let needsParentSync = false;
      const pParents = pItems.map(p => {
        const pt = p && p.parentTableOrNullObject;
        if (pt && typeof pt.load === 'function') {
          pt.load('isNullObject');
          needsParentSync = true;
          return pt;
        }
        return pt || null;
      });
      const tParents = tItems.map(t => {
        const pt = t && t.parentTableOrNullObject;
        if (pt && typeof pt.load === 'function') {
          pt.load('isNullObject');
          needsParentSync = true;
          return pt;
        }
        return pt || null;
      });
      if (needsParentSync) await ctx.sync();

      let pIndex = 0;
      for (let i = 0; i < pItems.length; i++) {
        const pt = pParents[i];
        if (pt && pt.isNullObject === false) continue;
        pIndex++;
        topParagraphs.push({
          index: pIndex,
          text: String(pItems[i].text || ''),
          style: String(pItems[i].style || ''),
          styleBuiltIn: String(pItems[i].styleBuiltIn || '')
        });
      }

      let tIndex = 0;
      for (let i = 0; i < tItems.length; i++) {
        const pt = tParents[i];
        if (pt && pt.isNullObject === false) continue;
        tIndex++;
        const rawValues = Array.isArray(tItems[i].values) ? tItems[i].values : [];
        const values = rawValues.map(row => (Array.isArray(row) ? row.map(cell => formatCellValue(cell)) : []));
        topTables.push({
          index: tIndex,
          rowCount: typeof tItems[i].rowCount === 'number' ? tItems[i].rowCount : values.length,
          values
        });
      }
    });

    return { bodyText, selectionText, topParagraphs, topTables };
  }

  function formatTablesSummary(topTables) {
    return topTables.map(t => {
      const rows = t.values || [];
      const rowCount = rows.length || t.rowCount || 0;
      const colCount = rows.reduce((m, r) => Math.max(m, r.length), 0);
      const firstRow = rows[0] ? rows[0].map(c => c.slice(0, 16)).join(' | ') : '';
      const lastRow = rows.length > 1 ? rows[rows.length - 1].map(c => c.slice(0, 16)).join(' | ') : '';
      return `[T${t.index}] ${rowCount}行×${colCount}列` +
        (firstRow ? ` · 表头: ${firstRow}` : '') +
        (lastRow ? ` · 末行: ${lastRow}` : '');
    }).join('\n');
  }

  async function readDocumentContext(host, question, budget = DEFAULT_DOC_BUDGET) {
    if (!host || !host.Word || typeof host.Word.run !== 'function') {
      return {
        bodyText: '',
        charCount: 0,
        selectionText: '',
        text: '',
        label: '未连接 Word',
        complete: true,
        tableCount: 0,
        paragraphCount: 0,
        tablesSummary: ''
      };
    }

    const doc = await loadStructuredDocument(host);
    const nonEmptyParas = doc.topParagraphs.filter(p => p.text.trim().length > 0);
    const hasTables = doc.topTables.length > 0;
    const trimmedBody = doc.bodyText.trim();
    const tablesSummary = hasTables ? formatTablesSummary(doc.topTables) : '';

    const paraLines = nonEmptyParas.map(p => `[P${p.index}] ${p.text.trim()}`);
    const tableBlocks = doc.topTables.map(t => formatTableSnapshot(t, { maxRows: 60 }));

    let fullStructured = '';
    if (paraLines.length && tableBlocks.length) {
      fullStructured = '【正文段落】\n' + paraLines.join('\n') + '\n\n【文档表格】\n' + tableBlocks.join('\n\n');
    } else if (tableBlocks.length) {
      fullStructured = '【文档表格】\n' + tableBlocks.join('\n\n');
    } else if (paraLines.length) {
      fullStructured = paraLines.join('\n');
    } else {
      fullStructured = trimmedBody;
    }

    const charCount = trimmedBody.length || fullStructured.length;
    if (!charCount) {
      return {
        bodyText: '',
        charCount: 0,
        selectionText: doc.selectionText,
        text: '',
        label: '空白文档',
        complete: true,
        tableCount: 0,
        paragraphCount: 0,
        tablesSummary: ''
      };
    }

    if (fullStructured.length <= budget) {
      return {
        bodyText: doc.bodyText,
        charCount,
        selectionText: doc.selectionText,
        text: fullStructured,
        label: hasTables ? `全文（含 ${doc.topTables.length} 个表格）` : '全文',
        complete: true,
        tableCount: doc.topTables.length,
        paragraphCount: nonEmptyParas.length,
        tablesSummary
      };
    }

    // 超长文档：优先保留全部表格索引摘要，并按问题关键词检索正文段落与相关表格
    const retriever = (host.WordDocumentContext && typeof host.WordDocumentContext.retrieve === 'function')
      ? host.WordDocumentContext.retrieve
      : (global.WordDocumentContext && typeof global.WordDocumentContext.retrieve === 'function'
          ? global.WordDocumentContext.retrieve
          : null);

    const sections = [];
    let used = 0;

    if (tablesSummary) {
      const header = '【表格索引（可用 inspect_table 查看完整行）】\n' + tablesSummary;
      sections.push(header);
      used += header.length + 4;
    }

    const remainingBudget = Math.max(2000, budget - used);
    if (retriever) {
      const sourceText = paraLines.length ? paraLines.join('\n') : trimmedBody;
      const retrieved = retriever(sourceText, String(question || ''), Math.floor(remainingBudget * 0.65));
      if (retrieved.text) {
        sections.push('【按问题检索的正文片段】\n' + retrieved.text);
        used += retrieved.text.length + 24;
      }
      // 尽量附带前若干个表格的预览行
      for (const t of doc.topTables) {
        const snap = formatTableSnapshot(t, { maxRows: 20 });
        if (used + snap.length + 10 > budget) continue;
        sections.push(snap);
        used += snap.length + 10;
      }
      return {
        bodyText: doc.bodyText,
        charCount,
        selectionText: doc.selectionText,
        text: sections.join('\n\n'),
        label: retrieved.label + (hasTables ? ` + ${doc.topTables.length} 表格索引` : ''),
        complete: false,
        tableCount: doc.topTables.length,
        paragraphCount: nonEmptyParas.length,
        tablesSummary
      };
    }

    return {
      bodyText: doc.bodyText,
      charCount,
      selectionText: doc.selectionText,
      text: fullStructured.slice(0, budget),
      label: `前 ${budget} 字`,
      complete: false,
      tableCount: doc.topTables.length,
      paragraphCount: nonEmptyParas.length,
      tablesSummary
    };
  }

  function splitParagraphs(text) {
    return String(text || '')
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .split('\n')
      .map(line => line.trimEnd())
      .filter(line => line.trim().length > 0);
  }

  function formatForInsert(text, mode, markdownHelper) {
    if (mode === 'rich' && markdownHelper && typeof markdownHelper.toWordHtml === 'function') {
      return { isRich: true, value: markdownHelper.toWordHtml(text) };
    }
    const plain = (markdownHelper && typeof markdownHelper.toPlainText === 'function')
      ? markdownHelper.toPlainText(text)
      : String(text || '');
    return { isRich: false, value: plain };
  }

  function insertParagraphList(anchorObj, lines, location) {
    if (!lines.length) return;
    if (location === 'After') {
      let current = anchorObj;
      for (const line of lines) {
        current = current.insertParagraph(line, 'After');
      }
      return;
    }
    if (location === 'Before') {
      for (const line of lines) {
        anchorObj.insertParagraph(line, 'Before');
      }
      return;
    }
    if (location === 'Start') {
      for (let i = lines.length - 1; i >= 0; i--) {
        anchorObj.insertParagraph(lines[i], 'Start');
      }
      return;
    }
    for (const line of lines) {
      anchorObj.insertParagraph(line, 'End');
    }
  }

  function countSubstringOccurrences(haystack, needle) {
    if (!needle) return 0;
    let count = 0;
    let pos = 0;
    while (true) {
      const idx = haystack.indexOf(needle, pos);
      if (idx === -1) break;
      count++;
      pos = idx + needle.length;
    }
    return count;
  }

  async function loadTopLevelTablesInCtx(ctx) {
    const tables = ctx.document.body.tables;
    if (!tables || typeof tables.load !== 'function') return [];
    tables.load('items/rowCount,items/values');
    await ctx.sync();
    const items = tables.items || [];
    let needsSync = false;
    const parents = items.map(t => {
      const pt = t && t.parentTableOrNullObject;
      if (pt && typeof pt.load === 'function') {
        pt.load('isNullObject');
        needsSync = true;
        return pt;
      }
      return pt || null;
    });
    if (needsSync) await ctx.sync();
    const top = [];
    for (let i = 0; i < items.length; i++) {
      if (parents[i] && parents[i].isNullObject === false) continue;
      top.push(items[i]);
    }
    return top;
  }

  async function loadTopLevelParagraphsInCtx(ctx) {
    const paragraphs = ctx.document.body.paragraphs;
    paragraphs.load('items/text');
    await ctx.sync();
    const items = paragraphs.items || [];
    let needsSync = false;
    const parents = items.map(p => {
      const pt = p && p.parentTableOrNullObject;
      if (pt && typeof pt.load === 'function') {
        pt.load('isNullObject');
        needsSync = true;
        return pt;
      }
      return pt || null;
    });
    if (needsSync) await ctx.sync();
    const top = [];
    for (let i = 0; i < items.length; i++) {
      if (parents[i] && parents[i].isNullObject === false) continue;
      top.push(items[i]);
    }
    return { all: items, top };
  }

  function applyParagraphOp(para, op, normalized, mode, md, state, paragraphIndex) {
    const oldText = String(para.text || '');
    if (op === 'delete') {
      para.delete();
      if (paragraphIndex) {
        state.undoRecords.push({ kind: 'paragraph_delete', paragraphIndex, oldText });
      } else {
        state.nonReversibleCount++;
      }
      state.paraData = null;
      return;
    }
    if (op === 'replace') {
      const formatted = formatForInsert(normalized.replacement, mode, md);
      if (formatted.isRich && typeof para.insertHtml === 'function') {
        para.insertHtml(formatted.value, 'Replace');
        state.nonReversibleCount++;
        state.paraData = null;
      } else {
        const lines = splitParagraphs(formatted.value);
        if (lines.length <= 1) {
          const nextText = lines[0] || '';
          para.insertText(nextText, 'Replace');
          state.undoRecords.push({ kind: 'paragraph_replace', paragraphIndex, oldText, newText: nextText });
        } else {
          para.insertText(lines[0], 'Replace');
          insertParagraphList(para, lines.slice(1), 'After');
          state.nonReversibleCount++;
          state.paraData = null;
        }
      }
      return;
    }
    if (op === 'insert_after') {
      const formatted = formatForInsert(normalized.content, mode, md);
      if (formatted.isRich && typeof para.insertHtml === 'function') {
        para.insertHtml(formatted.value, 'After');
        state.nonReversibleCount++;
      } else {
        const lines = splitParagraphs(formatted.value);
        insertParagraphList(para, lines, 'After');
        if (paragraphIndex && lines.length) {
          state.undoRecords.push({ kind: 'paragraphs_inserted_near', position: 'after', anchorText: oldText.trim(), texts: lines });
        } else if (lines.length) {
          state.nonReversibleCount++;
        }
      }
      state.paraData = null;
      return;
    }
    if (op === 'insert_before') {
      const formatted = formatForInsert(normalized.content, mode, md);
      if (formatted.isRich && typeof para.insertHtml === 'function') {
        para.insertHtml(formatted.value, 'Before');
        state.nonReversibleCount++;
      } else {
        const lines = splitParagraphs(formatted.value);
        insertParagraphList(para, lines, 'Before');
        if (paragraphIndex && lines.length) {
          state.undoRecords.push({ kind: 'paragraphs_inserted_near', position: 'before', anchorText: oldText.trim(), texts: lines });
        } else if (lines.length) {
          state.nonReversibleCount++;
        }
      }
      state.paraData = null;
    }
  }

  function applySubstringOnParagraph(para, origText, target, normalized, md, state, paragraphIndex) {
    const idx = origText.indexOf(target);
    if (idx === -1) return false;
    let nextText = origText;
    if (normalized.op === 'delete') {
      nextText = origText.slice(0, idx) + origText.slice(idx + target.length);
    } else if (normalized.op === 'replace') {
      const plainRep = formatForInsert(normalized.replacement, 'plain', md).value;
      nextText = origText.slice(0, idx) + plainRep + origText.slice(idx + target.length);
    } else if (normalized.op === 'insert_after') {
      const plainContent = formatForInsert(normalized.content, 'plain', md).value;
      nextText = origText.slice(0, idx + target.length) + plainContent + origText.slice(idx + target.length);
    } else if (normalized.op === 'insert_before') {
      const plainContent = formatForInsert(normalized.content, 'plain', md).value;
      nextText = origText.slice(0, idx) + plainContent + origText.slice(idx);
    }
    para.insertText(nextText, 'Replace');
    state.undoRecords.push({
      kind: 'paragraph_replace',
      paragraphIndex: paragraphIndex || null,
      oldText: origText,
      newText: nextText
    });
    return true;
  }

  async function applyNormalizedEditInCtx(ctx, normalized, state, options) {
    const body = ctx.document.body;
    const { mode, md } = options;

    function markChangedCell(tIdx, r, c) {
      state.affectedTables.add(tIdx);
      if (!state.changedCellCoords.has(tIdx)) state.changedCellCoords.set(tIdx, new Set());
      state.changedCellCoords.get(tIdx).add(`${r},${c}`);
    }

    async function getTopTables() {
      if (!state.topTables) state.topTables = await loadTopLevelTablesInCtx(ctx);
      return state.topTables;
    }

    async function getParaData() {
      if (!state.paraData) state.paraData = await loadTopLevelParagraphsInCtx(ctx);
      return state.paraData;
    }

    // === 表格类操作 ===
    if (normalized.op === 'set_cell' || normalized.op === 'set_cells') {
      const topTables = await getTopTables();
      if (!topTables.length) throw new Error('当前文档中没有可修改的表格');
      if (normalized.tableIndex < 1 || normalized.tableIndex > topTables.length) {
        throw new Error(`表格编号 T${normalized.tableIndex} 超出范围（当前文档共有 ${topTables.length} 个顶层表格，编号 1–${topTables.length}）`);
      }
      const table = topTables[normalized.tableIndex - 1];
      const cellUpdates = normalized.op === 'set_cell'
        ? [{ row: normalized.row, col: normalized.col, value: normalized.value }]
        : normalized.cells;

      const targets = cellUpdates.map(u => {
        const cell = typeof table.getCellOrNullObject === 'function'
          ? table.getCellOrNullObject(u.row, u.col)
          : table.getCell(u.row, u.col);
        if (cell && typeof cell.load === 'function') cell.load('isNullObject');
        if (cell && cell.body && typeof cell.body.load === 'function') cell.body.load('text');
        return { ...u, cell };
      });
      await ctx.sync();

      for (const item of targets) {
        if (!item.cell || item.cell.isNullObject) {
          const actualRow = Array.isArray(table.values) && Array.isArray(table.values[item.row])
            ? `该行实际列数为 ${table.values[item.row].length}`
            : '可能超出行列范围或存在合并单元格';
          throw new Error(`表格 T${normalized.tableIndex} 的单元格 [R${item.row}, C${item.col}] 不存在（${actualRow}）`);
        }
        const oldValue = formatCellValue(item.cell.body ? item.cell.body.text : '');
        item.cell.body.insertText(String(item.value), 'Replace');
        state.undoRecords.push({
          kind: 'cell',
          tableIndex: normalized.tableIndex,
          row: item.row,
          col: item.col,
          oldValue,
          newValue: String(item.value)
        });
        markChangedCell(normalized.tableIndex, item.row, item.col);
      }
      await ctx.sync();
      return;
    }

    if (normalized.op === 'add_table_rows') {
      const topTables = await getTopTables();
      if (normalized.tableIndex < 1 || normalized.tableIndex > topTables.length) {
        throw new Error(`表格编号 T${normalized.tableIndex} 超出范围（共有 ${topTables.length} 个表格）`);
      }
      const table = topTables[normalized.tableIndex - 1];
      if (typeof table.addRows !== 'function') throw new Error('当前 Word 环境不支持新增表格行');
      const prevRowCount = typeof table.rowCount === 'number'
        ? table.rowCount
        : (Array.isArray(table.values) ? table.values.length : 0);
      table.addRows(normalized.position === 'start' ? 'Start' : 'End', normalized.rows.length, normalized.rows);
      state.undoRecords.push({
        kind: 'table_add_rows',
        tableIndex: normalized.tableIndex,
        position: normalized.position,
        count: normalized.rows.length,
        prevRowCount
      });
      state.affectedTables.add(normalized.tableIndex);
      state.topTables = null;
      await ctx.sync();
      return;
    }

    if (normalized.op === 'delete_table_rows') {
      const topTables = await getTopTables();
      if (normalized.tableIndex < 1 || normalized.tableIndex > topTables.length) {
        throw new Error(`表格编号 T${normalized.tableIndex} 超出范围（共有 ${topTables.length} 个表格）`);
      }
      const table = topTables[normalized.tableIndex - 1];
      if (typeof table.deleteRows !== 'function') throw new Error('当前 Word 环境不支持删除表格行');
      const prevRowCount = typeof table.rowCount === 'number'
        ? table.rowCount
        : (Array.isArray(table.values) ? table.values.length : 0);
      if (prevRowCount > 0 && normalized.rowIndex >= prevRowCount) {
        throw new Error(`行号 R${normalized.rowIndex} 超出表格 T${normalized.tableIndex} 行数（共 ${prevRowCount} 行）`);
      }
      const rawValues = Array.isArray(table.values) ? table.values : [];
      const deletedRows = rawValues
        .slice(normalized.rowIndex, normalized.rowIndex + normalized.count)
        .map(row => (Array.isArray(row) ? row.map(c => formatCellValue(c)) : []));
      table.deleteRows(normalized.rowIndex, normalized.count);
      const canRestoreAtEdge = deletedRows.length > 0 && (
        normalized.rowIndex === 0 || normalized.rowIndex + deletedRows.length >= prevRowCount
      );
      if (canRestoreAtEdge) {
        state.undoRecords.push({
          kind: 'table_delete_rows',
          tableIndex: normalized.tableIndex,
          position: normalized.rowIndex === 0 ? 'start' : 'end',
          rows: deletedRows
        });
      } else {
        state.nonReversibleCount++;
      }
      state.affectedTables.add(normalized.tableIndex);
      state.topTables = null;
      await ctx.sync();
      return;
    }

    if (normalized.op === 'insert_table') {
      const cols = normalized.rows.reduce((m, r) => Math.max(m, r.length), 1);
      const padded = normalized.rows.map(r => {
        const copy = r.slice(0, cols);
        while (copy.length < cols) copy.push('');
        return copy;
      });
      if (normalized.position === 'after' && normalized.target) {
        const { all } = await getParaData();
        const match = all.find(p => String(p.text || '').trim() === normalized.target)
          || all.find(p => String(p.text || '').includes(normalized.target));
        if (!match) throw new Error('未在当前文档中找到插入表格的定位原文');
        if (typeof match.insertTable === 'function') {
          match.insertTable(padded.length, cols, 'After', padded);
        } else {
          body.insertTable(padded.length, cols, 'End', padded);
        }
      } else {
        body.insertTable(padded.length, cols, normalized.position === 'start' ? 'Start' : 'End', padded);
      }
      state.nonReversibleCount++;
      state.topTables = null;
      state.paraData = null;
      await ctx.sync();
      return;
    }

    // === 正文追加 / 文首插入 ===
    if (normalized.op === 'append' || normalized.op === 'prepend') {
      const location = normalized.op === 'append' ? 'End' : 'Start';
      const formatted = formatForInsert(normalized.content, mode, md);
      if (formatted.isRich && typeof body.insertHtml === 'function') {
        body.insertHtml(formatted.value, location);
        state.nonReversibleCount++;
      } else {
        const lines = splitParagraphs(formatted.value);
        const toInsert = lines.length ? lines : [formatted.value];
        insertParagraphList(body, toInsert, location);
        state.undoRecords.push({
          kind: 'paragraphs_inserted',
          position: normalized.op === 'append' ? 'end' : 'start',
          texts: toInsert
        });
      }
      state.paraData = null;
      await ctx.sync();
      return;
    }

    // === 正文定位修改 ===
    const { all: items, top: topItems } = await getParaData();
    const target = normalized.target;
    const targetLines = splitParagraphs(target);

    // 0. 指定 paragraphIndex 时优先定向匹配（解决重复段落消歧，支持 >255 字子串回退）
    if (normalized.paragraphIndex && normalized.paragraphIndex <= topItems.length) {
      const p = topItems[normalized.paragraphIndex - 1];
      const pText = String(p.text || '');
      if (pText.trim() === target) {
        applyParagraphOp(p, normalized.op, normalized, mode, md, state, normalized.paragraphIndex);
        await ctx.sync();
        return;
      }
      if (countSubstringOccurrences(pText, target) === 1) {
        if (target.length <= 255 && typeof p.search === 'function') {
          const matches = p.search(target, {
            matchCase: true, matchWholeWord: false, matchWildcards: false, ignorePunct: false, ignoreSpace: false
          });
          matches.load('items/text');
          await ctx.sync();
          if (matches.items && matches.items.length === 1) {
            const range = matches.items[0];
            if (normalized.op === 'delete') {
              range.insertText('', 'Replace');
              state.undoRecords.push({
                kind: 'paragraph_replace',
                paragraphIndex: normalized.paragraphIndex,
                oldText: pText,
                newText: pText.replace(target, '')
              });
            } else if (normalized.op === 'replace') {
              const formatted = formatForInsert(normalized.replacement, mode, md);
              if (formatted.isRich && typeof range.insertHtml === 'function') {
                range.insertHtml(formatted.value, 'Replace');
                state.nonReversibleCount++;
              } else {
                range.insertText(formatted.value, 'Replace');
                state.undoRecords.push({
                  kind: 'paragraph_replace',
                  paragraphIndex: normalized.paragraphIndex,
                  oldText: pText,
                  newText: pText.replace(target, formatted.value)
                });
              }
            } else if (normalized.op === 'insert_after') {
              const formatted = formatForInsert(normalized.content, mode, md);
              if (formatted.isRich && typeof range.insertHtml === 'function') {
                range.insertHtml(formatted.value, 'After');
                state.nonReversibleCount++;
              } else {
                range.insertText(formatted.value, 'After');
                state.undoRecords.push({
                  kind: 'paragraph_replace',
                  paragraphIndex: normalized.paragraphIndex,
                  oldText: pText,
                  newText: pText.replace(target, target + formatted.value)
                });
              }
            } else if (normalized.op === 'insert_before') {
              const formatted = formatForInsert(normalized.content, mode, md);
              if (formatted.isRich && typeof range.insertHtml === 'function') {
                range.insertHtml(formatted.value, 'Before');
                state.nonReversibleCount++;
              } else {
                range.insertText(formatted.value, 'Before');
                state.undoRecords.push({
                  kind: 'paragraph_replace',
                  paragraphIndex: normalized.paragraphIndex,
                  oldText: pText,
                  newText: pText.replace(target, formatted.value + target)
                });
              }
            }
            await ctx.sync();
            return;
          }
        }
        // 超长子串（>255 字）或 search 不可用时，直接在定向段落内替换
        if (applySubstringOnParagraph(p, pText, target, normalized, md, state, normalized.paragraphIndex)) {
          await ctx.sync();
          return;
        }
      }
    }

    // 1. 多段落连续匹配（target 含换行）
    if (targetLines.length > 1) {
      const nonEmpty = items.filter(p => String(p.text || '').trim().length > 0);
      const multiMatches = [];
      for (let i = 0; i <= nonEmpty.length - targetLines.length; i++) {
        let ok = true;
        for (let j = 0; j < targetLines.length; j++) {
          if (String(nonEmpty[i + j].text || '').trim() !== targetLines[j].trim()) {
            ok = false;
            break;
          }
        }
        if (ok) multiMatches.push(nonEmpty.slice(i, i + targetLines.length));
      }
      if (multiMatches.length > 1) {
        throw new Error(`文档中存在 ${multiMatches.length} 处相同的多段匹配，无法唯一定位`);
      }
      if (multiMatches.length === 1) {
        const matched = multiMatches[0];
        const first = matched[0];
        const last = matched[matched.length - 1];
        if (normalized.op === 'delete') {
          for (let i = matched.length - 1; i >= 0; i--) matched[i].delete();
        } else if (normalized.op === 'replace') {
          const formatted = formatForInsert(normalized.replacement, mode, md);
          const lines = splitParagraphs(formatted.value);
          if (formatted.isRich && typeof first.insertHtml === 'function') {
            first.insertHtml(formatted.value, 'Replace');
          } else if (lines.length <= 1) {
            first.insertText(lines[0] || '', 'Replace');
          } else {
            first.insertText(lines[0], 'Replace');
            insertParagraphList(first, lines.slice(1), 'After');
          }
          for (let i = matched.length - 1; i >= 1; i--) matched[i].delete();
        } else if (normalized.op === 'insert_after') {
          const formatted = formatForInsert(normalized.content, mode, md);
          if (formatted.isRich && typeof last.insertHtml === 'function') {
            last.insertHtml(formatted.value, 'After');
          } else {
            insertParagraphList(last, splitParagraphs(formatted.value), 'After');
          }
        } else if (normalized.op === 'insert_before') {
          const formatted = formatForInsert(normalized.content, mode, md);
          if (formatted.isRich && typeof first.insertHtml === 'function') {
            first.insertHtml(formatted.value, 'Before');
          } else {
            insertParagraphList(first, splitParagraphs(formatted.value), 'Before');
          }
        }
        state.nonReversibleCount++;
        state.paraData = null;
        await ctx.sync();
        return;
      }
    }

    // 2. 单段精确整段匹配（不受 Word search 255 字符上限影响）
    const fullMatches = items.filter(p => String(p.text || '').trim() === target);
    if (fullMatches.length > 1) {
      throw new Error(`文档中存在 ${fullMatches.length} 处完全相同的段落，无法唯一定位，请提供更多上下文`);
    }
    if (fullMatches.length === 1) {
      const para = fullMatches[0];
      const pIdx = topItems.indexOf(para);
      applyParagraphOp(para, normalized.op, normalized, mode, md, state, pIdx >= 0 ? pIdx + 1 : null);
      await ctx.sync();
      return;
    }

    // 3. 单段子串匹配
    let totalSubMatches = 0;
    let matchedPara = null;
    for (const p of items) {
      const pText = String(p.text || '');
      const count = countSubstringOccurrences(pText, target);
      if (count > 0) {
        totalSubMatches += count;
        matchedPara = p;
      }
    }
    if (totalSubMatches > 1) {
      throw new Error(`文档中出现 ${totalSubMatches} 处相同片段，无法唯一定位，请让 AI 提供更长上下文`);
    }
    if (totalSubMatches === 1 && matchedPara) {
      const origText = String(matchedPara.text || '');
      const pIdx = topItems.indexOf(matchedPara);
      const paragraphIndex = pIdx >= 0 ? pIdx + 1 : null;
      if (target.length <= 255 && typeof matchedPara.search === 'function') {
        const matches = matchedPara.search(target, {
          matchCase: true,
          matchWholeWord: false,
          matchWildcards: false,
          ignorePunct: false,
          ignoreSpace: false
        });
        matches.load('items/text');
        await ctx.sync();
        if (matches.items && matches.items.length === 1) {
          const range = matches.items[0];
          if (normalized.op === 'delete') {
            range.insertText('', 'Replace');
            state.undoRecords.push({
              kind: 'paragraph_replace',
              paragraphIndex,
              oldText: origText,
              newText: origText.replace(target, '')
            });
          } else if (normalized.op === 'replace') {
            const formatted = formatForInsert(normalized.replacement, mode, md);
            if (formatted.isRich && typeof range.insertHtml === 'function') {
              range.insertHtml(formatted.value, 'Replace');
              state.nonReversibleCount++;
            } else {
              range.insertText(formatted.value, 'Replace');
              state.undoRecords.push({
                kind: 'paragraph_replace',
                paragraphIndex,
                oldText: origText,
                newText: origText.replace(target, formatted.value)
              });
            }
          } else if (normalized.op === 'insert_after') {
            const formatted = formatForInsert(normalized.content, mode, md);
            if (formatted.isRich && typeof range.insertHtml === 'function') {
              range.insertHtml(formatted.value, 'After');
              state.nonReversibleCount++;
            } else {
              range.insertText(formatted.value, 'After');
              state.undoRecords.push({
                kind: 'paragraph_replace',
                paragraphIndex,
                oldText: origText,
                newText: origText.replace(target, target + formatted.value)
              });
            }
          } else if (normalized.op === 'insert_before') {
            const formatted = formatForInsert(normalized.content, mode, md);
            if (formatted.isRich && typeof range.insertHtml === 'function') {
              range.insertHtml(formatted.value, 'Before');
              state.nonReversibleCount++;
            } else {
              range.insertText(formatted.value, 'Before');
              state.undoRecords.push({
                kind: 'paragraph_replace',
                paragraphIndex,
                oldText: origText,
                newText: origText.replace(target, formatted.value + target)
              });
            }
          }
          await ctx.sync();
          return;
        }
      }

      // 超长子串（>255 字）或 search 不可用时，按整段安全替换
      if (applySubstringOnParagraph(matchedPara, origText, target, normalized, md, state, paragraphIndex)) {
        await ctx.sync();
        return;
      }
    }

    // 4. 兜底全文 search（兼容表格单元格等特殊范围，受限于 255 字符）
    if (target.length <= 255 && typeof body.search === 'function') {
      const matches = body.search(target, {
        matchCase: true,
        matchWholeWord: false,
        matchWildcards: false,
        ignorePunct: false,
        ignoreSpace: false
      });
      matches.load('items/text');
      await ctx.sync();
      if (matches.items && matches.items.length > 1) {
        throw new Error(`文档中存在 ${matches.items.length} 处匹配，无法唯一定位`);
      }
      if (matches.items && matches.items.length === 1) {
        const range = matches.items[0];
        if (normalized.op === 'delete') {
          range.insertText('', 'Replace');
        } else if (normalized.op === 'replace') {
          const formatted = formatForInsert(normalized.replacement, mode, md);
          if (formatted.isRich && typeof range.insertHtml === 'function') {
            range.insertHtml(formatted.value, 'Replace');
          } else {
            range.insertText(formatted.value, 'Replace');
          }
        } else if (normalized.op === 'insert_after') {
          const formatted = formatForInsert(normalized.content, mode, md);
          if (formatted.isRich && typeof range.insertHtml === 'function') {
            range.insertHtml(formatted.value, 'After');
          } else {
            range.insertText(formatted.value, 'After');
          }
        } else if (normalized.op === 'insert_before') {
          const formatted = formatForInsert(normalized.content, mode, md);
          if (formatted.isRich && typeof range.insertHtml === 'function') {
            range.insertHtml(formatted.value, 'Before');
          } else {
            range.insertText(formatted.value, 'Before');
          }
        }
        state.nonReversibleCount++;
        await ctx.sync();
        return;
      }
    }

    throw new Error('未在当前文档中找到匹配原文（可能文档已被修改）');
  }

  async function applyEdit(edit, host, options = {}) {
    const normalized = normalizeEdit(edit);
    if (!normalized) throw new Error('无效的文档修改指令');
    if (!host || !host.Word || typeof host.Word.run !== 'function') {
      throw new Error('当前未连接 Word，无法直接修改文档');
    }

    const execOpts = {
      mode: options.mode === 'rich' ? 'rich' : 'plain',
      md: options.markdown || global.WordMarkdown || null
    };
    const state = {
      topTables: null,
      paraData: null,
      undoRecords: [],
      affectedTables: new Set(),
      changedCellCoords: new Map(),
      nonReversibleCount: 0
    };

    await host.Word.run(async ctx => {
      await applyNormalizedEditInCtx(ctx, normalized, state, execOpts);
    });

    return {
      undoRecords: state.undoRecords,
      affectedTables: [...state.affectedTables],
      changedCellCoords: state.changedCellCoords,
      nonReversibleCount: state.nonReversibleCount
    };
  }

  async function applyEdits(edits, host, options = {}) {
    const list = normalizeEditList(edits);
    const results = [];
    const execOpts = {
      mode: options.mode === 'rich' ? 'rich' : 'plain',
      md: options.markdown || global.WordMarkdown || null
    };
    const state = {
      topTables: null,
      paraData: null,
      undoRecords: [],
      affectedTables: new Set(),
      changedCellCoords: new Map(),
      nonReversibleCount: 0
    };
    let succeeded = 0;
    let failed = 0;

    if (list.length > 0) {
      if (!host || !host.Word || typeof host.Word.run !== 'function') {
        for (let i = 0; i < list.length; i++) {
          failed++;
          results.push({ index: i + 1, op: list[i].op, ok: false, reason: list[i].reason || '', error: '当前未连接 Word，无法直接修改文档' });
        }
      } else {
        // 合并到单次 Word.run 中执行，复用已加载的段落/表格引用并保持 Word 原子撤销栈
        await host.Word.run(async ctx => {
          for (let i = 0; i < list.length; i++) {
            const edit = list[i];
            try {
              await applyNormalizedEditInCtx(ctx, edit, state, execOpts);
              succeeded++;
              results.push({ index: i + 1, op: edit.op, ok: true, reason: edit.reason || '' });
            } catch (err) {
              failed++;
              results.push({ index: i + 1, op: edit.op, ok: false, reason: edit.reason || '', error: err.message });
            }
          }
        });
      }
    }

    // 执行后自动回读受影响表格，生成复核快照与缩略预览
    const tablePreviews = [];
    const verifyLines = [
      `执行统计：共 ${list.length} 项修改，成功 ${succeeded} 项，失败 ${failed} 项。`
    ];
    for (const r of results) {
      verifyLines.push(
        r.ok
          ? `- #${r.index} [${OP_LABELS[r.op] || r.op}] 成功${r.reason ? '（' + r.reason + '）' : ''}`
          : `- #${r.index} [${OP_LABELS[r.op] || r.op}] 失败：${r.error}`
      );
    }

    if (state.affectedTables.size > 0 && host && host.Word) {
      try {
        const postDoc = await loadStructuredDocument(host);
        verifyLines.push('\n【修改后表格复核快照】');
        for (const tIdx of [...state.affectedTables].sort((a, b) => a - b)) {
          const tInfo = postDoc.topTables.find(t => t.index === tIdx);
          if (!tInfo) continue;
          verifyLines.push(formatTableSnapshot(tInfo, { maxRows: 80 }));
          tablePreviews.push(buildTablePreview(tInfo, state.changedCellCoords.get(tIdx) || null));
        }
      } catch (_) {}
    }

    let verificationOutput = verifyLines.join('\n');
    if (verificationOutput.length > MAX_TOOL_OUTPUT_CHARS) {
      verificationOutput = verificationOutput.slice(0, MAX_TOOL_OUTPUT_CHARS) + '\n...（复核输出已截断）';
    }

    return {
      results,
      succeeded,
      failed,
      undoRecords: state.undoRecords,
      nonReversibleCount: state.nonReversibleCount,
      tablePreviews,
      verificationOutput
    };
  }

  async function executeAgentAction(parsedTurn, host, options = {}) {
    if (!parsedTurn || !parsedTurn.action) {
      throw new Error('缺少有效的文档操作指令');
    }
    const action = parsedTurn.action;
    const params = parsedTurn.params || {};

    if (action === 'apply_edits') {
      const execRes = await applyEdits(parsedTurn.edits, host, options);
      const cellCount = execRes.undoRecords.filter(r => r.kind === 'cell').length;
      const summary = cellCount > 0
        ? `修改文档（成功 ${execRes.succeeded} 项，更新 ${cellCount} 个单元格）`
        : `修改文档（成功 ${execRes.succeeded}/${execRes.succeeded + execRes.failed} 项）`;
      return {
        stepTitle: summary,
        toolOutput: execRes.verificationOutput,
        tablePreviews: execRes.tablePreviews,
        ...execRes
      };
    }

    const doc = await loadStructuredDocument(host);

    if (action === 'inspect_overview') {
      const headings = doc.topParagraphs
        .filter(p => p.text.trim() && (/^Heading/i.test(p.styleBuiltIn) || /标题/.test(p.style) || p.text.trim().length <= 40))
        .slice(0, 40)
        .map(p => `[P${p.index}] ${p.text.trim()}`);
      const parts = [
        `文档概览：共 ${doc.topParagraphs.filter(p => p.text.trim()).length} 个非空正文段落，${doc.topTables.length} 个顶层表格。`
      ];
      if (headings.length) parts.push('【标题与短段索引】\n' + headings.join('\n'));
      if (doc.topTables.length) parts.push('【全部表格概览】\n' + formatTablesSummary(doc.topTables));
      return {
        stepTitle: `检查文档结构（${doc.topTables.length} 个表格）`,
        toolOutput: parts.join('\n\n').slice(0, MAX_TOOL_OUTPUT_CHARS),
        tablePreviews: doc.topTables.slice(0, 2).map(t => buildTablePreview(t))
      };
    }

    if (action === 'inspect_table') {
      const indices = [];
      if (Array.isArray(params.tableIndices)) {
        for (const v of params.tableIndices) {
          const n = parsePositiveInt(v);
          if (n && !indices.includes(n)) indices.push(n);
        }
      }
      const single = parsePositiveInt(params.tableIndex);
      if (single && !indices.includes(single)) indices.push(single);
      if (!indices.length && doc.topTables.length) indices.push(1);

      const startRow = parseNonNegInt(params.startRow) ?? 0;
      const endRow = parsePositiveInt(params.endRow);
      const outputs = [];
      const tablePreviews = [];

      for (const idx of indices.slice(0, 4)) {
        const tInfo = doc.topTables.find(t => t.index === idx);
        if (!tInfo) {
          outputs.push(`未找到表格 T${idx}（当前文档共有 ${doc.topTables.length} 个顶层表格）。`);
          continue;
        }
        outputs.push(formatTableSnapshot(tInfo, { startRow, endRow, maxRows: 120 }));
        tablePreviews.push(buildTablePreview(tInfo));
      }

      const label = indices.map(i => `表${i}`).join('、') || '表格';
      return {
        stepTitle: `读取 ${label} 内容`,
        toolOutput: outputs.join('\n\n').slice(0, MAX_TOOL_OUTPUT_CHARS),
        tablePreviews
      };
    }

    if (action === 'inspect_paragraphs') {
      const start = parsePositiveInt(params.start) || 1;
      const end = Math.min(start + 80, parsePositiveInt(params.end) || (start + 40));
      const slice = doc.topParagraphs
        .filter(p => p.index >= start && p.index <= end && p.text.trim())
        .map(p => `[P${p.index}] ${p.text.trim()}`);
      return {
        stepTitle: `读取第 ${start}–${end} 段正文`,
        toolOutput: (slice.length ? slice.join('\n') : `第 ${start}–${end} 段内无非空正文。`).slice(0, MAX_TOOL_OUTPUT_CHARS),
        tablePreviews: []
      };
    }

    if (action === 'search_text') {
      const query = String(params.query || '').trim();
      if (!query) {
        return {
          stepTitle: '搜索文档',
          toolOutput: '搜索关键词为空，请提供非空 query。',
          tablePreviews: []
        };
      }
      const lower = query.toLowerCase();
      const hits = [];
      const hitTables = new Set();

      for (const p of doc.topParagraphs) {
        if (p.text.toLowerCase().includes(lower)) {
          hits.push(`[P${p.index}] ${p.text.trim()}`);
          if (hits.length >= 25) break;
        }
      }

      for (const t of doc.topTables) {
        for (let r = 0; r < t.values.length; r++) {
          const row = t.values[r] || [];
          const matchedCols = [];
          for (let c = 0; c < row.length; c++) {
            if (String(row[c] || '').toLowerCase().includes(lower)) matchedCols.push(c);
          }
          if (matchedCols.length) {
            hitTables.add(t.index);
            const rowStr = row.map((v, c) => `C${c}="${escapeCellText(v)}"`).join(' | ');
            hits.push(`[T${t.index} R${r},C${matchedCols.join(',')}] 整行：${rowStr}`);
            if (hits.length >= 40) break;
          }
        }
        if (hits.length >= 40) break;
      }

      const tablePreviews = [...hitTables]
        .slice(0, 2)
        .map(idx => doc.topTables.find(t => t.index === idx))
        .filter(Boolean)
        .map(t => buildTablePreview(t));

      return {
        stepTitle: `搜索“${query.slice(0, 16)}”（命中 ${hits.length} 处）`,
        toolOutput: (hits.length
          ? `搜索“${query}”共命中 ${hits.length} 处：\n` + hits.join('\n')
          : `在当前文档正文与表格中未找到“${query}”。`
        ).slice(0, MAX_TOOL_OUTPUT_CHARS),
        tablePreviews
      };
    }

    throw new Error(`不支持的操作类型：${action}`);
  }

  async function undoEdits(undoRecords, host) {
    if (!Array.isArray(undoRecords) || !undoRecords.length) return { restored: 0 };
    if (!host || !host.Word || typeof host.Word.run !== 'function') {
      throw new Error('当前未连接 Word，无法撤销');
    }

    let restored = 0;
    await host.Word.run(async ctx => {
      const reversed = undoRecords.slice().reverse();
      let topTables = null;
      let paraData = null;

      async function getTopTables() {
        if (!topTables) topTables = await loadTopLevelTablesInCtx(ctx);
        return topTables;
      }

      async function getParaData() {
        if (!paraData) paraData = await loadTopLevelParagraphsInCtx(ctx);
        return paraData;
      }

      const pendingCells = [];
      async function flushPendingCells() {
        if (!pendingCells.length) return;
        await ctx.sync();
        for (const { rec, cell } of pendingCells) {
          if (!cell || cell.isNullObject) continue;
          cell.body.insertText(rec.oldValue, 'Replace');
          restored++;
        }
        pendingCells.length = 0;
        await ctx.sync();
      }

      for (const rec of reversed) {
        if (!rec) continue;
        if (rec.kind === 'cell') {
          const tables = await getTopTables();
          const table = tables[rec.tableIndex - 1];
          if (!table) continue;
          const cell = typeof table.getCellOrNullObject === 'function'
            ? table.getCellOrNullObject(rec.row, rec.col)
            : table.getCell(rec.row, rec.col);
          if (cell && typeof cell.load === 'function') cell.load('isNullObject');
          pendingCells.push({ rec, cell });
          continue;
        }

        await flushPendingCells();

        if (rec.kind === 'paragraph_replace') {
          const pd = await getParaData();
          let targetPara = null;
          if (rec.paragraphIndex && rec.paragraphIndex <= pd.top.length) {
            const candidate = pd.top[rec.paragraphIndex - 1];
            if (String(candidate.text || '').trim() === String(rec.newText || '').trim()) {
              targetPara = candidate;
            }
          }
          if (!targetPara) {
            targetPara = pd.all.find(p => String(p.text || '').trim() === String(rec.newText || '').trim()) || null;
          }
          if (targetPara) {
            targetPara.insertText(rec.oldText, 'Replace');
            restored++;
            await ctx.sync();
          }
        } else if (rec.kind === 'paragraph_delete') {
          const pd = await getParaData();
          const idx = Math.max(0, (rec.paragraphIndex || 1) - 1);
          if (idx < pd.top.length && typeof pd.top[idx].insertParagraph === 'function') {
            pd.top[idx].insertParagraph(rec.oldText, 'Before');
            restored++;
            paraData = null;
            await ctx.sync();
          } else if (typeof ctx.document.body.insertParagraph === 'function') {
            ctx.document.body.insertParagraph(rec.oldText, 'End');
            restored++;
            paraData = null;
            await ctx.sync();
          }
        } else if (rec.kind === 'paragraphs_inserted') {
          const pd = await getParaData();
          const expected = Array.isArray(rec.texts) ? rec.texts.map(t => String(t || '').trim()) : [];
          if (!expected.length || pd.top.length < expected.length) continue;
          const slice = rec.position === 'start'
            ? pd.top.slice(0, expected.length)
            : pd.top.slice(pd.top.length - expected.length);
          const matches = slice.every((p, i) => String(p.text || '').trim() === expected[i]);
          if (matches) {
            for (let i = slice.length - 1; i >= 0; i--) slice[i].delete();
            restored++;
            paraData = null;
            await ctx.sync();
          }
        } else if (rec.kind === 'paragraphs_inserted_near') {
          const pd = await getParaData();
          const expected = Array.isArray(rec.texts) ? rec.texts.map(t => String(t || '').trim()) : [];
          if (!expected.length) continue;
          const anchorIdx = pd.top.findIndex(p => String(p.text || '').trim() === String(rec.anchorText || '').trim());
          if (anchorIdx === -1) continue;
          const startIdx = rec.position === 'after' ? anchorIdx + 1 : anchorIdx - expected.length;
          if (startIdx < 0 || startIdx + expected.length > pd.top.length) continue;
          const slice = pd.top.slice(startIdx, startIdx + expected.length);
          const matches = slice.every((p, i) => String(p.text || '').trim() === expected[i]);
          if (matches) {
            for (let i = slice.length - 1; i >= 0; i--) slice[i].delete();
            restored++;
            paraData = null;
            await ctx.sync();
          }
        } else if (rec.kind === 'table_add_rows') {
          const tables = await getTopTables();
          const table = tables[rec.tableIndex - 1];
          if (!table || typeof table.deleteRows !== 'function') continue;
          const startRow = rec.position === 'start' ? 0 : rec.prevRowCount;
          if (typeof table.rowCount === 'number' && startRow + rec.count <= table.rowCount) {
            table.deleteRows(startRow, rec.count);
            restored++;
            topTables = null;
            await ctx.sync();
          }
        } else if (rec.kind === 'table_delete_rows') {
          const tables = await getTopTables();
          const table = tables[rec.tableIndex - 1];
          if (!table || typeof table.addRows !== 'function' || !Array.isArray(rec.rows) || !rec.rows.length) continue;
          table.addRows(rec.position === 'start' ? 'Start' : 'End', rec.rows.length, rec.rows);
          restored++;
          topTables = null;
          await ctx.sync();
        }
      }

      await flushPendingCells();
    });

    return { restored };
  }

  function escapeAttr(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/"/g, '&quot;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function renderWithRefs(renderedHtml) {
    if (!renderedHtml) return '';
    return String(renderedHtml).replace(
      /\[\[ref:([^\]|<>&]+)(?:\|([^\]<>&]+))?\]\]/g,
      (_, rawRef, rawLabel) => {
        const ref = String(rawRef || '').trim();
        const label = String(rawLabel || rawRef || '').trim();
        if (!ref) return '';
        return `<button type="button" class="doc-ref-pill" data-doc-ref="${escapeAttr(ref)}" title="点击在 Word 中定位：${escapeAttr(ref)}"><span class="doc-ref-pin" aria-hidden="true">⌖</span><span>${label}</span></button>`;
      }
    );
  }

  async function navigateToRef(refSpec, host) {
    const ref = String(refSpec || '').trim();
    if (!ref) throw new Error('无效的文档定位标记');
    if (!host || !host.Word || typeof host.Word.run !== 'function') {
      throw new Error('当前未连接 Word，无法跳转定位');
    }

    await host.Word.run(async ctx => {
      const cellMatch = /^T(\d+):R(\d+)C(\d+)$/i.exec(ref);
      if (cellMatch) {
        const tIdx = Number(cellMatch[1]);
        const r = Number(cellMatch[2]);
        const c = Number(cellMatch[3]);
        const topTables = await loadTopLevelTablesInCtx(ctx);
        const table = topTables[tIdx - 1];
        if (!table) throw new Error(`未找到表格 T${tIdx}`);
        const cell = typeof table.getCellOrNullObject === 'function'
          ? table.getCellOrNullObject(r, c)
          : table.getCell(r, c);
        if (cell && typeof cell.load === 'function') cell.load('isNullObject');
        await ctx.sync();
        if (!cell || cell.isNullObject) throw new Error(`未找到单元格 T${tIdx} [R${r}, C${c}]`);
        if (cell.body && typeof cell.body.getRange === 'function') cell.body.getRange().select();
        else if (typeof cell.select === 'function') cell.select();
        await ctx.sync();
        return;
      }

      const tableMatch = /^T(\d+)$/i.exec(ref);
      if (tableMatch) {
        const tIdx = Number(tableMatch[1]);
        const topTables = await loadTopLevelTablesInCtx(ctx);
        const table = topTables[tIdx - 1];
        if (!table) throw new Error(`未找到表格 T${tIdx}`);
        if (typeof table.getRange === 'function') table.getRange().select();
        else if (typeof table.select === 'function') table.select();
        await ctx.sync();
        return;
      }

      const paraMatch = /^P(\d+)$/i.exec(ref);
      if (paraMatch) {
        const pIdx = Number(paraMatch[1]);
        const { top } = await loadTopLevelParagraphsInCtx(ctx);
        const para = top[pIdx - 1];
        if (!para) throw new Error(`未找到第 ${pIdx} 段`);
        if (typeof para.getRange === 'function') para.getRange().select();
        else if (typeof para.select === 'function') para.select();
        await ctx.sync();
        return;
      }

      const query = ref.replace(/^search:/i, '').trim().slice(0, 255);
      if (!query || typeof ctx.document.body.search !== 'function') {
        throw new Error('无法定位到指定位置');
      }
      const matches = ctx.document.body.search(query, {
        matchCase: false,
        matchWholeWord: false,
        matchWildcards: false,
        ignorePunct: false,
        ignoreSpace: false
      });
      matches.load('items/text');
      await ctx.sync();
      if (!matches.items || !matches.items.length) {
        throw new Error(`未在文档中找到“${query}”`);
      }
      if (typeof matches.items[0].select === 'function') matches.items[0].select();
      await ctx.sync();
    });
  }

  global.WordDocChat = {
    OP_LABELS,
    READ_ACTIONS,
    buildSystemPrompt,
    normalizeEdit,
    parseResponse,
    parseAgentTurn,
    buildMessages,
    readDocumentContext,
    applyEdit,
    applyEdits,
    executeAgentAction,
    undoEdits,
    renderWithRefs,
    navigateToRef
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = global.WordDocChat;
  }
})(typeof window !== 'undefined' ? window : globalThis);
