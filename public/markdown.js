// 极简轻量且健壮的 Markdown 渲染与 Word HTML 转换器
(function (global) {
  function escapeHtml(str) {
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  const TABLE_SEP_RE = /^\|(?:\s*:?-+:?\s*\|)+$/;
  const TABLE_BLOCK_RE = /(?:^|\n)((?:\|[^\n]+\|(?:\r?\n|$)){2,})/g;

  function renderMarkdown(md) {
    if (!md) return '';
    let html = escapeHtml(String(md));
    const placeholders = [];

    // 1. 先提取代码块与行内代码占位，避免后续标题/列表/斜体正则破坏代码内容
    html = html.replace(/```([a-zA-Z0-9_-]*)\r?\n([\s\S]*?)```/g, function (_, lang, code) {
      const idx = placeholders.length;
      placeholders.push(`<pre class="code-block"><code class="language-${lang}">${code.replace(/\r?\n$/, '')}</code></pre>`);
      return `<pre data-md-ph="${idx}"></pre>`;
    });

    html = html.replace(/`([^`\n]+)`/g, function (_, code) {
      const idx = placeholders.length;
      placeholders.push(`<code>${code}</code>`);
      return `<code data-md-ph="${idx}"></code>`;
    });

    // Headers (# H1, ## H2, ### H3, #### H4)
    html = html.replace(/^#### (.*$)/gim, '<h4>$1</h4>');
    html = html.replace(/^### (.*$)/gim, '<h3>$1</h3>');
    html = html.replace(/^## (.*$)/gim, '<h2>$1</h2>');
    html = html.replace(/^# (.*$)/gim, '<h1>$1</h1>');

    // Blockquotes
    html = html.replace(/^&gt; (.*$)/gim, '<blockquote>$1</blockquote>');

    // Bold and Italic（避免把 2 * 3 * 4 等算式误识别为斜体）
    html = html.replace(/\*\*\*([^\s*](?:[^*\n]*?[^\s*])?)\*\*\*/g, '<strong><em>$1</em></strong>');
    html = html.replace(/\*\*([^\s*](?:[^*\n]*?[^\s*])?)\*\*/g, '<strong>$1</strong>');
    html = html.replace(/(^|[^\w*])\*([^\s*](?:[^*\n]*?[^\s*])?)\*(?=[^\w*]|$)/g, '$1<em>$2</em>');

    // Lists
    // Unordered lists (- or *)
    html = html.replace(/^\s*[-*+] (.*$)/gim, '<ul><li>$1</li></ul>');
    // Fix multiple adjacent ULs into one
    html = html.replace(/<\/ul>\s*<ul>/gim, '');

    // Ordered lists (1. 2.)
    html = html.replace(/^\s*\d+\.\s+(.*$)/gim, '<ol><li>$1</li></ol>');
    // Fix multiple adjacent OLs into one
    html = html.replace(/<\/ol>\s*<ol>/gim, '');

    // Tables (Markdown pipe table，兼容文末无尾换行)
    html = html.replace(TABLE_BLOCK_RE, function (match, tableText) {
      const leadingNl = match.startsWith('\n') ? '\n' : '';
      const rows = tableText.trim().split(/\r?\n/);
      if (rows.length < 2) return match;
      let tableHtml = '<table class="word-table">';
      let isHeader = rows.length >= 2 && TABLE_SEP_RE.test(rows[1].trim());
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i].trim();
        if (TABLE_SEP_RE.test(row)) {
          isHeader = false;
          continue;
        }
        const cols = row.split('|').slice(1, -1);
        tableHtml += '<tr>';
        for (const col of cols) {
          const tag = isHeader ? 'th' : 'td';
          tableHtml += `<${tag}>${col.trim()}</${tag}>`;
        }
        tableHtml += '</tr>';
        if (i === 0) isHeader = false;
      }
      tableHtml += '</table>';
      return leadingNl + tableHtml + '\n';
    });

    // Paragraphs
    const lines = html.split(/\n\n+/);
    html = lines.map(line => {
      line = line.trim();
      if (!line) return '';
      if (/^<(h[1-6]|ul|ol|pre|table|blockquote)/i.test(line)) {
        return line;
      }
      return `<p>${line.replace(/\n/g, '<br/>')}</p>`;
    }).join('\n');

    // 还原代码块与行内代码
    html = html.replace(/<(?:pre|code) data-md-ph="(\d+)"><\/(?:pre|code)>/g, (_, idx) => placeholders[Number(idx)] || '');

    return html;
  }

  // 为写入 Word 文档量身定制的 HTML (规范排版、去除多余外层样式)
  // 将 Markdown 转换为适合 Word 纯文本插入的纯净文本 (清除 **、#、代码框等符号，保留段落与换行)
  function toPlainText(md) {
    if (!md) return '';
    let text = String(md);
    // 1. 去除代码块包裹符，保留代码正文
    text = text.replace(/```[a-zA-Z0-9_-]*\r?\n([\s\S]*?)```/g, '$1\n');
    // 2. 行内代码 `code` -> code
    text = text.replace(/`([^`\n]+)`/g, '$1');
    // 3. 标题符 (# H1 ~ ###### H6) -> 去除开头的 # 符号
    text = text.replace(/^#{1,6}\s+(.*$)/gm, '$1');
    // 4. 引用符 > -> 去除开头的 >
    text = text.replace(/^>\s*(.*$)/gm, '$1');
    // 5. 粗体、斜体、删除线（保留 2 * 3 算式与 snake_case 下划线标识符）
    text = text.replace(/\*\*\*([^\s*](?:[^*\n]*?[^\s*])?)\*\*\*/g, '$1');
    text = text.replace(/\*\*([^\s*](?:[^*\n]*?[^\s*])?)\*\*/g, '$1');
    text = text.replace(/(^|[^\w*])\*([^\s*](?:[^*\n]*?[^\s*])?)\*(?=[^\w*]|$)/g, '$1$2');
    text = text.replace(/(^|[^\w])___([^\s_](?:[^_\n]*?[^\s_])?)___(?=[^\w]|$)/g, '$1$2');
    text = text.replace(/(^|[^\w])__([^\s_](?:[^_\n]*?[^\s_])?)__(?=[^\w]|$)/g, '$1$2');
    text = text.replace(/(^|[^\w])_([^\s_](?:[^_\n]*?[^\s_])?)_(?=[^\w]|$)/g, '$1$2');
    text = text.replace(/~~([^~\n]+?)~~/g, '$1');
    // 6. 链接与图片
    text = text.replace(/!\[([^\]]*)\]\([^)]+\)/g, '$1');
    text = text.replace(/\[([^\]]+)\]\([^)]+\)/g, '$1');
    // 7. 无序列表符 (- / * / +) 转为清晰的项目符号
    text = text.replace(/^[\t ]*[-*+]\s+/gm, '• ');
    // 8. 表格处理：将 Markdown 表格转为制表符分隔的清晰文本行
    text = text.replace(TABLE_BLOCK_RE, function (match, tableText) {
      const leadingNl = match.startsWith('\n') ? '\n' : '';
      const rows = tableText.trim().split(/\r?\n/);
      const cleanedRows = [];
      for (const row of rows) {
        if (TABLE_SEP_RE.test(row.trim())) continue;
        const cells = row.trim().split('|').slice(1, -1).map(c => c.trim());
        cleanedRows.push(cells.join('\t'));
      }
      return leadingNl + cleanedRows.join('\n') + '\n';
    });
    // 9. 压缩多余空行，保留段落间正常换行
    text = text.replace(/\n{3,}/g, '\n\n');
    return text.trim();
  }

  function toWordHtml(md) {
    const bodyHtml = renderMarkdown(md);
    return `<div class="word-content-root">${bodyHtml}</div>`;
  }

  global.WordMarkdown = {
    render: renderMarkdown,
    toPlainText: toPlainText,
    toWordHtml: toWordHtml,
    escapeHtml: escapeHtml
  };
})(typeof window !== 'undefined' ? window : this);
