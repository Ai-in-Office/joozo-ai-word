// 极简轻量且健壮的 Markdown 渲染与 Word HTML 转换器
(function (global) {
  function escapeHtml(str) {
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function renderMarkdown(md) {
    if (!md) return '';
    let html = escapeHtml(String(md));

    // Code blocks (```lang ... ```)
    html = html.replace(/```([a-zA-Z0-9_-]*)\n([\s\S]*?)```/g, function (_, lang, code) {
      return `<pre class="code-block"><code class="language-${lang}">${code.trim()}</code></pre>`;
    });

    // Inline code
    html = html.replace(/`([^\`]+)`/g, '<code>$1</code>');

    // Headers (# H1, ## H2, ### H3, #### H4)
    html = html.replace(/^#### (.*$)/gim, '<h4>$1</h4>');
    html = html.replace(/^### (.*$)/gim, '<h3>$1</h3>');
    html = html.replace(/^## (.*$)/gim, '<h2>$1</h2>');
    html = html.replace(/^# (.*$)/gim, '<h1>$1</h1>');

    // Blockquotes
    html = html.replace(/^&gt; (.*$)/gim, '<blockquote>$1</blockquote>');

    // Bold and Italic
    html = html.replace(/\*\*\*(.*?)\*\*\*/g, '<strong><em>$1</em></strong>');
    html = html.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>');
    html = html.replace(/\*(.*?)\*/g, '<em>$1</em>');

    // Lists
    // Unordered lists (- or *)
    html = html.replace(/^\s*[-*+] (.*$)/gim, '<ul><li>$1</li></ul>');
    // Fix multiple adjacent ULs into one
    html = html.replace(/<\/ul>\s*<ul>/gim, '');

    // Ordered lists (1. 2.)
    html = html.replace(/^\s*\d+\.\s+(.*$)/gim, '<ol><li>$1</li></ol>');
    // Fix multiple adjacent OLs into one
    html = html.replace(/<\/ol>\s*<ol>/gim, '');

    // Tables (Markdown pipe table)
    html = html.replace(/((?:\|[^\n]+\|\r?\n)+)/g, function (tableText) {
      const rows = tableText.trim().split(/\r?\n/);
      if (rows.length < 2) return tableText;
      let tableHtml = '<table class="word-table">';
      let isHeader = true;
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i].trim();
        if (/^\|[\s:-|-]+\|$/.test(row)) {
          // Separator row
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
      return tableHtml;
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

    return html;
  }

  // 为写入 Word 文档量身定制的 HTML (规范排版、去除多余外层样式)
  // 将 Markdown 转换为适合 Word 纯文本插入的纯净文本 (清除 **、#、代码框等符号，保留段落与换行)
  function toPlainText(md) {
    if (!md) return '';
    let text = md;
    // 1. 去除代码块包裹符，保留代码正文
    text = text.replace(/```[a-zA-Z0-9_-]*\n([\s\S]*?)```/g, '$1\n');
    // 2. 行内代码 `code` -> code
    text = text.replace(/`([^`]+)`/g, '$1');
    // 3. 标题符 (# H1 ~ ###### H6) -> 去除开头的 # 符号
    text = text.replace(/^#{1,6}\s+(.*$)/gm, '$1');
    // 4. 引用符 > -> 去除开头的 >
    text = text.replace(/^>\s*(.*$)/gm, '$1');
    // 5. 粗体、斜体、删除线
    text = text.replace(/\*\*\*(.*?)\*\*\*/g, '$1');
    text = text.replace(/\*\*(.*?)\*\*/g, '$1');
    text = text.replace(/\*(.*?)\*/g, '$1');
    text = text.replace(/___(.*?)___/g, '$1');
    text = text.replace(/__(.*?)__/g, '$1');
    text = text.replace(/_(.*?)_/g, '$1');
    text = text.replace(/~~(.*?)~~/g, '$1');
    // 6. 链接与图片
    text = text.replace(/!\[([^\]]*)\]\([^)]+\)/g, '$1');
    text = text.replace(/\[([^\]]+)\]\([^)]+\)/g, '$1');
    // 7. 无序列表符 (- / * / +) 转为清晰的项目符号
    text = text.replace(/^[\t ]*[-*+]\s+/gm, '• ');
    // 8. 表格处理：将 Markdown 表格转为制表符分隔的清晰文本行
    text = text.replace(/((?:\|[^\n]+\|\r?\n)+)/g, function (tableText) {
      const rows = tableText.trim().split(/\r?\n/);
      const cleanedRows = [];
      for (const row of rows) {
        if (/^\|[\s:-|-]+\|$/.test(row.trim())) continue;
        const cells = row.trim().split('|').slice(1, -1).map(c => c.trim());
        cleanedRows.push(cells.join('\t'));
      }
      return cleanedRows.join('\n') + '\n';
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
