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
    let html = md;

    // Code blocks (```lang ... ```)
    html = html.replace(/```([a-zA-Z0-9_-]*)\n([\s\S]*?)```/g, function (_, lang, code) {
      return `<pre class="code-block"><code class="language-${lang}">${escapeHtml(code.trim())}</code></pre>`;
    });

    // Inline code
    html = html.replace(/`([^\`]+)`/g, '<code>$1</code>');

    // Headers (# H1, ## H2, ### H3, #### H4)
    html = html.replace(/^#### (.*$)/gim, '<h4>$1</h4>');
    html = html.replace(/^### (.*$)/gim, '<h3>$1</h3>');
    html = html.replace(/^## (.*$)/gim, '<h2>$1</h2>');
    html = html.replace(/^# (.*$)/gim, '<h1>$1</h1>');

    // Blockquotes
    html = html.replace(/^> (.*$)/gim, '<blockquote>$1</blockquote>');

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
  function toWordHtml(md) {
    const bodyHtml = renderMarkdown(md);
    return `<div style="font-family: 'Microsoft YaHei', 'PingFang SC', Calibri, sans-serif; font-size: 11pt; line-height: 1.6; color: #1f2328;">${bodyHtml}</div>`;
  }

  global.WordMarkdown = {
    render: renderMarkdown,
    toWordHtml: toWordHtml,
    escapeHtml: escapeHtml
  };
})(typeof window !== 'undefined' ? window : this);

