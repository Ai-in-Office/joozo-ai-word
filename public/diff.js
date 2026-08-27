// 轻量高性能字符/词级 Diff 比对算法 (基于 LCS)
(function (global) {
  function tokenize(text) {
    // 按中文字符、英文单词、标点、空白等切分
    const tokens = [];
    const regex = /([\u4e00-\u9fa5]|[a-zA-Z0-9_]+|\s+|[^\w\s\u4e00-\u9fa5])/g;
    let match;
    while ((match = regex.exec(text)) !== null) {
      tokens.push(match[0]);
    }
    return tokens.length > 0 ? tokens : [text];
  }

  function computeDiff(oldText, newText) {
    if (oldText === newText) {
      return [{ type: 'equal', text: newText }];
    }
    const a = tokenize(oldText);
    const b = tokenize(newText);
    const m = a.length;
    const n = b.length;

    // LCS 动态规划矩阵 (针对过长文本做截断保护)
    if (m * n > 4000000) {
      // 文本过大时降级按行或简单分段
      return [
        { type: 'delete', text: oldText },
        { type: 'add', text: newText }
      ];
    }

    const dp = Array.from({ length: m + 1 }, () => new Int32Array(n + 1));
    for (let i = 1; i <= m; i++) {
      for (let j = 1; j <= n; j++) {
        if (a[i - 1] === b[j - 1]) {
          dp[i][j] = dp[i - 1][j - 1] + 1;
        } else {
          dp[i][j] = Math.max(dp[i - 1][j], dp[i][j - 1]);
        }
      }
    }

    // 回溯生成 Diff 块
    const diffs = [];
    let i = m, j = n;
    while (i > 0 || j > 0) {
      if (i > 0 && j > 0 && a[i - 1] === b[j - 1]) {
        diffs.unshift({ type: 'equal', text: a[i - 1] });
        i--;
        j--;
      } else if (j > 0 && (i === 0 || dp[i][j - 1] >= dp[i - 1][j])) {
        diffs.unshift({ type: 'add', text: b[j - 1] });
        j--;
      } else if (i > 0 && (j === 0 || dp[i][j - 1] < dp[i - 1][j])) {
        diffs.unshift({ type: 'delete', text: a[i - 1] });
        i--;
      }
    }

    // 合并相同连续类型的 token
    const merged = [];
    for (const d of diffs) {
      if (merged.length > 0 && merged[merged.length - 1].type === d.type) {
        merged[merged.length - 1].text += d.text;
      } else {
        merged.push({ ...d });
      }
    }
    return merged;
  }

  function renderDiffHtml(diffs) {
    return diffs.map(d => {
      const escaped = escapeHtml(d.text);
      if (d.type === 'add') {
        return `<ins class="diff-add">${escaped}</ins>`;
      } else if (d.type === 'delete') {
        return `<del class="diff-del">${escaped}</del>`;
      } else {
        return `<span class="diff-eq">${escaped}</span>`;
      }
    }).join('');
  }

  function escapeHtml(str) {
    if (!str) return '';
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  global.WordDiff = {
    compute: computeDiff,
    renderHtml: renderDiffHtml,
    escapeHtml: escapeHtml
  };
})(typeof window !== 'undefined' ? window : this);

