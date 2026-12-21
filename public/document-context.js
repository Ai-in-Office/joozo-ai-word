(function (global) {
  // Local retrieval: no document upload or persistent index.
  function retrieve(text, question, budget = 20000) {
    const paragraphs = String(text).split(/\r?\n|\r/).filter(line => line.trim());
    const chunks = [];
    for (let i = 0; i < paragraphs.length; i++) {
      const line = paragraphs[i];
      for (let offset = 0; offset < line.length; offset += 1500) chunks.push({ text: line.slice(offset, offset + 1500), paragraph: i + 1 });
    }
    const words = (question.toLowerCase().match(/[a-z0-9]{2,}|[\u4e00-\u9fff]{2,}/g) || []).flatMap(word => /[\u4e00-\u9fff]/.test(word) ? Array.from({ length: word.length - 1 }, (_, i) => word.slice(i, i + 2)) : [word]);
    const ranked = chunks.map((chunk, index) => ({ ...chunk, index, score: [...new Set(words)].reduce((sum, word) => sum + (chunk.text.toLowerCase().includes(word) ? 1 : 0), 0) })).sort((a, b) => b.score - a.score || a.index - b.index);
    const selected = []; let used = 0;
    for (const chunk of ranked) {
      const cost = chunk.text.length + 30;
      if (used + cost > budget) continue;
      selected.push(chunk); used += cost;
    }
    selected.sort((a,b) => a.index - b.index);
    const complete = selected.length === chunks.length;
    return { complete, count: selected.length, total: chunks.length,
      text: selected.map(chunk => `[非空段落 ${chunk.paragraph}]\n${chunk.text}`).join('\n\n'),
      label: complete ? '全文' : `按问题关键词检索片段 ${selected.length}/${chunks.length}，未覆盖全文` };
  }
  global.WordDocumentContext = { retrieve };
})(typeof window === 'undefined' ? globalThis : window);
