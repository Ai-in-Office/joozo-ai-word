(function (global) {
  async function read(body, provider, onChunk) {
    if (!body) throw new Error('没有收到输出流');
    const reader = body.getReader();
    const decoder = new TextDecoder();
    let buffer = '', full = '', completed = false;
    function event(block) {
      const raw = block.split('\n').filter(line => line.startsWith('data:')).map(line => line.slice(5).trimStart()).join('\n');
      if (!raw) return;
      if (raw === '[DONE]') { completed = true; return; }
      let data;
      try { data = JSON.parse(raw); } catch { throw new Error('输出流格式无效'); }
      if (data.error) {
        const msg = typeof data.error === 'string'
          ? data.error
          : (typeof data.error.message === 'string' ? data.error.message : '');
        throw new Error(msg || '生成失败或未完成，请重试');
      }
      if (['response.failed', 'response.incomplete', 'error'].includes(data.type)) {
        const msg = data.response?.error?.message || data.message || '';
        throw new Error(msg || '生成失败或未完成，请重试');
      }
      if (data.type === 'response.completed') completed = true;
      const choice = data.choices?.[0];
      if (choice?.finish_reason === 'stop') {
        completed = true;
      } else if (choice?.finish_reason && choice.finish_reason !== 'stop') {
        throw new Error('生成被截断或未正常结束');
      }
      const delta = provider === 'openai'
        ? (data.type === 'response.output_text.delta' ? data.delta : '')
        : choice?.delta?.content;
      const reasoning = provider === 'openai' ? '' : (choice?.delta?.reasoning_content || '');
      if (delta) { full += delta; onChunk(full, delta, reasoning); }
      else if (reasoning && !full) { onChunk('', '', reasoning); }
    }
    try {
      while (true) {
        const { done, value } = await reader.read();
        buffer += done ? decoder.decode() : decoder.decode(value, { stream: true });
        buffer = buffer.replace(/\r\n/g, '\n');
        let index;
        while ((index = buffer.indexOf('\n\n')) >= 0) { event(buffer.slice(0, index)); buffer = buffer.slice(index + 2); }
        if (done) break;
      }
      if (buffer.trim()) event(buffer);
      if (!completed || !full) throw new Error('连接中断或未返回文本，部分内容未保存');
      return full;
    } finally { await reader.cancel().catch(() => {}); reader.releaseLock(); }
  }
  global.WordStream = { read };
})(typeof window === 'undefined' ? globalThis : window);
