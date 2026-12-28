const { fail, resolve, prepare, lifecycle } = require('../lib/upstream');

async function classifyUpstreamError(upstream) {
  const status = upstream.status;
  let code = '';
  let type = '';
  let msg = '';
  try {
    const raw = typeof upstream.text === 'function' ? (await upstream.text()).slice(0, 2000) : '';
    const parsed = raw ? JSON.parse(raw) : null;
    const err = parsed && typeof parsed.error === 'object' ? parsed.error : parsed;
    if (err && typeof err === 'object') {
      code = String(err.code || '').toLowerCase();
      type = String(err.type || '').toLowerCase();
      msg = String(err.message || '').toLowerCase();
    }
  } catch (_) {}
  const combined = `${code} ${type} ${msg}`;
  if (status === 401 || combined.includes('invalid_api_key') || combined.includes('authentication')) {
    return `API Key 无效或已过期，请检查设置 (${status})`;
  }
  if (status === 402 || combined.includes('insufficient_quota') || combined.includes('insufficient_balance') || combined.includes('quota')) {
    return `模型账户余额不足或额度已用尽 (${status})`;
  }
  if (combined.includes('context_length') || combined.includes('maximum context') || combined.includes('too many tokens') || combined.includes('token limit')) {
    return `文档或对话超出模型上下文长度限制，请开启新对话或缩小范围 (${status})`;
  }
  if (status === 404 || combined.includes('model_not_found') || combined.includes('does not exist')) {
    return `所选模型不可用或不存在，请在设置中重新获取模型列表 (${status})`;
  }
  if (status === 429 || combined.includes('rate_limit')) {
    return `请求过于频繁或触发服务商限流，请稍后重试 (${status})`;
  }
  return `模型服务请求失败 (${status})，请检查密钥、模型及额度`;
}

module.exports = async (req, res) => {
  let life;
  try {
    const body = prepare(req, res);
    const target = resolve(body);
    const { messages, stream = true } = body;
    if (!Array.isArray(messages) || !messages.length || messages.length > 100 || messages.some(m => !['system', 'user', 'assistant'].includes(m.role) || typeof m.content !== 'string')) throw fail('messages 格式无效或对话过长，请清空后重试');
    let payload;
    if (target.provider === 'openai') {
      payload = { model: target.model, input: messages, stream: !!stream, store: false };
      if (body.review) payload.text = { format: { type: 'json_schema', name: 'editing_review', strict: true, schema: {
        type: 'object', additionalProperties: false, required: ['suggestions'], properties: { suggestions: { type: 'array', items: {
          type: 'object', additionalProperties: false, required: ['original', 'replacement', 'reason'], properties: {
            original: { type: 'string' }, replacement: { type: 'string' }, reason: { type: 'string' }
          }
        } } }
      } } };
    } else {
      payload = { model: target.model, messages, stream: !!stream };
      if (!target.coding && typeof body.temperature === 'number') payload.temperature = Math.max(0, Math.min(1, body.temperature));
    }
    life = lifecycle(res);
    const upstream = await fetch(`${target.base}/${target.provider === 'openai' ? 'responses' : 'chat/completions'}`, {
      method: 'POST', headers: target.headers, body: JSON.stringify(payload), signal: life.signal, redirect: 'error'
    });
    if (!upstream.ok) throw fail(await classifyUpstreamError(upstream), upstream.status);
    if (stream) {
      if (!upstream.body) throw fail('模型服务未返回输出流', 502);
      res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
      const reader = upstream.body.getReader();
      try {
        while (true) {
          const { done, value } = await reader.read();
          if (done || res.writableEnded) break;
          res.write(Buffer.from(value));
        }
      } finally { reader.releaseLock(); }
      if (!res.writableEnded) res.end();
    } else {
      const data = await upstream.json();
      if (data.status && data.status !== 'completed') throw fail('生成未完成，请重试', 502);
      if (target.provider !== 'openai' && data.choices?.[0]?.finish_reason && data.choices[0].finish_reason !== 'stop') throw fail('生成未完成或被截断，请重试', 502);
      const content = target.provider === 'openai'
        ? (data.output || []).flatMap(item => item.content || []).filter(item => item.type === 'output_text').map(item => item.text).join('')
        : data.choices?.[0]?.message?.content;
      if (!content) throw fail('模型没有返回文本，可能拒绝了请求', 502);
      res.status(200).json({ content, model: data.model || target.model });
    }
  } catch (e) {
    const message = e.name === 'AbortError' ? '请求已停止或超时' : e.message;
    if (res.headersSent) {
      if (!res.writableEnded) {
        res.write(`data: ${JSON.stringify({ error: message })}\n\n`);
        res.end();
      }
    } else {
      res.status(e.status || 502).json({ error: message });
    }
  } finally { life?.cleanup(); }
};
