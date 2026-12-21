const { fail, resolve, prepare, lifecycle } = require('../lib/upstream');
module.exports = async (req, res) => {
  let life;
  try {
    const body = prepare(req, res);
    const target = resolve({ ...body, model: body.model || 'list-models' });
    life = lifecycle(res);
    const upstream = await fetch(`${target.base}/models`, { headers: target.headers, signal: life.signal, redirect: 'error' });
    if (!upstream.ok) throw fail(`获取模型失败 (${upstream.status})`, upstream.status);
    const result = await upstream.json();
    const list = (result.data || []).map(m => {
      const rawId = typeof m.id === 'string' ? m.id : '';
      return { id: target.provider === 'gemini' ? rawId.replace(/^models\//, '') : rawId };
    }).filter(m => m.id);
    res.status(200).json({ data: list, isKimiCoding: target.coding });
  } catch (e) { res.status(e.status || 502).json({ error: e.name === 'AbortError' ? '查询超时' : e.message }); }
  finally { life?.cleanup(); }
};
