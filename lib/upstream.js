const { timingSafeEqual } = require('node:crypto');

const PROVIDERS = {
  kimi: {
    baseUrl: 'https://api.moonshot.cn/v1',
    allowed: ['https://api.moonshot.cn/v1', 'https://api.moonshot.ai/v1', 'https://api.kimi.com/coding/v1'],
    defaultModel: 'kimi-k2-0905-preview',
    envKey: 'MOONSHOT_API_KEY'
  },
  openai: {
    baseUrl: 'https://api.openai.com/v1',
    allowed: ['https://api.openai.com/v1'],
    defaultModel: '',
    envKey: 'OPENAI_API_KEY'
  },
  gemini: {
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai',
    allowed: ['https://generativelanguage.googleapis.com/v1beta/openai'],
    defaultModel: 'gemini-2.5-flash',
    envKey: 'GEMINI_API_KEY'
  },
  deepseek: {
    baseUrl: 'https://api.deepseek.com/v1',
    allowed: ['https://api.deepseek.com/v1', 'https://api.deepseek.com'],
    defaultModel: 'deepseek-chat',
    envKey: 'DEEPSEEK_API_KEY'
  },
  qwen: {
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    allowed: ['https://dashscope.aliyuncs.com/compatible-mode/v1'],
    defaultModel: 'qwen-plus',
    envKey: 'DASHSCOPE_API_KEY'
  },
  zhipu: {
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    allowed: ['https://open.bigmodel.cn/api/paas/v4'],
    defaultModel: 'glm-4-flash',
    envKey: 'ZHIPU_API_KEY'
  },
  siliconflow: {
    baseUrl: 'https://api.siliconflow.cn/v1',
    allowed: ['https://api.siliconflow.cn/v1'],
    defaultModel: 'deepseek-ai/DeepSeek-V3',
    envKey: 'SILICONFLOW_API_KEY'
  },
  openrouter: {
    baseUrl: 'https://openrouter.ai/api/v1',
    allowed: ['https://openrouter.ai/api/v1'],
    defaultModel: 'google/gemini-2.5-flash',
    envKey: 'OPENROUTER_API_KEY'
  },
  groq: {
    baseUrl: 'https://api.groq.com/openai/v1',
    allowed: ['https://api.groq.com/openai/v1'],
    defaultModel: 'llama-3.3-70b-versatile',
    envKey: 'GROQ_API_KEY'
  }
};

function fail(message, status = 400) { return Object.assign(new Error(message), { status }); }

function parseBody(req) {
  try { return typeof req.body === 'object' && req.body ? req.body : JSON.parse(req.body || '{}'); }
  catch { throw fail('请求必须是有效 JSON'); }
}

function authorize(req) {
  const secret = process.env.APP_ACCESS_TOKEN;
  if (!secret) return;
  const supplied = Buffer.from(req.headers.authorization || '');
  const expected = Buffer.from(`Bearer ${secret}`);
  if (supplied.length !== expected.length || !timingSafeEqual(supplied, expected)) throw fail('访问令牌无效', 401);
}

function resolve(body) {
  const rawProvider = typeof body.provider === 'string' ? body.provider.toLowerCase() : 'kimi';
  const provider = Object.prototype.hasOwnProperty.call(PROVIDERS, rawProvider) ? rawProvider : 'kimi';
  const spec = PROVIDERS[provider];

  let base = body.baseUrl || spec.baseUrl;
  let key = typeof body.apiKey === 'string' ? body.apiKey.trim() : '';
  if (provider === 'kimi' && key.startsWith('sk-kimi-')) base = 'https://api.kimi.com/coding/v1';

  let url;
  try { url = new URL(base); } catch { throw fail('接口地址无效'); }
  base = url.href.replace(/\/$/, '');

  const allAllowed = Object.values(PROVIDERS).flatMap(p => p.allowed);
  if (!allAllowed.includes(base) || url.username || url.password || url.search || url.hash) {
    throw fail('仅支持设置页列出的官方 HTTPS 接口');
  }
  if (!spec.allowed.includes(base)) {
    throw fail('服务商与接口地址不匹配');
  }

  // Shared server credentials are never available to anonymous clients.
  if (!key && process.env.APP_ACCESS_TOKEN && spec.envKey) {
    key = process.env[spec.envKey] || '';
  }
  if (!key) throw fail('请填写 API Key');

  const coding = provider === 'kimi' && base === 'https://api.kimi.com/coding/v1';
  const requestedModel = coding && (!body.model || /^(moonshot-|kimi-k2-)/.test(body.model))
    ? 'kimi-for-coding'
    : (typeof body.model === 'string' ? body.model.trim() : '');
  const model = requestedModel || (coding ? 'kimi-for-coding' : spec.defaultModel);
  if (!model) throw fail('请从模型列表选择模型');

  return {
    provider,
    base,
    model,
    coding,
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${key}` }
  };
}

function prepare(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') throw fail('Method not allowed', 405);
  authorize(req);
  const body = parseBody(req);
  if (Buffer.byteLength(JSON.stringify(body)) > 1000000) throw fail('请求过大，请缩小文档范围', 413);
  return body;
}

function lifecycle(res) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 55000);
  const close = () => { if (!res.writableEnded) controller.abort(); };
  res.on('close', close);
  return { signal: controller.signal, cleanup() { clearTimeout(timer); res.off('close', close); } };
}

module.exports = { PROVIDERS, fail, resolve, prepare, lifecycle };
