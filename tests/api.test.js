const test = require('node:test');
const assert = require('node:assert/strict');
const { EventEmitter } = require('node:events');
const chat = require('../api/chat');
function response() {
  const res = new EventEmitter(); res.headers = {}; res.setHeader = (key,value) => res.headers[key] = value;
  res.status = status => { res.statusCode = status; return res; };
  res.json = body => { res.body = body; res.writableEnded = true; }; return res;
}
test('Responses payload uses selected model, no storage and structured review', async () => {
  const old = global.fetch;
  global.fetch = async (url, opts) => {
    assert.equal(url, 'https://api.openai.com/v1/responses'); assert.equal(opts.redirect, 'error');
    const payload = JSON.parse(opts.body);
    assert.equal(payload.model, 'chosen'); assert.equal(payload.store, false); assert.equal(payload.temperature, undefined);
    assert.equal(payload.text.format.strict, true);
    return { ok: true, json: async () => ({ status: 'completed', output: [{ content: [{ type: 'output_text', text: '{"suggestions":[]}' }] }] }) };
  };
  try {
    const res = response(); await chat({ method: 'POST', headers: {}, body: { provider: 'openai', apiKey: 'test', model: 'chosen', review: true, stream: false, messages: [{ role: 'user', content: 'test' }] } }, res);
    assert.equal(res.statusCode, 200); assert.equal(res.body.content, '{"suggestions":[]}');
  } finally { global.fetch = old; }
});
test('anonymous requests cannot consume server keys; access token protects server key', async () => {
  const old = { token: process.env.APP_ACCESS_TOKEN, key: process.env.MOONSHOT_API_KEY };
  process.env.MOONSHOT_API_KEY = 'server-test'; delete process.env.APP_ACCESS_TOKEN;
  try {
    let res = response(); await chat({ method: 'POST', headers: {}, body: { messages: [{ role: 'user', content: 'test' }] } },res); assert.equal(res.statusCode, 400);
    process.env.APP_ACCESS_TOKEN = 'private';
    res = response(); await chat({ method: 'POST', headers: {}, body: {} }, res); assert.equal(res.statusCode, 401);
  } finally {
    for (const [key, value] of [['APP_ACCESS_TOKEN', old.token], ['MOONSHOT_API_KEY', old.key]]) { if (value === undefined) delete process.env[key]; else process.env[key] = value; }
  }
});
test('Gemini and DeepSeek route through OpenAI-compatible chat/completions', async () => {
  const old = global.fetch;
  const calls = [];
  global.fetch = async (url, opts) => {
    calls.push({ url, body: JSON.parse(opts.body) });
    return { ok: true, json: async () => ({ choices: [{ finish_reason: 'stop', message: { content: 'ok' } }] }) };
  };
  try {
    const res1 = response();
    await chat({ method: 'POST', headers: {}, body: { provider: 'gemini', apiKey: 'g-test', stream: false, messages: [{ role: 'user', content: 'hi' }] } }, res1);
    assert.equal(res1.statusCode, 200);
    assert.equal(calls[0].url, 'https://generativelanguage.googleapis.com/v1beta/openai/chat/completions');
    assert.equal(calls[0].body.model, 'gemini-2.5-flash');

    const res2 = response();
    await chat({ method: 'POST', headers: {}, body: { provider: 'deepseek', apiKey: 'ds-test', stream: false, messages: [{ role: 'user', content: 'hi' }] } }, res2);
    assert.equal(res2.statusCode, 200);
    assert.equal(calls[1].url, 'https://api.deepseek.com/v1/chat/completions');
    assert.equal(calls[1].body.model, 'deepseek-chat');
  } finally { global.fetch = old; }
});
