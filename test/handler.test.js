import test from 'node:test';
import assert from 'node:assert/strict';
import { handleAiRequest, readSettings, writeSettings, hasKey, installFetchInterceptor } from '../src/ai/handler.js';
import { toGeminiRequest, fromGeminiResponse, callGemini, AdapterError } from '../src/ai/gemini.js';

const noSleep = async () => {};
const jsonRes = (status, obj) => new Response(JSON.stringify(obj), { status, headers: { 'content-type': 'application/json' } });
const ok = text => jsonRes(200, { candidates: [{ content: { parts: [{ text }] }, finishReason: 'STOP' }], modelVersion: 'gemini-3.5-flash' });
const body = JSON.stringify({ model: 'claude-sonnet-4-20250514', max_tokens: 4000, temperature: 0, messages: [{ role: 'user', content: 'hi' }] });
const memStore = () => { const m = new Map(); return { getItem: k => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)) }; };

test('request translation: token floor, no temperature for Gemini 3, system prompt', () => {
  const r = toGeminiRequest({ system: 's', max_tokens: 4000, temperature: 0, messages: [{ role: 'user', content: 'x' }, { role: 'assistant', content: 'y' }] }, { model: 'gemini-3.5-flash' });
  assert.equal(r.generationConfig.maxOutputTokens, 16384);
  assert.equal(r.generationConfig.temperature, undefined);
  assert.deepEqual(r.contents.map(c => c.role), ['user', 'model']);
  assert.equal(r.systemInstruction.parts[0].text, 's');
});

test('response translation skips thought parts and flags truncation', () => {
  const o = fromGeminiResponse({ candidates: [{ content: { parts: [{ text: 'hidden', thought: true }, { text: 'A' }] }, finishReason: 'MAX_TOKENS' }] }, 'm');
  assert.equal(o.content[0].text, 'A'); assert.equal(o.stop_reason, 'max_tokens');
});

test('missing key gives a message that points at the settings button', async () => {
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: '' }, async () => { throw new Error('should not be called'); });
  const j = await r.json();
  assert.equal(r.status, 401); assert.match(j.error.message, /AI settings/);
});

test('gemini: key sent in a header only, model from settings, Anthropic-style answer', async () => {
  const seen = [];
  const f = async (url, init) => { seen.push({ url, init }); return ok('[{"a":1}]'); };
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: ' KEY ', geminiModel: 'gemini-x' }, f, { sleep: noSleep });
  const j = await r.json();
  assert.equal(r.status, 200); assert.equal(j.content[0].text, '[{"a":1}]');
  assert.ok(seen[0].url.includes('/models/gemini-x:generateContent'));
  assert.ok(!seen[0].url.includes('KEY'));
  assert.equal(seen[0].init.headers['x-goog-api-key'], 'KEY');
});

test('daily quota becomes a 402 error object that mentions quota, and is not retried', async () => {
  let calls = 0;
  const f = async () => { calls++; return jsonRes(429, { error: { code: 429, message: 'Quota exceeded', details: [{ violations: [{ quotaId: 'GenerateRequestsPerDayPerProjectPerModel-FreeTier' }] }] } }); };
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: 'k' }, f, { sleep: noSleep });
  const j = await r.json();
  assert.equal(r.status, 402); assert.equal(j.type, 'error'); assert.match(j.error.message, /quota/i); assert.equal(calls, 1);
});

test('per-minute limit waits for retryDelay then succeeds', async () => {
  let n = 0; const waits = [];
  const f = async () => (++n === 1 ? jsonRes(429, { error: { code: 429, message: 'slow', details: [{ '@type': 'type.googleapis.com/google.rpc.RetryInfo', retryDelay: '7s' }] } }) : ok('fine'));
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: 'k' }, f, { sleep: async ms => waits.push(ms) });
  assert.equal((await r.json()).content[0].text, 'fine'); assert.ok(waits[0] >= 7000 && waits[0] < 8000);
});

test('rejected key reads as an API key problem', async () => {
  const f = async () => jsonRes(400, { error: { code: 400, message: 'API key not valid. Please pass a valid API key.' } });
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: 'bad' }, f, { sleep: noSleep });
  assert.equal(r.status, 401); assert.match((await r.json()).error.message, /API key/);
});

test('a network failure becomes a readable 502', async () => {
  const f = async () => { throw new TypeError('Failed to fetch'); };
  const r = await handleAiRequest(body, { provider: 'gemini', geminiKey: 'k' }, f, { sleep: noSleep });
  assert.equal(r.status, 502); assert.match((await r.json()).error.message, /reach Google/);
});

test('anthropic path: browser-access header, key header, model override, response passed through', async () => {
  const seen = [];
  const f = async (url, init) => { seen.push({ url, init }); return jsonRes(200, { content: [{ type: 'text', text: 'claude' }], model: 'claude-sonnet-5-5' }); };
  const r = await handleAiRequest(body, { provider: 'anthropic', anthropicKey: 'sk-1', anthropicModel: 'claude-sonnet-5-5' }, f);
  assert.equal((await r.json()).content[0].text, 'claude');
  assert.equal(seen[0].init.headers['x-api-key'], 'sk-1');
  assert.equal(seen[0].init.headers['anthropic-dangerous-direct-browser-access'], 'true');
  assert.equal(JSON.parse(seen[0].init.body).model, 'claude-sonnet-5-5');
});

test('settings round trip and hasKey', () => {
  const st = memStore();
  assert.equal(hasKey(readSettings(st)), false);
  writeSettings(st, { provider: 'gemini', geminiKey: 'abc' });
  assert.equal(readSettings(st).geminiKey, 'abc'); assert.equal(hasKey(readSettings(st)), true);
  st.setItem('qrp_ai_settings', '{broken');
  assert.equal(readSettings(st).provider, 'gemini');
});

test('interceptor answers /api/messages and leaves other requests alone', async () => {
  const calls = [];
  const win = { localStorage: memStore(), fetch: async (u) => { calls.push(String(u)); return new Response('other'); } };
  writeSettings(win.localStorage, { provider: 'gemini', geminiKey: '' });
  installFetchInterceptor(win);
  const a = await win.fetch('/api/messages', { method: 'POST', body });
  assert.equal(a.status, 401);
  const b = await win.fetch('https://fonts.googleapis.com/css');
  assert.equal(await b.text(), 'other'); assert.deepEqual(calls, ['https://fonts.googleapis.com/css']);
});

test('callGemini safety block explains the fix', async () => {
  const f = async () => jsonRes(200, { promptFeedback: { blockReason: 'SAFETY' } });
  await assert.rejects(callGemini({ apiKey: 'k', model: 'm', body: { messages: [] }, fetchImpl: f, sleep: noSleep }), e => e instanceof AdapterError && /relax/i.test(e.message.replace('GEMINI_SAFETY=relaxed', 'relax')));
});
