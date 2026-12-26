// (Browser version.) Translates the app's Anthropic-style "Messages" requests into Google Gemini generateContent calls,
// and translates the answers back, so the app itself does not need to know which AI service is behind it.

const DEFAULT_MODEL = 'gemini-3.5-flash';
const DEFAULT_FALLBACK = 'gemini-3.1-flash-lite';
const BASE = 'https://generativelanguage.googleapis.com/v1beta';
// Gemini counts its internal "thinking" tokens against the output limit, so a small limit can
// leave nothing for the answer. The app asks for 4000 or so; we raise the floor.
const MIN_OUTPUT_TOKENS = 16384;

class AdapterError extends Error {
  constructor(status, type, message) { super(message); this.status = status; this.type = type; }
}

function geminiDefaults() { return { model: DEFAULT_MODEL, fallbackModel: DEFAULT_FALLBACK }; }

function blockText(content) {
  if (typeof content === 'string') return content;
  if (!Array.isArray(content)) return '';
  return content.filter(b => b && b.type === 'text').map(b => b.text).join('');
}

function toGeminiRequest(body, opts = {}) {
  const messages = Array.isArray(body.messages) ? body.messages : [];
  const contents = messages.map(m => ({ role: m.role === 'assistant' ? 'model' : 'user', parts: [{ text: blockText(m.content) }] }));
  const system = typeof body.system === 'string' ? body.system : blockText(body.system);
  const model = opts.model || DEFAULT_MODEL;
  const gen = { maxOutputTokens: Math.max(Number(body.max_tokens) || 0, MIN_OUTPUT_TOKENS) };
  // Google advises leaving temperature alone for Gemini 3.x models.
  if (typeof body.temperature === 'number' && !/gemini-3/i.test(model)) gen.temperature = body.temperature;
  if (opts.thinkingLevel) gen.thinkingConfig = { thinkingLevel: opts.thinkingLevel };
  const req = { contents, generationConfig: gen };
  if (system) req.systemInstruction = { parts: [{ text: system }] };
  if (opts.safety === 'relaxed') {
    req.safetySettings = ['HARM_CATEGORY_HARASSMENT', 'HARM_CATEGORY_HATE_SPEECH', 'HARM_CATEGORY_SEXUALLY_EXPLICIT', 'HARM_CATEGORY_DANGEROUS_CONTENT']
      .map(category => ({ category, threshold: 'BLOCK_ONLY_HIGH' }));
  }
  return req;
}

function fromGeminiResponse(data, model) {
  const fb = data && data.promptFeedback;
  if (fb && fb.blockReason) {
    throw new AdapterError(400, 'invalid_request_error', `Google blocked this request (${fb.blockReason}). Interview transcripts about sensitive topics can trigger this. Set GEMINI_SAFETY=relaxed in the .env file and restart, or use PROVIDER=anthropic.`);
  }
  const cand = data && data.candidates && data.candidates[0];
  if (!cand) throw new AdapterError(502, 'api_error', 'Gemini returned no answer.');
  const parts = (cand.content && cand.content.parts) || [];
  const text = parts.filter(p => typeof p.text === 'string' && !p.thought).map(p => p.text).join('');
  if (!text.trim() && cand.finishReason === 'SAFETY') {
    throw new AdapterError(400, 'invalid_request_error', 'Google stopped the answer for safety reasons. Set GEMINI_SAFETY=relaxed in the .env file and restart, or use PROVIDER=anthropic.');
  }
  const u = data.usageMetadata || {};
  return {
    id: 'gemini-' + Date.now().toString(36),
    type: 'message',
    role: 'assistant',
    model: data.modelVersion || model,
    content: [{ type: 'text', text }],
    stop_reason: cand.finishReason === 'MAX_TOKENS' ? 'max_tokens' : 'end_turn',
    usage: { input_tokens: u.promptTokenCount || 0, output_tokens: (u.candidatesTokenCount || 0) + (u.thoughtsTokenCount || 0) },
  };
}

function retryDelaySeconds(err) {
  const details = (err && err.details) || [];
  for (const d of details) {
    if (d && /RetryInfo/.test(d['@type'] || '') && d.retryDelay) {
      const m = /([\d.]+)s/.exec(String(d.retryDelay));
      if (m) return Math.ceil(Number(m[1]));
    }
  }
  const m = /retry in ([\d.]+)s/i.exec((err && err.message) || '');
  return m ? Math.ceil(Number(m[1])) : null;
}

function isDailyQuota(err) {
  const details = (err && err.details) || [];
  for (const d of details) {
    for (const v of (d && d.violations) || []) if (/PerDay/i.test(v.quotaId || '')) return true;
  }
  return /per day|daily/i.test((err && err.message) || '');
}

function mapError(status, payload) {
  const err = (payload && payload.error) || {};
  const msg = err.message || `Gemini returned HTTP ${status}`;
  if (status === 401 || status === 403 || /API key not valid|API_KEY_INVALID|PERMISSION_DENIED/i.test(msg + (err.status || ''))) {
    return new AdapterError(401, 'authentication_error', `Google rejected the API key (${msg}). Check GEMINI_API_KEY in the .env file.`);
  }
  if (status === 400 && /API key/i.test(msg)) return new AdapterError(401, 'authentication_error', `Google rejected the API key (${msg}). Check GEMINI_API_KEY in the .env file.`);
  if (status === 429) {
    if (isDailyQuota(err)) return new AdapterError(402, 'quota_exhausted', 'The free Gemini quota for today is used up. Analysis stops here and finished work is kept. Try again tomorrow (the quota resets daily), or switch PROVIDER in the .env file.');
    return new AdapterError(429, 'rate_limit_error', 'Gemini is rate limiting requests (too many per minute). ' + msg);
  }
  if (status === 404) return new AdapterError(404, 'not_found_error', msg);
  if (status >= 500) return new AdapterError(status, 'overloaded_error', 'Gemini is busy or unavailable: ' + msg);
  return new AdapterError(status === 400 ? 400 : status, 'invalid_request_error', msg);
}

const realSleep = ms => new Promise(r => setTimeout(r, ms));

async function callGemini({ apiKey, model, fallbackModel, body, thinkingLevel, safety, maxWaitSeconds = 60, fetchImpl = fetch, sleep = realSleep, base = BASE }) {
  if (!apiKey) throw new AdapterError(401, 'authentication_error', 'No API key is set. Open the .env file in the app folder, add GEMINI_API_KEY=your-key, save it, and restart the app.');
  let current = model || DEFAULT_MODEL;
  let useThinking = thinkingLevel;
  let triedFallback = false;
  let waits = 0, busy = 0;
  for (let guard = 0; guard < 12; guard++) {
    const req = toGeminiRequest(body, { model: current, thinkingLevel: useThinking, safety });
    let resp;
    try {
      resp = await fetchImpl(`${base}/models/${current}:generateContent`, { method: 'POST', headers: { 'content-type': 'application/json', 'x-goog-api-key': apiKey }, body: JSON.stringify(req) });
    } catch (e) {
      throw new AdapterError(502, 'network_error', 'Could not reach Google: ' + ((e.cause && e.cause.code) || e.message));
    }
    const text = await resp.text();
    let payload = null; try { payload = JSON.parse(text); } catch { /* not JSON */ }
    if (resp.ok) return fromGeminiResponse(payload || {}, current);

    const err = (payload && payload.error) || {};
    const mapped = mapError(resp.status, payload);
    if (resp.status === 429 && mapped.type === 'rate_limit_error' && waits < 2) {
      const wait = retryDelaySeconds(err) || 15;
      if (wait <= maxWaitSeconds) { waits++; await sleep(wait * 1000 + 250); continue; }
    }
    if (resp.status >= 500 && busy < 2) { busy++; await sleep(1500 * busy); continue; }
    if (resp.status === 404 && !triedFallback && fallbackModel && fallbackModel !== current) { triedFallback = true; current = fallbackModel; continue; }
    if (resp.status === 400 && useThinking && /thinking/i.test(err.message || '')) { useThinking = undefined; continue; }
    throw mapped;
  }
  throw new AdapterError(502, 'api_error', 'Gemini did not give a usable answer after several attempts.');
}

async function listModels({ apiKey, fetchImpl = fetch, base = BASE }) {
  const r = await fetchImpl(`${base}/models?pageSize=200`, { headers: { 'x-goog-api-key': apiKey } });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw mapError(r.status, j);
  return (j.models || []).map(m => String(m.name || '').replace(/^models\//, '')).filter(Boolean);
}

export { toGeminiRequest, fromGeminiResponse, callGemini, listModels, mapError, AdapterError, geminiDefaults, MIN_OUTPUT_TOKENS };
