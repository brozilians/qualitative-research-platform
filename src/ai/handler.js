// Handles the app's AI requests entirely inside the browser. No server is involved:
// the request goes from this page straight to Google (or Anthropic) with the key the user typed in.
import { callGemini, AdapterError, geminiDefaults } from './gemini.js';

export const SETTINGS_KEY = 'qrp_ai_settings';
export const DEFAULT_SETTINGS = { provider: 'gemini', geminiKey: '', geminiModel: '', geminiSafety: 'default', anthropicKey: '', anthropicModel: 'claude-sonnet-5-5' };

export function readSettings(storage) {
  try { return { ...DEFAULT_SETTINGS, ...JSON.parse(storage.getItem(SETTINGS_KEY) || '{}') }; } catch { return { ...DEFAULT_SETTINGS }; }
}
export function writeSettings(storage, s) { storage.setItem(SETTINGS_KEY, JSON.stringify({ ...DEFAULT_SETTINGS, ...s })); }
export function hasKey(s) { return !!((s.provider === 'anthropic' ? s.anthropicKey : s.geminiKey) || '').trim(); }

const reply = (status, obj) => new Response(JSON.stringify(obj), { status, headers: { 'content-type': 'application/json' } });
const errReply = (status, type, message) => reply(status, { type: 'error', error: { type, message } });

// body: the app's request (Anthropic "Messages" format). Returns a Response in the same format.
export async function handleAiRequest(bodyText, settings, realFetch, opts = {}) {
  let body;
  try { body = JSON.parse(bodyText); } catch { return errReply(400, 'invalid_request_error', 'Request body must be JSON'); }
  const provider = settings.provider === 'anthropic' ? 'anthropic' : 'gemini';
  const key = ((provider === 'anthropic' ? settings.anthropicKey : settings.geminiKey) || '').trim();
  if (!key) return errReply(401, 'authentication_error', `No API key is set. Click "AI settings" at the bottom right of the page, paste your ${provider === 'anthropic' ? 'Anthropic' : 'Gemini'} key, and try again.`);

  if (provider === 'gemini') {
    const d = geminiDefaults();
    try {
      const out = await callGemini({ apiKey: key, model: (settings.geminiModel || '').trim() || d.model, fallbackModel: d.fallbackModel, body, safety: settings.geminiSafety === 'relaxed' ? 'relaxed' : 'default', fetchImpl: realFetch, sleep: opts.sleep, base: opts.base });
      return reply(200, out);
    } catch (e) {
      if (e instanceof AdapterError) return errReply(e.status, e.type, e.message);
      return errReply(502, 'network_error', 'Could not reach Google: ' + e.message);
    }
  }

  const model = (settings.anthropicModel || '').trim();
  const payload = model ? { ...body, model } : body;
  try {
    return await realFetch(opts.anthropicUrl || 'https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
      body: JSON.stringify(payload),
    });
  } catch (e) {
    return errReply(502, 'network_error', 'Could not reach Anthropic from the browser: ' + e.message);
  }
}

// Lets the unchanged app keep calling fetch('/api/messages', ...).
export function installFetchInterceptor(win = window) {
  const realFetch = win.fetch.bind(win);
  win.fetch = async (input, init) => {
    const url = typeof input === 'string' ? input : (input && input.url) || '';
    if (/(^|\/)api\/messages$/.test(url.split('?')[0])) {
      const text = init && typeof init.body === 'string' ? init.body : '';
      return handleAiRequest(text, readSettings(win.localStorage), realFetch);
    }
    return realFetch(input, init);
  };
}
