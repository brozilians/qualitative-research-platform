import { useEffect, useState } from 'react';
import { readSettings, writeSettings, hasKey, handleAiRequest } from './handler.js';

const box = { position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.45)', zIndex: 9998, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '1rem' };
const card = { background: '#fff', borderRadius: 12, maxWidth: 520, width: '100%', maxHeight: '90vh', overflow: 'auto', padding: '1.4rem 1.5rem', fontFamily: "'DM Sans', system-ui, sans-serif", color: '#1f2933', boxShadow: '0 12px 40px rgba(0,0,0,0.3)' };
const lbl = { display: 'block', fontSize: '0.8rem', fontWeight: 600, margin: '0.9rem 0 0.25rem' };
const inp = { width: '100%', boxSizing: 'border-box', padding: '0.55rem 0.7rem', border: '1px solid #cfc9bf', borderRadius: 8, fontSize: '0.9rem' };
const btn = (primary) => ({ background: primary ? '#1A5C9E' : 'transparent', color: primary ? '#fff' : '#1A5C9E', border: '1px solid #1A5C9E', borderRadius: 8, padding: '0.55rem 1rem', fontSize: '0.88rem', cursor: 'pointer' });

export default function SettingsPanel() {
  const [s, setS] = useState(() => readSettings(localStorage));
  const [open, setOpen] = useState(false); // opens only when the user clicks the button
  const [test, setTest] = useState('');
  const set = (k, v) => setS(prev => ({ ...prev, [k]: v }));
  useEffect(() => { const h = () => setOpen(true); window.addEventListener('qrp-open-ai-settings', h); return () => window.removeEventListener('qrp-open-ai-settings', h); }, []);

  const save = () => { try { writeSettings(localStorage, s); } catch { /* storage blocked */ } setOpen(false); setTest(''); };
  const runTest = async () => {
    setTest('Testing…');
    const r = await handleAiRequest(JSON.stringify({ max_tokens: 200, messages: [{ role: 'user', content: 'Reply with the single word: ready' }] }), s, window.fetch.__real || fetch);
    const j = await r.json().catch(() => ({}));
    setTest(r.ok ? `Works. ${j.model || ''} answered.` : `Failed: ${(j.error && j.error.message) || 'HTTP ' + r.status}`);
  };
  const g = s.provider !== 'anthropic';

  return (<>
    <button onClick={() => setOpen(true)} title="Choose the AI service and paste your key" style={{ position: 'fixed', right: 14, bottom: 14, zIndex: 9997, ...btn(!hasKey(s)), boxShadow: '0 2px 10px rgba(0,0,0,0.2)', background: hasKey(s) ? '#fff' : '#1A5C9E' }}>🔑 AI settings{hasKey(s) ? '' : ' (needed)'}</button>
    {open && <div style={box} onClick={e => { if (e.target === e.currentTarget && hasKey(s)) setOpen(false); }}><div style={card}>
      <h2 style={{ margin: 0, fontSize: '1.15rem' }}>AI settings</h2>
      <p style={{ fontSize: '0.84rem', lineHeight: 1.5, color: '#52606d' }}>This site has no server. Your key stays in this browser, and your transcripts go from this page straight to the AI service you pick. Nothing passes through anyone else.</p>
      <label style={lbl}>AI service</label>
      <select value={g ? 'gemini' : 'anthropic'} onChange={e => set('provider', e.target.value)} style={inp}>
        <option value="gemini">Google Gemini (free tier available)</option>
        <option value="anthropic">Anthropic Claude (paid)</option>
      </select>
      {g ? <>
        <label style={lbl}>Gemini API key</label>
        <input type="password" autoComplete="off" value={s.geminiKey} onChange={e => set('geminiKey', e.target.value)} placeholder="Paste your key" style={inp} />
        <div style={{ fontSize: '0.78rem', marginTop: 4 }}>Free key: <a href="https://aistudio.google.com/apikey" target="_blank" rel="noreferrer">aistudio.google.com/apikey</a></div>
        <label style={lbl}>Model (optional, leave empty for the default)</label>
        <input value={s.geminiModel} onChange={e => set('geminiModel', e.target.value)} placeholder="gemini-3.5-flash" style={inp} />
        <label style={{ ...lbl, fontWeight: 400, display: 'flex', gap: 8, alignItems: 'center' }}><input type="checkbox" checked={s.geminiSafety === 'relaxed'} onChange={e => set('geminiSafety', e.target.checked ? 'relaxed' : 'default')} /> Relax Google's safety filter (try this if sensitive interviews get blocked)</label>
      </> : <>
        <label style={lbl}>Anthropic API key</label>
        <input type="password" autoComplete="off" value={s.anthropicKey} onChange={e => set('anthropicKey', e.target.value)} placeholder="sk-ant-..." style={inp} />
        <label style={lbl}>Model</label>
        <input value={s.anthropicModel} onChange={e => set('anthropicModel', e.target.value)} placeholder="claude-sonnet-5-5" style={inp} />
      </>}
      <p style={{ fontSize: '0.78rem', lineHeight: 1.5, color: '#52606d', marginTop: '1rem' }}>Use this only on your own device. Anyone who can open this browser profile can read the saved key. Your projects are saved in this browser too, so press 💾 Save in the app header now and then to keep a file copy: clearing browser data would delete them.</p>
      <p style={{ fontSize: '0.78rem', lineHeight: 1.5, color: '#52606d' }}>Check with your institution that the service you choose is acceptable for your data. The 🔒 Privacy panel on the Participants tab can remove names first.</p>
      <div style={{ display: 'flex', gap: 8, marginTop: '0.8rem', flexWrap: 'wrap', alignItems: 'center' }}>
        <button style={btn(true)} onClick={save}>Save</button>
        <button style={btn(false)} onClick={runTest}>Test key</button>
        {hasKey(s) && <button style={{ ...btn(false), border: 'none' }} onClick={() => { setS(readSettings(localStorage)); setOpen(false); }}>Cancel</button>}
      </div>
      {test && <div style={{ marginTop: 10, fontSize: '0.84rem' }}>{test}</div>}
    </div></div>}
  </>);
}
