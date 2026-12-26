// The app was written for Claude's built-in storage (window.storage). This gives it the same interface
// using the browser's own database (IndexedDB), so a project survives closing the tab and has no 5 MB limit.
// Everything stays on this device. Clearing site data in the browser deletes it, so use 💾 Save to keep a copy.
const DB = 'qrp-projects';
const STORE = 'kv';
let banner = null;
let dbPromise = null;
const memory = new Map(); // used only if the browser blocks IndexedDB (for example some private windows)
let useMemory = false;

function showBanner(message) {
  if (!banner) {
    banner = document.createElement('div');
    banner.setAttribute('role', 'alert');
    Object.assign(banner.style, { position: 'fixed', top: '0', left: '0', right: '0', zIndex: '99999', background: '#8b1a1a', color: '#fff', padding: '0.6rem 1rem', fontFamily: 'system-ui, sans-serif', fontSize: '14px', textAlign: 'center' });
    document.body.appendChild(banner);
  }
  banner.textContent = message;
}
function clearBanner() { if (banner) { banner.remove(); banner = null; } }

function open() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      if (!window.indexedDB) return reject(new Error('IndexedDB is not available'));
      const req = indexedDB.open(DB, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('Could not open browser storage'));
      req.onblocked = () => reject(new Error('Browser storage is blocked by another tab'));
    }).catch(e => { useMemory = true; showBanner('This browser is blocking saved storage, so your work will NOT be kept when you close the tab. Use 💾 Save in the app header to download your project. (' + e.message + ')'); throw e; });
  }
  return dbPromise;
}
const tx = (db, mode, fn) => new Promise((resolve, reject) => {
  const t = db.transaction(STORE, mode); const r = fn(t.objectStore(STORE));
  t.oncomplete = () => resolve(r && 'result' in r ? r.result : undefined);
  t.onerror = () => reject(t.error); t.onabort = () => reject(t.error || new Error('Save was cancelled'));
});

async function db() { try { return await open(); } catch { return null; } }

try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch { /* optional */ }

window.storage = {
  async get(key) {
    const d = await db();
    const value = d ? await tx(d, 'readonly', s => s.get(key)) : memory.get(key);
    if (value === undefined) throw new Error(`Key not found: ${key}`);
    return { key, value };
  },
  async set(key, value) {
    const d = await db();
    try {
      if (d) await tx(d, 'readwrite', s => s.put(value, key)); else memory.set(key, value);
      if (!useMemory) clearBanner();
      return { key, value };
    } catch (e) {
      showBanner(`Your latest changes could not be saved in the browser (${e && e.message ? e.message : 'storage full or blocked'}). Use 💾 Save in the app header to download a copy now.`);
      throw e;
    }
  },
  async delete(key) {
    const d = await db();
    if (d) await tx(d, 'readwrite', s => s.delete(key)); else memory.delete(key);
    return { key, deleted: true };
  },
  async list(prefix = '') {
    const d = await db();
    const all = d ? await tx(d, 'readonly', s => s.getAllKeys()) : [...memory.keys()];
    return { keys: all.filter(k => String(k).startsWith(prefix)), prefix };
  },
};
