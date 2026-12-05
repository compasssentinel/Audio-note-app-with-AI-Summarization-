// IndexedDB storage for meetings (audio + transcript + draft) and settings.
const DB_NAME = 'audio-notes';
const DB_VERSION = 1;
let dbp;

function db() {
  if (!dbp) {
    dbp = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const d = req.result;
        if (!d.objectStoreNames.contains('meetings')) d.createObjectStore('meetings', { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbp;
}

function tx(mode, fn) {
  return db().then(
    (d) =>
      new Promise((resolve, reject) => {
        const t = d.transaction('meetings', mode);
        const store = t.objectStore('meetings');
        const result = fn(store);
        t.oncomplete = () => resolve(result && 'result' in result ? result.result : undefined);
        t.onerror = () => reject(t.error);
        t.onabort = () => reject(t.error);
      }),
  );
}

export const meetings = {
  all: () => tx('readonly', (s) => s.getAll()).then((list) => (list || []).sort((a, b) => b.createdAt - a.createdAt)),
  get: (id) => tx('readonly', (s) => s.get(id)),
  put: (m) => tx('readwrite', (s) => s.put({ ...m, updatedAt: Date.now() })),
  remove: (id) => tx('readwrite', (s) => s.delete(id)),
};

const SETTINGS_KEY = 'audio-notes-settings';
export const DEFAULT_SETTINGS = {
  assemblyKey: '',
  anthropicKey: '',
  assemblyBase: 'https://api.assemblyai.com',
  language: 'en',
  model: 'claude-opus-5-5',
  yourName: '',
};

export function loadSettings() {
  try {
    return { ...DEFAULT_SETTINGS, ...JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}') };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export function saveSettings(s) {
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(s));
}
