// Platform layer. Desktop (Tauri): Rust commands. Browser: File System Access API where it exists
// (Chrome, Edge), <input type=file> + download elsewhere (Firefox, Safari); app data and file
// handles live in IndexedDB. Nothing here ever uses the network.

export const isTauri = typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;

async function invoke(cmd: string, args?: any, opts?: any): Promise<unknown> {
  const { invoke: inv } = await import('@tauri-apps/api/core');
  return inv(cmd, args, opts);
}

const w = globalThis as any;
/** True when the browser can open and save real files in place (Chrome, Edge). */
export const hasFSA = !isTauri && typeof w.showOpenFilePicker === 'function' && typeof w.showSaveFilePicker === 'function';

// ---- tiny IndexedDB key/value store (browser only) ----
let dbPromise: Promise<IDBDatabase> | null = null;
function db(): Promise<IDBDatabase> {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const r = indexedDB.open('pagely', 1);
      r.onupgradeneeded = () => {
        r.result.createObjectStore('data');
        r.result.createObjectStore('handles');
      };
      r.onsuccess = () => resolve(r.result);
      r.onerror = () => reject(r.error);
    });
  }
  return dbPromise;
}
async function idb<T>(store: 'data' | 'handles', mode: IDBTransactionMode, f: (s: IDBObjectStore) => IDBRequest): Promise<T> {
  const d = await db();
  return new Promise((resolve, reject) => {
    const tx = d.transaction(store, mode);
    const req = f(tx.objectStore(store));
    tx.oncomplete = () => resolve(req.result as T);
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

export interface FileFilter {
  name: string;
  extensions: string[];
}

export const OPEN_FILTERS: FileFilter[] = [
  { name: 'Documents', extensions: ['docx', 'pagely', 'txt', 'md', 'html', 'htm', 'dotx', 'docm', 'dotm', 'xml'] },
  { name: 'Word Document', extensions: ['docx'] },
  { name: 'Word Template and Macro Files', extensions: ['dotx', 'docm', 'dotm'] },
  { name: 'Word XML Document', extensions: ['xml'] },
  { name: 'Pagely Document', extensions: ['pagely'] },
  { name: 'Text and Markdown', extensions: ['txt', 'md'] },
  { name: 'Web Page', extensions: ['html', 'htm'] },
];

export function baseName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path;
}
export function ext(path: string): string {
  const m = /\.([^.\\/]+)$/.exec(path);
  return m ? m[1].toLowerCase() : '';
}

// ---- file handles (browser): the document "path" is "<id>/<file name>" and maps to a handle ----
const handles = new Map<string, any>();
function register(handle: any): string {
  const path = Math.random().toString(36).slice(2, 10) + '/' + handle.name;
  handles.set(path, handle);
  void idb('handles', 'readwrite', (s) => s.put(handle, path)).catch(() => {});
  return path;
}
async function handleFor(path: string): Promise<any | null> {
  let hd = handles.get(path);
  if (!hd) {
    hd = await idb<any>('handles', 'readonly', (s) => s.get(path)).catch(() => null);
    if (hd) handles.set(path, hd);
  }
  return hd ?? null;
}
async function allow(hd: any, write: boolean): Promise<void> {
  const opt = { mode: write ? 'readwrite' : 'read' };
  if ((await hd.queryPermission?.(opt)) === 'granted') return;
  if ((await hd.requestPermission?.(opt)) !== 'granted') throw new Error('Permission to access the file was not granted.');
}
const isAbort = (e: unknown) => (e as Error)?.name === 'AbortError';

/** True when Save can write straight back to this document (no dialog). */
export function canSaveInPlace(path: string | null): boolean {
  return !!path && (isTauri || handles.has(path));
}

/** True when both paths are the same file (in the browser every pick gets its own path, so handles are compared). */
export async function isSameFile(a: string | null, b: string | null): Promise<boolean> {
  if (!a || !b) return false;
  if (isTauri) return a.replace(/\//g, '\\').toLowerCase() === b.replace(/\//g, '\\').toLowerCase();
  if (a === b) return true;
  const [x, y] = [handles.get(a), handles.get(b)];
  return !!x && !!y && (await x.isSameEntry(y).catch(() => false));
}

function accept(filters: FileFilter[]): Record<string, string[]> {
  const mime: Record<string, string> = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    pagely: 'application/json',
    txt: 'text/plain',
    md: 'text/markdown',
    html: 'text/html',
    htm: 'text/html',
    dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
    docm: 'application/vnd.ms-word.document.macroEnabled.12',
    dotm: 'application/vnd.ms-word.template.macroEnabled.12',
    xml: 'application/xml',
    odt: 'application/vnd.oasis.opendocument.text',
    rtf: 'application/rtf',
    mht: 'message/rfc822',
  };
  const out: Record<string, string[]> = {};
  for (const f of filters) for (const e of f.extensions) (out[mime[e] ?? 'application/octet-stream'] ??= []).push('.' + e);
  return out;
}

export async function pickOpen(): Promise<{ path: string } | { file: File } | null> {
  if (isTauri) {
    const { open } = await import('@tauri-apps/plugin-dialog');
    const p = await open({ multiple: false, filters: OPEN_FILTERS });
    if (!p) return null;
    return { path: typeof p === 'string' ? p : (p as any).path };
  }
  if (hasFSA) {
    try {
      const [hd] = await w.showOpenFilePicker({ multiple: false, types: [{ description: 'Documents', accept: accept([OPEN_FILTERS[0]]) }] });
      return { path: register(hd) };
    } catch (e) {
      if (isAbort(e)) return null;
      throw e;
    }
  }
  return new Promise((resolve) => {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = '.docx,.pagely,.txt,.md,.html,.htm,.dotx,.docm,.dotm,.xml';
    inp.onchange = () => resolve(inp.files && inp.files[0] ? { file: inp.files[0] } : null);
    inp.oncancel = () => resolve(null);
    inp.click();
  });
}

/** Returns a path to pass to writeBytes, or null when cancelled. Without the File System Access API it is just the suggested name (the browser downloads it). */
export async function pickSave(defaultName: string, filters: FileFilter[]): Promise<string | null> {
  if (isTauri) {
    const { save } = await import('@tauri-apps/plugin-dialog');
    const p = await save({ defaultPath: defaultName, filters });
    return p ?? null;
  }
  if (hasFSA) {
    try {
      const hd = await w.showSaveFilePicker({ suggestedName: defaultName, types: filters.map((f) => ({ description: f.name, accept: accept([f]) })) });
      return register(hd);
    } catch (e) {
      if (isAbort(e)) return null;
      throw e;
    }
  }
  return defaultName;
}

export async function readBytes(path: string): Promise<Uint8Array> {
  if (!isTauri) {
    const hd = await handleFor(path);
    if (!hd) throw new Error('This file is no longer available. Use Open to pick it again.');
    await allow(hd, false);
    return new Uint8Array(await (await hd.getFile()).arrayBuffer());
  }
  const buf = (await invoke('read_file', { path })) as ArrayBuffer;
  return new Uint8Array(buf);
}

export async function writeBytes(path: string, bytes: Uint8Array): Promise<void> {
  if (isTauri) {
    await invoke('write_file', bytes, { headers: { path: encodeURIComponent(path) } });
    return;
  }
  const hd = handles.get(path) ?? (hasFSA ? await handleFor(path) : null);
  if (hd) {
    await allow(hd, true);
    const ws = await hd.createWritable();
    try {
      await ws.write(bytes);
    } finally {
      await ws.close();
    }
    return;
  }
  const blob = new Blob([bytes as BlobPart]);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = baseName(path);
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

export async function fileExists(path: string): Promise<boolean> {
  if (!isTauri) return handles.has(path);
  try {
    return (await invoke('path_exists', { path })) as boolean;
  } catch {
    return false;
  }
}

export async function cliFile(): Promise<string | null> {
  if (!isTauri) return null;
  try {
    return ((await invoke('cli_file')) as string | null) ?? null;
  } catch {
    return null;
  }
}

// ---- app data (autosave recovery) ----
export async function dataWrite(name: string, text: string): Promise<void> {
  if (!isTauri) {
    await idb('data', 'readwrite', (s) => s.put(text, name));
    return;
  }
  await invoke('data_write', new TextEncoder().encode(text), { headers: { name } });
}
export async function dataRead(name: string): Promise<string | null> {
  if (!isTauri) {
    try {
      return (await idb<string | undefined>('data', 'readonly', (s) => s.get(name))) ?? null;
    } catch {
      return null;
    }
  }
  try {
    if (!((await invoke('data_exists', { name })) as boolean)) return null;
    const buf = (await invoke('data_read', { name })) as ArrayBuffer;
    return new TextDecoder().decode(new Uint8Array(buf));
  } catch {
    return null;
  }
}
export async function dataDelete(name: string): Promise<void> {
  if (!isTauri) {
    await idb('data', 'readwrite', (s) => s.delete(name)).catch(() => {});
    return;
  }
  try {
    await invoke('data_delete', { name });
  } catch {
    /* ignore */
  }
}

// ---- recent files (browser: only where a saved handle can reopen the file) ----
export interface Recent {
  path: string;
  name: string;
  time: number;
}
const recentWorks = isTauri || hasFSA;
export function loadRecent(): Recent[] {
  if (!recentWorks) return [];
  try {
    const v: unknown = JSON.parse(localStorage.getItem('pagely.recent') ?? '[]');
    if (!Array.isArray(v)) return [];
    return v.filter((r): r is Recent => !!r && typeof r.path === 'string').map((r) => ({ path: r.path, name: typeof r.name === 'string' ? r.name : baseName(r.path), time: typeof r.time === 'number' ? r.time : 0 }));
  } catch {
    return [];
  }
}
export function pushRecent(path: string): void {
  if (!recentWorks) return;
  try {
    const list = loadRecent().filter((r) => r.path !== path);
    list.unshift({ path, name: baseName(path), time: Date.now() });
    if (!isTauri) for (const r of list.slice(12)) void idb('handles', 'readwrite', (s) => s.delete(r.path)).catch(() => {});
    localStorage.setItem('pagely.recent', JSON.stringify(list.slice(0, 12)));
  } catch {
    /* ignore */
  }
}
export function removeRecent(path: string): void {
  if (!isTauri) {
    handles.delete(path);
    void idb('handles', 'readwrite', (s) => s.delete(path)).catch(() => {});
  }
  try {
    localStorage.setItem('pagely.recent', JSON.stringify(loadRecent().filter((r) => r.path !== path)));
  } catch {
    /* ignore */
  }
}
