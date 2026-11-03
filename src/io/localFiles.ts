// Local files and folders that refresh without being picked again. Where the browser can
// (Chrome, Edge and the desktop app's web view), MeeBI keeps a handle to the file or folder
// the person picked, in this browser only, and reads it again on Refresh, after asking once
// for permission when the browser wants that. Nothing is uploaded; the handle is not saved
// in the workbook. Elsewhere the person picks the file again, and the query keeps its steps.

type AnyHandle = FileSystemFileHandle | FileSystemDirectoryHandle;
interface PermissionHandle { queryPermission?(o: { mode: 'read' }): Promise<PermissionState>; requestPermission?(o: { mode: 'read' }): Promise<PermissionState> }
type PickerWindow = Window & {
  showOpenFilePicker?(o?: { multiple?: boolean; types?: { description: string; accept: Record<string, string[]> }[]; excludeAcceptAllOption?: boolean }): Promise<FileSystemFileHandle[]>;
  showDirectoryPicker?(o?: { mode?: 'read' }): Promise<FileSystemDirectoryHandle>;
};

const DB = 'meebi-local-sources';
const STORE = 'handles';
const win = (): PickerWindow | null => (typeof window === 'undefined' ? null : (window as PickerWindow));

/** True when picked files and folders can be read again later without picking them. */
export const canKeepLocalFiles = (): boolean => !!win()?.showOpenFilePicker && typeof indexedDB !== 'undefined';
export const canKeepLocalFolders = (): boolean => !!win()?.showDirectoryPicker && typeof indexedDB !== 'undefined';

function openDb(): Promise<IDBDatabase | null> {
  return new Promise(resolve => {
    try {
      const req = indexedDB.open(DB, 1);
      req.onupgradeneeded = () => { req.result.createObjectStore(STORE); };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch { resolve(null); }
  });
}

async function putHandle(key: string, h: AnyHandle): Promise<void> {
  const db = await openDb();
  if (!db) return;
  await new Promise<void>(resolve => {
    try { const tx = db.transaction(STORE, 'readwrite'); tx.objectStore(STORE).put(h, key); tx.oncomplete = () => resolve(); tx.onerror = () => resolve(); }
    catch { resolve(); }
  });
  db.close();
}

async function getHandle<T extends AnyHandle>(key: string): Promise<T | null> {
  if (typeof indexedDB === 'undefined') return null;
  const db = await openDb();
  if (!db) return null;
  const h = await new Promise<T | null>(resolve => {
    try { const req = db.transaction(STORE, 'readonly').objectStore(STORE).get(key); req.onsuccess = () => resolve((req.result as T) ?? null); req.onerror = () => resolve(null); }
    catch { resolve(null); }
  });
  db.close();
  return h;
}

/** Ask for read access again when the browser has forgotten it (it does between visits). */
async function readable(h: AnyHandle): Promise<boolean> {
  const p = h as unknown as PermissionHandle;
  try {
    if (!p.queryPermission || (await p.queryPermission({ mode: 'read' })) === 'granted') return true;
    return (await p.requestPermission?.({ mode: 'read' })) === 'granted';
  } catch { return false; }   // asking needs a click; a refresh started without one lands here
}

const isAbort = (e: unknown) => (e as { name?: string })?.name === 'AbortError';

/** Handles of files picked with the picker, until the query that uses them names them. */
const pickedHandles = new WeakMap<File, FileSystemFileHandle>();

/** Keep the handle of a picked file under the key its query refers to it by. */
export async function keepFileHandle(f: File, key: string): Promise<void> {
  const h = pickedHandles.get(f);
  if (h) await putHandle(`file:${key.toLowerCase()}`, h).catch(() => undefined);
}

/**
 * Let the person pick a file, keeping a handle so it can be read again on Refresh.
 * Returns undefined when this browser has no such picker (use an <input type=file>), null when cancelled.
 */
export async function pickLocalFile(accept?: string[]): Promise<File | null | undefined> {
  const w = win();
  if (!w?.showOpenFilePicker) return undefined;
  try {
    const types = accept?.length ? [{ description: 'Data files', accept: { 'application/octet-stream': accept } }] : undefined;
    const [h] = await w.showOpenFilePicker({ multiple: false, types });
    if (!h) return null;
    const f = await h.getFile();
    // kept under the name the query will use for it (see keepFileHandle): two different files
    // called sales.csv must not share one handle
    pickedHandles.set(f, h);
    return f;
  } catch (e) { if (isAbort(e)) return null; return undefined; }
}

/** Let the person pick a folder (with a handle kept for Refresh). Same returns as pickLocalFile. */
export async function pickLocalFolder(): Promise<{ name: string; files: File[] } | null | undefined> {
  const w = win();
  if (!w?.showDirectoryPicker) return undefined;
  try {
    const h = await w.showDirectoryPicker({ mode: 'read' });
    await putHandle(`folder:${h.name.toLowerCase()}`, h);
    return { name: h.name, files: await readDir(h) };
  } catch (e) { if (isAbort(e)) return null; return undefined; }
}

async function readDir(h: FileSystemDirectoryHandle, depth = 0): Promise<File[]> {
  const out: File[] = [];
  const entries = (h as unknown as { values(): AsyncIterable<AnyHandle> }).values();
  for await (const e of entries) {
    if (e.name.startsWith('.')) continue;
    if (e.kind === 'file') out.push(await (e as FileSystemFileHandle).getFile());
    else if (depth < 3) out.push(...await readDir(e as FileSystemDirectoryHandle, depth + 1));
  }
  return out;
}

/** The file as it is on disk now, from the handle kept when it was picked; null when there is none. */
export async function reopenLocalFile(name: string): Promise<File | null> {
  const h = await getHandle<FileSystemFileHandle>(`file:${name.toLowerCase()}`);
  if (!h) return null;
  if (!(await readable(h))) throw new Error(`MeeBI needs your permission to read ${name} again. Click Refresh and choose Allow.`);
  try { return await h.getFile(); }
  catch { throw new Error(`${name} is no longer where it was picked from. Use Locate file in the query editor to point the query at it again.`); }
}

/** Every file in the folder as it is now (subfolders too); null when no handle was kept. */
export async function reopenLocalFolder(name: string): Promise<File[] | null> {
  const h = await getHandle<FileSystemDirectoryHandle>(`folder:${name.toLowerCase()}`);
  if (!h) return null;
  if (!(await readable(h))) throw new Error(`MeeBI needs your permission to read the folder ${name} again. Click Refresh and choose Allow.`);
  try { return await readDir(h); }
  catch { throw new Error(`The folder ${name} is no longer where it was picked from. Use Locate folder in the query editor to point the query at it again.`); }
}

/** A file picked with a plain file input (browsers without the picker), as a promise. */
export function pickWithInput(opts: { accept?: string; folder?: boolean } = {}): Promise<File[] | null> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file';
    if (opts.accept) input.accept = opts.accept;
    if (opts.folder) { input.setAttribute('webkitdirectory', ''); input.multiple = true; }
    input.onchange = () => resolve(input.files?.length ? [...input.files] : null);
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}
