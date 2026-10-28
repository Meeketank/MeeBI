// Local files and folders that stay connected. A browser normally forgets a picked file when the
// page closes, so a query from a file or folder said "pick it again" on every refresh. Chrome and
// Edge can keep a handle to the file or folder instead: it is saved with the workbook's local data
// (never inside the workbook file), and on Refresh the browser asks once per visit for permission
// to read it again. Other browsers keep working the old way.

import { idbGet, idbPut } from './persist';

interface FileHandleLike { kind: 'file'; name: string; getFile(): Promise<File>; queryPermission?(o: { mode: 'read' }): Promise<PermissionState>; requestPermission?(o: { mode: 'read' }): Promise<PermissionState> }
interface DirHandleLike { kind: 'directory'; name: string; values(): AsyncIterable<FileHandleLike | DirHandleLike>; queryPermission?(o: { mode: 'read' }): Promise<PermissionState>; requestPermission?(o: { mode: 'read' }): Promise<PermissionState> }

type Win = {
  showOpenFilePicker?: (o?: { multiple?: boolean; id?: string; types?: { description: string; accept: Record<string, string[]> }[]; excludeAcceptAllOption?: boolean }) => Promise<FileHandleLike[]>;
  showDirectoryPicker?: (o?: { id?: string; mode?: 'read' }) => Promise<DirHandleLike>;
};
const win = (): Win => (typeof window === 'undefined' ? {} : window as unknown as Win);

/** True when this browser can keep local files and folders connected across visits. */
export const canKeepFiles = () => !!win().showOpenFilePicker;
export const canKeepFolders = () => !!win().showDirectoryPicker;

const fileKey = (name: string) => `handle:file:${name.toLowerCase()}`;
const folderKey = (name: string) => `handle:folder:${name.toLowerCase()}`;

/**
 * Pick a file and remember it. `accept` is a list of extensions such as ['.json', '.xml'].
 * Returns null when the person cancelled.
 */
export async function pickKeptFile(accept: string[], description = 'Data file'): Promise<File | null> {
  const pick = win().showOpenFilePicker;
  if (!pick) return null;
  try {
    const [h] = await pick({ id: 'meebi-data', types: [{ description, accept: { 'application/octet-stream': accept } }] });
    if (!h) return null;
    const f = await h.getFile();
    await idbPut(fileKey(f.name), h).catch(() => undefined);
    return f;
  } catch (e) {
    if ((e as Error).name === 'AbortError') return null;
    throw e;
  }
}

/** Every file in a folder and its subfolders, named by their path inside the folder like a browser's folder picker. */
async function readDir(dir: DirHandleLike, prefix = '', depth = 0): Promise<File[]> {
  const out: File[] = [];
  for await (const e of dir.values()) {
    if (e.kind === 'file') {
      const f = await e.getFile();
      Object.defineProperty(f, 'webkitRelativePath', { value: `${dir.name}/${prefix}${f.name}` });
      out.push(f);
    } else if (depth < 4) out.push(...await readDir(e, `${prefix}${e.name}/`, depth + 1));
  }
  return out;
}

/** Pick a folder and remember it. Returns its name and files, or null when cancelled. */
export async function pickKeptFolder(): Promise<{ folder: string; files: File[] } | null> {
  const pick = win().showDirectoryPicker;
  if (!pick) return null;
  try {
    const dir = await pick({ id: 'meebi-folder', mode: 'read' });
    const files = await readDir(dir);
    await idbPut(folderKey(dir.name), dir).catch(() => undefined);
    return { folder: dir.name, files };
  } catch (e) {
    if ((e as Error).name === 'AbortError') return null;
    throw e;
  }
}

async function allowed(h: { queryPermission?(o: { mode: 'read' }): Promise<PermissionState>; requestPermission?(o: { mode: 'read' }): Promise<PermissionState> }): Promise<boolean> {
  if ((await h.queryPermission?.({ mode: 'read' })) === 'granted') return true;
  // only works right after a click (Refresh), which is the only time sources are read
  try { return (await h.requestPermission?.({ mode: 'read' })) === 'granted'; } catch { return false; }
}

/** The file as it is on disk now, when this browser kept it. Null when it wasn't kept or permission was refused. */
export async function reopenFile(name: string): Promise<File | null> {
  const h = await idbGet<FileHandleLike>(fileKey(name)).catch(() => undefined);
  if (!h || !(await allowed(h))) return null;
  try { return await h.getFile(); } catch { return null; }
}

/** The folder's files as they are now (new files included), when this browser kept it. */
export async function reopenFolder(folder: string): Promise<File[] | null> {
  const h = await idbGet<DirHandleLike>(folderKey(folder)).catch(() => undefined);
  if (!h || !(await allowed(h))) return null;
  try { return await readDir(h); } catch { return null; }
}
