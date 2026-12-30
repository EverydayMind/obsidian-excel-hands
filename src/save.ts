import { t } from './i18n/locale';
import type { WorkbookSession } from './session';
import { getCell } from './xlsx/model';
import { openPackage, readWorkbook } from './xlsx/reader';

export interface SaveStorage {
  read(path: string): Promise<Uint8Array>;
  write(path: string, bytes: Uint8Array): Promise<void>;
  /** Keeps a copy of the bytes about to be overwritten. Returns where it went. */
  backup(path: string, bytes: Uint8Array): Promise<string>;
}

export type SaveCode = 'CONFLICT' | 'VERIFY_FAILED' | 'WRITE_MISMATCH';
export class SaveError extends Error {
  constructor(public code: SaveCode, message: string) { super(message); }
}

export interface SaveReport { bytes: number; edits: number; backup: string; hash: string }

export async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', bytes as BufferSource);
  return [...new Uint8Array(digest)].map(b => b.toString(16).padStart(2, '0')).join('');
}

/**
 * Original-file save. Order matters: the disk is compared first so an outside change is never overwritten, the new
 * bytes are re-parsed and every edited cell is checked before anything is written, the old bytes are kept, and the
 * written file is read back. Obsidian's vault API has no compare-and-swap, so a change landing between the last
 * check and the write cannot be excluded; the backup is what covers that.
 */
export async function saveSession(session: WorkbookSession, storage: SaveStorage, hash: (b: Uint8Array) => Promise<string> = sha256Hex): Promise<SaveReport> {
  const pending = session.beginSave();
  let written = false;
  const watched: SaveStorage = { read: path => storage.read(path), backup: (path, bytes) => storage.backup(path, bytes), write: (path, bytes) => { written = true; return storage.write(path, bytes); } };
  try { return await write(session, pending, watched, hash); } catch (error) { session.saveFailed(written); throw error; }
}

async function write(session: WorkbookSession, pending: ReturnType<WorkbookSession['beginSave']>, storage: SaveStorage, hash: (b: Uint8Array) => Promise<string>): Promise<SaveReport> {
  const onDisk = await storage.read(session.path);
  if (await hash(onDisk) !== session.diskHash) throw new SaveError('CONFLICT', t('save_0'));
  const edits = [...pending.values()];
  const bytes = await session.buildSaveBytes(pending);
  const check = await readWorkbook(await openPackage(bytes));
  for (const e of edits) {
    const sheet = check.sheets.find(s => s.name === e.sheet);
    const cell = sheet && getCell(sheet, e.row, e.col);
    const ok = e.input.kind === 'clear' ? !cell || (cell.value === null && cell.formula === undefined)
      : e.input.kind === 'formula' ? cell?.formula === e.input.formula
        : cell?.value === e.input.value && cell.formula === undefined;
    if (!ok) throw new SaveError('VERIFY_FAILED', t('save_1', [e.sheet]));
  }
  const backup = await storage.backup(session.path, onDisk);
  await storage.write(session.path, bytes);
  const written = await hash(await storage.read(session.path));
  const expected = await hash(bytes);
  if (written !== expected) throw new SaveError('WRITE_MISMATCH', t('save_2', [backup]));
  session.markSaved(bytes, expected, check, pending);
  return { bytes: bytes.length, edits: edits.length, backup, hash: expected };
}
