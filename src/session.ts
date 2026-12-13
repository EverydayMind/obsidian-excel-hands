import { t } from './i18n/locale';
import { type RangeRef, cellToA1 } from './xlsx/address';
import { type CellEdit, patchWorkbook } from './xlsx/writer';
import { type Cell, type CellInput, type SheetData, type WorkbookData, getCell, setCell } from './xlsx/model';
import { openPackage, readWorkbook } from './xlsx/reader';
import { addStyledBlank, columnStyle, isUnstyledBlank } from './xlsx/sheetLayout';

interface PendingEdit extends CellEdit { style?: number }
interface UndoEntry { sheet: number; row: number; col: number; before: Cell | undefined; after: Cell | undefined; pendingBefore: PendingEdit | undefined; pendingAfter: PendingEdit }

/** One workbook shared by the visible editor and the agent provider. */
export class WorkbookSession {
  /** Bumped by every change to cells; agent results carry it so a model can tell stale reads. */
  revision = 0;
  /** SHA-256 of the file bytes this session was loaded from or last saved as. */
  diskHash: string;
  private pending = new Map<string, PendingEdit>();
  private listeners = new Set<() => void>();
  /** Undo steps; each step is the edits made by one user action (a typed value, a paste, a delete). */
  private undoStack: UndoEntry[][] = [];
  private redoStack: UndoEntry[][] = [];
  private group: UndoEntry[] | undefined;
  activeSheet = 0;
  selection: { sheet: number; range: RangeRef } | undefined;

  constructor(readonly path: string, public workbook: WorkbookData, private source: Uint8Array, diskHash: string, readonly sessionId: string) {
    this.diskHash = diskHash;
  }

  static async load(path: string, bytes: Uint8Array, hash: string, sessionId: string, signal?: AbortSignal): Promise<WorkbookSession> {
    const workbook = await readWorkbook(await openPackage(bytes, signal), signal);
    signal?.throwIfAborted();
    return new WorkbookSession(path, workbook, bytes, hash, sessionId);
  }

  get dirty(): boolean { return this.pending.size > 0; }
  get pendingCount(): number { return this.pending.size; }
  get sheet(): SheetData { return this.workbook.sheets[this.activeSheet]; }

  sheetByName(name: string | undefined): SheetData | undefined {
    return name === undefined ? this.sheet : this.workbook.sheets.find(s => s.name === name);
  }

  onChange(listener: () => void): () => void { this.listeners.add(listener); return () => this.listeners.delete(listener); }
  private emit(): void { for (const l of this.listeners) l(); }

  setSelection(range: RangeRef): void { this.selection = { sheet: this.activeSheet, range }; this.emit(); }

  displayStyle(sheet: SheetData, row: number, col: number, cell: Cell | undefined): number {
    const pending = !cell && this.dirty ? this.pending.get(`${sheet.name}\u0000${cellToA1({ row, col })}`) : undefined;
    if (cell) return cell.style ?? 0;
    if (pending && pending.style !== undefined) return pending.style;
    const layout = sheet.layout;
    if (isUnstyledBlank(layout, row, col)) return 0;
    return layout?.styledBlanks.get(row)?.get(col) ?? layout?.rowStyles.get(row) ?? columnStyle(layout?.columns, col) ?? 0;
  }

  edit(sheetIndex: number, row: number, col: number, input: CellInput): void {
    const sheet = this.workbook.sheets[sheetIndex];
    if (!sheet) throw new Error(t('session_0'));
    const before = getCell(sheet, row, col);
    const key = `${sheet.name}\u0000${cellToA1({ row, col })}`;
    const pendingBefore = this.pending.get(key);
    const layout = sheet.layout;
    // The style the cell shows once saved and read back: its own, xf 0 for a <c> without s, else row or column.
    const style = pendingBefore ? pendingBefore.style : before ? before.style ?? 0 : isUnstyledBlank(layout, row, col) ? 0
      : layout?.styledBlanks.get(row)?.get(col) ?? layout?.rowStyles.get(row) ?? columnStyle(layout?.columns, col) ?? 0;
    const explicit = style === undefined ? {} : { style };
    if (input.kind === 'clear') setCell(sheet, row, col, undefined);
    else if (input.kind === 'formula') setCell(sheet, row, col, { value: null, formula: input.formula, ...explicit });
    else {
      const fmt = before?.fmt ?? (style === undefined ? undefined : this.workbook.numberFormats?.get(style));
      setCell(sheet, row, col, { value: input.value, ...explicit, ...(fmt && typeof input.value === 'number' ? { fmt } : {}) });
    }
    // A typed formula has no cached result until Excel recalculates, which is why the cell shows blank until then.
    if (input.kind === 'formula' && before?.formula === input.formula && before.value !== null) setCell(sheet, row, col, before);
    const pendingAfter: PendingEdit = { sheet: sheet.name, row, col, input, style };
    this.pending.set(key, pendingAfter);
    const entry: UndoEntry = { sheet: sheetIndex, row, col, before, after: getCell(sheet, row, col), pendingBefore, pendingAfter };
    if (this.group) this.group.push(entry); else { this.undoStack.push([entry]); this.capUndo(); }
    this.redoStack = [];
    this.revision++;
    this.emit();
  }

  /** Edits made inside `fn` undo and redo together. */
  transaction(fn: () => void): void {
    if (this.group) { fn(); return; }
    this.group = [];
    try { fn(); } finally {
      if (this.group.length) { this.undoStack.push(this.group); this.capUndo(); }
      this.group = undefined;
    }
  }

  private capUndo(): void { if (this.undoStack.length > 200) this.undoStack.shift(); }

  get canUndo(): boolean { return this.undoStack.length > 0; }
  get canRedo(): boolean { return this.redoStack.length > 0; }

  undo(): boolean { return this.replay(this.undoStack, this.redoStack, true); }
  redo(): boolean { return this.replay(this.redoStack, this.undoStack, false); }

  private replay(from: UndoEntry[][], to: UndoEntry[][], backwards: boolean): boolean {
    const step = from.pop();
    if (!step) return false;
    for (const e of backwards ? [...step].reverse() : step) {
      const sheet = this.workbook.sheets[e.sheet];
      const cell = backwards ? e.before : e.after;
      const pending = backwards ? e.pendingBefore : e.pendingAfter;
      setCell(sheet, e.row, e.col, cell);
      const key = `${sheet.name}\u0000${cellToA1({ row: e.row, col: e.col })}`;
      if (pending) this.pending.set(key, pending); else this.pending.delete(key);
    }
    to.push(step);
    this.revision++;
    this.emit();
    return true;
  }

  /** Bytes with the pending edits patched into the loaded file. The loaded package is not modified. */
  async buildSaveBytes(): Promise<Uint8Array> {
    if (!this.dirty) return this.source;
    return (await patchWorkbook(this.source, [...this.pending.values()])).bytes;
  }

  markSaved(bytes: Uint8Array, hash: string, verified?: WorkbookData): void {
    this.source = bytes;
    this.diskHash = hash;
    if (verified) {
      for (const sheet of this.workbook.sheets) sheet.layout = verified.sheets.find(saved => saved.part === sheet.part)?.layout;
    } else {
      for (const edit of this.pending.values()) {
        if (edit.input.kind !== 'clear' || edit.style === undefined) continue;
        const layout = this.sheetByName(edit.sheet)?.layout;
        if (layout) addStyledBlank(layout, edit.row, edit.col, edit.style);
      }
    }
    this.pending.clear();
    // Undo after a save could not restore what the file held, so history starts over.
    this.undoStack = []; this.redoStack = [];
    this.emit();
  }

  pendingEdits(): CellEdit[] { return Array.from(this.pending.values(), ({ sheet, row, col, input }) => ({ sheet, row, col, input })); }
}

