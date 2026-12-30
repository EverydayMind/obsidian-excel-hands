import { MAX_COLS, MAX_ROWS, type RangeRef } from './address';
import { formatNumeric } from './numfmt';
import type { SheetLayout } from './sheetLayout';
import type { CellStyle } from './styles';

export type CellValue = string | number | boolean | null;

export interface Cell {
  value: CellValue;
  /** Formula text without the leading "=". Shared-formula followers have an empty text. */
  formula?: string;
  /** Cell holds an Excel error literal such as #DIV/0!. */
  error?: boolean;
  /** Number format code (not General) of a numeric cell, so it can be shown as a person sees it in Excel. */
  fmt?: string;
  /** The number counts days from 1904-01-01 and not from 1900, as the whole workbook does. */
  date1904?: true;
  /** Explicit worksheet style index, used for display. */
  style?: number;
}

export interface SheetData {
  name: string;
  /** Path of the worksheet part inside the package. */
  part: string;
  rows: Map<number, Map<number, Cell>>;
  maxRow: number;
  maxCol: number;
  layout?: SheetLayout;
  /** What sheetDataExtent found, until a cell changes. Null where the sheet has no data. */
  extent?: RangeRef | null;
}

export interface WorkbookData {
  date1904?: true;
  sheets: SheetData[];
  styles?: CellStyle[];
  numberFormats?: Map<number, string>;
}

/** Bounds of the cells that hold a value, a formula or an error. Looking at every cell for each read made large sheets slow. */
export function sheetDataExtent(sheet: SheetData): RangeRef | undefined {
  if (sheet.extent === undefined) sheet.extent = scanExtent(sheet) ?? null;
  return sheet.extent ?? undefined;
}

/** Cells a damaged file places off the worksheet grid are ignored. */
function scanExtent(sheet: SheetData): RangeRef | undefined {
  let extent: RangeRef | undefined;
  for (const [row, cells] of sheet.rows) {
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) continue;
    for (const [col, cell] of cells) {
      if (!Number.isInteger(col) || col < 1 || col > MAX_COLS) continue;
      if ((cell.value === null || cell.value === '') && cell.formula === undefined && !cell.error) continue;
      if (!extent) extent = { start: { row, col }, end: { row, col } };
      else {
        extent.start.row = Math.min(extent.start.row, row); extent.start.col = Math.min(extent.start.col, col);
        extent.end.row = Math.max(extent.end.row, row); extent.end.col = Math.max(extent.end.col, col);
      }
    }
  }
  return extent;
}

export function getCell(sheet: SheetData, row: number, col: number): Cell | undefined {
  return sheet.rows.get(row)?.get(col);
}

/** The blank cell of a vertical merge as a person sees it: with the content of the merge's first row. Undefined elsewhere. */
export function mergedAbove(sheet: SheetData, row: number, col: number): { row: number; cell: Cell } | undefined {
  const start = sheet.layout?.merges.mergeAt(row, col)?.start;
  if (!start || start.col !== col || start.row >= row) return undefined;
  const own = getCell(sheet, row, col), cell = getCell(sheet, start.row, col);
  return cell && (!own || own.value === '' && own.formula === undefined) ? { row: start.row, cell } : undefined;
}

export function setCell(sheet: SheetData, row: number, col: number, cell: Cell | undefined): void {
  if (sheet.extent !== undefined) sheet.extent = undefined;
  let r = sheet.rows.get(row);
  if (!cell || (cell.value === null && cell.formula === undefined)) { r?.delete(col); return; }
  if (!r) { r = new Map(); sheet.rows.set(row, r); }
  r.set(col, cell);
  if (row > sheet.maxRow) sheet.maxRow = row;
  if (col > sheet.maxCol) sheet.maxCol = col;
}

/** What a person typed into a cell, turned into a stored value. */
export type CellInput =
  | { kind: 'clear' }
  | { kind: 'formula'; formula: string }
  | { kind: 'value'; value: Exclude<CellValue, null> };

export function parseInput(text: string): CellInput {
  if (text === '') return { kind: 'clear' };
  if (text.startsWith('=') && text.length > 1) return { kind: 'formula', formula: text.slice(1) };
  const trimmed = text.trim();
  if (/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(trimmed) && Number.isFinite(Number(trimmed))) return { kind: 'value', value: Number(trimmed) };
  if (/^(true|false)$/i.test(trimmed)) return { kind: 'value', value: trimmed.toLowerCase() === 'true' };
  return { kind: 'value', value: text };
}

export function displayText(cell: Cell | undefined): string {
  if (!cell || cell.value === null) return '';
  if (typeof cell.value === 'boolean') return cell.value ? 'TRUE' : 'FALSE';
  if (typeof cell.value === 'number' && cell.fmt) return formatNumeric(cell.value, cell.fmt, cell.date1904);
  return String(cell.value);
}

/** Cell text without number formatting: what a person edits. */
function rawText(cell: Cell | undefined): string {
  if (!cell || cell.value === null) return '';
  if (typeof cell.value === 'boolean') return cell.value ? 'TRUE' : 'FALSE';
  return String(cell.value);
}

/** Text shown in the formula bar and used when editing. */
export function editText(cell: Cell | undefined): string {
  if (cell?.formula) return `=${cell.formula}`;
  return rawText(cell);
}
