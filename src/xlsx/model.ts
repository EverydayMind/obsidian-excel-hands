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
}

export interface WorkbookData {
  sheets: SheetData[];
  styles?: CellStyle[];
  numberFormats?: Map<number, string>;
}

export function getCell(sheet: SheetData, row: number, col: number): Cell | undefined {
  return sheet.rows.get(row)?.get(col);
}

export function setCell(sheet: SheetData, row: number, col: number, cell: Cell | undefined): void {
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
  if (typeof cell.value === 'number' && cell.fmt) return formatNumeric(cell.value, cell.fmt);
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
