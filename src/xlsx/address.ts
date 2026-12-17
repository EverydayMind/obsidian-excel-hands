import { getLocale, translator, type Locale } from '../i18n/locale';
/** A1-style addressing. Rows and columns are 1-based throughout this plugin. */
export interface CellRef { row: number; col: number }
export interface RangeRef { start: CellRef; end: CellRef }

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export function colToLetters(col: number): string {
  let n = col, out = '';
  while (n > 0) { const rem = (n - 1) % 26; out = String.fromCharCode(65 + rem) + out; n = Math.floor((n - 1) / 26); }
  return out;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function cellToA1(ref: CellRef): string { return `${colToLetters(ref.col)}${ref.row}`; }

export function parseCell(text: string, locale: Locale = getLocale()): CellRef {
  const t = translator(locale);
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text.trim());
  if (!m) throw new Error(t('xlsx_address_0', [text]));
  const ref = { col: lettersToCol(m[1]), row: Number(m[2]) };
  if (ref.col < 1 || ref.col > MAX_COLS || ref.row < 1 || ref.row > MAX_ROWS) throw new Error(t('xlsx_address_1', [text]));
  return ref;
}

export function normalizeRange(r: RangeRef): RangeRef {
  return {
    start: { row: Math.min(r.start.row, r.end.row), col: Math.min(r.start.col, r.end.col) },
    end: { row: Math.max(r.start.row, r.end.row), col: Math.max(r.start.col, r.end.col) },
  };
}

/** Parses `B2`, `B2:F20` or `Sheet1!B2:F20` (the sheet part is returned separately). Corners are normalised. */
export function parseRange(text: string, locale: Locale = getLocale()): { sheet?: string; range: RangeRef } {
  let body = text.trim(), sheet: string | undefined;
  const bang = body.lastIndexOf('!');
  if (bang >= 0) { sheet = body.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'"); body = body.slice(bang + 1); }
  if (body.split(':').length > 2) throw new Error(translator(locale)('range_extra_colons', [JSON.stringify(text)]));
  const [a, b] = body.split(':');
  const start = parseCell(a, locale), end = b === undefined ? start : parseCell(b, locale);
  return { ...(sheet === undefined ? {} : { sheet }), range: normalizeRange({ start, end }) };
}

export function rangeToA1(r: RangeRef): string {
  const n = normalizeRange(r);
  const a = cellToA1(n.start), b = cellToA1(n.end);
  return a === b ? a : `${a}:${b}`;
}

export function rangeSize(r: RangeRef): { rows: number; cols: number; cells: number } {
  const n = normalizeRange(r);
  const rows = n.end.row - n.start.row + 1, cols = n.end.col - n.start.col + 1;
  return { rows, cols, cells: rows * cols };
}
