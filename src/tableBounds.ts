import type { translator } from './i18n/locale';
import type { RangeRef } from './xlsx/address';
import { type SheetData, displayText, getCell } from './xlsx/model';
import { showsCalendarDate } from './xlsx/numfmt';

/** How far below the first row the row that names the columns is looked for. */
const LEAD = 10;
/** Subtotals looked back over for a total of several blocks. */
const BLOCKS = 40;
/** Names of columns that are seldom a value: they tell the header of a table that holds text only. */
const HEADER_WORD = /^(?:이름|성명|성함|구분|항목|품목|번호|순번|연번|부서|소속|기관|직위|직급|직책|지역|담당자?|연락처|전화(?:번호)?|이?메일|비고|참석(?:\s*여부)?|상태|일자|날짜|(?:기관|회사|업체|부서|사업|과제|제품|파일|담당자)명|no\.?|id|name|department|dept\.?|team|role|position|e-?mail|phone|status|date|item|category|region|company|remarks?)$/i;
const GRAND_TOTAL = /^(?:합\s*계|총\s*계|총\s*합\s*계|계|total|grand total|sum)$/i;
/** Also "소계", "Seoul 합계", "Kim Total" (the labels of Excel's own subtotals) and "합계(A+B)". */
const TOTAL_LABEL = /(?:^|\s)(?:합\s*계|총\s*계|총\s*합\s*계|소\s*계|중\s*계|계|요약|grand total|sub-?\s?total|total|sum)(?:\s*\([^()]*\))?$/i;

export const isTotalLabel = (text: string): boolean => TOTAL_LABEL.test(text.trim());

/** A stored number, or text that is one: "1,500". */
export function numberIn(value: unknown): number | null {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (typeof value !== 'string') return null;
  let s = value.trim();
  if (/^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

/**
 * The row that names the columns. A range taken from the top of a sheet starts with the title of the table and the
 * line with its unit. Counted from there, the row of names becomes one more row of data: 18 projects are reported
 * as 19, with a project called "Project". The first row stays the header unless the rows say otherwise.
 * Without `used`, every column that the row names is meant.
 */
export function headerRow(sheet: SheetData, range: RangeRef, used?: number[]): number {
  const first = range.start.row, last = Math.min(range.end.row, first + LEAD);
  const widths = Array.from({ length: last - first + 1 }, (_, i) => columns(sheet, first + i, range).filter(col => shown(sheet, first + i, col)).length);
  const widest = Math.max(...widths);
  // It names every column in use, and is not a title standing alone.
  if (used && widths[0] > 1 && used.every(col => shown(sheet, first, col))) return first;
  // A title, a unit or a blank line: far fewer cells than the rows of the table.
  const at = widths.findIndex(width => width * 2 >= widest && width > 1);
  if (at <= 0) return first;
  const row = first + at, cols = columns(sheet, row, range);
  const numbers = cols.map(col => numberAt(sheet, row, col)).filter(n => n !== null);
  // Years or dates in order, from the first to the last or the other way round. One alone needs a second line below it.
  const ordered = [1, -1].some(way => numbers.every((n, i) => !i || (n - numbers[i - 1]) * way > 0));
  const periods = (numbers.length > 1 ? ordered : headerEnd(sheet, range, row) > row)
    && (numbers.every(n => Number.isInteger(n) && n >= 1900 && n <= 2100) || cols.every(col => {
      const n = numberAt(sheet, row, col), fmt = getCell(sheet, row, col)?.fmt;
      return n === null || !!fmt && showsCalendarDate(n, fmt);
    }));
  const names = (col: number) => !!shown(sheet, row, col) && (numberAt(sheet, row, col) === null || periods);
  if (!(used ?? cols).every(names)) return first;
  return cols.some(col => names(col) && numberBelow(sheet, range, row, col)) || cols.some(col => HEADER_WORD.test(shown(sheet, row, col))) ? row : first;
}

/**
 * The last row of the header. Under "2026" there may be a second line, "budget" and "spent": it holds no number, and
 * the name of the grouping column is left out of it (a merged cell) or repeated.
 */
export function headerEnd(sheet: SheetData, range: RangeRef, row: number, group?: number): number {
  const next = row + 1, cols = columns(sheet, next, range).filter(col => shown(sheet, next, col));
  const by = group ?? columns(sheet, row, range).find(col => shown(sheet, row, col));
  if (next >= range.end.row || by === undefined || !cols.length) return row;
  const own = shown(sheet, next, by);
  return (!own || own === shown(sheet, row, by)) && cols.every(col => numberAt(sheet, next, col) === null)
    && cols.some(col => numberBelow(sheet, range, next, col)) ? next : row;
}

/** The name of a column under a header of one or two lines, "" where it has none. */
export function columnName(sheet: SheetData, range: RangeRef, row: number, end: number, col: number): string {
  const lower = end > row ? shown(sheet, end, col) : '';
  // A blank upper cell over a lower name belongs to the merged cell on its left.
  const over = lower ? columns(sheet, row, range).filter(c => c <= col && shown(sheet, row, c)).pop() : col;
  const upper = over === undefined ? '' : shown(sheet, row, over);
  return upper === lower ? upper : [upper, lower].filter(Boolean).join(' ');
}

/**
 * Rows that hold the total of others: labelled so, and in some column the sum of all rows without such a label or of
 * the block above or below them, or a SUM or SUBTOTAL formula. Counted as data, they double or triple the overall sum.
 */
export function totalRowsIn(sheet: SheetData, range: RangeRef, from: number): number[] {
  // The label may stand behind a number, such as the year or the running number of the row.
  const label = (row: number) => columns(sheet, row, range).filter(col => numberAt(sheet, row, col) === null).map(col => shown(sheet, row, col)).find(isTotalLabel);
  const height = range.end.row - from + 1;
  const labels = new Map<number, string>();
  for (let i = 0; i < height; i++) { const text = label(from + i); if (text !== undefined) labels.set(i, text); }
  if (!labels.size) return [];
  // A label merged over several rows, such as the amount and the share of the total, is that of all of them.
  const under = new Set<number>(), covered = new Map<number, number[]>();
  for (const { start, end } of sheet.layout?.merges.ranges ?? []) {
    const top = start.row - from;
    if (end.row === start.row || !labels.has(top) || start.col < range.start.col || start.col > range.end.col || !isTotalLabel(shown(sheet, start.row, start.col))) continue;
    const rows = covered.get(top) ?? [];
    for (let i = top + 1; i <= Math.min(end.row - from, height - 1); i++) if (!labels.has(i) && !under.has(i)) { under.add(i); rows.push(i); }
    covered.set(top, rows);
  }
  // Sums and counts of the rows before each row, so that a block is one subtraction.
  const sums = new Map<number, { sum: Float64Array; count: Uint32Array; digits: number }>();
  for (let i = 0; i < height; i++) if (!labels.has(i) && !under.has(i)) for (const col of columns(sheet, from + i, range)) {
    const n = numberAt(sheet, from + i, col);
    if (n === null) continue;
    let own = sums.get(col);
    if (!own) sums.set(col, own = { sum: new Float64Array(height + 1), count: new Uint32Array(height + 1), digits: 0 });
    own.sum[i + 1] = n; own.count[i + 1] = 1; own.digits = Math.max(own.digits, decimals(n));
  }
  // Rows of totals alone were asked for as they are.
  const items = sums.size > 0;
  for (const { sum, count } of sums.values()) for (let i = 0; i < height; i++) { sum[i + 1] += sum[i]; count[i + 1] += count[i]; }
  const at = [...labels.keys()];
  const found = new Set(at.filter((i, k) => {
    const starts = [...at.slice(Math.max(0, k - BLOCKS), k).reverse().map(b => b + 1), 0];
    const ends = [...at.slice(k + 1, k + 1 + BLOCKS), height];
    const blocks = [[0, height], ...starts.map(start => [start, i]), ...ends.map(end => [i + 1, end])];
    // The share may stand above the amount, so each row under the label is looked at.
    return [i, ...(covered.get(i) ?? [])].some(line => columns(sheet, from + line, range).some(col => {
      const cell = getCell(sheet, from + line, col), own = sums.get(col), value = numberIn(cell?.value);
      if (items && /^=?\s*(?:SUM|SUBTOTAL|AGGREGATE)\(/i.test(cell?.formula ?? '')) return true;
      if (value === null || !own) return false;
      const near = { up: true, down: true, all: true };
      return blocks.some(([start, end], b) => {
        const count = own.count[end] - own.count[start];
        if (!count) return false;
        // Rounded figures may miss their total by a little; only the whole table and the nearest blocks are allowed that.
        const side = b === 0 ? 'all' : end === i ? 'up' : 'down', loose = near[side];
        near[side] = false;
        return same(value, own.sum[end] - own.sum[start], loose ? { count, digits: own.digits } : undefined);
      });
    }));
  }));
  // A grand total over subtotals whose items are not listed.
  for (const [i, text] of labels) if (!found.has(i) && GRAND_TOTAL.test(text.trim())) {
    const rest = [...at.filter(k => k !== i && !found.has(k))];
    // Of labels that cover the share and the amount, the lines that stand at the same place are compared.
    const matches = [i, ...(covered.get(i) ?? [])].some((line, at) => columns(sheet, from + line, range).some(col => {
      const value = numberAt(sheet, from + line, col), own = sums.get(col);
      const others = rest.map(k => numberAt(sheet, from + (at ? covered.get(k)?.[at - 1] ?? k : k), col)).filter(n => n !== null);
      return value !== null && others.length > 0 && same(value, others.reduce((a, b) => a + b, own?.sum[height] ?? 0));
    }));
    if (matches) found.add(i);
  }
  for (const [top, rows] of covered) if (found.has(top)) for (const i of rows) found.add(i);
  return [...found].sort((a, b) => a - b).map(i => from + i);
}

/** "4, 9, 15", or the first of many: "4, 9, 15 and 30 more". */
export const rowList = (rows: number[], count: number, say: ReturnType<typeof translator>): string => {
  const first = rows.slice(0, 12).join(', ');
  return count > 12 ? say('rows_more', [first, count - 12]) : say('rows_all', [first]);
};

function same(value: number, sum: number, rounded?: { count: number; digits: number }): boolean {
  const slack = rounded ? Math.min(0.5 * (10 ** -decimals(value) + rounded.count * 10 ** -rounded.digits), 0.005 * Math.abs(sum)) : 0;
  return Math.abs(value - sum) <= Math.max(1e-9 * Math.max(1, Math.abs(sum)), slack);
}
const decimals = (n: number) => (String(Number(n.toPrecision(12))).split('.')[1] ?? '').length;
const shown = (sheet: SheetData, row: number, col: number) => displayText(getCell(sheet, row, col)).trim();
const numberAt = (sheet: SheetData, row: number, col: number) => numberIn(getCell(sheet, row, col)?.value);
const numberBelow = (sheet: SheetData, range: RangeRef, row: number, col: number) =>
  [1, 2, 3].some(down => row + down <= range.end.row && numberAt(sheet, row + down, col) !== null);
const columns = (sheet: SheetData, row: number, range: RangeRef) =>
  [...(sheet.rows.get(row)?.keys() ?? [])].filter(col => col >= range.start.col && col <= range.end.col).sort((a, b) => a - b);
