import { getLocale, translator, type Locale } from './i18n/locale';
import { type RangeRef, colToLetters, lettersToCol, normalizeRange, rangeSize, rangeToA1 } from './xlsx/address';
import { type Cell, type CellValue, type SheetData, displayText, getCell } from './xlsx/model';
import { losesDigits, scaleOnScreen, showsCalendarDate } from './xlsx/numfmt';
import { columnName, headerEnd, headerRow, rowList, totalRowsIn } from './tableBounds';
import { sumOf } from './exact';

export type ExtractFormat = 'markdown' | 'json' | 'tsv';
export type ValueMode = 'values' | 'raw' | 'formulas';

export interface ExtractOptions {
  format: ExtractFormat;
  /** values: displayed cached results; raw: unformatted cached values; formulas: formula text where present. */
  valueMode: ValueMode;
  /** Treat the first row of the range as column names. */
  header: boolean;
  /** Column letters to keep (e.g. ["B", "D"]); absent keeps every column of the range. */
  columns?: string[];
  /** Append row count and sum/min/max of the numeric columns. */
  summary?: boolean;
}

export const DEFAULT_EXTRACT: ExtractOptions = { format: 'markdown', valueMode: 'values', header: true };

/** Cells above which the person is warned before the range goes to a model. */
export const WARN_CELLS = 2_000;
/** Cells above which the agent tool refuses and asks for a narrower range. */
export const MAX_AGENT_CELLS = 5_000;

export interface Extracted {
  file: string;
  sheet: string;
  range: string;
  format: ExtractFormat;
  valueMode: ValueMode;
  cells: number;
  rows: number;
  columns: number;
  /** Formulas whose cached result is absent, so "values" mode shows nothing for them. */
  uncalculated: number;
  /** Formula cells in the selected columns; cached results may be stale. */
  formulaCells: number;
  /** Columns whose format shows the numbers divided by a thousand or more (1500000 as 1,500). */
  scaledColumns: ScaledColumn[];
  /** In raw mode, a date of a workbook that counts its days from 1904. */
  date1904?: { stored: number; shown: string };
  /** Shared-formula followers without an explicit formula text in the file. */
  unavailableFormulas: number;
  text: string;
  /** Rough token count of `text`, for deciding whether a range is too big to send. */
  tokens: number;
  data: { file: string; sheet: string; range: string; columns: string[]; rows: CellValue[][]; summary?: ColumnSummary[]; summaryLeftOutRows?: number[] };
}

/** `cells` of the `numbers` in the column are shown so; both are left out when all of them are. */
export interface ScaledColumn { column: string; dividedBy: number; stored: number; shown: string; cells?: number; numbers?: number; rounded?: number }

export interface ColumnSummary { column: string; numbers: number; sum: number; min: number; max: number }

/** CJK characters cost about a token each, other text about a quarter token per character. */
export function estimateTokens(text: string): number {
  let cjk = 0;
  for (const ch of text) if (/[ᄀ-ᇿ぀-ヿ㄰-㆏㐀-鿿가-힯]/.test(ch)) cjk++;
  return Math.ceil(cjk + (text.length - cjk) / 4);
}

/** Letters in `wanted` that fall outside the range, so a typo is reported instead of silently dropped. */
export function unknownColumns(range: RangeRef, wanted: string[]): string[] {
  const r = normalizeRange(range);
  return wanted.filter(w => { const c = /^[A-Za-z]{1,3}$/.test(w) ? lettersToCol(w) : 0; return c < r.start.col || c > r.end.col; });
}

function cellOut(cell: Cell | undefined, mode: ValueMode): CellValue {
  if (!cell) return null;
  if (mode === 'formulas' && cell.formula !== undefined) return cell.formula ? `=${cell.formula}` : null;
  if (mode === 'raw') return cell.value;
  // Values mode hands the model what the person sees (dates, percents), not the raw serial number.
  return typeof cell.value === 'number' && cell.fmt ? displayText(cell) : cell.value;
}

function markdownCell(value: CellValue): string {
  const text = value === null ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value);
  return text.replace(/\\/g, '\\\\').replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
}

function tsvCell(value: CellValue): string {
  const text = value === null ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value);
  return /[\t\r\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

/** Turns a cell range into text for a model or the clipboard. Empty cells stay in place so columns never shift. */
export function extractRange(file: string, sheet: SheetData, range: RangeRef, options: ExtractOptions, locale: Locale = getLocale()): Extracted {
  const t = translator(locale);
  const r = normalizeRange(range);
  const size = rangeSize(r);
  const grid: CellValue[][] = [];
  const raw: CellValue[][] = [];
  const wanted = options.columns?.length ? new Set(options.columns.map(c => lettersToCol(c))) : undefined;
  let uncalculated = 0, formulaCells = 0, unavailableFormulas = 0, date1904: Extracted['date1904'];
  type Shown = { cells: number; stored: number; shown: string; rounded: number };
  const scales = new Map<number, Map<number, Shown>>(), numbers = new Map<number, number>();
  for (let row = r.start.row; row <= r.end.row; row++) {
    const line: CellValue[] = [], rawLine: CellValue[] = [];
    for (let col = r.start.col; col <= r.end.col; col++) {
      const cell = getCell(sheet, row, col);
      if ((!wanted || wanted.has(col)) && cell?.formula !== undefined) {
        formulaCells++;
        if (cell.value === null) uncalculated++;
        if (!cell.formula) unavailableFormulas++;
      }
      if (options.valueMode === 'raw' && !date1904 && cell?.date1904 && cell.fmt && (!wanted || wanted.has(col)) && typeof cell.value === 'number' && showsCalendarDate(cell.value, cell.fmt))
        date1904 = { stored: cell.value, shown: displayText(cell) };
      if ((!wanted || wanted.has(col)) && typeof cell?.value === 'number' && cell.value !== 0 && !(options.valueMode === 'formulas' && cell.formula !== undefined)) {
        const { value, fmt } = cell, scale = fmt ? scaleOnScreen(value, fmt) : undefined, by = scale?.dividedBy ?? 1;
        numbers.set(col, (numbers.get(col) ?? 0) + 1);
        if (by > 1) {
          let own = scales.get(col);
          if (!own) scales.set(col, own = new Map<number, Shown>());
          const same = own.get(by), rounded = options.valueMode !== 'raw' && losesDigits(value, scale!) ? 1 : 0;
          if (same) { same.cells++; same.rounded += rounded; } else own.set(by, { cells: 1, stored: value, shown: displayText(cell).trim(), rounded });
        }
      }
      line.push(cellOut(cell, options.valueMode));
      rawLine.push(options.valueMode === 'formulas' && cell?.formula !== undefined ? null : cell?.value ?? null);
    }
    grid.push(line);
    raw.push(rawLine);
  }
  const keep = Array.from({ length: size.cols }, (_, i) => i).filter(i => !wanted || wanted.has(r.start.col + i));
  const useHeader = options.header && grid.length > 0;
  const columns = keep.map(i => useHeader && grid[0][i] !== null && grid[0][i] !== '' ? String(grid[0][i]) : colToLetters(r.start.col + i));
  const rows = (useHeader ? grid.slice(1) : grid).map(line => keep.map(i => line[i]));
  const a1 = rangeToA1(r);
  const data: Extracted['data'] = { file, sheet: sheet.name, range: a1, columns, rows };
  let leftOut: number[] = [];
  if (options.summary) {
    // The figures of the data. A total row counted among them would double the sum.
    const names = useHeader ? headerRow(sheet, r) : r.start.row, end = useHeader ? headerEnd(sheet, r, names) : names;
    const from = useHeader ? end + 1 : names;
    leftOut = totalRowsIn(sheet, r, from);
    if (leftOut.length) data.summaryLeftOutRows = leftOut.slice(0, 50);
    const without = new Set(leftOut);
    const counted = raw.filter((_, i) => r.start.row + i >= from && !without.has(r.start.row + i));
    data.summary = keep.map((i, k) => {
      const nums = counted.map(line => line[i]).filter((v): v is number => typeof v === 'number');
      const column = end > r.start.row && columnName(sheet, r, names, end, r.start.col + i) || columns[k];
      return { column, numbers: nums.length, sum: sumOf(nums), min: nums.length ? Math.min(...nums) : 0, max: nums.length ? Math.max(...nums) : 0 };
    }).filter(s => s.numbers > 0);
  }
  const scaledColumns = [...scales].sort(([a], [b]) => a - b).flatMap(([col, own]) => [...own].map(([dividedBy, { cells, rounded, ...example }]): ScaledColumn =>
    ({ column: colToLetters(col), dividedBy, ...example, ...(rounded ? { rounded } : {}), ...(cells === numbers.get(col) ? {} : { cells, numbers: numbers.get(col) }) })));
  let text: string;
  if (options.format === 'json') text = JSON.stringify(data, null, 2);
  else if (options.format === 'tsv') text = (useHeader ? [columns, ...rows] : rows).map(line => line.map(tsvCell).join('\t')).join('\n');
  else {
    const head = `| ${columns.map(c => markdownCell(c)).join(' | ')} |`;
    const rule = `| ${columns.map(() => '---').join(' | ')} |`;
    text = [head, rule, ...rows.map(line => `| ${line.map(markdownCell).join(' | ')} |`)].join('\n');
  }
  if (options.summary && options.format !== 'json') {
    const lines = (data.summary ?? []).map(s => t('extract_0', [s.column, s.numbers, s.sum, s.min, s.max]));
    if (leftOut.length) lines.push(t('extract_total_rows', [rowList(leftOut, leftOut.length, t)]));
    text += t('extract_1', [rows.length, lines.length ? `\n${lines.join('\n')}` : '']);
  }
  return { file, sheet: sheet.name, range: a1, format: options.format, valueMode: options.valueMode, cells: size.cells,
    rows: rows.length, columns: keep.length, uncalculated, formulaCells, unavailableFormulas, scaledColumns, ...(date1904 ? { date1904 } : {}), text, tokens: estimateTokens(text), data };
}

/** The clipboard text for a Markdown/JSON hand-off, with the source named so the model can cite it. */
export function withSourceHeading(e: Extracted): string {
  if (e.format === 'json' || e.format === 'tsv') return e.text;
  return `${e.file} · ${e.sheet}!${e.range}\n\n${e.text}`;
}

export { displayText };
