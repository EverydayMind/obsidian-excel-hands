import { getLocale, translator, type Locale } from './i18n/locale';
import { type RangeRef, colToLetters, lettersToCol, normalizeRange, rangeSize, rangeToA1 } from './xlsx/address';
import { type SheetData, displayText, getCell } from './xlsx/model';
import { isPercentFormat, serialDateDay, showsCalendarDate } from './xlsx/numfmt';

/**
 * Group-by over a sheet range, computed here so a model quotes totals instead of adding cells itself. Pure: reads the
 * session's cells and never changes the workbook. Groups use the displayed text (a date cell groups by its shown date);
 * values use the stored number, or text with exact thousands separators. Rows that cannot be used are counted, not guessed.
 */
export const AGGREGATE_FUNCTIONS = ['sum', 'mean', 'count', 'min', 'max', 'median'] as const;
export const AGGREGATE_SORTS = ['desc', 'asc', 'label', 'original'] as const;
export type AggregateFunction = typeof AGGREGATE_FUNCTIONS[number];
export type AggregateSort = typeof AGGREGATE_SORTS[number];
/** Cells one aggregation may scan. Only the grouped result goes to the model. */
export const MAX_AGGREGATE_CELLS = 200_000;

export type WhereOp = 'eq' | 'ne' | 'contains' | 'gt' | 'gte' | 'lt' | 'lte';
export interface WhereCondition { column: string; op: WhereOp; value: string }
export interface AggregateOptions { where?: unknown; date1904?: boolean; groupBy: string; value?: string; fn?: AggregateFunction; sort?: AggregateSort; limit?: number; header?: boolean }
export interface AggregateGroup { group: string; rows: number; value: number | null; share?: number | null; change?: number | null; changeRate?: number | null }
export interface AggregateResult {
  where?: { conditions: WhereCondition[]; checkedRows: number; matchedRows: number; mismatchedRows: number; incomparableRows: number; incomparableByCondition: number[]; date1904?: true };
  sheet: string; range: string; groupColumn: string; valueColumn?: string; function: AggregateFunction; sort: AggregateSort;
  totalRows: number; validRows: number; excludedRows: number; missingGroupRows: number; uncalculatedValues: number;
  formulaCells: number; cachedFormulaValues: number; nonNumericValues: number; valueFormat?: 'percent'; defaultPercentMean?: boolean;
  groupCount: number; truncated: boolean; total?: number | null; overall?: number | null; groups: AggregateGroup[]; chart: { labels: string[]; values: Array<number | null>; unit?: string };
}

export class AggregateError extends Error {
  constructor(message: string, public problems: string[] = [message]) { super(message); }
}

function numeric(value: unknown): number | null {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (typeof value !== 'string') return null;
  let s = value.trim();
  if (/^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}
function isoDay(value: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const [year, month, day] = value.split('-').map(Number);
  const d = new Date(0); d.setUTCFullYear(year, month - 1, day); d.setUTCHours(0, 0, 0, 0);
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day ? d.getTime() : null;
}
const operators: WhereOp[] = ['eq', 'ne', 'contains', 'gt', 'gte', 'lt', 'lte'];
const median = (values: number[]) => {
  const sorted = [...values].sort((a, b) => a - b), mid = (sorted.length - 1) / 2;
  return (sorted[Math.floor(mid)] + sorted[Math.ceil(mid)]) / 2;
};
const finite = (n: number) => Number.isFinite(n) ? n : null;
/** Stored ratio as a percentage, without binary noise (0.07 * 100 is 7.000000000000001). */
export const toPercent = (n: number) => Number((n * 100).toPrecision(12));
const label = (text: string) => [...text.trim().slice(0, 100)].map(c => c.charCodeAt(0) < 32 ? ' ' : c).join('');

export function aggregateRange(sheet: SheetData, input: RangeRef, options: AggregateOptions, locale: Locale = getLocale()): AggregateResult {
  const t = translator(locale);
  const range = normalizeRange(input), size = rangeSize(range);
  const problems: string[] = [];
  if (size.cells > MAX_AGGREGATE_CELLS) problems.push(t('aggregate_0', [size.cells, MAX_AGGREGATE_CELLS]));
  const column = (letters: string | undefined, field: string) => {
    if (letters === undefined) return undefined;
    const col = /^[A-Za-z]{1,3}$/.test(letters) ? lettersToCol(letters) : 0;
    if (col < range.start.col || col > range.end.col) problems.push(t('aggregate_1', [field, letters, rangeToA1(range)]));
    return col;
  };
  const gc = column(options.groupBy, 'groupBy')!, vc = column(options.value, 'value');
  let fn = options.fn ?? (vc === undefined ? 'count' : 'sum');
  if (!AGGREGATE_FUNCTIONS.includes(fn)) problems.push(t('aggregate_2', [AGGREGATE_FUNCTIONS.join(', ')]));
  if (fn !== 'count' && vc === undefined) problems.push(t('aggregate_3', [fn]));
  const sort = options.sort ?? 'desc';
  if (!AGGREGATE_SORTS.includes(sort)) problems.push(t('aggregate_4', [AGGREGATE_SORTS.join(', ')]));
  const limit = options.limit ?? 20;
  if (!Number.isInteger(limit) || limit < 1 || limit > 100) problems.push(t('aggregate_5'));
  const conditions: WhereCondition[] = [];
  if (options.where !== undefined) {
    if (!Array.isArray(options.where) || !options.where.length || options.where.length > 8) problems.push(t('where_shape'));
    if (Array.isArray(options.where)) options.where.forEach((item: unknown, i: number) => {
      const field = `where[${i}]`;
      if (!item || typeof item !== 'object' || Array.isArray(item)) { problems.push(t('where_item', [field])); return; }
      const entry = item as Record<string, unknown>;
      const extra = Object.keys(entry).filter(key => key !== 'column' && key !== 'op' && key !== 'value');
      if (extra.length) problems.push(t('where_keys', [field, extra.join(', ')]));
      const letters = typeof entry.column === 'string' && /^[A-Za-z]{1,3}$/.test(entry.column) ? entry.column : undefined;
      if (letters === undefined) problems.push(t('where_column', [field]));
      else column(letters, `${field}.column`);
      const op = typeof entry.op === 'string' && operators.includes(entry.op as WhereOp) ? entry.op as WhereOp : undefined;
      if (op === undefined) problems.push(t('where_op', [field]));
      const rawValue = typeof entry.value === 'string' ? entry.value : '';
      const v = rawValue.trim();
      const ordered = op === 'gt' || op === 'gte' || op === 'lt' || op === 'lte';
      if (rawValue.length > 200) problems.push(t('where_value_length', [field]));
      if (!v || (ordered && (v.endsWith('%') || (numeric(v) === null && isoDay(v) === null)))) problems.push(t(v.endsWith('%') && ordered ? 'where_percent' : 'where_value', [field]));
      conditions.push({ column: (letters ?? '').toUpperCase(), op: op ?? 'eq', value: v });
    });
  }
  if (problems.length) throw new AggregateError(problems.join('\n'), problems);
  const header = options.header ?? true, first = header ? range.start.row + 1 : range.start.row;
  const name = (col: number) => header ? displayText(getCell(sheet, range.start.row, col)).trim() || colToLetters(col) : colToLetters(col);
  const groups = new Map<string, { values: number[]; rows: number }>();
  let totalRows = 0, excluded = 0, missingGroup = 0, uncalculated = 0, formulaCells = 0, cachedFormulaValues = 0, nonNumericValues = 0, percent = 0, ordinary = 0;
  let matchedRows = 0, mismatchedRows = 0, incomparableRows = 0;
  const incomparableByCondition = conditions.map(() => 0);
  const conditionColumns = conditions.map(condition => lettersToCol(condition.column));
  for (let row = first; row <= range.end.row; row++) {
    const groupCell = getCell(sheet, row, gc), valueCell = vc === undefined ? undefined : getCell(sheet, row, vc);
    // Fully blank rows inside the range are padding, not data.
    if (!groupCell && (vc === undefined || !valueCell) && !conditionColumns.some(col => getCell(sheet, row, col))) continue;
    totalRows++;
    if (options.where !== undefined) {
      const outcomes = conditions.map((condition, i) => {
        const cell = getCell(sheet, row, conditionColumns[i]);
        const text = displayText(cell).trim();
        let outcome: boolean | null = null;
        if (cell && text && !cell.error && !(cell.formula !== undefined && cell.value === null)) {
          const { op, value } = condition;
          if (op === 'eq') outcome = text === value;
          else if (op === 'ne') outcome = text !== value;
          else if (op === 'contains') outcome = text.includes(value);
          else {
            const date = isoDay(value);
            let actual: number | null = null;
            if (date !== null) {
              // Serial 60 is Excel's 1900-02-29, a day that does not exist.
              if (typeof cell.value === 'number' && !options.date1904 && cell.fmt && Math.floor(cell.value) !== 60 && showsCalendarDate(cell.value, cell.fmt)) actual = serialDateDay(cell.value);
              else if (typeof cell.value === 'string') {
                const match = /^(\d{4}-\d{2}-\d{2})(?:[T ](?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?(?:Z|[+-](?:[01]\d|2[0-3]):?[0-5]\d)?)?$/.exec(cell.value.trim());
                if (match) actual = isoDay(match[1]);
              }
            } else actual = numeric(cell.value);
            const expected = date ?? numeric(value);
            if (actual !== null && expected !== null) outcome = op === 'gt' ? actual > expected : op === 'gte' ? actual >= expected : op === 'lt' ? actual < expected : actual <= expected;
          }
        }
        if (outcome === null) incomparableByCondition[i]++;
        return outcome;
      });
      if (outcomes.includes(false)) { mismatchedRows++; continue; }
      if (outcomes.includes(null)) { incomparableRows++; continue; }
      matchedRows++;
    }
    const key = displayText(groupCell).trim();
    if (!key) { missingGroup++; continue; }
    const value = vc === undefined ? null : numeric(valueCell?.value);
    if (valueCell?.formula !== undefined) formulaCells++;
    // count uses rows, so nothing about the stored numbers is left out or relied on.
    if (vc !== undefined && value === null && fn !== 'count') {
      if (valueCell?.formula !== undefined && valueCell.value === null) uncalculated++;
      else if (valueCell && valueCell.value !== null && valueCell.value !== '') nonNumericValues++;
      excluded++; continue;
    }
    let group = groups.get(key);
    if (!group) groups.set(key, group = { values: [], rows: 0 });
    group.rows++;
    if (value !== null) {
      group.values.push(value);
      if (fn !== 'count' && valueCell?.formula !== undefined) cachedFormulaValues++;
      if (fn !== 'count') {
        if (typeof valueCell?.value === 'number' && valueCell.fmt && isPercentFormat(valueCell.fmt, value)) percent++;
        else if (value !== 0) ordinary++; // 0 is the same amount either way
      }
    }
  }
  if (percent && ordinary) throw new AggregateError(t('result_mixed_percent', [percent, ordinary]));
  const defaultPercentMean = !!percent && options.fn === undefined;
  if (defaultPercentMean) fn = 'mean';
  const reduce = ({ values, rows }: { values: number[]; rows: number }) => fn === 'count' ? rows : fn === 'sum' ? values.reduce((a, b) => a + b, 0) :
    fn === 'mean' ? values.reduce((m, v, i) => m + (v - m) / (i + 1), 0) : fn === 'min' ? values.reduce((a, b) => Math.min(a, b), Infinity) :
      fn === 'max' ? values.reduce((a, b) => Math.max(a, b), -Infinity) : median(values);
  const raw = [...groups].map(([key, group]) => ({ group: label(key), rows: group.rows, value: reduce(group) }));
  const additive = fn === 'sum' || fn === 'count', total = additive ? raw.reduce((a, g) => a + g.value, 0) : undefined;
  const values = additive ? [] : [...groups.values()].flatMap(group => group.values);
  const overall = additive ? undefined : values.length ? finite(reduce({ values, rows: values.length })) : null;
  if (sort === 'desc') raw.sort((a, b) => b.value - a.value || a.group.localeCompare(b.group));
  else if (sort === 'asc') raw.sort((a, b) => a.value - b.value || a.group.localeCompare(b.group));
  else if (sort === 'label') raw.sort((a, b) => a.group.localeCompare(b.group, undefined, { numeric: true }));
  const list: AggregateGroup[] = raw.map((g, i) => {
    const prev = raw[i - 1];
    return { group: g.group, rows: g.rows, value: finite(g.value), ...(additive ? { share: total ? finite(g.value / total) : null } : {}),
      ...(sort === 'label' || sort === 'original' ? { change: prev ? finite(g.value - prev.value) : null,
        changeRate: prev && prev.value !== 0 ? finite((g.value - prev.value) / Math.abs(prev.value)) : null } : {}) };
  });
  const shown = list.slice(0, limit);
  return { sheet: sheet.name, range: rangeToA1(range), groupColumn: name(gc), ...(vc === undefined ? {} : { valueColumn: name(vc) }), function: fn, sort,
    ...(options.where === undefined ? {} : { where: { conditions, checkedRows: totalRows, matchedRows, mismatchedRows, incomparableRows, incomparableByCondition, ...(options.date1904 ? { date1904: true as const } : {}) } }),
    totalRows, validRows: (options.where === undefined ? totalRows : matchedRows) - excluded - missingGroup, excludedRows: excluded, missingGroupRows: missingGroup, uncalculatedValues: uncalculated, formulaCells, cachedFormulaValues, nonNumericValues,
    ...(percent ? { valueFormat: 'percent' as const } : {}), ...(defaultPercentMean ? { defaultPercentMean: true } : {}),
    groupCount: list.length, truncated: list.length > shown.length, ...(total === undefined ? {} : { total: fn === 'sum' && !raw.length ? null : finite(total) }),
    ...(overall === undefined ? {} : { overall }),
    groups: shown, chart: { labels: shown.map(g => g.group), values: shown.map(g => g.value === null ? null : percent ? toPercent(g.value) : g.value), ...(percent ? { unit: '%' } : {}) } };
}
