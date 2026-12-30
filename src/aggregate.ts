import { getLocale, translator, type Locale } from './i18n/locale';
import { type RangeRef, colToLetters, lettersToCol, normalizeRange, rangeSize, rangeToA1 } from './xlsx/address';
import { type Cell, type SheetData, displayText, getCell, mergedAbove } from './xlsx/model';
import { isPercentFormat, serialDateDay, showsCalendarDate, shownDividedBy } from './xlsx/numfmt';
import { detectRatio } from './ratioOfSums';
import { divided, meanOf, minus, multiplied, sumOf } from './exact';
import { columnName, headerEnd, headerRow, isTotalLabel, numberIn as numeric, totalRowsIn } from './tableBounds';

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
/** A size condition whose column shows percentages (31.0% is stored as 0.31) but whose value is a number above 1. */
export interface PercentCondition { column: string; value: string; shown: string; stored: number; comparedAsPercent: number; fraction: number }
/** A size condition whose column shows its numbers divided (1500000 as 1,500): the value was compared with the stored number. */
export interface ScaledCondition { column: string; value: string; shown: string; stored: number; dividedBy: number; inScreenUnit: number; storedFor: number }
/** The format of the value column shows its numbers divided. `cells` is given where that holds only for some of them. */
export interface ValueScale { dividedBy: number; shown: string; stored: number; cells?: number }
export interface AggregateOptions { where?: unknown; groupBy: string; value?: string; fn?: AggregateFunction; sort?: AggregateSort; limit?: number; header?: boolean }
export interface AggregateGroup { group: string; rows: number; value: number | null; inScreenUnit?: number | null; share?: number | null; change?: number | null; changeRate?: number | null }
export interface AggregateResult {
  where?: { conditions: WhereCondition[]; checkedRows: number; matchedRows: number; mismatchedRows: number; incomparableRows: number; incomparableByCondition: number[]; percentConditions?: PercentCondition[]; scaledConditions?: ScaledCondition[] };
  sheet: string; range: string; groupColumn: string; valueColumn?: string; function: AggregateFunction | 'ratio'; sort: AggregateSort;
  ratio?: { numerator: string; denominator: string }; ratioOfSums?: Array<{ group: string; value: number }>; overallRatioOfSums?: number;
  /** Set only when the names of the columns stand below the first row of the range, or take two rows. */
  headerRow?: number;
  /** The second row of a header of two rows. */
  headerEndRow?: number;
  /** Rows that hold the total of others and are not counted: the first 50, and their number where there are more. */
  leftOutTotalRows?: number[];
  leftOutTotalRowCount?: number;
  /** Rows whose group or condition is the text of a vertically merged cell, which the file holds in the first row only. */
  mergedRows?: number;
  valueScale?: ValueScale;
  totalRows: number; validRows: number; excludedRows: number; missingGroupRows: number; uncalculatedValues: number;
  formulaCells: number; cachedFormulaValues: number; nonNumericValues: number; valueFormat?: 'percent'; defaultPercentMean?: boolean;
  groupCount: number; truncated: boolean; total?: number | null; overall?: number | null; groups: AggregateGroup[]; chart: { labels: string[]; values?: Array<number | null>; series?: Array<{ name: string; values: Array<number | null> }>; unit?: string };
}

export class AggregateError extends Error {
  constructor(message: string, public problems: string[] = [message]) { super(message); }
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
  return Number.isInteger(mid) ? sorted[mid] : meanOf([sorted[mid - 0.5], sorted[mid + 0.5]]);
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
  const conditionColumns = conditions.map(condition => lettersToCol(condition.column));
  const header = options.header ?? true;
  const names = header ? headerRow(sheet, range, [gc, ...(vc === undefined ? [] : [vc]), ...conditionColumns]) : range.start.row;
  const headEnd = header ? headerEnd(sheet, range, names, gc) : names;
  const first = header ? headEnd + 1 : names;
  const name = (col: number) => header && columnName(sheet, range, names, headEnd, col) || colToLetters(col);
  // Someone who asks for the total rows by their label gets them. One letter is a search for a part of a name.
  const asked = conditions.some(({ op, value }) => (op === 'eq' || op === 'contains' && value.length > 1) && isTotalLabel(value));
  const leftOut = asked ? [] : totalRowsIn(sheet, range, first), leftOutRows = new Set(leftOut);
  // A merge that starts in the header names the column and is no group.
  const above = (row: number, col: number) => { const at = mergedAbove(sheet, row, col); return at && (!header || at.row >= first) ? at.cell : undefined; };
  const inUse = (row: number) => size.cols === 1 || [...(sheet.rows.get(row) ?? [])].some(([col, cell]) => col >= range.start.col && col <= range.end.col && (cell.formula !== undefined || displayText(cell).trim() !== ''));
  const scales = new Map<number, { cells: number; shown: string; stored: number }>();
  let numbers = 0, mergedRows = 0;
  const groups = new Map<string, { values: number[]; rows: number }>();
  const countedRows: Array<{ row: number; group: string }> = [];
  let totalRows = 0, excluded = 0, missingGroup = 0, uncalculated = 0, formulaCells = 0, cachedFormulaValues = 0, nonNumericValues = 0, percent = 0, ordinary = 0;
  let matchedRows = 0, mismatchedRows = 0, incomparableRows = 0;
  const incomparableByCondition = conditions.map(() => 0);
  const percentCells = conditions.map((): { percent?: { shown: string; stored: number }; plain: boolean } => ({ plain: false }));
  const scaledCells = conditions.map((): { example?: { shown: string; stored: number }; by: Set<number> } => ({ by: new Set() }));
  for (let row = first; row <= range.end.row; row++) {
    const groupAbove = above(row, gc), groupCell = groupAbove ?? getCell(sheet, row, gc), valueCell = vc === undefined ? undefined : getCell(sheet, row, vc);
    const conditionAbove = conditionColumns.map(col => above(row, col));
    const merged = !!groupAbove || conditionAbove.some(Boolean);
    // Fully blank rows inside the range are padding, not data.
    if ((groupAbove || !groupCell) && !valueCell && !conditionColumns.some(col => getCell(sheet, row, col)) && !(merged && inUse(row))) continue;
    if (leftOutRows.has(row)) continue;
    totalRows++;
    if (merged) mergedRows++;
    if (options.where !== undefined) {
      const outcomes = conditions.map((condition, i) => {
        const cell: Cell | undefined = conditionAbove[i] ?? getCell(sheet, row, conditionColumns[i]);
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
              if (typeof cell.value === 'number' && cell.fmt && (cell.date1904 || Math.floor(cell.value) !== 60) && showsCalendarDate(cell.value, cell.fmt)) actual = serialDateDay(cell.value, cell.date1904);
              else if (typeof cell.value === 'string') {
                const match = /^(\d{4}-\d{2}-\d{2})(?:[T ](?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?(?:Z|[+-](?:[01]\d|2[0-3]):?[0-5]\d)?)?$/.exec(cell.value.trim());
                if (match) actual = isoDay(match[1]);
              }
            } else {
              actual = numeric(cell.value);
              if (actual !== null && cell.fmt && isPercentFormat(cell.fmt, actual)) { percentCells[i].percent ??= { shown: text, stored: Number(actual.toPrecision(4)) }; scaledCells[i].by.add(1); }
              else if (actual) {
                percentCells[i].plain = true;
                const by = typeof cell.value === 'number' && cell.fmt ? shownDividedBy(cell.value, cell.fmt) : 1;
                scaledCells[i].by.add(by);
                if (by > 1) scaledCells[i].example ??= { shown: text, stored: actual };
              }
            }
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
    countedRows.push({ row, group: key });
    if (value !== null) {
      group.values.push(value);
      if (fn !== 'count' && valueCell?.formula !== undefined) cachedFormulaValues++;
      if (fn !== 'count') {
        if (typeof valueCell?.value === 'number' && valueCell.fmt && isPercentFormat(valueCell.fmt, value)) percent++;
        else if (value !== 0) { // 0 is the same amount either way
          ordinary++;
          numbers++;
          const by = typeof valueCell?.value === 'number' && valueCell.fmt ? shownDividedBy(value, valueCell.fmt) : 1;
          const scale = by > 1 ? scales.get(by) : undefined;
          if (scale) scale.cells++;
          else if (by > 1) scales.set(by, { cells: 1, shown: displayText(valueCell).trim(), stored: value });
        }
      }
    }
  }
  const percentConditions = conditions.flatMap(({ column, value }, i) => {
    const { percent: example, plain } = percentCells[i], given = numeric(value) ?? 0;
    return example && !plain && Math.abs(given) > 1
      ? [{ column, value, ...example, comparedAsPercent: toPercent(given), fraction: Number((given / 100).toPrecision(12)) }] : [];
  });
  const scaledConditions = conditions.flatMap(({ column, value }, i) => {
    const { example, by } = scaledCells[i], given = numeric(value), [dividedBy] = by;
    return example && by.size === 1 && given !== null ? [{ column, value, ...example, dividedBy, inScreenUnit: divided(given, dividedBy), storedFor: multiplied(given, dividedBy) }] : [];
  });
  if (percent && ordinary) throw new AggregateError(t('result_mixed_percent', [percent, ordinary]));
  const defaultPercentMean = !!percent && options.fn === undefined;
  const ratio = vc !== undefined && (defaultPercentMean || options.fn === 'mean') ? detectRatio(sheet, vc, countedRows) : undefined;
  if (defaultPercentMean) fn = 'mean';
  const reduce = ({ values, rows }: { values: number[]; rows: number }) => fn === 'count' ? rows : fn === 'sum' ? sumOf(values) :
    fn === 'mean' ? meanOf(values) : fn === 'min' ? values.reduce((a, b) => Math.min(a, b), Infinity) :
      fn === 'max' ? values.reduce((a, b) => Math.max(a, b), -Infinity) : median(values);
  const raw = [...groups].map(([key, group]) => ({ group: label(key), rows: group.rows, value: reduce(group), key }));
  const ratioValues = ratio && [...groups.keys()].map(key => {
    const sum = ratio.totals.get(key)!;
    return sum.numerator / sum.denominator;
  });
  if (ratio && defaultPercentMean && ratioValues) raw.forEach((group, i) => { group.value = ratioValues[i]; });
  // From the values and not from the sums of the groups, which hold no more than fifteen or sixteen digits.
  const values = [...groups.values()].flatMap(group => group.values), rows = raw.reduce((sum, group) => sum + group.rows, 0);
  const additive = fn === 'sum' || fn === 'count', total = additive ? reduce({ values, rows }) : undefined;
  const overall = additive ? undefined : values.length ? finite(reduce({ values, rows })) : null;
  if (sort === 'desc') raw.sort((a, b) => b.value - a.value || a.group.localeCompare(b.group));
  else if (sort === 'asc') raw.sort((a, b) => a.value - b.value || a.group.localeCompare(b.group));
  else if (sort === 'label') raw.sort((a, b) => a.group.localeCompare(b.group, undefined, { numeric: true }));
  const list: AggregateGroup[] = raw.map((g, i) => {
    const prev = raw[i - 1];
    return { group: g.group, rows: g.rows, value: finite(g.value), ...(additive ? { share: total ? finite(g.value / total) : null } : {}),
      ...(sort === 'label' || sort === 'original' ? { change: prev ? finite(minus(g.value, prev.value)) : null,
        changeRate: prev && prev.value !== 0 ? finite(minus(g.value, prev.value) / Math.abs(prev.value)) : null } : {}) };
  });
  const shown = list.slice(0, limit);
  const [scale] = [...scales].sort((a, b) => b[1].cells - a[1].cells).map(([dividedBy, { cells, ...example }]): ValueScale => ({ dividedBy, ...example, ...(cells === numbers ? {} : { cells }) }));
  // The unit that stands in the header belongs to the numbers on the screen, so the chart takes those.
  const by = scale && scale.cells === undefined ? scale.dividedBy : 1;
  if (by > 1) for (const group of list) group.inScreenUnit = group.value === null ? null : divided(group.value, by);
  const chartValue = (value: number | null) => value === null ? null : percent ? toPercent(value) : by > 1 ? divided(value, by) : value;
  // An explicit mean of a rate column: the ratio of the sums goes beside it, in the unit of the column.
  const sideBySide = ratio && options.fn === 'mean' ? raw.slice(0, limit).map(g => { const sum = ratio.totals.get(g.key)!; return sum.numerator / sum.denominator * (percent ? 1 : ratio.scale); }) : undefined;
  const ofAll = (part: 'numerator' | 'denominator') => ratio ? sumOf([...ratio.totals.values()].map(sum => sum[part])) : 0;
  const sums = ratio && { numerator: ofAll('numerator'), denominator: ofAll('denominator') };
  const overallRatio = ratio && sums?.denominator ? finite(sums.numerator / sums.denominator * (percent ? 1 : ratio.scale)) : null;
  const means = shown.map(g => chartValue(g.value));
  return { sheet: sheet.name, range: rangeToA1(range), groupColumn: name(gc), ...(vc === undefined ? {} : { valueColumn: name(vc) }), function: ratio && defaultPercentMean ? 'ratio' : fn, sort,
    ...(ratio ? { ratio: { numerator: name(ratio.numerator), denominator: name(ratio.denominator) } } : {}),
    ...(ratio && sideBySide ? { ratioOfSums: raw.slice(0, limit).map((g, i) => ({ group: g.group, value: sideBySide[i] })), ...(overallRatio === null ? {} : { overallRatioOfSums: overallRatio }) } : {}),
    ...(options.where === undefined ? {} : { where: { conditions, checkedRows: totalRows, matchedRows, mismatchedRows, incomparableRows, incomparableByCondition, ...(percentConditions.length ? { percentConditions } : {}), ...(scaledConditions.length ? { scaledConditions } : {}) } }),
    ...(names === range.start.row && headEnd === names ? {} : { headerRow: names }), ...(headEnd === names ? {} : { headerEndRow: headEnd }), ...(leftOut.length ? { leftOutTotalRows: leftOut.slice(0, 50), ...(leftOut.length > 50 ? { leftOutTotalRowCount: leftOut.length } : {}) } : {}),
    ...(mergedRows ? { mergedRows } : {}), ...(scale ? { valueScale: scale } : {}),
    totalRows, validRows: (options.where === undefined ? totalRows : matchedRows) - excluded - missingGroup, excludedRows: excluded, missingGroupRows: missingGroup, uncalculatedValues: uncalculated, formulaCells, cachedFormulaValues, nonNumericValues,
    ...(percent ? { valueFormat: 'percent' as const } : {}), ...(defaultPercentMean && !ratio ? { defaultPercentMean: true } : {}),
    groupCount: list.length, truncated: list.length > shown.length, ...(total === undefined ? {} : { total: fn === 'sum' && !raw.length ? null : finite(total) }),
    ...(ratio && defaultPercentMean ? { overall: overallRatio } : overall === undefined ? {} : { overall }),
    groups: shown, chart: { labels: shown.map(g => g.group), ...(ratio && sideBySide && vc !== undefined ? { series: [
      { name: t('result_ratio_series', [name(vc), name(ratio.numerator), name(ratio.denominator)]), values: sideBySide.map(chartValue) },
      { name: t('result_mean_series', [name(vc)]), values: means }] } : { values: means }), ...(percent ? { unit: '%' } : {}) } };
}
