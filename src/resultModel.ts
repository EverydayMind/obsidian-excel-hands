import { findCells } from './find';
import { AggregateError, MAX_AGGREGATE_CELLS, toPercent, type AggregateFunction, type AggregateOptions, type AggregateResult, type WhereCondition } from './aggregate';
import { translator, type Locale } from './i18n/locale';
import { columnName, headerEnd, headerRow, rowList } from './tableBounds';
import { colToLetters, lettersToCol, normalizeRange, rangeSize, type CellRef, type RangeRef } from './xlsx/address';
import { displayText, getCell, type SheetData } from './xlsx/model';
import type { GridLayout } from './xlsx/sheetLayout';

/** Search each sheet separately: the underlying result only gives a total across its inputs. */
export function findBySheet(sheets: SheetData[], path: string, query: string, exact: boolean, checkAbort: () => void) {
  const results = sheets.map(sheet => findCells([sheet], path, query, exact ? 'exact' : 'contains', undefined, 1000, checkAbort));
  const textLimited = results.some((result, index) => result.matches.some(match => {
    if (match.textTruncated) return true;
    const headerRow = result.firstRows[0]?.row;
    return headerRow !== undefined && match.label !== undefined
      && displayText(getCell(sheets[index], headerRow, lettersToCol(match.column))).length > 60;
  }));
  return {
    groups: results.filter(result => result.total > 0),
    textLimited,
    total: results.reduce((sum, result) => sum + result.total, 0),
    sheetCount: results.length,
    scannedCells: results.reduce((sum, result) => sum + result.scannedCells, 0),
    uncalculated: results.reduce((sum, result) => sum + result.uncalculated, 0),
    containsTotal: results.reduce((sum, result) => sum + (result.containsTotal ?? 0), 0),
  };
}

export type FindSummary = ReturnType<typeof findBySheet>;
export type FindMatch = FindSummary['groups'][number]['matches'][number];

export function findPresentation(result: FindSummary, locale: Locale) {
  const say = translator(locale);
  const facts = [say('panel_find_facts', [result.total, result.groups.length, result.sheetCount, result.scannedCells])];
  if (result.uncalculated) facts.push(say('panel_find_uncalculated', [result.uncalculated]));
  if (!result.total) {
    facts.push(say('panel_none'));
    if (result.containsTotal) facts.push(say('panel_contains_count', [result.containsTotal]));
  }
  const groups = result.groups.map(group => ({
    label: say('panel_match_group', [group.sheets[0], group.total]),
    limit: group.truncated ? say('panel_find_limit', [group.total]) : undefined,
    rows: group.matches.map(match => ({ match, label: [match.cell, match.label, match.text].filter(Boolean).join(' · ') })),
  }));
  const matches = result.groups.flatMap(group => group.matches);
  const markdown = matches.length ? markdownTable(
    [say('panel_sheet'), say('panel_cell'), say('panel_header'), say('panel_value')],
    matches.map(match => [match.sheet, match.cell, match.label ?? '', match.text]),
  ) + (result.textLimited ? '\n\n' + say('panel_text_limit') : '') : '';
  return { facts, groups, markdown };
}

export const calculationLabels = {
  count: 'panel_count', sum: 'panel_sum', mean: 'panel_mean', min: 'panel_min', max: 'panel_max', median: 'panel_median', ratio: 'panel_ratio',
} as const;

export const headerRowText = ({ headerRow, headerEndRow }: AggregateResult) => headerEndRow ? `${headerRow}-${headerEndRow}` : String(headerRow);
export const leftOutText = ({ leftOutTotalRows = [], leftOutTotalRowCount }: AggregateResult, say: ReturnType<typeof translator>) =>
  rowList(leftOutTotalRows, leftOutTotalRowCount ?? leftOutTotalRows.length, say);

export function aggregatePresentation(result: AggregateResult, locale: Locale) {
  const say = translator(locale);
  const number = new Intl.NumberFormat(locale, { maximumSignificantDigits: 12 });
  const ratio = new Intl.NumberFormat(locale, { maximumFractionDigits: 1 });
  const formatted = (value: number | null | undefined, percent = false) =>
    value == null ? '—' : percent ? number.format(toPercent(value)) + '%' : number.format(value);
  // Shares and change rates are derived ratios; one decimal keeps the narrow panel readable.
  const rate = (value: number | null | undefined) => value == null ? '—' : ratio.format(toPercent(value)) + '%';
  const isPercent = result.valueFormat === 'percent';
  const additive = result.function === 'sum' || result.function === 'count';
  const ordered = result.sort === 'label' || result.sort === 'original';
  const facts = [say('panel_used_rows', [result.validRows, result.totalRows])];
  if (result.excludedRows || result.missingGroupRows) {
    facts.push(say('panel_excluded_rows', [result.nonNumericValues, result.missingGroupRows, result.uncalculatedValues]));
  }
  if (result.headerRow) facts.push(say('panel_header_row', [headerRowText(result)]));
  if (result.leftOutTotalRows) facts.push(say('panel_total_rows', [leftOutText(result, say)]));
  if (result.mergedRows) facts.push(say('panel_merged_rows', [result.mergedRows]));
  if (result.where) {
    const where = result.where;
    facts.push(say('panel_where_facts', [where.matchedRows, where.mismatchedRows, where.incomparableRows]));
  }
  facts.push(additive ? say('panel_total', [formatted(result.total, isPercent)])
    : say('panel_overall', [say(calculationLabels[result.function]), formatted(result.overall, isPercent)]));
  if (result.cachedFormulaValues) facts.push(say('panel_cached_formula', [result.cachedFormulaValues]));
  if (result.valueScale) {
    const { dividedBy, stored, shown, cells } = result.valueScale;
    facts.push(say(cells === undefined ? 'panel_scale' : 'panel_scale_some', [number.format(dividedBy), number.format(stored), shown, cells ?? 0]));
  }
  if (result.truncated) facts.push(say('panel_group_limit', [result.groupCount, result.groups.length]));
  const headers = [say('panel_group'), say('panel_value'), ...(additive ? [say('panel_share')] : []),
    ...(ordered ? [say('panel_change')] : []), say('panel_row_count')];
  const rows = result.groups.map(group => {
    const change = formatted(group.change, isPercent);
    return [group.group, formatted(group.value, isPercent), ...(additive ? [rate(group.share)] : []),
      ...(ordered ? [group.changeRate == null ? change : change + ' (' + rate(group.changeRate) + ')'] : []),
      number.format(group.rows)];
  });
  return { headers, rows, facts, markdown: markdownTable(headers, rows) + '\n\n' + facts.map(fact => '- ' + fact).join('\n') };
}

export function aggregateMessage(error: AggregateError, range: RangeRef, locale: Locale): string {
  const say = translator(locale);
  const cells = rangeSize(range).cells;
  if (cells > MAX_AGGREGATE_CELLS) return say('panel_range_limit', [new Intl.NumberFormat(locale).format(cells)]);
  const mixedPrefix = say('result_mixed_percent', ['\u0000', '\u0000']).split('\u0000')[0];
  if (error.message.startsWith(mixedPrefix)) return error.message;
  return say('panel_cannot_calculate', [say('panel_review_choices')]);
}

const isOrdered = (op: WhereCondition['op']) => op === 'gt' || op === 'gte' || op === 'lt' || op === 'lte';

export function columnChoices(sheet: SheetData, input: RangeRef, header: boolean): Array<{ value: string; label: string }> {
  const range = normalizeRange(input);
  const choices: Array<{ value: string; label: string }> = [];
  // The names that the result will use.
  const names = headerRow(sheet, range), end = headerEnd(sheet, range, names);
  for (let col = range.start.col; col <= range.end.col; col++) {
    const value = colToLetters(col);
    const title = header ? columnName(sheet, range, names, end, col) : '';
    choices.push({ value, label: title ? `${title} (${value})` : value });
  }
  return choices;
}

export function aggregateInputComplete(fn: AggregateFunction, value: string | undefined, conditions: readonly WhereCondition[]): boolean {
  if (fn !== 'count' && !value) return false;
  return conditions.every(condition => {
    const text = condition.value.trim();
    if (!condition.column || !condition.op || !text || condition.value.length > 200) return false;
    if (!isOrdered(condition.op)) return true;
    const numberText = /^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(text) ? text.replace(/,/g, '') : text;
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(numberText) && Number.isFinite(Number(numberText))) return true;
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
    if (!match) return false;
    const date = new Date(0);
    date.setUTCFullYear(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    return date.getUTCFullYear() === Number(match[1]) && date.getUTCMonth() === Number(match[2]) - 1 && date.getUTCDate() === Number(match[3]);
  });
}

/** Canonical key for a complete set of controls, including the session revision. */
export function aggregateInputKey(sessionId: string, revision: number, sheet: string, range: RangeRef, options: AggregateOptions): string {
  const normalized = normalizeRange(range);
  return JSON.stringify([sessionId, revision, sheet, normalized, options.groupBy, options.value ?? null, options.fn ?? null,
    options.sort ?? null, options.header ?? null, options.limit ?? null, options.where ?? null]);
}

export type SearchOrigin = { kind: 'open'; sessionId: string } | { kind: 'readonly'; mtimeBefore: number; mtimeAfter: number; diskHash: string };
export function mayNavigate(origin: SearchOrigin, target: { sessionId: string; diskHash: string; mtime: number }): boolean {
  return origin.kind === 'open' ? origin.sessionId === target.sessionId
    : origin.mtimeBefore === origin.mtimeAfter && origin.mtimeAfter === target.mtime && origin.diskHash === target.diskHash;
}

export function cellToReveal(grid: GridLayout, cell: CellRef): CellRef | undefined {
  const visible = (at: CellRef) => grid.rowIndex(at.row) !== undefined && grid.colWidth(at.col) > 0;
  const anchor = grid.anchorAt(cell.row, cell.col);
  return visible(cell) && visible(anchor) ? anchor : undefined;
}

/** Markdown table cells cannot contain literal pipes or line breaks. */
export function markdownTable(headers: readonly string[], rows: readonly (readonly string[])[]): string {
  const escape = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/[\\|*_\x60[\]~]/g, '\\$&').replace(/%%|==/g, '\\$&').replace(/\r\n?|\n/g, '<br>');
  const row = (values: readonly string[]) => `| ${values.map(escape).join(' | ')} |`;
  return [row(headers), row(headers.map(() => '---')), ...rows.map(row)].join('\n');
}

/** Chart Hands blockInsertion spacing, applied at a chosen editor position. */
export function blockInsertion(block: string, lineText = '', ch = 0, nextLineText?: string): string {
  const prefix = /\S/.test(lineText.slice(0, ch)) ? '\n\n' : '';
  const suffix = /\S/.test(lineText.slice(ch)) || (nextLineText !== undefined && /\S/.test(nextLineText)) ? '\n\n' : '\n';
  return `${prefix}${block}${suffix}`;
}

export interface InsertionPosition { line: number; ch: number }

/** Move a cursor in frontmatter, a fenced block, or a pipe table below the entire block. */
export function insertionPosition(lines: readonly string[], cursor: InsertionPosition): InsertionPosition | undefined {
  const line = Math.max(0, Math.min(cursor.line, Math.max(0, lines.length - 1)));
  const after = (end: number): InsertionPosition => end + 1 < lines.length
    ? { line: end + 1, ch: 0 }
    : { line: end, ch: (lines[end] ?? '').length };
  let first = 0;
  if (/^---\s*$/.test(lines[0] ?? '')) {
    const end = lines.findIndex((text, index) => index > 0 && /^(?:---|\.\.\.)\s*$/.test(text));
    if (end < 0) return undefined;
    if (line <= end) return after(end);
    first = end + 1;
  }
  let fence: { char: string; length: number } | undefined;
  let last = lines.length;
  for (let index = first; index < lines.length; index++) {
    const match = /^ {0,3}(`{3,}|~{3,})(.*)$/.exec(lines[index]);
    if (!match) continue;
    if (!fence) {
      if (match[1][0] === '`' && match[2].includes('`')) continue;
      if (index > line) { last = index; break; }
      fence = { char: match[1][0], length: match[1].length };
    } else if (match[1][0] === fence.char && match[1].length >= fence.length && !match[2].trim()) {
      if (line <= index) return after(index);
      fence = undefined;
      first = index + 1;
    }
  }
  if (fence) return undefined;
  const pipeRow = (value: string) => /(?<!\\)(?:\\\\)*\|/.test(value) && !/^(?: {4}|\s*[>#])/.test(value);
  const separator = /^\s*\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$/;
  if (pipeRow(lines[line] ?? '')) {
    let start = line, end = line;
    while (start > first && pipeRow(lines[start - 1])) start--;
    while (end + 1 < last && pipeRow(lines[end + 1])) end++;
    for (let divider = start + 1; divider <= Math.min(line + 1, end); divider++) {
      if (separator.test(lines[divider])) return after(end);
    }
  }
  return { line, ch: Math.max(0, Math.min(cursor.ch, (lines[line] ?? '').length)) };
}
