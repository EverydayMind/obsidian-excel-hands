import { findCells } from '../find';
import { MAX_COLS, lettersToCol } from '../xlsx/address';
import { groupColumns } from '../groupHint';
import { divided } from '../exact';
import { type SheetData, sheetDataExtent } from '../xlsx/model';
import { getLocale, translator, type Locale } from '../i18n/locale';
import { DEFAULT_EXTRACT, type ExtractFormat, MAX_AGENT_CELLS, type ValueMode, extractRange, unknownColumns } from '../extract';
import type { WorkbookSession } from '../session';
import { type RangeRef, colToLetters, parseRange, rangeSize, rangeToA1 } from '../xlsx/address';
import { headerRowText, leftOutText } from '../resultModel';
import { AGGREGATE_FUNCTIONS, AGGREGATE_SORTS, AggregateError, type AggregateFunction, type AggregateSort, aggregateRange, toPercent } from '../aggregate';

/**
 * agentinterop v1 provider. An agent host (Verbex) finds this object on the plugin instance under
 * AGENT_CAPABILITY_PROVIDER and calls describe()/callTool(). It knows nothing about any particular host.
 * Every tool here has the read effect: the model gets cells, never a way to change the workbook.
 */
export const AGENT_CAPABILITY_PROVIDER = Symbol.for('dev.agentinterop.capability-provider');
export const PROVIDERS_CHANGED_EVENT = 'agentinterop:providers-changed';
export const PROVIDER_ID = 'excel-hands';

type Json = null | boolean | number | string | Json[] | { [key: string]: Json };
type JsonObject = { [key: string]: Json };
interface ToolResult { content: Array<{ type: 'text'; text: string }>; structuredContent?: JsonObject; isError?: boolean; _meta?: JsonObject }
interface Caller { pluginId: string; conversationId: string; runId: string; turnId: string }
interface InvocationContext { caller?: Caller; signal?: AbortSignal; requestId?: string; scope?: TurnScope }
interface TurnScope {
  providerId: string; path: string; sessionId: string; incarnation: string; documentEpoch: string; revision: number;
  contextId: string; capturedAt: string; selection?: { selectionId: string; handles: string[]; text: string };
}

export interface AgentHostPort {
  sessions(): WorkbookSession[];
  /** The workbook whose tab the person is looking at, if any. */
  active(): WorkbookSession | undefined;
  /** Read-only session for a workbook nobody has open. Absent when the path is not an .xlsx file in the vault. */
  loadReadOnly(path: string, signal?: AbortSignal): Promise<WorkbookSession | undefined>;
  vaultWorkbookPaths(): string[];
  reveal(path: string): Promise<void>;
}

const meta = (keywords: string[]): JsonObject => ({
  'dev.agentinterop/effect': 'read', 'dev.agentinterop/group': 'excel', 'dev.agentinterop/resourceTypes': ['.xlsx'],
  'dev.agentinterop/keywords': keywords, 'dev.agentinterop/maxResultChars': 40_000,
});
function createDefinitions(locale: Locale) {
  const t = translator(locale);
  const PATH = { type: 'string', minLength: 1, maxLength: 1024, description: t('agent_provider_0') };
  const FORMAT = { type: 'string', enum: ['markdown', 'json'], description: t('agent_provider_1') };
  const COLUMNS = { type: 'array', maxItems: 64, items: { type: 'string', minLength: 1, maxLength: 3 }, description: t('agent_provider_2') };
  const SUMMARY = { type: 'boolean', description: t('agent_provider_3') };
  const VALUES = { type: 'string', enum: ['values', 'raw', 'formulas'], description: t('agent_provider_4') };

  const TOOLS: JsonObject[] = [
    {
      name: 'list_workbooks', title: t('agent_provider_5'),
      description: t('agent_provider_6'),
      inputSchema: { type: 'object', additionalProperties: false, properties: {} }, annotations: { readOnlyHint: true }, _meta: meta(['excel', 'xlsx', t('agent_provider_7'), t('agent_provider_8'), t('agent_provider_9')]),
    },
    {
      name: 'get_selection', title: t('agent_provider_10'),
      description: t('agent_provider_11'),
      inputSchema: { type: 'object', additionalProperties: false, properties: { format: FORMAT, values: VALUES, columns: COLUMNS, summary: SUMMARY, header: { type: 'boolean', description: t('agent_provider_12') } } },
      annotations: { readOnlyHint: true }, _meta: meta([t('agent_provider_13'), t('agent_provider_14'), t('agent_provider_15'), 'selection', 'range']),
    },
    {
      name: 'read_range', title: t('agent_provider_16'),
      description: t('agent_provider_17', [MAX_AGENT_CELLS]),
      inputSchema: {
        type: 'object', additionalProperties: false,
        properties: {
          path: PATH,
          sheet: { type: 'string', minLength: 1, maxLength: 64, description: t('agent_provider_18') },
          range: { type: 'string', minLength: 2, maxLength: 80, description: t('agent_provider_19') },
          format: FORMAT, values: VALUES, columns: COLUMNS, summary: SUMMARY, header: { type: 'boolean', description: t('agent_provider_20') },
        },
      },
      annotations: { readOnlyHint: true }, _meta: meta([t('agent_provider_21'), t('agent_provider_22'), t('agent_provider_23'), 'read', 'range', 'sheet']),
    },
    {
      name: 'find_cells', title: t('find_title'), description: t('find_description'),
      inputSchema: { type: 'object', additionalProperties: false, required: ['path', 'query'], properties: {
        path: { ...PATH, description: t('find_path') },
        query: { type: 'string', minLength: 1, maxLength: 200, description: t('find_query') },
        match: { type: 'string', enum: ['exact', 'contains'], description: t('find_match') },
        sheet: { type: 'string', minLength: 1, maxLength: 64, description: t('find_sheet') },
        columns: { ...COLUMNS, description: t('find_columns') },
        limit: { type: 'integer', minimum: 1, maximum: 100, description: t('find_limit') },
      } }, annotations: { readOnlyHint: true }, _meta: meta(locale === 'ko' ? [t('find_keyword_1'), t('find_keyword_2'), t('find_keyword_3'), 'find', 'search'] : ['find', 'search', 'look up']),
    },
    {
      name: 'aggregate_range', title: t('agent_provider_24'),
      description: t('agent_provider_25'),
      inputSchema: {
        type: 'object', additionalProperties: false, required: ['range', 'groupBy'],
        properties: {
          path: PATH,
          sheet: { type: 'string', minLength: 1, maxLength: 64, description: t('agent_provider_26') },
          range: { type: 'string', minLength: 2, maxLength: 80, description: t('agent_provider_27') },
          groupBy: { type: 'string', minLength: 1, maxLength: 3, description: t('agent_provider_28') },
          value: { type: 'string', minLength: 1, maxLength: 3, description: t('agent_provider_29') },
          function: { type: 'string', enum: [...AGGREGATE_FUNCTIONS], description: t('agent_provider_30') },
          sort: { type: 'string', enum: [...AGGREGATE_SORTS], description: t('agent_provider_31') },
          limit: { type: 'integer', minimum: 1, maximum: 100, description: t('agent_provider_32') },
          header: { type: 'boolean', description: t('agent_provider_33') },
          where: { type: 'array', minItems: 1, maxItems: 8, description: t('where_description'), items: {
            type: 'object', additionalProperties: false, required: ['column', 'op', 'value'], properties: {
              column: { type: 'string', minLength: 1, maxLength: 3, description: t('where_column_description') },
              op: { type: 'string', enum: ['eq', 'ne', 'contains', 'gt', 'gte', 'lt', 'lte'], description: t('where_op_description') },
              value: { type: 'string', minLength: 1, maxLength: 200, description: t('where_value_description') },
            },
          } },
        },
      },
      annotations: { readOnlyHint: true }, _meta: meta([t('agent_provider_34'), t('agent_provider_35'), t('agent_provider_36'), t('agent_provider_37'), t('agent_provider_38'), t('agent_provider_39'), t('agent_provider_40'), t('agent_provider_41'), 'aggregate', 'pivot', 'sum']),
    },
  ];

  const INSTRUCTIONS = t('agent_provider_42');
  return { tools: TOOLS, instructions: INSTRUCTIONS };
}

function fail(code: string, message: string, retryable: boolean, details: JsonObject = {}): ToolResult {
  return { isError: true, content: [{ type: 'text', text: message }], structuredContent: { code, retryable, ...details },
    _meta: { 'dev.agentinterop/error': { code, retryable } } };
}

/** The text String() would give a tool argument: '' when absent, the items joined by commas for an array. */
function jsonText(value: Json | undefined): string {
  if (value === undefined || value === null) return '';
  if (typeof value === 'string') return value;
  if (Array.isArray(value)) return value.map(jsonText).join(',');
  if (typeof value === 'object') return '[object Object]';
  return String(value);
}

const thousands = (n: number) => n.toLocaleString('en-US');

class ToolFailure extends Error {
  constructor(public result: ToolResult) { super(result.content[0].text); }
}

export interface AgentProvider {
  readonly protocol: 'agentinterop';
  readonly protocolVersion: 1;
  describe(): Promise<JsonObject>;
  callTool(name: string, args: JsonObject, ctx?: InvocationContext): Promise<ToolResult>;
  editor: {
    capture(ctx: InvocationContext): Promise<TurnScope | null>;
    openDocuments(ctx: InvocationContext): Promise<JsonObject[]>;
    release(caller: Caller, documents?: unknown): Promise<void>;
    reveal(ctx: InvocationContext, target: { document: { path: string } }): Promise<{ revealed: true; located: boolean }>;
  };
  dispose(): Promise<void>;
}

/** Selected cell count above which the turn scope carries only a pointer, not the cells. */
const SCOPE_INLINE_CELLS = 400;

export function createAgentProvider(host: AgentHostPort, options: { version: string; now?: () => Date; locale?: Locale }): AgentProvider {
  const locale = options.locale ?? getLocale();
  const t = translator(locale);
  const { tools: TOOLS, instructions: INSTRUCTIONS } = createDefinitions(locale);
  const now = options.now ?? (() => new Date());
  let disposed = false, counter = 0;
  const token = (p: string) => `${p}-${now().getTime().toString(36)}-${(++counter).toString(36)}`;
  const snapshots = new Map<string, { path: string; sessionId: string; sheet: string; range: RangeRef; revision: number }>();
  const resultLength = (result: ToolResult) => [...result.content.map(c => c.text), ...(result.structuredContent ? [JSON.stringify(result.structuredContent)] : [])].join('\n').length;

  // The band is chosen from the result as it stands, which already holds the sheet's data extent.
  function addFacts(result: ToolResult, text: string, field?: JsonObject, after?: string): boolean {
    const before = resultLength(result), oldText = result.content[0].text, oldStructured = result.structuredContent;
    const split = after ? oldText.indexOf(after) + after.length : oldText.indexOf('\n\n');
    result.content[0].text = split < 0 ? `${oldText}\n${text}` : `${oldText.slice(0, split)}\n${text}${oldText.slice(split)}`;
    if (field && oldStructured) result.structuredContent = { ...oldStructured, ...field };
    if (resultLength(result) <= Math.min(40_000, before <= 8_000 ? 8_000 : 40_000)) return true;
    result.content[0].text = oldText;
    result.structuredContent = oldStructured;
    return false;
  }

  function addOtherSheets(result: ToolResult, session: WorkbookSession, sheet: string, extent: string): void {
    const others = session.workbook.sheets.filter(s => s.name !== sheet);
    if (!others.length) return;
    const names = others.slice(0, 10).map(s => s.name.slice(0, 64));
    const list = names.map(name => JSON.stringify(name)).join(', ');
    const extra = others.length > 10 ? t('other_sheets_more', [others.length - 10]) : '';
    addFacts(result, t('other_sheets', [list + extra]), { otherSheets: names }, extent);
  }

  function missingSheet(session: WorkbookSession, sheetName: string | undefined, key: 'agent_provider_48' | 'agent_provider_73'): ToolFailure {
    const available = session.workbook.sheets.map(s => s.name);
    const list = available.slice(0, 10).map(s => JSON.stringify(s.slice(0, 64))).join(', ');
    const suffix = t('wp6_sheets', [available.length, list]);
    return new ToolFailure(fail('SHEET_NOT_FOUND', t(key, [sheetName]) + suffix, true, { available }));
  }

  const checkAbort = (ctx?: InvocationContext) => { if (ctx?.signal?.aborted) throw new ToolFailure(fail('CANCELLED', t('agent_provider_43'), true)); };

  async function sessionFor(path: string | undefined, ctx?: InvocationContext): Promise<WorkbookSession> {
    if (path === undefined) {
      const active = host.active() ?? (host.sessions().length === 1 ? host.sessions()[0] : undefined);
      if (!active) throw new ToolFailure(fail('NO_WORKBOOK', t('agent_provider_44'), true, { suggestion: t('agent_provider_45') }));
      return active;
    }
    const open = host.sessions().find(s => s.path === path);
    if (open) return open;
    const loaded = await host.loadReadOnly(path, ctx?.signal).catch(error => { checkAbort(ctx); throw new ToolFailure(fail('OPEN_FAILED', t('agent_provider_46', [String((error as Error).message ?? error)]), false, { path })); });
    checkAbort(ctx);
    if (!loaded) throw new ToolFailure(fail('NOT_FOUND', t('agent_provider_47', [path]), true, { available: host.vaultWorkbookPaths().slice(0, 30) }));
    return loaded;
  }

  /**
   * Where the sheet's data lies relative to the requested range. A suggested next call names the workbook and sheet
   * that were read, so it never depends on what is active later. A next page stays within the cell limit and, judged
   * by the characters per row of the page just read, usually within the result limit; a page that still overflows is
   * refused like any other read.
   */
  function extentInfo(extent: RangeRef | undefined, target: { path: string; sheet: string }, range: RangeRef, args: JsonObject, aggregate: boolean, rowChars?: () => number | undefined): { data: JsonObject; text: string } {
    if (!extent) return { data: { range: null, covered: true }, text: t('extent_empty') };
    const outside: JsonObject = {};
    // Each side is clipped to the data, so a range lying wholly beside the data does not claim empty rows or columns.
    if (extent.start.row < range.start.row) outside.above = [extent.start.row, Math.min(range.start.row - 1, extent.end.row)];
    if (extent.end.row > range.end.row) outside.below = [Math.max(range.end.row + 1, extent.start.row), extent.end.row];
    if (extent.start.col < range.start.col) outside.left = [colToLetters(extent.start.col), colToLetters(Math.min(range.start.col - 1, extent.end.col))];
    if (extent.end.col > range.end.col) outside.right = [colToLetters(Math.max(range.end.col + 1, extent.start.col)), colToLetters(extent.end.col)];
    const covered = !Object.keys(outside).length, address = rangeToA1(extent);
    const span = (pair: Json) => { const [a, b] = (pair as (number | string)[]).map(String); return a === b ? a : `${a}${locale === 'ko' ? '~' : '-'}${b}`; };
    const sides = (['above', 'below', 'left', 'right'] as const).filter(k => outside[k]).map(k => t(`extent_${k}`, [span(outside[k])]));
    let text = covered ? t('extent_covered', [address]) : t('extent_outside', [address, sides.join(', ')]);
    const data: JsonObject = { range: address, covered, ...(covered ? {} : { outside }) };
    // A suggestion only where the next call is plain: an aggregate that starts at the first data row (or right below
    // it without a header) and was cut short, or the next page of a read that overlaps the data columns.
    const overlapsColumns = range.start.col <= extent.end.col && range.end.col >= extent.start.col;
    const above = outside.above as number[] | undefined;
    const fromTop = !above || (args.header === false && above[0] === above[1]);
    // A name longer than the tools' own argument limits could not be passed back.
    const callable = target.sheet.length <= 64 && target.path.length <= 1024;
    if (outside.below && overlapsColumns && callable && (!aggregate || fromTop)) {
      const width = rangeSize(range).cols;
      if (aggregate) {
        const end = Math.min(extent.end.row, range.start.row + Math.floor(200_000 / width) - 1);
        if (end > range.end.row) {
          const next: JsonObject = { ...args, path: target.path, sheet: target.sheet, range: rangeToA1({ start: range.start, end: { row: end, col: range.end.col } }) };
          data.next = next; text += t(end < extent.end.row ? 'extent_widening' : 'extent_covering', [JSON.stringify(next)]);
        }
      } else {
        const perRow = rowChars?.();
        const rows = Math.max(1, Math.min(Math.floor(MAX_AGENT_CELLS / width), perRow ? Math.floor(36_000 / perRow) : Infinity));
        const nextRange = rangeToA1({ start: { row: range.end.row + 1, col: range.start.col }, end: { row: Math.min(extent.end.row, range.end.row + rows), col: range.end.col } });
        const next: JsonObject = { ...args, path: target.path, sheet: target.sheet, range: nextRange, header: false };
        data.next = next; text += t('extent_next', [JSON.stringify(next)]);
      }
    }
    return { data, text };
  }

  /** Rows and columns past the last cell with data are only empty cells: thousands of them hide the table that was asked for. */
  function withinData(sheet: SheetData | undefined, range: RangeRef, args: JsonObject): RangeRef {
    const last = sheet && sheetDataExtent(sheet)?.end;
    if (!last || range.start.row > last.row || range.start.col > last.col) return range;
    const end = { row: Math.min(range.end.row, last.row), col: Array.isArray(args.columns) ? range.end.col : Math.min(range.end.col, last.col) };
    return end.row === range.end.row && end.col === range.end.col ? range : { start: range.start, end };
  }

  /** The unit that a sheet with such a format usually names. A model took the stored numbers for thousands and multiplied them again until it was told which numbers the unit belongs to. */
  const scaleName = (dividedBy: number): string => t(`scale_name_${Math.min(15, Math.round(Math.log10(dividedBy)))}` as 'scale_name_3');

  /** Says that a format shows the numbers of a column divided. A model that got 1500000 under "thousand KRW" answered a thousand times too much. */
  function scaleNotes({ scaledColumns, valueMode }: ReturnType<typeof extractRange>, summary: boolean): string[] {
    const alike = new Map<string, typeof scaledColumns>();
    for (const item of scaledColumns) {
      const key = item.cells === undefined ? String(item.dividedBy) : `${item.column} ${item.dividedBy}`;
      alike.set(key, [...(alike.get(key) ?? []), item]);
    }
    return [...alike.values()].map(items => {
      const [{ dividedBy, stored, shown, cells, numbers = 0 }] = items, by = thousands(dividedBy), names = items.map(item => item.column).join(', '), rounded = items.reduce((sum, item) => sum + (item.rounded ?? 0), 0);
      return t('scale_fact', [cells === undefined ? t('scale_all', [names]) : t('scale_some', [names, numbers, cells]), by, stored, shown])
        + (valueMode === 'raw' ? t('scale_raw') + (cells === undefined ? t('scale_unit', [by, scaleName(dividedBy)]) : '') : rounded ? t('scale_rounded', [by, rounded]) : t('scale_shown')) + (summary ? t('scale_summary') : '');
    });
  }

  function extractFor(session: WorkbookSession, sheetName: string | undefined, range: RangeRef, args: JsonObject, revisionNote?: string, sizing = false, includeFacts: boolean | { extent: RangeRef | undefined } = false, asked?: RangeRef): ToolResult {
    const sheet = session.sheetByName(sheetName);
    if (!sheet) throw missingSheet(session, sheetName, 'agent_provider_48');
    const size = rangeSize(range);
    if (size.cells > MAX_AGENT_CELLS) {
      const cols = Math.min(size.cols, MAX_AGENT_CELLS);
      const rows = Math.floor(MAX_AGENT_CELLS / cols);
      throw new ToolFailure(fail('RANGE_TOO_LARGE', t('agent_provider_49', [size.cells, MAX_AGENT_CELLS]), true,
        { cells: size.cells, max: MAX_AGENT_CELLS, suggestion: t('agent_provider_50', [rangeToA1({ start: range.start, end: { row: Math.min(range.end.row, range.start.row + rows - 1), col: range.start.col + cols - 1 } })]) }));
    }
    const columns = Array.isArray(args.columns) ? args.columns.filter((c): c is string => typeof c === 'string').map(c => c.toUpperCase()) : undefined;
    const unknown = columns ? unknownColumns(range, columns) : [];
    if (unknown.length) throw new ToolFailure(fail('INVALID_ARGUMENT', t('agent_provider_51', [rangeToA1(range), unknown.join(', ')]), true, { path: 'columns' }));
    const file = session.path.split('/').pop() ?? session.path;
    const e = extractRange(file, sheet, range, {
      ...(columns?.length ? { columns } : {}), summary: args.summary === true,
      format: (args.format as ExtractFormat | undefined) ?? 'markdown',
      valueMode: (args.values as ValueMode | undefined) ?? DEFAULT_EXTRACT.valueMode,
      header: typeof args.header === 'boolean' ? args.header : DEFAULT_EXTRACT.header,
    }, locale);
    const known = includeFacts ? (typeof includeFacts === 'object' ? includeFacts : { extent: sheetDataExtent(sheet) }) : undefined;
    const rowCount = e.data.rows.length;
    const rowChars = () => rowCount ? (e.text.length + JSON.stringify(e.data.rows).length) / rowCount : undefined;
    const extent = known ? extentInfo(known.extent, { path: session.path, sheet: e.sheet }, range, args, false, rowChars) : undefined;
    const notes = [
      t('agent_provider_52', [session.path, e.sheet, e.range, e.cells, e.tokens, e.valueMode === 'values' ? t('agent_provider_53') : e.valueMode === 'raw' ? t('agent_provider_54') : t('agent_provider_55')]),
      ...(extent ? [extent.text] : []),
      ...(session.dirty ? [t('agent_provider_56')] : []),
      ...(e.formulaCells ? [t('agent_provider_57', [e.formulaCells])] : []),
      ...(e.uncalculated ? [t('agent_provider_58', [e.uncalculated])] : []),
      ...(e.unavailableFormulas ? [t('agent_provider_59', [e.unavailableFormulas])] : []),
      ...(revisionNote ? [revisionNote] : []),
    ];
    // Below the table, next to where the numbers are used. Far above them the unit is taken from the header alone.
    const below = [...scaleNotes(e, args.summary === true), ...(e.date1904 ? [t('raw_1904', [e.date1904.stored, e.date1904.shown])] : [])].map(line => `\n${line}`).join('');
    const result: ToolResult = {
      content: [{ type: 'text', text: `${notes.join('\n')}\n\n${e.text}${below}` }],
      structuredContent: { path: session.path, sheet: e.sheet, range: e.range, revision: session.revision, sessionId: session.sessionId, dirty: session.dirty,
        ...(extent ? { dataExtent: extent.data } : {}), cells: e.cells, valueMode: e.valueMode, formulaCells: e.formulaCells, uncalculated: e.uncalculated, unavailableFormulas: e.unavailableFormulas,
        ...(e.scaledColumns.length ? { scaledColumns: e.scaledColumns as unknown as Json } : {}), ...(e.date1904 ? { dateSystem: 1904 } : {}), columns: e.data.columns, rows: e.data.rows as Json },
      _meta: { 'dev.agentinterop/resource': { path: session.path } },
    };
    if (extent) addOtherSheets(result, session, e.sheet, extent.text);
    if (!sizing && resultLength(result) > 40_000) {
      const fits = (row: number) => resultLength(extractFor(session, sheetName, { start: range.start, end: { row, col: range.end.col } }, args, revisionNote, true, known ?? false)) <= 40_000;
      const largest = (low: number, high: number) => {
        let found: number | undefined;
        while (low <= high) { const mid = Math.floor((low + high) / 2); if (fits(mid)) { found = mid; low = mid + 1; } else high = mid - 1; }
        return found;
      };
      // A shorter range that stops above the last data row also carries a next-page call, so the length grows with
      // the row count only on each side of that row; search the side that reaches it first.
      const low = range.start.row, high = range.end.row - 1, last = known?.extent?.end.row;
      const row = last !== undefined && last > low && last <= high ? largest(last, high) ?? largest(low, last - 1) : largest(low, high);
      const best = row === undefined ? undefined : { start: range.start, end: { row, col: range.end.col } };
      const suggestion = best ? rangeToA1(best) : t('result_columns');
      throw new ToolFailure(fail('RANGE_TOO_LARGE', `${t('result_large')} ${best ? t('result_range', [suggestion]) : suggestion}`, true, { suggestion }));
    }
    if (!sizing && includeFacts) {
      if (asked) addFacts(result, t('range_shown', [rangeToA1(asked), e.range]), { requestedRange: rangeToA1(asked) }, extent?.text);
      const errors: string[] = [];
      for (let row = range.start.row; row <= range.end.row; row++) {
        for (const [col, cell] of sheet.rows.get(row) ?? []) if (col >= range.start.col && col <= range.end.col && cell.error) errors.push(`${colToLetters(col)}${row}`);
      }
      const layout = sheet.layout;
      const merges = layout?.merges.ranges.filter(m => m.start.row <= range.end.row && m.end.row >= range.start.row && m.start.col <= range.end.col && m.end.col >= range.start.col).map(rangeToA1);
      const hiddenRows: number[] = [], hiddenColumns: string[] = [];
      if (layout) {
        const exceptions = new Set(layout.rowExceptions);
        for (let row = range.start.row; row <= range.end.row; row++) if (layout.zeroHeight !== exceptions.has(row)) hiddenRows.push(row);
        for (let col = range.start.col; col <= range.end.col; col++) {
          const definition = [...layout.columns].reverse().find(c => c.min <= col && c.max >= col);
          if (definition?.hidden) hiddenColumns.push(colToLetters(col));
        }
      }
      const facts: JsonObject = { ...(layout ? { merges: merges!, hiddenRows, hiddenColumns } : {}), errorCells: errors };
      const counts: JsonObject = { ...(layout ? { merges: merges!.length, hiddenRows: hiddenRows.length, hiddenColumns: hiddenColumns.length } : {}), errorCells: errors.length };
      const summary = t('wp6_facts', [layout ? t('wp6_layout', [merges!.length, hiddenRows.length, hiddenColumns.length]) : '', errors.length]);
      // A range with nothing merged, hidden or in error keeps its result unchanged.
      const anyFact = errors.length > 0 || (!!layout && (merges!.length > 0 || hiddenRows.length > 0 || hiddenColumns.length > 0));
      if (anyFact && !addFacts(result, `${summary}: ${JSON.stringify(facts)}`, { rangeFacts: facts })) addFacts(result, summary, { rangeFacts: counts });
      // Below the cells: in the provider's instructions, far above them, the same advice goes unread.
      const groups = e.valueMode === 'formulas' ? undefined : groupColumns(sheet, range);
      if (groups) addFacts(result, t('group_hint', [groups.group, groups.value]), undefined, e.text);
    }
    return result;
  }

  function rangeArgs(args: JsonObject): { sheet?: string; range: RangeRef } {
    if (typeof args.range !== 'string') throw new ToolFailure(fail('INVALID_ARGUMENT', t('agent_provider_60'), true, { path: 'range' }));
    let parsed: ReturnType<typeof parseRange>;
    try {
      parsed = parseRange(args.range, locale);
    } catch (error) {
      throw new ToolFailure(fail('INVALID_ARGUMENT', (error as Error).message, true, { path: 'range', suggestion: t('agent_provider_61') }));
    }
    if (typeof args.sheet === 'string' && parsed.sheet !== undefined && args.sheet !== parsed.sheet) {
      const example = JSON.stringify({ ...args, range: rangeToA1(parsed.range) });
      const message = t('range_sheet_conflict', [JSON.stringify(args.sheet), JSON.stringify(args.range), example]);
      throw new ToolFailure(fail('INVALID_ARGUMENT', message, true, { path: 'range' }));
    }
    const sheet = typeof args.sheet === 'string' ? args.sheet : parsed.sheet;
    return { ...(sheet === undefined ? {} : { sheet }), range: parsed.range };
  }

  async function listWorkbooks(): Promise<ToolResult> {
    const open = host.sessions();
    const entries = open.map(s => ({ path: s.path, active: s === host.active(), dirty: s.dirty, revision: s.revision,
      sheets: s.workbook.sheets.map(sh => ({ name: sh.name, rows: sh.maxRow, columns: sh.maxCol })) }));
    const others = host.vaultWorkbookPaths().filter(p => !open.some(s => s.path === p)).slice(0, 100);
    const lines = [
      ...entries.map(e => `${e.active ? '▶ ' : '  '}${e.path}${e.dirty ? t('agent_provider_62') : ''}: ${e.sheets.map(s => t('agent_provider_63', [s.name, s.rows, s.columns])).join(', ')}`),
      ...(others.length ? ['', t('agent_provider_64'), ...others.map(p => `  ${p}`)] : []),
    ];
    return { content: [{ type: 'text', text: lines.join('\n') || t('agent_provider_65') }],
      structuredContent: { open: entries as unknown as Json, vault: others } };
  }

  async function getSelection(args: JsonObject, ctx?: InvocationContext): Promise<ToolResult> {
    const selectionId = ctx?.scope?.selection?.selectionId;
    const snap = selectionId ? snapshots.get(selectionId) : undefined;
    if (selectionId && !snap) throw new ToolFailure(fail('NO_SELECTION', t('selection_gone'), true));
    if (snap) {
      const session = host.sessions().find(s => s.path === snap.path);
      if (!session || session.sessionId !== snap.sessionId) throw new ToolFailure(fail('CLOSED', t('agent_provider_66'), false, { path: snap.path }));
      const changed = session.revision !== snap.revision;
      return extractFor(session, snap.sheet, snap.range, args, changed ? t('agent_provider_67') : undefined);
    }
    const session = host.active();
    const selection = session?.selection;
    if (!session || !selection) throw new ToolFailure(fail('NO_SELECTION', t('agent_provider_68'), true));
    return extractFor(session, session.workbook.sheets[selection.sheet]?.name, selection.range, args);
  }

  return {
    protocol: 'agentinterop',
    protocolVersion: 1,
    async describe() {
      return structuredClone({
        provider: { id: PROVIDER_ID, name: 'Excel Hands', version: options.version, description: t('agent_provider_69') },
        instructions: INSTRUCTIONS, tools: TOOLS,
      });
    },
    editor: {
      async capture(ctx) {
        checkAbort(ctx);
        const session = host.active();
        if (!session) return null;
        const scope: TurnScope = { providerId: PROVIDER_ID, path: session.path, sessionId: session.sessionId, incarnation: session.sessionId,
          documentEpoch: session.sessionId, revision: session.revision, contextId: token('ctx'), capturedAt: now().toISOString() };
        const selection = session.selection;
        if (selection) {
          const sheet = session.workbook.sheets[selection.sheet];
          const selectionId = token('sel');
          snapshots.set(selectionId, { path: session.path, sessionId: session.sessionId, sheet: sheet.name, range: selection.range, revision: session.revision });
          if (snapshots.size > 64) snapshots.delete(snapshots.keys().next().value as string);
          const size = rangeSize(selection.range);
          const text = size.cells <= SCOPE_INLINE_CELLS
            ? extractRange(session.path.split('/').pop() ?? session.path, sheet, selection.range, { ...DEFAULT_EXTRACT, format: 'markdown' }, locale).text.slice(0, 20_000)
            : t('agent_provider_70', [sheet.name, rangeToA1(selection.range), size.cells]);
          scope.selection = { selectionId, handles: [`${sheet.name}!${rangeToA1(selection.range)}`], text };
        }
        return scope;
      },
      async openDocuments(ctx) {
        checkAbort(ctx);
        return host.sessions().map(s => ({ path: s.path, sessionId: s.sessionId, incarnation: s.sessionId, documentEpoch: s.sessionId,
          hasView: true, dirty: s.dirty, heldForAgent: [] }));
      },
      async release() { /* read-only sessions are not leased */ },
      async reveal(ctx, target) {
        checkAbort(ctx);
        const path = target?.document?.path;
        if (typeof path !== 'string' || !/\.xlsx$/i.test(path)) throw new ToolFailure(fail('INVALID_ARGUMENT', t('agent_provider_71'), false));
        await host.reveal(path);
        return { revealed: true, located: true };
      },
    },
    async callTool(name, args, ctx) {
      if (disposed) return fail('CLOSED', t('agent_provider_72'), false);
      try {
        checkAbort(ctx);
        if (name === 'list_workbooks') return await listWorkbooks();
        if (name === 'get_selection') return await getSelection(args ?? {}, ctx);
        if (name === 'read_range') {
          // A caller who does not know the size of a table guesses a range, and the columns past the guess are missed.
          const given = args?.range === undefined ? undefined : rangeArgs(args);
          const sheetName = given ? given.sheet : typeof args?.sheet === 'string' ? args.sheet : undefined;
          const session = await sessionFor(typeof args?.path === 'string' ? args.path : undefined, ctx);
          checkAbort(ctx);
          const sheet = session.sheetByName(sheetName);
          if (!given) return extractFor(session, sheetName, (sheet && sheetDataExtent(sheet)) ?? { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }, args ?? {}, undefined, false, true);
          const shown = withinData(sheet, given.range, args ?? {});
          return extractFor(session, sheetName, shown, args ?? {}, undefined, false, true, shown === given.range ? undefined : given.range);
        }
        if (name === 'find_cells') {
          const problems: string[] = [];
          if (typeof args?.path !== 'string' || !args.path.length || args.path.length > 1024) problems.push(t('find_problem_path'));
          if (typeof args?.query !== 'string' || !args.query.trim() || args.query.length > 200) problems.push(t('find_problem_query'));
          if (args?.match !== undefined && args.match !== 'exact' && args.match !== 'contains') problems.push(t('find_problem_match'));
          if (args?.sheet !== undefined && (typeof args.sheet !== 'string' || !args.sheet.length || args.sheet.length > 64)) problems.push(t('find_problem_sheet'));
          if (args?.columns !== undefined) {
            if (!Array.isArray(args.columns) || args.columns.length > 64) problems.push(t('find_problem_columns'));
            // Entries past the 65th add nothing once the length problem is reported, and would only grow the error.
            if (Array.isArray(args.columns)) args.columns.slice(0, 65).forEach((c, i) => { if (typeof c !== 'string' || !/^[A-Za-z]{1,3}$/.test(c) || lettersToCol(c) > MAX_COLS) problems.push(t('find_problem_column', [`columns[${i}]`])); });
          }
          if (args?.limit !== undefined && (typeof args.limit !== 'number' || !Number.isInteger(args.limit) || args.limit < 1 || args.limit > 100)) problems.push(t('find_problem_limit'));
          if (problems.length) return fail('INVALID_ARGUMENT', problems.join('\n'), true, { problems });
          const session = await sessionFor(args.path as string, ctx);
          const sheets = args.sheet === undefined ? session.workbook.sheets : session.workbook.sheets.filter(s => s.name === args.sheet);
          if (!sheets.length && args.sheet !== undefined) throw missingSheet(session, args.sheet as string, 'agent_provider_48');
          const data = findCells(sheets, session.path, args.query as string, (args.match ?? 'exact') as 'exact' | 'contains', args.columns as string[] | undefined, (args.limit ?? 20) as number, () => checkAbort(ctx));
          let sizeCut = false;
          const render = (): ToolResult => {
            data.shown = data.matches.length; data.truncated = data.total > data.shown;
            const firstRows = data.firstRows.filter(r => data.matches.some(m => m.sheet === r.sheet));
            const lines = [t('find_summary', [data.path, JSON.stringify(data.query), t(data.match === 'exact' ? 'find_exact' : 'find_contains'), data.sheetCount > 10 || data.sheetCount > data.sheets.length || data.sheets.join(', ').length > 10000 ? t('find_sheets_count', [data.sheetCount]) : t('find_sheets_names', [data.sheets.join(', ')]), t('find_columns_summary', [data.columns?.join(', ') || t('find_all')]), data.scannedCells, t(data.total === 1 ? 'find_match_one' : 'find_match_count', [data.total])])];
            if (!data.total) lines.push(t('find_zero'));
            if (data.containsTotal !== undefined) lines.push(t('find_contains_total', [data.containsTotal]));
            if (data.truncated) lines.push(t('find_more', [data.total, data.shown]));
            if (sizeCut) lines.push(t('find_size', [data.shown]));
            if (data.uncalculated) lines.push(t('find_uncalculated', [data.uncalculated]));
            for (const m of data.matches) lines.push(`${m.sheet}!${m.cell}${m.label ? ` (${t('find_label', [m.column, firstRows.find(r => r.sheet === m.sheet)?.row ?? 1, JSON.stringify(m.label)])})` : ''}: ${JSON.stringify(m.text)}${m.read ? ` \u00b7 ${t('find_read')} ${JSON.stringify(m.read)}` : ''}`);
            for (const row of firstRows) lines.push(`${t('find_labels', [row.sheet, row.row])}: ${Object.entries(row.labels).map(([k, v]) => `${k} ${v.replace(/\s+/g, ' ')}`).join(' | ')}${row.truncated ? ' \u2026' : ''}`);
            return { content: [{ type: 'text', text: lines.join('\n') }], structuredContent: { ...data, firstRows }, _meta: { 'dev.agentinterop/resource': { path: session.path } } };
          };
          let result = render();
          while (resultLength(result) >= 40000 && data.matches.length) { data.matches.pop(); sizeCut = true; result = render(); }
          while (resultLength(result) >= 40000 && data.sheets.length) { data.sheets.pop(); Object.assign(data, { sheetsTruncated: true }); result = render(); }
          return result;
        }
        if (name === 'aggregate_range') {
          const { sheet: sheetName, range } = rangeArgs(args ?? {});
          const session = await sessionFor(typeof args?.path === 'string' ? args.path : undefined, ctx);
          checkAbort(ctx);
          const sheet = session.sheetByName(sheetName);
          if (!sheet) throw missingSheet(session, sheetName, 'agent_provider_73');
          let result: ReturnType<typeof aggregateRange>;
          try {
            result = aggregateRange(sheet, range, { groupBy: jsonText(args?.groupBy), ...(typeof args?.value === 'string' ? { value: args.value } : {}),
              ...(typeof args?.function === 'string' ? { fn: args.function as AggregateFunction } : {}), ...(typeof args?.sort === 'string' ? { sort: args.sort as AggregateSort } : {}),
              ...(args?.where !== undefined ? { where: args.where } : {}),
              ...(args?.limit !== undefined ? { limit: args.limit as number } : {}), ...(typeof args?.header === 'boolean' ? { header: args.header } : {}) }, locale);
          } catch (error) {
            if (error instanceof AggregateError) return fail('INVALID_ARGUMENT', error.message, true, { problems: error.problems });
            throw error;
          }
          const scale = result.valueScale, screenUnit = scale && scale.cells === undefined ? scale.dividedBy : 1;
          const shownValue = (value: number | null) => value === null ? 'null' : result.valueFormat === 'percent' ? `${toPercent(value)}%`
            : screenUnit > 1 ? t('scale_value', [value, divided(value, screenUnit)]) : String(value);
          // An explicit mean of a rate column carries two series: the ratio of the sums and the plain mean, each under its own name.
          const both = result.ratioOfSums && result.chart.series;
          const tidy = (value: number | null) => value === null ? 'null' : result.valueFormat === 'percent' ? `${(value * 100).toFixed(1)}%` : String(Number(value.toPrecision(12)));
          const extent = extentInfo(sheetDataExtent(sheet), { path: session.path, sheet: sheet.name }, range, args, true);
          const lines = [
            t('agent_provider_74', [session.path, result.sheet, result.range, result.groupColumn, result.valueColumn ? `${result.valueColumn} ` : '', result.function, result.groupCount, result.truncated ? t('agent_provider_75', [result.groups.length]) : '']),
            t('agent_provider_76', [result.validRows, result.totalRows, result.excludedRows > result.uncalculatedValues ? t('agent_provider_77', [result.excludedRows - result.uncalculatedValues]) : '', result.missingGroupRows ? t('agent_provider_78', [result.missingGroupRows]) : '', result.uncalculatedValues ? t('agent_provider_79', [result.uncalculatedValues]) : ''])
              + (result.headerRow ? t('aggregate_header', [headerRowText(result)]) : '') + (result.leftOutTotalRows ? t('aggregate_total_rows', [leftOutText(result, t)]) : '')
              + (result.mergedRows ? t('aggregate_merged', [result.mergedRows]) : ''),
            ...(result.where ? [(() => {
              const w = result.where;
              const symbols = { eq: '=', ne: '≠', contains: t('where_contains'), gt: '>', gte: '≥', lt: '<', lte: '≤' };
              // Text values are always quoted so a value cannot read as another condition; ordered values are validated numbers or dates.
              const description = w.conditions.map(c => `${c.column} ${symbols[c.op]} ${['eq', 'ne', 'contains'].includes(c.op) ? JSON.stringify(c.value) : c.value}`).join(t('where_and'));
              const details = w.incomparableByCondition.map((count, i) => count ? `where[${i}] ${count}` : '').filter(Boolean).join(', ');
              const percentNote = (w.percentConditions ?? []).map(c => '\n' + t('where_fraction', [c.column, c.shown, c.stored, c.value, c.comparedAsPercent, c.fraction])).join('');
              const scaleNote = (w.scaledConditions ?? []).map(c => '\n' + t('where_scaled', [c.column, thousands(c.dividedBy), c.stored, c.shown, c.value, c.inScreenUnit, c.storedFor])).join('');
              return t('where_result', [description, w.checkedRows, w.matchedRows, w.mismatchedRows, w.incomparableRows]) + (details ? t('where_incomparable', [details]) : '') + percentNote + scaleNote;
            })()] : []),
            extent.text,
            ...((result.function === 'sum' || result.function === 'count') ? [t('agent_provider_80', [result.function, shownValue(result.total ?? null)])] : result.overall == null ? [] : both ? [t('result_ratio_overall', [both[0].name, tidy(result.overallRatioOfSums ?? null), both[1].name, tidy(result.overall)])] : [t('agent_provider_81', [result.function, shownValue(result.overall)])]),
            ...(result.function === 'sum' && result.total === null ? [t('result_empty_sum')] : []),
            ...(result.cachedFormulaValues ? [t('result_formula_cache', [result.cachedFormulaValues])] : []),
            ...(result.defaultPercentMean ? [t('result_percent_mean')] : []),
            ...(result.function === 'ratio' && result.ratio ? [t('result_ratio', [result.valueColumn ?? '', result.ratio.numerator, result.ratio.denominator])] : []),
            ...(session.dirty ? [t('agent_provider_82')] : []),
            ...result.groups.map((g, i) => both ? t('result_ratio_row', [g.group, both[0].name, tidy(result.ratioOfSums?.[i].value ?? null), both[1].name, tidy(g.value), g.rows]) : t('agent_provider_83', [g.group, shownValue(g.value), g.share !== undefined && g.share !== null ? ` (${(g.share * 100).toFixed(1)}%)` : '', g.changeRate !== undefined && g.changeRate !== null ? t('agent_provider_84', [(g.changeRate * 100).toFixed(1)]) : '', g.rows])),
            ...(scale ? [t(screenUnit > 1 ? 'aggregate_scale' : 'aggregate_scale_some', [result.valueColumn ?? '', thousands(scale.dividedBy), scale.stored, scale.shown, scale.cells ?? 0, scaleName(scale.dividedBy)])] : []),
          ];
          const response: ToolResult = { content: [{ type: 'text', text: lines.join('\n') }],
            structuredContent: { path: session.path, revision: session.revision, dirty: session.dirty, ...result, dataExtent: extent.data } as unknown as JsonObject,
            _meta: { 'dev.agentinterop/resource': { path: session.path } } };
          addOtherSheets(response, session, sheet.name, extent.text);
          if (resultLength(response) > 40_000) return fail('RANGE_TOO_LARGE', `${t('result_large')} ${t('result_limit')}`, true, { suggestion: t('result_limit') });
          const duplicateLabels = result.groups.map(g => g.group).filter((label, i, all) => all.indexOf(label) !== i);
          if (duplicateLabels.length) {
            const indices = result.groups.flatMap((g, i) => duplicateLabels.includes(g.group) ? [i + 1] : []);
            addFacts(response, t('wp6_groups', [indices.join(', ')]));
          }
          return response;
        }
        return fail('INVALID_ARGUMENT', t('agent_provider_85'), true, { available: TOOLS.map(t => t.name as string) });
      } catch (error) {
        if (error instanceof ToolFailure) return error.result;
        return fail('INTERNAL', t('agent_provider_86', [String((error as Error).message ?? error)]), false);
      }
    },
    async dispose() { disposed = true; snapshots.clear(); },
  };
}
