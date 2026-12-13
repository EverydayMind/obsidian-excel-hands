import { getLocale, translator, type Locale } from '../i18n/locale';
import { DEFAULT_EXTRACT, type ExtractFormat, MAX_AGENT_CELLS, type ValueMode, extractRange, unknownColumns } from '../extract';
import type { WorkbookSession } from '../session';
import { type RangeRef, parseRange, rangeSize, rangeToA1 } from '../xlsx/address';
import { AGGREGATE_FUNCTIONS, AGGREGATE_SORTS, AggregateError, type AggregateFunction, type AggregateSort, aggregateRange, toPercent } from '../aggregate';

/**
 * agentinterop v1 provider. An agent host (Verbex) finds this object on the plugin instance under
 * AGENT_CAPABILITY_PROVIDER and calls describe()/callTool(). It knows nothing about any particular host.
 * Every tool here has the read effect: the model gets cells, never a way to change the workbook (DECISIONS 4).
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
        type: 'object', additionalProperties: false, required: ['range'],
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

  function extractFor(session: WorkbookSession, sheetName: string | undefined, range: RangeRef, args: JsonObject, revisionNote?: string, sizing = false): ToolResult {
    const sheet = session.sheetByName(sheetName);
    if (!sheet) throw new ToolFailure(fail('SHEET_NOT_FOUND', t('agent_provider_48', [sheetName]), true, { available: session.workbook.sheets.map(s => s.name) }));
    const size = rangeSize(range);
    if (size.cells > MAX_AGENT_CELLS) {
      throw new ToolFailure(fail('RANGE_TOO_LARGE', t('agent_provider_49', [size.cells, MAX_AGENT_CELLS]), true,
        { cells: size.cells, max: MAX_AGENT_CELLS, suggestion: t('agent_provider_50', [rangeToA1({ start: range.start, end: { row: Math.min(range.end.row, range.start.row + Math.floor(MAX_AGENT_CELLS / size.cols) - 1), col: range.end.col } })]) }));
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
    const notes = [
      t('agent_provider_52', [session.path, e.sheet, e.range, e.cells, e.tokens, e.valueMode === 'values' ? t('agent_provider_53') : e.valueMode === 'raw' ? t('agent_provider_54') : t('agent_provider_55')]),
      ...(session.dirty ? [t('agent_provider_56')] : []),
      ...(e.formulaCells ? [t('agent_provider_57', [e.formulaCells])] : []),
      ...(e.uncalculated ? [t('agent_provider_58', [e.uncalculated])] : []),
      ...(e.unavailableFormulas ? [t('agent_provider_59', [e.unavailableFormulas])] : []),
      ...(revisionNote ? [revisionNote] : []),
    ];
    const result: ToolResult = {
      content: [{ type: 'text', text: `${notes.join('\n')}\n\n${e.text}` }],
      structuredContent: { path: session.path, sheet: e.sheet, range: e.range, revision: session.revision, sessionId: session.sessionId, dirty: session.dirty,
        cells: e.cells, valueMode: e.valueMode, formulaCells: e.formulaCells, uncalculated: e.uncalculated, unavailableFormulas: e.unavailableFormulas, columns: e.data.columns, rows: e.data.rows as Json },
      _meta: { 'dev.agentinterop/resource': { path: session.path } },
    };
    if (!sizing && resultLength(result) > 40_000) {
      let low = range.start.row, high = range.end.row - 1, best: RangeRef | undefined;
      while (low <= high) {
        const mid = Math.floor((low + high) / 2), candidate = { start: range.start, end: { row: mid, col: range.end.col } };
        if (resultLength(extractFor(session, sheetName, candidate, args, revisionNote, true)) <= 40_000) { best = candidate; low = mid + 1; } else high = mid - 1;
      }
      const suggestion = best ? rangeToA1(best) : t('result_columns');
      throw new ToolFailure(fail('RANGE_TOO_LARGE', `${t('result_large')} ${best ? t('result_range', [suggestion]) : suggestion}`, true, { suggestion }));
    }
    return result;
  }

  function rangeArgs(args: JsonObject): { sheet?: string; range: RangeRef } {
    if (typeof args.range !== 'string') throw new ToolFailure(fail('INVALID_ARGUMENT', t('agent_provider_60'), true, { path: 'range' }));
    try {
      const parsed = parseRange(args.range, locale);
      const sheet = typeof args.sheet === 'string' ? args.sheet : parsed.sheet;
      return { ...(sheet === undefined ? {} : { sheet }), range: parsed.range };
    } catch (error) {
      throw new ToolFailure(fail('INVALID_ARGUMENT', (error as Error).message, true, { path: 'range', suggestion: t('agent_provider_61') }));
    }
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
          const { sheet, range } = rangeArgs(args ?? {});
          const session = await sessionFor(typeof args?.path === 'string' ? args.path : undefined, ctx);
          checkAbort(ctx);
          return extractFor(session, sheet, range, args ?? {});
        }
        if (name === 'aggregate_range') {
          const { sheet: sheetName, range } = rangeArgs(args ?? {});
          const session = await sessionFor(typeof args?.path === 'string' ? args.path : undefined, ctx);
          checkAbort(ctx);
          const sheet = session.sheetByName(sheetName);
          if (!sheet) throw new ToolFailure(fail('SHEET_NOT_FOUND', t('agent_provider_73', [sheetName]), true, { available: session.workbook.sheets.map(s => s.name) }));
          let result: ReturnType<typeof aggregateRange>;
          try {
            result = aggregateRange(sheet, range, { groupBy: jsonText(args?.groupBy), ...(typeof args?.value === 'string' ? { value: args.value } : {}),
              ...(typeof args?.function === 'string' ? { fn: args.function as AggregateFunction } : {}), ...(typeof args?.sort === 'string' ? { sort: args.sort as AggregateSort } : {}),
              ...(args?.limit !== undefined ? { limit: args.limit as number } : {}), ...(typeof args?.header === 'boolean' ? { header: args.header } : {}) }, locale);
          } catch (error) {
            if (error instanceof AggregateError) return fail('INVALID_ARGUMENT', error.message, true);
            throw error;
          }
          const shownValue = (value: number | null) => value === null ? 'null' : result.valueFormat === 'percent' ? `${toPercent(value)}%` : String(value);
          const lines = [
            t('agent_provider_74', [session.path, result.sheet, result.range, result.groupColumn, result.valueColumn ? `${result.valueColumn} ` : '', result.function, result.groupCount, result.truncated ? t('agent_provider_75', [result.groups.length]) : '']),
            t('agent_provider_76', [result.validRows, result.totalRows, result.excludedRows ? t('agent_provider_77', [result.excludedRows]) : '', result.missingGroupRows ? t('agent_provider_78', [result.missingGroupRows]) : '', result.uncalculatedValues ? t('agent_provider_79', [result.uncalculatedValues]) : '']),
            ...((result.function === 'sum' || result.function === 'count') ? [t('agent_provider_80', [result.function, shownValue(result.total ?? null)])] : result.overall != null ? [t('agent_provider_81', [result.function, shownValue(result.overall)])] : []),
            ...(result.function === 'sum' && result.total === null ? [t('result_empty_sum')] : []),
            ...(result.cachedFormulaValues ? [t('result_formula_cache', [result.cachedFormulaValues])] : []),
            ...(result.defaultPercentMean ? [t('result_percent_mean')] : []),
            ...(session.dirty ? [t('agent_provider_82')] : []),
            ...result.groups.map(g => t('agent_provider_83', [g.group, shownValue(g.value), g.share !== undefined && g.share !== null ? ` (${(g.share * 100).toFixed(1)}%)` : '', g.changeRate !== undefined && g.changeRate !== null ? t('agent_provider_84', [(g.changeRate * 100).toFixed(1)]) : '', g.rows])),
          ];
          const response: ToolResult = { content: [{ type: 'text', text: lines.join('\n') }],
            structuredContent: { path: session.path, revision: session.revision, dirty: session.dirty, ...result } as unknown as JsonObject,
            _meta: { 'dev.agentinterop/resource': { path: session.path } } };
          return resultLength(response) > 40_000 ? fail('RANGE_TOO_LARGE', `${t('result_large')} ${t('result_limit')}`, true, { suggestion: t('result_limit') }) : response;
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
