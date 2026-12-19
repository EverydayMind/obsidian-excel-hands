import { ItemView, Notice, TFile, type Editor, type ViewStateResult, type WorkspaceLeaf } from 'obsidian';
import { AGGREGATE_FUNCTIONS, AGGREGATE_SORTS, AggregateError, aggregateRange, type AggregateFunction, type AggregateOptions, type AggregateSort, type WhereCondition, type WhereOp } from './aggregate';
import { getLocale, t } from './i18n/locale';
import { aggregateInputComplete, aggregateInputKey, aggregateMessage, aggregatePresentation, blockInsertion, calculationLabels, columnChoices, findBySheet, findPresentation, insertionPosition, type FindMatch, type SearchOrigin } from './resultModel';
import { isXlsxExtension } from './policy';
import type { WorkbookSession } from './session';
import { colToLetters, lettersToCol, normalizeRange, parseRange, rangeSize, rangeToA1, type RangeRef } from './xlsx/address';
import { sheetDataExtent, type SheetData } from './xlsx/model';

export const RESULT_VIEW_TYPE = 'excel-hands-result-view';
export type ResultMode = 'find' | 'aggregate';
export interface ResultSelection { sheet: string; range: RangeRef }
export interface ResultSource { session: WorkbookSession; origin: SearchOrigin }
export interface NoteDestination { editor: Editor; name: string }

export interface ResultHost {
  openResultSession(path: string): WorkbookSession | undefined;
  loadResultSource(path: string, signal: AbortSignal): Promise<ResultSource | undefined>;
  currentResultSelection(path: string): ResultSelection | undefined;
  openResultCell(path: string, origin: SearchOrigin, match: FindMatch, current: () => boolean): Promise<boolean>;
  noteDestination(): NoteDestination | undefined;
}

interface ResultState {
  mode: ResultMode;
  path: string;
  query?: string;
  exact?: boolean;
  sheet?: string;
  range?: string;
  choices?: AggregateChoices;
}

type ConditionInput = Omit<WhereCondition, 'op'> & { op: WhereOp | '' };
interface AggregateChoices {
  header: boolean;
  grouping: string;
  calculation: AggregateFunction;
  value: string;
  sort: AggregateSort;
  conditions: ConditionInput[];
}
const sortLabels = { desc: 'panel_desc', asc: 'panel_asc', label: 'panel_label', original: 'panel_original' } as const;
const comparisons: Record<WhereOp, () => string> = {
  eq: () => t('panel_eq'), ne: () => t('panel_ne'), contains: () => t('panel_contains'),
  gt: () => '>', gte: () => '≥', lt: () => '<', lte: () => '≤',
};

function button(parent: HTMLElement, caption: string, action: () => void): HTMLButtonElement {
  const el = parent.createEl('button', { text: caption, attr: { type: 'button' } });
  el.onclick = action;
  return el;
}

function checkbox(parent: HTMLElement, caption: string, checked: boolean, change: (value: boolean) => void): void {
  const label = parent.createEl('label', { cls: 'eh-result-check' });
  const input = label.createEl('input', { type: 'checkbox' });
  label.appendText(caption);
  input.checked = checked;
  input.onchange = () => change(input.checked);
}

function select<T extends string>(parent: HTMLElement, caption: string, choices: readonly { value: T; label: string }[], value: T, change: (value: T) => void): HTMLSelectElement {
  const label = parent.createEl('label', { cls: 'eh-result-field' });
  label.createSpan({ text: caption });
  const input = label.createEl('select');
  setOptions(input, choices, value);
  input.onchange = () => {
    const picked = choices.find(choice => choice.value === input.value);
    if (picked) change(picked.value);
  };
  return input;
}

function setOptions(input: HTMLSelectElement, choices: readonly { value: string; label: string }[], value: string): void {
  input.empty();
  for (const choice of choices) input.createEl('option', { value: choice.value, text: choice.label });
  input.value = value;
}

export class ExcelResultView extends ItemView {
  private state?: ResultState;
  private findSheet?: string;
  private selection?: ResultSelection;
  private effectiveRange?: RangeRef;
  private header = true;
  private grouping = '';
  private calculation: AggregateFunction = 'count';
  private value = '';
  private sort: AggregateSort = 'desc';
  private conditions: ConditionInput[] = [];
  private lastAggregateKey?: string;
  private generation = 0;
  private controller?: AbortController;
  private unwatch?: () => void;
  private queryInput?: HTMLInputElement;
  private sheetInput?: HTMLSelectElement;
  private runButton?: HTMLButtonElement;
  private insertButton?: HTMLButtonElement;
  private insertTooltip?: HTMLElement;
  private selectionButton?: HTMLButtonElement;
  private controls?: HTMLElement;
  private status?: HTMLElement;
  private stale?: HTMLElement;
  private results?: HTMLElement;

  constructor(leaf: WorkspaceLeaf, private readonly host: ResultHost) { super(leaf); }
  getViewType(): string { return RESULT_VIEW_TYPE; }
  getDisplayText(): string { return t('panel_title'); }
  getIcon(): string { return 'search'; }

  async onOpen(): Promise<void> {
    await super.onOpen();
    const workspace = this.app.workspace;
    this.registerEvent(workspace.on('layout-change', () => this.refreshDestinations()));
    this.registerEvent(workspace.on('active-leaf-change', () => this.refreshDestinations()));
    this.registerEvent(workspace.on('file-open', () => this.refreshDestinations()));
    this.draw();
  }

  async onClose(): Promise<void> { this.cancel(); this.contentEl.empty(); }

  cancel(): void {
    this.invalidate();
    this.unwatch?.();
    this.unwatch = undefined;
  }

  private invalidate(): void {
    this.generation++;
    this.controller?.abort();
    this.controller = undefined;
  }

  getState(): Record<string, unknown> {
    if (!this.state || !this.workbookFile(this.state.path)) return {};
    if (this.state.mode !== 'aggregate') return { ...this.state };
    const choices: AggregateChoices = {
      header: this.header, grouping: this.grouping, calculation: this.calculation, value: this.value, sort: this.sort,
      conditions: this.conditions.map(condition => ({ ...condition })),
    };
    return { ...this.state, choices };
  }

  async setState(raw: unknown, result: ViewStateResult): Promise<void> {
    this.reset();
    this.state = undefined;
    const state = raw as Partial<ResultState> | null;
    if (typeof state?.path === 'string' && this.workbookFile(state.path) && (state.mode === 'find' || state.mode === 'aggregate')) {
      this.state = { mode: state.mode, path: state.path };
      if (typeof state.query === 'string') this.state.query = state.query.slice(0, 200);
      if (typeof state.exact === 'boolean') this.state.exact = state.exact;
      if (typeof state.sheet === 'string') this.state.sheet = state.sheet;
      if (state.mode === 'find') this.findSheet = this.state.sheet;
      else if (typeof state.range === 'string' && this.state.sheet !== undefined) {
        try {
          this.selection = { sheet: this.state.sheet, range: normalizeRange(parseRange(state.range).range) };
          this.state.range = rangeToA1(this.selection.range);
        } catch { /* A saved range may no longer be usable. */ }
        this.restoreChoices(state.choices);
      }
    }
    await super.setState(raw, result);
    this.draw();
  }

  show(file: TFile, mode: ResultMode, selection?: ResultSelection): void {
    this.reset();
    this.state = { mode, path: file.path };
    this.setSelection(selection);
    this.draw();
    this.saveState();
    if (mode === 'aggregate' && selection) void this.run();
  }

  focusQuery(): void { this.queryInput?.focus(); }

  private reset(): void {
    this.cancel();
    this.findSheet = undefined;
    this.selection = undefined;
    this.effectiveRange = undefined;
    this.header = true;
    this.grouping = '';
    this.calculation = 'count';
    this.value = '';
    this.sort = 'desc';
    this.conditions = [];
    this.lastAggregateKey = undefined;
  }

  /** Takes back the person's aggregate choices from a saved layout; anything unexpected keeps its default. */
  private restoreChoices(raw: unknown): void {
    if (!raw || typeof raw !== 'object') return;
    const saved = raw as Partial<Record<keyof AggregateChoices, unknown>>;
    const column = (value: unknown) => typeof value === 'string' && (value === '' || /^[A-Z]{1,3}$/.test(value));
    if (typeof saved.header === 'boolean') this.header = saved.header;
    if (column(saved.grouping)) this.grouping = saved.grouping as string;
    if ((AGGREGATE_FUNCTIONS as readonly unknown[]).includes(saved.calculation)) this.calculation = saved.calculation as AggregateFunction;
    if (column(saved.value)) this.value = saved.value as string;
    if ((AGGREGATE_SORTS as readonly unknown[]).includes(saved.sort)) this.sort = saved.sort as AggregateSort;
    if (Array.isArray(saved.conditions)) {
      this.conditions = saved.conditions.slice(0, 4).flatMap((item: unknown) => {
        const condition = item as Partial<Record<keyof ConditionInput, unknown>> | null;
        if (!condition || !column(condition.column) || typeof condition.value !== 'string') return [];
        const op = condition.op === '' || Object.hasOwn(comparisons, condition.op as string) ? condition.op as WhereOp | '' : '';
        return [{ column: condition.column as string, op, value: condition.value.slice(0, 200) }];
      });
    }
  }

  private workbookFile(path: string): TFile | undefined {
    const file = this.app.vault.getAbstractFileByPath(path);
    return file instanceof TFile && isXlsxExtension(file.extension) ? file : undefined;
  }

  private saveState(): void { this.app.workspace.requestSaveLayout(); }

  private setSelection(selection: ResultSelection | undefined): void {
    if (!this.state || this.state.mode !== 'aggregate') return;
    this.selection = selection && { sheet: selection.sheet, range: normalizeRange(selection.range) };
    this.effectiveRange = undefined;
    this.state.sheet = this.selection?.sheet;
    this.state.range = this.selection && rangeToA1(this.selection.range);
  }

  private switchMode(mode: ResultMode): void {
    const state = this.state;
    if (!state || state.mode === mode) return;
    this.cancel();
    this.lastAggregateKey = undefined;
    state.mode = mode;
    state.sheet = this.findSheet;
    state.range = undefined;
    if (mode === 'aggregate') this.setSelection(this.host.currentResultSelection(state.path) ?? this.selection);
    this.draw();
    this.saveState();
    if (mode === 'find') this.focusQuery();
    else if (this.selection) void this.run();
  }

  private draw(): void {
    const root = this.contentEl;
    root.empty();
    root.addClass('eh-result');
    this.queryInput = this.sheetInput = undefined;
    this.runButton = this.insertButton = this.selectionButton = undefined;
    this.insertTooltip = undefined;
    const state = this.state;
    if (!state) return;
    root.createEl('h4', { text: state.path.split('/').pop(), attr: { title: state.path } });
    const toolbar = root.createDiv({ cls: 'eh-result-actions' });
    button(toolbar, t('panel_find_mode'), () => this.switchMode('find')).setAttribute('aria-pressed', String(state.mode === 'find'));
    button(toolbar, t('panel_aggregate_mode'), () => this.switchMode('aggregate')).setAttribute('aria-pressed', String(state.mode === 'aggregate'));
    this.runButton = button(toolbar, t('panel_rerun'), () => void this.run(true));
    this.controls = root.createDiv({ cls: 'eh-result-controls' });
    this.status = root.createDiv({ cls: 'eh-result-status', attr: { role: 'status' } });
    this.stale = root.createDiv({ cls: 'eh-result-status', attr: { role: 'status' } });
    this.results = root.createDiv();
    if (state.mode === 'find') this.drawFindControls(state);
    else {
      this.selectionButton = button(toolbar, t('panel_current_selection'), () => this.useCurrentSelection());
      this.showSelection();
      this.runButton.disabled = !this.selection;
      if (!this.selection) this.status.setText(t('panel_select_range'));
    }
    this.refreshDestinations();
  }

  private drawFindControls(state: ResultState): void {
    const controls = this.controls!;
    const caption = t('panel_query');
    const label = controls.createEl('label', { cls: 'eh-result-field' });
    label.createSpan({ text: caption });
    const query = this.queryInput = label.createEl('input', { type: 'search', value: state.query ?? '', attr: { maxlength: '200' } });
    query.oninput = () => {
      state.query = query.value;
      this.findInputChanged();
    };
    query.onkeydown = event => {
      if (event.key !== 'Enter' || event.isComposing) return;
      event.preventDefault();
      void this.run(true);
    };
    checkbox(controls, t('panel_exact'), state.exact === true, value => { state.exact = value; this.findInputChanged(); });
    const sheet = controls.createEl('label', { cls: 'eh-result-field' });
    sheet.createSpan({ text: t('panel_sheet') });
    this.sheetInput = sheet.createEl('select');
    this.showSheets(this.host.openResultSession(state.path));
    this.sheetInput.onchange = () => {
      this.findSheet = this.sheetInput?.value || undefined;
      state.sheet = this.findSheet;
      this.findInputChanged();
      if (state.query?.trim()) void this.run(true);
    };
    this.runButton!.disabled = !query.value.trim();
  }

  private showSheets(session?: WorkbookSession): void {
    if (!this.sheetInput) return;
    const names = session?.workbook.sheets.map(sheet => sheet.name) ?? (this.findSheet ? [this.findSheet] : []);
    if (this.findSheet && !names.includes(this.findSheet)) names.push(this.findSheet);
    setOptions(this.sheetInput, [{ value: '', label: t('panel_all_sheets') },
      ...names.map(name => ({ value: name, label: name }))], this.findSheet ?? '');
  }

  private findInputChanged(): void {
    this.cancel();
    this.clearResults();
    this.status?.setText('');
    this.runButton!.disabled = !this.state?.query?.trim();
    this.saveState();
  }

  private showSelection(range = this.effectiveRange ?? this.selection?.range): void {
    if (!range || !this.selection) return;
    this.controls?.createDiv({ cls: 'eh-result-range', text: this.selection.sheet + '!' + rangeToA1(range) });
  }

  private useCurrentSelection(): void {
    if (!this.state) return;
    const selection = this.host.currentResultSelection(this.state.path);
    if (!selection) { this.refreshDestinations(); return; }
    this.cancel();
    this.setSelection(selection);
    this.lastAggregateKey = undefined;
    this.draw();
    this.saveState();
    void this.run();
  }

  private drawAggregateControls(sheet: SheetData, range: RangeRef): void {
    const controls = this.controls!;
    controls.empty();
    this.showSelection(range);
    if (rangeSize(this.selection!.range).cells === 1) controls.createDiv({ text: t('panel_extent', [rangeToA1(range)]) });
    const choices = columnChoices(sheet, range, this.header);
    const update = () => { this.saveState(); void this.run(); };
    const redraw = () => { this.drawAggregateControls(sheet, range); update(); };
    checkbox(controls, t('panel_first_header'), this.header, value => { this.header = value; redraw(); });
    select(controls, t('panel_group_column'), choices, this.grouping, value => { this.grouping = value; update(); });
    select(controls, t('panel_calculation'), AGGREGATE_FUNCTIONS.map(value => ({ value, label: t(calculationLabels[value]) })),
      this.calculation, value => { this.calculation = value; redraw(); });
    select(controls, t('panel_value_column'), [{ value: '', label: t(this.calculation === 'count' ? 'panel_none' : 'panel_choose') }, ...choices],
      this.value, value => { this.value = value; update(); });
    select(controls, t('panel_sort'), AGGREGATE_SORTS.map(value => ({ value, label: t(sortLabels[value]) })),
      this.sort, value => { this.sort = value; update(); });
    for (const condition of this.conditions) {
      const row = controls.createDiv({ cls: 'eh-result-condition' });
      select(row, t('panel_condition_column'), [{ value: '', label: t('panel_choose') }, ...choices], condition.column,
        value => { condition.column = value; update(); });
      select(row, t('panel_condition_op'), [{ value: '', label: t('panel_choose') }, ...Object.entries(comparisons).map(([value, label]) => ({ value: value as WhereOp, label: label() }))],
        condition.op, value => { condition.op = value; update(); });
      const label = row.createEl('label', { cls: 'eh-result-field' });
      label.createSpan({ text: t('panel_condition_value') });
      const value = label.createEl('input', { value: condition.value, attr: { maxlength: '200' } });
      const commit = () => {
        const text = value.value.trim();
        if (text === condition.value) return;
        condition.value = text;
        update();
      };
      value.onblur = commit;
      value.onkeydown = event => {
        if (event.key !== 'Enter' || event.isComposing) return;
        event.preventDefault();
        commit();
      };
      button(row, t('panel_remove_condition'), () => {
        this.conditions = this.conditions.filter(item => item !== condition);
        redraw();
      });
    }
    button(controls, t('panel_add_condition'), () => {
      if (this.conditions.length >= 4) return;
      this.conditions.push({ column: '', op: '', value: '' });
      redraw();
    }).disabled = this.conditions.length >= 4;
  }

  private async run(force = false): Promise<void> {
    const state = this.state;
    if (!state) return;
    const query = state.query?.trim() ?? '';
    if (state.mode === 'find' && (!query || query.length > 200)) { this.focusQuery(); return; }
    if (state.mode === 'aggregate' && !this.selection) return;
    this.invalidate();
    const controller = this.controller = new AbortController();
    const generation = this.generation;
    if (state.mode === 'find') this.clearResults();
    this.status?.setText(t('panel_reading'));
    try {
      const source = await this.host.loadResultSource(state.path, controller.signal);
      if (generation !== this.generation) return;
      this.status?.setText('');
      if (!source) { this.clearResults(); this.status?.setText(t('panel_cannot_read')); return; }
      if (state.mode === 'find') {
        this.showSheets(source.session);
        const sheets = source.session.workbook.sheets.filter(sheet => !this.findSheet || sheet.name === this.findSheet);
        if (!sheets.length) { this.status?.setText(t('panel_missing_sheet')); return; }
        const result = findBySheet(sheets, state.path, query, state.exact === true, () => controller.signal.throwIfAborted());
        this.drawFindResult(source, result, state.path, generation);
      } else this.runAggregate(source, force);
    } catch {
      if (generation !== this.generation) return;
      this.clearResults();
      this.status?.setText(t('panel_cannot_read'));
    } finally {
      if (this.controller === controller) this.controller = undefined;
    }
  }

  private drawFindResult(source: ResultSource, result: ReturnType<typeof findBySheet>, path: string, generation: number): void {
    const body = this.results!;
    const presentation = findPresentation(result, getLocale());
    this.showFacts(source.session, presentation.facts);
    for (const group of presentation.groups) {
      const details = body.createEl('details', { cls: 'eh-result-group' });
      details.createEl('summary', { text: group.label });
      let shown = 0;
      const showBatch = () => {
        more?.remove();
        for (const row of group.rows.slice(shown, shown + 100)) {
          button(details, row.label, () => void this.moveToMatch(path, source.origin, row.match, generation)).addClass('eh-result-match');
        }
        shown += 100;
        if (shown < group.rows.length) more = button(details, t('panel_show_more', [group.rows.length - shown]), showBatch);
      };
      let more: HTMLButtonElement | undefined;
      details.ontoggle = () => {
        if (!details.open || shown) return;
        if (group.limit) details.createDiv({ text: group.limit, cls: 'eh-result-status' });
        showBatch();
      };
    }
    this.drawActions(presentation.markdown);
  }

  private async moveToMatch(path: string, origin: SearchOrigin, match: FindMatch, generation: number): Promise<void> {
    const current = () => generation === this.generation;
    const moved = await this.host.openResultCell(path, origin, match, current).catch(() => false);
    if (current() && !moved) new Notice(t(origin.kind === 'open' ? 'panel_session_changed' : 'panel_file_changed'));
  }

  private runAggregate(source: ResultSource, force: boolean): void {
    const selection = this.selection!;
    const session = source.session;
    const sheet = session.sheetByName(selection.sheet);
    if (!sheet) { this.clearResults(); this.status?.setText(t('panel_missing_sheet')); return; }
    const single = rangeSize(selection.range).cells === 1;
    const range = this.effectiveRange ?? (single ? sheetDataExtent(sheet) : selection.range);
    if (!range) { this.clearResults(); this.status?.setText(t('panel_empty_sheet')); return; }
    const first = !this.effectiveRange;
    this.effectiveRange = range;
    if (first) {
      const inRange = (letters: string) => {
        const column = lettersToCol(letters);
        return column >= range.start.col && column <= range.end.col;
      };
      if (!inRange(this.grouping)) this.grouping = colToLetters(range.start.col);
      if (!inRange(this.value)) this.value = '';
      for (const condition of this.conditions) if (!inRange(condition.column)) condition.column = '';
    }
    if (first || force) this.drawAggregateControls(sheet, range);
    const conditions = this.conditions.flatMap(({ column, op, value }) => op ? [{ column, op, value: value.trim() }] : []);
    if (conditions.length !== this.conditions.length || !aggregateInputComplete(this.calculation, this.value, conditions)) {
      this.lastAggregateKey = undefined;
      this.clearResults();
      this.status?.setText(t('panel_complete_input'));
      return;
    }
    const options: AggregateOptions = {
      groupBy: this.grouping, value: this.value || undefined, fn: this.calculation, sort: this.sort,
      where: conditions.length ? conditions : undefined, header: this.header, limit: 100, date1904: session.workbook.date1904,
    };
    const key = aggregateInputKey(session.sessionId, session.revision, sheet.name, range, options);
    if (!force && key === this.lastAggregateKey) return;
    this.lastAggregateKey = key;
    this.clearResults();
    try {
      const presentation = aggregatePresentation(aggregateRange(sheet, range, options, getLocale()), getLocale());
      this.showFacts(session, presentation.facts);
      const table = this.results!.createDiv({ cls: 'eh-result-table' }).createEl('table');
      const head = table.createEl('thead').createEl('tr');
      for (const title of presentation.headers) head.createEl('th', { text: title, attr: { scope: 'col' } });
      const body = table.createEl('tbody');
      for (const row of presentation.rows) {
        const tr = body.createEl('tr');
        for (const value of row) tr.createEl('td', { text: value });
      }
      this.drawActions(presentation.markdown);
    } catch (error) {
      const message = error instanceof AggregateError
        ? aggregateMessage(error, range, getLocale())
        : t('panel_cannot_calculate', [t('panel_review_choices')]);
      this.results!.createDiv({ text: message, attr: { role: 'status' } });
    }
  }

  private clearResults(): void {
    this.unwatch?.();
    this.unwatch = undefined;
    this.stale?.setText('');
    this.results?.empty();
    this.insertButton = this.insertTooltip = undefined;
  }

  private showFacts(session: WorkbookSession, facts: readonly string[]): void {
    for (const fact of facts) this.results?.createDiv({ text: fact, cls: 'eh-result-fact' });
    if (session.dirty) this.results?.createDiv({ text: t('panel_unsaved', [session.pendingCount]), cls: 'eh-result-fact' });
    const revision = session.revision;
    this.unwatch = session.onChange(() => {
      if (session.revision !== revision) this.stale?.setText(t('panel_stale'));
    });
  }

  private drawActions(markdown: string): void {
    if (!markdown) return;
    const row = this.results!.createDiv({ cls: 'eh-result-actions' });
    button(row, t('panel_copy'), () => void this.copy(markdown));
    this.insertTooltip = row.createSpan();
    this.insertButton = button(this.insertTooltip, t('panel_insert'), () => this.insertNote(markdown));
    this.refreshDestinations();
  }

  private async copy(markdown: string): Promise<void> {
    try {
      await this.contentEl.win.navigator.clipboard.writeText(markdown);
      new Notice(t('panel_copied'));
    } catch { new Notice(t('panel_copy_unavailable')); }
  }

  private refreshDestinations(): void {
    if (this.selectionButton && this.state) this.selectionButton.disabled = !this.host.currentResultSelection(this.state.path);
    if (!this.insertButton || !this.insertTooltip) return;
    const note = this.host.noteDestination();
    this.insertButton.disabled = !note;
    this.insertButton.setText(note ? t('panel_insert_name', [note.name]) : t('panel_insert'));
    const hint = note ? '' : t('panel_edit_note');
    this.insertTooltip.setAttribute('title', hint);
    this.insertTooltip.setAttribute('aria-label', hint);
    this.insertTooltip.tabIndex = note ? -1 : 0;
  }

  private insertNote(markdown: string): void {
    const note = this.host.noteDestination();
    if (!note) { this.refreshDestinations(); return; }
    const editor = note.editor;
    const cursor = editor.getCursor();
    const lines = editor.getValue().split('\n');
    const position = insertionPosition(lines, cursor);
    if (!position) { new Notice(t('panel_unclosed_block')); return; }
    const line = lines[position.line] ?? '';
    // If the block ended on the previous line, keep its last line separate from the new table.
    const gap = position.line !== cursor.line && position.ch === 0 && /\S/.test(lines[position.line - 1] ?? '') ? '\n' : '';
    const text = gap + blockInsertion(markdown, line, position.ch, lines[position.line + 1]);
    editor.replaceRange(text, position);
    const first = { line: position.line + (text.match(/^\n*/)?.[0].length ?? 0), ch: 0 };
    editor.scrollIntoView({ from: first, to: first }, true);
    editor.focus();
  }
}
