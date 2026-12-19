import { t } from './i18n/locale';
import { type App, FileView, type Menu, Modal, Notice, Scope, setIcon, setTooltip, type TFile, type WorkspaceLeaf } from 'obsidian';
import { DEFAULT_EXTRACT, type Extracted, type ExtractOptions, WARN_CELLS, extractRange, unknownColumns, withSourceHeading } from './extract';
import type { WorkbookSession } from './session';
import { type CellRef, type RangeRef, MAX_COLS, MAX_ROWS, colToLetters, normalizeRange, rangeSize, rangeToA1, cellToA1 } from './xlsx/address';
import { displayText, editText, getCell, parseInput, type SheetData } from './xlsx/model';
import { GridLayout, ROW_H, type SheetLayout } from './xlsx/sheetLayout';
import { displayFontColor, textTone, type CellStyle } from './xlsx/styles';
import { isXlsxExtension, shouldBeginEditOnF2 } from './policy';
import { cellToReveal } from './resultModel';
import type { ResultMode } from './resultView';

export const VIEW_TYPE = 'excel-hands-view';
const HEADER_H = 26, ROWNUM_W = 52, OVERSCAN = 8;

function applyCellStyle(td: HTMLTableCellElement, style: CellStyle, numeric: boolean): void {
  if (style.bold) td.addClass('eh-bold');
  if (style.italic) td.addClass('eh-italic');
  if (style.underline) td.addClass('eh-underline');
  if (style.strike) td.addClass('eh-strike');
  if (style.hAlign) td.addClass(`eh-h-${style.hAlign}`);
  if (style.hAlign === 'general' && numeric) td.addClass('eh-general-number');
  if (style.vAlign) td.addClass(`eh-v-${style.vAlign}`);
  const color = displayFontColor(style);
  const tone = color && !style.fill ? textTone(color) : undefined;
  if (tone) td.addClass(`eh-fc-${tone}`);
  const props: Record<string, string> = {};
  if (style.fill) props['--eh-fill'] = style.fill;
  if (color) props['--eh-fc'] = color;
  if (!style.fill && !color) return;
  if (typeof td.setCssProps === 'function') td.setCssProps(props);
  else for (const [name, value] of Object.entries(props)) td.style.setProperty(name, value);
}

export interface ViewHost {
  app: App;
  extractOptions: ExtractOptions;
  setExtractOptions(options: ExtractOptions): void;
  openSession(file: TFile): Promise<WorkbookSession>;
  save(session: WorkbookSession): Promise<void>;
  /** The workbook path a view now shows, or undefined when a view lets go of its file. */
  activate(path: string | undefined): void;
  /** A view is closing (or switching files) while its workbook still has unsaved edits. */
  notifyUnsavedClosed(view: ExcelView, session: WorkbookSession, fileName: string): void;
  showWorkbookResult(file: TFile, mode: ResultMode): Promise<void>;
}

class ConfirmModal extends Modal {
  constructor(app: App, private message: string, private done: (ok: boolean) => void) { super(app); }
  private answered = false;
  onOpen(): void {
    this.contentEl.createEl('p', { text: this.message });
    const row = this.contentEl.createDiv({ cls: 'modal-button-container' });
    row.createEl('button', { text: t('view_0'), cls: 'mod-cta' }).onclick = () => { this.answered = true; this.close(); this.done(true); };
    row.createEl('button', { text: t('view_1') }).onclick = () => this.close();
  }
  onClose(): void { this.contentEl.empty(); if (!this.answered) this.done(false); }
}

class PreviewModal extends Modal {
  constructor(app: App, private e: Extracted, private copy: () => Promise<void>) { super(app); }
  onOpen(): void {
    const e = this.e;
    this.contentEl.createEl('h3', { text: `${e.sheet}!${e.range}` });
    this.contentEl.createEl('p', { text: t('view_2', [e.cells, e.rows, e.columns, e.tokens]), cls: 'eh-hint' });
    this.contentEl.createEl('pre', { text: e.text.slice(0, 20_000) + (e.text.length > 20_000 ? t('view_3') : ''), cls: 'eh-preview' });
    const row = this.contentEl.createDiv({ cls: 'modal-button-container' });
    row.createEl('button', { text: t('view_4'), cls: 'mod-cta' }).onclick = () => { this.close(); void this.copy(); };
    row.createEl('button', { text: t('view_5') }).onclick = () => this.close();
  }
  onClose(): void { this.contentEl.empty(); }
}

const confirmAsync = (app: App, message: string) => new Promise<boolean>(resolve => new ConfirmModal(app, message, resolve).open());

export class ExcelView extends FileView {
  session: WorkbookSession | undefined;
  private anchor: CellRef = { row: 1, col: 1 };
  private focus: CellRef = { row: 1, col: 1 };
  private editing: { row: number; col: number; draft: string; caret?: [number, number] } | undefined;
  private rebuilding = false;
  private scroller!: HTMLElement; private sizer!: HTMLElement; private wrap!: HTMLElement;
  private nameBox!: HTMLInputElement; private formulaBar!: HTMLInputElement; private status!: HTMLElement; private tabs!: HTMLElement;
  private saveBtn!: HTMLButtonElement;
  private unsubscribe: (() => void) | undefined;
  private frame = 0; private dragging = false;
  private stopDrag: (() => void) | undefined;
  private gridCache: { sheet: SheetData; layout?: SheetLayout; grid: GridLayout } | undefined;

  constructor(leaf: WorkspaceLeaf, private host: ViewHost) {
    super(leaf);
    // F2 is Obsidian's rename hotkey and its keymap runs it before any DOM key handler of the grid. Only a scope owned
    // by the view outranks that command; returning false keeps the rename from running too.
    this.scope = new Scope(this.app.scope);
    this.scope.register([], 'F2', () => { this.onF2(); return false; });
  }

  getViewType(): string { return VIEW_TYPE; }
  getIcon(): string { return 'table'; }
  getDisplayText(): string { return `${this.file?.basename ?? 'Excel'}${this.session?.dirty ? ' •' : ''}`; }
  /** Lets Obsidian offer this view for .xlsx files even when another plugin owns the extension. */
  canAcceptExtension(extension: string): boolean { return isXlsxExtension(extension); }

  onPaneMenu(menu: Menu, source: string): void {
    super.onPaneMenu(menu, source);
    menu.addItem(item => item.setTitle(t('panel_find')).setIcon('search').onClick(() => this.openResult('find')));
    menu.addItem(item => item.setTitle(t('panel_aggregate')).setIcon('sigma').onClick(() => this.openResult('aggregate')));
  }

  private openResult(mode: ResultMode): void {
    if (this.file) void this.host.showWorkbookResult(this.file, mode);
  }

  async onOpen(): Promise<void> {
    await super.onOpen();
    // Registered once per view, not per file; the handlers do nothing while no workbook is loaded.
    this.register(() => this.endDrag());
    this.registerDomEvent(this.contentEl, 'keydown', e => { if (this.session && (e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); void this.save(); } });
    this.registerEvent(this.app.workspace.on('active-leaf-change', leaf => { if (leaf === this.leaf && this.session) this.host.activate(this.session.path); }));
  }

  async onLoadFile(file: TFile): Promise<void> {
    this.contentEl.empty();
    this.contentEl.addClass('excel-hands');
    try { this.session = await this.host.openSession(file); }
    catch (error) {
      this.contentEl.createDiv({ cls: 'eh-error', text: t('view_6', [(error as Error).message]) });
      return;
    }
    this.build();
    this.resetSelection();
    this.unsubscribe = this.session.onChange(() => this.refresh());
    this.host.activate(this.session.path);
    this.syncSelection();
    this.renderAll();
  }

  async onUnloadFile(file: TFile): Promise<void> {
    this.unsubscribe?.(); this.unsubscribe = undefined;
    this.endDrag();
    this.contentEl.win.cancelAnimationFrame(this.frame);
    this.frame = 0;
    const session = this.session;
    this.session = undefined;
    this.gridCache = undefined;
    this.host.activate(undefined);
    if (session) this.host.notifyUnsavedClosed(this, session, file.name);
  }

  private onF2(): void {
    const active = this.contentEl.doc.activeElement;
    // The grid exists whenever a session does, so the scroller is only touched then.
    const focusInGrid = !!this.session && !!active && this.scroller.contains(active);
    if (shouldBeginEditOnF2({ hasSession: !!this.session, editing: !!this.editing, focusInGrid })) this.beginEdit(this.anchor.row, this.anchor.col);
  }

  // ---- layout -------------------------------------------------------------------------------------------------
  private build(): void {
    const root = this.contentEl;
    const bar = root.createDiv({ cls: 'eh-toolbar' });
    this.saveBtn = bar.createEl('button', { text: t('view_7'), cls: 'mod-cta eh-save' });
    this.saveBtn.onclick = () => void this.save();
    const resultButton = (mode: ResultMode, icon: string, label: string) => {
      const button = bar.createEl('button', { cls: 'clickable-icon eh-result-tool', attr: { 'aria-label': label, type: 'button' } });
      setIcon(button, icon);
      setTooltip(button, label);
      button.onclick = () => this.openResult(mode);
    };
    resultButton('find', 'search', t('panel_find'));
    resultButton('aggregate', 'sigma', t('panel_aggregate'));
    this.nameBox = bar.createEl('input', { cls: 'eh-namebox', attr: { readonly: 'true', 'aria-label': t('view_8') } });
    this.formulaBar = bar.createEl('input', { cls: 'eh-formula', attr: { placeholder: t('view_9'), 'aria-label': t('view_10') } });
    this.formulaBar.onkeydown = e => {
      if (e.key === 'Enter') { e.preventDefault(); this.commitText(this.formulaBar.value, this.anchor); this.move(1, 0, false); this.scroller.focus(); }
      else if (e.key === 'Escape') { this.syncFormulaBar(); this.scroller.focus(); }
    };

    const send = root.createDiv({ cls: 'eh-send' });
    send.createSpan({ text: t('view_11'), cls: 'eh-label' });
    const opts = this.host.extractOptions;
    const select = (label: string, values: Array<[string, string]>, current: string, set: (v: string) => void) => {
      const el = send.createEl('select', { attr: { 'aria-label': label } });
      for (const [v, text] of values) el.createEl('option', { value: v, text });
      el.value = current; el.onchange = () => set(el.value);
    };
    select(t('view_12'), [['markdown', t('view_13')], ['json', 'JSON']], opts.format === 'json' ? 'json' : 'markdown', v => this.updateOptions({ format: v as ExtractOptions['format'] }));
    select(t('view_14'), [['values', t('view_15')], ['raw', t('view_16')], ['formulas', t('view_17')]], opts.valueMode, v => this.updateOptions({ valueMode: v as ExtractOptions['valueMode'] }));
    const header = send.createEl('label', { cls: 'eh-check' });
    const box = header.createEl('input', { type: 'checkbox' }); box.checked = opts.header;
    box.onchange = () => this.updateOptions({ header: box.checked });
    header.appendText(t('view_18'));
    const summary = send.createEl('label', { cls: 'eh-check' });
    const sbox = summary.createEl('input', { type: 'checkbox' }); sbox.checked = opts.summary === true;
    sbox.onchange = () => this.updateOptions({ summary: sbox.checked });
    summary.appendText(t('view_19'));
    const cols = send.createEl('input', { cls: 'eh-cols', attr: { placeholder: t('view_20'), 'aria-label': t('view_21') } });
    cols.oninput = () => { this.columnFilter = cols.value; };
    send.createEl('button', { text: t('view_22') }).onclick = () => void this.previewSelection();
    send.createEl('button', { text: t('view_23') }).onclick = () => void this.copySelection();
    send.createSpan({ text: t('view_24'), cls: 'eh-hint' });

    this.scroller = root.createDiv({ cls: 'eh-scroll', attr: { tabindex: '0' } });
    this.sizer = this.scroller.createDiv({ cls: 'eh-sizer' });
    this.wrap = this.sizer.createDiv({ cls: 'eh-window' });
    this.status = root.createDiv({ cls: 'eh-status' });
    this.tabs = root.createDiv({ cls: 'eh-tabs' });

    this.scroller.addEventListener('scroll', () => this.schedule());
    this.scroller.addEventListener('keydown', e => this.onKey(e));
    this.wrap.addEventListener('mousedown', e => this.onMouseDown(e));
    this.renderTabs();
  }

  /** Column letters typed in the filter box; per view and range, so it is not saved with the settings. */
  private columnFilter = '';

  private sendOptions(): ExtractOptions | undefined {
    const columns = this.columnFilter.split(/[\s,]+/).filter(Boolean).map(c => c.toUpperCase());
    const bad = unknownColumns(this.range, columns);
    if (bad.length) { new Notice(t('view_25', [rangeToA1(normalizeRange(this.range)), bad.join(', ')])); return undefined; }
    return { ...DEFAULT_EXTRACT, ...this.host.extractOptions, ...(columns.length ? { columns } : {}) };
  }

  async previewSelection(): Promise<void> {
    const s = this.session; if (!s) return;
    const options = this.sendOptions(); if (!options) return;
    new PreviewModal(this.app, extractRange(this.file?.name ?? '', s.sheet, this.range, options), () => this.copySelection()).open();
  }

  private updateOptions(partial: Partial<ExtractOptions>): void { this.host.setExtractOptions({ ...this.host.extractOptions, ...partial }); }

  // ---- model access ---------------------------------------------------------------------------------------------
  private get sheetIndex(): number { return this.session!.activeSheet; }
  private get grid(): GridLayout { return this.gridFor(this.session!.sheet); }

  private gridFor(sheet: SheetData): GridLayout {
    const layout = sheet.layout;
    const rows = Math.min(MAX_ROWS, Math.max(Math.max(sheet.maxRow, layout?.maxStyledRow ?? 0, layout?.merges.maxRow ?? 0) + 50, 200));
    const cols = Math.min(MAX_COLS, Math.max(Math.max(sheet.maxCol, layout?.maxStyledCol ?? 0, layout?.merges.maxCol ?? 0) + 6, 26));
    const cached = this.gridCache;
    if (cached?.sheet === sheet && cached.layout === layout && cached.grid.rowCount === rows && cached.grid.colCount === cols) return cached.grid;
    const grid = new GridLayout(layout, rows, cols);
    this.gridCache = { sheet, layout, grid };
    return grid;
  }
  private get range(): RangeRef { return normalizeRange({ start: this.anchor, end: this.focus }); }

  private resetSelection(): void {
    const grid = this.grid;
    this.anchor = this.focus = grid.anchorAt(grid.rowAt(0) ?? 1, grid.visibleCols[0] ?? 1);
  }

  private syncSelection(): void { this.session?.setSelection(this.range); }

  // ---- rendering ------------------------------------------------------------------------------------------------
  private schedule(): void { if (!this.frame) this.frame = this.contentEl.win.requestAnimationFrame(() => { this.frame = 0; this.renderWindow(); }); }

  private renderAll(): void {
    if (!this.session) return;
    const grid = this.grid;
    this.sizer.style.height = `${grid.visibleRowCount * ROW_H + HEADER_H}px`;
    this.sizer.style.width = `${grid.width + ROWNUM_W}px`;
    this.renderWindow(); this.renderStatus(); this.syncFormulaBar(); this.renderTabs();
  }

  private refresh(): void {
    if (!this.session) return;
    // Not in the public typings; refreshes the tab title so the unsaved marker shows.
    (this.leaf as unknown as { updateHeader?: () => void }).updateHeader?.();
    this.saveBtn.disabled = !this.session.dirty;
    this.renderAll();
  }

  private renderWindow(): void {
    const session = this.session; if (!session) return;
    const grid = this.grid;
    const top = Math.max(0, Math.floor(this.scroller.scrollTop / ROW_H) - OVERSCAN);
    const visible = Math.ceil((this.scroller.clientHeight || 600) / ROW_H) + OVERSCAN * 2;
    const last = Math.min(grid.visibleRowCount, top + visible);
    const sel = this.range;
    const table = createEl('table', { cls: 'eh-grid' });
    table.style.width = `${grid.width + ROWNUM_W}px`;
    const colgroup = table.createEl('colgroup');
    colgroup.createEl('col').style.width = `${ROWNUM_W}px`;
    for (const c of grid.visibleCols) colgroup.createEl('col').style.width = `${grid.colWidth(c)}px`;
    const head = table.createEl('thead').createEl('tr');
    head.createEl('th', { cls: 'eh-corner' });
    for (const c of grid.visibleCols) head.createEl('th', { text: colToLetters(c), cls: c >= sel.start.col && c <= sel.end.col ? 'eh-hl' : '' });
    const body = table.createEl('tbody');
    for (let i = top; i < last; i++) {
      const r = grid.rowAt(i)!;
      const tr = body.createEl('tr');
      tr.createEl('th', { text: String(r), cls: r >= sel.start.row && r <= sel.end.row ? 'eh-hl' : '' });
      for (const c of grid.visibleCols) {
        const position = grid.windowCell(r, c, top, last);
        if (!position) continue;
        const { row, col, rowSpan, colSpan } = position;
        const cell = getCell(session.sheet, row, col);
        const td = tr.createEl('td', { attr: { 'data-r': String(row), 'data-c': String(col) } });
        if (rowSpan !== undefined && colSpan !== undefined) { td.rowSpan = rowSpan; td.colSpan = colSpan; }
        const mergeEnd = rowSpan === undefined ? undefined : grid.merges.mergeAt(row, col)?.end;
        const inRange = (mergeEnd?.row ?? row) >= sel.start.row && row <= sel.end.row
          && (mergeEnd?.col ?? col) >= sel.start.col && col <= sel.end.col;
        if (inRange) td.addClass('eh-sel');
        if (row === this.anchor.row && col === this.anchor.col) td.addClass('eh-active');
        if (cell?.error) td.addClass('eh-err');
        if (cell?.formula !== undefined) td.addClass('eh-formula-cell');
        const numeric = typeof cell?.value === 'number';
        const style = session.workbook.styles?.[session.displayStyle(session.sheet, row, col, cell)];
        if (numeric && !style?.hAlign) td.addClass('eh-num');
        if (style) applyCellStyle(td, style, numeric);
        if (this.editing && this.editing.row === row && this.editing.col === col) this.mountEditor(td);
        else {
          const text = displayText(cell);
          td.setText(text);
          if (text) td.title = text;
        }
      }
    }
    this.wrap.style.top = `${top * ROW_H}px`;
    // Removing the focused editor would fire blur and end the edit, so blur is ignored while the window is rebuilt.
    const old = this.wrap.querySelector<HTMLInputElement>('.eh-editor');
    if (old && this.editing) this.editing.caret = [old.selectionStart ?? old.value.length, old.selectionEnd ?? old.value.length];
    this.rebuilding = true;
    this.wrap.replaceChildren(table);
    this.rebuilding = false;
    const fresh = this.wrap.querySelector<HTMLInputElement>('.eh-editor');
    if (fresh && this.editing) {
      fresh.focus();
      const [a, b] = this.editing.caret ?? [fresh.value.length, fresh.value.length];
      fresh.setSelectionRange(a, b);
    }
  }

  private mountEditor(td: HTMLElement): void {
    const input = td.createEl('input', { cls: 'eh-editor', value: this.editing!.draft });
    input.oninput = () => { this.editing!.draft = input.value; this.formulaBar.value = input.value; };
    input.onkeydown = e => {
      e.stopPropagation();
      if (e.key === 'Enter') { e.preventDefault(); this.endEdit(true); this.move(e.shiftKey ? -1 : 1, 0, false); }
      else if (e.key === 'Tab') { e.preventDefault(); this.endEdit(true); this.move(0, e.shiftKey ? -1 : 1, false); }
      else if (e.key === 'Escape') { e.preventDefault(); this.endEdit(false); }
    };
    input.onblur = () => { if (this.editing && !this.rebuilding) this.endEdit(true); };
  }

  private renderStatus(): void {
    const s = this.session!; const size = rangeSize(this.range);
    this.nameBox.value = size.cells === 1 ? cellToA1(this.anchor) : rangeToA1(this.range);
    this.saveBtn.disabled = !s.dirty;
    this.status.setText(t('view_26', [s.sheet.name, this.nameBox.value, size.cells, s.dirty ? t('view_27', [s.pendingCount]) : '']));
  }

  private syncFormulaBar(): void {
    if (this.editing) return;
    this.formulaBar.value = editText(getCell(this.session!.sheet, this.anchor.row, this.anchor.col));
  }

  private renderTabs(): void {
    const s = this.session; if (!s) return;
    this.tabs.empty();
    s.workbook.sheets.forEach((sheet, i) => {
      const tab = this.tabs.createEl('button', { text: sheet.name, cls: `eh-tab${i === s.activeSheet ? ' is-active' : ''}` });
      tab.onclick = () => {
        if (this.editing) this.endEdit(true);
        s.activeSheet = i; this.resetSelection();
        this.scroller.scrollTo(0, 0); this.syncSelection(); this.renderAll();
      };
    });
  }

  // ---- interaction ----------------------------------------------------------------------------------------------
  private cellAt(e: MouseEvent): CellRef | undefined {
    const td = (e.target as HTMLElement).closest('td');
    if (!td) return undefined;
    return this.grid.anchorAt(Number(td.dataset.r), Number(td.dataset.c));
  }

  private onMouseDown(e: MouseEvent): void {
    if ((e.target as HTMLElement).closest('input')) return;
    const c = this.cellAt(e); if (!c || e.button !== 0) return;
    if (this.editing) this.endEdit(true);
    // The first click redraws the grid and removes the clicked cell, so a dblclick event never reaches it; detect the second press here.
    if (e.detail >= 2 && !e.shiftKey && c.row === this.anchor.row && c.col === this.anchor.col) { e.preventDefault(); this.beginEdit(c.row, c.col); return; }
    if (e.shiftKey) this.focus = c; else this.anchor = this.focus = c;
    this.startDrag();
    this.selectionChanged(); this.scroller.focus();
  }

  /** Drag listeners live only for one drag, on the document the view is in now (a tab can move to a popout window). */
  private startDrag(): void {
    this.endDrag();
    const doc = this.contentEl.doc;
    const move = (e: MouseEvent) => { if (this.session) this.onMouseMove(e); };
    const up = () => this.endDrag();
    doc.addEventListener('mousemove', move);
    doc.addEventListener('mouseup', up);
    this.dragging = true;
    this.stopDrag = () => { doc.removeEventListener('mousemove', move); doc.removeEventListener('mouseup', up); };
  }

  private endDrag(): void {
    this.dragging = false;
    this.stopDrag?.(); this.stopDrag = undefined;
  }

  private onMouseMove(e: MouseEvent): void {
    if (!this.dragging) return;
    const el = this.contentEl.doc.elementFromPoint(e.clientX, e.clientY)?.closest('td') as HTMLElement | null;
    if (!el || !this.wrap.contains(el)) return;
    const c = { row: Number(el.dataset.r), col: Number(el.dataset.c) };
    if (c.row !== this.focus.row || c.col !== this.focus.col) { this.focus = c; this.selectionChanged(); }
  }

  private selectionChanged(): void { this.syncSelection(); this.renderWindow(); this.renderStatus(); this.syncFormulaBar(); }

  private move(dr: number, dc: number, extend: boolean): void {
    const base = extend ? this.focus : this.anchor;
    const next = this.grid.step(base, dr, dc, extend);
    if (extend) this.focus = next; else this.anchor = this.focus = next;
    this.reveal(next); this.selectionChanged();
  }

  private reveal(c: CellRef): void {
    const s = this.scroller, grid = this.grid, y = grid.countRowsThrough(c.row - 1) * ROW_H, x = grid.colX(c.col);
    const visibleCol = grid.colAtX(x);
    if (visibleCol === undefined || !grid.visibleRowCount) return;
    if (y < s.scrollTop) s.scrollTop = y; else if (y + ROW_H + HEADER_H > s.scrollTop + s.clientHeight) s.scrollTop = y + ROW_H + HEADER_H - s.clientHeight;
    const right = x + grid.colWidth(visibleCol) + ROWNUM_W;
    if (x < s.scrollLeft) s.scrollLeft = x; else if (right > s.scrollLeft + s.clientWidth) s.scrollLeft = right - s.clientWidth;
  }

  revealCell(sheetName: string, row: number, col: number): void {
    const session = this.session;
    if (!session) return;
    const index = session.workbook.sheets.findIndex(sheet => sheet.name === sheetName);
    if (index < 0) return;
    const cell = cellToReveal(this.gridFor(session.workbook.sheets[index]), { row, col });
    if (!cell) { new Notice(t('panel_hidden_cell')); return; }
    if (this.editing) this.endEdit(true);
    this.endDrag();
    if (session.activeSheet !== index) {
      session.activeSheet = index;
      this.scroller.scrollTo(0, 0);
    }
    this.anchor = this.focus = cell;
    this.renderAll();
    this.reveal(cell);
    this.selectionChanged();
    this.scroller.focus();
  }

  private onKey(e: KeyboardEvent): void {
    if (this.editing || !this.session) return;
    const mod = e.ctrlKey || e.metaKey;
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (arrows[e.key]) { e.preventDefault(); this.move(arrows[e.key][0], arrows[e.key][1], e.shiftKey); }
    else if (e.key === 'Tab') { e.preventDefault(); this.move(0, e.shiftKey ? -1 : 1, false); }
    else if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); this.beginEdit(this.anchor.row, this.anchor.col); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); this.clearRange(); }
    else if (mod && e.key.toLowerCase() === 'c') { e.preventDefault(); void this.copyTsv(); }
    else if (mod && e.key.toLowerCase() === 'v') { e.preventDefault(); void this.paste(); }
    else if (mod && e.key.toLowerCase() === 'z' && !e.shiftKey) { e.preventDefault(); this.session.undo(); }
    else if (mod && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) { e.preventDefault(); this.session.redo(); }
    else if (mod && e.key.toLowerCase() === 'a') { e.preventDefault(); this.anchor = { row: 1, col: 1 }; this.focus = { row: this.session.sheet.maxRow || 1, col: this.session.sheet.maxCol || 1 }; this.selectionChanged(); }
    else if (!mod && !e.altKey && e.key.length === 1) { e.preventDefault(); this.beginEdit(this.anchor.row, this.anchor.col, e.key); }
  }

  private beginEdit(row: number, col: number, initial?: string): void {
    const at = this.editableAnchor({ row, col });
    if (!at) return;
    ({ row, col } = at);
    const draft = initial ?? editText(getCell(this.session!.sheet, row, col));
    this.editing = { row, col, draft };
    this.formulaBar.value = draft;
    this.renderWindow();
  }

  private endEdit(commit: boolean): void {
    const e = this.editing; if (!e) return;
    this.editing = undefined;
    if (commit) this.commitText(e.draft, { row: e.row, col: e.col });
    this.renderAll(); this.scroller.focus();
  }

  private commitText(text: string, at: CellRef): void {
    const s = this.session!;
    const anchor = this.editableAnchor(at);
    if (!anchor) return;
    at = anchor;
    if (text === editText(getCell(s.sheet, at.row, at.col))) return;
    s.edit(this.sheetIndex, at.row, at.col, parseInput(text));
  }

  private editableAnchor({ row, col }: CellRef): CellRef | undefined {
    const grid = this.grid;
    const merge = grid.merges.mergeAt(row, col);
    const start = merge?.start ?? { row, col }, end = merge?.end ?? start;
    const visibleCol = grid.colAtX(grid.colX(start.col));
    if (visibleCol === undefined || visibleCol > end.col || grid.countRowsThrough(end.row) === grid.countRowsThrough(start.row - 1)) return undefined;
    return start;
  }

  private clearRange(): void {
    const r = this.range;
    this.session!.transaction(() => {
      for (let row = r.start.row; row <= r.end.row; row++) for (let col = r.start.col; col <= r.end.col; col++)
        if (getCell(this.session!.sheet, row, col) && !this.grid.merges.isCovered(row, col)) this.session!.edit(this.sheetIndex, row, col, { kind: 'clear' });
    });
  }

  private async copyTsv(): Promise<void> {
    const s = this.session!;
    const e = extractRange(this.file?.name ?? '', s.sheet, this.range, { format: 'tsv', valueMode: 'values', header: false });
    await navigator.clipboard.writeText(e.text);
  }

  private async paste(): Promise<void> {
    const session = this.session!, sheetIndex = this.sheetIndex, anchor = this.editableAnchor(this.anchor);
    if (!anchor) return;
    const text = await navigator.clipboard.readText();
    if (!text || this.session !== session || this.sheetIndex !== sheetIndex) return;
    const lines = text.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n').map(line => line.split('\t'));
    const grid = this.grid;
    const targets: Array<{ row: number; col: number; value: string }> = [];
    for (const [i, line] of lines.entries()) for (const [j, value] of line.entries()) {
      const row = anchor.row + i, col = anchor.col + j;
      if (row > grid.rowCount || col > grid.colCount) continue;
      if (grid.merges.isCovered(row, col)) { new Notice(t('view_paste_merged')); return; }
      if (value !== editText(getCell(session.sheet, row, col))) targets.push({ row, col, value });
    }
    session.transaction(() => {
      for (const { row, col, value } of targets) session.edit(sheetIndex, row, col, parseInput(value));
    });
  }

  /** The hand-off to an AI: the selected range as Markdown/JSON on the clipboard. Nothing leaves Obsidian here. */
  async copySelection(): Promise<void> {
    const s = this.session; if (!s) return;
    const size = rangeSize(this.range);
    if (size.cells > WARN_CELLS && !await confirmAsync(this.app, t('view_28', [size.cells]))) return;
    const options = this.sendOptions(); if (!options) return;
    const e = extractRange(this.file?.name ?? '', s.sheet, this.range, options);
    await navigator.clipboard.writeText(withSourceHeading(e));
    new Notice(t('view_29', [e.sheet, e.range, e.cells, e.tokens, options.format === 'json' ? 'JSON' : 'Markdown', e.uncalculated ? t('view_30', [e.uncalculated]) : '']));
  }

  async save(): Promise<void> {
    if (this.editing) this.endEdit(true);
    if (this.session?.dirty) await this.host.save(this.session);
  }
}
