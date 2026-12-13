import { initLocale, t } from './i18n/locale';
import { moment, normalizePath, Notice, Plugin, TFile } from 'obsidian';
import { AGENT_CAPABILITY_PROVIDER, type AgentProvider, PROVIDERS_CHANGED_EVENT, createAgentProvider } from './agent/provider';
import type { ExtractOptions } from './extract';
import { currentXlsxOwner, decideXlsxRegistration, isXlsxExtension, shouldNotifyUnsaved } from './policy';
import { SaveError, type SaveStorage, saveSession, sha256Hex } from './save';
import { WorkbookSession } from './session';
import { ExcelHandsSettingTab, type Settings, mergeSettings } from './settings';
import { ExcelView, VIEW_TYPE, type ViewHost } from './view';

export default class ExcelHandsPlugin extends Plugin implements ViewHost {
  settings: Settings = mergeSettings(null);
  /** View type of another plugin that already opens .xlsx files, when this plugin therefore did not register the extension. */
  xlsxOwner: string | undefined;
  private sessions = new Map<string, WorkbookSession>();
  private readOnly = new Map<string, { mtime: number; session: WorkbookSession }>();
  /** Path of the workbook the person last looked at; views are looked up from it, never held. */
  private lastActivePath: string | undefined;
  private unloading = false;
  private provider: AgentProvider | undefined;
  private counter = 0;

  get extractOptions(): ExtractOptions { return this.settings.extract; }
  setExtractOptions(options: ExtractOptions): void { this.settings.extract = options; void this.saveSettings(); }
  saveSettings(): Promise<void> { return this.saveData(this.settings); }

  async onload(): Promise<void> {
    initLocale(() => moment.locale());
    this.settings = mergeSettings(await this.loadData());
    this.registerView(VIEW_TYPE, leaf => new ExcelView(leaf, this));
    // Other plugins register their extensions while loading; deciding after layout lets us see who already owns .xlsx.
    this.app.workspace.onLayoutReady(() => this.registerXlsx());
    this.addSettingTab(new ExcelHandsSettingTab(this.app, this));

    this.addCommand({ id: 'save', name: t('main_0'), checkCallback: check => { const v = this.app.workspace.getActiveViewOfType(ExcelView); if (!v?.session) return false; if (!check) void v.save(); return true; } });
    this.addCommand({ id: 'copy-selection', name: t('main_1'), checkCallback: check => { const v = this.app.workspace.getActiveViewOfType(ExcelView); if (!v?.session) return false; if (!check) void v.copySelection(); return true; } });
    this.addCommand({
      id: 'open-in-spreadsheet-view', name: t('main_open_view'),
      checkCallback: check => {
        const file = this.app.workspace.getActiveFile();
        if (!file || !isXlsxExtension(file.extension)) return false;
        if (!check) void this.openInSpreadsheetView(file);
        return true;
      },
    });
    this.registerEvent(this.app.workspace.on('file-menu', (menu, file) => {
      if (!(file instanceof TFile) || !isXlsxExtension(file.extension)) return;
      menu.addItem(item => item.setTitle(t('main_open_view')).setIcon('table').onClick(() => void this.openInSpreadsheetView(file)));
    }));

    // Agent hosts discover this provider on the plugin instance; the plugin does not know or import any host.
    this.provider = createAgentProvider({
      sessions: () => this.openViews().map(v => v.session!).filter((s, i, all) => all.indexOf(s) === i),
      active: () => this.activeSession(),
      loadReadOnly: (path, signal) => this.loadReadOnly(path, signal),
      vaultWorkbookPaths: () => this.app.vault.getFiles().filter(f => isXlsxExtension(f.extension)).map(f => f.path),
      reveal: path => this.reveal(path),
    }, { version: this.manifest.version });
    Object.defineProperty(this, AGENT_CAPABILITY_PROVIDER, { value: this.provider, configurable: true, enumerable: false, writable: false });
    this.app.workspace.onLayoutReady(() => this.app.workspace.trigger(PROVIDERS_CHANGED_EVENT));
    // Obsidian closes this plugin's views before onunload, running cleanups last-registered first; registered last,
    // this one runs before the view type goes away, so closing views leave the single "unsaved" notice to onunload.
    this.register(() => { this.unloading = true; });
  }

  onunload(): void {
    // Also set by the first registered cleanup; views closing because of this unload add no notice of their own.
    this.unloading = true;
    delete (this as unknown as Record<symbol, unknown>)[AGENT_CAPABILITY_PROVIDER];
    void this.provider?.dispose();
    this.app.workspace.trigger(PROVIDERS_CHANGED_EVENT);
    const unsaved = [...this.sessions.values()].filter(s => s.dirty).length;
    if (unsaved) new Notice(t('main_2', [unsaved]), 10_000);
  }

  private registerXlsx(): void {
    const owner = currentXlsxOwner(this.app);
    const decision = decideXlsxRegistration(owner, VIEW_TYPE, this.settings.openXlsx);
    this.xlsxOwner = decision === 'skip-owned' ? owner : undefined;
    if (decision !== 'register') return;
    // A failed registration must not fail the plugin: it keeps working through the command and the file menu.
    try { this.registerExtensions(['xlsx'], VIEW_TYPE); } catch { /* another view already holds the extension */ }
  }

  private openViews(): ExcelView[] {
    return this.app.workspace.getLeavesOfType(VIEW_TYPE).map(l => l.view).filter((v): v is ExcelView => v instanceof ExcelView && !!v.session);
  }

  /** The focused workbook; otherwise the last one looked at (a chat pane may hold focus), otherwise any open one. */
  private activeSession(): WorkbookSession | undefined {
    const focused = this.app.workspace.getActiveViewOfType(ExcelView)?.session;
    if (focused) return focused;
    const open = this.openViews();
    return (open.find(v => v.session?.path === this.lastActivePath) ?? open[0])?.session;
  }

  activate(path: string | undefined): void {
    // A closing view passes undefined; the remembered path stays so another open view of it is still found.
    if (path !== undefined) this.lastActivePath = path;
  }

  notifyUnsavedClosed(view: ExcelView, session: WorkbookSession, fileName: string): void {
    if (this.unloading) return;
    if (!shouldNotifyUnsaved(session, this.openViews().filter(v => v !== view).map(v => v.session))) return;
    new Notice(t('main_unsaved_closed', [fileName]), 10_000);
  }

  /** The one way to open a workbook in this plugin's view, even when another plugin owns .xlsx. */
  async openInSpreadsheetView(file: TFile): Promise<void> {
    // A tab already showing the workbook in this view is brought forward rather than opening the file a second time.
    const open = this.app.workspace.getLeavesOfType(VIEW_TYPE).find(l => l.view instanceof ExcelView && l.view.file?.path === file.path);
    if (open) { this.app.workspace.setActiveLeaf(open, { focus: true }); await this.app.workspace.revealLeaf(open); return; }
    const leaf = this.app.workspace.getLeaf(false);
    await leaf.setViewState({ type: VIEW_TYPE, state: { file: file.path }, active: true });
  }

  async openSession(file: TFile): Promise<WorkbookSession> {
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    const hash = await sha256Hex(bytes);
    const existing = this.sessions.get(file.path);
    if (existing && (existing.dirty || existing.diskHash === hash)) return existing;
    const session = await WorkbookSession.load(file.path, bytes, hash, `xl-${Date.now().toString(36)}-${++this.counter}`);
    this.sessions.set(file.path, session);
    return session;
  }

  private async loadReadOnly(path: string, signal?: AbortSignal): Promise<WorkbookSession | undefined> {
    signal?.throwIfAborted();
    const file = this.app.vault.getAbstractFileByPath(path);
    if (!(file instanceof TFile) || file.extension.toLowerCase() !== 'xlsx') return undefined;
    const cached = this.readOnly.get(path);
    if (cached && cached.mtime === file.stat.mtime) return cached.session;
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    signal?.throwIfAborted();
    const session = await WorkbookSession.load(path, bytes, await sha256Hex(bytes), `xl-ro-${Date.now().toString(36)}-${++this.counter}`, signal);
    signal?.throwIfAborted();
    this.readOnly.set(path, { mtime: file.stat.mtime, session });
    if (this.readOnly.size > 5) this.readOnly.delete(this.readOnly.keys().next().value as string);
    return session;
  }

  private async reveal(path: string): Promise<void> {
    const file = this.app.vault.getAbstractFileByPath(path);
    if (file instanceof TFile) await this.openInSpreadsheetView(file);
  }

  backupDir(): string { return normalizePath(`${this.app.vault.configDir}/plugins/${this.manifest.id}/backups`); }

  private storage(): SaveStorage {
    const { vault } = this.app;
    const dir = this.backupDir();
    return {
      read: async path => {
        const file = vault.getAbstractFileByPath(path);
        if (!(file instanceof TFile)) throw new Error(t('main_3', [path]));
        return new Uint8Array(await vault.readBinary(file));
      },
      write: async (path, bytes) => {
        const file = vault.getAbstractFileByPath(path);
        if (!(file instanceof TFile)) throw new Error(t('main_4', [path]));
        await vault.modifyBinary(file, bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
      },
      backup: async (path, bytes) => {
        const key = (await sha256Hex(new TextEncoder().encode(path))).slice(0, 12);
        const folder = `${dir}/${key}`;
        const adapter = vault.adapter;
        if (!await adapter.exists(folder)) { await adapter.mkdir(dir).catch(() => undefined); await adapter.mkdir(folder); }
        const target = `${folder}/${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`;
        await adapter.writeBinary(target, bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
        const old = (await adapter.list(folder)).files.sort();
        for (const f of old.slice(0, Math.max(0, old.length - this.settings.backupsToKeep))) await adapter.remove(f);
        return target;
      },
    };
  }

  async save(session: WorkbookSession): Promise<void> {
    try {
      const report = await saveSession(session, this.storage());
      new Notice(t('main_5', [report.edits, report.backup]));
    } catch (error) {
      const message = error instanceof SaveError ? error.message : t('main_6', [(error as Error).message]);
      new Notice(message, 12_000);
    }
  }
}
