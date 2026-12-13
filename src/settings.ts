import { t } from './i18n/locale';
import { type App, PluginSettingTab, Setting, type SettingDefinitionItem } from 'obsidian';
import { DEFAULT_EXTRACT, type ExtractOptions } from './extract';
import type ExcelHandsPlugin from './main';

export interface Settings { extract: ExtractOptions; backupsToKeep: number; openXlsx: boolean }
export const DEFAULT_SETTINGS: Settings = { extract: DEFAULT_EXTRACT, backupsToKeep: 10, openXlsx: true };
export const MAX_BACKUPS = 100;

/** A whole number from 1 to MAX_BACKUPS, or undefined for anything else. */
export function parseBackupsToKeep(value: unknown): number | undefined {
  const n = typeof value === 'number' ? value : typeof value === 'string' && /^\s*\d{1,4}\s*$/.test(value) ? Number(value) : NaN;
  return Number.isInteger(n) && n >= 1 && n <= MAX_BACKUPS ? n : undefined;
}

/** Saved data wins key by key, so a data.json written by an older version keeps working and gains the new defaults. */
export function mergeSettings(data: unknown): Settings {
  const saved = (data && typeof data === 'object' ? data : {}) as Partial<Record<keyof Settings, unknown>>;
  const extract = saved.extract && typeof saved.extract === 'object' ? saved.extract as Partial<ExtractOptions> : {};
  return {
    extract: { ...DEFAULT_EXTRACT, ...extract },
    backupsToKeep: parseBackupsToKeep(saved.backupsToKeep) ?? DEFAULT_SETTINGS.backupsToKeep,
    openXlsx: typeof saved.openXlsx === 'boolean' ? saved.openXlsx : DEFAULT_SETTINGS.openXlsx,
  };
}

export class ExcelHandsSettingTab extends PluginSettingTab {
  constructor(app: App, private plugin: ExcelHandsPlugin) { super(app, plugin); }

  private openXlsxDescription(): string {
    const owner = this.plugin.xlsxOwner;
    return t('settings_open_xlsx_desc') + (owner ? ` ${t('settings_open_xlsx_owned', [owner])}` : '');
  }

  /** Where backups go and that nothing leaves the vault; part of the backups row because 1.13+ drops rows without a name. */
  private backupsDescription(): string { return `${t('settings_backups_desc')} ${t('settings_info', [this.plugin.backupDir()])}`; }

  private addOpenXlsxControl(setting: Setting): void {
    setting.addToggle(toggle => toggle.setValue(this.plugin.settings.openXlsx).onChange(value => {
      this.plugin.settings.openXlsx = value;
      void this.plugin.saveSettings();
    }));
  }

  private addBackupsControl(setting: Setting): void {
    setting.addText(text => {
      text.inputEl.type = 'number';
      text.inputEl.min = '1';
      text.inputEl.max = String(MAX_BACKUPS);
      text.setValue(String(this.plugin.settings.backupsToKeep)).onChange(value => {
        const n = parseBackupsToKeep(value);
        if (n === undefined) return;
        this.plugin.settings.backupsToKeep = n;
        void this.plugin.saveSettings();
      });
    });
  }

  /** Obsidian 1.13 and later render (and search) the tab from these; older versions call display(). */
  getSettingDefinitions(): SettingDefinitionItem[] {
    return [
      { name: t('settings_open_xlsx'), desc: this.openXlsxDescription(), render: setting => this.addOpenXlsxControl(setting) },
      { name: t('settings_backups'), desc: this.backupsDescription(), render: setting => this.addBackupsControl(setting) },
    ];
  }

  display(): void {
    const { containerEl } = this;
    containerEl.empty();
    this.addOpenXlsxControl(new Setting(containerEl).setName(t('settings_open_xlsx')).setDesc(this.openXlsxDescription()));
    this.addBackupsControl(new Setting(containerEl).setName(t('settings_backups')).setDesc(this.backupsDescription()));
  }
}
