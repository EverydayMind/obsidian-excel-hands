import type { App } from 'obsidian';

export type XlsxRegistration = 'register' | 'skip-owned' | 'skip-disabled';

/** Whether this plugin claims the .xlsx extension: never over another plugin's view, and only when the setting is on. */
export function decideXlsxRegistration(owner: string | undefined, ourType: string, enabled: boolean): XlsxRegistration {
  if (owner && owner !== ourType) return 'skip-owned';
  return enabled ? 'register' : 'skip-disabled';
}

/** The view type that currently opens .xlsx files, read defensively because the registry is not public API. */
export function currentXlsxOwner(app: App): string | undefined {
  const registry = (app as unknown as { viewRegistry?: { getTypeByExtension?(extension: string): string | undefined } }).viewRegistry;
  try { return registry?.getTypeByExtension?.('xlsx') || undefined; } catch { return undefined; }
}

export const isXlsxExtension = (extension: string): boolean => extension.toLowerCase() === 'xlsx';

/** Unsaved edits are worth a notice only when no other open view still shows the same session. */
export function shouldNotifyUnsaved<S extends { dirty: boolean }>(session: S, otherViewSessions: ReadonlyArray<S | undefined>): boolean {
  return session.dirty && !otherViewSessions.includes(session);
}

/** F2 starts editing only for a loaded workbook that is not already being edited, with focus inside the grid. */
export function shouldBeginEditOnF2(state: { hasSession: boolean; editing: boolean; focusInGrid: boolean }): boolean {
  return state.hasSession && !state.editing && state.focusInGrid;
}
