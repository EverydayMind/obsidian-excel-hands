import { messages, type MessageKey } from './messages';

export type Locale = 'ko' | 'en';
let initialized: Locale | undefined;
let testLocale: Locale | undefined;

function valid(value: unknown): value is string {
  return typeof value === 'string' && /^[a-z]{2,3}(?:-[a-z0-9]{2,8})*$/i.test(value.trim());
}

/** A valid app language wins, even when the operating system uses Korean. */
export function resolveLocale(appLanguage: () => unknown, browserLanguage: () => unknown = () => (typeof navigator === 'undefined' ? undefined : navigator.language)): Locale {
  for (const read of [appLanguage, browserLanguage]) {
    try {
      const value = read();
      if (valid(value)) return value.trim().toLowerCase().startsWith('ko') ? 'ko' : 'en';
    } catch { /* An unavailable language source falls through. */ }
  }
  return 'en';
}

/** Called once at plugin load; subsequent calls keep the language pinned. */
export function initLocale(appLanguage: () => unknown): Locale {
  initialized ??= resolveLocale(appLanguage);
  return initialized;
}

export function getLocale(): Locale { return testLocale ?? initialized ?? 'en'; }
export function setLocaleForTests(locale: Locale | undefined): void { testLocale = locale; }

export function translator(locale: Locale) {
  return (key: MessageKey, values: readonly unknown[] = []): string =>
    messages[key][locale].replace(/\{(\d+)\}/g, (_match, index: string) => String(values[Number(index)]));
}

export function t(key: MessageKey, values: readonly unknown[] = []): string {
  return translator(getLocale())(key, values);
}
