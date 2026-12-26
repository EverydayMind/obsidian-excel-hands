import { fixed } from '../exact';
import { attr } from './xml';

/** Built-in number formats that are not "General". Ids 14-22 are locale dates; they are shown in ISO style. */
const BUILTIN: Record<number, string> = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00',
  14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM',
  20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;(#,##0)', 39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;(#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0',
};

/** Format codes by cell style index (the `s` attribute). Styles using General are absent. */
export function parseStyleFormats(stylesXml: string | undefined): Map<number, string> {
  const out = new Map<number, string>();
  if (!stylesXml) return out;
  const custom = new Map<number, string>();
  for (const m of stylesXml.matchAll(/<numFmt\b[^>]*>/g)) {
    const id = Number(attr(m[0], 'numFmtId')), code = attr(m[0], 'formatCode');
    if (Number.isFinite(id) && code !== undefined) custom.set(id, code);
  }
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? '';
  let index = 0;
  for (const m of xfs.matchAll(/<xf\b[^>]*>/g)) {
    const id = Number(attr(m[0], 'numFmtId') ?? 0);
    const code = custom.get(id) ?? BUILTIN[id];
    if (code && code.toLowerCase() !== 'general') out.set(index, code);
    index++;
  }
  return out;
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const pad = (n: number, w = 2) => String(n).padStart(w, '0');

/** Section of a format code that applies to the value (positive;negative;zero). */
function pickSection(code: string, value: number): { section: string; negativeHandled: boolean } {
  const parts: string[] = [];
  let cur = '', quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '\\' && i + 1 < code.length) { cur += ch + code[++i]; continue; }
    if (ch === '"') quoted = !quoted;
    if (ch === ';' && !quoted) { parts.push(cur); cur = ''; } else cur += ch;
  }
  parts.push(cur);
  if (value < 0 && parts.length > 1) return { section: parts[1], negativeHandled: true };
  if (value === 0 && parts.length > 2) return { section: parts[2], negativeHandled: false };
  return { section: parts[0], negativeHandled: false };
}

export function isPercentFormat(code: string, value: number): boolean {
  const section = pickSection(code, value).section;
  return /%/.test(section.replace(/"[^"]*"|\\.|\[[^\]]*\]|_.|\*./g, ''));
}

function stripDecor(section: string): string {
  return section.replace(/\[(?!h\]|m\]|s\])[^\]]*\]/gi, '').replace(/\\(.)/g, '$1').replace(/_.|\*./g, '');
}

function isDateFormat(section: string): boolean {
  const bare = section.replace(/"[^"]*"/g, '').replace(/\[(?!h\]|m\]|s\])[^\]]*\]/gi, '').replace(/\\./g, '');
  return /[ymdhs]/i.test(bare) && !/[#0?]/.test(bare.replace(/[ymdhs.:\- /AMP,]/gi, ''));
}

/** "m" right after h or right before s means minutes, otherwise months. */
function isMinuteToken(tokens: string[], i: number): boolean {
  const prev = tokens.slice(0, i).reverse().find(x => /^(h+|\[h+\]|:)$/i.test(x) || /^[ymd]+$/i.test(x));
  const next = tokens.slice(i + 1).find(x => /^(s+|:)$/i.test(x) || /^[ymd]+$/i.test(x));
  return !!((prev && /^(h+|\[h+\])$/i.test(prev)) || (prev === ':' && /^(h+|\[h+\])$/i.test(tokens.slice(0, i).reverse().find(x => x !== ':') ?? '')) || (next !== undefined && /^s+$/i.test(next)));
}

/** Whether formatNumeric shows this value as a calendar date (year, month or day; not a time of day or a duration). */
export function showsCalendarDate(value: number, code: string): boolean {
  if (!Number.isFinite(value) || value < 0) return false;
  const { section } = pickSection(code, value);
  if (/^\s*@\s*$/.test(section) || !isDateFormat(section)) return false;
  // Literals, escapes, padding (_x), fill (*x) and non-elapsed brackets show no date part.
  const clean = section.replace(/"[^"]*"|\\.|_.|\*./g, '').replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '');
  const tokens = clean.match(/\[h+\]|\[m+\]|\[s+\]|AM\/PM|A\/P|y+|m+|d+|h+|s+|./gi) ?? [];
  return tokens.some((token, i) => /^[yd]+$/i.test(token) || (/^m+$/i.test(token) && !isMinuteToken(tokens, i)));
}

export function serialDateDay(serial: number): number {
  const days = Math.floor(serial);
  return Date.UTC(1899, 11, 30) + (days + (serial >= 60 ? 0 : 1)) * 86_400_000;
}

function formatDate(serial: number, section: string): string {
  // Excel counts 1900-02-29 as a real day; serials above 60 are shifted by one to compensate.
  const days = Math.floor(serial);
  const ms = Math.round((serial - days) * 86_400_000);
  const date = new Date(serialDateDay(serial) + ms);
  const Y = date.getUTCFullYear(), M = date.getUTCMonth(), D = date.getUTCDate();
  const h = date.getUTCHours(), mi = date.getUTCMinutes(), s = date.getUTCSeconds();
  const ampm = /AM\/PM|A\/P/i.test(section);
  const tokens = stripDecor(section).match(/"[^"]*"|\[h+\]|\[m+\]|\[s+\]|AM\/PM|A\/P|y+|m+|d+|h+|s+|\.0+|./gi) ?? [];
  let out = '';
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i], low = t.toLowerCase();
    if (t.startsWith('"')) out += t.slice(1, -1);
    else if (/^\[h+\]$/.test(low)) out += String(Math.floor(serial * 24));
    else if (/^\[m+\]$/.test(low)) out += String(Math.floor(serial * 1440));
    else if (/^\[s+\]$/.test(low)) out += String(Math.floor(serial * 86400));
    else if (/^y+$/.test(low)) out += low.length <= 2 ? pad(Y % 100) : String(Y);
    else if (/^d+$/.test(low)) out += low.length === 1 ? String(D) : low.length === 2 ? pad(D) : ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][date.getUTCDay()];
    else if (/^h+$/.test(low)) { const hh = ampm ? (h % 12 || 12) : h; out += low.length === 1 ? String(hh) : pad(hh); }
    else if (/^s+$/.test(low)) out += low.length === 1 ? String(s) : pad(s);
    else if (/^m+$/.test(low)) {
      const minute = isMinuteToken(tokens, i);
      if (minute) out += low.length === 1 ? String(mi) : pad(mi);
      else out += low.length === 1 ? String(M + 1) : low.length === 2 ? pad(M + 1) : MONTHS[M];
    } else if (/^am\/pm$|^a\/p$/i.test(t)) out += h < 12 ? 'AM' : 'PM';
    else if (/^\.0+$/.test(t)) out += `.${String(Math.round(date.getUTCMilliseconds() / 10 ** (3 - (t.length - 1)))).padStart(t.length - 1, '0')}`;
    else out += t;
  }
  return out;
}

function groupThousands(int: string): string { return int.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

/** Delimits a quoted literal that was swapped out of the format code; built at runtime so no control character sits in a regex literal. */
const MARK = String.fromCharCode(1);
const MARKED = `${MARK}\\d+${MARK}`;
const MARKED_INDEX = `${MARK}(\\d+)${MARK}`;

function formatNumber(value: number, section: string, negativeHandled: boolean): string {
  let fmt = stripDecor(section);
  const literals: string[] = [];
  fmt = fmt.replace(/"([^"]*)"/g, (_, lit: string) => { literals.push(lit); return `${MARK}${literals.length - 1}${MARK}`; });
  const percent = isPercentFormat(section, value) ? 1 : 0;
  const n = Math.abs(value) * 100 ** Math.min(percent, 1);
  let scale = percent ? 100 : 1;
  const sci = /0(?:\.0+)?E[+-]0+/i.exec(fmt);
  const numMatch = /[#0?][#0?,]*(?:\.[#0?]+)?|\.[#0?]+/.exec(fmt.replace(new RegExp(MARKED, 'g'), m => ' '.repeat(m.length)));
  const raw = numMatch?.[0] ?? '';
  if (!raw || !/[#0?]/.test(raw)) return String(value);
  const idx = numMatch?.index ?? 0;
  const decimals = raw.includes('.') ? raw.split('.')[1].replace(/[^#0?]/g, '').length : 0;
  const mainPart = raw.split('.')[0];
  const grouped = mainPart.includes(',');
  // Trailing commas scale by a thousand each.
  const scaleCommas = /,+$/.exec(mainPart)?.[0].length ?? 0;
  if (scaleCommas && !raw.includes('.')) scale /= 1000 ** scaleCommas;
  let body: string;
  if (sci) {
    const exp = n === 0 ? 0 : Math.floor(Math.log10(n));
    const digits = (sci[0].split('E')[0].split('.')[1] ?? '').length;
    body = `${(n / 10 ** exp).toFixed(digits)}E${exp < 0 ? '-' : '+'}${pad(Math.abs(exp))}`;
  } else {
    let [int, frac = ''] = fixed(Math.abs(value), decimals, scale).split('.');
    const minInt = (mainPart.match(/0/g) ?? []).length;
    int = int.padStart(minInt, '0');
    if (int === '0' && minInt === 0 && frac) int = '';
    // Optional trailing decimal digits ('#') drop their zeros.
    const required = (raw.split('.')[1] ?? '').replace(/#/g, '').length;
    while (frac.length > required && frac.endsWith('0')) frac = frac.slice(0, -1);
    body = (grouped ? groupThousands(int) : int) + (frac ? `.${frac}` : '');
  }
  const prefix = fmt.slice(0, idx), suffix = fmt.slice(idx + raw.length);
  let out = (prefix + body + suffix).replace(new RegExp(MARKED_INDEX, 'g'), (_, i: string) => literals[Number(i)]).replace(/\?/g, '');
  if (value < 0 && !negativeHandled) out = `-${out}`;
  return out;
}

/** The text Excel would show for a numeric value under a format code. Text, booleans and unknown codes pass through. */
export function formatNumeric(value: number, code: string): string {
  if (!Number.isFinite(value)) return String(value);
  const { section, negativeHandled } = pickSection(code, value);
  if (/^\s*@\s*$/.test(section)) return String(value);
  try {
    if (isDateFormat(section)) return value < 0 ? String(value) : formatDate(value, section);
    return formatNumber(value, section, negativeHandled);
  } catch {
    return String(value);
  }
}
