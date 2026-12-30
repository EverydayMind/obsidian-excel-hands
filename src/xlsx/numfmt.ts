import { fixed, multiplied, tidy } from '../exact';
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

/** The condition that a section starts with, such as [>=1000], for this value. Undefined where it has none. */
function conditionHolds(section: string, value: number): boolean | undefined {
  const match = /^\s*(?:\[[^\]<>=]*\]\s*)*\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]/.exec(section);
  if (!match) return undefined;
  const limit = Number(match[2]);
  return match[1] === '<=' ? value <= limit : match[1] === '>=' ? value >= limit : match[1] === '<>' ? value !== limit
    : match[1] === '<' ? value < limit : match[1] === '>' ? value > limit : value === limit;
}

/** Section of a format code that applies to the value (positive;negative;zero, or by the conditions that they start with). */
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
  const first = conditionHolds(parts[0], value), second = parts.length > 1 ? conditionHolds(parts[1], value) : undefined;
  if (first !== undefined || second !== undefined) {
    // The last section is for everything else. A section for negative numbers alone shows them without a minus.
    const rest = second === undefined && parts.length > 2 && value < 0 ? 1 : Math.min(parts.length, 3) - 1;
    const at = first ? 0 : second ? 1 : first === undefined && (value > 0 || parts.length === 2) ? 0 : rest;
    // No section is for this value. Excel fills the cell with # then; the number says more.
    if ([first, second][at] === false) return { section: 'General', negativeHandled: false };
    return { section: parts[at], negativeHandled: value < 0 && (/\[<=?\s*0\]/.test(parts[at]) || at === 1 && second === undefined && (parts.length > 2 || /\[>=?\s*0\]/.test(parts[0]))) };
  }
  if (value < 0 && parts.length > 1) return { section: parts[1], negativeHandled: true };
  if (value === 0 && parts.length > 2) return { section: parts[2], negativeHandled: false };
  return { section: parts[0], negativeHandled: false };
}

export function isPercentFormat(code: string, value: number): boolean {
  const section = pickSection(code, value).section;
  return /%/.test(section.replace(/"[^"]*"|\\.|\[[^\]]*\]|_.|\*./g, ''));
}

function stripDecor(section: string): string {
  // [$USD-409] shows USD; the part behind the hyphen is a locale.
  return section.replace(/\[\$([^\]-]+)[^\]]*\]/g, '"$1"').replace(/\[(?!h\]|m\]|s\])[^\]]*\]/gi, '').replace(/\\(.)/g, '$1').replace(/_.|\*./g, '');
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

/** Midnight of the day that a serial number stands for. In the 1904 system day 0 is 1904-01-01. */
export function serialDateDay(serial: number, date1904 = false): number {
  // A day less a fraction of a millisecond is what a formula left of the next one.
  const days = Math.floor(Math.round(serial * 86_400_000) / 86_400_000);
  if (date1904) return Date.UTC(1904, 0, 1) + days * 86_400_000;
  return Date.UTC(1899, 11, 30) + (days + (serial >= 60 ? 0 : 1)) * 86_400_000;
}

function formatDate(serial: number, section: string, date1904: boolean): string {
  // Excel counts 1900-02-29 as a real day; serials above 60 are shifted by one to compensate.
  // To the millisecond: 48 hours added up from parts may be stored as 1.9999999999999998 days.
  const whole = Math.round(serial * 86_400_000), ms = whole % 86_400_000;
  const date = new Date(serialDateDay(serial, date1904) + ms);
  const Y = date.getUTCFullYear(), M = date.getUTCMonth(), D = date.getUTCDate();
  const h = date.getUTCHours(), mi = date.getUTCMinutes(), s = date.getUTCSeconds();
  const ampm = /AM\/PM|A\/P/i.test(section);
  const tokens = stripDecor(section).match(/"[^"]*"|\[h+\]|\[m+\]|\[s+\]|AM\/PM|A\/P|y+|m+|d+|h+|s+|\.0+|./gi) ?? [];
  let out = '';
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i], low = t.toLowerCase();
    if (t.startsWith('"')) out += t.slice(1, -1);
    else if (/^\[h+\]$/.test(low)) out += String(Math.floor(whole / 3_600_000));
    else if (/^\[m+\]$/.test(low)) out += String(Math.floor(whole / 60_000));
    else if (/^\[s+\]$/.test(low)) out += String(Math.floor(whole / 1000));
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

/**
 * The digits of a section and where they stand. Commas between digits group them; each comma at the end of the digits,
 * before or after the decimals, divides the number by a thousand.
 */
function numberPart(fmt: string): { raw: string; index: number; main: string; fraction: string; thousands: number } | undefined {
  const match = /[#0?][#0?,]*(?:\.[#0?]+)?,*|\.[#0?]+,*/.exec(fmt);
  if (!match) return undefined;
  const digits = match[0].replace(/,+$/, ''), [whole, fraction = ''] = digits.split('.');
  const main = whole.replace(/,+$/, '');
  return { raw: match[0], index: match.index, main, fraction, thousands: match[0].length - digits.length + whole.length - main.length };
}

const withoutLiterals = (section: string) => stripDecor(section.replace(/"[^"]*"|\\./g, ' '));

/** By how much the screen divides a number and the decimals that it leaves: 1,000 and 0 under "#,##0,", which shows 1500000 as 1,500. Otherwise 1. */
export function scaleOnScreen(value: number, code: string): { dividedBy: number; decimals: number } {
  const plain = { dividedBy: 1, decimals: 0 };
  if (!Number.isFinite(value) || !/[#0?],+(?![#0?,])/.test(code)) return plain;
  const { section } = pickSection(code, value);
  if (/^\s*@\s*$/.test(section) || isDateFormat(section) || isPercentFormat(code, value)) return plain;
  const clean = withoutLiterals(section), part = numberPart(clean);
  // An exponent says how large the number is; the comma before it is not followed.
  return !part || /E[+-]/i.test(clean) ? plain : { dividedBy: 1000 ** part.thousands, decimals: part.fraction.length };
}

export const shownDividedBy = (value: number, code: string): number => scaleOnScreen(value, code).dividedBy;

/** Whether the number that such a format shows, multiplied back, is another number than the stored one. */
export function losesDigits(value: number, { dividedBy, decimals }: { dividedBy: number; decimals: number }): boolean {
  const size = tidy(Math.abs(value)), step = dividedBy / 10 ** decimals;
  // The last digit on screen stands for a whole number of units in nearly every sheet.
  return Number.isInteger(step) && Number.isSafeInteger(size) ? size % step !== 0 : multiplied(Number(fixed(size, decimals, 1 / dividedBy)), dividedBy) !== size;
}

/** Digits spread over a format such as 000-00-00000, from the right. The first group takes all that are left over. */
function spreadDigits(value: number, fmt: string, blank: string): string | undefined {
  const runs = [...blank.matchAll(/[#0?]+/g)];
  if (runs.length < 2 || !Number.isSafeInteger(value) || /[.,/%]|E[+-]/i.test(blank)) return undefined;
  let digits = String(Math.abs(value)), out = fmt;
  runs.reverse().forEach((run, i) => {
    const from = i === runs.length - 1 ? 0 : Math.max(0, digits.length - run[0].length);
    const part = digits.slice(from).padStart((run[0].match(/0/g) ?? []).length, '0');
    digits = digits.slice(0, from);
    out = out.slice(0, run.index) + part + out.slice(run.index + run[0].length);
  });
  return out;
}

function formatNumber(value: number, section: string, negativeHandled: boolean): string {
  let fmt = stripDecor(section);
  const literals: string[] = [];
  fmt = fmt.replace(/"([^"]*)"/g, (_, lit: string) => { literals.push(lit); return `${MARK}${literals.length - 1}${MARK}`; });
  const percent = isPercentFormat(section, value) ? 1 : 0;
  const n = Math.abs(value) * 100 ** Math.min(percent, 1);
  const sci = /0(?:\.0+)?E([+-])(0+)/i.exec(fmt);
  const blank = fmt.replace(new RegExp(MARKED, 'g'), m => ' '.repeat(m.length));
  const signed = (text: string) => {
    const out = text.replace(new RegExp(MARKED_INDEX, 'g'), (_, i: string) => literals[Number(i)]).replace(/\?/g, '');
    return value < 0 && !negativeHandled ? `-${out}` : out;
  };
  const part = numberPart(blank);
  if (!part) {
    // A section of words alone shows them: 1 as "Yes". The dash of an accounting format stays the 0 that it stands for.
    const text = fmt.replace(/General|G\/표준/i, String(Math.abs(value)));
    return literals.length && !(value === 0 && /^[\s-]*$/.test(signed(text))) ? signed(text) : String(value);
  }
  const spread = spreadDigits(value, fmt, blank);
  if (spread !== undefined) return signed(spread);
  const { raw, index: idx, main: mainPart, fraction } = part;
  // More digits further on: a fraction (# ?/?) or another code that is not known here.
  if (!sci && /[#0?]/.test(blank.slice(idx + raw.length))) return String(value);
  const decimals = fraction.length, grouped = mainPart.includes(',');
  const scale = (percent ? 100 : 1) / 1000 ** part.thousands;
  let body: string;
  if (sci) {
    const [mantissa, exponent] = n.toExponential(decimals).split('e'), exp = Number(exponent);
    body = `${mantissa}E${exp < 0 ? '-' : sci[1] === '+' ? '+' : ''}${pad(Math.abs(exp), sci[2].length)}`;
  } else {
    let [int, frac = ''] = fixed(Math.abs(value), decimals, scale).split('.');
    const minInt = (mainPart.match(/0/g) ?? []).length;
    int = int.padStart(minInt, '0');
    if (int === '0' && minInt === 0 && frac) int = '';
    // Optional trailing decimal digits ('#') drop their zeros.
    const required = fraction.replace(/#/g, '').length;
    while (frac.length > required && frac.endsWith('0')) frac = frac.slice(0, -1);
    body = (grouped ? groupThousands(int) : int) + (frac ? `.${frac}` : '');
  }
  const prefix = fmt.slice(0, idx), suffix = fmt.slice(sci ? sci.index + sci[0].length : idx + raw.length);
  return signed(prefix + body + suffix);
}

/** The text Excel would show for a numeric value under a format code. Text, booleans and unknown codes pass through. */
export function formatNumeric(value: number, code: string, date1904 = false): string {
  if (!Number.isFinite(value)) return String(value);
  const { section, negativeHandled } = pickSection(code, value);
  if (/^\s*@\s*$/.test(section)) return String(value);
  try {
    if (isDateFormat(section)) return value < 0 ? String(value) : formatDate(value, section, date1904);
    return formatNumber(value, section, negativeHandled);
  } catch {
    return String(value);
  }
}
