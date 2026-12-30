import { t } from '../i18n/locale';
import JSZip from 'jszip';
import { lettersToCol, MAX_COLS, MAX_ROWS } from './address';
import { type Cell, type SheetData, type WorkbookData, setCell } from './model';
import { parseStyleFormats } from './numfmt';
import { addStyledBlank, addUnstyledBlank, columnStyle, readSheetLayout, rowStyle } from './sheetLayout';
import { parseCellStyles } from './styles';
import { attr, decodeXml, plainSpreadsheetMl, unsignedInt, xmlTrue } from './xml';
import { checkZipDirectoryIdentity } from './zipConsistency';
import { abortReason, verifyEmptyDirectory, verifyInflatedBudget, ZipBudgetError } from './zipBudget';

export class XlsxError extends Error {
  constructor(public code: 'NOT_XLSX' | 'ENCRYPTED' | 'CORRUPT' | 'TOO_LARGE', message: string) { super(message); }
}

/** Uncompressed UTF-16 code units accepted per XML part. */
export const MAX_PART_CHARS = 200 * 1024 * 1024;

// JSZip 3.10.1 exposes internalStream at runtime but omits it from its typings.
// Consume bounded chunks rather than allocating the complete decompressed part
// before checking its size. The package-wide byte budget is checked separately.
export function readBoundedPart(file: JSZip.JSZipObject, path: string, limit = MAX_PART_CHARS, signal?: AbortSignal): Promise<string> {
  signal?.throwIfAborted();
  type TextStream = {
    on(event: 'data', callback: (chunk: string) => void): TextStream;
    on(event: 'end', callback: () => void): TextStream;
    on(event: 'error', callback: (error: Error) => void): TextStream;
    pause(): TextStream;
    resume(): TextStream;
  };
  const stream = (file as JSZip.JSZipObject & { internalStream(type: 'string'): TextStream }).internalStream('string');
  return new Promise((resolve, reject) => {
    let chunks: string[] = [];
    let length = 0;
    let stopped = false;
    const abort = () => { if (!stopped) { stopped = true; stream.pause(); chunks = []; reject(abortReason(signal)); } };
    const finish = () => signal?.removeEventListener('abort', abort);
    signal?.addEventListener('abort', abort, { once: true });
    stream.on('data', chunk => {
      if (stopped) return;
      length += chunk.length;
      if (length > limit) {
        stopped = true;
        stream.pause();
        finish();
        chunks = [];
        reject(new XlsxError('TOO_LARGE', t('xlsx_reader_0', [path])));
        return;
      }
      chunks.push(chunk);
    }).on('error', error => { if (!stopped) { stopped = true; finish(); chunks = []; reject(error); } })
      .on('end', () => { if (!stopped) { stopped = true; finish(); resolve(chunks.join('')); chunks = []; } })
      .resume();
    if (signal?.aborted) abort();
  });
}

export async function openPackage(bytes: Uint8Array | ArrayBuffer, signal?: AbortSignal): Promise<JSZip> {
  signal?.throwIfAborted();
  const view = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  // Password-protected workbooks and legacy .xls are OLE2 compound files, not zip archives.
  if (view[0] === 0xd0 && view[1] === 0xcf && view[2] === 0x11 && view[3] === 0xe0) throw new XlsxError('ENCRYPTED', t('xlsx_reader_1'));
  try {
    const compressedDirectories = checkZipDirectoryIdentity(view);
    // JSZip discards directory contents before the aggregate budget can see
    // them. Bound output to one byte and reject any nonempty or invalid stream.
    for (const compressed of compressedDirectories) {
      signal?.throwIfAborted();
      await verifyEmptyDirectory(compressed, signal);
    }
    const zip = await JSZip.loadAsync(view);
    signal?.throwIfAborted();
    await verifyInflatedBudget(zip, undefined, signal);
    signal?.throwIfAborted();
    return zip;
  } catch (error) {
    signal?.throwIfAborted();
    if (error instanceof ZipBudgetError) throw new XlsxError('TOO_LARGE', error.message);
    throw new XlsxError('NOT_XLSX', t('xlsx_reader_2'));
  }
}

export async function readPart(zip: JSZip, path: string, signal?: AbortSignal): Promise<string | undefined> {
  signal?.throwIfAborted();
  const file = zip.file(path);
  if (!file) return undefined;
  return readBoundedPart(file, path, undefined, signal);
}

function resolveTarget(target: string): string {
  const clean = target.replace(/^\/+/, '');
  return target.startsWith('/') ? clean : `xl/${clean.replace(/^\.\//, '')}`;
}

export async function listSheets(zip: JSZip, signal?: AbortSignal): Promise<Array<{ name: string; part: string }>> {
  const workbook = plainSpreadsheetMl(await readPart(zip, 'xl/workbook.xml', signal));
  const rels = await readPart(zip, 'xl/_rels/workbook.xml.rels', signal);
  if (!workbook || !rels) throw new XlsxError('CORRUPT', t('xlsx_reader_3'));
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], 'Id'), target = attr(m[0], 'Target');
    if (id && target) targets.set(id, resolveTarget(target));
  }
  const sheets: Array<{ name: string; part: string }> = [];
  for (const m of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const name = attr(m[0], 'name'), rid = attr(m[0], 'r:id');
    const part = rid ? targets.get(rid) : undefined;
    if (name && part) sheets.push({ name, part });
  }
  if (!sheets.length) throw new XlsxError('CORRUPT', t('xlsx_reader_4'));
  return sheets;
}

function sharedStrings(xml: string | undefined): string[] {
  if (!xml) return [];
  const out: string[] = [];
  for (const si of xml.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)) {
    const body = (si[1] ?? '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
    let text = '';
    for (const t of body.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)) text += decodeXml(t[1] ?? '');
    out.push(text);
  }
  return out;
}

function parseCellXml(openTag: string, inner: string, strings: string[], formats?: Map<number, string>, withLayout = true, date1904 = false): Cell | undefined {
  const type = attr(openTag, 't') ?? 'n';
  const f = /<f\b[^>]*?(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
  const formula = f ? decodeXml(f[1] ?? '') : undefined;
  const stored = /<v\b[^>]*?(?:\/>|>([\s\S]*?)<\/v>)/.exec(inner);
  const raw = stored ? decodeXml(stored[1] ?? '') : undefined;
  let value: Cell['value'] = null, error = false;
  if (type === 'inlineStr') {
    value = '';
    for (const t of inner.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)) value += decodeXml(t[1] ?? '');
  } else if (raw !== undefined && (type === 'str' || raw.trim() !== '')) {
    // An empty <v> is a result only for text (="" shows nothing). Programs that do not calculate write one behind each formula.
    if (type === 's') value = strings[Number(raw)] ?? '';
    else if (type === 'str' || type === 'd') value = raw;
    else if (type === 'b') value = raw === '1';
    else if (type === 'e') { value = raw; error = true; }
    else { const n = Number(raw); value = Number.isFinite(n) ? n : raw; }
  }
  if (value === null && formula === undefined) return undefined;
  const rawStyle = attr(openTag, 's');
  const fmt = rawStyle === undefined ? undefined : formats?.get(Number(rawStyle));
  const cell: Cell = { value, ...(formula === undefined ? {} : { formula }), ...(error ? { error } : {}), ...(fmt && typeof value === 'number' ? { fmt, ...(date1904 ? { date1904 } : {}) } : {}) };
  // A <c> without s shows xf 0 even inside a styled row or column: only cells missing from the file inherit.
  if (withLayout) cell.style = unsignedInt(rawStyle) ?? 0;
  return cell;
}

export function parseSheet(xml: string, name: string, part: string, strings: string[], formats?: Map<number, string>, withLayout = true, date1904 = false): SheetData {
  const sheet: SheetData = { name, part, rows: new Map(), maxRow: 0, maxCol: 0 };
  const data = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
  const layout = withLayout ? readSheetLayout(data ? xml.slice(0, data.index) : xml, data ? xml.slice(data.index + data[0].length) : '') : undefined;
  if (layout) sheet.layout = layout;
  let implicitRow = 0;
  for (const rowMatch of (data?.[1] ?? '').matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    implicitRow = Number(attr(rowMatch[1], 'r')) || implicitRow + 1;
    if (layout && implicitRow >= 1 && implicitRow <= MAX_ROWS && Number.isInteger(implicitRow)) {
      if (xmlTrue(attr(rowMatch[1], 'hidden')) !== layout.zeroHeight) layout.rowExceptions.push(implicitRow);
      const style = rowStyle(rowMatch[1]);
      if (style !== undefined) layout.rowStyles.set(implicitRow, style);
    }
    let implicitCol = 0;
    for (const cm of (rowMatch[2] ?? '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const ref = attr(cm[1], 'r');
      let col = implicitCol + 1, row = implicitRow;
      if (ref) { const m = /^([A-Za-z]+)(\d+)$/.exec(ref); if (m) { col = lettersToCol(m[1]); row = Number(m[2]); } }
      implicitCol = col;
      const cell = parseCellXml(cm[1], cm[2] ?? '', strings, formats, withLayout, date1904);
      if (cell) setCell(sheet, row, col, cell);
      else if (layout && row >= 1 && row <= MAX_ROWS && col >= 1 && col <= MAX_COLS) {
        const rawStyle = attr(cm[1], 's');
        const style = unsignedInt(rawStyle);
        if (style !== undefined) addStyledBlank(layout, row, col, style);
        else if (rawStyle === undefined) {
          const inherited = layout.rowStyles.get(row) ?? columnStyle(layout.columns, col);
          if (inherited !== undefined && inherited !== 0) addUnstyledBlank(layout, row, col);
        }
      }
    }
  }
  return sheet;
}

async function optionalStylePart(zip: JSZip, path: string, signal?: AbortSignal): Promise<string | undefined> {
  try { return await readPart(zip, path, signal); } catch { signal?.throwIfAborted(); return undefined; }
}

async function readTheme(zip: JSZip, signal?: AbortSignal): Promise<string | undefined> {
  const rels = await optionalStylePart(zip, 'xl/_rels/workbook.xml.rels', signal);
  for (const [tag] of (rels ?? '').matchAll(/<Relationship\b[^>]*>/g)) {
    if (!attr(tag, 'Type')?.endsWith('/theme') || attr(tag, 'TargetMode') === 'External') continue;
    const target = attr(tag, 'Target');
    if (!target) continue;
    const segments: string[] = [];
    for (const segment of resolveTarget(target).split('/')) {
      if (segment === '..') segments.pop();
      else if (segment && segment !== '.') segments.push(segment);
    }
    return optionalStylePart(zip, segments.join('/'), signal);
  }
  return optionalStylePart(zip, 'xl/theme/theme1.xml', signal);
}

export async function readWorkbook(zip: JSZip, signal?: AbortSignal, withLayout = true): Promise<WorkbookData> {
  const strings = sharedStrings(plainSpreadsheetMl(await readPart(zip, 'xl/sharedStrings.xml', signal)));
  const stylesXml = plainSpreadsheetMl(await optionalStylePart(zip, 'xl/styles.xml', signal));
  const formats = parseStyleFormats(stylesXml);
  const theme = withLayout && stylesXml && /\btheme\s*=/.test(stylesXml) ? await readTheme(zip, signal) : undefined;
  const styles = withLayout ? parseCellStyles(stylesXml, theme) : undefined;
  const workbookXml = plainSpreadsheetMl(await readPart(zip, 'xl/workbook.xml', signal));
  const markup = (workbookXml ?? '').replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>/g, '');
  const workbookPr = /<(?:[\w.-]+:)?workbookPr\b[^>]*>/.exec(markup)?.[0];
  const date1904 = workbookPr !== undefined && xmlTrue(attr(workbookPr, 'date1904'));
  const sheets: SheetData[] = [];
  for (const info of await listSheets(zip, signal)) {
    signal?.throwIfAborted();
    const xml = await readPart(zip, info.part, signal);
    if (xml === undefined) throw new XlsxError('CORRUPT', t('xlsx_reader_5', [info.name, info.part]));
    sheets.push(parseSheet(plainSpreadsheetMl(xml), info.name, info.part, strings, formats, withLayout, date1904));
  }
  signal?.throwIfAborted();
  return { sheets, ...(date1904 ? { date1904: true as const } : {}), ...(styles ? { styles } : {}), ...(formats.size ? { numberFormats: formats } : {}) };
}
