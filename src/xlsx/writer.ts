import { t } from '../i18n/locale';
import JSZip from 'jszip';
import { colToLetters, lettersToCol, parseCell } from './address';
import type { CellInput } from './model';
import { listSheets, openPackage, readPart } from './reader';
import { columnStyle, readColumns, readMerges, rowStyle, type ColumnDefinition } from './sheetLayout';
import { attr, encodeXml, mainPrefix, withoutPrefix, withPrefix } from './xml';

/**
 * Saving patches only the worksheet parts that changed, cell by cell. Every other part of the package (styles,
 * charts, drawings, defined names, pivot tables...) is carried over untouched. This is the guarantee the
 * plugin makes instead of re-serialising a workbook model, which would drop whatever the model does not know.
 */
export interface CellEdit { sheet: string; row: number; col: number; input: CellInput }

export interface PatchResult { bytes: Uint8Array; changedSheets: string[]; droppedCalcChain: boolean }

function cellXml(ref: string, style: string | undefined, input: CellInput): string {
  const s = style === undefined ? '' : ` s="${encodeXml(style)}"`;
  if (input.kind === 'clear') return `<c r="${ref}"${s}/>`;
  if (input.kind === 'formula') return `<c r="${ref}"${s}><f>${encodeXml(input.formula)}</f></c>`;
  const v = input.value;
  if (typeof v === 'number') return `<c r="${ref}"${s}><v>${String(v)}</v></c>`;
  if (typeof v === 'boolean') return `<c r="${ref}"${s} t="b"><v>${v ? 1 : 0}</v></c>`;
  return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${encodeXml(v)}</t></is></c>`;
}

interface Chunk { key: number; text: string }

function colOf(openTag: string): number {
  const m = /^([A-Za-z]+)\d+$/.exec(attr(openTag, 'r') ?? '');
  return m ? lettersToCol(m[1]) : 0;
}

/** Patches one worksheet's XML. Returns the new XML and whether any replaced or written cell involved a formula. */
export function patchSheetXml(xml: string, edits: Array<{ row: number; col: number; input: CellInput }>): { xml: string; touchedFormula: boolean } {
  let touchedFormula = edits.some(e => e.input.kind === 'formula');
  const byRow = new Map<number, Map<number, CellInput>>();
  for (const e of edits) {
    let r = byRow.get(e.row);
    if (!r) byRow.set(e.row, r = new Map<number, CellInput>());
    r.set(e.col, e.input);
  }
  const sd = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
  if (!sd) throw new Error(t('xlsx_writer_0'));
  const beforeData = xml.slice(0, sd.index), afterData = xml.slice(sd.index + sd[0].length);
  const columns = readColumns(beforeData, afterData);
  const merges = readMerges(beforeData, afterData);
  for (const edit of edits) {
    if (merges.isCovered(edit.row, edit.col)) throw new Error(t('xlsx_writer_merged', [`${colToLetters(edit.col)}${edit.row}`]));
  }
  const rows: Chunk[] = [];
  let implicit = 0;
  for (const m of (sd[1] ?? '').matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    implicit = Number(attr(m[1], 'r')) || implicit + 1;
    const edit = byRow.get(implicit);
    if (!edit) { rows.push({ key: implicit, text: m[0] }); continue; }
    rows.push({ key: implicit, text: patchRow(m[1], m[2] ?? '', implicit, edit, columns, () => { touchedFormula = true; }) });
    byRow.delete(implicit);
  }
  for (const [r, edit] of byRow) rows.push({ key: r, text: patchRow('', '', r, edit, columns, () => { touchedFormula = true; }) });
  rows.sort((a, b) => a.key - b.key);
  const body = `<sheetData>${rows.map(r => r.text).join('')}</sheetData>`;
  let out = xml.slice(0, sd.index) + body + xml.slice(sd.index + sd[0].length);
  out = extendDimension(out, edits);
  return { xml: out, touchedFormula };
}

function patchRow(openAttrs: string, inner: string, rowNumber: number, edit: Map<number, CellInput>, columns: ColumnDefinition[], formulaSeen: () => void): string {
  const cells: Chunk[] = [];
  for (const m of inner.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const col = colOf(m[1]);
    const input = edit.get(col);
    if (!input) { cells.push({ key: col, text: m[0] }); continue; }
    if (/<f\b/.test(m[2] ?? '')) formulaSeen();
    cells.push({ key: col, text: cellXml(`${colToLetters(col)}${rowNumber}`, attr(m[1], 's'), input) });
    edit.delete(col);
  }
  const inheritedRow = rowStyle(openAttrs);
  for (const [col, input] of edit) {
    const style = inheritedRow ?? columnStyle(columns, col);
    cells.push({ key: col, text: cellXml(`${colToLetters(col)}${rowNumber}`, style?.toString(), input) });
  }
  cells.sort((a, b) => a.key - b.key);
  // Attributes other than r and the optional spans hint (stale once cells are added) are kept as they were.
  const kept = openAttrs.replace(/\s+spans\s*=\s*(?:"[^"]*"|'[^']*')/, '').replace(/\s+r\s*=\s*(?:"[^"]*"|'[^']*')/, '');
  return `<row r="${rowNumber}"${kept}>${cells.map(c => c.text).join('')}</row>`;
}

function extendDimension(xml: string, edits: Array<{ row: number; col: number }>): string {
  const m = /<dimension\b[^>]*\bref\s*=\s*"([^"]*)"[^>]*\/>/.exec(xml);
  if (!m) return xml;
  const [a, b = a] = m[1].split(':');
  let start, end;
  try { start = parseCell(a); end = parseCell(b); } catch { return xml; }
  for (const e of edits) {
    start = { row: Math.min(start.row, e.row), col: Math.min(start.col, e.col) };
    end = { row: Math.max(end.row, e.row), col: Math.max(end.col, e.col) };
  }
  const ref = `${colToLetters(start.col)}${start.row}:${colToLetters(end.col)}${end.row}`;
  return xml.replace(m[0], m[0].replace(/ref\s*=\s*"[^"]*"/, `ref="${ref}"`));
}

/** Excel rejects a calcChain that lists a cell which is no longer a formula, so the chain is removed and rebuilt by Excel. */
async function dropCalcChain(zip: JSZip): Promise<void> {
  zip.remove('xl/calcChain.xml');
  const rels = await readPart(zip, 'xl/_rels/workbook.xml.rels');
  if (rels) zip.file('xl/_rels/workbook.xml.rels', new TextEncoder().encode(rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, '')));
  const types = await readPart(zip, '[Content_Types].xml');
  if (types) zip.file('[Content_Types].xml', new TextEncoder().encode(types.replace(/<Override\b[^>]*calcChain[^>]*\/>/g, '')));
}

/** Asks Excel to recalculate every formula on open, because cached results of dependants are stale after an edit. */
function requestRecalculation(workbookXml: string): string {
  const existing = /<calcPr\b[^>]*?\/?>/.exec(workbookXml);
  if (existing) {
    const tag = existing[0];
    const next = /fullCalcOnLoad\s*=/.test(tag)
      ? tag.replace(/fullCalcOnLoad\s*=\s*"[^"]*"/, 'fullCalcOnLoad="1"')
      : tag.replace(/(\s*\/?>)$/, ' fullCalcOnLoad="1"$1');
    return workbookXml.replace(tag, next);
  }
  // CT_Workbook order: ... sheets, functionGroups, externalReferences, definedNames, calcPr, oleSize, ...
  const sheetsEnd = workbookXml.indexOf('</sheets>');
  if (sheetsEnd < 0) return workbookXml;
  const rest = workbookXml.slice(sheetsEnd);
  const next = /<(oleSize|customWorkbookViews|pivotCaches|slicerCaches|extLst|fileRecoveryPr|webPublishing)\b|<\/workbook>/.exec(rest);
  if (!next) return workbookXml;
  const at = sheetsEnd + next.index;
  return `${workbookXml.slice(0, at)}<calcPr fullCalcOnLoad="1"/>${workbookXml.slice(at)}`;
}

/**
 * Patches a part through its unprefixed form and puts the SpreadsheetML prefix back (Hancom Cell writes `<x:c>`).
 * A part that also holds unprefixed elements is refused: restoring the prefix would change bytes nobody edited.
 */
function patchPlain(xml: string, part: string, patch: (plain: string) => string): string {
  const prefix = mainPrefix(xml);
  if (!prefix) return patch(xml);
  const plain = withoutPrefix(xml, prefix);
  if (withPrefix(plain, prefix) !== xml) throw new Error(t('xlsx_writer_prefix', [part]));
  return withPrefix(patch(plain), prefix);
}

export async function patchWorkbook(source: Uint8Array, edits: CellEdit[]): Promise<PatchResult> {
  const zip = await openPackage(source);
  const sheets = await listSheets(zip);
  const bySheet = new Map<string, CellEdit[]>();
  for (const e of edits) {
    if (!sheets.some(s => s.name === e.sheet)) throw new Error(t('xlsx_writer_1', [e.sheet]));
    const list = bySheet.get(e.sheet);
    if (list) list.push(e); else bySheet.set(e.sheet, [e]);
  }
  let anyFormula = false;
  for (const [name, list] of bySheet) {
    const part = sheets.find(s => s.name === name)!.part;
    const xml = await readPart(zip, part);
    if (xml === undefined) throw new Error(t('xlsx_writer_2', [part]));
    let touchedFormula = false;
    const patched = patchPlain(xml, part, plain => {
      const result = patchSheetXml(plain, list);
      touchedFormula = result.touchedFormula;
      return result.xml;
    });
    anyFormula ||= touchedFormula;
    // Encode before JSZip chunks strings, which can split a UTF-16 surrogate pair.
    zip.file(part, new TextEncoder().encode(patched));
  }
  let droppedCalcChain = false;
  if (bySheet.size) {
    const wb = await readPart(zip, 'xl/workbook.xml');
    if (wb) zip.file('xl/workbook.xml', new TextEncoder().encode(patchPlain(wb, 'xl/workbook.xml', requestRecalculation)));
    if (anyFormula && zip.file('xl/calcChain.xml')) { await dropCalcChain(zip); droppedCalcChain = true; }
  }
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return { bytes, changedSheets: [...bySheet.keys()], droppedCalcChain };
}
