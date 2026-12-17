import { MAX_COLS, MAX_ROWS, colToLetters } from './xlsx/address';
import { displayText, getCell, sheetDataExtent, type Cell, type SheetData } from './xlsx/model';

const normal = (s: string) => s.trim().normalize('NFC').toLowerCase();
// Cut to n characters with an ellipsis, never splitting a surrogate pair.
const cut = (s: string, n: number) => {
  if (s.length <= n) return s;
  const end = /[\uD800-\uDBFF]/.test(s[n - 2]) ? n - 2 : n - 1;
  return s.slice(0, end) + '\u2026';
};
// Row reads cover at most this many columns, so the read stays within the read result size.
export const FIND_READ_COLUMNS = 64;
const validRow = (row: number) => Number.isInteger(row) && row >= 1 && row <= MAX_ROWS;
const validCol = (col: number) => Number.isInteger(col) && col >= 1 && col <= MAX_COLS;

export function findCells(sheets: SheetData[], path: string, query: string, match: 'exact' | 'contains', columns: string[] | undefined, limit: number, checkAbort: () => void) {
  const wanted = columns?.length ? new Set(columns.map(c => c.toUpperCase())) : undefined;
  const needle = normal(query);
  let scannedCells = 0, uncalculated = 0, total = 0, containsTotal = 0, visited = 0;
  const matches: Array<{ sheet: string; cell: string; row: number; column: string; text: string; textTruncated?: true; label?: string; read?: { path: string; sheet: string; range: string; header: false } }> = [];
  const rowsBySheet = new Map<string, { sheet: string; row: number; labels: Record<string, string>; truncated?: true }>();
  for (const sheet of sheets) {
    checkAbort();
    const extent = sheetDataExtent(sheet);
    if (!extent) continue;
    for (const [row, cells] of [...sheet.rows].filter(([r]) => validRow(r)).sort((a, b) => a[0] - b[0])) {
      for (const [col, cell] of [...cells].filter(([c]) => validCol(c)).sort((a, b) => a[0] - b[0])) {
        if (++visited % 10000 === 0) checkAbort();
        if (wanted && !wanted.has(colToLetters(col))) continue;
        if (cell.formula !== undefined && cell.value === null) { uncalculated++; continue; }
        const text = displayText(cell);
        if (!text.trim()) continue;
        scannedCells++;
        const candidates = [normal(text), ...(typeof cell.value === 'number' ? [normal(String(cell.value))] : [])];
        const contains = candidates.some(c => c.includes(needle));
        if (contains) containsTotal++;
        if (!(match === 'contains' ? contains : candidates.some(c => c === needle))) continue;
        total++;
        if (matches.length >= limit) continue;
        const column = colToLetters(col), label = displayText(getCell(sheet, extent.start.row, col));
        // Keep the matched column inside the row read when the data extent is wider than the read cell limit.
        let left = extent.start.col, right = Math.min(extent.end.col, left + FIND_READ_COLUMNS - 1);
        if (col > right) { right = col; left = col - FIND_READ_COLUMNS + 1; }
        matches.push({ sheet: sheet.name, cell: `${column}${row}`, row, column, text: cut(text, 200), ...(text.length > 200 ? { textTruncated: true as const } : {}),
          ...(row !== extent.start.row && label.trim() ? { label: cut(label, 60) } : {}),
          ...(sheet.name.length <= 64 && path.length <= 1024 ? { read: { path, sheet: sheet.name, range: `${colToLetters(left)}${row}:${colToLetters(right)}${row}`, header: false as const } } : {}) });
        if (!rowsBySheet.has(sheet.name)) {
          const labels: Record<string, string> = {}; let truncated = false;
          for (const [c, value] of [...(sheet.rows.get(extent.start.row) ?? new Map<number, Cell>())].filter(([c]) => validCol(c)).sort((a, b) => a[0] - b[0])) {
            if (c < extent.start.col || c > extent.end.col) continue;
            const s = displayText(value); if (!s.trim()) continue;
            if (Object.keys(labels).length >= 64) { truncated = true; continue; }
            labels[colToLetters(c)] = cut(s, 60); if (s.length > 60) truncated = true;
          }
          rowsBySheet.set(sheet.name, { sheet: sheet.name, row: extent.start.row, labels, ...(truncated ? { truncated: true as const } : {}) });
        }
      }
    }
  }
  return { path, query, match, sheetCount: sheets.length, sheets: sheets.slice(0, 64).map(s => s.name), ...(sheets.length > 64 ? { sheetsTruncated: true as const } : {}), ...(columns?.length ? { columns } : {}), scannedCells, uncalculated, total, shown: matches.length, truncated: total > matches.length, ...(match === 'exact' && total === 0 ? { containsTotal } : {}), matches, firstRows: [...rowsBySheet.values()] };
}
