import { MAX_COLS, type CellRef, type RangeRef, parseCell } from './address';
import { attr, unsignedInt, xmlTrue } from './xml';

export const COL_W = 104;
export const ROW_H = 24;
export const MAX_STYLED_BLANKS = 200_000;

export interface ColumnDefinition {
  min: number;
  max: number;
  width?: number;
  hidden: boolean;
  style?: number;
  customWidth: boolean;
}

export interface SheetLayout {
  defaultColWidth?: number;
  defaultRowHeight?: number;
  zeroHeight: boolean;
  columns: ColumnDefinition[];
  /** Hidden rows, or explicitly visible rows when zeroHeight is enabled. */
  rowExceptions: number[];
  rowStyles: Map<number, number>;
  styledBlanks: Map<number, Map<number, number>>;
  /** Existing empty cells without s, stored in runs where inheritance would give a number format. */
  unstyledBlanks: Map<number, Array<{ min: number; max: number }>>;
  styledBlankCount: number;
  maxStyledRow: number;
  maxStyledCol: number;
  merges: MergeIndex;
}

function dimension(value: string | undefined): number | undefined {
  const number = Number(value);
  return value?.trim() && Number.isFinite(number) && number >= 0 ? number : undefined;
}

export function readColumns(beforeData: string, afterData = ''): ColumnDefinition[] {
  const pattern = /<cols\b[^>]*>([\s\S]*?)<\/cols>/;
  const cols = (pattern.exec(beforeData) ?? pattern.exec(afterData))?.[1] ?? '';
  const columns: ColumnDefinition[] = [];
  for (const [tag] of cols.matchAll(/<col\b[^>]*>/g)) {
    const min = unsignedInt(attr(tag, 'min')), max = unsignedInt(attr(tag, 'max'));
    if (!min || max === undefined || max < min || max > MAX_COLS) continue;
    const width = dimension(attr(tag, 'width'));
    columns.push({ min, max, width, hidden: width === 0 || xmlTrue(attr(tag, 'hidden')),
      style: unsignedInt(attr(tag, 'style')), customWidth: xmlTrue(attr(tag, 'customWidth')) });
  }
  return columns;
}

export function columnStyle(columns: readonly ColumnDefinition[] | undefined, col: number): number | undefined {
  if (!columns) return undefined;
  for (let i = columns.length - 1; i >= 0; i--) {
    const range = columns[i];
    if (col >= range.min && col <= range.max) return range.style;
  }
  return undefined;
}

export function rowStyle(attrs: string): number | undefined {
  return xmlTrue(attr(attrs, 'customFormat')) ? unsignedInt(attr(attrs, 's')) : undefined;
}

export function readMerges(beforeData: string, afterData = ''): MergeIndex {
  const ranges: RangeRef[] = [];
  const pattern = /<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/;
  const list = (pattern.exec(beforeData) ?? pattern.exec(afterData))?.[1] ?? '';
  for (const [tag] of list.matchAll(/<mergeCell\b[^>]*>/g)) {
    const parts = attr(tag, 'ref')?.split(':');
    if (parts?.length !== 2) continue;
    let start, end;
    try { start = parseCell(parts[0]); end = parseCell(parts[1]); } catch { continue; }
    if (start.row > end.row || start.col > end.col || (start.row === end.row && start.col === end.col)) continue;
    ranges.push({ start, end });
  }
  return new MergeIndex(ranges);
}

export function readSheetLayout(beforeData: string, afterData: string): SheetLayout {
  const pattern = /<sheetFormatPr\b[^>]*>/;
  const format = (pattern.exec(beforeData) ?? pattern.exec(afterData))?.[0] ?? '';
  return {
    defaultColWidth: dimension(attr(format, 'defaultColWidth')), defaultRowHeight: dimension(attr(format, 'defaultRowHeight')),
    zeroHeight: xmlTrue(attr(format, 'zeroHeight')), columns: readColumns(beforeData, afterData),
    rowExceptions: [], rowStyles: new Map(), styledBlanks: new Map(), unstyledBlanks: new Map(),
    styledBlankCount: 0, maxStyledRow: 0, maxStyledCol: 0,
    merges: readMerges(beforeData, afterData),
  };
}

export function addUnstyledBlank(layout: SheetLayout, row: number, col: number): void {
  let spans = layout.unstyledBlanks.get(row);
  if (!spans) { spans = []; layout.unstyledBlanks.set(row, spans); }
  const last = spans.at(-1);
  if (last && col >= last.min && col <= last.max + 1) last.max = Math.max(last.max, col);
  else spans.push({ min: col, max: col });
}

/** True for a <c> the file holds without s: it shows xf 0, not the style of its row or column. */
export function isUnstyledBlank(layout: SheetLayout | undefined, row: number, col: number): boolean {
  return layout?.unstyledBlanks.get(row)?.some(span => span.min <= col && col <= span.max) ?? false;
}

export function addStyledBlank(layout: SheetLayout, row: number, col: number, style: number): void {
  let cells = layout.styledBlanks.get(row);
  if (!cells?.has(col)) {
    if (layout.styledBlankCount >= MAX_STYLED_BLANKS) return;
    layout.styledBlankCount++;
  }
  if (!cells) { cells = new Map(); layout.styledBlanks.set(row, cells); }
  cells.set(col, style);
  layout.maxStyledRow = Math.max(layout.maxStyledRow, row);
  layout.maxStyledCol = Math.max(layout.maxStyledCol, col);
}

function firstTrue(length: number, predicate: (index: number) => boolean): number {
  let low = 0, high = length;
  while (low < high) {
    const mid = (low + high) >>> 1;
    if (predicate(mid)) high = mid;
    else low = mid + 1;
  }
  return low;
}

function overlaps(a: RangeRef, b: RangeRef): boolean {
  return a.start.row <= b.end.row && b.start.row <= a.end.row && a.start.col <= b.end.col && b.start.col <= a.end.col;
}

export class MergeIndex {
  readonly ranges: readonly RangeRef[];
  private readonly rows = new Map<number, RangeRef[]>();
  private readonly tall: RangeRef[] = [];
  readonly maxRow: number;
  readonly maxCol: number;

  constructor(ranges: readonly RangeRef[] = []) {
    const accepted: RangeRef[] = [];
    let maxRow = 0, maxCol = 0;
    for (const range of ranges) {
      const { start, end } = range;
      if (end.row - start.row >= 1000) {
        if (accepted.some(other => overlaps(range, other))) continue;
        this.tall.push(range);
      } else {
        if (this.tall.some(other => overlaps(range, other))) continue;
        const inserts: Array<[RangeRef[], number]> = [];
        let conflict = false;
        for (let row = start.row; row <= end.row; row++) {
          const entries = this.rows.get(row);
          if (!entries) continue;
          const index = firstTrue(entries.length, i => entries[i].end.col >= start.col);
          if (entries[index]?.start.col <= end.col) { conflict = true; break; }
          inserts.push([entries, index]);
        }
        if (conflict) continue;
        for (const [entries, index] of inserts) entries.splice(index, 0, range);
        for (let row = start.row; row <= end.row; row++) {
          if (!this.rows.has(row)) this.rows.set(row, [range]);
        }
      }
      accepted.push(range);
      maxRow = Math.max(maxRow, end.row);
      maxCol = Math.max(maxCol, end.col);
    }
    this.ranges = accepted;
    this.maxRow = maxRow;
    this.maxCol = maxCol;
  }

  mergeAt(row: number, col: number): RangeRef | undefined {
    const entries = this.rows.get(row);
    if (entries) {
      const index = firstTrue(entries.length, i => entries[i].end.col >= col);
      if (entries[index]?.start.col <= col) return entries[index];
    }
    return this.tall.find(({ start, end }) => start.row <= row && row <= end.row && start.col <= col && col <= end.col);
  }

  isCovered(row: number, col: number): boolean {
    const merge = this.mergeAt(row, col);
    return !!merge && (merge.start.row !== row || merge.start.col !== col);
  }
}

export interface GridCell extends CellRef { rowSpan?: number; colSpan?: number }

export class GridLayout {
  readonly visibleCols: number[] = [];
  private readonly prefix: Float64Array;
  private readonly exceptions: number[];
  private readonly zeroHeight: boolean;
  readonly merges: MergeIndex;
  readonly visibleRowCount: number;

  constructor(layout: SheetLayout | undefined, readonly rowCount: number, readonly colCount: number) {
    this.merges = layout?.merges ?? new MergeIndex();
    this.zeroHeight = layout?.zeroHeight ?? false;
    this.exceptions = [...new Set(layout?.rowExceptions.filter(row => row >= 1 && row <= rowCount))].sort((a, b) => a - b);
    this.visibleRowCount = this.countRowsThrough(rowCount);
    this.prefix = new Float64Array(colCount + 1);
    const defaultWidth = layout?.defaultColWidth;
    const base = defaultWidth === undefined ? COL_W : screenWidth(defaultWidth);
    this.prefix.fill(base, 1);
    for (const col of layout?.columns ?? []) {
      this.prefix.fill(col.hidden ? 0 : col.width === undefined ? base : screenWidth(col.width), col.min, Math.min(col.max, colCount) + 1);
    }
    for (let col = 1; col <= colCount; col++) {
      if (this.prefix[col] > 0) this.visibleCols.push(col);
      this.prefix[col] += this.prefix[col - 1];
    }
  }

  get width(): number { return this.prefix[this.colCount]; }
  colX(col: number): number { return this.prefix[col - 1]; }
  colWidth(col: number): number { return this.prefix[col] - this.prefix[col - 1]; }
  colAtX(x: number): number | undefined {
    if (!(x >= 0 && x < this.width)) return undefined;
    return firstTrue(this.colCount, i => this.prefix[i + 1] > x) + 1;
  }

  countRowsThrough(row: number): number {
    const bounded = Math.min(this.rowCount, Math.max(0, row));
    const exceptions = firstTrue(this.exceptions.length, i => this.exceptions[i] > bounded);
    return this.zeroHeight ? exceptions : bounded - exceptions;
  }

  rowAt(index: number): number | undefined {
    if (index < 0 || index >= this.visibleRowCount) return undefined;
    if (this.zeroHeight) return this.exceptions[index];
    const skipped = firstTrue(this.exceptions.length, i => this.exceptions[i] - i - 1 > index);
    return index + skipped + 1;
  }

  rowIndex(row: number): number | undefined {
    const before = this.countRowsThrough(row - 1);
    return this.countRowsThrough(row) > before ? before : undefined;
  }

  anchorAt(row: number, col: number): CellRef {
    return this.merges.mergeAt(row, col)?.start ?? { row, col };
  }

  /** Window indices are zero-based with an exclusive end. */
  windowCell(row: number, col: number, top: number, end: number): GridCell | undefined {
    const merge = this.merges.mergeAt(row, col);
    if (!merge) return { row, col };
    const firstRow = Math.max(top, this.countRowsThrough(merge.start.row - 1));
    if (row !== this.rowAt(firstRow)) return undefined;
    const left = this.colX(merge.start.col);
    if (col !== this.colAtX(left)) return undefined;
    const firstCol = firstTrue(this.visibleCols.length, i => this.visibleCols[i] >= merge.start.col);
    const lastCol = firstTrue(this.visibleCols.length, i => this.visibleCols[i] > merge.end.col);
    return { ...merge.start, rowSpan: Math.min(end, this.countRowsThrough(merge.end.row)) - firstRow, colSpan: lastCol - firstCol };
  }

  step(from: CellRef, dr: number, dc: number, extend = false): CellRef {
    const merge = extend ? undefined : this.merges.mergeAt(from.row, from.col);
    const start = merge?.start ?? from, end = merge?.end ?? from;
    if (!dr && !dc) return start;
    const row = dr > 0 ? this.rowAt(this.countRowsThrough(end.row))
      : dr < 0 ? this.rowAt(this.countRowsThrough(start.row - 1) - 1)
      : extend ? from.row : this.rowAt(this.countRowsThrough(start.row - 1));
    const index = dc > 0 ? firstTrue(this.visibleCols.length, i => this.visibleCols[i] > end.col)
      : firstTrue(this.visibleCols.length, i => this.visibleCols[i] >= start.col) - (dc < 0 ? 1 : 0);
    const col = !dc && extend ? from.col : this.visibleCols[index];
    if (row === undefined || col === undefined) return start;
    return extend ? { row, col } : this.anchorAt(row, col);
  }
}

function screenWidth(width: number): number {
  const pixels = Math.trunc(((256 * width + Math.trunc(128 / 7)) / 256) * 7);
  const scaled = pixels * (COL_W / 64);
  return Number.isFinite(scaled) ? Math.max(24, scaled) : COL_W;
}
