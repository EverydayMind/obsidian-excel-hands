import { colToLetters, type RangeRef } from './xlsx/address';
import { getCell, type SheetData } from './xlsx/model';

/**
 * A column whose texts repeat (person, department, month) and the first numeric column of a table that was read.
 * A reader that sees every row tends to add the groups up in its head, and gets them wrong.
 */
export function groupColumns(sheet: SheetData, range: RangeRef): { group: string; value: string } | undefined {
  let group: { col: number; repeats: number } | undefined, value: number | undefined;
  for (let col = range.start.col; col <= range.end.col; col++) {
    const texts = new Map<string, number>();
    let numbers = 0, filled = 0;
    for (let row = range.start.row; row <= range.end.row; row++) {
      const content = getCell(sheet, row, col)?.value;
      if (typeof content === 'number') { numbers++; filled++; }
      else if (typeof content === 'string' && content.trim()) { texts.set(content.trim(), (texts.get(content.trim()) ?? 0) + 1); filled++; }
    }
    if (filled < 5) continue;
    if (numbers > filled / 2) { value ??= col; continue; }
    const repeats = [...texts.values()].reduce((sum, count) => sum + count - 1, 0);
    // Half of the rows share their text with another row: a grouping column, not a note that happens to occur twice.
    if (repeats >= filled / 2 && repeats > (group?.repeats ?? 0) && texts.size > 1) group = { col, repeats };
  }
  return group && value !== undefined ? { group: colToLetters(group.col), value: colToLetters(value) } : undefined;
}
