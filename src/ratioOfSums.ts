import { lettersToCol } from './xlsx/address';
import { getCell, type SheetData } from './xlsx/model';
import { sumOf } from './exact';

type Pattern = { numerator: number; denominator: number; scale: number; digits?: number };

function pattern(formula: string, row: number): Pattern | undefined {
  let text = formula.trim().replace(/^=/, '').replace(/\s+/g, '');
  const outer = /^(IFERROR|ROUND)\((.*),([^,()]*)\)$/i.exec(text);
  let digits: number | undefined;
  if (outer) {
    text = outer[2];
    if (outer[1].toUpperCase() === 'ROUND') {
      if (!/^-?\d+$/.test(outer[3])) return undefined;
      digits = Number(outer[3]);
      if (Math.abs(digits) > 15) return undefined;
    }
  }
  const match = /^\$?([A-Z]{1,3})(\d+)\/\$?([A-Z]{1,3})(\d+)(\*100)?$/i.exec(text);
  if (!match || Number(match[2]) !== row || Number(match[4]) !== row) return undefined;
  return { numerator: lettersToCol(match[1]), denominator: lettersToCol(match[3]), scale: match[5] ? 100 : 1, digits };
}

export function detectRatio(sheet: SheetData, valueColumn: number, rows: Array<{ row: number; group: string }>) {
  let found: Pattern | undefined;
  for (const { row } of rows) {
    const formula = getCell(sheet, row, valueColumn)?.formula;
    if (formula === undefined) return undefined;
    if (formula?.trim()) {
      const next = pattern(formula, row);
      if (!next || (found && (next.numerator !== found.numerator || next.denominator !== found.denominator || next.scale !== found.scale))) return undefined;
      found = next;
    }
  }
  if (!found) return undefined;
  const parts = new Map<string, { numerators: number[]; denominators: number[] }>();
  for (const { row, group } of rows) {
    const numerator = getCell(sheet, row, found.numerator)?.value, denominator = getCell(sheet, row, found.denominator)?.value;
    const value = getCell(sheet, row, valueColumn)?.value;
    if (typeof numerator !== 'number' || !Number.isFinite(numerator) || typeof denominator !== 'number' || !Number.isFinite(denominator) || denominator === 0 || typeof value !== 'number' || !Number.isFinite(value)) return undefined;
    const expected = numerator / denominator * found.scale;
    const formula = getCell(sheet, row, valueColumn)?.formula;
    const digits = formula?.trim() ? pattern(formula, row)?.digits : found.digits;
    const tolerance = digits === undefined ? 1e-6 * Math.max(Math.abs(expected), 1e-12) : 0.5 * 10 ** -digits + 1e-12;
    if (!Number.isFinite(expected) || Math.abs(value - expected) > tolerance) return undefined;
    const part = parts.get(group) ?? { numerators: [], denominators: [] };
    part.numerators.push(numerator); part.denominators.push(denominator); parts.set(group, part);
  }
  const totals = new Map([...parts].map(([group, part]) => [group, { numerator: sumOf(part.numerators), denominator: sumOf(part.denominators) }] as const));
  if ([...totals.values()].some(total => !total.denominator)) return undefined;
  return { ...found, totals };
}
