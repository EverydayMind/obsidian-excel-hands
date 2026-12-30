import DecimalJs from 'decimal.js';

/** Amounts are added, compared and rounded in decimal digits. In binary 0.1 + 0.2 is not 0.3, and 1.005 rounds down. */
const Decimal = DecimalJs.clone({ precision: 40, rounding: DecimalJs.ROUND_HALF_UP });
/** A sum keeps every digit of any numbers: 1 + 1e100 - 1e100 is 1. */
const Sum = DecimalJs.clone({ precision: 700 });

function total(values: readonly number[]) {
  let sum = 0;
  for (const value of values) {
    sum += value;
    // Whole numbers add up by themselves while they are safe; that is most of a large sheet.
    if (!Number.isSafeInteger(value) || !Number.isSafeInteger(sum)) return values.reduce((a, b) => a.plus(b), new Sum(0));
  }
  return new Decimal(sum);
}

/**
 * A number without the trace of a formula or a division, which starts at the sixteenth digit. A whole number keeps all of
 * its digits, and an amount over a trillion the decimals that it can hold.
 */
export const tidy = (value: number): number => {
  const size = Math.abs(value);
  return Number.isSafeInteger(value) || !Number.isFinite(value) || size >= 1e14 ? value : Number(value.toPrecision(size < 1e12 ? 15 : 16));
};
export const sumOf = (values: readonly number[]): number => tidy(total(values).toNumber());
export const meanOf = (values: readonly number[]): number => tidy(new Decimal(total(values)).div(values.length).toNumber());
export const divided = (value: number, by: number): number => tidy(new Decimal(value).div(by).toNumber());
export const multiplied = (value: number, by: number): number => tidy(new Decimal(value).times(by).toNumber());
export const minus = (a: number, b: number): number => tidy(new Decimal(a).minus(b).toNumber());
/** Half away from zero, as Excel shows it. `scale` multiplies first: 100 for a percentage, 0.001 for thousands. */
export const fixed = (value: number, decimals: number, scale = 1): string => new Decimal(tidy(value)).times(scale).toFixed(decimals);
