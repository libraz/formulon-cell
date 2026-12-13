import type { TableOverlay } from './format-as-table.js';

/** True when (row, col) sits on the header row of `t`. */
/** True when (row, col) is a header cell that shows its filter button. */
export function showsHeaderFilterButton(t: TableOverlay, row: number, col: number): boolean {
  return t.filterButton !== false && isHeaderRow(t, row, col);
}

export function isHeaderRow(t: TableOverlay, row: number, col: number): boolean {
  if (!t.showHeader) return false;
  if (row !== t.range.r0) return false;
  return col >= t.range.c0 && col <= t.range.c1;
}

/** True when (row, col) is the total row of `t`. */
export function isTotalRow(t: TableOverlay, row: number, col: number): boolean {
  if (!t.showTotal) return false;
  if (row !== t.range.r1) return false;
  return col >= t.range.c0 && col <= t.range.c1;
}

/** True when (row, col) is on the emphasized first data column. */
export function isFirstCol(t: TableOverlay, row: number, col: number): boolean {
  if (!t.firstCol) return false;
  if (col !== t.range.c0) return false;
  if (row < t.range.r0 || row > t.range.r1) return false;
  return true;
}

/** True when (row, col) is on the emphasized last data column. */
export function isLastCol(t: TableOverlay, row: number, col: number): boolean {
  if (!t.lastCol) return false;
  if (col !== t.range.c1) return false;
  if (row < t.range.r0 || row > t.range.r1) return false;
  return true;
}

/** Rows or columns in the first and second stripe band; each defaults to 1. */
export interface StripeBands {
  first?: number;
  second?: number;
}

/** True when offset `n` falls in a first stripe band. */
const inFirstBand = (n: number, { first = 1, second = 1 }: StripeBands): boolean => {
  const a = Math.max(1, first);
  return n % (a + Math.max(1, second)) < a;
};

/** True when the row should paint with the alternate zebra fill. Header
 *  and total rows are excluded. */
export function isBandedRow(
  t: TableOverlay,
  row: number,
  col: number,
  bands: StripeBands = {},
): boolean {
  if (!t.banded) return false;
  if (col < t.range.c0 || col > t.range.c1) return false;
  if (isHeaderRow(t, row, col)) return false;
  if (isTotalRow(t, row, col)) return false;
  if (row < t.range.r0 || row > t.range.r1) return false;
  // The first data row takes the first stripe, as the built-in styles define it.
  const dataStart = t.showHeader ? t.range.r0 + 1 : t.range.r0;
  return inFirstBand(row - dataStart, bands);
}

/** True when the column should paint with the alternate stripe fill. Header
 *  and total rows are excluded. */
export function isBandedCol(
  t: TableOverlay,
  row: number,
  col: number,
  bands: StripeBands = {},
): boolean {
  if (!t.colStripes) return false;
  if (col < t.range.c0 || col > t.range.c1) return false;
  if (row < t.range.r0 || row > t.range.r1) return false;
  if (isHeaderRow(t, row, col) || isTotalRow(t, row, col)) return false;
  return inFirstBand(col - t.range.c0, bands);
}

/** Find the table overlay (if any) that contains a given cell. Tables
 *  are tested in registration order; the first hit wins. */
export function tableForCell(
  tables: readonly TableOverlay[],
  sheet: number,
  row: number,
  col: number,
): TableOverlay | null {
  for (const t of tables) {
    if (t.range.sheet !== sheet) continue;
    if (row < t.range.r0 || row > t.range.r1) continue;
    if (col < t.range.c0 || col > t.range.c1) continue;
    return t;
  }
  return null;
}
