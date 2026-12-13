import { addrKey, MAX_COL, parseAddrKey } from '../engine/address.js';
import { allowedEditRangeAreas, inheritsUnlocked } from '../engine/protection-sync.js';
import { sheetHasCells } from '../engine/sheet-kind.js';
import type { Addr, Range } from '../engine/types.js';
import { rangeArea, rangeContainsAddr, rangeContainsRange } from '../store/selection-geometry.js';
import type {
  AllowedEditRange,
  SheetProtectionPermissions,
  SpreadsheetStore,
  State,
} from '../store/store.js';
import type { InteractionOperation } from './interaction-policy.js';
import { hasPasswordFields } from './protection-passwords.js';

export const MAX_MATERIALIZED_LOCK_CELLS = 100_000;

/** Whether `sheet` is currently flagged protected on the workbook. Mirrors
 *  the protection slice as a pure helper so call sites don't reach into the
 *  Map shape directly. */
export function isSheetProtected(state: State, sheet: number): boolean {
  return state.protection.protectedSheets.has(sheet);
}

/** Whether any sheet of the workbook is protected. */
export const anySheetProtected = (state: State): boolean =>
  state.protection.protectedSheets.size > 0;

/** Whether `sheet` lets an operation through: always when it is not
 *  protected, and on a protected sheet only when the Protect Sheet option
 *  `permission` is on (Excel: formatting, width/height and row insertion
 *  are each blocked unless their option is set). Every protection gate on a
 *  sheet-level operation goes through here. */
export function sheetPermits(
  state: State,
  sheet: number,
  permission?: keyof SheetProtectionPermissions,
): boolean {
  if (!isSheetProtected(state, sheet)) return true;
  return permission !== undefined && protectedSheetPermissions(state, sheet)?.[permission] === true;
}

/** Spreadsheet-parity gate for sheet-level operations: rejected (no-op +
 *  warning) on a protected sheet unless `permission` is allowed there. */
export function blockedByProtection(
  store: SpreadsheetStore,
  sheet: number,
  op: string,
  permission?: keyof SheetProtectionPermissions,
): boolean {
  if (sheetPermits(store.getState(), sheet, permission)) return false;
  // eslint-disable-next-line no-console
  console.warn(`formulon-cell: ${op} blocked — sheet ${sheet} is protected`);
  return true;
}

export const rangeOverlaps = (left: Range, right: Range): boolean =>
  left.sheet === right.sheet &&
  left.r0 <= right.r1 &&
  left.r1 >= right.r0 &&
  left.c0 <= right.c1 &&
  left.c1 >= right.c0;

export function protectedSheetPermissions(
  state: State,
  sheet: number,
): SheetProtectionPermissions | undefined {
  const permissions = state.protection.protectedSheets.get(sheet)?.permissions;
  return permissions ? { ...permissions } : undefined;
}

export function isWorkbookStructureProtected(state: State): boolean {
  return !!state.protection.workbookStructure;
}

/** Whether workbook-structure protection lets `operation` through: the sheet
 *  operations (insert, delete, rename, move, hide, unhide, tab color) are
 *  governed by it rather than by sheet protection. */
export const workbookStructurePermits = (state: State, operation: InteractionOperation): boolean =>
  operation !== 'sheet' || !isWorkbookStructureProtected(state);

export function allowedEditRangesForSheet(state: State, sheet: number): AllowedEditRange[] {
  return state.protection.allowedEditRanges.filter((entry) => entry.range.sheet === sheet);
}

/** Whether an allowed edit range admits edits now: it has no password, or
 *  its password was entered this session. */
export const isAllowedEditRangeOpen = (state: State, entry: AllowedEditRange): boolean =>
  !hasPasswordFields(entry) || !!state.protection.unlockedAllowedRanges?.has(entry.id);

export function isAddrInAllowedEditRange(state: State, addr: Addr): boolean {
  return state.protection.allowedEditRanges.some(
    (entry) =>
      isAllowedEditRangeOpen(state, entry) &&
      allowedEditRangeAreas(entry).some((area) => rangeContainsAddr(area, addr)),
  );
}

/** Whether `range` lies inside one area of an allowed edit range. */
export function isRangeInAllowedEditRange(state: State, range: Range): boolean {
  return state.protection.allowedEditRanges.some(
    (entry) =>
      isAllowedEditRangeOpen(state, entry) &&
      allowedEditRangeAreas(entry).some((area) => rangeContainsRange(area, range)),
  );
}

/** Whether the cell at `addr` is locked. desktop default is locked, so a
 *  missing format entry (or `locked === undefined`) returns `true`. Only
 *  an explicit `locked: false` opts the cell out. */
export function isCellLocked(state: State, addr: Addr): boolean {
  const own = state.format.formats.get(addrKey(addr))?.locked;
  if (own !== undefined) return own;
  return axisLocked(state, addr.sheet, addr.row, addr.col);
}

/** The lock a cell with no Locked flag of its own inherits: its row style's, else its column
 *  style's, else locked. */
const axisLocked = (state: State, sheet: number, row: number, col: number): boolean =>
  !inheritsUnlocked(state.protection.axisLocks?.get(sheet) ?? null, row, col);

/** Whether column styles leave every column of `first..last` unlocked. */
const columnsUnlocked = (state: State, sheet: number, first: number, last: number): boolean => {
  const spans = [...(state.protection.axisLocks?.get(sheet)?.cols ?? [])].sort(
    (a, b) => a.first - b.first,
  );
  let next = first;
  for (const span of spans) {
    if (span.last < next) continue;
    if (span.first > next || span.locked) return false;
    next = span.last + 1;
    if (next > last) return true;
  }
  return next > last;
};

/** Combined gate. A cell is writable when EITHER the sheet is unprotected
 *  OR the cell is explicitly unlocked. Used by the command layer at write
 *  time so locked + protected → no-op rather than throw. */
export function isCellWritable(state: State, addr: Addr): boolean {
  if (!sheetHasCells(state, addr.sheet)) return false;
  if (!isSheetProtected(state, addr.sheet)) return true;
  if (isAddrInAllowedEditRange(state, addr)) return true;
  return !isCellLocked(state, addr);
}

/** Whether a format write may touch the cell: a writable cell, or any cell
 *  of a protected sheet that allows formatting cells. */
export function isCellFormattable(state: State, addr: Addr): boolean {
  if (!sheetHasCells(state, addr.sheet)) return false;
  return sheetPermits(state, addr.sheet, 'formatCells') || isCellWritable(state, addr);
}

/** Whether column styles leave unlocked every column of a row other than `own`. */
const gapsUnlocked = (state: State, sheet: number, own: readonly number[]): boolean => {
  let next = 0;
  for (const col of [...own].sort((a, b) => a - b)) {
    if (col > next && !columnsUnlocked(state, sheet, next, col - 1)) return false;
    next = Math.max(next, col + 1);
  }
  return next > MAX_COL || columnsUnlocked(state, sheet, next, MAX_COL);
};

/** Whether every cell of rows (or columns) `start..start+count-1` is unlocked, by the Locked flag
 *  each cell takes: its own, else its row style's, else its column style's. Read from the styles
 *  and the stored cells rather than cell by cell. */
export function isBandUnlocked(
  state: State,
  sheet: number,
  axis: 'row' | 'col',
  start: number,
  count: number,
): boolean {
  const end = start + count - 1;
  const axes = state.protection.axisLocks?.get(sheet);
  const inBand = (row: number, col: number): boolean =>
    axis === 'row' ? row >= start && row <= end : col >= start && col <= end;
  // Columns of each banded row holding a format of their own.
  const ownCols = new Map<number, number[]>();
  for (const [key, fmt] of state.format.formats) {
    const addr = parseAddrKey(key);
    if (!addr || addr.sheet !== sheet || !inBand(addr.row, addr.col)) continue;
    if (fmt.locked === true) return false;
    if (fmt.locked === undefined && axisLocked(state, sheet, addr.row, addr.col)) return false;
    if (axis !== 'row') continue;
    const cols = ownCols.get(addr.row);
    if (cols) cols.push(addr.col);
    else ownCols.set(addr.row, [addr.col]);
  }
  if (axis === 'row') {
    // A cell with no format takes its row style, or without one its column style.
    for (let row = start; row <= end; row += 1) {
      const rowLock = axes?.rows.get(row);
      if (rowLock === true) return false;
      if (rowLock === undefined && !gapsUnlocked(state, sheet, ownCols.get(row) ?? []))
        return false;
    }
    return true;
  }
  // A row style overrides the column's for every cell of that row.
  for (const rowLock of axes?.rows.values() ?? []) if (rowLock) return false;
  return columnsUnlocked(state, sheet, start, end);
}

/** Whether every cell of `range` is writable: always off a protected sheet. A range too large to
 *  read cell by cell is taken as writable and left to the write itself. */
export function rangeCellsWritable(state: State, range: Range): boolean {
  if (!isSheetProtected(state, range.sheet)) return true;
  if (rangeArea(range) > MAX_MATERIALIZED_LOCK_CELLS) return true;
  for (let row = range.r0; row <= range.r1; row += 1) {
    for (let col = range.c0; col <= range.c1; col += 1) {
      if (!isCellWritable(state, { sheet: range.sheet, row, col })) return false;
    }
  }
  return true;
}

/** Soft warn-and-return helper used by writeInput / writeCoerced wrappers.
 *  Centralizes the console message so the test suite can stub `console.warn`
 *  in one place. */
export function warnProtected(addr: Addr): void {
  // eslint-disable-next-line no-console
  console.warn(
    `formulon-cell: cell at sheet=${addr.sheet} row=${addr.row} col=${addr.col} is locked on a protected sheet; write skipped`,
  );
}

/** Determine whether the protection gate would let a write through anywhere
 *  in `range`. Returns `range` unchanged when the sheet is unprotected, or
 *  when at least one cell inside is explicitly unlocked. Returns `null`
 *  when every cell in the range is gated (sheet protected + no unlock
 *  flag) — format mutators short-circuit on `null` and emit a single
 *  console warning rather than enumerating cells.
 *
 *  Note: when the returned value is non-null, individual locked cells
 *  inside the range are still gated by the lower-level
 *  `gateProtectionAddr` check applied per-cell by the mutator. */
export function gateProtection(state: State, range: Range): Range | null {
  if (!isSheetProtected(state, range.sheet)) return range;
  for (const [key, fmt] of state.format.formats) {
    if (fmt.locked !== false) continue;
    const addr = parseAddrKey(key);
    if (
      addr &&
      addr.sheet === range.sheet &&
      addr.row >= range.r0 &&
      addr.row <= range.r1 &&
      addr.col >= range.c0 &&
      addr.col <= range.c1
    ) {
      return range;
    }
  }
  return state.protection.allowedEditRanges.some(
    (entry) =>
      isAllowedEditRangeOpen(state, entry) &&
      allowedEditRangeAreas(entry).some((area) => rangeOverlaps(area, range)),
  )
    ? range
    : null;
}
