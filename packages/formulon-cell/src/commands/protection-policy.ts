import { MAX_COL, MAX_ROW } from '../engine/address.js';
import type { Addr, Range } from '../engine/types.js';
import type { SheetProtectionPermissions, State } from '../store/store.js';
import { drawingLocked } from './drawing-lock.js';
import type { InteractionOperation } from './interaction-policy.js';
import { sheetPermits } from './protection-gate.js';

/** Operations a Protect Sheet option enables on a protected sheet for unlocked cells only. The
 *  option alone decides whether the command is available; a locked target is refused silently
 *  when it runs (a sort never reorders a range holding a locked cell, whatever its option says). */
const UNLOCKED_CELLS_OPTION: Partial<
  Record<InteractionOperation, keyof SheetProtectionPermissions>
> = {
  sort: 'sort',
  // Insert hyperlinks: new links, even in unlocked cells, need the option; locked cells never.
  hyperlink: 'insertHyperlinks',
};

/** The Protect Sheet option that makes `operation` available on unlocked cells, if it has one. */
export const unlockedCellsOption = (
  operation: InteractionOperation,
): keyof SheetProtectionPermissions | undefined => UNLOCKED_CELLS_OPTION[operation];

/** Commands a protected sheet refuses whatever its Protect Sheet options: the formula auditing
 *  arrows (trace precedents/dependents/error, remove arrows), inserting or refreshing a pivot
 *  report, the sheet background, cell styles (Format > Style), a What-If Data Table, inserting
 *  sparklines, Define Name and Data Validation. */
const REFUSED_ON_PROTECTED_SHEET: ReadonlySet<string> = new Set([
  'precedents',
  'dependents',
  'clearArrows',
  'mac.formulas.precedents',
  'mac.formulas.dependents',
  'mac.formulas.removeArrows.all',
  'mac.formulas.removeArrows.precedents',
  'mac.formulas.removeArrows.dependents',
  'mac.formulas.errorCheck.trace',
  'pivotRefresh',
  'pivotTableInsert',
  'mac.insert.pivotTable',
  'mac.insert.recommendedPivotTable',
  'mac.automate.newPivotTable',
  'sheetBackground',
  'mac.page.background',
  'cellStyles',
  'mac.data.dataTable',
  'mac.insert.sparkline',
  'mac.insert.sparkline.line',
  'mac.insert.sparkline.column',
  'mac.insert.sparkline.winLoss',
  // Refused by the insertion itself whatever the sheet's options.
  'insertCopiedCells',
  // Define Name and Create from Selection; the Name Manager stays available.
  'defineName',
  'mac.formulas.defineName',
  'mac.formulas.defineName.define',
  'mac.formulas.createFromSelection',
  // The Data Validation dialog.
  'dataValidation',
  'mac.data.validation.settings',
]);

/** Outline structure commands: Group, Ungroup and the outline settings (summary position). Any
 *  protection refuses them, Format rows/columns included; Show/Hide Detail is decided apart. */
const OUTLINE_STRUCTURE_COMMANDS: ReadonlySet<string> = new Set([
  'outlineGroup',
  'outlineUngroup',
  'rowGroup',
  'rowUngroup',
  'colGroup',
  'colUngroup',
  'mac.data.group',
  'mac.data.ungroup',
  'outlineSummaryBelow',
  'outlineSummaryRight',
]);

/** Commands of the table tab that are not table changes themselves (Insert Slicer, Remove
 *  Duplicates): over a table, a protected sheet greys them with the rest of the tab. */
const TABLE_TAB_COMMANDS: ReadonlySet<string> = new Set([
  'mac.insert.slicer',
  'mac.data.removeDuplicates',
]);

const activeCellInTable = (state: State): boolean => {
  const { sheet, row, col } = state.selection.active;
  return state.tables.tables.some(
    ({ range }) =>
      range.sheet === sheet &&
      row >= range.r0 &&
      row <= range.r1 &&
      col >= range.c0 &&
      col <= range.c1,
  );
};

/** Whether sheet protection lets the note at `addr` be added, edited, deleted or cleared: by Edit
 *  objects, or when the note's shape is unlocked; the cell's own lock plays no part. Threads are
 *  never decided by protection. */
export const noteChangePermitted = (state: State, addr: Addr): boolean =>
  sheetPermits(state, addr.sheet, 'objects') || !drawingLocked('note');

/** Whether `commandId` is one a protected `sheet` refuses whatever its options. */
export const refusedOnProtectedSheet = (
  state: State,
  sheet: number,
  commandId: string | undefined,
): boolean =>
  commandId !== undefined &&
  (REFUSED_ON_PROTECTED_SHEET.has(commandId) ||
    OUTLINE_STRUCTURE_COMMANDS.has(commandId) ||
    (TABLE_TAB_COMMANDS.has(commandId) && activeCellInTable(state))) &&
  !sheetPermits(state, sheet);

/** The Protect Sheet option that lets a row or column operation through on a protected sheet,
 *  locked cells included: insert/delete rows and columns, and Format rows/columns for sizing,
 *  hiding and expanding or collapsing an outline. */
const ROW_COLUMN_OPTION: Partial<Record<InteractionOperation, keyof SheetProtectionPermissions>> = {
  insertRows: 'insertRows',
  deleteRows: 'deleteRows',
  insertColumns: 'insertColumns',
  deleteColumns: 'deleteColumns',
  resizeRows: 'formatRows',
  resizeColumns: 'formatColumns',
};

/** Cell operations a Protect Sheet option lets through on a protected sheet, locked cells
 *  included; the row and column ones are `rowColumnOption`'s. Every other mutation needs an
 *  unlocked cell. */
const CELL_PROTECTION_OPTION: Partial<
  Record<InteractionOperation, keyof SheetProtectionPermissions>
> = {
  // Format Cells, the phonetic settings and every formatting command, whatever the selection.
  format: 'formatCells',
  // Using an existing filter (its range): criteria, clear, reapply.
  filter: 'autoFilter',
  pivot: 'pivotTables',
  // Charts, pictures, shapes, ink, slicers and sparklines: Edit objects.
  object: 'objects',
};

/** The option a protected sheet needs for `operation`: a row/column option or a cell one. */
export const protectionOption = (
  operation: InteractionOperation,
): keyof SheetProtectionPermissions | undefined =>
  rowColumnOption(operation) ?? CELL_PROTECTION_OPTION[operation];

/** Whether a row (column) insert or delete over `range` moves only part of its rows (columns):
 *  a cell shift, or a table's own rows or columns. A protected sheet refuses those whatever its
 *  options; whole rows and columns are left to their options. */
export const isPartialShift = (operation: InteractionOperation, range: Range): boolean =>
  ((operation === 'insertRows' || operation === 'deleteRows') &&
    (range.c0 !== 0 || range.c1 !== MAX_COL)) ||
  ((operation === 'insertColumns' || operation === 'deleteColumns') &&
    (range.r0 !== 0 || range.r1 !== MAX_ROW));

/** The Protect Sheet option of a row or column `operation`, if it is one. */
export const rowColumnOption = (
  operation: InteractionOperation,
): keyof SheetProtectionPermissions | undefined => ROW_COLUMN_OPTION[operation];

/** The table fields the data API may still change on a protected sheet (banding, first/last
 *  column); the UI refuses every table change there. */
export const TABLE_FIELDS_ALLOWED_ON_PROTECTED_SHEET: ReadonlySet<string> = new Set([
  'banded',
  'colStripes',
  'firstCol',
  'lastCol',
]);

/** Whether sheet protection lets a table command change a table on `sheet`: a protected sheet
 *  greys the whole table tab whatever its options, Refresh All aside. */
export const tableChangePermitted = (state: State, sheet: number): boolean =>
  sheetPermits(state, sheet);
