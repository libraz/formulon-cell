import { colLetter, MAX_COL, MAX_ROW } from '../engine/address.js';
import type { Addr, Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { SpreadsheetInstance } from '../mount/types.js';
import { outlineSummaryFor } from '../store/outline-summary.js';
import { rangesIntersect, sameRange } from '../store/selection-geometry.js';
import { getPageSetup, mutators, type SpreadsheetStore } from '../store/store.js';
import {
  type AuthorizedIntentFactory,
  authorizedWrite,
  authorizeWrite,
} from './authorized-write.js';
import { blockDataTableShift } from './data-table-guard.js';
import { rowShiftBand } from './interaction-effects.js';
import {
  MAC_DATA_FUNCTIONS,
  type MacDataFunction,
  parseMacRange,
  subtotalLabel,
} from './mac-data-request.js';
import { failure, type MacDataResult, success, thrownReason } from './mac-data-result.js';
import { groupRows, ungroupRows } from './outline.js';
import { isSheetProtected } from './protection.js';
import { recordFormatChange, recordPageSetupChange } from './slice-history.js';
import { deleteRows, insertRows } from './structure.js';

export type { ConsolidateRequest, ConsolidateSolution } from './mac-consolidate.js';
export {
  commitMacConsolidate,
  MAX_CONSOLIDATE_CELLS,
  planMacConsolidate,
} from './mac-consolidate.js';
export type { MacDataFunction, ParsedMacRange } from './mac-data-request.js';
export { formatMacCellAddress, formatMacRangeAddress, parseMacRange } from './mac-data-request.js';
export type { MacDataError, MacDataErrorCode, MacDataResult } from './mac-data-result.js';
export { describeMacDataError } from './mac-data-result.js';
export type { GoalSeekRequest, GoalSeekSolution } from './mac-goal-seek.js';
export {
  cellPatchFromSnapshot,
  cellSnapshot,
  commitMacGoalSeek,
  MAX_GOAL_SEEK_ITERATIONS,
  sameSnapshot,
  solveMacGoalSeek,
} from './mac-goal-seek.js';

/** Data commands exposed by the Mac ribbon. The limits are
 * deliberately finite because these commands materialize every output cell
 * before committing it. */
export const MAX_SUBTOTAL_ROWS = 100_000;
export const MAX_SUBTOTAL_OUTPUT_CELLS = 100_000;
export const MAX_SUBTOTAL_GROUPS = 1_000;

export interface SubtotalRequest {
  readonly range: string;
  readonly groupByColumn: number;
  readonly subtotalColumns: readonly number[];
  readonly function: Exclude<MacDataFunction, 'count'> | 'count';
  /** Start every group after the first on a new printed page. */
  readonly pageBreaks?: boolean;
  /** Put each subtotal row below its group and the grand total last; when
   *  false they sit above their data, the grand total under the header. */
  readonly summaryBelow?: boolean;
}

export interface SubtotalSolution {
  readonly range: Range;
  readonly insertedRows: number;
  readonly groups: readonly {
    readonly start: number;
    readonly end: number;
    readonly insertAt: number;
    readonly label: string;
  }[];
}

/** The sheet-level writes of Subtotal: the outline it groups (or ungroups) and, when asked, the
 *  page breaks it adds. */
const subtotalSheetIntents =
  (sheet: number, pageBreaks: boolean): AuthorizedIntentFactory =>
  (origin) => [
    {
      operation: 'resizeRows',
      origin,
      commandId: 'mac.data.subtotal',
      effects: [{ kind: 'sheet', sheet }],
    },
    ...(pageBreaks
      ? [
          {
            operation: 'pageSetup' as const,
            origin,
            commandId: 'mac.data.subtotal',
            effects: [{ kind: 'sheet' as const, sheet }],
          },
        ]
      : []),
  ];

/** Remove All: the subtotal rows deleted below the header (re-inserted on undo) and the outline
 *  cleared. */
const subtotalRemovalIntents =
  (range: Range): AuthorizedIntentFactory =>
  (origin) => [
    {
      operation: origin === 'undo' ? 'insertRows' : 'deleteRows',
      origin,
      commandId: 'mac.data.subtotal',
      effects: [{ kind: 'range', range: rowShiftBand(range.sheet, range.r0 + 1) }],
    },
    ...subtotalSheetIntents(range.sheet, false)(origin),
  ];

/** Replacing subtotals removes the old rows and inserts new ones below the header, writing values,
 *  formulas and formats there; the new rows are known only once the old ones are gone, so the
 *  cells are decided as the band they can land in. */
const subtotalReplaceIntents =
  (range: Range, pageBreaks: boolean): AuthorizedIntentFactory =>
  (origin) => {
    const band = rowShiftBand(range.sheet, range.r0 + 1);
    const cells = { ...band, c0: range.c0, c1: range.c1 };
    return [
      ...(['deleteRows', 'insertRows'] as const).map((operation) => ({
        operation,
        origin,
        commandId: 'mac.data.subtotal',
        effects: [{ kind: 'range' as const, range: band }],
      })),
      ...(['valueEdit', 'formulaEdit'] as const).map((operation) => ({
        operation,
        origin,
        commandId: 'mac.data.subtotal',
        effects: [{ kind: 'range' as const, range: cells }],
      })),
      {
        operation: 'format',
        origin,
        commandId: 'mac.data.subtotal',
        effects: [{ kind: 'workbook' }],
      },
      ...subtotalSheetIntents(range.sheet, pageBreaks)(origin),
    ];
  };

const subtotalIntents = (
  range: Range,
  outputCells: readonly Addr[],
  formulaCells: readonly Addr[],
  pageBreaks: boolean,
): AuthorizedIntentFactory => {
  const cellsEffect = { kind: 'cells' as const, cells: outputCells };
  const formulasEffect = {
    kind: 'cells' as const,
    cells: formulaCells,
    includesFormula: true,
  };
  const formatEffect = { kind: 'workbook' as const };
  // Every subtotal row lands at or below the first data row and shifts the rest of the sheet.
  const shiftedBand = rowShiftBand(range.sheet, range.r0 + 1);
  const structuralEffects = [{ kind: 'range' as const, range: shiftedBand }] as const;
  return (origin) => [
    {
      operation: origin === 'undo' ? 'deleteRows' : 'insertRows',
      origin,
      commandId: 'mac.data.subtotal',
      effects: structuralEffects,
    },
    {
      operation: 'valueEdit',
      origin,
      commandId: 'mac.data.subtotal',
      effects: [cellsEffect],
    },
    {
      operation: 'formulaEdit',
      origin,
      commandId: 'mac.data.subtotal',
      effects: [formulasEffect],
    },
    {
      operation: 'format',
      origin,
      commandId: 'mac.data.subtotal',
      effects: [formatEffect],
    },
    ...subtotalSheetIntents(range.sheet, pageBreaks)(origin),
  ];
};

/** Return true when a source range is covered by a table, pivot, or merge.
 * Subtotal intentionally refuses the whole construct because structural row
 * insertion can otherwise corrupt the object's definition. */
export function hasUnsupportedSubtotalObject(instance: SpreadsheetInstance, range: Range): boolean {
  const state = instance.store.getState();
  if (state.tables.tables.some((table) => rangesIntersect(table.range, range))) return true;
  for (const table of instance.workbook.getTables()) {
    const parsed = parseMacRange(instance.workbook, table.ref, table.sheetIndex);
    if (parsed && rangesIntersect(parsed.range, range)) return true;
  }
  for (const pivot of instance.workbook.getPivotTables()) {
    const pivotRange: Range = {
      sheet: pivot.sheetIndex,
      r0: pivot.top,
      c0: pivot.left,
      r1: pivot.top + Math.max(0, pivot.rows - 1),
      c1: pivot.left + Math.max(0, pivot.cols - 1),
    };
    if (rangesIntersect(pivotRange, range)) return true;
  }
  if (
    state.merges.byAnchor &&
    [...state.merges.byAnchor.values()].some((merge) => rangesIntersect(merge, range))
  ) {
    return true;
  }
  return instance.workbook.getMerges(range.sheet).some((merge) => rangesIntersect(merge, range));
}

export function supportsSubtotal(wb: WorkbookHandle): boolean {
  const names = wb.functionNames();
  if (names?.some((name) => name.toUpperCase() === 'SUBTOTAL')) return true;
  return wb.functionMetadata('SUBTOTAL') !== null;
}

const subtotalFunctionCode = (fn: MacDataFunction): number => {
  switch (fn) {
    case 'average':
      return 1;
    case 'count':
      return 2;
    case 'max':
      return 4;
    case 'min':
      return 5;
    case 'sum':
      return 9;
  }
};

/** The relative same-sheet range a SUBTOTAL row sums, as Excel writes it. */
const formulaRange = (col: number, row0: number, row1: number): string =>
  `${colLetter(col)}${row0 + 1}:${colLetter(col)}${row1 + 1}`;

/** Final rows of each group's subtotal and of the grand total. Below: a group's
 *  row follows its data and the grand total comes last. Above: the grand total
 *  sits under the header and each group's row precedes its data. */
const subtotalRows = (
  range: Range,
  groups: readonly { readonly start: number; readonly insertAt: number }[],
  below: boolean,
): { groupRows: number[]; grandTotalRow: number } =>
  below
    ? {
        groupRows: groups.map((group, index) => group.insertAt + index),
        grandTotalRow: range.r1 + groups.length + 1,
      }
    : {
        groupRows: groups.map((group, index) => group.start + index + 1),
        grandTotalRow: range.r0 + 1,
      };

const subtotalOutputCells = (
  range: Range,
  columns: readonly number[],
  groups: readonly { readonly start: number; readonly insertAt: number }[],
  below = true,
): { outputCells: Addr[]; formulaCells: Addr[] } | null => {
  const cellsPerGroup = columns.length + 1;
  const maxGroupsByOutput = Math.floor(MAX_SUBTOTAL_OUTPUT_CELLS / cellsPerGroup);
  if (groups.length > MAX_SUBTOTAL_GROUPS || groups.length > maxGroupsByOutput) return null;
  const outputCells: Addr[] = [];
  const formulaCells: Addr[] = [];
  const addRow = (row: number): void => {
    outputCells.push({ sheet: range.sheet, row, col: range.c0 });
    for (const col of columns) {
      const addr = { sheet: range.sheet, row, col };
      outputCells.push(addr);
      formulaCells.push(addr);
    }
  };
  const { groupRows, grandTotalRow } = subtotalRows(range, groups, below);
  for (const row of [...groupRows, grandTotalRow]) {
    if (row >= MAX_ROW) return null;
    addRow(row);
  }
  return { outputCells, formulaCells };
};

/** Place the sheet's outline summary rows above their detail as one history entry. */
const recordOutlineSummaryAbove = (
  history: SpreadsheetInstance['history'],
  store: SpreadsheetStore,
  sheet: number,
): void => {
  mutators.setOutlineSummary(store, sheet, { below: false });
  history.push({
    undo: () => mutators.setOutlineSummary(store, sheet, { below: true }),
    redo: () => mutators.setOutlineSummary(store, sheet, { below: false }),
  });
};

/** Analyze and authorize a Subtotal operation before it starts any row
 * insertion. The returned group positions are in original worksheet rows. */
/** Subtotal rows are inserted across whole rows, so any data table they reach is refused. */
const blockSubtotalOverDataTable = (wb: WorkbookHandle, range: Range): boolean =>
  blockDataTableShift(wb, { sheet: range.sheet, r0: range.r0, c0: 0, r1: range.r1, c1: MAX_COL });

export function planMacSubtotal(
  instance: SpreadsheetInstance,
  request: SubtotalRequest,
): MacDataResult<SubtotalSolution> {
  const wb = instance.workbook;
  const state = instance.store.getState();
  if (!MAC_DATA_FUNCTIONS.has(request.function)) {
    return failure('invalid', 'invalidFunction');
  }
  const fallbackSheet = state.data.sheetIndex;
  const parsed = parseMacRange(wb, request.range, fallbackSheet);
  if (!parsed) return failure('invalid', 'invalidRange');
  const range = parsed.range;
  if (range.sheet !== state.data.sheetIndex) {
    return failure('unsupported', 'activeSheetOnly');
  }
  const rowCount = range.r1 - range.r0 + 1;
  if (rowCount < 2 || rowCount > MAX_SUBTOTAL_ROWS) return failure('invalid', 'needsDataRow');
  if (!supportsSubtotal(wb)) return failure('unsupported', 'engineUnsupported');
  if (hasUnsupportedSubtotalObject(instance, range))
    return failure('unsupported', 'unsupportedObjects');
  if (isSheetProtected(state, range.sheet)) return failure('rejected', 'protectedSheet');
  if (blockSubtotalOverDataTable(wb, range)) return failure('rejected', 'notEditable');
  const dataStart = range.r0 + 1;
  const groupColumn = request.groupByColumn;
  if (!Number.isInteger(groupColumn) || groupColumn < range.c0 || groupColumn > range.c1)
    return failure('invalid', 'groupOutsideRange');
  const columns = [...new Set(request.subtotalColumns)].filter(
    (col) => col >= range.c0 && col <= range.c1,
  );
  if (columns.length === 0) return failure('invalid', 'invalidColumn');
  if (columns.some((col) => !Number.isInteger(col))) return failure('invalid', 'invalidColumn');
  const maxGroupsByOutput = Math.floor(MAX_SUBTOTAL_OUTPUT_CELLS / (columns.length + 1));
  const maxGroups = Math.min(MAX_SUBTOTAL_GROUPS, maxGroupsByOutput);
  const groups: { start: number; end: number; insertAt: number; label: string }[] = [];
  const appendGroup = (group: {
    start: number;
    end: number;
    insertAt: number;
    label: string;
  }): boolean => {
    if (groups.length >= maxGroups) return false;
    groups.push(group);
    return true;
  };
  let currentStart = dataStart;
  let previousKey = subtotalLabel(
    wb.getValue({ sheet: range.sheet, row: dataStart, col: groupColumn }),
  );
  for (let row = dataStart + 1; row <= range.r1; row += 1) {
    const nextKey = subtotalLabel(wb.getValue({ sheet: range.sheet, row, col: groupColumn }));
    if (nextKey === previousKey) continue;
    if (!appendGroup({ start: currentStart, end: row - 1, insertAt: row, label: previousKey })) {
      return failure('unsupported', 'groupLimit');
    }
    currentStart = row;
    previousKey = nextKey;
  }
  if (
    !appendGroup({ start: currentStart, end: range.r1, insertAt: range.r1 + 1, label: previousKey })
  ) {
    return failure('unsupported', 'groupLimit');
  }
  if (groups.length === 0) return failure('invalid', 'noGroups');
  if (groups.some((group) => group.insertAt >= MAX_ROW)) {
    return failure('unsupported', 'noRoom');
  }

  // Future subtotal rows are shifted by insertions belonging to groups above.
  // Preflight every apply, undo, and redo intent at their eventual positions.
  const output = subtotalOutputCells(range, columns, groups, request.summaryBelow !== false);
  if (!output) return failure('unsupported', 'groupLimit');
  const intents = subtotalIntents(
    range,
    output.outputCells,
    output.formulaCells,
    request.pageBreaks === true,
  );
  const authorization = authorizeWrite(instance.store, intents, 'ribbon');
  if (!authorization.allowed) return failure('rejected', 'notEditable', authorization);
  return success({ range: { ...range }, insertedRows: groups.length + 1, groups });
}

/** Commit Subtotal using the existing structural and outline history
 * primitives. All nested entries are held by one outer transaction; any
 * insertion, label, formula, or outline failure aborts that transaction. */
export function commitMacSubtotal(
  instance: SpreadsheetInstance,
  request: SubtotalRequest,
  solution: SubtotalSolution,
): MacDataResult<void> {
  const { store, workbook: wb, history } = instance;
  const parsed = parseMacRange(wb, request.range, store.getState().data.sheetIndex);
  if (!parsed) return failure('stale', 'stale');
  if (
    !solution.range ||
    !sameRange(parsed.range, solution.range) ||
    store.getState().data.sheetIndex !== solution.range.sheet
  ) {
    return failure('stale', 'stale');
  }
  if (solution.insertedRows !== solution.groups.length + 1) {
    return failure('stale', 'stale');
  }
  const range = { ...solution.range };
  if (blockSubtotalOverDataTable(wb, range)) return failure('rejected', 'notEditable');
  const labels = instance.i18n.strings.mac.data.subtotal;
  const functionCode = subtotalFunctionCode(request.function);
  const columns = [...new Set(request.subtotalColumns)].filter(
    (col) => col >= range.c0 && col <= range.c1,
  );
  if (columns.length === 0 || columns.some((col) => !Number.isInteger(col))) {
    return failure('stale', 'stale');
  }
  const below = request.summaryBelow !== false;
  const output = subtotalOutputCells(range, columns, solution.groups, below);
  if (!output) return failure('unsupported', 'groupLimit');
  const intents = subtotalIntents(
    range,
    output.outputCells,
    output.formulaCells,
    request.pageBreaks === true,
  );
  const write = (): void => {
    const writeTotalRow = (row: number, label: string, from: number, to: number): void => {
      wb.setText({ sheet: range.sheet, row, col: range.c0 }, label);
      wb.withBatchedRecalc(() => {
        for (const col of columns) {
          wb.setFormula(
            { sheet: range.sheet, row, col },
            `=SUBTOTAL(${functionCode},${formulaRange(col, from, to)})`,
          );
        }
      });
    };
    // Work bottom-up. Rows above the insertion point retain their original
    // indices; later upper insertions naturally shift formulas already made.
    for (let index = solution.groups.length - 1; index >= 0; index -= 1) {
      const group = solution.groups[index];
      if (!group) continue;
      const subtotalRow = below ? group.insertAt : group.start;
      if (!insertRows(store, wb, history, subtotalRow, 1))
        throw new Error('Could not insert subtotal row.');
      const shift = below ? 0 : 1;
      const label = labels.groupTotal.replace('{group}', group.label);
      writeTotalRow(subtotalRow, label, group.start + shift, group.end + shift);
      if (group.end >= group.start)
        groupRows(store, history, group.start + shift, group.end + shift, wb);
    }
    // The grand total sums every data row; SUBTOTAL skips the nested subtotals.
    // Excel's outline puts detail rows at level 3, subtotal rows at 2 and the
    // header and grand total at 1, so one more group spans data and subtotals.
    const dataStart = range.r0 + 1;
    const lastSubtotalRow = range.r1 + solution.groups.length;
    const grandTotalRow = below ? lastSubtotalRow + 1 : dataStart;
    if (!insertRows(store, wb, history, grandTotalRow, 1))
      throw new Error('Could not insert the grand total row.');
    if (below) {
      writeTotalRow(grandTotalRow, labels.grandTotal, dataStart, lastSubtotalRow - 1);
      groupRows(store, history, dataStart, lastSubtotalRow, wb);
    } else {
      // Above: the first group's subtotal row precedes the first data row.
      writeTotalRow(grandTotalRow, labels.grandTotal, dataStart + 2, lastSubtotalRow + 1);
      groupRows(store, history, dataStart + 1, lastSubtotalRow + 1, wb);
    }
    const finalRows = subtotalRows(range, solution.groups, below);
    if (!below) {
      // Summaries above: label cells are bold, the SUBTOTAL cells keep their
      // format, and the outline summarizes above its detail.
      recordFormatChange(history, store, () => {
        for (const row of [...finalRows.groupRows, finalRows.grandTotalRow]) {
          mutators.setCellFormat(store, { sheet: range.sheet, row, col: range.c0 }, { bold: true });
        }
      });
      if (outlineSummaryFor(store.getState().layout, range.sheet).below) {
        recordOutlineSummaryAbove(history, store, range.sheet);
      }
    }
    if (request.pageBreaks) {
      // Each group after the first starts below the subtotal rows inserted above
      // it; with summaries above, its page opens on its own subtotal row.
      const breakRows = below
        ? solution.groups.slice(1).map((group, index) => group.start + index + 1)
        : finalRows.groupRows.slice(1);
      if (breakRows.length > 0) {
        recordPageSetupChange(history, store, () => {
          const current = getPageSetup(store.getState(), range.sheet).manualPageBreakRows ?? [];
          mutators.setPageSetup(store, range.sheet, {
            manualPageBreakRows: [...new Set([...current, ...breakRows])].sort((a, b) => a - b),
          });
        });
      }
    }
  };
  try {
    const written = authorizedWrite({ store, history, intents, origin: 'ribbon', write });
    if (!written.ok) return failure('rejected', 'notEditable', written.decision);
    return success(undefined);
  } catch (error) {
    return failure('invalid', 'failed', thrownReason(error));
  }
}

/** Rows of `range` below its header whose cells hold a SUBTOTAL formula. */
const subtotalRowsIn = (wb: WorkbookHandle, range: Range): number[] => {
  const rows: number[] = [];
  for (let row = range.r0 + 1; row <= range.r1; row += 1) {
    for (let col = range.c0; col <= range.c1; col += 1) {
      const formula = wb.cellFormula({ sheet: range.sheet, row, col });
      if (formula && /^=?\s*SUBTOTAL\(/i.test(formula)) {
        rows.push(row);
        break;
      }
    }
  }
  return rows;
};

/** Remove every subtotal row from the region and clear the outline it carried.
 *  Returns how many rows were removed; a region with none is a no-op. */
export function removeMacSubtotals(
  instance: SpreadsheetInstance,
  range: Range,
): MacDataResult<number> {
  const { store, workbook: wb, history } = instance;
  if (isSheetProtected(store.getState(), range.sheet)) return failure('rejected', 'protectedSheet');
  if (blockSubtotalOverDataTable(wb, range)) return failure('rejected', 'notEditable');
  const rows = subtotalRowsIn(wb, range);
  if (rows.length === 0) return success(0);
  try {
    const written = authorizedWrite({
      store,
      history,
      intents: subtotalRemovalIntents(range),
      origin: 'ribbon',
      write: () => {
        // Bottom-up, so the rows still to delete keep their indices.
        for (const row of [...rows].reverse()) {
          if (!deleteRows(store, wb, history, row, 1))
            throw new Error('Could not delete subtotal row.');
        }
        const lastRow = range.r1 - rows.length;
        // Subtotal outlines nest up to three levels deep.
        for (let level = 0; level < 3; level += 1)
          ungroupRows(store, history, range.r0, lastRow, wb);
      },
    });
    if (!written.ok) return failure('rejected', 'notEditable', written.decision);
    return success(rows.length);
  } catch (error) {
    return failure('invalid', 'failed', thrownReason(error));
  }
}

/** Replace the region's existing subtotals with a new set as one history step.
 *  `makeRequest` receives the region as it stands once the old rows are gone. */
export function replaceMacSubtotals(
  instance: SpreadsheetInstance,
  region: Range,
  makeRequest: (target: Range) => SubtotalRequest,
): MacDataResult<void> {
  const { store, history } = instance;
  // A step that fails rolls the whole replacement back, carrying its own result out.
  class Failed extends Error {
    constructor(readonly result: MacDataResult<void>) {
      super('subtotal replacement failed');
    }
  }
  const pageBreaks = makeRequest(region).pageBreaks === true;
  try {
    const written = authorizedWrite({
      store,
      history,
      intents: subtotalReplaceIntents(region, pageBreaks),
      origin: 'ribbon',
      write: () => {
        const removed = removeMacSubtotals(instance, region);
        if (!removed.ok) throw new Failed(removed);
        const request = makeRequest({ ...region, r1: region.r1 - removed.value });
        const plan = planMacSubtotal(instance, request);
        if (!plan.ok) throw new Failed(plan);
        const committed = commitMacSubtotal(instance, request, plan.value);
        if (!committed.ok) throw new Failed(committed);
      },
    });
    if (!written.ok) return failure('rejected', 'notEditable', written.decision);
    return success(undefined);
  } catch (error) {
    if (error instanceof Failed) return error.result;
    return failure('invalid', 'failed', thrownReason(error));
  }
}
