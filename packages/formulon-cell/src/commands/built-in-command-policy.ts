import { addrKey, MAX_COL, MAX_ROW } from '../engine/address.js';
import { formatHistoryBridgeFor } from '../engine/format-history-bridge.js';
import { findPivotTableAtCell } from '../engine/passthrough-sync.js';
import { sheetHasCells, sheetZoomable } from '../engine/sheet-kind.js';
import type { Range } from '../engine/types.js';
import {
  isWholeColumnRange,
  isWholeRowRange,
  normalizeRange,
  selectionRangeList,
} from '../store/selection-geometry.js';
import type { SpreadsheetStore } from '../store/store.js';
import { type BuiltInCommandId, isBuiltInCommandId } from './built-in-command-ids.js';
import { BUILT_IN_COMMAND_OPERATION } from './built-in-command-operations.js';
import { isMacChrome } from './chrome-platform.js';
import { insertCopiedBandIntents, insertCopiedBlockIntents } from './clipboard/paste-intents.js';
import { getRecentFunctions } from './function-history.js';
import { interactionControllerFor } from './interaction-controller.js';
import { columnShiftBand, rowShiftBand } from './interaction-effects.js';
import type {
  InteractionOperation,
  InteractionOrigin,
  OperationEffect,
  OperationIntent,
  PermissionDecision,
} from './interaction-policy.js';
import { needsCells, valuesOnlyClipboard } from './interaction-policy.js';
import { outlineDetailAxis } from './outline.js';
import { deny } from './permission-reasons.js';
import { pivotReportRange } from './pivot-actions.js';
import {
  isCellWritable,
  isPartialShift,
  noteChangePermitted,
  protectionOption,
  rangeCellsWritable,
  refusedOnProtectedSheet,
  sheetPermits,
  tableChangePermitted,
  unlockedCellsOption,
  workbookStructurePermits,
} from './protection.js';
import { FUNCTION_SIGNATURES } from './refs.js';
import { selectionOverlapsTable } from './table-actions.js';
import { asThreadIntent } from './thread-intent.js';

/** A built-in command id, or a Mac function-menu leaf naming a spreadsheet function. */
export type BuiltInCommandRequest = BuiltInCommandId | `mac.function.${string}`;

export { BUILT_IN_COMMAND_OPERATION } from './built-in-command-operations.js';

/** Commands whose useful effect is moving the active selection. These follow
 * the host's separate selection permission instead of the mutation policy. */
const SELECTING_NAVIGATION_COMMANDS: ReadonlySet<BuiltInCommandId> = new Set<BuiltInCommandId>([
  'selectAll',
  'errorChecking',
  'mac.formulas.errorCheck.run',
  'nextCommentReview',
  'previousCommentReview',
  'mac.review.previousComment',
  'mac.review.nextComment',
  'mac.review.previousNote',
  'mac.review.nextNote',
  'pivotSelectData',
  'pivotSelectLabels',
  'pivotSelectLabelsAndData',
  'pivotSelectTable',
]);

/** Operations whose writes touch no cell: decided by the operation alone. */
const WORKBOOK_EFFECT_OPERATIONS: ReadonlySet<InteractionOperation> = new Set([
  'namedRange',
  'sheet',
  'protection',
  'print',
  'export',
]);

/** Row and column layout and drawing-object operations: decided for the sheet, by its Format
 *  rows/columns or Edit objects option. */
const SHEET_LAYOUT_OPERATIONS: ReadonlySet<InteractionOperation> = new Set([
  'resizeRows',
  'resizeColumns',
  'object',
]);

/** Show/Hide Detail: expanding or collapsing an outline is a row or a column layout change,
 *  by the axis of the group around the selection. */
const OUTLINE_DETAIL_COMMANDS: ReadonlySet<BuiltInCommandId> = new Set<BuiltInCommandId>([
  'outlineShowDetail',
  'outlineHideDetail',
  'mac.data.showDetail',
  'mac.data.hideDetail',
]);

/** The operation of built-in `id` in the current state: its classification, with Show/Hide
 *  Detail taking the axis of the outline it acts on. */
const builtInOperation = (
  store: SpreadsheetStore,
  id: BuiltInCommandId,
): InteractionOperation | null => {
  // Insert / Delete Cells over whole columns inserts or deletes the columns.
  if (id === 'insertCells' || id === 'deleteCells') {
    const columns = isWholeColumnRange(normalized(store.getState().selection.range));
    if (id === 'insertCells') return columns ? 'insertColumns' : 'insertRows';
    return columns ? 'deleteColumns' : 'deleteRows';
  }
  if (!OUTLINE_DETAIL_COMMANDS.has(id)) return BUILT_IN_COMMAND_OPERATION[id];
  const { selection } = store.getState();
  return outlineDetailAxis(store, selection.range) === 'col' ? 'resizeColumns' : 'resizeRows';
};

/** The commands that change the sheet's zoom; a sheet that cannot be zoomed greys them. */
const ZOOM_COMMANDS: ReadonlySet<string> = new Set([
  'zoom100',
  'zoom125',
  'zoom75',
  'zoomDialog',
  'zoomSelection',
  'mac.view.zoom',
  'mac.view.zoom100',
  'mac.view.zoomSelection',
]);

/** Clear Contents and the Home Clear control, which a locked selected cell greys as a whole. */
const CLEAR_CONTROL_COMMANDS: ReadonlySet<string> = new Set(['clear', 'clearFormat']);

/** Commands that change threaded comments, which sheet protection never decides. */
const THREAD_COMMANDS: ReadonlySet<string> = new Set([
  'newComment',
  'mac.insert.newComment',
  'mac.review.newComment',
  'mac.review.deleteComment',
]);

/** Commands that start a thread at the active cell, which a cell holding a note cannot take. */
const THREAD_ADD_COMMANDS: ReadonlySet<string> = new Set([
  'newComment',
  'mac.insert.newComment',
  'mac.review.newComment',
]);

const activeHasNote = (state: ReturnType<SpreadsheetStore['getState']>): boolean =>
  state.format.formats.get(addrKey(state.selection.active))?.comment !== undefined;

/** Whether protection refuses the note command `id`: a note goes by Edit objects. Review > Delete
 *  also deletes the active cell's threads, so it is refused only over a note. */
const noteCommandRefused = (
  state: ReturnType<SpreadsheetStore['getState']>,
  id: string,
  operation: InteractionOperation | null,
): boolean =>
  operation === 'comment' &&
  !THREAD_COMMANDS.has(id) &&
  (id !== 'deleteCommentReview' || activeHasNote(state)) &&
  !noteChangePermitted(state, state.selection.active);

/** Commands that turn AutoFilter on or off rather than use an existing filter. */
const FILTER_DEFINITION_COMMANDS: ReadonlySet<BuiltInCommandId> = new Set<BuiltInCommandId>([
  'filter',
  'mac.data.filter',
  'tableFilterButton',
]);

/** The table the active cell is in, or null when there is none. */
const activeTableRange = (store: SpreadsheetStore): Range | null => {
  const { selection, tables } = store.getState();
  const a = selection.active;
  return (
    tables.tables.find(
      (t) =>
        t.range.sheet === a.sheet &&
        a.row >= t.range.r0 &&
        a.row <= t.range.r1 &&
        a.col >= t.range.c0 &&
        a.col <= t.range.c1,
    )?.range ?? null
  );
};

/** Commands that create a table, or a Data Table, over the selection: refused where it overlaps an
 *  existing table. */
const TABLE_CREATION_COMMANDS: ReadonlySet<BuiltInCommandId> = new Set<BuiltInCommandId>([
  'formatTableInsert',
  'mac.insert.table',
  'mac.automate.makeSubtable',
  'mac.data.dataTable',
]);

/** The pivot report the active cell is in, or null when there is none. */
const activeReportRange = (store: SpreadsheetStore): Range | null => {
  const wb = formatHistoryBridgeFor(store)?.workbook;
  if (!wb?.capabilities.pivotTables) return null;
  const pivot = findPivotTableAtCell(wb, store.getState().selection.active);
  if (!pivot) return null;
  return pivotReportRange(wb, pivot.sheetIndex, pivot.pivotIndex);
};

/** Prefix of the Mac ribbon's per-function commands (`mac.function.SUM`). */
export const FUNCTION_COMMAND_PREFIX = 'mac.function.';

/** The Mac ribbon command that inserts function `name`. */
export const macFunctionCommandId = (name: string): `mac.function.${string}` =>
  `${FUNCTION_COMMAND_PREFIX}${name}`;

/** The function a Mac per-function command inserts; null for any other command. */
export const macFunctionNameOf = (id: string): string | null =>
  id.startsWith(FUNCTION_COMMAND_PREFIX) ? id.slice(FUNCTION_COMMAND_PREFIX.length) : null;

/** Commands that shift cells rather than whole rows or columns: Insert / Delete Cells over a
 *  selection that is not whole rows or columns, and a table's own rows and columns. */
const CELL_SHIFT_COMMANDS: ReadonlySet<string> = new Set([
  'insertCells',
  'deleteCells',
  'insertTableRows',
  'insertTableColumns',
]);

/** Insert / Delete Cells: over part of the rows they open a dialog of a shift, Entire row and
 *  Entire column. */
const CELL_SHIFT_DIALOG_COMMANDS: ReadonlySet<string> = new Set(['insertCells', 'deleteCells']);

const normalized = (range: Range): Range => normalizeRange(range);

/** The band an insert or delete of `id` moves: whole rows (columns) from the selection to the sheet
 *  end, or for a cell shift only the selection's columns (rows). */
const shiftedBand = (
  id: string,
  operation: InteractionOperation,
  selection: Range,
): Range | null => {
  const s = normalized(selection);
  const rows = operation === 'insertRows' || operation === 'deleteRows';
  const columns = operation === 'insertColumns' || operation === 'deleteColumns';
  if (!rows && !columns) return null;
  const whole = isWholeRowRange(s) || isWholeColumnRange(s);
  if (CELL_SHIFT_COMMANDS.has(id) && !(whole && !id.startsWith('insertTable'))) {
    return rows
      ? { sheet: s.sheet, r0: s.r0, c0: s.c0, r1: MAX_ROW, c1: s.c1 }
      : { sheet: s.sheet, r0: s.r0, c0: s.c0, r1: s.r1, c1: MAX_COL };
  }
  return rows ? rowShiftBand(s.sheet, s.r0) : columnShiftBand(s.sheet, s.c0);
};

const isBuiltInCommandRequest = (id: string): id is BuiltInCommandRequest =>
  isBuiltInCommandId(id) || macFunctionNameOf(id) !== null;

const invalidCommand = (id: string): PermissionDecision =>
  deny('invalid', 'notBuiltInCommand', { reason: `${id} is not a built-in command` });

/** A function leaf edits a formula when its name is a known function or was recorded from the
 * live catalog; any other name is not a command. */
const functionLeafOperation = (
  store: SpreadsheetStore,
  name: string,
): InteractionOperation | undefined =>
  name in FUNCTION_SIGNATURES || getRecentFunctions(store, new Set([name])).includes(name)
    ? 'formulaEdit'
    : undefined;

/** The intent a built-in command declares: its operation and the cells it writes. `null` for a
 * command that never mutates, `undefined` for an id that names no built-in command. */
export const builtInCommandIntent = (
  store: SpreadsheetStore,
  id: string,
  origin: InteractionOrigin,
): OperationIntent | null | undefined => {
  if (!isBuiltInCommandRequest(id)) return undefined;
  const operation = isBuiltInCommandId(id)
    ? builtInOperation(store, id)
    : functionLeafOperation(store, macFunctionNameOf(id) ?? '');
  if (operation === undefined || operation === null) return operation;
  const workbookTheme = /^mac\.page\.(theme|color|font)\.(office|gray)$/.test(id);
  const state = store.getState();
  const selection = state.selection.range;
  const band = shiftedBand(id, operation, selection);
  const report =
    operation === 'pivot'
      ? activeReportRange(store)
      : operation === 'table' && !(isBuiltInCommandId(id) && TABLE_CREATION_COMMANDS.has(id))
        ? activeTableRange(store)
        : null;
  let effects: readonly OperationEffect[];
  if (WORKBOOK_EFFECT_OPERATIONS.has(operation) || workbookTheme || id === 'sheetViewSelect')
    effects = [{ kind: 'workbook' }];
  // Turning AutoFilter on or off is a sheet-level filter change; using a filter is decided on its range.
  else if (isBuiltInCommandId(id) && FILTER_DEFINITION_COMMANDS.has(id))
    effects = [{ kind: 'sheet', sheet: selection.sheet }];
  // A sheet-level write, or one whose Protect Sheet option alone makes it available (locked
  // cells refuse it at run time): decided for the active sheet as a whole.
  else if (
    operation === 'pageSetup' ||
    SHEET_LAYOUT_OPERATIONS.has(operation) ||
    unlockedCellsOption(operation)
  )
    effects = [{ kind: 'sheet', sheet: selection.sheet }];
  // A command on an existing report or table is decided on the one the active cell is in.
  else if (report) effects = [{ kind: 'range', range: report }];
  else if (id === 'pickFromList') effects = [{ kind: 'cells', cells: [state.selection.active] }];
  else if (band) effects = [{ kind: 'range', range: band }];
  else if (operation === 'format')
    effects = [selection, ...(state.selection.extraRanges ?? [])].map(
      (range): OperationEffect => ({ kind: 'range', range }),
    );
  else effects = [{ kind: 'range', range: selection }];
  const intent: OperationIntent = { operation, origin, commandId: id, effects };
  return THREAD_COMMANDS.has(id) ? asThreadIntent(intent) : intent;
};

/** Protection's decision for a built-in command on the active sheet, with or without a policy:
 *  the always-refused commands, an option-gated operation (Use PivotTable for pivot edits)
 *  whose option is off, a table change other than banding, and a sheet operation under
 *  workbook-structure protection. Commands it
 *  does not name are left to their operation's own protection check. */
export const builtInProtectionDecision = (
  store: SpreadsheetStore,
  id: string,
): PermissionDecision => {
  if (!isBuiltInCommandId(id)) return { allowed: true };
  const state = store.getState();
  const sheet = state.data.sheetIndex;
  const operation = builtInOperation(store, id);
  if (operation !== null && !workbookStructurePermits(state, operation))
    return deny('protected', 'workbookStructureProtected');
  if (operation !== null && needsCells(operation) && !sheetHasCells(state, sheet))
    return deny('operationDenied', 'sheetHasNoCells');
  if (ZOOM_COMMANDS.has(id) && !sheetZoomable(state, sheet))
    return deny('operationDenied', 'sheetNotZoomable');
  // A cell shift is refused on a protected sheet whatever its options, so Insert / Delete Cells
  // over part of the rows never opens its dialog there; over whole rows or columns it acts at once.
  const shift =
    operation && CELL_SHIFT_COMMANDS.has(id) && !sheetPermits(state, sheet)
      ? shiftedBand(id, operation, state.selection.range)
      : null;
  const partial = shift !== null && operation !== null && isPartialShift(operation, shift);
  const option = operation
    ? (unlockedCellsOption(operation) ?? protectionOption(operation))
    : undefined;
  // Turning AutoFilter on or off is refused on a protected sheet; using a filter needs Use AutoFilter.
  const filterRefused =
    operation === 'filter' &&
    id !== 'sheetViewSelect' &&
    !sheetPermits(state, sheet, FILTER_DEFINITION_COMMANDS.has(id) ? undefined : 'autoFilter');
  const refused =
    refusedOnProtectedSheet(state, sheet, id) ||
    filterRefused ||
    (operation === 'pivot' && !sheetPermits(state, sheet, 'pivotTables')) ||
    (operation === 'object' && !sheetPermits(state, sheet, 'objects')) ||
    (operation === 'table' && !tableChangePermitted(state, sheet)) ||
    partial ||
    noteCommandRefused(state, id, operation) ||
    // Pick From Drop-down List edits the active cell, so a locked one greys it.
    (id === 'pickFromList' && !isCellWritable(state, state.selection.active)) ||
    // Clearing is all or nothing, so a locked selected cell greys Clear Contents and the whole
    // Home Clear control.
    (CLEAR_CONTROL_COMMANDS.has(id) &&
      !selectionRangeList(state.selection).every((range) =>
        rangeCellsWritable(state, normalized(range)),
      )) ||
    (option !== undefined && !sheetPermits(state, sheet, option));
  return refused ? deny('protected', 'sheetProtected') : { allowed: true };
};

const decideBuiltIn = (
  store: SpreadsheetStore,
  id: string,
  origin: InteractionOrigin,
): PermissionDecision => {
  // A cell holds a note or a thread, never both.
  if (THREAD_ADD_COMMANDS.has(id) && activeHasNote(store.getState()))
    return deny('invalid', 'cellHoldsNote');
  // The Mac desktop has no Allow Edit Ranges; stored ranges are still enforced.
  if (id === 'protectionReview' && isMacChrome(store))
    return deny('invalid', 'allowEditRangesUnavailable');
  const protection = builtInProtectionDecision(store, id);
  if (!protection.allowed) return protection;
  if (
    isBuiltInCommandId(id) &&
    TABLE_CREATION_COMMANDS.has(id) &&
    selectionOverlapsTable(store.getState())
  )
    return deny('invalid', 'selectionOverlapsTable');
  const controller = interactionControllerFor(store);
  if (!controller?.restricted) return { allowed: true };
  if (CELL_SHIFT_DIALOG_COMMANDS.has(id) && !wholeLineSelection(store)) {
    const choices = cellShiftChoices(store, id === 'insertCells' ? 'insert' : 'delete', origin);
    return choices.shift || choices.rows || choices.cols
      ? { allowed: true }
      : deny('operationDenied', 'dialogNoChoiceAllowed');
  }
  // Ids arrive from DOM datasets and public command APIs; validate at the boundary.
  if (!isBuiltInCommandRequest(id)) return invalidCommand(id);
  if (id === 'copy') return controller.canCopy();
  if (id === 'cut' && valuesOnlyClipboard(controller.policy))
    return deny('operationDenied', 'valuesOnlyClipboardCannotCut');
  if (id === 'insertCopiedCells') {
    const decision = insertCopiedDecision(store, origin);
    if (decision) return decision;
  }
  if (isBuiltInCommandId(id) && SELECTING_NAVIGATION_COMMANDS.has(id))
    return controller.canSelect();
  const intent = builtInCommandIntent(store, id, origin);
  if (intent === undefined) return invalidCommand(id);
  if (intent === null) return { allowed: true };
  return controller.canExecute(intent);
};

/** Decides whether a built-in UI command may run under the host's interaction policy. Without a
 * restricting policy every command is allowed; under one, a `null` command is allowed, a
 * selection-moving command follows the selection permission, and every other command is decided
 * by its operation and effects. An id outside {@link BuiltInCommandRequest} is denied as
 * `'invalid'`. */
export function canExecuteBuiltIn(
  store: SpreadsheetStore,
  id: BuiltInCommandRequest,
  origin: InteractionOrigin,
): PermissionDecision {
  return decideBuiltIn(store, id, origin);
}

/** {@link canExecuteBuiltIn} for an id that arrives as a plain string (a DOM dataset value or a
 * public command API argument). A string that is not a built-in command is denied as `'invalid'`
 * under a restricting policy and allowed without one, exactly as the typed form treats it. */
export function canExecuteBuiltInRequest(
  store: SpreadsheetStore,
  id: string,
  origin: InteractionOrigin,
): PermissionDecision {
  return decideBuiltIn(store, id, origin);
}

/**
 * Insert Copied Cells decided on the intents its write declares for the copy on this workbook's
 * clipboard: a whole-row (column) copy inserts lines at the selection; any other block is allowed
 * while either shift direction of its dialog is. Null without such a copy.
 */
const insertCopiedDecision = (
  store: SpreadsheetStore,
  origin: InteractionOrigin,
): PermissionDecision | null => {
  const controller = interactionControllerFor(store);
  const state = store.getState();
  const copied = state.ui.copyRange;
  if (!controller || !copied) return null;
  const source = normalized(copied);
  const selection = normalized(state.selection.range);
  const at = { sheet: selection.sheet, row: selection.r0, col: selection.c0 };
  const cut = state.ui.copyMode === 'cut';
  const commandId = 'insertCopiedCells';
  const decide = (intents: readonly OperationIntent[]): PermissionDecision => {
    for (const intent of intents) {
      const decision = controller.canExecute(intent);
      if (!decision.allowed) return decision;
    }
    return { allowed: true };
  };
  const band = insertCopiedBandIntents(state, origin, commandId, source, cut, at);
  if (band) return decide(band);
  const size = { rows: source.r1 - source.r0 + 1, cols: source.c1 - source.c0 + 1 };
  const down = decide(
    insertCopiedBlockIntents(state, origin, commandId, size, cut ? source : null, at, 'down'),
  );
  if (down.allowed) return down;
  const right = decide(
    insertCopiedBlockIntents(state, origin, commandId, size, cut ? source : null, at, 'right'),
  );
  return right.allowed ? right : down;
};

const wholeLineSelection = (store: SpreadsheetStore): boolean => {
  const s = normalized(store.getState().selection.range);
  return isWholeRowRange(s) || isWholeColumnRange(s);
};

/** Which choices of the Insert (Delete) Cells dialog may run from `origin`: the shift of the
 *  selection's cells (refused on a protected sheet), Entire row and Entire column (by their
 *  options). The dialog opens only when one of them is allowed. */
export function cellShiftChoices(
  store: SpreadsheetStore,
  kind: 'insert' | 'delete',
  origin: InteractionOrigin,
): { shift: boolean; rows: boolean; cols: boolean } {
  const state = store.getState();
  const selection = normalized(state.selection.range);
  const operation = kind === 'insert' ? 'insertRows' : 'deleteRows';
  const band = shiftedBand(kind === 'insert' ? 'insertCells' : 'deleteCells', operation, selection);
  const controller = interactionControllerFor(store);
  const shift =
    sheetPermits(state, selection.sheet) &&
    (!controller?.restricted ||
      (band !== null &&
        controller.canExecute({
          operation,
          origin,
          commandId: kind === 'insert' ? 'insertCells' : 'deleteCells',
          effects: [{ kind: 'range', range: band }],
        }).allowed));
  return {
    shift,
    rows: decideBuiltIn(store, kind === 'insert' ? 'rowInsertAbove' : 'rowDelete', origin).allowed,
    cols: decideBuiltIn(store, kind === 'insert' ? 'colInsertLeft' : 'colDelete', origin).allowed,
  };
}
