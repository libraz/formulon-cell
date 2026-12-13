import { addrKey } from '../engine/address.js';
import type { Range } from '../engine/types.js';
import { formatBoolean } from '../engine/value.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { normalizeRange, rangeArea, rangesIntersect } from '../store/selection-geometry.js';
import { type CellFormat, mutators, type SpreadsheetStore, type State } from '../store/store.js';
import { createAutofitMeasureContext } from './autofit-measurement.js';
import { inputLocaleForWorkbook } from './coerce-input.js';
import { userCustomLists } from './custom-lists.js';
import { blockDataTableEdit } from './data-table-guard.js';
import { fillDirectionRange, fillOutputRange } from './fill-geometry.js';
import { restrictedFillChanges } from './fill-plan.js';
import {
  buildProjection,
  type DateFillUnit,
  type ProjectionContext,
  projectedCell,
  type SeriesProjection,
  type SourceCell,
} from './fill-projection.js';
import { rowHiddenByFilter, rowsVisibleToFilter } from './filter-visible.js';
import { applyFlashFill, inferFlashFillPattern } from './flash-fill.js';
import { type History, transactIn } from './history.js';
import { interactionControllerFor } from './interaction-controller.js';
import { appliedBatch, type ChangeBatchResult, refusedBatch } from './interaction-policy.js';
import { applyUnmerge } from './merge.js';
import { isCellWritable } from './protection.js';
import { shiftFormulaRefs } from './refs.js';
import { recordFormatChange } from './slice-history.js';

export {
  fillDestFor,
  fillDirectionRange,
  fillOutputRange,
  fillShrinkDropped,
  fillShrinkFor,
} from './fill-geometry.js';

/**
 * Fill direction inferred from the relationship between source and dest.
 * Diagonal extensions (drag bottom-right corner past both axes) split into
 * two passes: row direction first, then column.
 */
type FillDir = 'down' | 'up' | 'right' | 'left' | 'copy';

const MAX_FILL_RANGE_CELLS = 100_000;

function readSource(state: State, src: Range): SourceCell[][] {
  const sheet = src.sheet;
  const out: SourceCell[][] = [];
  for (let r = src.r0; r <= src.r1; r += 1) {
    const row: SourceCell[] = [];
    for (let c = src.c0; c <= src.c1; c += 1) {
      const cell = state.data.cells.get(addrKey({ sheet, row: r, col: c }));
      if (!cell) {
        row.push({
          row: r,
          col: c,
          formula: null,
          numeric: null,
          text: null,
          bool: null,
          errorCode: null,
          blank: true,
          dateKind: null,
        });
        continue;
      }
      const v = cell.value;
      const fmtKind = state.format.formats.get(addrKey({ sheet, row: r, col: c }))?.numFmt?.kind;
      row.push({
        row: r,
        col: c,
        formula: cell.formula,
        numeric: v.kind === 'number' ? v.value : null,
        text: v.kind === 'text' ? v.value : null,
        bool: v.kind === 'bool' ? v.value : null,
        errorCode: v.kind === 'error' ? v.code : null,
        blank: v.kind === 'blank' && !cell.formula,
        dateKind:
          fmtKind === 'date' || fmtKind === 'datetime'
            ? 'date'
            : fmtKind === 'time'
              ? 'time'
              : null,
        hasTime: fmtKind === 'datetime',
      });
    }
    out.push(row);
  }
  return out;
}

function detectDirection(src: Range, dest: Range): FillDir {
  if (dest.r1 > src.r1 && dest.r0 === src.r0 && dest.c0 === src.c0 && dest.c1 === src.c1) {
    return 'down';
  }
  if (dest.r0 < src.r0 && dest.r1 === src.r1 && dest.c0 === src.c0 && dest.c1 === src.c1) {
    return 'up';
  }
  if (dest.c1 > src.c1 && dest.c0 === src.c0 && dest.r0 === src.r0 && dest.r1 === src.r1) {
    return 'right';
  }
  if (dest.c0 < src.c0 && dest.c1 === src.c1 && dest.r0 === src.r0 && dest.r1 === src.r1) {
    return 'left';
  }
  // Diagonal or arbitrary — treat as 2D copy/cycle.
  return 'copy';
}

const writeProjected = (
  wb: WorkbookHandle,
  sheet: number,
  row: number,
  col: number,
  projected: ReturnType<SeriesProjection['at']>,
): boolean => {
  if (!projected) return false;
  if (projected.kind === 'number') wb.setNumber({ sheet, row, col }, projected.value);
  else if (projected.kind === 'text') wb.setText({ sheet, row, col }, projected.value);
  else if (projected.kind === 'bool') wb.setBool({ sheet, row, col }, projected.value);
  else if (projected.kind === 'error') wb.setError({ sheet, row, col }, projected.code);
  else if (projected.kind === 'formula') {
    const target = { sheet, row, col };
    const shifted = shiftFormulaRefs(
      projected.formula,
      row - projected.source.row,
      col - projected.source.col,
      { crossedRange: 'follow-coordinate' },
    );
    wb.setFormula(target, shifted);
  } else wb.setBlank({ sheet, row, col });
  return true;
};

const cloneFormat = (format: CellFormat): CellFormat => {
  const clone: CellFormat = {
    ...format,
    borders: format.borders ? { ...format.borders } : undefined,
  };
  delete clone.comment;
  delete clone.commentAuthor;
  delete clone.commentVisible;
  return clone;
};

const preserveDestinationComments = (source: CellFormat, destination?: CellFormat): CellFormat => {
  const next = cloneFormat(source);
  if (destination?.comment !== undefined) next.comment = destination.comment;
  if (destination?.commentAuthor !== undefined) next.commentAuthor = destination.commentAuthor;
  if (destination?.commentVisible !== undefined) next.commentVisible = destination.commentVisible;
  return next;
};

const sourceCoordFor = (value: number, start: number, size: number): number =>
  start + ((((value - start) % size) + size) % size);

function applyFillFormats(state: State, store: SpreadsheetStore, src: Range, dest: Range): boolean {
  const srcRows = src.r1 - src.r0 + 1;
  const srcCols = src.c1 - src.c0 + 1;
  let changed = false;
  store.setState((s) => {
    const formats = new Map(s.format.formats);
    for (let r = dest.r0; r <= dest.r1; r += 1) {
      for (let c = dest.c0; c <= dest.c1; c += 1) {
        if (r >= src.r0 && r <= src.r1 && c >= src.c0 && c <= src.c1) continue;
        const source = {
          sheet: src.sheet,
          row: sourceCoordFor(r, src.r0, srcRows),
          col: sourceCoordFor(c, src.c0, srcCols),
        };
        const targetKey = addrKey({ sheet: dest.sheet, row: r, col: c });
        const sourceFormat = state.format.formats.get(addrKey(source));
        const destinationFormat = formats.get(targetKey);
        if (sourceFormat) {
          formats.set(targetKey, preserveDestinationComments(sourceFormat, destinationFormat));
        } else {
          const preservedComments = destinationFormat
            ? preserveDestinationComments({}, destinationFormat)
            : null;
          if (
            preservedComments &&
            (preservedComments.comment !== undefined ||
              preservedComments.commentAuthor !== undefined)
          )
            formats.set(targetKey, preservedComments);
          else formats.delete(targetKey);
        }
        changed = true;
      }
    }
    return changed ? { ...s, format: { ...s.format, formats } } : s;
  });
  return changed;
}

export type FillFormattingMode = 'with' | 'without' | 'only';

export interface FillOptions {
  /** Bypass series detection and tile the source verbatim (Ctrl-drag). */
  copyOnly?: boolean;
  /** Spreadsheet Auto Fill option for including, suppressing, or only copying format. */
  formatting?: FillFormattingMode;
  /** Explicit date-series Auto Fill option. */
  dateUnit?: DateFillUnit;
  /** Fill Series Auto Fill option: a lone number steps by one instead of repeating. */
  series?: boolean;
  /** Growth trend: numeric seeds extend along an exponential fit. */
  growth?: boolean;
  /** Required when `formatting` should write cell formats. */
  store?: SpreadsheetStore;
}

/**
 * Fill the cells in `dest` (which contains `src` as a sub-rect) by projecting
 * the source range outward. Returns true if the fill produced any writes.
 *
 * Formula references are shifted from each source cell to its destination. For
 * pure values, the series detector follows Excel's linear / increment / copy
 * behavior.
 */
export function fillRange(
  state: State,
  wb: WorkbookHandle,
  src: Range,
  dest: Range,
  opts?: FillOptions,
): boolean {
  return wb.withBatchedRecalc(() => applyFillRange(state, wb, src, dest, opts));
}

/** Fill is an all-or-nothing cell operation when a protected destination or a
 * merged destination is involved. Do this check before the first engine write
 * so an invalid selection cannot leave a partially filled range behind. The
 * pointer interaction explicitly unmerges its drag destination first; direct
 * command/ribbon callers preserve the merge and refuse the operation. */
const fillDestinationWritable = (state: State, src: Range, dest: Range): boolean => {
  if (src.sheet !== dest.sheet) return false;
  for (let row = dest.r0; row <= dest.r1; row += 1) {
    for (let col = dest.c0; col <= dest.c1; col += 1) {
      if (row >= src.r0 && row <= src.r1 && col >= src.c0 && col <= src.c1) continue;
      const addr = { sheet: dest.sheet, row, col };
      if (!isCellWritable(state, addr)) return false;
      const mergeAnchor = state.merges.byCell.get(addrKey(addr)) ?? addrKey(addr);
      const merge = mergeAnchor ? state.merges.byAnchor.get(mergeAnchor) : undefined;
      if (merge && rangesIntersect(merge, dest)) return false;
    }
  }
  return true;
};

function applyFillRange(
  state: State,
  wb: WorkbookHandle,
  src: Range,
  dest: Range,
  opts?: FillOptions,
): boolean {
  if (dest.r0 === src.r0 && dest.r1 === src.r1 && dest.c0 === src.c0 && dest.c1 === src.c1) {
    return false;
  }
  if (rangeArea(src) > MAX_FILL_RANGE_CELLS || rangeArea(dest) > MAX_FILL_RANGE_CELLS) {
    return false;
  }
  if (!fillDestinationWritable(state, src, dest)) return false;
  if (blockDataTableEdit(wb, fillOutputRange(src, dest))) return false;
  const dir = opts?.copyOnly ? 'copy' : detectDirection(src, dest);
  const sheet = src.sheet;
  const source = readSource(state, src);
  const series = {
    locale: inputLocaleForWorkbook(wb),
    userLists: userCustomLists(opts?.store),
    date1904: state.ui.date1904 === true,
    dateUnit: opts?.dateUnit,
    series: opts?.series,
    growth: opts?.growth,
  };
  const writeValues = opts?.formatting !== 'only';
  const writeFormats = opts?.store && opts.formatting !== 'without';
  let wroteValues = false;

  if (dir === 'down' || dir === 'up') {
    // Fill column-by-column. Each column gets its own projection.
    const cols = src.c1 - src.c0 + 1;
    for (let c = 0; c < cols; c += 1) {
      const line: SourceCell[] = source.map((row) => row[c] as SourceCell);
      const proj = buildProjection(line, { ...series, sign: 1 });
      if (dir === 'down') {
        const ext = dest.r1 - src.r1;
        for (let i = 1; i <= ext; i += 1) {
          const destRow = src.r1 + i;
          const destCol = src.c0 + c;
          if (rowHiddenByFilter(state, sheet, destRow)) continue;
          if (writeValues && writeProjected(wb, sheet, destRow, destCol, proj.at(i)))
            wroteValues = true;
        }
      } else {
        // Up: extension index 1 is the row just above src.r0.
        const ext = src.r0 - dest.r0;
        const reversed = [...line].reverse();
        const projUp = buildProjection(reversed, { ...series, sign: -1 });
        for (let i = 1; i <= ext; i += 1) {
          const destRow = src.r0 - i;
          const destCol = src.c0 + c;
          if (rowHiddenByFilter(state, sheet, destRow)) continue;
          if (writeValues && writeProjected(wb, sheet, destRow, destCol, projUp.at(i)))
            wroteValues = true;
        }
      }
    }
    const wroteFormats = writeFormats
      ? applyFillFormats(state, opts.store as SpreadsheetStore, src, dest)
      : false;
    return wroteValues || wroteFormats;
  }

  if (dir === 'right' || dir === 'left') {
    const rows = src.r1 - src.r0 + 1;
    for (let r = 0; r < rows; r += 1) {
      const line: SourceCell[] = source[r] ?? [];
      const proj = buildProjection(line, { ...series, sign: 1 });
      if (dir === 'right') {
        const ext = dest.c1 - src.c1;
        for (let i = 1; i <= ext; i += 1) {
          const destRow = src.r0 + r;
          const destCol = src.c1 + i;
          if (writeValues && writeProjected(wb, sheet, destRow, destCol, proj.at(i)))
            wroteValues = true;
        }
      } else {
        const ext = src.c0 - dest.c0;
        const reversed = [...line].reverse();
        const projLeft = buildProjection(reversed, { ...series, sign: -1 });
        for (let i = 1; i <= ext; i += 1) {
          const destRow = src.r0 + r;
          const destCol = src.c0 - i;
          if (writeValues && writeProjected(wb, sheet, destRow, destCol, projLeft.at(i)))
            wroteValues = true;
        }
      }
    }
    const wroteFormats = writeFormats
      ? applyFillFormats(state, opts.store as SpreadsheetStore, src, dest)
      : false;
    return wroteValues || wroteFormats;
  }

  // 2D / arbitrary: tile source over dest.
  const sR = src.r1 - src.r0 + 1;
  const sC = src.c1 - src.c0 + 1;
  for (let r = dest.r0; r <= dest.r1; r += 1) {
    for (let c = dest.c0; c <= dest.c1; c += 1) {
      if (r >= src.r0 && r <= src.r1 && c >= src.c0 && c <= src.c1) continue; // skip source
      if (rowHiddenByFilter(state, sheet, r)) continue;
      const sr = (((r - src.r0) % sR) + sR) % sR;
      const sc = (((c - src.c0) % sC) + sC) % sC;
      const cell = source[sr]?.[sc];
      if (!writeValues) continue;
      if (writeProjected(wb, sheet, r, c, projectedCell(cell))) wroteValues = true;
    }
  }
  const wroteFormats = writeFormats
    ? applyFillFormats(state, opts.store as SpreadsheetStore, src, dest)
    : false;
  return wroteValues || wroteFormats;
}

/** Text of the value a fill drag's furthest cell would receive, for the fill
 *  handle's tooltip: the first line's projection in the drag direction. Null
 *  for no extension, a 2D tile, or a formula or blank result. */
export function fillLastValue(
  state: State,
  src: Range,
  dest: Range,
  locale: string | undefined,
  userLists: readonly (readonly string[])[] = [],
): string | null {
  if (dest.r0 === src.r0 && dest.r1 === src.r1 && dest.c0 === src.c0 && dest.c1 === src.c1) {
    return null;
  }
  const dir = detectDirection(src, dest);
  if (dir === 'copy') return null;
  const source = readSource(state, src);
  const vertical = dir === 'down' || dir === 'up';
  const line: SourceCell[] = vertical
    ? source.map((row) => row[0] as SourceCell)
    : (source[0] ?? []);
  const forward = dir === 'down' || dir === 'right';
  const ext =
    dir === 'down'
      ? dest.r1 - src.r1
      : dir === 'up'
        ? src.r0 - dest.r0
        : dir === 'right'
          ? dest.c1 - src.c1
          : src.c0 - dest.c0;
  const ctx: ProjectionContext = {
    locale,
    userLists,
    date1904: state.ui.date1904 === true,
    sign: forward ? 1 : -1,
  };
  const projected = buildProjection(forward ? line : [...line].reverse(), ctx).at(ext);
  if (!projected) return null;
  if (projected.kind === 'number') return String(projected.value);
  if (projected.kind === 'text') return projected.value;
  if (projected.kind === 'bool') return formatBoolean(projected.value);
  return null;
}

export interface JustifySelectionDeps {
  store: SpreadsheetStore;
  workbook: WorkbookHandle;
  history: History;
  /** Width in px of a run of text; the canvas measure when absent. */
  measure?: (text: string) => number;
}

const JUSTIFY_FONT = '11pt sans-serif';

const defaultMeasure = (): ((text: string) => number) => {
  const ctx = createAutofitMeasureContext();
  if (ctx) {
    ctx.font = JUSTIFY_FONT;
    return (text) => ctx.measureText(text).width;
  }
  return (text) => text.length * 7;
};

/**
 * Fill > Justify: take the text of the selection and re-flow it down the first column, one
 * line per row, so that each line fits the selection's width. Lines that no longer fit the
 * rows continue below; rows left empty are cleared. One undo step.
 */
export function justifySelection(deps: JustifySelectionDeps): ChangeBatchResult {
  const selected = deps.store.getState().selection.range;
  return fillBatch(deps.workbook, () => (justifyInto(deps) ? normalizeRange(selected) : null));
}

function justifyInto(deps: JustifySelectionDeps): boolean {
  const { store, workbook, history } = deps;
  const state = store.getState();
  const selected = state.selection.range;
  const range: Range = normalizeRange(selected);
  let width = 0;
  for (let col = range.c0; col <= range.c1; col += 1) {
    width += state.layout.colWidths.get(col) ?? state.layout.defaultColWidth;
  }
  const words: string[] = [];
  const textCells: Array<{ row: number; col: number }> = [];
  for (let row = range.r0; row <= range.r1; row += 1) {
    for (let col = range.c0; col <= range.c1; col += 1) {
      const value = workbook.getValue({ sheet: range.sheet, row, col });
      if (value.kind !== 'text') continue;
      textCells.push({ row, col });
      words.push(...value.value.split(/\s+/).filter(Boolean));
    }
  }
  if (words.length === 0) return false;
  const measure = deps.measure ?? defaultMeasure();
  const lines: string[] = [];
  let line = '';
  for (const word of words) {
    const candidate = line === '' ? word : `${line} ${word}`;
    if (line === '' || measure(candidate) <= width) line = candidate;
    else {
      lines.push(line);
      line = word;
    }
  }
  lines.push(line);
  history.transact(() => {
    workbook.withBatchedRecalc(() => {
      for (const cell of textCells) workbook.setBlank({ sheet: range.sheet, ...cell });
      lines.forEach((text, index) => {
        workbook.setText({ sheet: range.sheet, row: range.r0 + index, col: range.c0 }, text);
      });
    });
  });
  mutators.replaceCells(store, workbook.cells(range.sheet));
  return true;
}

export type RibbonFillAction =
  | 'down'
  | 'right'
  | 'up'
  | 'left'
  | 'flash'
  | 'justify'
  | 'series'
  | 'days'
  | 'weekdays'
  | 'months'
  | 'years';

export interface ExecuteRibbonFillActionDeps {
  store: SpreadsheetStore;
  workbook: WorkbookHandle;
  history: History;
  action: RibbonFillAction;
}

const cellValueAsText = (value: ReturnType<WorkbookHandle['getValue']>): string => {
  if (value.kind === 'text') return value.value;
  if (value.kind === 'number') return String(value.value);
  if (value.kind === 'bool') return String(value.value);
  return '';
};

const MAX_FLASH_FILL_ROWS = 100_000;

const flashFillInputCandidates = (
  workbook: WorkbookHandle,
  sheet: number,
  range: Range,
): number[] => {
  const cols = new Set<number>();
  for (const cell of workbook.cells(sheet)) {
    if (cell.addr.row < range.r0 || cell.addr.row > range.r1) continue;
    if (cell.addr.col === range.c0) continue;
    if (cellValueAsText(cell.value).length === 0) continue;
    cols.add(cell.addr.col);
  }
  return [...cols].sort((a, b) => {
    const da = Math.abs(a - range.c0);
    const db = Math.abs(b - range.c0);
    if (da !== db) return da - db;
    const aLeft = a < range.c0;
    const bLeft = b < range.c0;
    if (aLeft !== bLeft) return aLeft ? -1 : 1;
    return a - b;
  });
};

const executeRibbonFlashFill = (
  store: SpreadsheetStore,
  workbook: WorkbookHandle,
  history: History,
  range: Range,
): boolean => {
  if (range.c0 !== range.c1) return false;
  if (range.r1 - range.r0 + 1 > MAX_FLASH_FILL_ROWS) return false;
  const candidates = flashFillInputCandidates(workbook, range.sheet, range);
  for (const inputCol of candidates) {
    const examples: { input: string; output: string }[] = [];
    const pending: { row: number; input: string }[] = [];
    for (let row = range.r0; row <= range.r1; row += 1) {
      const inputValue = workbook.getValue({ sheet: range.sheet, row, col: inputCol });
      const outputValue = workbook.getValue({ sheet: range.sheet, row, col: range.c0 });
      const input = cellValueAsText(inputValue);
      if (input.length === 0) continue;
      if (outputValue.kind === 'text' && outputValue.value.length > 0) {
        examples.push({ input, output: outputValue.value });
      } else if (
        outputValue.kind === 'blank' &&
        isCellWritable(store.getState(), { sheet: range.sheet, row, col: range.c0 })
      ) {
        pending.push({ row, input });
      }
    }
    const pattern = inferFlashFillPattern(examples);
    if (!pattern || pending.length === 0) continue;
    const filled = applyFlashFill(
      pattern,
      pending.map((entry) => entry.input),
    );
    history.transact(() => {
      workbook.withBatchedRecalc(() => {
        pending.forEach((entry, index) => {
          const value = filled[index];
          if (value != null)
            workbook.setText({ sheet: range.sheet, row: entry.row, col: range.c0 }, value);
        });
      });
    });
    mutators.replaceCells(store, workbook.cells(range.sheet));
    return true;
  }
  return false;
};

const DATE_SERIES_ACTIONS = new Set(['days', 'weekdays', 'months', 'years']);

/** A fill as a batch result: `range` is the rectangle `fill` wrote (null when it wrote nothing),
 *  `applied` the cells whose content changed. */
const fillBatch = (wb: WorkbookHandle, fill: () => Range | null): ChangeBatchResult => {
  const { value, changed } = wb.trackChangedCells(fill);
  return value
    ? appliedBatch(changed, value)
    : refusedBatch({
        code: 'invalid',
        reason: 'the fill wrote nothing',
        reasonKey: 'cellsNotFilled',
      });
};

/** Shared "Fill" ribbon split-button action. Covers flash-fill, directional
 *  copy (down/right/up/left), series, and date-series variants, as one batch result. */
export const executeRibbonFillAction = (deps: ExecuteRibbonFillActionDeps): ChangeBatchResult =>
  fillBatch(deps.workbook, () => ribbonFillInto(deps));

/** Run the Fill action; the rectangle it wrote, or null when it changed nothing. */
const ribbonFillInto = (deps: ExecuteRibbonFillActionDeps): Range | null => {
  const { store, workbook, history, action } = deps;
  const selected = store.getState().selection.range;
  let range: Range = normalizeRange(selected);
  if (action === 'flash')
    return executeRibbonFlashFill(store, workbook, history, range) ? range : null;
  if (action === 'justify') return justifyInto({ store, workbook, history }) ? range : null;

  const direction: 'down' | 'right' | 'up' | 'left' =
    action === 'down' || action === 'right' || action === 'up' || action === 'left'
      ? action
      : 'down';
  const singleRow = range.r0 === range.r1;
  if (action === direction) range = fillDirectionRange(range, direction);
  // Over a filtered list the source is the first (last, for Up) row the filter
  // leaves visible. A one-row selection copies the adjacent row even when the
  // filter hides it, as the desktop app does.
  if ((direction === 'down' || direction === 'up') && !singleRow) {
    const visible = rowsVisibleToFilter(store.getState(), range.sheet, range.r0, range.r1);
    const edge = direction === 'down' ? visible[0] : visible[visible.length - 1];
    if (edge !== undefined && visible.length < range.r1 - range.r0 + 1) {
      range = direction === 'down' ? { ...range, r0: edge } : { ...range, r1: edge };
    }
  }
  let src = range;
  if (direction === 'down') src = { ...range, r1: range.r0 };
  else if (direction === 'up') src = { ...range, r0: range.r1 };
  else if (direction === 'right') src = { ...range, c1: range.c0 };
  else src = { ...range, c0: range.c1 };
  if (src.r0 === range.r0 && src.r1 === range.r1 && src.c0 === range.c0 && src.c1 === range.c1)
    return null;

  const isDateSeries = DATE_SERIES_ACTIONS.has(action);
  let changed = false;
  history.transact(() => {
    recordFormatChange(history, store, () => {
      changed = fillRange(store.getState(), workbook, src, range, {
        copyOnly: action === 'down' || action === 'right' || action === 'up' || action === 'left',
        dateUnit: isDateSeries ? (action as 'days' | 'weekdays' | 'months' | 'years') : undefined,
        formatting: 'with',
        store,
      });
    });
  });
  if (changed) mutators.replaceCells(store, workbook.cells(range.sheet));
  return changed ? range : null;
};

export interface FillHandleDeps {
  readonly store: SpreadsheetStore;
  readonly workbook: WorkbookHandle;
  readonly history: History | null;
  readonly src: Range;
  readonly dest: Range;
  readonly copyOnly: boolean;
}

/**
 * The fill-handle drag from `src` into `dest`, as one batch result. Under a host policy the whole
 * destination is authorized as one cell batch; otherwise the merges the destination cuts are
 * unmerged and the fill runs in one undo step.
 */
export function executeFillHandle(deps: FillHandleDeps): ChangeBatchResult {
  const { store, workbook, history, src, dest, copyOnly } = deps;
  const controller = interactionControllerFor(store);
  if (controller?.policy) {
    const result = controller.execute({
      type: 'cellBatch',
      operation: 'fill',
      origin: 'fillHandle',
      changes: restrictedFillChanges(store.getState(), src, dest, copyOnly),
    });
    return result.status === 'applied' ? { ...result, range: dest } : result;
  }
  return fillBatch(workbook, () =>
    transactIn(history, () => {
      // Fill cannot tear merged rectangles apart silently.
      applyUnmerge(store, workbook, history, dest);
      // Re-read the state: the unmerge above changed the merge maps the fill checks.
      const wrote = fillRange(store.getState(), workbook, src, dest, {
        copyOnly,
        formatting: 'with',
        store,
      });
      return wrote ? dest : null;
    }),
  );
}
