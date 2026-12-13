import { addrKey } from '../engine/address.js';
import { createProfileTextSemantics, localeForWorkbook } from '../engine/profile-text-semantics.js';
import type { Addr, CellValue, Range } from '../engine/types.js';
import { writeCell } from '../engine/value.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { isSingleCell, rangeArea, rangesIntersect } from '../store/selection-geometry.js';
import {
  type CellFormat,
  type FilterSortKey,
  mutators,
  type SpreadsheetStore,
  type State,
} from '../store/store.js';
import type { ConditionalIconRef } from '../store/types/conditional-rule.js';
import { type AuthorizedIntentFactory, authorizedWrite } from './authorized-write.js';
import { recordCommentChange } from './comment.js';
import { DEFAULT_COMMENT_AUTHOR } from './comment-author.js';
import { allCustomLists } from './custom-lists.js';
import { blockDataTableEdit } from './data-table-guard.js';
import { filterRangeForSort, inferAutoFilterRange, setFilterSort } from './filter.js';
import { normalizeColorKey } from './filter-colors.js';
import { filterRangeAt } from './filter-ranges.js';
import { shiftFormulaRefs } from './formula-refs.js';
import type { History } from './history.js';
import type { InteractionOrigin } from './interaction-policy.js';
import { isCellWritable, warnProtected } from './protection.js';
import { recordFormatChange } from './slice-history.js';
import { inferSortHasHeader } from './sort-header.js';
import {
  type CellSortKey,
  compareSortKeys,
  normalizedSortKeys,
  sortKeyForCell,
} from './sort-keys.js';
import { MAX_NATIVE_UNIQUE_ROWS, nativeSortPermutation, nativeUniqueRows } from './sort-native.js';

export { inferSortHasHeader } from './sort-header.js';

/** Spreadsheet parity: refuse to sort when the range intersects any merge —
 *  rearranging rows would tear the merged rectangle apart. */
const rangeIntersectsMerges = (state: State, range: Range): boolean =>
  [...state.merges.byAnchor.values()].some((m) => rangesIntersect(m, range));

const ensureWritableRange = (state: State, range: Range): boolean => {
  for (let r = range.r0; r <= range.r1; r += 1) {
    for (let c = range.c0; c <= range.c1; c += 1) {
      const addr = { sheet: range.sheet, row: r, col: c };
      if (!isCellWritable(state, addr)) {
        warnProtected(addr);
        return false;
      }
    }
  }
  return true;
};

const writeCellSnapshot = (
  wb: WorkbookHandle,
  addr: Addr,
  cell: { value: CellValue; formula: string | null } | null,
  sourceRow = addr.row,
  sourceCol = addr.col,
): void => {
  if (!cell) {
    wb.setBlank(addr);
    return;
  }
  const formula = cell.formula
    ? shiftFormulaRefs(cell.formula, addr.row - sourceRow, addr.col - sourceCol)
    : null;
  writeCell(wb, addr, cell.value, formula);
};

export type SortDirection = 'asc' | 'desc';

export type SortOrientation = 'topToBottom' | 'leftToRight';

export interface SortKey {
  /** Column to sort by, in absolute sheet coords. Must lie within `range`.
   *  For `orientation: 'leftToRight'` this is the key row instead. */
  byCol: number;
  direction: SortDirection;
  /** Sort by values by default, or by cell/font color or conditional formatting icon. */
  sortOn?: 'value' | 'cellColor' | 'fontColor' | 'cellIcon' | 'customList';
  /** Target color for color sorts. Matching rows sort first for asc, last for desc. */
  color?: string;
  /** Target icon for icon sorts, matched as the color is. */
  icon?: ConditionalIconRef;
  /** Custom list order for `sortOn: "customList"`. Built-in lists are used when omitted. */
  customList?: readonly string[];
}

export interface SortOptions {
  /** Column to sort by, in absolute sheet coords. Must lie within `range`. */
  byCol: number;
  direction: SortDirection;
  /** Additional Excel-style sort levels. When present, these keys are applied
   *  in order and `byCol`/`direction` are used only as a fallback. */
  keys?: readonly SortKey[];
  /** When true, the first row is treated as a header and not moved. Ignored
   *  for `leftToRight`, which never keeps a header column. */
  hasHeader?: boolean;
  /** `leftToRight` sorts columns by the key row(s) named in `byCol`.
   *  Defaults to `topToBottom`. */
  orientation?: SortOrientation;
  /** Case-sensitive text order: lower case sorts before upper case among
   *  otherwise equal text (reversed for descending). Defaults to false. */
  matchCase?: boolean;
}

export interface RemoveDuplicatesOptions {
  /** Absolute sheet columns to compare. Defaults to every column in `range`. */
  columns?: readonly number[];
  /** When true, the first row is preserved and not compared as data. */
  hasHeader?: boolean;
}

/** What Remove Duplicates did: how many data rows it removed and how many unique rows remain, or
 *  why it refused to run. */
export type RemoveDuplicatesResult =
  | { ok: true; removed: number; remaining: number }
  | { ok: false; reason: 'too-large' | 'merged-cells' | 'protected' | 'engine-failed' };

const cloneFormat = (fmt: CellFormat | undefined): CellFormat | undefined =>
  fmt ? { ...fmt } : undefined;

/** Bring native-only notes into the format snapshot before sorting. A workbook
 * can be edited through the engine API before the UI store is hydrated; those
 * notes still have to move with their rows and participate in history. */
const hydrateSortComments = (
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  range: Range,
  startRow: number,
): State => {
  if (!wb.capabilities.comments) return store.getState();
  const comments = wb.capabilities.commentsEnumerable
    ? wb.getComments(range.sheet)
    : Array.from(wb.cells(range.sheet)).flatMap((entry) => {
        const comment = wb.getComment(range.sheet, entry.addr.row, entry.addr.col);
        return comment
          ? [
              {
                row: entry.addr.row,
                col: entry.addr.col,
                author: comment.author,
                text: comment.text,
                ...(comment.visible ? { visible: true as const } : {}),
              },
            ]
          : [];
      });
  const inRange = comments.filter(
    (comment) =>
      comment.row >= startRow &&
      comment.row <= range.r1 &&
      comment.col >= range.c0 &&
      comment.col <= range.c1,
  );
  if (inRange.length === 0) return store.getState();
  const current = store.getState();
  const formats = new Map(current.format.formats);
  let changed = false;
  for (const comment of inRange) {
    const key = addrKey({ sheet: range.sheet, row: comment.row, col: comment.col });
    const previous = formats.get(key) ?? {};
    const visible = comment.visible === true;
    if (
      previous.comment === comment.text &&
      previous.commentAuthor === comment.author &&
      (previous.commentVisible === true) === visible
    ) {
      continue;
    }
    const { commentVisible: _visible, ...rest } = previous;
    formats.set(key, {
      ...rest,
      comment: comment.text,
      commentAuthor: comment.author ?? undefined,
      ...(visible ? { commentVisible: true } : {}),
    });
    changed = true;
  }
  if (!changed) return current;
  store.setState((s) => ({ ...s, format: { ...s.format, formats } }));
  return store.getState();
};

const MAX_SORT_CELLS = 100_000;

const sortArea = (range: Range, startRow: number): number =>
  Math.max(0, range.r1 - startRow + 1) * (range.c1 - range.c0 + 1);

const canRewriteExactRange = (range: Range, startRow = range.r0): boolean =>
  sortArea(range, startRow) <= MAX_SORT_CELLS;

interface PlacedFormat {
  addr: Addr;
  format: CellFormat;
}

/** Replace the formats of `affected` with `placed`, keep the engine's comments
 *  in step, and record both as undoable changes. `state` carries the formats
 *  as they were before the rewrite. */
const rewriteRangeFormats = (
  state: State,
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  history: History | null,
  affected: readonly Addr[],
  placed: readonly PlacedFormat[],
): void => {
  const commentTargets = new Map<string, Addr>();
  const rememberComment = (addr: Addr, format: CellFormat | undefined): void => {
    if (typeof format?.comment !== 'string' || format.comment.length === 0) return;
    commentTargets.set(addrKey(addr), addr);
  };
  for (const addr of affected) rememberComment(addr, state.format.formats.get(addrKey(addr)));
  for (const { addr, format } of placed) rememberComment(addr, format);
  const applyFormats = (): void => {
    store.setState((s) => {
      const formats = new Map(s.format.formats);
      for (const addr of affected) formats.delete(addrKey(addr));
      for (const { addr, format } of placed) formats.set(addrKey(addr), format);
      return { ...s, format: { ...s.format, formats } };
    });
    for (const addr of commentTargets.values()) {
      const format = store.getState().format.formats.get(addrKey(addr));
      wb.setCommentEntry(
        addr.sheet,
        addr.row,
        addr.col,
        format?.commentAuthor ?? DEFAULT_COMMENT_AUTHOR,
        format?.comment ?? '',
        format?.commentVisible === true,
      );
    }
  };
  recordFormatChange(history, store, () => {
    recordCommentChange(history, store, wb, [...commentTargets.values()], applyFormats);
  });
};

/** True when `row` is hidden and lies inside an AutoFilter whose columns
 *  overlap `range`, i.e. the filter (not a manual hide) is what hides it. */
const filterHidesRow = (state: State, range: Range, row: number): boolean =>
  state.layout.hiddenRows.has(row) &&
  state.ui.filterRanges.some(
    (f) =>
      f.sheet === range.sheet && row > f.r0 && row <= f.r1 && f.c0 <= range.c1 && f.c1 >= range.c0,
  );

/** The cells a sort of `range` rewrites: everything below a kept header row
 *  (a left-to-right sort keeps none), or null when nothing is left to sort. */
export const sortedDataRange = (range: Range, opts: SortOptions): Range | null => {
  const horizontal = opts.orientation === 'leftToRight';
  if (horizontal || !opts.hasHeader) return { ...range };
  return range.r0 + 1 > range.r1 ? null : { ...range, r0: range.r0 + 1 };
};

/** The intents of a sort that rewrites `dataRange`. */
export const sortIntents =
  (dataRange: Range, commandId: string): AuthorizedIntentFactory =>
  (origin) => [
    { operation: 'sort', origin, commandId, effects: [{ kind: 'range', range: { ...dataRange } }] },
  ];

/** Sort the rows of `range` in place by the values in `byCol`. Writes the
 *  resulting cells back through `wb`. Ascending value order is number, text,
 *  bool, error, blank; blanks stay last for either direction. */
export function sortRange(
  state: State,
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  range: Range,
  opts: SortOptions,
  history: History | null = null,
): boolean {
  const horizontal = opts.orientation === 'leftToRight';
  const matchCase = opts.matchCase === true;
  // A "line" is one sortable unit: a row, or a column when sorting left to
  // right. `pos` walks across the line.
  const dataRange = sortedDataRange(range, opts);
  if (!dataRange) return false;
  const start = horizontal ? dataRange.c0 : dataRange.r0;
  const last = horizontal ? range.c1 : range.r1;
  const sortKeys = normalizedSortKeys(opts);
  if (sortKeys.length === 0) return false;
  const keyLo = horizontal ? range.r0 : range.c0;
  const keyHi = horizontal ? range.r1 : range.c1;
  if (sortKeys.some((key) => key.byCol < keyLo || key.byCol > keyHi)) return false;
  if (!canRewriteExactRange(dataRange)) return false;
  if (rangeIntersectsMerges(state, range)) return false;
  if (!ensureWritableRange(state, dataRange)) return false;
  if (blockDataTableEdit(wb, dataRange)) return false;

  // Inside an AutoFilter, rows the filter hides keep their place and only the
  // visible rows trade positions among themselves.
  const lines: number[] = [];
  for (let l = start; l <= last; l += 1) {
    if (!horizontal && filterHidesRow(state, range, l)) continue;
    lines.push(l);
  }
  const skipsLines = lines.length !== last - start + 1;

  // A real formulon bundle owns the comparison semantics for formula-driven
  // sorts. Do this before hydrating comments or touching any cell so an
  // unsupported/malformed native result is an atomic no-op. Stub workbooks
  // intentionally use the explicit-locale JS comparator below.
  const nativeBundle =
    !skipsLines && wb.isStub === false && wb.capabilities.arrayFormulaEvaluation === true;
  const nativeOrder = nativeBundle
    ? nativeSortPermutation(
        state,
        wb,
        range,
        start,
        sortKeys,
        horizontal,
        matchCase,
        allCustomLists(store, localeForWorkbook(wb)),
      )
    : null;
  if (nativeBundle && nativeOrder === null) return false;

  state = hydrateSortComments(store, wb, dataRange, horizontal ? range.r0 : start);
  const builtInLists = allCustomLists(store, localeForWorkbook(wb));
  const addrAt = (line: number, pos: number): Addr =>
    horizontal
      ? { sheet: range.sheet, row: pos, col: line }
      : { sheet: range.sheet, row: line, col: pos };
  const posLo = horizontal ? range.r0 : range.c0;
  const posHi = horizontal ? range.r1 : range.c1;

  // Snapshot the lines we'll move, including formula text so we can write it back.
  interface LineSnap {
    cells: Array<{
      value: CellValue;
      formula: string | null;
      pos: number;
      format?: CellFormat;
    }>;
    sortKeys: CellSortKey[];
  }
  const snaps: { line: number; snap: LineSnap }[] = [];
  for (const l of lines) {
    const cells: LineSnap['cells'] = [];
    for (let p = posLo; p <= posHi; p += 1) {
      const key = addrKey(addrAt(l, p));
      const cell = state.data.cells.get(key);
      cells.push({
        value: cell?.value ?? { kind: 'blank' },
        formula: cell?.formula ?? null,
        pos: p,
        format: cloneFormat(state.format.formats.get(key)),
      });
    }
    snaps.push({
      line: l,
      snap: {
        cells,
        sortKeys: sortKeys.map((key) =>
          sortKeyForCell(state, range.sheet, l, key, builtInLists, horizontal),
        ),
      },
    });
  }

  if (nativeOrder) {
    const bySourceIndex = new Map(snaps.map((entry, index) => [entry.line, index]));
    const ordered = nativeOrder.map((sourceIndex) => snaps[sourceIndex - 1]);
    // nativeSortPermutation validates the sequence, but retain a defensive
    // check at this boundary so a future result-shape change still cannot
    // cause a partial write.
    if (ordered.some((entry) => !entry) || bySourceIndex.size !== snaps.length) return false;
    snaps.splice(
      0,
      snaps.length,
      ...ordered.filter((entry): entry is (typeof snaps)[number] => !!entry),
    );
  } else {
    const textSemantics = createProfileTextSemantics(localeForWorkbook(wb));
    snaps.sort((a, b) => {
      for (let i = 0; i < sortKeys.length; i += 1) {
        const result = compareSortKeys(
          a.snap.sortKeys[i] ?? { kind: 'blank' },
          b.snap.sortKeys[i] ?? { kind: 'blank' },
          sortKeys[i]?.direction ?? 'asc',
          textSemantics.compare,
          matchCase,
        );
        if (result !== 0) return result;
      }
      return a.line - b.line;
    });
  }

  // Write back into wb in sorted order.
  wb.withBatchedRecalc(() => {
    for (let i = 0; i < snaps.length; i += 1) {
      const dstLine = lines[i] ?? start + i;
      const entry = snaps[i];
      if (!entry) continue;
      for (const cell of entry.snap.cells) {
        const addr = addrAt(dstLine, cell.pos);
        const from = addrAt(entry.line, cell.pos);
        writeCellSnapshot(wb, addr, cell, from.row, from.col);
      }
    }
  });
  const affected: Addr[] = [];
  for (const l of lines) {
    for (let p = posLo; p <= posHi; p += 1) affected.push(addrAt(l, p));
  }
  const placed: PlacedFormat[] = [];
  for (let i = 0; i < snaps.length; i += 1) {
    const snap = snaps[i]?.snap;
    if (!snap) continue;
    for (const cell of snap.cells) {
      if (!cell.format) continue;
      placed.push({ addr: addrAt(lines[i] ?? start + i, cell.pos), format: cell.format });
    }
  }
  rewriteRangeFormats(state, store, wb, history, affected, placed);
  wb.recalcAuto();
  const filterRange = horizontal
    ? null
    : filterRangeForSort(store.getState(), range, opts.hasHeader === true);
  if (filterRange) {
    const keys = sortKeys.flatMap((key): FilterSortKey[] => {
      const sortOn = key.sortOn ?? 'value';
      if (sortOn === 'value') return [{ byCol: key.byCol, direction: key.direction }];
      if ((sortOn === 'cellColor' || sortOn === 'fontColor') && key.color) {
        return [
          {
            byCol: key.byCol,
            direction: key.direction,
            sortOn,
            color: normalizeColorKey(key.color),
          },
        ];
      }
      if (sortOn === 'cellIcon' && key.icon) {
        return [{ byCol: key.byCol, direction: key.direction, sortOn, icon: { ...key.icon } }];
      }
      if (sortOn === 'customList' && key.customList?.length) {
        return [
          { byCol: key.byCol, direction: key.direction, sortOn, customList: [...key.customList] },
        ];
      }
      return [];
    });
    setFilterSort(store, history, filterRange, keys, wb);
  }
  return true;
}

/** Remove duplicate rows from a range (keeping the first occurrence). */
export function removeDuplicates(
  state: State,
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  range: Range,
  options: RemoveDuplicatesOptions = {},
  history: History | null = null,
): RemoveDuplicatesResult {
  if (rangeArea(range) > MAX_SORT_CELLS) return { ok: false, reason: 'too-large' };
  if (rangeIntersectsMerges(state, range)) return { ok: false, reason: 'merged-cells' };
  if (!ensureWritableRange(state, range)) return { ok: false, reason: 'protected' };
  const columns = (options.columns?.length ? options.columns : undefined)?.filter(
    (col, index, arr) =>
      col >= range.c0 && col <= range.c1 && Number.isInteger(col) && arr.indexOf(col) === index,
  );
  const keyColumns = columns?.length
    ? columns
    : Array.from({ length: range.c1 - range.c0 + 1 }, (_, i) => range.c0 + i);
  const firstDataRow = options.hasHeader ? range.r0 + 1 : range.r0;
  if (firstDataRow > range.r1) return { ok: true, removed: 0, remaining: 0 };
  const nativeBundle = wb.isStub === false && wb.capabilities.arrayFormulaEvaluation === true;
  if (nativeBundle && range.r1 - firstDataRow + 1 > MAX_NATIVE_UNIQUE_ROWS) {
    return { ok: false, reason: 'too-large' };
  }
  const nativeKeep = nativeBundle
    ? nativeUniqueRows(state, wb, range, firstDataRow, keyColumns)
    : null;
  if (nativeBundle && nativeKeep === null) return { ok: false, reason: 'engine-failed' };
  const keep: number[] = options.hasHeader ? [range.r0] : [];
  if (nativeKeep) keep.push(...nativeKeep);
  if (!nativeKeep) {
    const semantics = createProfileTextSemantics(localeForWorkbook(wb));
    const seen = new Set<string>();
    for (let r = firstDataRow; r <= range.r1; r += 1) {
      const sig: string[] = [];
      for (const c of keyColumns) {
        const cell = state.data.cells.get(addrKey({ sheet: range.sheet, row: r, col: c }));
        if (!cell) sig.push('blank:');
        else {
          const v = cell.value;
          if (v.kind === 'number') sig.push(`number:${v.value}`);
          else if (v.kind === 'text') sig.push(`text:${semantics.key(v.value)}`);
          else if (v.kind === 'bool') sig.push(`bool:${v.value ? 1 : 0}`);
          else if (v.kind === 'error') sig.push(`error:${v.code}:${v.text}`);
          else sig.push('blank:');
        }
      }
      const key = JSON.stringify(sig);
      if (seen.has(key)) continue;
      seen.add(key);
      keep.push(r);
    }
  }
  const remaining = keep.length - (options.hasHeader ? 1 : 0);
  if (keep.length === range.r1 - range.r0 + 1) return { ok: true, removed: 0, remaining };

  state = hydrateSortComments(store, wb, range, range.r0);

  // Snapshot kept rows then rewrite from r0.
  interface RowSnap {
    cells: Array<{
      value: CellValue;
      formula: string | null;
      col: number;
      format?: CellFormat;
    } | null>;
  }
  const snaps: RowSnap[] = [];
  for (const r of keep) {
    const cells: RowSnap['cells'] = [];
    for (let c = range.c0; c <= range.c1; c += 1) {
      const key = addrKey({ sheet: range.sheet, row: r, col: c });
      const cell = state.data.cells.get(key);
      cells.push(
        cell
          ? {
              value: cell.value,
              formula: cell.formula,
              col: c,
              format: cloneFormat(state.format.formats.get(key)),
            }
          : null,
      );
    }
    snaps.push({ cells });
  }

  wb.withBatchedRecalc(() => {
    for (let i = 0; i < snaps.length; i += 1) {
      const dstRow = range.r0 + i;
      const snap = snaps[i];
      if (!snap) continue;
      for (let offset = 0; offset < snap.cells.length; offset += 1) {
        const addr = { sheet: range.sheet, row: dstRow, col: range.c0 + offset };
        writeCellSnapshot(wb, addr, snap.cells[offset] ?? null);
      }
    }
  });
  const affected: Addr[] = [];
  for (let r = range.r0; r <= range.r1; r += 1) {
    for (let c = range.c0; c <= range.c1; c += 1)
      affected.push({ sheet: range.sheet, row: r, col: c });
  }
  const placed: PlacedFormat[] = [];
  for (let i = 0; i < snaps.length; i += 1) {
    const cells = snaps[i]?.cells ?? [];
    for (let offset = 0; offset < cells.length; offset += 1) {
      const format = cells[offset]?.format;
      if (!format) continue;
      placed.push({
        addr: { sheet: range.sheet, row: range.r0 + i, col: range.c0 + offset },
        format,
      });
    }
  }
  rewriteRangeFormats(state, store, wb, history, affected, placed);
  // Clear tail rows that were dropped.
  wb.withBatchedRecalc(() => {
    for (let r = range.r0 + snaps.length; r <= range.r1; r += 1) {
      for (let c = range.c0; c <= range.c1; c += 1) {
        wb.setBlank({ sheet: range.sheet, row: r, col: c });
      }
    }
  });
  wb.recalcAuto();
  return { ok: true, removed: range.r1 - range.r0 + 1 - snaps.length, remaining };
}

export interface SortRangeWithHistoryDeps {
  store: SpreadsheetStore;
  workbook: WorkbookHandle;
  history: History;
  range: Range;
  options: SortOptions;
  origin: InteractionOrigin;
  commandId: string;
}

/** Run [[sortRange]] as one authorized history step and refresh the affected
 *  sheet's cells when anything actually moved. Returns whether the sort
 *  changed any data, so callers can short-circuit follow-up side effects. */
export const sortRangeWithHistory = (deps: SortRangeWithHistoryDeps): boolean => {
  const { store, workbook, history, range, options } = deps;
  const dataRange = sortedDataRange(range, options);
  if (!dataRange) return false;
  const state = store.getState();
  const result = authorizedWrite({
    store,
    history,
    intents: sortIntents(dataRange, deps.commandId),
    origin: deps.origin,
    write: () => sortRange(state, store, workbook, range, options, history),
  });
  const ok = result.ok && result.value;
  if (ok) mutators.replaceCells(store, workbook.cells(state.data.sheetIndex));
  return ok;
};

export interface SortActiveColumnAutoOptions {
  store: SpreadsheetStore;
  workbook: WorkbookHandle;
  history: History;
  direction: SortDirection;
  origin: InteractionOrigin;
  commandId: string;
}

/** "Sort A→Z / Z→A" toolbar action. Auto-detects the contiguous range around
 *  the selection, picks header behavior automatically, sorts by the active
 *  cell's column, and refreshes the sheet cells. Returns whether anything
 *  actually changed so the host can skip side effects on a no-op. */
export const sortActiveColumnAuto = (deps: SortActiveColumnAutoOptions): boolean => {
  const { store, workbook, history, direction, origin, commandId } = deps;
  const state = store.getState();
  const sel = state.selection.range;
  const single = isSingleCell(sel);
  // A cell inside an AutoFilter sorts that whole filter, blank rows included,
  // with the filter's first row as the header.
  const filter = single ? filterRangeAt(state, state.selection.active) : null;
  const range = filter ?? inferAutoFilterRange(state);
  return sortRangeWithHistory({
    store,
    workbook,
    history,
    range,
    options: {
      byCol: state.selection.active.col,
      direction,
      hasHeader: filter ? true : inferSortHasHeader(state, range),
    },
    origin,
    commandId,
  });
};
