import { rangeKey } from '../engine/address.js';
import { syncLayoutToEngine } from '../engine/layout-sync.js';
import type { Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { cloneSparklineSlice } from '../store/sparkline-slice.js';
import { splitPosition } from '../store/split-panes.js';
import type {
  ConditionalRule,
  LayoutSlice,
  PageMargins,
  PageSetup,
  SessionIllustration,
  SlicerSpec,
  SparklineSlice,
  SpreadsheetStore,
  State,
} from '../store/store.js';
import type {
  CustomTableStyle,
  PivotTableStyleAssignment,
  TableOverlay,
} from './format-as-table.js';
import type { History } from './history.js';
import { recordSliceChange } from './slice-history-codec.js';

export type { FormatSnapshot } from './slice-history-format.js';
export {
  applyFormatSnapshot,
  captureFormatSnapshot,
  recordAuthorizedFormatChange,
  recordFormatChange,
  recordFormatChangeWithRepeat,
  recordRepeatableFormatChange,
} from './slice-history-format.js';

/* ---------- Snapshot helpers ---------- */

const mapSnapshotKey = <T>(snap: Map<string, T>): string =>
  JSON.stringify([...snap.entries()].sort(([a], [b]) => a.localeCompare(b)));

const sameMapSnapshot = <T>(a: Map<string, T>, b: Map<string, T>): boolean =>
  a.size === b.size && mapSnapshotKey(a) === mapSnapshotKey(b);

const sameJsonSnapshot = <T>(a: readonly T[], b: readonly T[]): boolean =>
  a.length === b.length && JSON.stringify(a) === JSON.stringify(b);

const sameTablesSnapshot = (a: TablesSnapshot, b: TablesSnapshot): boolean =>
  JSON.stringify(a) === JSON.stringify(b);

const cloneTableOverlay = (table: TableOverlay): TableOverlay => ({
  ...table,
  range: { ...table.range },
});

export interface TablesSnapshot {
  tables: TableOverlay[];
  customTableStyles: CustomTableStyle[];
  customPivotTableStyles: CustomTableStyle[];
  pivotTableStyles: PivotTableStyleAssignment[];
}

const cloneCustomTableStyle = (style: CustomTableStyle): CustomTableStyle => ({
  ...style,
  elements: structuredClone(style.elements),
  ...(style.stripeSizes ? { stripeSizes: { ...style.stripeSizes } } : {}),
});
const clonePivotTableStyle = (style: PivotTableStyleAssignment): PivotTableStyleAssignment => ({
  ...style,
});

export function captureTableOverlaysSnapshot(state: State): TablesSnapshot {
  return {
    tables: state.tables.tables.map(cloneTableOverlay),
    customTableStyles: (state.tables.customTableStyles ?? []).map(cloneCustomTableStyle),
    customPivotTableStyles: (state.tables.customPivotTableStyles ?? []).map(cloneCustomTableStyle),
    pivotTableStyles: (state.tables.pivotTableStyles ?? []).map(clonePivotTableStyle),
  };
}

export function applyTableOverlaysSnapshot(
  store: SpreadsheetStore,
  snap: TablesSnapshot | readonly TableOverlay[],
): void {
  const normalized: TablesSnapshot = Array.isArray(snap)
    ? {
        tables: (snap as readonly TableOverlay[]).map(cloneTableOverlay),
        customTableStyles: [],
        customPivotTableStyles: [],
        pivotTableStyles: [],
      }
    : (snap as TablesSnapshot);
  store.setState((s) => ({
    ...s,
    tables: {
      tables: normalized.tables.map(cloneTableOverlay),
      customTableStyles: normalized.customTableStyles.map(cloneCustomTableStyle),
      customPivotTableStyles: normalized.customPivotTableStyles.map(cloneCustomTableStyle),
      pivotTableStyles: normalized.pivotTableStyles.map(clonePivotTableStyle),
    },
  }));
}

export function recordTablesChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureTableOverlaysSnapshot,
    apply: applyTableOverlaysSnapshot,
    same: sameTablesSnapshot,
  });
}

/** Record a table change the engine already made (a row or column edit moves its tables): the
 *  store follows the engine with its sync muted, on the edit and on every replay, so the table
 *  mirror never writes the move a second time. */
export function recordTablesFollowingEngine(
  history: History | null,
  store: SpreadsheetStore,
  wb: Pick<WorkbookHandle, 'withEngineSyncMuted'>,
  mutate: () => void,
): void {
  recordSliceChange(history, store, () => wb.withEngineSyncMuted(mutate), {
    capture: captureTableOverlaysSnapshot,
    apply: (target, snap) => wb.withEngineSyncMuted(() => applyTableOverlaysSnapshot(target, snap)),
    same: sameTablesSnapshot,
  });
}

const cloneSessionIllustration = (item: SessionIllustration): SessionIllustration => ({ ...item });

export function captureIllustrationsSnapshot(state: State): SessionIllustration[] {
  return state.illustrations.illustrations.map(cloneSessionIllustration);
}

export function applyIllustrationsSnapshot(
  store: SpreadsheetStore,
  snap: readonly SessionIllustration[],
): void {
  store.setState((s) => ({
    ...s,
    illustrations: { illustrations: snap.map(cloneSessionIllustration) },
  }));
}

export function recordIllustrationsChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureIllustrationsSnapshot,
    apply: applyIllustrationsSnapshot,
    same: sameJsonSnapshot,
  });
}

export interface LayoutSnapshot {
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  /** Engine-sync input only: freezing is not an undo step, so history neither
   *  compares nor restores these. */
  freezeRows: number;
  freezeCols: number;
  /** Split position in twips while the band is split panes, else null. Engine-sync only. */
  split: { x: number; y: number } | null;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
  defaultRowsHidden: boolean;
  shownRows: Set<number>;
  outlineRows: Map<number, number>;
  outlineCols: Map<number, number>;
  collapsedRows: Set<number>;
  collapsedCols: Set<number>;
  outlineRowGutter: number;
  outlineColGutter: number;
  hiddenSheets: Set<number>;
  veryHiddenSheets: Set<number>;
  sheetTabColors: Map<number, string>;
}

export function captureLayoutSnapshot(state: State): LayoutSnapshot {
  return {
    colWidths: new Map(state.layout.colWidths),
    rowHeights: new Map(state.layout.rowHeights),
    freezeRows: state.layout.freezeRows,
    freezeCols: state.layout.freezeCols,
    split: splitPosition(state),
    hiddenRows: new Set(state.layout.hiddenRows),
    hiddenCols: new Set(state.layout.hiddenCols),
    defaultRowsHidden: state.layout.defaultRowsHidden === true,
    shownRows: new Set(state.layout.shownRows),
    outlineRows: new Map(state.layout.outlineRows),
    outlineCols: new Map(state.layout.outlineCols),
    collapsedRows: new Set(state.layout.collapsedRows),
    collapsedCols: new Set(state.layout.collapsedCols),
    outlineRowGutter: state.layout.outlineRowGutter,
    outlineColGutter: state.layout.outlineColGutter,
    hiddenSheets: new Set(state.layout.hiddenSheets),
    veryHiddenSheets: new Set(state.layout.veryHiddenSheets),
    sheetTabColors: new Map(state.layout.sheetTabColors),
  };
}

export function applyLayoutSnapshot(store: SpreadsheetStore, snap: LayoutSnapshot): void {
  store.setState((s) => ({
    ...s,
    layout: {
      ...s.layout,
      colWidths: new Map(snap.colWidths),
      rowHeights: new Map(snap.rowHeights),
      hiddenRows: new Set(snap.hiddenRows),
      hiddenCols: new Set(snap.hiddenCols),
      defaultRowsHidden: snap.defaultRowsHidden,
      shownRows: new Set(snap.shownRows),
      outlineRows: new Map(snap.outlineRows),
      outlineCols: new Map(snap.outlineCols),
      collapsedRows: new Set(snap.collapsedRows),
      collapsedCols: new Set(snap.collapsedCols),
      outlineRowGutter: snap.outlineRowGutter,
      outlineColGutter: snap.outlineColGutter,
      hiddenSheets: new Set(snap.hiddenSheets),
      veryHiddenSheets: new Set(snap.veryHiddenSheets),
      sheetTabColors: new Map(snap.sheetTabColors),
    } as LayoutSlice,
  }));
}

const sameNumberMap = (a: Map<number, number>, b: Map<number, number>): boolean =>
  a.size === b.size && [...a].every(([key, value]) => b.get(key) === value);

const sameNumberSet = (a: Set<number>, b: Set<number>): boolean =>
  a.size === b.size && [...a].every((value) => b.has(value));

const sameNumberStringMap = (a: Map<number, string>, b: Map<number, string>): boolean =>
  a.size === b.size && [...a].every(([key, value]) => b.get(key) === value);

const sameLayoutSnapshot = (a: LayoutSnapshot, b: LayoutSnapshot): boolean =>
  sameNumberMap(a.colWidths, b.colWidths) &&
  sameNumberMap(a.rowHeights, b.rowHeights) &&
  sameNumberSet(a.hiddenRows, b.hiddenRows) &&
  sameNumberSet(a.hiddenCols, b.hiddenCols) &&
  a.defaultRowsHidden === b.defaultRowsHidden &&
  sameNumberSet(a.shownRows, b.shownRows) &&
  sameNumberMap(a.outlineRows, b.outlineRows) &&
  sameNumberMap(a.outlineCols, b.outlineCols) &&
  sameNumberSet(a.collapsedRows, b.collapsedRows) &&
  sameNumberSet(a.collapsedCols, b.collapsedCols) &&
  a.outlineRowGutter === b.outlineRowGutter &&
  a.outlineColGutter === b.outlineColGutter &&
  sameNumberSet(a.hiddenSheets, b.hiddenSheets) &&
  sameNumberSet(a.veryHiddenSheets, b.veryHiddenSheets) &&
  sameNumberStringMap(a.sheetTabColors, b.sheetTabColors);

export function recordLayoutChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureLayoutSnapshot,
    apply: applyLayoutSnapshot,
    same: sameLayoutSnapshot,
  });
}

const cloneConditionalRule = (rule: ConditionalRule): ConditionalRule => {
  const out = { ...rule, range: { ...rule.range } } as ConditionalRule;
  if ('apply' in out) out.apply = { ...out.apply };
  if ('stops' in out) {
    out.stops = [...out.stops] as [string, string] | [string, string, string];
  }
  return out;
};

export function captureConditionalRulesSnapshot(state: State): ConditionalRule[] {
  return state.conditional.rules.map(cloneConditionalRule);
}

export function applyConditionalRulesSnapshot(
  store: SpreadsheetStore,
  snap: readonly ConditionalRule[],
): void {
  store.setState((s) => ({
    ...s,
    conditional: { rules: snap.map(cloneConditionalRule) },
  }));
}

export function recordConditionalRulesChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureConditionalRulesSnapshot,
    apply: applyConditionalRulesSnapshot,
    same: sameJsonSnapshot,
  });
}

/** Engine-aware layout change. Same semantics as `recordLayoutChange` but
 *  the captured before/after pair is also pushed to the workbook engine for
 *  the active sheet, both at apply time and on every undo/redo replay.
 *  Skipped (including the engine sync) when `wb` is null. The per-method
 *  calls inside `syncLayoutToEngine` short-circuit on each capability flag,
 *  so engines that only support a subset still work. */
export function recordLayoutChangeWithEngine(
  history: History | null,
  store: SpreadsheetStore,
  wb: WorkbookHandle | null,
  mutate: () => void,
): void {
  if (!wb) {
    recordLayoutChange(history, store, mutate);
    return;
  }
  const sheet = store.getState().data.sheetIndex;
  const before = captureLayoutSnapshot(store.getState());
  mutate();
  const after = captureLayoutSnapshot(store.getState());
  if (sameLayoutSnapshot(before, after)) return;
  syncLayoutToEngine(wb, store.getState().layout, sheet, before, after);
  if (!history || history.isReplaying()) return;
  history.push({
    undo: () => {
      applyLayoutSnapshot(store, before);
      syncLayoutToEngine(wb, store.getState().layout, sheet, after, before);
    },
    redo: () => {
      applyLayoutSnapshot(store, after);
      syncLayoutToEngine(wb, store.getState().layout, sheet, before, after);
    },
  });
}

export interface MergesSnapshot {
  byAnchor: Map<string, Range>;
  byCell: Map<string, string>;
}

export function captureMergesSnapshot(state: State): MergesSnapshot {
  return {
    byAnchor: new Map(state.merges.byAnchor),
    byCell: new Map(state.merges.byCell),
  };
}

export function applyMergesSnapshot(store: SpreadsheetStore, snap: MergesSnapshot): void {
  store.setState((s) => ({
    ...s,
    merges: { byAnchor: new Map(snap.byAnchor), byCell: new Map(snap.byCell) },
  }));
}

const sameStringMap = (a: Map<string, string>, b: Map<string, string>): boolean =>
  a.size === b.size && [...a].every(([key, value]) => b.get(key) === value);

const sameRangeMap = (a: Map<string, Range>, b: Map<string, Range>): boolean =>
  a.size === b.size &&
  [...a].every(([key, range]) => {
    const other = b.get(key);
    return other !== undefined && rangeKey(range) === rangeKey(other);
  });

const sameMergesSnapshot = (a: MergesSnapshot, b: MergesSnapshot): boolean =>
  sameRangeMap(a.byAnchor, b.byAnchor) && sameStringMap(a.byCell, b.byCell);

export function recordMergesChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureMergesSnapshot,
    apply: applyMergesSnapshot,
    same: sameMergesSnapshot,
  });
}

/** Engine-aware merges change. Mirrors the post-mutate state into the workbook
 *  via `clearMerges` + per-anchor `addMerge`. Both apply and undo/redo go
 *  through the same path, so the engine snapshot stays in lockstep with the
 *  store. No-op against the engine when `wb` is null or `capabilities.merges`
 *  is off. */
export function recordMergesChangeWithEngine(
  history: History | null,
  store: SpreadsheetStore,
  wb: WorkbookHandle | null,
  sheet: number,
  mutate: () => void,
): void {
  const sync = (snap: MergesSnapshot): void => {
    if (!wb?.capabilities.merges) return;
    wb.engineClearMerges(sheet);
    for (const r of snap.byAnchor.values()) {
      if (r.sheet !== sheet) continue;
      wb.engineAddMerge(sheet, r);
    }
  };
  const before = captureMergesSnapshot(store.getState());
  mutate();
  const after = captureMergesSnapshot(store.getState());
  if (sameMergesSnapshot(before, after)) return;
  sync(after);
  if (!history || history.isReplaying()) return;
  history.push({
    undo: () => {
      applyMergesSnapshot(store, before);
      sync(before);
    },
    redo: () => {
      applyMergesSnapshot(store, after);
      sync(after);
    },
  });
}

export function captureSparklineSnapshot(state: State): SparklineSlice {
  return cloneSparklineSlice(state.sparkline);
}

export function applySparklineSnapshot(store: SpreadsheetStore, snap: SparklineSlice): void {
  store.setState((s) => ({ ...s, sparkline: cloneSparklineSlice(snap) }));
}

const sameSparklineSnapshot = (a: SparklineSlice, b: SparklineSlice): boolean =>
  sameMapSnapshot(a.sparklines, b.sparklines) && sameMapSnapshot(a.groups, b.groups);

export function recordSparklineChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureSparklineSnapshot,
    apply: applySparklineSnapshot,
    same: sameSparklineSnapshot,
  });
}

export function capturePageSetupSnapshot(state: State): Map<number, PageSetup> {
  const out = new Map<number, PageSetup>();
  for (const [k, v] of state.pageSetup.setupBySheet) {
    out.set(k, {
      ...v,
      margins: { ...v.margins },
      printableBounds: v.printableBounds ? { ...v.printableBounds } : undefined,
      manualPageBreakRows: v.manualPageBreakRows ? [...v.manualPageBreakRows] : undefined,
      manualPageBreakCols: v.manualPageBreakCols ? [...v.manualPageBreakCols] : undefined,
    });
  }
  return out;
}

export function applyPageSetupSnapshot(
  store: SpreadsheetStore,
  snap: Map<number, PageSetup>,
): void {
  const next = new Map<number, PageSetup>();
  for (const [k, v] of snap) {
    next.set(k, {
      ...v,
      margins: { ...v.margins },
      printableBounds: v.printableBounds ? { ...v.printableBounds } : undefined,
      manualPageBreakRows: v.manualPageBreakRows ? [...v.manualPageBreakRows] : undefined,
      manualPageBreakCols: v.manualPageBreakCols ? [...v.manualPageBreakCols] : undefined,
    });
  }
  store.setState((s) => ({ ...s, pageSetup: { setupBySheet: next } }));
}

const sameOptionalArray = (a: readonly number[] | undefined, b: readonly number[] | undefined) => {
  if (!a && !b) return true;
  if (!a || !b || a.length !== b.length) return false;
  return a.every((value, index) => value === b[index]);
};

const sameOptionalMargins = (a: PageMargins | undefined, b: PageMargins | undefined): boolean => {
  if (!a && !b) return true;
  if (!a || !b) return false;
  return a.top === b.top && a.right === b.right && a.bottom === b.bottom && a.left === b.left;
};

const samePageSetup = (a: PageSetup, b: PageSetup): boolean =>
  a.orientation === b.orientation &&
  a.paperSize === b.paperSize &&
  a.paperSizeCode === b.paperSizeCode &&
  a.margins.top === b.margins.top &&
  a.margins.right === b.margins.right &&
  a.margins.bottom === b.margins.bottom &&
  a.margins.left === b.margins.left &&
  sameOptionalMargins(a.printableBounds, b.printableBounds) &&
  a.headerMargin === b.headerMargin &&
  a.footerMargin === b.footerMargin &&
  a.centerHorizontally === b.centerHorizontally &&
  a.centerVertically === b.centerVertically &&
  a.headerLeft === b.headerLeft &&
  a.headerCenter === b.headerCenter &&
  a.headerRight === b.headerRight &&
  a.footerLeft === b.footerLeft &&
  a.footerCenter === b.footerCenter &&
  a.footerRight === b.footerRight &&
  a.firstHeaderLeft === b.firstHeaderLeft &&
  a.firstHeaderCenter === b.firstHeaderCenter &&
  a.firstHeaderRight === b.firstHeaderRight &&
  a.firstFooterLeft === b.firstFooterLeft &&
  a.firstFooterCenter === b.firstFooterCenter &&
  a.firstFooterRight === b.firstFooterRight &&
  a.evenHeaderLeft === b.evenHeaderLeft &&
  a.evenHeaderCenter === b.evenHeaderCenter &&
  a.evenHeaderRight === b.evenHeaderRight &&
  a.evenFooterLeft === b.evenFooterLeft &&
  a.evenFooterCenter === b.evenFooterCenter &&
  a.evenFooterRight === b.evenFooterRight &&
  a.differentOddEvenPages === b.differentOddEvenPages &&
  a.differentFirstPage === b.differentFirstPage &&
  a.scaleHeaderFooterWithDocument === b.scaleHeaderFooterWithDocument &&
  a.alignHeaderFooterWithMargins === b.alignHeaderFooterWithMargins &&
  a.printArea === b.printArea &&
  a.printTitleRows === b.printTitleRows &&
  a.printTitleCols === b.printTitleCols &&
  a.fitWidth === b.fitWidth &&
  a.fitHeight === b.fitHeight &&
  sameOptionalArray(a.manualPageBreakRows, b.manualPageBreakRows) &&
  sameOptionalArray(a.manualPageBreakCols, b.manualPageBreakCols) &&
  a.scale === b.scale &&
  a.printQuality === b.printQuality &&
  a.firstPageNumber === b.firstPageNumber &&
  a.showGridlines === b.showGridlines &&
  a.showHeadings === b.showHeadings &&
  a.blackAndWhite === b.blackAndWhite &&
  a.draftQuality === b.draftQuality &&
  a.comments === b.comments &&
  a.cellErrorsAs === b.cellErrorsAs &&
  a.pageOrder === b.pageOrder;

const samePageSetupSnapshot = (a: Map<number, PageSetup>, b: Map<number, PageSetup>): boolean => {
  if (a.size !== b.size) return false;
  for (const [sheet, setup] of a) {
    const other = b.get(sheet);
    if (!other || !samePageSetup(setup, other)) return false;
  }
  return true;
};

/** Run `mutate`, capturing the page-setup slice before and after, pushing one
 *  entry. No-op when `history` is null. */
export function recordPageSetupChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: capturePageSetupSnapshot,
    apply: applyPageSetupSnapshot,
    same: samePageSetupSnapshot,
  });
}

/** Capture a deep-cloned slicer list for undo replay. Each spec is freshly
 *  cloned so future mutators that mutate the `selected` array can't
 *  retroactively pollute a prior snapshot. */
export function captureSlicersSnapshot(state: State): SlicerSpec[] {
  return state.slicers.slicers.map((sp) => ({ ...sp, selected: [...sp.selected] }));
}

export function applySlicersSnapshot(store: SpreadsheetStore, snap: readonly SlicerSpec[]): void {
  store.setState((s) => ({
    ...s,
    slicers: { slicers: snap.map((sp) => ({ ...sp, selected: [...sp.selected] })) },
  }));
}

/** Run `mutate` and push one history entry capturing the slicer-slice
 *  before/after. Use for any add/remove/update/setSelected call that should
 *  be undoable. */
export function recordSlicersChange(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
): void {
  recordSliceChange(history, store, mutate, {
    capture: captureSlicersSnapshot,
    apply: applySlicersSnapshot,
    same: sameJsonSnapshot,
  });
}
