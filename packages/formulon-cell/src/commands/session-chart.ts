import type { ChartSeriesPatch } from '@libraz/formulon';
import {
  chartInsertOptions,
  chartSeriesIdx,
  chartSpecFromEngine,
} from '../charts/engine-adapter.js';
import type { ChartSpec } from '../charts/types.js';
import { syncChartFromEngine } from '../engine/charts-sync.js';
import {
  cellOrigin,
  DUPLICATE_OFFSET_PX,
  placementForAnchor,
  placementForPixels,
  sessionPosition,
} from '../engine/drawing-geometry.js';
import type { EngineDrawingAnchor, Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { writeDrawingOrder } from '../store/drawing-order.js';
import { rangeOfAddr, rangesIntersect, sameRange } from '../store/selection-geometry.js';
import { cloneSessionChart } from '../store/sheet-object-mutators.js';
import {
  mutators,
  type SessionChart,
  type SessionChartKind,
  type SpreadsheetStore,
} from '../store/store.js';
import { formatSheetAbsoluteRange } from '../wrappers/toolbar-a1.js';
import { type History, transactIn } from './history.js';
import type { InteractionOrigin, OperationIntent } from './interaction-policy.js';
import { objectChangeAllowed, objectWrite } from './object-actions.js';
import {
  anchorInputOf,
  anchorPatchOf,
  type ChartPlacement,
  defaultPlacement,
} from './session-chart-placement.js';
import { applyChartSpec, createdSpec, patchedSpec, specOf } from './session-chart-spec.js';
import {
  arrangeDrawing,
  type SessionIllustrationArrangeAction,
  settleDrawingOrder,
} from './session-illustration.js';

export type { ChartPlacement } from './session-chart-placement.js';

export interface ChartMutationAuthorization {
  origin?: InteractionOrigin;
  commandId?: string;
}

export interface CreateSessionChartOptions extends Omit<ChartSpec, 'kind'> {
  /** The workbook the chart is created in. */
  wb: WorkbookHandle;
  kind?: SessionChartKind;
  /** Placement in the engine's units. Omitted, the chart takes Excel's default
   *  frame centred in the visible grid. */
  anchor?: ChartPlacement;
  authorization?: ChartMutationAuthorization;
}

/** Settings to change; `source` re-splits the series from another range and
 *  `anchor` moves or resizes the chart. */
export type SessionChartPatch = Partial<Omit<ChartSpec, 'kind'>> & {
  kind?: SessionChartKind;
  source?: Range;
  anchor?: ChartPlacement;
};

/** The cells of a series to add; each range may lie on any sheet. */
export interface SessionChartSeriesInput {
  /** The cell holding the series name; omitted, the series has none. */
  name?: Range;
  /** The series values: the Y values of a scatter chart. */
  values: Range;
  /** Category labels of a category chart. */
  categories?: Range;
  /** X values of a scatter chart. */
  x?: Range;
}

/** The object change of a chart on `ranges[0].sheet` (the sheet the chart lives on), as the entry
 *  point `authorization` names; `commandId` is the default when it names none. */
const chartIntent = (
  ranges: readonly Range[],
  commandId: string,
  authorization: ChartMutationAuthorization = {},
): OperationIntent => ({
  operation: 'object',
  origin: authorization.origin ?? 'instanceApi',
  commandId: authorization.commandId ?? commandId,
  effects: [{ kind: 'sheet', sheet: ranges[0]?.sheet ?? 0 }],
});

const intentSheet = (intent: OperationIntent): number => {
  const effect = intent.effects[0];
  return effect?.kind === 'sheet' ? effect.sheet : 0;
};

/** Whether protection (Edit objects) and the interaction policy allow `intent`. */
export const canMutateChart = (store: SpreadsheetStore, intent: OperationIntent): boolean =>
  objectChangeAllowed(
    { store, origin: intent.origin, commandId: intent.commandId ?? '' },
    intentSheet(intent),
  );

/** Run a chart change as one authorized object step. */
const writeChart = <T>(
  store: SpreadsheetStore,
  history: History | null,
  intent: OperationIntent,
  refused: T,
  write: () => T,
): T =>
  objectWrite(
    { store, history, origin: intent.origin, commandId: intent.commandId ?? '' },
    intentSheet(intent),
    refused,
    write,
  );

/** The cells a chart occupies for protection and policy: its anchor cell and its data. */
const chartCells = (chart: SessionChart): Range[] => {
  const { fromRow, fromCol } = chart.nativeAnchor;
  const host = { sheet: chart.sheet, r0: fromRow, c0: fromCol, r1: fromRow, c1: fromCol };
  return chart.source ? [host, chart.source] : [host];
};

/** Record a chart change; the authorized write around it replays the undo and redo under its
 *  check. */
const pushChartHistory = (history: History | null, undo: () => void, redo: () => void): void => {
  if (!history || history.isReplaying()) return;
  history.push({ undo, redo });
};

const sourceRef = (wb: WorkbookHandle, range: Range): string =>
  formatSheetAbsoluteRange(wb.sheetName(range.sheet), range);

export type RibbonChartAction = SessionChartKind | 'recommended';

/** Pick a chart kind that fits the selection's shape. One-row selections
 *  default to lines, one-column to bars, narrow categorical lookups to pies,
 *  and everything else to columns. The same rule of thumb is used by every
 *  host (React/Vue/playground) so the "Recommended" toolbar entry feels
 *  identical regardless of framework. */
export function inferRecommendedChartKind(range: Range): SessionChartKind {
  if (range.r0 === range.r1 && range.c1 - range.c0 >= 2) return 'line';
  if (range.c0 === range.c1 && range.r1 - range.r0 >= 2) return 'bar';
  if (range.c1 - range.c0 === 1 && range.r1 - range.r0 <= 6) return 'pie';
  return 'column';
}

export interface CreateRibbonChartFromSelectionOptions {
  store: SpreadsheetStore;
  wb: WorkbookHandle;
  range: Range;
  /** Chart kind or `'recommended'` to auto-pick via [[inferRecommendedChartKind]]. */
  action: RibbonChartAction;
  /** Settings of the new chart beyond its kind, such as a stacked grouping. */
  settings?: Omit<ChartSpec, 'kind'>;
  history?: History | null;
  /** The entry point inserting the chart. */
  authorization?: ChartMutationAuthorization;
}

/** Insert a chart of the selection the way every ribbon host does, and
 *  select it as the spreadsheet does. */
export function createRibbonChartFromSelection({
  store,
  wb,
  range,
  action,
  settings,
  history = null,
  authorization,
}: CreateRibbonChartFromSelectionOptions): SessionChart | null {
  const kind = action === 'recommended' ? inferRecommendedChartKind(range) : action;
  const chart = createSessionChart(store, range, { ...settings, wb, kind, authorization }, history);
  // The overlay showing the chart selects it and names it.
  if (chart) mutators.setSelectedObject(store, { id: chart.id, name: '' });
  return chart;
}

/**
 * Create a chart of `range` in the workbook and project it into the store.
 * Settings the options leave out take the values Excel's template writes; an
 * omitted title is Excel's automatic one and an empty title is none. Returns
 * null, creating nothing, when the engine has no chart support, the sheet is
 * protected, the policy refuses, or the engine rejects a step.
 */
export function createSessionChart(
  store: SpreadsheetStore,
  range: Range,
  options: CreateSessionChartOptions,
  history: History | null = null,
): SessionChart | null {
  const { wb, kind = 'column', anchor, authorization, ...settings } = options;
  if (!wb.capabilities.charts) return null;
  const sheet = range.sheet;
  const placement = { ...defaultPlacement(store), ...anchor };
  const row = placement.row ?? 0;
  const col = placement.col ?? 0;
  const intent = chartIntent(
    [{ sheet, r0: row, c0: col, r1: row, c1: col }, range],
    'chartInsert',
    authorization,
  );
  return writeChart(store, history, intent, null, () => {
    const spec: ChartSpec = { ...settings, kind };
    const objectId = wb.insertChart(sheet, {
      ...chartInsertOptions(spec),
      range: sourceRef(wb, range),
      // Without a title text the template's automatic title stays until the spec is applied;
      // an empty title is none.
      ...(typeof spec.title === 'string' ? { title: spec.title || null } : {}),
      anchor: anchorInputOf(placement),
    });
    if (objectId === null) return null;
    const info = wb.getChart(sheet, objectId);
    const template = info ? chartSpecFromEngine(info, wb.getChartData(sheet, objectId)) : null;
    const snapshot =
      template && applyChartSpec(wb, sheet, objectId, createdSpec(template, spec))
        ? wb.snapshotDrawing(sheet, objectId)
        : null;
    if (!snapshot) {
      wb.removeDrawing(sheet, objectId);
      return null;
    }
    const created = syncChartFromEngine(wb, store, sheet, objectId);
    if (!created) return null;
    mutators.raiseDrawing(store, created.id);
    writeDrawingOrder(wb, store.getState(), sheet);
    const order = store.getState().drawings.order;
    pushChartHistory(
      history,
      () => {
        if (!wb.removeDrawing(sheet, objectId)) throw new Error('chart create undo failed');
        syncChartFromEngine(wb, store, sheet, objectId);
      },
      () => {
        if (wb.restoreDrawing(sheet, snapshot) === null)
          throw new Error('chart create redo failed');
        syncChartFromEngine(wb, store, sheet, objectId, created.id);
        settleDrawingOrder(store, wb, sheet, order);
      },
    );
    return cloneSessionChart(created);
  });
}

export function listSessionCharts(state: {
  charts: { charts: readonly SessionChart[] };
}): readonly SessionChart[] {
  return state.charts.charts.map(cloneSessionChart);
}

export function sessionChartById(
  state: { charts: { charts: readonly SessionChart[] } },
  id: string,
): SessionChart | null {
  const chart = state.charts.charts.find((candidate) => candidate.id === id);
  return chart ? cloneSessionChart(chart) : null;
}

/** Charts whose data range intersects `range`; charts with no single data
 *  range are never included. */
export function sessionChartsForRange(
  state: { charts: { charts: readonly SessionChart[] } },
  range: Range,
): readonly SessionChart[] {
  return state.charts.charts
    .filter((chart) => chart.source !== undefined && rangesIntersect(chart.source, range))
    .map(cloneSessionChart);
}

/**
 * Run `edit` on a chart as one undo step that restores the chart as it was.
 * When `edit` fails the chart is restored at once and null is returned.
 */
const editChart = (
  store: SpreadsheetStore,
  chart: SessionChart,
  history: History | null,
  wb: WorkbookHandle,
  label: string,
  edit: () => boolean,
): SessionChart | null => {
  const { sheet, nativeObjectId } = chart;
  const sync = (): SessionChart | null => syncChartFromEngine(wb, store, sheet, nativeObjectId);
  const before = wb.snapshotDrawing(sheet, nativeObjectId);
  if (!before) return null;
  const after = edit() ? wb.snapshotDrawing(sheet, nativeObjectId) : null;
  if (!after) {
    wb.restoreDrawing(sheet, before);
    sync();
    return null;
  }
  const updated = sync();
  pushChartHistory(
    history,
    () => {
      if (wb.restoreDrawing(sheet, before) === null) throw new Error(`chart ${label} undo failed`);
      sync();
    },
    () => {
      if (wb.restoreDrawing(sheet, after) === null) throw new Error(`chart ${label} redo failed`);
      sync();
    },
  );
  return updated && cloneSessionChart(updated);
};

/** Delete one chart and its projection; Undo restores it under the same id. */
const removeChart = (
  store: SpreadsheetStore,
  chart: SessionChart,
  history: History | null,
  wb: WorkbookHandle,
): boolean => {
  const { sheet, nativeObjectId } = chart;
  const order = store.getState().drawings.order;
  const snapshot = wb.snapshotDrawing(sheet, nativeObjectId);
  if (!snapshot || !wb.removeDrawing(sheet, nativeObjectId)) return false;
  syncChartFromEngine(wb, store, sheet, nativeObjectId);
  pushChartHistory(
    history,
    () => {
      if (wb.restoreDrawing(sheet, snapshot) === null) throw new Error('chart delete undo failed');
      syncChartFromEngine(wb, store, sheet, nativeObjectId, chart.id);
      settleDrawingOrder(store, wb, sheet, order);
    },
    () => {
      if (!wb.removeDrawing(sheet, nativeObjectId)) throw new Error('chart delete redo failed');
      syncChartFromEngine(wb, store, sheet, nativeObjectId);
    },
  );
  return true;
};

/** Delete a chart from the workbook by id. */
export function clearSessionChart(
  store: SpreadsheetStore,
  id: string,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): boolean {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts) return false;
  const intent = chartIntent(chartCells(chart), 'chartDelete', authorization);
  return writeChart(store, history, intent, false, () => {
    return removeChart(store, chart, history, wb);
  });
}

/**
 * Move a chart in its sheet's stacking order across every drawing kind, the way
 * the spreadsheet's arrange commands do. Returns null, changing
 * nothing, when the chart is already there or the change is refused.
 */
export function arrangeSessionChart(
  store: SpreadsheetStore,
  id: string,
  action: SessionIllustrationArrangeAction,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts) return null;
  const intent = chartIntent(chartCells(chart), 'chartArrange', authorization);
  return writeChart(store, history, intent, null, () => {
    const steps = arrangeDrawing(store, chart.sheet, id, action, wb);
    if (!steps) return null;
    pushChartHistory(history, steps.undo, steps.redo);
    return sessionChartById(store.getState(), id);
  });
}

/**
 * Copy a chart on top of its sheet's drawings, offset from the original, the
 * way the spreadsheet's Duplicate does. The copy keeps every setting the
 * engine stores. Returns null, changing nothing, when the change is refused.
 */
export function duplicateSessionChart(
  store: SpreadsheetStore,
  id: string,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts) return null;
  const intent = chartIntent(chartCells(chart), 'chartDuplicate', authorization);
  return writeChart(store, history, intent, null, () => {
    const source = wb.snapshotDrawing(chart.sheet, chart.nativeObjectId);
    if (!source) return null;
    const at = sessionPosition(store, chart.nativeAnchor);
    return placeChartCopy(
      store,
      wb,
      { sheet: chart.sheet, drawing: source, anchor: chart.nativeAnchor },
      { x: at.x + DUPLICATE_OFFSET_PX, y: at.y + DUPLICATE_OFFSET_PX },
      history,
    );
  });
}

/** A chart as copied to the clipboard; it outlives the chart it was taken from. */
export interface ChartClip {
  readonly sheet: number;
  readonly drawing: Uint8Array;
  readonly anchor: EngineDrawingAnchor;
}

/** Copy a chart for a later {@link pasteSessionChart}; null when the engine cannot. */
export function copySessionChart(
  store: SpreadsheetStore,
  id: string,
  wb: WorkbookHandle,
): ChartClip | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts) return null;
  const drawing = wb.snapshotDrawing(chart.sheet, chart.nativeObjectId);
  return drawing ? { sheet: chart.sheet, drawing, anchor: { ...chart.nativeAnchor } } : null;
}

/**
 * Paste a copied chart onto `sheet` with its top-left corner at cell
 * (row, col), as the spreadsheet does, moved by `offset` pixels. Its data stays
 * on the sheet it was copied from. Undo removes the pasted chart.
 */
export function pasteSessionChart(
  store: SpreadsheetStore,
  clip: ChartClip,
  at: { sheet: number; row: number; col: number },
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
  offset: { x: number; y: number } = { x: 0, y: 0 },
): SessionChart | null {
  if (!wb.capabilities.charts) return null;
  const cell = rangeOfAddr(at);
  const intent = chartIntent([cell], 'chartPaste', authorization);
  return writeChart(store, history, intent, null, () => {
    return placeChartCopy(
      store,
      wb,
      { ...clip, sheet: at.sheet },
      offsetPoint(cellOrigin(store, at.row, at.col), offset),
      history,
    );
  });
}

const offsetPoint = (p: { x: number; y: number }, by: { x: number; y: number }) => ({
  x: p.x + by.x,
  y: p.y + by.y,
});

/** Restore `source.drawing` onto its sheet as a new chart with its top-left
 *  corner at `to`, recorded as one undoable step. */
const placeChartCopy = (
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  source: ChartClip,
  to: { x: number; y: number },
  history: History | null,
): SessionChart | null => {
  const { sheet } = source;
  const objectId = wb.restoreDrawing(sheet, source.drawing, { newId: true });
  if (objectId === null) return null;
  const placement = placementForPixels(store, source.anchor, to);
  const snapshot = wb.setDrawingAnchor(sheet, objectId, placement)
    ? wb.snapshotDrawing(sheet, objectId)
    : null;
  if (!snapshot) {
    wb.removeDrawing(sheet, objectId);
    return null;
  }
  const sync = (): SessionChart | null => syncChartFromEngine(wb, store, sheet, objectId);
  const copy = sync();
  if (!copy) return null;
  mutators.raiseDrawing(store, copy.id);
  writeDrawingOrder(wb, store.getState(), sheet);
  const order = store.getState().drawings.order;
  pushChartHistory(
    history,
    () => {
      if (!wb.removeDrawing(sheet, objectId)) throw new Error('chart copy undo failed');
      sync();
    },
    () => {
      if (wb.restoreDrawing(sheet, snapshot) === null) {
        throw new Error('chart copy redo failed');
      }
      syncChartFromEngine(wb, store, sheet, objectId, copy.id);
      settleDrawingOrder(store, wb, sheet, order);
    },
  );
  return cloneSessionChart(copy);
};

/**
 * Change a chart's settings, data range or placement. A pure move or resize
 * re-anchors the chart; any other change is undone by restoring the chart as
 * it was. When the engine rejects a step the chart is restored and null is
 * returned. A chart drawn as a placeholder can only be moved or resized.
 */
export function updateSessionChart(
  store: SpreadsheetStore,
  id: string,
  patch: SessionChartPatch,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts) return null;
  const { source, anchor, ...settings } = patch;
  const intent = chartIntent(
    source ? [...chartCells(chart), source] : chartCells(chart),
    'chartUpdate',
    authorization,
  );
  return writeChart(store, history, intent, null, () => {
    const { sheet, nativeObjectId } = chart;
    const placement = anchor ? anchorPatchOf(store, chart.nativeAnchor, anchor) : null;
    const sync = (): SessionChart | null => syncChartFromEngine(wb, store, sheet, nativeObjectId);

    if (Object.keys(settings).length === 0 && !source) {
      if (!placement) return chart;
      const before = placementForAnchor(store, chart.nativeAnchor);
      if (!wb.setDrawingAnchor(sheet, nativeObjectId, placement)) return null;
      const moved = sync();
      pushChartHistory(
        history,
        () => {
          if (!wb.setDrawingAnchor(sheet, nativeObjectId, before)) {
            throw new Error('chart move undo failed');
          }
          sync();
        },
        () => {
          if (!wb.setDrawingAnchor(sheet, nativeObjectId, placement)) {
            throw new Error('chart move redo failed');
          }
          sync();
        },
      );
      return moved && cloneSessionChart(moved);
    }

    if (chart.kind === 'unsupported') return null;
    const target = patchedSpec(specOf(chart), settings as Partial<ChartSpec>);
    const split = chartInsertOptions(target);
    return editChart(
      store,
      chart,
      history,
      wb,
      'update',
      () =>
        (!placement || wb.setDrawingAnchor(sheet, nativeObjectId, placement)) &&
        (!source ||
          (chart.source !== undefined && sameRange(source, chart.source)) ||
          wb.setChartSource(
            sheet,
            nativeObjectId,
            sourceRef(wb, source),
            split.direction,
            split.headerRow ?? undefined,
            split.headerColumn ?? undefined,
          )) &&
        applyChartSpec(wb, sheet, nativeObjectId, target),
    );
  });
}

/**
 * Append a series to a chart; undo restores the chart as it was. Returns null,
 * changing nothing, when the chart cannot be drawn, the sheet is protected, the
 * policy refuses, or the engine rejects the references.
 */
export function addSessionChartSeries(
  store: SpreadsheetStore,
  id: string,
  series: SessionChartSeriesInput,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts || chart.kind === 'unsupported') return null;
  const { name, values, categories, x } = series;
  const refs = [name, values, categories, x].filter((range) => range !== undefined);
  const intent = chartIntent([...chartCells(chart), ...refs], 'chartUpdate', authorization);
  return writeChart(store, history, intent, null, () => {
    const patch: ChartSeriesPatch =
      chart.kind === 'scatter'
        ? { y: sourceRef(wb, values), ...(x ? { x: sourceRef(wb, x) } : {}) }
        : {
            values: sourceRef(wb, values),
            ...(categories ? { categories: sourceRef(wb, categories) } : {}),
          };
    if (name) patch.name = sourceRef(wb, name);
    const { sheet, nativeObjectId } = chart;
    return editChart(
      store,
      chart,
      history,
      wb,
      'series add',
      () => wb.addChartSeries(sheet, nativeObjectId, 0, patch) !== null,
    );
  });
}

/**
 * Repoint the cells of a series, or with `seriesId` null those of every series
 * (category labels or X values shared by the whole chart); undo restores the
 * chart as it was. Returns null, changing nothing, when there is no such
 * series, the chart cannot be drawn, the sheet is protected, the policy
 * refuses, or the engine rejects the references.
 */
export function setSessionChartSeries(
  store: SpreadsheetStore,
  id: string,
  seriesId: string | null,
  series: Partial<SessionChartSeriesInput>,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  if (!chart || !wb.capabilities.charts || chart.kind === 'unsupported') return null;
  const { sheet, nativeObjectId } = chart;
  const plotSeries = wb.getChart(sheet, nativeObjectId)?.plots[0]?.series ?? [];
  const seriesIdx = seriesId === null ? null : chartSeriesIdx(seriesId);
  if (seriesId !== null && seriesIdx === null) return null;
  const targets =
    seriesIdx === null
      ? plotSeries.map((entry) => entry.seriesId)
      : plotSeries.filter((entry) => entry.seriesId === seriesIdx).map((entry) => entry.seriesId);
  if (targets.length === 0) return null;
  const { name, values, categories, x } = series;
  const refs = [name, values, categories, x].filter((range) => range !== undefined);
  const intent = chartIntent([...chartCells(chart), ...refs], 'chartUpdate', authorization);
  return writeChart(store, history, intent, null, () => {
    const patch: ChartSeriesPatch = {};
    if (name) patch.name = sourceRef(wb, name);
    if (values) patch[chart.kind === 'scatter' ? 'y' : 'values'] = sourceRef(wb, values);
    if (categories && chart.kind !== 'scatter') patch.categories = sourceRef(wb, categories);
    if (x && chart.kind === 'scatter') patch.x = sourceRef(wb, x);
    if (Object.keys(patch).length === 0) return chart;
    return editChart(store, chart, history, wb, 'series edit', () =>
      targets.every((idx) => wb.setChartSeries(sheet, nativeObjectId, 0, idx, patch)),
    );
  });
}

/**
 * Remove the series `seriesId` from a chart; undo restores the chart as it
 * was. A chart keeps its last series: removing it returns null.
 */
export function removeSessionChartSeries(
  store: SpreadsheetStore,
  id: string,
  seriesId: string,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): SessionChart | null {
  const chart = sessionChartById(store.getState(), id);
  const seriesIdx = chartSeriesIdx(seriesId);
  if (!chart || seriesIdx === null || !wb.capabilities.charts || chart.kind === 'unsupported') {
    return null;
  }
  const { sheet, nativeObjectId } = chart;
  const plot = wb.getChart(sheet, nativeObjectId)?.plots[0];
  if (
    !plot ||
    plot.series.length < 2 ||
    !plot.series.some((entry) => entry.seriesId === seriesIdx)
  ) {
    return null;
  }
  const intent = chartIntent(chartCells(chart), 'chartUpdate', authorization);
  return writeChart(store, history, intent, null, () => {
    return editChart(store, chart, history, wb, 'series remove', () =>
      wb.removeChartSeries(sheet, nativeObjectId, 0, seriesIdx),
    );
  });
}

/** Delete every chart whose data range intersects `range`, as one undo step. */
export function clearSessionChartsInRange(
  store: SpreadsheetStore,
  range: Range,
  history: History | null,
  wb: WorkbookHandle,
  authorization: ChartMutationAuthorization = {},
): number {
  const charts = sessionChartsForRange(store.getState(), range);
  if (charts.length === 0 || !wb.capabilities.charts) return 0;
  const intent = chartIntent(charts.flatMap(chartCells), 'chartDelete', authorization);
  return writeChart(store, history, intent, 0, () => {
    return transactIn(history, () => {
      let count = 0;
      for (const chart of charts) {
        if (removeChart(store, chart, history, wb)) count += 1;
      }
      return count;
    });
  });
}
