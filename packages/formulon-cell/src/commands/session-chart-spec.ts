/** Builds the target ChartSpec and drives engine chart ops until the chart reaches it. */
import { ChartSeriesDirection as EngineSeriesDirection } from '@libraz/formulon';
import {
  type ChartEngineOp,
  chartAxisId,
  chartSpecFromEngine,
  chartSpecOps,
  withoutSeriesColor,
} from '../charts/engine-adapter.js';
import type { ChartSeriesStyleSpec, ChartSpec } from '../charts/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { EngineChartInfo } from '../engine/workbook-handle-charts.js';
import type { SessionChart } from '../store/store.js';

/** The `ChartSpec` part of a supported chart's projection. */
export const specOf = (chart: SessionChart): ChartSpec => {
  const {
    id: _id,
    sheet: _sheet,
    nativeObjectId: _objectId,
    nativeAnchor: _anchor,
    name: _name,
    source: _source,
    unsupported: _unsupported,
    pivotChart: _pivot,
    data: _data,
    ...spec
  } = chart;
  return spec as ChartSpec;
};

/** Series styles without their own colours, so a palette can take effect. */
const withoutSeriesColors = (
  kind: ChartSpec['kind'],
  styles: readonly ChartSeriesStyleSpec[] | undefined,
): ChartSeriesStyleSpec[] | undefined => styles?.map((style) => withoutSeriesColor(kind, style));

/** `current` with the fields of `patch` replaced. A palette replaces the
 *  explicit series colours it would otherwise lose to; a type change leaves
 *  vary-colours to the engine's default for the new type. */
export const patchedSpec = (current: ChartSpec, patch: Partial<ChartSpec>): ChartSpec => {
  const retyped =
    patch.kind !== undefined && patch.kind !== current.kind && patch.varyColors === undefined;
  const merged: ChartSpec = { ...current, ...patch };
  const { varyColors: _inherited, ...withoutVary } = merged;
  const next: ChartSpec = retyped ? withoutVary : merged;
  return patch.palette !== undefined && patch.seriesStyles === undefined
    ? { ...next, seriesStyles: withoutSeriesColors(next.kind, current.seriesStyles) }
    : next;
};

/** `style` over `base`; a series colour in `style` replaces every colour `base` stores it in. */
const mergeSeriesStyle = (
  kind: ChartSpec['kind'],
  colored: ChartSeriesStyleSpec,
  style: ChartSeriesStyleSpec,
): ChartSeriesStyleSpec => {
  const base = style.fill?.color === undefined ? colored : withoutSeriesColor(kind, colored);
  return {
    ...base,
    ...style,
    ...(base.fill || style.fill ? { fill: { ...base.fill, ...style.fill } } : {}),
    ...(base.line || style.line ? { line: { ...base.line, ...style.line } } : {}),
    ...(base.marker || style.marker ? { marker: { ...base.marker, ...style.marker } } : {}),
  };
};

/** A created chart's target: the fields `spec` sets, laid over what Excel's
 *  template wrote for the rest, axis and legend fields included. */
export const createdSpec = (template: ChartSpec, spec: ChartSpec): ChartSpec => {
  const baseStyles =
    spec.palette === undefined
      ? template.seriesStyles
      : withoutSeriesColors(spec.kind, template.seriesStyles);
  const styles = (baseStyles ?? []).map((base) => {
    const style = spec.seriesStyles?.find((entry) => entry.seriesId === base.seriesId);
    return style ? mergeSeriesStyle(spec.kind, base, style) : base;
  });
  for (const style of spec.seriesStyles ?? []) {
    if (!styles.some((entry) => entry.seriesId === style.seriesId)) styles.push(style);
  }
  // insertChart already split the series as `spec` asks.
  const { seriesDirection: _direction, headerRow: _row, headerColumn: _column, ...settings } = spec;
  const merged: ChartSpec = { ...template, ...settings, seriesStyles: styles };
  return {
    ...merged,
    ...(template.legend || spec.legend ? { legend: { ...template.legend, ...spec.legend } } : {}),
    ...(template.xAxis || spec.xAxis ? { xAxis: { ...template.xAxis, ...spec.xAxis } } : {}),
    ...(template.yAxis || spec.yAxis ? { yAxis: { ...template.yAxis, ...spec.yAxis } } : {}),
  };
};

const runChartOp = (
  wb: WorkbookHandle,
  sheet: number,
  objectId: number,
  info: EngineChartInfo,
  op: ChartEngineOp,
): boolean => {
  switch (op.op) {
    case 'setChartType':
      return wb.setChartType(sheet, objectId, op.plot, op.type, {
        ...(op.barDirection === undefined ? {} : { barDirection: op.barDirection }),
        ...(op.grouping === undefined ? {} : { grouping: op.grouping }),
      });
    case 'setChartSource':
      return wb.setChartSource(
        sheet,
        objectId,
        op.source,
        op.direction,
        op.headerRow,
        op.headerColumn,
      );
    case 'setChartPlot':
      return wb.setChartPlot(sheet, objectId, op.plot, op.patch);
    case 'setChartDisplay':
      return wb.setChartDisplay(sheet, objectId, op.blanksAs, op.plotVisibleOnly);
    case 'setChartTitle':
      return wb.setChartTitle(sheet, objectId, op.title);
    case 'setChartLegend':
      return wb.setChartLegend(sheet, objectId, op.position, op.overlay);
    case 'setChartAxis': {
      const axisId = chartAxisId(info, op.axis);
      return axisId !== null && wb.setChartAxis(sheet, objectId, axisId, op.patch);
    }
    case 'setChartSeries':
      return wb.setChartSeries(sheet, objectId, op.plot, op.seriesIdx, op.patch);
    case 'setChartPoint':
      return wb.setChartPoint(sheet, objectId, op.plot, op.seriesIdx, op.pointIdx, op.patch);
    case 'setChartFilter':
      return wb.setChartFilter(sheet, objectId, op.hiddenSeries, op.hiddenCategories);
  }
};

/**
 * Bring the engine chart to `target`. A type or source change rebuilds the
 * series, so the chart is re-read after one and the rest is diffed again. The
 * split Excel resolves for `auto` and omitted header flags is taken as reached.
 */
export const applyChartSpec = (
  wb: WorkbookHandle,
  sheet: number,
  objectId: number,
  target: ChartSpec,
): boolean => {
  let goal = target;
  const rebuilt = new Set<ChartEngineOp['op']>();
  for (;;) {
    const info = wb.getChart(sheet, objectId);
    const current = info ? chartSpecFromEngine(info, wb.getChartData(sheet, objectId)) : null;
    if (!info || !current) return false;
    let rebuild: ChartEngineOp['op'] | null = null;
    for (const op of chartSpecOps(info, current, goal)) {
      if (op.op === 'setChartType' || op.op === 'setChartSource') {
        // A second rebuild of the same kind means the engine did not reach the goal.
        if (rebuilt.has(op.op)) return false;
        rebuild = op.op;
      }
      if (!runChartOp(wb, sheet, objectId, info, op)) return false;
      if (rebuild) break;
    }
    if (!rebuild) return true;
    rebuilt.add(rebuild);
    if (rebuild === 'setChartSource') {
      const split = wb.getChart(sheet, objectId)?.source;
      if (!split) return false;
      goal = {
        ...goal,
        seriesDirection: split.direction === EngineSeriesDirection.Rows ? 'rows' : 'columns',
        headerRow: split.headerRow,
        headerColumn: split.headerColumn,
      };
    }
  }
};
