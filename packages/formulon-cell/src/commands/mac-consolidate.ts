/** Consolidate by position or by label. */
import { MAX_COL, MAX_ROW } from '../engine/address.js';
import type { CellValue, Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { SpreadsheetInstance } from '../mount/types.js';
import { rangeArea, rangesIntersect } from '../store/selection-geometry.js';
import {
  cellAddresses,
  dataIntent,
  isFiniteNumber,
  MAC_DATA_FUNCTIONS,
  type MacDataFunction,
  parseMacRange,
  subtotalLabel,
} from './mac-data-request.js';
import { failure, type MacDataResult, success } from './mac-data-result.js';

export const MAX_CONSOLIDATE_CELLS = 100_000;
export interface ConsolidateRequest {
  readonly sources: readonly string[];
  readonly destination: string;
  readonly function: MacDataFunction;
  /** Match columns across sources by the labels in each source's top row. */
  readonly topRow?: boolean;
  /** Match rows across sources by the labels in each source's left column. */
  readonly leftColumn?: boolean;
}

export interface ConsolidateSolution {
  readonly destination: Range;
  readonly values: readonly CellValue[];
}

const parseDestination = (
  wb: WorkbookHandle,
  raw: string,
  fallbackSheet: number,
  rows: number,
  cols: number,
): Range | null => {
  const parsed = parseMacRange(wb, raw, fallbackSheet);
  if (!parsed) return null;
  const area = parsed.range;
  if (rangeArea(area) === 1) {
    const r1 = area.r0 + rows - 1;
    const c1 = area.c0 + cols - 1;
    if (r1 > MAX_ROW || c1 > MAX_COL) return null;
    return { sheet: area.sheet, r0: area.r0, c0: area.c0, r1, c1 };
  }
  return area.r1 - area.r0 + 1 === rows && area.c1 - area.c0 + 1 === cols ? area : null;
};

const numericAggregate = (values: readonly CellValue[], fn: MacDataFunction): CellValue => {
  const numbers = values.filter(isFiniteNumber).map((value) => value.value);
  if (fn === 'count') return { kind: 'number', value: numbers.length };
  if (numbers.length === 0) return { kind: 'blank' };
  switch (fn) {
    case 'sum':
      return { kind: 'number', value: numbers.reduce((sum, value) => sum + value, 0) };
    case 'average':
      return {
        kind: 'number',
        value: numbers.reduce((sum, value) => sum + value, 0) / numbers.length,
      };
    case 'min':
      return {
        kind: 'number',
        value: numbers.reduce(
          (minimum, value) => Math.min(minimum, value),
          Number.POSITIVE_INFINITY,
        ),
      };
    case 'max':
      return {
        kind: 'number',
        value: numbers.reduce(
          (maximum, value) => Math.max(maximum, value),
          Number.NEGATIVE_INFINITY,
        ),
      };
  }
};

/** Consolidate that matches columns by top-row label and/or rows by left-column label;
 *  an axis without labels is matched by position. Cells no source reaches stay empty. */
function planLabelledConsolidate(
  instance: SpreadsheetInstance,
  request: ConsolidateRequest,
  sources: readonly Range[],
  fallbackSheet: number,
): MacDataResult<ConsolidateSolution> {
  const wb = instance.workbook;
  const topRow = request.topRow === true;
  const leftColumn = request.leftColumn === true;
  const rowKeys = new Map<string, CellValue>();
  const colKeys = new Map<string, CellValue>();
  const buckets = new Map<string, CellValue[]>();
  const keyOf = (value: CellValue, position: number, labelled: boolean): string | null =>
    labelled ? (value.kind === 'blank' ? null : `t:${subtotalLabel(value)}`) : `p:${position}`;
  let sourceCells = 0;
  for (const range of sources) {
    const r0 = range.r0 + (topRow ? 1 : 0);
    const c0 = range.c0 + (leftColumn ? 1 : 0);
    sourceCells += (range.r1 - range.r0 + 1) * (range.c1 - range.c0 + 1);
    for (let row = r0; row <= range.r1; row += 1) {
      const rowLabel = leftColumn
        ? wb.getValue({ sheet: range.sheet, row, col: range.c0 })
        : ({ kind: 'blank' } as CellValue);
      const rk = keyOf(rowLabel, row - r0, leftColumn);
      if (rk === null) continue;
      if (!rowKeys.has(rk)) rowKeys.set(rk, rowLabel);
      for (let col = c0; col <= range.c1; col += 1) {
        const colLabel = topRow
          ? wb.getValue({ sheet: range.sheet, row: range.r0, col })
          : ({ kind: 'blank' } as CellValue);
        const ck = keyOf(colLabel, col - c0, topRow);
        if (ck === null) continue;
        if (!colKeys.has(ck)) colKeys.set(ck, colLabel);
        const bucketKey = `${rk}\u0000${ck}`;
        const list = buckets.get(bucketKey) ?? [];
        list.push(wb.getValue({ sheet: range.sheet, row, col }));
        buckets.set(bucketKey, list);
      }
    }
  }
  if (sourceCells > MAX_CONSOLIDATE_CELLS) return failure('unsupported', 'areaLimit');
  // Position keys stay in numeric order even when a later source is larger.
  const ordered = (keys: Map<string, CellValue>, labelled: boolean): [string, CellValue][] =>
    labelled ? [...keys] : [...keys].sort((a, b) => Number(a[0].slice(2)) - Number(b[0].slice(2)));
  const rowList = ordered(rowKeys, leftColumn);
  const colList = ordered(colKeys, topRow);
  const rows = rowList.length + (topRow ? 1 : 0);
  const cols = colList.length + (leftColumn ? 1 : 0);
  if (rowList.length === 0 || colList.length === 0) return failure('invalid', 'noSources');
  const destination = parseDestination(wb, request.destination, fallbackSheet, rows, cols);
  if (!destination) return failure('invalid', 'invalidDestination');
  if (sources.some((source) => rangesIntersect(source, destination))) {
    return failure('invalid', 'destinationOverlapsSource');
  }
  const output: CellValue[] = [];
  const blankValue: CellValue = { kind: 'blank' };
  if (topRow) {
    if (leftColumn) output.push(blankValue);
    for (const [, label] of colList) output.push(label);
  }
  for (const [rk, rowLabel] of rowList) {
    if (leftColumn) output.push(rowLabel);
    for (const [ck] of colList) {
      const values = buckets.get(`${rk}\u0000${ck}`);
      output.push(values ? numericAggregate(values, request.function) : blankValue);
    }
  }
  const authorization = dataIntent(
    instance,
    'valueEdit',
    cellAddresses(destination),
    'mac.data.consolidate',
  );
  if (!authorization.allowed) return failure('rejected', 'notEditable', authorization);
  return success({ destination, values: output });
}

/** Position-based Consolidate. The destination must not overlap any source, so
 * a run can never overwrite its own inputs. Unsupported label/link/replace modes are intentionally absent from
 * this operation; the dialog exposes them as disabled affordances. */
export function planMacConsolidate(
  instance: SpreadsheetInstance,
  request: ConsolidateRequest,
): MacDataResult<ConsolidateSolution> {
  const wb = instance.workbook;
  const fallbackSheet = instance.store.getState().data.sheetIndex;
  if (request.sources.length === 0) return failure('invalid', 'noSources');
  if (!MAC_DATA_FUNCTIONS.has(request.function)) {
    return failure('invalid', 'invalidFunction');
  }
  const parsedSources: Range[] = [];
  for (const raw of request.sources) {
    const parsed = parseMacRange(wb, raw, fallbackSheet);
    if (!parsed) return failure('invalid', 'invalidSource');
    parsedSources.push(parsed.range);
  }
  const first = parsedSources[0];
  if (!first) return failure('invalid', 'noSources');
  if (request.topRow || request.leftColumn) {
    return planLabelledConsolidate(instance, request, parsedSources, fallbackSheet);
  }
  const rows = first.r1 - first.r0 + 1;
  const cols = first.c1 - first.c0 + 1;
  const area = rows * cols;
  if (
    area <= 0 ||
    area > MAX_CONSOLIDATE_CELLS ||
    area * parsedSources.length > MAX_CONSOLIDATE_CELLS
  ) {
    return failure('unsupported', 'areaLimit');
  }
  if (
    parsedSources.some(
      (range) => range.r1 - range.r0 + 1 !== rows || range.c1 - range.c0 + 1 !== cols,
    )
  ) {
    return failure('invalid', 'dimensionMismatch');
  }
  const destination = parseDestination(wb, request.destination, fallbackSheet, rows, cols);
  if (!destination) return failure('invalid', 'invalidDestination');
  if (parsedSources.some((source) => rangesIntersect(source, destination))) {
    return failure('invalid', 'destinationOverlapsSource');
  }
  const sourceValues = parsedSources.map((range) => {
    const values: CellValue[] = [];
    for (let row = range.r0; row <= range.r1; row += 1) {
      for (let col = range.c0; col <= range.c1; col += 1) {
        values.push(wb.getValue({ sheet: range.sheet, row, col }));
      }
    }
    return values;
  });
  const output: CellValue[] = [];
  for (let index = 0; index < area; index += 1) {
    output.push(
      numericAggregate(
        sourceValues.map((values) => values[index] ?? { kind: 'blank' }),
        request.function,
      ),
    );
  }
  const outputAddresses = cellAddresses(destination);
  const authorization = dataIntent(instance, 'valueEdit', outputAddresses, 'mac.data.consolidate');
  if (!authorization.allowed) return failure('rejected', 'notEditable', authorization);
  return success({ destination, values: output });
}

export function commitMacConsolidate(
  instance: SpreadsheetInstance,
  _request: ConsolidateRequest,
  solution: ConsolidateSolution,
): MacDataResult<void> {
  const addresses = cellAddresses(solution.destination);
  const result = instance.commands.execute({
    type: 'cellBatch',
    operation: 'valueEdit',
    origin: 'ribbon',
    commandId: 'mac.data.consolidate',
    changes: addresses.map((addr, index) => ({
      addr,
      value: solution.values[index] ?? { kind: 'blank' },
      formula: null,
    })),
  });
  return result.status === 'applied'
    ? success(undefined)
    : failure('rejected', 'writeFailed', result.rejections[0]);
}
