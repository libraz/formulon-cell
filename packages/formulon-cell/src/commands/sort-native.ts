import { addrKey, colLetter, MAX_COL } from '../engine/address.js';
import type { Addr, CellValue, Range } from '../engine/types.js';
import { fromEngineValue } from '../engine/value.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { State } from '../store/store.js';
import type { SortKey } from './sort.js';
import { compareCaseVariants, sortKeyForCell } from './sort-keys.js';

// Native SORTBY is n log n and remained sub-100ms at 75k rows in the
// bundled-engine probe. Keep a separate row budget so a future engine
// regression cannot synchronously evaluate an unbounded dynamic array.
const MAX_NATIVE_SORT_ROWS = 50_000;
// UNIQUE in the bundled engine grows much faster than SORTBY: 10k rows took
// ~0.3s, 20k ~1.5s, 50k ~7s, and 75k ~23s in the local probe. Mutating
// commands reject the native route above this budget before evaluating.
export const MAX_NATIVE_UNIQUE_ROWS = 20_000;

const absoluteColumnRange = (column: number, firstRow: number, lastRow: number): string => {
  const name = colLetter(column);
  return `$${name}$${firstRow + 1}:$${name}$${lastRow + 1}`;
};

const absoluteRowRange = (row: number, firstCol: number, lastCol: number): string =>
  `$${colLetter(firstCol)}$${row + 1}:$${colLetter(lastCol)}$${row + 1}`;

const numberArray = (values: readonly number[], horizontal: boolean): string =>
  `{${values.join(horizontal ? ',' : ';')}}`;

const nativeEvaluationAnchor = (
  state: State,
  range: Range,
  rows: number,
  cols = 1,
): Addr | null => {
  // evaluateFormulaArray is read-only, but the engine still rejects a spill
  // that would land on a filled cell. Anchor at row 0 in the first run of
  // `cols` columns with nothing in the top `rows` rows; the formula uses only
  // absolute references, so the anchor does not change its meaning.
  const occupied = new Set<number>();
  const prefix = `${range.sheet}:`;
  for (const key of state.data.cells.keys()) {
    if (!key.startsWith(prefix)) continue;
    const [, row, col] = key.split(':');
    if (Number(row) < rows) occupied.add(Number(col));
  }
  let run = 0;
  for (let col = 0; col <= MAX_COL; col += 1) {
    run = occupied.has(col) ? 0 : run + 1;
    if (run === cols) return { sheet: range.sheet, row: 0, col: col - cols + 1 };
  }
  return null;
};

/**
 * Ask the real formulon bundle for the row permutation. Dynamic-array
 * evaluation is read-only, so the temporary SORTBY formula never creates a
 * scratch cell or changes recalc state. The caller must treat a malformed
 * result as a hard failure: a native workbook should not silently fall back
 * to a browser comparator after a native operation was attempted.
 */
export const nativeSortPermutation = (
  state: State,
  wb: WorkbookHandle,
  range: Range,
  start: number,
  sortKeys: readonly SortKey[],
  horizontal: boolean,
  matchCase: boolean,
  lists: readonly (readonly string[])[],
): number[] | null => {
  const last = horizontal ? range.c1 : range.r1;
  const count = last - start + 1;
  if (count <= 0) return [];
  if (count > MAX_NATIVE_SORT_ROWS) return null;

  const builtInLists = lists;
  const byKey = sortKeys.map((key) => {
    const direction = key.direction === 'desc' ? -1 : 1;
    const sortOn = key.sortOn ?? 'value';
    if (sortOn === 'value') {
      const keyRange = horizontal
        ? absoluteRowRange(key.byCol, start, last)
        : absoluteColumnRange(key.byCol, start, last);
      if (!matchCase) return `${keyRange},${direction}`;
      // SORTBY compares text without case; a second key of per-text ranks
      // orders the case variants that tie (lower case first).
      const texts: string[] = [];
      for (let line = start; line <= last; line += 1) {
        const v = sortKeyForCell(state, range.sheet, line, key, builtInLists, horizontal);
        texts.push(v.kind === 'text' ? (v.s ?? '') : '');
      }
      const distinct = [...new Set(texts)].sort(
        (a, b) =>
          (a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0) ||
          compareCaseVariants(a, b),
      );
      const rank = new Map(distinct.map((text, index) => [text, index]));
      const caseRanks = texts.map((text) => rank.get(text) ?? 0);
      return `${keyRange},${direction},${numberArray(caseRanks, horizontal)},${direction}`;
    }
    const ranks: number[] = [];
    for (let line = start; line <= last; line += 1) {
      const sortValue = sortKeyForCell(state, range.sheet, line, key, builtInLists, horizontal);
      if (sortOn === 'cellColor' || sortOn === 'fontColor' || sortOn === 'cellIcon') {
        ranks.push(sortValue.match === true ? 0 : 1);
      } else {
        // Unknown custom-list entries remain after all listed entries in both
        // directions, matching the existing JS path's explicit sentinel.
        ranks.push(sortValue.customIndex ?? sortKeys.length + count);
      }
    }
    return `${numberArray(ranks, horizontal)},${direction}`;
  });
  const sequence = horizontal ? `SEQUENCE(1,${count})` : `SEQUENCE(${count})`;
  const formula = `=SORTBY(${sequence},${byKey.join(',')})`;
  try {
    const anchor = horizontal
      ? nativeEvaluationAnchor(state, range, 1, count)
      : nativeEvaluationAnchor(state, range, count);
    if (!anchor) return null;
    const result = wb.evaluateFormulaArray(anchor, formula);
    const rows = horizontal ? 1 : count;
    const cols = horizontal ? count : 1;
    if (!result || result.length !== rows || result.some((row) => row.length !== cols)) {
      return null;
    }
    const permutation: number[] = [];
    const seen = new Set<number>();
    const flat = horizontal ? (result[0] ?? []) : result.map((row) => row?.[0]);
    if (flat.length !== count) return null;
    for (const raw of flat) {
      if (!raw) return null;
      const value = fromEngineValue(raw);
      if (value.kind !== 'number' || !Number.isInteger(value.value)) return null;
      const index = value.value;
      if (index < 1 || index > count || seen.has(index)) return null;
      seen.add(index);
      permutation.push(index);
    }
    return permutation.length === count ? permutation : null;
  } catch {
    return null;
  }
};

/** Key used only while recovering representatives from a native UNIQUE
 * result. The engine's dynamic-array ABI exposes both a source blank and a
 * numeric zero as numeric zero; keep them in one queue so a repeated native
 * zero can still recover the source rows in first-occurrence order. */
const nativeUniqueValueKey = (value: CellValue): string => {
  switch (value.kind) {
    case 'blank':
      return 'zero-or-blank';
    case 'number':
      return value.value === 0 ? 'zero-or-blank' : `number:${String(value.value)}`;
    case 'text':
      return `text:${value.value}`;
    case 'bool':
      return `bool:${value.value ? '1' : '0'}`;
    case 'error':
      return `error:${value.code}:${value.text}`;
  }
};

const nativeUniqueRowKey = (values: readonly CellValue[]): string =>
  JSON.stringify(values.map((value) => nativeUniqueValueKey(value)));

export const nativeUniqueRows = (
  state: State,
  wb: WorkbookHandle,
  range: Range,
  firstDataRow: number,
  keyColumns: readonly number[],
): number[] | null => {
  const count = range.r1 - firstDataRow + 1;
  if (count <= 0 || keyColumns.length === 0) return [];
  if (count > MAX_NATIVE_UNIQUE_ROWS) return null;
  const startRef = absoluteColumnRange(range.c0, firstDataRow, range.r1);
  const endRef = absoluteColumnRange(range.c1, firstDataRow, range.r1).split(':')[1];
  const sourceRange = `${startRef.split(':')[0]}:${endRef}`;
  const relativeColumns = keyColumns.map((column) => column - range.c0 + 1);
  const keyFormula =
    relativeColumns.length === range.c1 - range.c0 + 1
      ? sourceRange
      : `CHOOSECOLS(${sourceRange},${relativeColumns.join(',')})`;
  try {
    const anchor = nativeEvaluationAnchor(state, range, count, keyColumns.length);
    if (!anchor) return null;
    const result = wb.evaluateFormulaArray(anchor, `=UNIQUE(${keyFormula})`);
    if (!result || result.length < 1 || result.length > count) return null;
    if (result.some((row) => row.length !== keyColumns.length)) return null;
    const uniqueValues = result.map((row) => {
      if (row.length !== keyColumns.length) return null;
      return row.map((value) => fromEngineValue(value));
    });
    if (uniqueValues.some((row): row is null => row === null)) return null;

    const candidates = new Map<string, number[]>();
    for (let row = firstDataRow; row <= range.r1; row += 1) {
      const sourceKey = nativeUniqueRowKey(
        keyColumns.map(
          (column) =>
            state.data.cells.get(addrKey({ sheet: range.sheet, row, col: column }))?.value ??
            ({ kind: 'blank' } as const),
        ),
      );
      const rows = candidates.get(sourceKey);
      if (rows) rows.push(row);
      else candidates.set(sourceKey, [row]);
    }
    const offsets = new Map<string, number>();
    const representativeRows: number[] = [];
    for (const values of uniqueValues) {
      if (!values) return null;
      const outputKey = nativeUniqueRowKey(values);
      const rows = candidates.get(outputKey);
      const offset = offsets.get(outputKey) ?? 0;
      const found = rows?.[offset];
      if (found === undefined) return null;
      offsets.set(outputKey, offset + 1);
      representativeRows.push(found);
    }
    return representativeRows;
  } catch {
    return null;
  }
};
