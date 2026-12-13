import { addrKey } from '../engine/address.js';
import type { Range } from '../engine/types.js';
import type { State } from '../store/store.js';
import type { SortOrientation } from './sort.js';

const cellKindAt = (state: State, sheet: number, row: number, col: number): string => {
  const cell = state.data.cells.get(addrKey({ sheet, row, col }));
  return cell?.value.kind ?? 'blank';
};

const hasDistinctHeaderFormat = (
  state: State,
  sheet: number,
  headerRow: number,
  dataRow: number,
  col: number,
): boolean => {
  const header = state.format.formats.get(addrKey({ sheet, row: headerRow, col }));
  const data = state.format.formats.get(addrKey({ sheet, row: dataRow, col }));
  if (!header) return false;
  return (
    (header.bold === true && data?.bold !== true) ||
    (header.italic === true && data?.italic !== true) ||
    (header.underline === true && data?.underline !== true) ||
    (header.fill != null && header.fill !== data?.fill)
  );
};

/**
 * Conservative Excel-style header inference for one-click Sort A-Z / Z-A.
 * The old toolbar path treated every multi-row range as headered, which meant
 * plain numeric selections never moved their first row. We only infer a header
 * when the first row looks label-like and differs from the data row below.
 */
export function inferSortHasHeader(
  state: State,
  range: Range,
  orientation: SortOrientation = 'topToBottom',
): boolean {
  // Excel never guesses a header column for a left-to-right sort.
  if (orientation === 'leftToRight') return false;
  if (range.r0 >= range.r1) return false;
  let firstRowText = 0;
  let firstRowNonBlank = 0;
  let comparableColumns = 0;
  let typeMismatch = 0;
  let distinctHeaderFormats = 0;
  let bothText = 0;

  for (let col = range.c0; col <= range.c1; col += 1) {
    const headerKind = cellKindAt(state, range.sheet, range.r0, col);
    if (headerKind !== 'blank') firstRowNonBlank += 1;
    if (headerKind === 'text') firstRowText += 1;

    const dataKind = cellKindAt(state, range.sheet, range.r0 + 1, col);
    if (headerKind !== 'blank' && dataKind !== 'blank') comparableColumns += 1;
    if (headerKind === 'text' && dataKind !== 'blank' && dataKind !== 'text') typeMismatch += 1;
    if (headerKind === 'text' && dataKind === 'text') bothText += 1;
    if (hasDistinctHeaderFormat(state, range.sheet, range.r0, range.r0 + 1, col)) {
      distinctHeaderFormats += 1;
    }
  }

  if (firstRowNonBlank === 0 || firstRowText === 0) return false;
  if (typeMismatch > 0) return true;
  if (distinctHeaderFormats > 0 && firstRowText >= comparableColumns) return true;
  // All-text table with no numeric or format contrast: the spreadsheet's Sort
  // dialog still defaults to "my data has headers", so keep the label row out of
  // the sort rather than mixing it into the data.
  return (
    comparableColumns > 0 && bothText === comparableColumns && firstRowText >= comparableColumns
  );
}
