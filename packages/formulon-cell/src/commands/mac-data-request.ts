/** Request vocabulary shared by the Mac data tools: function set, range parse/format, cell labels. */
import { formatA1Cell, quoteSheetName } from '../engine/address.js';
import { parseRangeRef } from '../engine/range-resolver.js';
import type { Addr, CellValue, Range } from '../engine/types.js';
import { formatBoolean } from '../engine/value.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { SpreadsheetInstance } from '../mount/types.js';

export type MacDataFunction = 'sum' | 'average' | 'count' | 'min' | 'max';

export const MAC_DATA_FUNCTIONS: ReadonlySet<MacDataFunction> = new Set([
  'sum',
  'average',
  'count',
  'min',
  'max',
]);

export interface ParsedMacRange {
  readonly range: Range;
  readonly explicitSheet: boolean;
}

export const isFiniteNumber = (value: CellValue): value is { kind: 'number'; value: number } =>
  value.kind === 'number' && Number.isFinite(value.value);

/** Resolve a user range against the active sheet. `parseRangeRef` intentionally
 * remains the one grammar for A1 references, including quoted sheet names. */
export function parseMacRange(
  wb: WorkbookHandle,
  raw: string,
  fallbackSheet: number,
): ParsedMacRange | null {
  const parsed = parseRangeRef(raw);
  if (!parsed) return null;
  let sheet = fallbackSheet;
  if (parsed.sheetName !== null) {
    sheet = wb.sheetIndexByName(parsed.sheetName) ?? -1;
    if (sheet < 0) return null;
  }
  return {
    explicitSheet: parsed.sheetName !== null,
    range: {
      sheet,
      r0: parsed.r0,
      c0: parsed.c0,
      r1: parsed.r1,
      c1: parsed.c1,
    },
  };
}

export const cellAddresses = (range: Range): Addr[] => {
  const out: Addr[] = [];
  for (let row = range.r0; row <= range.r1; row += 1) {
    for (let col = range.c0; col <= range.c1; col += 1) {
      out.push({ sheet: range.sheet, row, col });
    }
  }
  return out;
};

export const dataIntent = (
  instance: SpreadsheetInstance,
  operation: 'valueEdit' | 'formulaEdit',
  cells: readonly Addr[],
  commandId: string,
) =>
  instance.commands.canExecute({
    operation,
    origin: 'ribbon',
    commandId,
    effects: [{ kind: 'cells', cells, includesFormula: operation === 'formulaEdit' }],
  });

export const subtotalLabel = (value: CellValue): string => {
  if (value.kind === 'blank') return '';
  if (value.kind === 'number') return String(value.value);
  if (value.kind === 'bool') return formatBoolean(value.value);
  if (value.kind === 'text') return value.value;
  return value.text;
};

export function formatMacCellAddress(addr: Addr): string {
  return formatA1Cell(addr.row, addr.col);
}

export function formatMacRangeAddress(wb: WorkbookHandle, range: Range): string {
  const sheet = wb.sheetName(range.sheet);
  const prefix = `${quoteSheetName(sheet)}!`;
  const first = formatMacCellAddress({ sheet: range.sheet, row: range.r0, col: range.c0 });
  const last = formatMacCellAddress({ sheet: range.sheet, row: range.r1, col: range.c1 });
  return `${prefix}${first === last ? first : `${first}:${last}`}`;
}
