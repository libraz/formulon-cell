import type { StyleElementFormats } from '../engine/table-style-elements.js';
import { defaultTotals } from '../engine/table-totals-defaults.js';
import type { CellValue, Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { rangeArea, rangesIntersect } from '../store/selection-geometry.js';
import { mutators, type SpreadsheetStore } from '../store/store.js';
import { inputLocaleForWorkbook } from './coerce-input.js';
import type { History } from './history.js';
import { sameJsonValue } from './prepared-change.js';
import {
  blockedByProtection,
  isCellWritable,
  TABLE_FIELDS_ALLOWED_ON_PROTECTED_SHEET,
} from './protection.js';
import { recordTablesChange } from './slice-history.js';
import { isTotalRow, tableForCell } from './table-regions.js';
import {
  type CustomTableStyle,
  customPivotTableStyleById,
  customPivotTableStyleId,
  customTableStyleId,
  DEFAULT_TABLE_COLOR,
  galleryStyleElements,
  type TableStyle,
  type TableVariant,
  tableStyleOptionsById,
  tableVariantFromOptions,
} from './table-style-catalog.js';

export type { StripeBands } from './table-regions.js';
export {
  isBandedCol,
  isBandedRow,
  isFirstCol,
  isHeaderRow,
  isLastCol,
  isTotalRow,
  showsHeaderFilterButton,
  tableForCell,
} from './table-regions.js';
export type {
  BuiltinTableStyle,
  CustomTableStyle,
  PivotStyleGallerySection,
  PivotTableStyleAssignment,
  StripeElement,
  StyleGallerySurface,
  TableStyle,
  TableStyleGallerySection,
  TableStyleSwatch,
  TableVariant,
} from './table-style-catalog.js';
export {
  approximateTableStyleElements,
  BUILTIN_TABLE_STYLES,
  currentPivotStyleId,
  currentTableStyleId,
  customPivotTableStyleById,
  customPivotTableStyleId,
  customStyleNameError,
  customTableStyleById,
  customTableStyleId,
  DEFAULT_TABLE_COLOR,
  defaultTableStyleId,
  galleryStyleElements,
  listCustomPivotTableStyles,
  listCustomTableStyles,
  overlayStyleName,
  parseTableStyleName,
  pivotStyleGallerySections,
  pivotTableStyleAssignment,
  sameStyleName,
  tableStyleGallerySections,
  tableStyleName,
  tableStyleOptionsById,
} from './table-style-catalog.js';

export interface CreateCustomTableStyleOptions {
  /** The style's elements; derived from the active table's look when omitted. */
  elements?: StyleElementFormats;
  stripeSizes?: CustomTableStyle['stripeSizes'];
}

/** Totals-row function of a table column; the engine's `ST_TotalsRowFunction`. */
export type TableTotalsFunction =
  | 'none'
  | 'sum'
  | 'min'
  | 'max'
  | 'average'
  | 'count'
  | 'countNums'
  | 'stdDev'
  | 'var'
  | 'custom';

/** Totals-row settings of one table column. `formula` (no leading `=`) is the
 *  `custom` function's formula; `label` shows when the function is `none`. */
export interface TableColumnTotals {
  function: TableTotalsFunction;
  label?: string;
  formula?: string;
}

export interface TableOverlay {
  /** Stable id used by mutators / pointer routing. */
  id: string;
  /** Source of the overlay. Engine overlays are backed by the engine table
   *  `name`; session overlays exist only in the UI (no table-authoring engine). */
  source: 'engine' | 'session';
  /** Engine table name backing an engine overlay. */
  name?: string;
  /** Range covered by the table including the header row and (optionally)
   *  the total row. */
  range: Range;
  style: TableStyle;
  /** Hue for the style. Optional — engine-loaded and pre-gallery overlays
   *  fall back to `DEFAULT_TABLE_COLOR`. */
  color?: string;
  /** Render the first row as a header (bold + tinted). Defaults to true. */
  showHeader: boolean;
  /** Render the last row as a total row (bold + tinted). Defaults to false. */
  showTotal: boolean;
  /** Apply zebra fills to data rows. Defaults to true. */
  banded: boolean;
  /** Emphasize the first column with bold text. Defaults to false. */
  firstCol?: boolean;
  /** Emphasize the last column with bold text. Defaults to false. */
  lastCol?: boolean;
  /** Column stripes of the engine table; carried so a loaded table keeps it. */
  colStripes?: boolean;
  /** Show the header row's filter buttons (the table's AutoFilter). Absent
   *  means on, as a new table has them. */
  filterButton?: boolean;
  /** Totals-row settings by column, left to right; engine overlays only. */
  totals?: readonly TableColumnTotals[];
  /** Exact engine style name (built-in or custom) the look was read from or
   *  written as. Absent means the name derived from `style` and `color`; an
   *  empty string means the table has no style. */
  styleName?: string;
}

export interface FormatAsTableOptions {
  id?: string;
  style?: TableStyle;
  color?: string;
  showHeader?: boolean;
  showTotal?: boolean;
  banded?: boolean;
  firstCol?: boolean;
  lastCol?: boolean;
  styleName?: string;
  /** Name of a new engine-backed table, already checked with `tableNameError`;
   *  defaults to the next free `Table<n>`. */
  name?: string;
  /** Label a new total row carries in its first column; defaults to `Total`. */
  totalsLabel?: string;
  /** When the active engine supports it, back the overlay with an OOXML
   * table. The store mirror of the workbook's attached store creates it. */
  workbook?: WorkbookHandle;
}

export interface TableHeaderInferenceWorkbook {
  getValue(addr: { sheet: number; row: number; col: number }): CellValue;
}

const MAX_TABLE_HEADER_INFERENCE_CELLS = 100_000;

const isNonEmptyTextValue = (value: CellValue): boolean =>
  value.kind === 'text' && value.value.trim().length > 0;

const isNonBlankValue = (value: CellValue): boolean => value.kind !== 'blank';

interface DefaultObjectNames {
  table: string;
  column: string;
  pivot: string;
}

const ENGLISH_NAMES: DefaultObjectNames = { table: 'Table', column: 'Column', pivot: 'PivotTable' };

/** Names a new table, its blank headers and a new PivotTable start with, as the
 *  desktop app in the workbook's language spells them. PivotTable names are
 *  measured for ja only, and the zh-TW table name stays English unmeasured. */
const DEFAULT_NAMES: Record<string, DefaultObjectNames> = {
  'ja-JP': { table: 'テーブル', column: '列', pivot: 'ピボットテーブル' },
  'de-DE': { ...ENGLISH_NAMES, table: 'Tabelle', column: 'Spalte' },
  'fr-FR': { ...ENGLISH_NAMES, table: 'Tableau', column: 'Colonne' },
  'zh-CN': { ...ENGLISH_NAMES, table: '表', column: '列' },
  'zh-TW': { ...ENGLISH_NAMES, column: '欄' },
  'ko-KR': { ...ENGLISH_NAMES, table: '표', column: '열' },
  'th-TH': { ...ENGLISH_NAMES, column: 'คอลัมน์' },
};

export const defaultObjectNames = (wb: WorkbookHandle): DefaultObjectNames =>
  DEFAULT_NAMES[inputLocaleForWorkbook(wb) ?? ''] ?? ENGLISH_NAMES;

/** Unique column names for a table over `range`, from its header row when present. */
export const tableColumns = (
  workbook: Pick<WorkbookHandle, 'getValue'>,
  range: Range,
  hasHeaders: boolean,
  columnLabel: string,
): string[] => {
  const used = new Set<string>();
  const columns: string[] = [];
  for (let col = range.c0; col <= range.c1; col += 1) {
    const value = hasHeaders
      ? workbook.getValue({ sheet: range.sheet, row: range.r0, col })
      : { kind: 'blank' as const };
    const base =
      value.kind === 'text' && value.value.trim()
        ? value.value.trim()
        : `${columnLabel}${col - range.c0 + 1}`;
    let name = base;
    let suffix = 2;
    while (used.has(name.toLocaleLowerCase())) name = `${base}${suffix++}`;
    used.add(name.toLocaleLowerCase());
    columns.push(name);
  }
  return columns;
};

/** The next free default table name (`Table1`, `テーブル1`, …) in the workbook's language. */
export const nextTableName = (
  workbook: WorkbookHandle,
  overlays: readonly TableOverlay[],
): string => {
  const existing = new Set(workbook.getTables().map((table) => table.name.toLocaleLowerCase()));
  for (const overlay of overlays) if (overlay.name) existing.add(overlay.name.toLocaleLowerCase());
  const { table } = defaultObjectNames(workbook);
  let n = 1;
  while (existing.has(`${table}${n}`.toLocaleLowerCase())) n += 1;
  return `${table}${n}`;
};

/** Excel pre-checks "My table has headers" only when the selection looks like
 *  a labelled data range. Keep the heuristic shared across host surfaces. */
export function inferTableHasHeaders(
  workbook: TableHeaderInferenceWorkbook,
  range: Range,
): boolean {
  if (range.r1 <= range.r0) return false;
  if (rangeArea(range) > MAX_TABLE_HEADER_INFERENCE_CELLS) return false;
  let headerTextCount = 0;
  for (let col = range.c0; col <= range.c1; col += 1) {
    const value = workbook.getValue({ sheet: range.sheet, row: range.r0, col });
    if (!isNonEmptyTextValue(value)) return false;
    headerTextCount += 1;
  }
  if (headerTextCount === 0) return false;
  for (let row = range.r0 + 1; row <= range.r1; row += 1) {
    for (let col = range.c0; col <= range.c1; col += 1) {
      if (isNonBlankValue(workbook.getValue({ sheet: range.sheet, row, col }))) return true;
    }
  }
  return false;
}

export type TableOverlayPatch = Partial<
  Pick<
    TableOverlay,
    | 'range'
    | 'style'
    | 'color'
    | 'showHeader'
    | 'showTotal'
    | 'banded'
    | 'firstCol'
    | 'lastCol'
    | 'colStripes'
    | 'filterButton'
    | 'totals'
    | 'styleName'
    | 'name'
  >
>;

/** The stored overlay `written` became, or null when the store dropped or reverted it. The
 *  store mirror may re-read the totals the engine settled on, and the range it gave a table
 *  whose header or total row was flipped (`engineShaped`), which is not a refusal. */
function storedOverlay(
  store: SpreadsheetStore,
  written: TableOverlay,
  engineShaped = false,
): TableOverlay | null {
  const stored = tableOverlayById(store.getState(), written.id);
  if (stored === written) return stored;
  if (!stored) return null;
  const settled = (t: TableOverlay) => ({ ...t, totals: 0, ...(engineShaped ? { range: 0 } : {}) });
  return sameJsonValue(settled(stored), settled(written)) ? stored : null;
}

/** Default factory — keeps the construction site small. */
export function defaultTableOverlay(id: string, range: Range): TableOverlay {
  return {
    id,
    source: 'session',
    range,
    style: 'medium',
    color: DEFAULT_TABLE_COLOR,
    showHeader: true,
    showTotal: false,
    banded: true,
  };
}

/** True when `range` would overlap a table other than `id`; tables cannot overlap. */
const overlapsOtherTable = (store: SpreadsheetStore, id: string, range: Range): boolean =>
  store.getState().tables.tables.some((t) => t.id !== id && rangesIntersect(t.range, range));

function defaultTableId(range: Range): string {
  return `table-${range.sheet}-${range.r0}-${range.c0}-${range.r1}-${range.c1}`;
}

/** Apply a Format-as-Table overlay to `range` and return the stored overlay.
 *  With a table-authoring engine the overlay is engine-backed under a fresh
 *  table name; null over another table or when the engine refused it. */
export function formatAsTable(
  store: SpreadsheetStore,
  range: Range,
  options: FormatAsTableOptions = {},
): TableOverlay | null {
  if (blockedByProtection(store, range.sheet, 'formatAsTable')) return null;
  const { workbook, totalsLabel = 'Total', name, ...overlayOptions } = options;
  if (overlapsOtherTable(store, overlayOptions.id ?? defaultTableId(range), range)) return null;
  const engineBacked = workbook?.capabilities?.tableMutate === true;
  const overlay: TableOverlay = {
    ...defaultTableOverlay(overlayOptions.id ?? defaultTableId(range), range),
    ...overlayOptions,
    id: overlayOptions.id ?? defaultTableId(range),
    source: engineBacked ? 'engine' : 'session',
    ...(engineBacked && workbook
      ? { name: name?.trim() || nextTableName(workbook, store.getState().tables.tables) }
      : {}),
    range,
  };
  // A new total row starts with the desktop defaults, the label in the caller's language.
  if (overlay.showTotal && engineBacked && workbook) {
    overlay.totals = defaultTotals(
      workbook,
      range,
      overlay.showHeader,
      range.c1 - range.c0 + 1,
      totalsLabel,
    );
  }
  mutators.upsertTableOverlay(store, overlay);
  return storedOverlay(store, overlay);
}

export function formatAsTableByStyleId(
  store: SpreadsheetStore,
  range: Range,
  styleId: string,
  color?: string,
  variant: TableVariant = 'banded',
  options: Pick<
    FormatAsTableOptions,
    'showHeader' | 'showTotal' | 'firstCol' | 'lastCol' | 'workbook' | 'totalsLabel' | 'name'
  > = {},
): TableOverlay | null {
  const look = tableStyleOptionsById(store.getState(), styleId, color, variant);
  return look ? formatAsTable(store, range, { ...look, ...options }) : null;
}

/** Elements and stripe sizes for a new custom style: the caller's, else the active table's look. */
function newStyleBody(
  options: CreateCustomTableStyleOptions,
  source: TableOverlay | null | undefined,
): Pick<CustomTableStyle, 'elements' | 'stripeSizes'> {
  const elements =
    options.elements ??
    galleryStyleElements(
      source?.style ?? 'medium',
      source?.color ?? DEFAULT_TABLE_COLOR,
      tableVariantFromOptions({
        banded: source?.banded ?? true,
        firstCol: source?.firstCol ?? false,
      }),
    );
  return { elements, ...(options.stripeSizes ? { stripeSizes: options.stripeSizes } : {}) };
}

export function createTableStyleFromActiveTable(
  store: SpreadsheetStore,
  history: History | null,
  name: string,
  options: CreateCustomTableStyleOptions = {},
): boolean {
  const label = name.trim();
  if (!label) return false;
  recordTablesChange(history, store, () => {
    const state = store.getState();
    const active = state.selection.active;
    const source = tableOverlayAt(state, active.sheet, active.row, active.col);
    mutators.upsertCustomTableStyle(store, {
      id: customTableStyleId(label),
      label,
      ...newStyleBody(options, source),
    });
  });
  return true;
}

/** Adds a custom PivotTable style; like the table path it assigns the style to no PivotTable. */
export function createPivotTableStyleFromActivePivot(
  store: SpreadsheetStore,
  history: History | null,
  name: string,
  options: CreateCustomTableStyleOptions = {},
): boolean {
  const label = name.trim();
  if (!label) return false;
  recordTablesChange(history, store, () => {
    const state = store.getState();
    const activeTable = tableOverlayAt(
      state,
      state.selection.active.sheet,
      state.selection.active.row,
      state.selection.active.col,
    );
    mutators.upsertCustomPivotTableStyle(store, {
      id: customPivotTableStyleId(label),
      label,
      ...newStyleBody(options, activeTable),
    });
  });
  return true;
}

export function applyPivotTableStyleById(
  store: SpreadsheetStore,
  history: History | null,
  pivot: { sheetIndex: number; pivotIndex: number },
  styleId: string,
): boolean {
  if (!customPivotTableStyleById(store.getState(), styleId)) return false;
  recordTablesChange(history, store, () => {
    mutators.upsertPivotTableStyle(store, { ...pivot, styleId });
  });
  return true;
}

export function listTableOverlays(state: {
  tables: { tables: readonly TableOverlay[] };
}): readonly TableOverlay[] {
  return state.tables.tables;
}

export function sessionTableOverlays(state: {
  tables: { tables: readonly TableOverlay[] };
}): readonly TableOverlay[] {
  return state.tables.tables.filter((t) => t.source === 'session');
}

export function engineTableOverlays(state: {
  tables: { tables: readonly TableOverlay[] };
}): readonly TableOverlay[] {
  return state.tables.tables.filter((t) => t.source === 'engine');
}

export function tableOverlayById(
  state: { tables: { tables: readonly TableOverlay[] } },
  id: string,
): TableOverlay | null {
  return state.tables.tables.find((t) => t.id === id) ?? null;
}

export function tableOverlayAt(
  state: { tables: { tables: readonly TableOverlay[] } },
  sheet: number,
  row: number,
  col: number,
): TableOverlay | null {
  return tableForCell(state.tables.tables, sheet, row, col);
}

/** Why a table cannot take `name`: `invalid` for a name the spreadsheet
 *  forbids, `duplicate` for one another table already uses. */
export type TableNameError = 'invalid' | 'duplicate';

const TABLE_NAME_PATTERN = /^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u;
const CELL_REFERENCE_PATTERN = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[RrCc])$/;
const MAX_TABLE_NAME_LENGTH = 255;

/** Check `name` as a new name for table `id`; null when it is acceptable. */
export function tableNameError(
  store: SpreadsheetStore,
  id: string,
  name: string,
): TableNameError | null {
  const trimmed = name.trim();
  if (
    !trimmed ||
    trimmed.length > MAX_TABLE_NAME_LENGTH ||
    !TABLE_NAME_PATTERN.test(trimmed) ||
    CELL_REFERENCE_PATTERN.test(trimmed)
  ) {
    return 'invalid';
  }
  const key = trimmed.toLocaleLowerCase();
  const taken = store
    .getState()
    .tables.tables.some((t) => t.id !== id && t.name?.toLocaleLowerCase() === key);
  return taken ? 'duplicate' : null;
}

/** Whether every total cell whose settings `totals` changes on `table` is writable. */
const totalCellsWritable = (
  store: SpreadsheetStore,
  table: TableOverlay,
  totals: readonly TableColumnTotals[] | undefined,
): boolean => {
  if (!table.showTotal || !totals) return false;
  const state = store.getState();
  const { sheet, r1, c0 } = table.range;
  return totals.every(
    (next, i) =>
      sameJsonValue(next, table.totals?.[i]) ||
      isCellWritable(state, { sheet, row: r1, col: c0 + i }),
  );
};

/** Patch a table overlay and return the updated overlay; the store mirror
 *  carries the change to an engine-backed table. Null when the new range
 *  overlaps another table or the engine refused the change. */
export function updateTableOverlay(
  store: SpreadsheetStore,
  id: string,
  patch: TableOverlayPatch,
): TableOverlay | null {
  return patchTableOverlay(store, id, patch);
}

function patchTableOverlay(
  store: SpreadsheetStore,
  id: string,
  patch: TableOverlayPatch,
): TableOverlay | null {
  const current = tableOverlayById(store.getState(), id);
  if (!current) return null;
  // A protected sheet still lets the style toggles change, and a total cell it leaves unlocked.
  const permitted = Object.keys(patch).every(
    (key) =>
      TABLE_FIELDS_ALLOWED_ON_PROTECTED_SHEET.has(key) ||
      (key === 'totals' && totalCellsWritable(store, current, patch.totals)),
  );
  if (!permitted && blockedByProtection(store, current.range.sheet, 'updateTableOverlay'))
    return null;
  if (patch.range && overlapsOtherTable(store, id, patch.range)) return null;
  const { name, ...rest } = patch;
  if (name !== undefined && current.source === 'engine' && tableNameError(store, id, name)) {
    return null;
  }
  const next: TableOverlay = {
    ...current,
    ...rest,
    ...(name !== undefined && current.source === 'engine' ? { name: name.trim() } : {}),
    id: current.id,
    source: current.source,
  };
  mutators.upsertTableOverlay(store, next);
  const flipped = next.showHeader !== current.showHeader || next.showTotal !== current.showTotal;
  return storedOverlay(store, next, flipped);
}

/** Remove a Format-as-Table overlay by id. */
export function clearTable(store: SpreadsheetStore, id: string): void {
  const current = tableOverlayById(store.getState(), id);
  if (current && blockedByProtection(store, current.range.sheet, 'clearTable')) return;
  mutators.removeTableOverlay(store, id);
}

/** Remove every table overlay that intersects `range`. */
export function clearTablesInRange(store: SpreadsheetStore, range: Range): void {
  if (blockedByProtection(store, range.sheet, 'clearTablesInRange')) return;
  mutators.clearTableOverlaysInRange(store, range);
}

/** The totals-row cell at (row, col) as its engine table and zero-based column; null elsewhere. */
export function totalsCellAt(
  state: { tables: { tables: readonly TableOverlay[] } },
  sheet: number,
  row: number,
  col: number,
): { table: TableOverlay; column: number } | null {
  const table = tableOverlayAt(state, sheet, row, col);
  if (table?.source !== 'engine' || !isTotalRow(table, row, col)) return null;
  return { table, column: col - table.range.c0 };
}

/** Add or replace a table overlay (matched by id). Returns a new array. */
export function upsertTable(tables: readonly TableOverlay[], next: TableOverlay): TableOverlay[] {
  const filtered = tables.filter((t) => t.id !== next.id);
  filtered.push(next);
  return filtered;
}

/** Remove a table overlay by id. Returns the same array reference when no
 *  match is found, so callers can short-circuit re-renders. */
export function removeTable(tables: readonly TableOverlay[], id: string): readonly TableOverlay[] {
  const filtered = tables.filter((t) => t.id !== id);
  if (filtered.length === tables.length) return tables;
  return filtered;
}
