import type { AutoFilter, AutoFilterEval, AutoFilterInput, FilterKind } from '@libraz/formulon';
import { inputLocaleForWorkbook } from '../commands/coerce-input.js';
import type { HiddenIndices } from '../store/row-visibility.js';
import { sameRange } from '../store/selection-geometry.js';
import type {
  FilterHiddenButtons,
  FilterSortSpec,
  SpreadsheetStore,
  State,
  ValueFilterCriteria,
} from '../store/store.js';
import { rectOfRange } from './address.js';
import {
  autoFilterRangeFromXml,
  autoFilterXmlFromState,
  type ImportedTypedFilter,
  localCriteriaFromTypedFilter,
  sameAutoFilterRange,
  sortSpecFromTyped,
  typedAutoFilterFromState,
} from './auto-filter-codec.js';
import { parseRangeRef } from './range-resolver.js';
import type { Range } from './types.js';
import type { WorkbookHandle } from './workbook-handle.js';

export type { ImportedTypedFilter } from './auto-filter-codec.js';
export {
  autoFilterRangeFromXml,
  autoFilterXmlFromState,
  typedAutoFilterFromState,
} from './auto-filter-codec.js';

/** One engine-side AutoFilter definition: the worksheet's own, or a table's.
 * Both are driven through the same operations so the two paths stay shaped
 * the same. */
interface FilterTarget {
  key: string;
  get(): AutoFilter | null;
  set(filter: AutoFilterInput): boolean;
  remove(): boolean;
  apply(): boolean;
  clear(): boolean;
  evaluate(): AutoFilterEval | null;
}

const sheetFilterTarget = (wb: WorkbookHandle, sheet: number): FilterTarget => ({
  key: `sheet:${sheet}`,
  get: () => wb.getAutoFilter(sheet),
  set: (filter) => wb.setAutoFilter(sheet, filter),
  remove: () => wb.removeAutoFilter(sheet),
  apply: () => wb.applyAutoFilter(sheet),
  clear: () => wb.clearAutoFilter(sheet),
  evaluate: () => wb.evaluateAutoFilter(sheet),
});

const tableFilterTarget = (wb: WorkbookHandle, table: number): FilterTarget => ({
  key: `table:${table}`,
  get: () => wb.getTableAutoFilter(table),
  set: (filter) => wb.setTableAutoFilter(table, filter),
  remove: () => wb.removeTableAutoFilter(table),
  apply: () => wb.applyTableAutoFilter(table),
  clear: () => wb.clearTableAutoFilter(table),
  evaluate: () => wb.evaluateTableAutoFilter(table),
});

/** One engine AutoFilter slot on a sheet and the store range driving it, or
 * null when the store has no filter there. Excel keeps a table's AutoFilter
 * separate from the worksheet's, so a range on a table's header row and
 * columns belongs to that table (its filter skips a totals row); the remaining
 * range is the worksheet's own. */
interface FilterSlot {
  target: FilterTarget;
  table: boolean;
  range: Range | null;
}

function filterSlotsForSheet(wb: WorkbookHandle, state: State, sheet: number): FilterSlot[] {
  const ranges = state.ui.filterRanges.filter((range) => range.sheet === sheet);
  const claimed = new Set<Range>();
  const slots: FilterSlot[] = [];
  if (wb.capabilities.typedTableAutoFilter) {
    for (const table of wb.getTables()) {
      if (table.sheetIndex !== sheet) continue;
      const parsed = parseRangeRef(table.ref);
      const range = parsed
        ? (ranges.find(
            (r) =>
              r.r0 === parsed.r0 && r.c0 === parsed.c0 && r.c1 === parsed.c1 && r.r1 <= parsed.r1,
          ) ?? null)
        : null;
      if (range) claimed.add(range);
      slots.push({ target: tableFilterTarget(wb, table.index), table: true, range });
    }
  }
  slots.push({
    target: sheetFilterTarget(wb, sheet),
    table: false,
    range: ranges.find((range) => !claimed.has(range)) ?? null,
  });
  return slots;
}

const importedTypedFilters = new WeakMap<WorkbookHandle, Map<string, ImportedTypedFilter>>();

function importedFiltersFor(wb: WorkbookHandle): Map<string, ImportedTypedFilter> {
  let filters = importedTypedFilters.get(wb);
  if (!filters) {
    filters = new Map();
    importedTypedFilters.set(wb, filters);
  }
  return filters;
}

/** The kind of the file criterion on `col` of the filter over `range` that the cell UI cannot
 *  show (it stays in the engine's definition), or null when the column holds none. */
export function unshownFilterKind(
  wb: WorkbookHandle,
  state: State,
  range: Range,
  col: number,
): FilterKind | null {
  const filters = importedTypedFilters.get(wb);
  if (!filters?.size) return null;
  const slot = filterSlotsForSheet(wb, state, range.sheet).find(
    (candidate) => candidate.range && sameRange(candidate.range, range),
  );
  const imported = slot ? filters.get(slot.target.key) : undefined;
  const offset = col - range.c0;
  if (!imported?.unsupportedColumns.has(offset) || !sameAutoFilterRange(imported.filter, range)) {
    return null;
  }
  return imported.filter.columns.find((column) => column.columnOffset === offset)?.kind ?? null;
}

/** Drop the imported definition of the removed table `index` and re-key the
 * later tables, whose workbook-wide indexes shift down by one. */
export function forgetTableAutoFilterImport(wb: WorkbookHandle, index: number): void {
  const filters = importedFiltersFor(wb);
  const shifted: [string, ImportedTypedFilter][] = [];
  for (const [key, imported] of filters) {
    if (!key.startsWith('table:')) continue;
    const table = Number(key.slice('table:'.length));
    if (table < index) continue;
    filters.delete(key);
    if (table > index) shifted.push([`table:${table - 1}`, imported]);
  }
  for (const [key, imported] of shifted) filters.set(key, imported);
}

/** Apply native row visibility to the store after the engine evaluates a
 * typed filter. `store` is optional so legacy callers can keep using the
 * save-only sync path while a mount with a store gets authoritative matches. */
export function syncNativeAutoFilterVisibility(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
  target: Range,
  filter: FilterTarget = sheetFilterTarget(wb, sheet),
): boolean {
  if (!wb.capabilities.typedAutoFilter) return false;
  const evaluated = filter.evaluate();
  if (!evaluated) return false;
  const nextHidden = new Set(store.getState().layout.hiddenRows);
  for (let row = target.r0 + 1; row <= target.r1; row += 1) nextHidden.delete(row);
  for (let i = 0; i < evaluated.match.length; i += 1) {
    if (!evaluated.match[i]) nextHidden.add(evaluated.firstRow + i);
  }
  store.setState((state) => ({ ...state, layout: { ...state.layout, hiddenRows: nextHidden } }));
  return true;
}

/** Mirror an exact store row mask without asking the native AutoFilter to
 * re-evaluate its criteria. This is used by filter history and by repeated
 * JS-owned filters whose definition has not changed. */
export function syncHiddenRowsToEngine(
  wb: WorkbookHandle,
  sheet: number,
  before: ReadonlySet<number>,
  after: ReadonlySet<number>,
  hiddenAfter: HiddenIndices = after,
): boolean {
  if (!wb.capabilities.hiddenRowsCols) return false;
  const rows = new Set<number>();
  for (const row of before) rows.add(row);
  for (const row of after) rows.add(row);
  wb.withBatchedRecalc(() => {
    for (const row of rows) wb.setRowHidden(sheet, row, hiddenAfter.has(row));
  });
  return true;
}

/**
 * A color criterion, an advanced filter, or a slicer can own visibility in
 * the cell layer without having an equivalent typed AutoFilter column. Keep
 * the native filter definition (and any imported columns) evaluated, then
 * merge that result with the store-owned row mask before saving. Calling
 * `applyAutoFilter` alone would show every row for an empty definition and
 * would drop the rows hidden by a color criterion from the workbook.
 */
function syncStoreOwnedAutoFilterVisibility(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
  range: Range,
  filter: FilterTarget = sheetFilterTarget(wb, sheet),
): boolean {
  if (!wb.capabilities.hiddenRowsCols) return false;

  const storeHidden = new Set(store.getState().layout.hiddenRows);
  const evaluated = filter.evaluate();
  const firstRow = evaluated?.firstRow ?? range.r0;

  wb.withBatchedRecalc(() => {
    for (let row = range.r0 + 1; row <= range.r1; row += 1) {
      const index = row - firstRow;
      const nativeHidden = evaluated ? evaluated.match[index] === false : false;
      wb.setRowHidden(sheet, row, nativeHidden || storeHidden.has(row));
    }
  });
  return true;
}

const emptyTypedFilter = (range: Range): AutoFilterInput => ({
  range: rectOfRange(range),
  columns: [],
  sort: null,
});

/** True when the engine still holds a definition in `slot`'s place. */
function engineHoldsFilter(wb: WorkbookHandle, sheet: number, slot: FilterSlot): boolean {
  if (slot.target.get()) return true;
  if (slot.table || !wb.capabilities.autoFilter) return false;
  return wb.getSheetAutoFilterXml(sheet) !== null;
}

/** Drop an engine filter the store no longer has. Clearing it exposes its
 * rows in the engine, so they are re-synced from the store mask, where other
 * filters over the same rows may still hide them. */
function removeFilterTarget(
  wb: WorkbookHandle,
  store: SpreadsheetStore | undefined,
  sheet: number,
  target: FilterTarget,
): boolean {
  const existing = target.get();
  const cleared = target.clear();
  const removed = target.remove();
  importedFiltersFor(wb).delete(target.key);
  if (store && existing && wb.capabilities.hiddenRowsCols) {
    const hidden = store.getState().layout.hiddenRows;
    wb.withBatchedRecalc(() => {
      for (let row = existing.range.firstRow + 1; row <= existing.range.lastRow; row += 1) {
        wb.setRowHidden(sheet, row, hidden.has(row));
      }
    });
  }
  return cleared && removed;
}

/** Write one range through the typed API. Returns null when the criteria need
 * the worksheet's raw-XML fallback; a table has none, so criteria the typed
 * model cannot carry (color) stay with the cell layer over an empty filter. */
function writeTypedFilter(
  wb: WorkbookHandle,
  state: State,
  sheet: number,
  slot: FilterSlot,
  range: Range,
  store?: SpreadsheetStore,
): boolean | null {
  const imported = importedFiltersFor(wb).get(slot.target.key);
  const filter =
    typedAutoFilterFromState(state, range, imported, inputLocaleForWorkbook(wb) ?? 'en-US', wb) ??
    (slot.table ? emptyTypedFilter(range) : null);
  if (!filter) return null;
  const criteriaForRange = state.ui.filterCriteria.filter((entry) => sameRange(entry.range, range));
  const hasColorCriteria = criteriaForRange.some((entry) => entry.color !== undefined);
  const set = slot.target.set(filter);
  const applied = set && slot.target.apply();
  if (applied && store) {
    // Advanced filters and slicers own hiddenRows directly and intentionally
    // leave filterCriteria empty. Color criteria are also evaluated by the
    // cell layer. Apply imported/native columns first, then merge their
    // matches with the store mask before the workbook is saved.
    if (criteriaForRange.length === 0 || hasColorCriteria) {
      syncStoreOwnedAutoFilterVisibility(wb, store, sheet, range, slot.target);
    } else {
      syncNativeAutoFilterVisibility(wb, store, sheet, range, slot.target);
    }
  }
  return set && applied;
}

/** Write the worksheet filter through the raw XML seam; an empty definition
 * removes it. */
function writeXmlFilter(
  wb: WorkbookHandle,
  state: State,
  sheet: number,
  range: Range | null,
  store: SpreadsheetStore | undefined,
  locale: string,
): boolean {
  if (!wb.capabilities.autoFilter) return false;
  const set = wb.setSheetAutoFilterXml(sheet, autoFilterXmlFromState(state, range, locale, wb));
  if (set && store && range) {
    const criteriaForRange = state.ui.filterCriteria.filter((entry) =>
      sameRange(entry.range, range),
    );
    const hasColorCriteria = criteriaForRange.some((entry) => entry.color !== undefined);
    if (criteriaForRange.length === 0 || hasColorCriteria) {
      // Old engines have no typed evaluator; write the cell-layer mask
      // directly so an XML fallback cannot expose rows on save/reload.
      syncStoreOwnedAutoFilterVisibility(wb, store, sheet, range);
    }
  }
  return set;
}

/** Reconcile every AutoFilter on `sheet` (the worksheet's own and each
 * table's) with the store's filter ranges: a slot with a range is written and
 * applied, a slot without one is removed from the engine. `only` limits the
 * writes to that range; removals are reconciled either way. Representable
 * criteria go through the typed API; the raw XML seam remains the fallback
 * for worksheet color filters and engines that predate typed AutoFilter. */
export function syncAutoFilterToEngine(
  wb: WorkbookHandle,
  state: State,
  sheet: number,
  store?: SpreadsheetStore,
  locale = inputLocaleForWorkbook(wb) ?? 'en-US',
  only?: Range,
): boolean {
  const slots = filterSlotsForSheet(wb, state, sheet);
  if (!wb.capabilities.typedAutoFilter) {
    const range = slots.find((slot) => !slot.table)?.range ?? null;
    return writeXmlFilter(wb, state, sheet, range, store, locale);
  }
  let ok = true;
  // Removals first, so a later apply re-hides rows a removed filter exposed.
  for (const slot of slots) {
    if (slot.range || !engineHoldsFilter(wb, sheet, slot)) continue;
    ok = removeFilterTarget(wb, store, sheet, slot.target) && ok;
  }
  for (const slot of slots) {
    const range = slot.range;
    if (!range || (only && !sameRange(only, range))) continue;
    const written =
      writeTypedFilter(wb, state, sheet, slot, range, store) ??
      writeXmlFilter(wb, state, sheet, range, store, locale);
    ok = written && ok;
  }
  return ok;
}

/** Decode an engine-owned typed definition into store filter state. */
function decodeTypedFilter(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
  target: FilterTarget,
  typed: AutoFilter,
): {
  range: Range;
  criteria: ValueFilterCriteria[];
  sort: FilterSortSpec | null;
  hiddenButtons: FilterHiddenButtons | null;
} {
  const decoded = localCriteriaFromTypedFilter(
    store.getState(),
    sheet,
    typed,
    inputLocaleForWorkbook(wb) ?? 'en-US',
    wb,
  );
  importedFiltersFor(wb).set(target.key, {
    filter: typed,
    unsupportedColumns: decoded.unsupportedColumns,
  });
  return {
    range: decoded.range,
    criteria: decoded.criteria,
    sort: sortSpecFromTyped(typed, decoded.range, wb),
    hiddenButtons:
      decoded.hiddenButtons.length > 0
        ? { range: decoded.range, cols: decoded.hiddenButtons }
        : null,
  };
}

/** Load the worksheet's AutoFilter and every table AutoFilter on `sheet` into
 * `ui.filterRanges` / `ui.filterCriteria`. */
export function hydrateAutoFilterFromEngine(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
): void {
  const ranges: Range[] = [];
  const criteria: ValueFilterCriteria[] = [];
  const sorts: FilterSortSpec[] = [];
  const hiddenButtons: FilterHiddenButtons[] = [];
  let worksheetTyped = false;
  if (wb.capabilities.typedAutoFilter) {
    const load = (target: FilterTarget): boolean => {
      const typed = target.get();
      if (!typed) {
        importedFiltersFor(wb).delete(target.key);
        return false;
      }
      const decoded = decodeTypedFilter(wb, store, sheet, target, typed);
      ranges.push(decoded.range);
      criteria.push(...decoded.criteria);
      if (decoded.sort) sorts.push(decoded.sort);
      if (decoded.hiddenButtons) hiddenButtons.push(decoded.hiddenButtons);
      return true;
    };
    worksheetTyped = load(sheetFilterTarget(wb, sheet));
    if (wb.capabilities.typedTableAutoFilter) {
      for (const table of wb.getTables()) {
        if (table.sheetIndex === sheet) load(tableFilterTarget(wb, table.index));
      }
    }
    // Row visibility is hydrated from the engine's saved row-layout flags by
    // hydrateLayoutFromEngine. Re-evaluating the definitions here would
    // overwrite an intentional saved snapshot, such as a reapply undo or a
    // color/advanced filter whose rows are owned by the cell layer.
  }
  // A typed read can fail for an opaque imported criterion. The raw XML seam
  // keeps the worksheet filter's range visible, with its criteria left
  // engine-owned until a UI mutation replaces them.
  let xml: string | null = null;
  if (!worksheetTyped && wb.capabilities.autoFilter) {
    xml = wb.getSheetAutoFilterXml(sheet);
    const range = xml === null ? null : autoFilterRangeFromXml(xml, sheet);
    if (range) ranges.push(range);
  }
  if (!wb.capabilities.typedAutoFilter && xml === null) return;
  wb.withEngineSyncMuted(() => {
    store.setState((state) => ({
      ...state,
      ui: {
        ...state.ui,
        filterRanges: ranges,
        filterCriteria: criteria,
        filterSorts: sorts,
        filterHiddenButtons: hiddenButtons,
      },
    }));
  });
}
