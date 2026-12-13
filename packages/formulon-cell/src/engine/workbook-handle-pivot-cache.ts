import type { PivotCache, PivotCacheField, PivotWorksheetSourceInput } from '@libraz/formulon';
import { StatusCode } from '@libraz/formulon';
import { fromNativeValue, toCacheValue } from './pivot-engine-codec.js';
import { isFormulonError, orFallback, orFallbackEdit } from './result.js';
import type { CellValue, EngineCapabilities, PivotWorksheetSource } from './types.js';
import type { WorkbookHandle } from './workbook-handle.js';
import { assertAlive, wb as rawWb } from './workbook-handle-internals.js';

type WorkbookHandleCtor = { prototype: WorkbookHandle };

declare module './workbook-handle.js' {
  interface WorkbookHandle extends WorkbookHandlePivotCacheMethods {}
}

function cacheOf(handle: unknown, cacheId: number): PivotCache {
  return rawWb(handle).pivotCache(cacheId);
}

/** The workbook's pivot caches: their fields, shared items, records and worksheet source. */
export abstract class WorkbookHandlePivotCacheMethods {
  declare readonly capabilities: EngineCapabilities;

  pivotCacheCount(): number {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return 0;
    return orFallback(0, () => rawWb(this).listPivotCaches().length);
  }

  pivotCacheIds(): number[] {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return [];
    return orFallback([], () =>
      rawWb(this)
        .listPivotCaches()
        .map((cache) => cache.cacheId),
    );
  }

  createPivotCache(requestedId = 0): number {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return -1;
    // 0 asks the engine to assign the id.
    return orFallback(-1, () => rawWb(this).addPivotCache(requestedId || null).cacheId);
  }

  removePivotCache(cacheId: number): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallback(false, () => {
      rawWb(this).removePivotCache(cacheId);
      return true;
    });
  }

  getPivotCacheWorksheetSource(cacheId: number): PivotWorksheetSource | null {
    assertAlive(this);
    if (!this.capabilities.pivotCacheSource) return null;
    return orFallback(null, () => cacheOf(this, cacheId).getWorksheetSource());
  }

  setPivotCacheWorksheetSource(cacheId: number, source: PivotWorksheetSourceInput | null): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotCacheSource) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).setWorksheetSource(source);
      return true;
    });
  }

  pivotCacheFieldCount(cacheId: number): number {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return 0;
    return orFallback(0, () => cacheOf(this, cacheId).listFields().length);
  }

  /** The fields of a pivot cache with the value kinds their source column holds. */
  pivotCacheFields(cacheId: number): readonly PivotCacheField[] {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return [];
    return orFallback([], () => cacheOf(this, cacheId).listFields());
  }

  /** Rebuilds a cache from its worksheet source and re-projects its reports, as Refresh does.
   *  Returns the engine's status code when it refuses, else null. */
  refreshPivotCache(cacheId: number): number | null {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return StatusCode.NotImplemented;
    try {
      cacheOf(this, cacheId).refresh();
      return null;
    } catch (e) {
      if (!isFormulonError(e)) throw e;
      return e.code;
    }
  }

  pivotCacheFieldNames(cacheId: number): string[] {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return [];
    return orFallback([], () =>
      cacheOf(this, cacheId)
        .listFields()
        .map((field) => field.name),
    );
  }

  /** Shared items of a pivot cache field, in the index order `<item x="N">`
   *  addresses. */
  pivotCacheSharedItems(cacheId: number, fieldIdx: number): CellValue[] {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return [];
    return orFallback([], () =>
      cacheOf(this, cacheId)
        .listFieldSharedItems(fieldIdx)
        .map((item) => fromNativeValue(item.value)),
    );
  }

  addPivotCacheField(cacheId: number, name: string): number {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return -1;
    return orFallbackEdit(-1, () => cacheOf(this, cacheId).addField(name));
  }

  clearPivotCacheFields(cacheId: number): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).clearFields();
      return true;
    });
  }

  addPivotCacheSharedItem(cacheId: number, fieldIdx: number, value: CellValue): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).addFieldSharedItem(fieldIdx, toCacheValue(value));
      return true;
    });
  }

  clearPivotCacheSharedItems(cacheId: number, fieldIdx: number): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).clearFieldSharedItems(fieldIdx);
      return true;
    });
  }

  addPivotCacheRecord(cacheId: number): number {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return -1;
    return orFallbackEdit(-1, () => cacheOf(this, cacheId).addRecord());
  }

  clearPivotCacheRecords(cacheId: number): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).clearRecords();
      return true;
    });
  }

  setPivotCacheRecordValue(
    cacheId: number,
    recordIdx: number,
    fieldIdx: number,
    value: CellValue,
  ): boolean {
    assertAlive(this);
    if (!this.capabilities.pivotTableMutate) return false;
    return orFallbackEdit(false, () => {
      cacheOf(this, cacheId).setRecordValue(recordIdx, fieldIdx, toCacheValue(value));
      return true;
    });
  }
}

export function installPivotCacheMethods(target: WorkbookHandleCtor): void {
  for (const key of Object.getOwnPropertyNames(WorkbookHandlePivotCacheMethods.prototype)) {
    if (key === 'constructor') continue;
    const descriptor = Object.getOwnPropertyDescriptor(
      WorkbookHandlePivotCacheMethods.prototype,
      key,
    );
    if (!descriptor) continue;
    Object.defineProperty(target.prototype, key, descriptor);
  }
}
