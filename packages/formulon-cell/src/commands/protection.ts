import { parseAddrKey } from '../engine/address.js';
import { verifySheetProtectionPasswordHash } from '../engine/protection-password.js';
import {
  flushProtectionToEngine,
  flushWorkbookProtectionToEngine,
  syncAllowedEditRangesToEngine,
} from '../engine/protection-sync.js';
import type { Range } from '../engine/types.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import { cloneRange, rangeArea, rangeContainsAddr } from '../store/selection-geometry.js';
import {
  type AllowedEditRange,
  type CellFormat,
  mutators,
  type SheetProtectionPasswordHash,
  type SheetProtectionPermissions,
  type SpreadsheetStore,
  type State,
  type WorkbookStructureProtectionState,
} from '../store/store.js';
import type { History } from './history.js';
import {
  isSheetProtected,
  isWorkbookStructureProtected,
  MAX_MATERIALIZED_LOCK_CELLS,
} from './protection-gate.js';
import { upgradeStoredPassword } from './protection-passwords.js';

export {
  allowedEditRangesForSheet,
  anySheetProtected,
  blockedByProtection,
  gateProtection,
  isAddrInAllowedEditRange,
  isAllowedEditRangeOpen,
  isBandUnlocked,
  isCellFormattable,
  isCellLocked,
  isCellWritable,
  isRangeInAllowedEditRange,
  isSheetProtected,
  isWorkbookStructureProtected,
  MAX_MATERIALIZED_LOCK_CELLS,
  protectedSheetPermissions,
  rangeCellsWritable,
  sheetPermits,
  warnProtected,
  workbookStructurePermits,
} from './protection-gate.js';
export {
  allowedEditRangeHasPassword,
  protectedSheetPassword,
  protectedSheetPasswordHash,
  sheetHasPassword,
  verifyAllowedEditRangePassword,
  verifySheetProtectionPassword,
  verifyWorkbookStructurePassword,
  whenSheetPasswordsHashed,
  workbookStructureHasPassword,
  workbookStructurePassword,
} from './protection-passwords.js';
export {
  isPartialShift,
  noteChangePermitted,
  protectionOption,
  refusedOnProtectedSheet,
  rowColumnOption,
  TABLE_FIELDS_ALLOWED_ON_PROTECTED_SHEET,
  tableChangePermitted,
  unlockedCellsOption,
} from './protection-policy.js';
export type { AllowedRangeUnlockUi } from './protection-unlock.js';
export {
  allowedRangesPendingUnlock,
  deferForAllowedRangeUnlock,
  inspectAllowedRangeEdit,
  registerAllowedRangeUnlockUi,
  requestAllowedRangeUnlock,
  runAfterAllowedRangeUnlock,
  selectionEditRanges,
} from './protection-unlock.js';

export interface SheetProtectionOptions {
  password?: string;
  passwordHash?: SheetProtectionPasswordHash;
  permissions?: SheetProtectionPermissions;
  workbook?: WorkbookHandle;
}

export interface WorkbookStructureProtectionOptions {
  password?: string;
  passwordHash?: SheetProtectionPasswordHash;
  workbook?: WorkbookHandle;
}

export interface AllowedEditRangeOptions {
  id?: string;
  title?: string;
  password?: string;
  extraAreas?: readonly Range[];
  workbook?: WorkbookHandle;
}

export interface AllowedEditRangePatch {
  title?: string;
  range?: Range;
  extraAreas?: readonly Range[];
  /** A new password, or `null` to remove the current one. */
  password?: string | null;
}

interface ProtectionSnapshot {
  protectedSheets: Map<
    number,
    {
      password?: string;
      legacyPasswordHash?: string;
      passwordHash?: SheetProtectionPasswordHash;
      permissions?: SheetProtectionPermissions;
    }
  >;
  workbookStructure?: WorkbookStructureProtectionState;
  allowedEditRanges: AllowedEditRange[];
}

export { verifySheetProtectionPasswordHash };

/** Replace the 16-bit verifier written for a freshly typed password with the
 *  modern salted hash, unless the sheet was changed in the meantime. */
const upgradeSheetPasswordHash = (
  store: SpreadsheetStore,
  workbook: WorkbookHandle,
  sheet: number,
  password: string,
): void => {
  upgradeStoredPassword(
    password,
    () => store.getState().protection.protectedSheets.get(sheet),
    (entry, passwordHash) => {
      mutators.setSheetProtected(store, sheet, true, { ...entry, passwordHash });
      flushProtectionToEngine(workbook, sheet, true, undefined, entry.permissions, passwordHash);
    },
  );
};

export function setProtectedSheet(
  store: SpreadsheetStore,
  sheet: number,
  on: boolean,
  options: SheetProtectionOptions = {},
): void {
  mutators.setSheetProtected(
    store,
    sheet,
    on,
    options.password !== undefined ||
      options.passwordHash !== undefined ||
      options.permissions !== undefined
      ? {
          password: options.password,
          passwordHash: options.passwordHash,
          permissions: options.permissions,
        }
      : undefined,
  );
  if (options.workbook)
    flushProtectionToEngine(
      options.workbook,
      sheet,
      on,
      options.password,
      options.permissions,
      options.passwordHash,
    );
  if (on && options.workbook && options.password && !options.passwordHash) {
    upgradeSheetPasswordHash(store, options.workbook, sheet, options.password);
  }
}

export function toggleProtectedSheet(
  store: SpreadsheetStore,
  sheet: number,
  options: SheetProtectionOptions = {},
): boolean {
  const on = !isSheetProtected(store.getState(), sheet);
  setProtectedSheet(store, sheet, on, options);
  return on;
}

const upgradeWorkbookPasswordHash = (
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  password: string,
): void => {
  upgradeStoredPassword(
    password,
    () => store.getState().protection.workbookStructure,
    (_entry, passwordHash) => {
      mutators.setWorkbookStructureProtected(store, true, { passwordHash });
      flushWorkbookProtectionToEngine(wb, { passwordHash });
    },
  );
};

export function setWorkbookStructureProtected(
  store: SpreadsheetStore,
  on: boolean,
  options: WorkbookStructureProtectionOptions = {},
): void {
  const state: WorkbookStructureProtectionState = {
    ...(options.password ? { password: options.password } : {}),
    ...(options.passwordHash ? { passwordHash: options.passwordHash } : {}),
  };
  mutators.setWorkbookStructureProtected(store, on, on ? state : undefined);
  const wb = options.workbook;
  if (!wb) return;
  flushWorkbookProtectionToEngine(wb, on ? state : null);
  if (on && state.password && !state.passwordHash) {
    upgradeWorkbookPasswordHash(store, wb, state.password);
  }
}

export function toggleWorkbookStructureProtected(
  store: SpreadsheetStore,
  options: WorkbookStructureProtectionOptions = {},
): boolean {
  const on = !isWorkbookStructureProtected(store.getState());
  setWorkbookStructureProtected(store, on, options);
  return on;
}

/** Run `mutate` and write the resulting change in allowed edit ranges to `wb`. */
const syncRangeChange = (
  store: SpreadsheetStore,
  wb: WorkbookHandle | undefined,
  mutate: () => void,
): void => {
  const before = store.getState().protection.allowedEditRanges;
  mutate();
  if (wb) syncAllowedEditRangesToEngine(wb, before, store.getState().protection.allowedEditRanges);
};

/** `title`, made unique among the ranges of `sheet` (the engine requires it). */
const uniqueRangeTitle = (state: State, sheet: number, title: string, selfId?: string): string => {
  const taken = new Set(
    state.protection.allowedEditRanges
      .filter((e) => e.range.sheet === sheet && e.id !== selfId)
      .map((e) => e.title),
  );
  const base = title.trim() || `Range ${taken.size + 1}`;
  let candidate = base;
  for (let n = 2; taken.has(candidate); n += 1) candidate = `${base} (${n})`;
  return candidate;
};

const upgradeRangePasswordHash = (
  store: SpreadsheetStore,
  wb: WorkbookHandle | undefined,
  id: string,
  password: string,
): void => {
  upgradeStoredPassword(
    password,
    () => store.getState().protection.allowedEditRanges.find((e) => e.id === id),
    (entry, passwordHash) => {
      const { password: _typed, ...rest } = entry;
      syncRangeChange(store, wb, () =>
        mutators.replaceAllowedEditRange(store, { ...rest, passwordHash }),
      );
    },
  );
};

/** Allowed edit ranges cannot be edited while their sheet is protected. */
const rangesLocked = (state: State, sheet: number): boolean => {
  if (!isSheetProtected(state, sheet)) return false;
  // eslint-disable-next-line no-console
  console.warn(`formulon-cell: allowed edit ranges are locked — sheet ${sheet} is protected`);
  return true;
};

/** Add an allowed edit range. Null when the sheet is protected. */
export function addAllowedEditRange(
  store: SpreadsheetStore,
  range: Range,
  options: AllowedEditRangeOptions = {},
): string | null {
  const state = store.getState();
  if (rangesLocked(state, range.sheet)) return null;
  const title = uniqueRangeTitle(
    state,
    range.sheet,
    options.title ?? `Range ${state.protection.allowedEditRanges.length + 1}`,
    options.id,
  );
  let id = '';
  syncRangeChange(store, options.workbook, () => {
    id = mutators.addAllowedEditRange(store, {
      id: options.id,
      title,
      range,
      ...(options.extraAreas?.length ? { extraAreas: options.extraAreas } : {}),
      ...(options.password ? { password: options.password } : {}),
    });
  });
  if (options.password) upgradeRangePasswordHash(store, options.workbook, id, options.password);
  return id;
}

/** Change an allowed edit range in place. Returns false for an unknown id. */
export function updateAllowedEditRange(
  store: SpreadsheetStore,
  id: string,
  patch: AllowedEditRangePatch,
  options: { workbook?: WorkbookHandle } = {},
): boolean {
  const current = store.getState().protection.allowedEditRanges.find((e) => e.id === id);
  if (!current || rangesLocked(store.getState(), current.range.sheet)) return false;
  const { password, legacyPasswordHash, passwordHash, extraAreas: currentAreas, ...base } = current;
  const range = patch.range ?? current.range;
  const extraAreas = patch.range ? patch.extraAreas : (patch.extraAreas ?? currentAreas);
  const next: AllowedEditRange = {
    ...base,
    title: uniqueRangeTitle(store.getState(), range.sheet, patch.title ?? current.title, id),
    range,
    ...(extraAreas?.length ? { extraAreas } : {}),
    ...(patch.password === undefined
      ? {
          ...(password !== undefined ? { password } : {}),
          ...(legacyPasswordHash !== undefined ? { legacyPasswordHash } : {}),
          ...(passwordHash ? { passwordHash } : {}),
        }
      : patch.password
        ? { password: patch.password }
        : {}),
  };
  syncRangeChange(store, options.workbook, () => mutators.replaceAllowedEditRange(store, next));
  // A new or removed password starts locked again.
  if (patch.password !== undefined) mutators.setAllowedEditRangeUnlocked(store, id, false);
  if (patch.password) upgradeRangePasswordHash(store, options.workbook, id, patch.password);
  return true;
}

export function removeAllowedEditRange(
  store: SpreadsheetStore,
  id: string,
  options: { workbook?: WorkbookHandle } = {},
): void {
  const current = store.getState().protection.allowedEditRanges.find((e) => e.id === id);
  if (!current || rangesLocked(store.getState(), current.range.sheet)) return;
  syncRangeChange(store, options.workbook, () => mutators.removeAllowedEditRange(store, id));
}

export function clearAllowedEditRanges(
  store: SpreadsheetStore,
  sheet?: number,
  options: { workbook?: WorkbookHandle } = {},
): void {
  if (sheet !== undefined && rangesLocked(store.getState(), sheet)) return;
  syncRangeChange(store, options.workbook, () => {
    if (sheet !== undefined) {
      mutators.clearAllowedEditRanges(store, sheet);
      return;
    }
    // Every sheet: the protected ones keep their ranges.
    for (const entry of store.getState().protection.allowedEditRanges) {
      if (!isSheetProtected(store.getState(), entry.range.sheet)) {
        mutators.removeAllowedEditRange(store, entry.id);
      }
    }
  });
}

const cloneAllowedEditRange = (entry: AllowedEditRange): AllowedEditRange => ({
  ...entry,
  range: cloneRange(entry.range),
  ...(entry.extraAreas ? { extraAreas: entry.extraAreas.map(cloneRange) } : {}),
  ...(entry.passwordHash ? { passwordHash: { ...entry.passwordHash } } : {}),
});

const cloneSheetProtectionEntry = (entry: {
  password?: string;
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
  permissions?: SheetProtectionPermissions;
}): {
  password?: string;
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
  permissions?: SheetProtectionPermissions;
} => ({
  ...(entry.password !== undefined ? { password: entry.password } : {}),
  ...(entry.legacyPasswordHash !== undefined
    ? { legacyPasswordHash: entry.legacyPasswordHash }
    : {}),
  ...(entry.passwordHash ? { passwordHash: { ...entry.passwordHash } } : {}),
  ...(entry.permissions ? { permissions: { ...entry.permissions } } : {}),
});

const cloneWorkbookStructure = (
  entry: WorkbookStructureProtectionState,
): WorkbookStructureProtectionState => ({
  ...entry,
  ...(entry.passwordHash ? { passwordHash: { ...entry.passwordHash } } : {}),
});

const captureProtectionSnapshot = (state: State): ProtectionSnapshot => ({
  protectedSheets: new Map(
    [...state.protection.protectedSheets.entries()].map(([sheet, entry]) => [
      sheet,
      cloneSheetProtectionEntry(entry),
    ]),
  ),
  ...(state.protection.workbookStructure
    ? { workbookStructure: cloneWorkbookStructure(state.protection.workbookStructure) }
    : {}),
  allowedEditRanges: state.protection.allowedEditRanges.map(cloneAllowedEditRange),
});

const sameProtectionSnapshot = (a: ProtectionSnapshot, b: ProtectionSnapshot): boolean =>
  JSON.stringify({
    protectedSheets: [...a.protectedSheets.entries()].sort(([x], [y]) => x - y),
    workbookStructure: a.workbookStructure ?? null,
    allowedEditRanges: a.allowedEditRanges,
  }) ===
  JSON.stringify({
    protectedSheets: [...b.protectedSheets.entries()].sort(([x], [y]) => x - y),
    workbookStructure: b.workbookStructure ?? null,
    allowedEditRanges: b.allowedEditRanges,
  });

const applyProtectionSnapshot = (
  store: SpreadsheetStore,
  wb: WorkbookHandle | undefined,
  snap: ProtectionSnapshot,
): void => {
  const previousSheets = new Set(store.getState().protection.protectedSheets.keys());
  const previousRanges = store.getState().protection.allowedEditRanges;
  // Sheets this snapshot unprotects end their session unlocks, as the mutator does.
  const unprotected = new Set(
    [...previousSheets].filter((sheet) => !snap.protectedSheets.has(sheet)),
  );
  store.setState((s) => ({
    ...s,
    protection: {
      protectedSheets: new Map(
        [...snap.protectedSheets.entries()].map(([sheet, entry]) => [
          sheet,
          cloneSheetProtectionEntry(entry),
        ]),
      ),
      ...(snap.workbookStructure
        ? { workbookStructure: cloneWorkbookStructure(snap.workbookStructure) }
        : {}),
      allowedEditRanges: snap.allowedEditRanges.map(cloneAllowedEditRange),
      ...(s.protection.unlockedAllowedRanges
        ? {
            unlockedAllowedRanges: new Set(
              [...s.protection.unlockedAllowedRanges].filter(
                (id) =>
                  !s.protection.allowedEditRanges.some(
                    (e) => e.id === id && unprotected.has(e.range.sheet),
                  ),
              ),
            ),
          }
        : {}),
    },
  }));
  // A snapshot taken before hashing finished still holds typed text: hash it again.
  for (const entry of snap.allowedEditRanges) {
    if (entry.password && !entry.passwordHash) {
      upgradeRangePasswordHash(store, wb, entry.id, entry.password);
    }
  }
  const structure = snap.workbookStructure;
  if (wb && structure?.password && !structure.passwordHash) {
    upgradeWorkbookPasswordHash(store, wb, structure.password);
  }
  if (wb) {
    for (const [sheet, entry] of snap.protectedSheets) {
      if (entry.password && !entry.passwordHash) {
        upgradeSheetPasswordHash(store, wb, sheet, entry.password);
      }
    }
  }
  if (!wb) return;
  flushWorkbookProtectionToEngine(wb, snap.workbookStructure ?? null);
  syncAllowedEditRangesToEngine(wb, previousRanges, snap.allowedEditRanges);
  const sheets = new Set([...previousSheets, ...snap.protectedSheets.keys()]);
  for (const sheet of sheets) {
    const entry = snap.protectedSheets.get(sheet);
    flushProtectionToEngine(
      wb,
      sheet,
      !!entry,
      entry?.password,
      entry?.permissions,
      entry?.passwordHash,
      entry?.legacyPasswordHash,
    );
  }
};

/** A restore point for protection state: calling the returned function puts the store and the
 *  engine back to the state at the time of the call, discarding every protection change since. */
export function protectionCheckpoint(
  store: SpreadsheetStore,
  wb: WorkbookHandle | undefined,
): () => void {
  const saved = captureProtectionSnapshot(store.getState());
  return () => {
    if (!sameProtectionSnapshot(saved, captureProtectionSnapshot(store.getState()))) {
      applyProtectionSnapshot(store, wb, saved);
    }
  };
}

export function recordProtectionChange<T>(
  history: History | null,
  store: SpreadsheetStore,
  wb: WorkbookHandle | undefined,
  mutate: () => T,
): T {
  if (!history || history.isReplaying()) return mutate();
  const before = captureProtectionSnapshot(store.getState());
  const result = mutate();
  const after = captureProtectionSnapshot(store.getState());
  if (!sameProtectionSnapshot(before, after)) {
    history.push({
      undo: () => applyProtectionSnapshot(store, wb, before),
      redo: () => applyProtectionSnapshot(store, wb, after),
    });
  }
  return result;
}

/** Set the `locked` flag across a range. `locked === undefined` is the
 *  desktop default (treated as locked); pass `false` to opt cells out, or
 *  `true` to make the lock explicit. NOT gated by sheet protection — the
 *  whole point of this mutator is to configure protection up front. */
export function setCellLocked(store: SpreadsheetStore, range: Range, locked: boolean): void {
  if (rangeArea(range) > MAX_MATERIALIZED_LOCK_CELLS) {
    if (!locked) return;
    store.setState((s) => {
      const formats = new Map(s.format.formats);
      for (const [key, current] of s.format.formats) {
        const addr = parseAddrKey(key);
        if (!addr || !rangeContainsAddr(range, addr) || current.locked !== false) continue;
        const next: CellFormat = { ...current };
        delete next.locked;
        if (Object.keys(next).length > 0) formats.set(key, next);
        else formats.delete(key);
      }
      return { ...s, format: { ...s.format, formats } };
    });
    return;
  }
  const patch: Partial<CellFormat> = { locked };
  mutators.setRangeFormat(store, range, patch);
}
