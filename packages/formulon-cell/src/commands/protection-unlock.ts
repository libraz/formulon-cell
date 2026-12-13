import { allowedEditRangeAreas } from '../engine/protection-sync.js';
import type { Range } from '../engine/types.js';
import { rangeArea, rangeContainsAddr } from '../store/selection-geometry.js';
import {
  type AllowedEditRange,
  mutators,
  type SpreadsheetStore,
  type State,
} from '../store/store.js';
import {
  isAllowedEditRangeOpen,
  isCellLocked,
  isSheetProtected,
  rangeOverlaps,
} from './protection-gate.js';
import { verifyAllowedEditRangePassword } from './protection-passwords.js';

const MAX_SCANNED_EDIT_CELLS = 100_000;

interface AllowedRangeEditInspection {
  /** Guarded ranges whose password the edit needs. */
  pending: AllowedEditRange[];
  /** The edit also reaches a locked cell no allowed range covers. */
  blocked: boolean;
}

/** Which password-guarded ranges hold back an edit of `ranges` on a protected
 *  sheet, and whether the edit reaches a locked cell outside every allowed
 *  range (desktop refuses such a mixed edit as a whole). Unlocked cells never
 *  need a password. Targets above the scan limit report their overlapping
 *  guarded ranges and are never marked blocked. */
export function inspectAllowedRangeEdit(
  state: State,
  ranges: readonly Range[],
): AllowedRangeEditInspection {
  const pending = new Set<AllowedEditRange>();
  let blocked = false;
  for (const range of ranges) {
    if (!isSheetProtected(state, range.sheet)) continue;
    const onSheet = state.protection.allowedEditRanges.filter((e) => e.range.sheet === range.sheet);
    const guarded = onSheet.filter(
      (e) =>
        !isAllowedEditRangeOpen(state, e) &&
        allowedEditRangeAreas(e).some((area) => rangeOverlaps(area, range)),
    );
    if (guarded.length === 0) continue;
    if (rangeArea(range) > MAX_SCANNED_EDIT_CELLS) {
      for (const entry of guarded) pending.add(entry);
      continue;
    }
    for (let row = range.r0; row <= range.r1; row += 1) {
      for (let col = range.c0; col <= range.c1; col += 1) {
        const addr = { sheet: range.sheet, row, col };
        if (!isCellLocked(state, addr)) continue;
        const covering = onSheet.filter((e) =>
          allowedEditRangeAreas(e).some((area) => rangeContainsAddr(area, addr)),
        );
        if (covering.length === 0) blocked = true;
        else if (!covering.some((e) => isAllowedEditRangeOpen(state, e))) {
          const first = covering[0];
          if (first) pending.add(first);
        }
      }
    }
  }
  return { pending: [...pending], blocked };
}

/** Password-guarded ranges that still hold back an edit of `ranges` on a
 *  protected sheet. */
export function allowedRangesPendingUnlock(
  state: State,
  ranges: readonly Range[],
): AllowedEditRange[] {
  return inspectAllowedRangeEdit(state, ranges).pending;
}

/** The dialogs a host offers for unlocking a password-guarded range. */
export interface AllowedRangeUnlockUi {
  /** The typed password, or null when the user cancels. */
  askPassword(title: string): Promise<string | null>;
  reportIncorrect(title: string): Promise<void>;
}

const unlockUis = new WeakMap<SpreadsheetStore, AllowedRangeUnlockUi>();

/** Register how `store` asks for range passwords; returns the unregister call.
 *  Without one, edits in a guarded range stay refused. */
export function registerAllowedRangeUnlockUi(
  store: SpreadsheetStore,
  ui: AllowedRangeUnlockUi,
): () => void {
  unlockUis.set(store, ui);
  return () => {
    if (unlockUis.get(store) === ui) unlockUis.delete(store);
  };
}

/** Ask for the password of every guarded range an edit of `ranges` touches and
 *  unlock them for the session. False when none is registered, the user
 *  cancels, or a password is wrong. */
export function requestAllowedRangeUnlock(
  store: SpreadsheetStore,
  ranges: readonly Range[],
): Promise<boolean> {
  // One prompt at a time per store: a later request waits, then re-checks what is still locked.
  const previous = inflightUnlocks.get(store);
  const task = (async () => {
    if (previous) await previous.catch(() => {});
    return unlockPending(store, ranges);
  })();
  inflightUnlocks.set(store, task);
  const clear = (): void => {
    if (inflightUnlocks.get(store) === task) inflightUnlocks.delete(store);
  };
  task.then(clear, clear);
  return task;
}

const inflightUnlocks = new WeakMap<SpreadsheetStore, Promise<boolean>>();

async function unlockPending(store: SpreadsheetStore, ranges: readonly Range[]): Promise<boolean> {
  const { pending: needed, blocked } = inspectAllowedRangeEdit(store.getState(), ranges);
  if (blocked) return false;
  for (const pending of needed) {
    if (isAllowedEditRangeOpen(store.getState(), pending)) continue;
    const ui = unlockUis.get(store);
    if (!ui) return false;
    const password = await ui.askPassword(pending.title);
    if (password === null) return false;
    if (!(await verifyAllowedEditRangePassword(store.getState(), pending.id, password))) {
      await ui.reportIncorrect(pending.title);
      return false;
    }
    mutators.setAllowedEditRangeUnlocked(store, pending.id, true);
  }
  return true;
}

/** When a guarded range holds back an edit of `ranges`, ask for its password and
 *  call `run` once unlocked (a wrong or cancelled password drops it). Returns
 *  true when the edit was deferred or blocked, false when it can go ahead now.
 *  `onSettled` fires first on every deferred or blocked outcome (synchronously
 *  when blocked, and also when the unlock fails), never when this returns false. */
export function deferForAllowedRangeUnlock(
  store: SpreadsheetStore,
  ranges: readonly Range[],
  run: () => void,
  onSettled?: () => void,
): boolean {
  const { pending, blocked } = inspectAllowedRangeEdit(store.getState(), ranges);
  if (pending.length === 0) return false;
  if (blocked) {
    // eslint-disable-next-line no-console
    console.warn(
      'formulon-cell: edit blocked — it reaches locked cells outside every allowed range',
    );
    onSettled?.();
    return true;
  }
  requestAllowedRangeUnlock(store, ranges).then(
    (ok) => {
      onSettled?.();
      if (ok) run();
    },
    (err: unknown) => {
      onSettled?.();
      // eslint-disable-next-line no-console
      console.warn('formulon-cell: allowed-range unlock failed', err);
    },
  );
  return true;
}

/** The ranges a selection-based edit writes: the selection and its extra areas. */
export const selectionEditRanges = (state: State): Range[] => [
  state.selection.range,
  ...(state.selection.extraRanges ?? []),
];

/** Run `run` now, or once the guarded ranges `ranges` touches are unlocked. */
export function runAfterAllowedRangeUnlock(
  store: SpreadsheetStore,
  ranges: readonly Range[],
  run: () => void,
): void {
  if (!deferForAllowedRangeUnlock(store, ranges, run)) run();
}
