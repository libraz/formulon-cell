/** Sheet drawing stack order for every drawing kind: plan the move, write it to the engine, undo/redo steps, z-index, stack position. */

import type { WorkbookHandle } from '../engine/workbook-handle.js';
import {
  type DrawingStackEntry,
  type DrawingState,
  sheetDrawingStack,
  writeDrawingOrder,
} from '../store/drawing-order.js';
import { mutators, type SpreadsheetStore } from '../store/store.js';

export type SessionIllustrationArrangeAction =
  | 'bring-forward'
  | 'send-backward'
  | 'bring-front'
  | 'send-back';

/** Put `order` back and restack the engine's objects of `sheet` to match. */
export const settleDrawingOrder = (
  store: SpreadsheetStore,
  wb: WorkbookHandle,
  sheet: number,
  order: readonly string[],
): void => {
  mutators.setDrawingOrder(store, order);
  if (!writeDrawingOrder(wb, store.getState(), sheet)) {
    throw new Error('drawing order restore failed');
  }
};

/** A planned arrange step: the sheet's stack after it, back to front. */
const planDrawingArrange = (
  state: DrawingState,
  sheet: number,
  id: string,
  action: SessionIllustrationArrangeAction,
): readonly DrawingStackEntry[] | null => {
  const stack = sheetDrawingStack(state, sheet);
  const rank = stack.findIndex((candidate) => candidate.id === id);
  const entry = stack[rank];
  if (!entry) return null;
  const target =
    action === 'bring-front'
      ? stack.length - 1
      : action === 'send-back'
        ? 0
        : action === 'bring-forward'
          ? Math.min(stack.length - 1, rank + 1)
          : Math.max(0, rank - 1);
  if (target === rank) return null;
  const next = stack.filter((candidate) => candidate !== entry);
  next.splice(target, 0, entry);
  return next;
};

/** History steps that put the drawing order back and forward again. */
export interface DrawingOrderSteps {
  readonly undo: () => void;
  readonly redo: () => void;
}

/**
 * Move drawing `id` of `sheet` one step or to an end of its sheet's stack, the
 * way the spreadsheet's arrange commands do for every kind. The store order
 * changes and the engine follows it. Null when the drawing is already there or
 * the engine refuses.
 */
export function arrangeDrawing(
  store: SpreadsheetStore,
  sheet: number,
  id: string,
  action: SessionIllustrationArrangeAction,
  wb?: WorkbookHandle | null,
): DrawingOrderSteps | null {
  const state = store.getState();
  const stack = planDrawingArrange(state, sheet, id, action);
  if (!stack) return null;
  const before = state.drawings.order;
  mutators.restackDrawings(
    store,
    stack.map((entry) => entry.id),
  );
  const after = store.getState().drawings.order;
  const apply = (order: readonly string[]): boolean => {
    mutators.setDrawingOrder(store, order);
    return !wb || writeDrawingOrder(wb, store.getState(), sheet);
  };
  if (wb && !writeDrawingOrder(wb, store.getState(), sheet)) {
    apply(before);
    return null;
  }
  const replay = (order: readonly string[], phase: 'undo' | 'redo') => (): void => {
    if (!apply(order)) throw new Error(`drawing arrange ${phase} failed`);
  };
  return { undo: replay(before, 'undo'), redo: replay(after, 'redo') };
}

/** The z-index of each drawing panel on `sheet`: its place in the stack from 1,
 *  and the selected panel over every kind. */
export function drawingPanelZIndex(
  state: DrawingState,
  sheet: number,
  selectedId: string | null,
): (id: string) => string {
  const stack = sheetDrawingStack(state, sheet);
  return (id) =>
    String(id === selectedId ? stack.length + 1 : stack.findIndex((entry) => entry.id === id) + 1);
}

/** Where `activeId` sits in a sheet's drawing stack, listed back to front:
 *  whether it is in the stack, and whether nothing lies in front of or
 *  behind it to bring it forward or send it backward past. */
export function arrangeStackPosition(
  stack: readonly { id: string }[],
  activeId: string | null,
): { hasTarget: boolean; atFront: boolean; atBack: boolean } {
  const index = activeId === null ? -1 : stack.findIndex((item) => item.id === activeId);
  const hasTarget = index >= 0;
  return {
    hasTarget,
    atFront: !hasTarget || index === stack.length - 1,
    atBack: !hasTarget || index === 0,
  };
}
