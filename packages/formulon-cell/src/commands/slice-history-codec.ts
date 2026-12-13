import type { SpreadsheetStore, State } from '../store/store.js';
import type { History, HistoryEntry } from './history.js';
import type { OperationIntent } from './interaction-policy.js';

/** How one store slice is snapshotted, restored and compared for history. */
export interface SliceCodec<T> {
  capture: (state: State) => T;
  apply: (store: SpreadsheetStore, snap: T, origin?: 'undo' | 'redo') => void;
  same: (a: T, b: T) => boolean;
  repeat?: () => void;
  intent?: OperationIntent;
  inverseIntent?: OperationIntent;
  replayAuthorization?: HistoryEntry['replayAuthorization'];
}

/** Run `mutate`, capturing the slice before and after, and push one entry
 *  unless the slice is unchanged. Runs `mutate` bare when `history` is null or
 *  replaying. */
export function recordSliceChange<T>(
  history: History | null,
  store: SpreadsheetStore,
  mutate: () => void,
  codec: SliceCodec<T>,
): void {
  if (!history || history.isReplaying()) {
    mutate();
    return;
  }
  const before = codec.capture(store.getState());
  mutate();
  const after = codec.capture(store.getState());
  if (codec.same(before, after)) return;
  history.push({
    undo: () => codec.apply(store, before, 'undo'),
    redo: () => codec.apply(store, after, 'redo'),
    repeat: codec.repeat,
    ...(codec.intent ? { intent: codec.intent } : {}),
    ...(codec.inverseIntent ? { inverseIntent: codec.inverseIntent } : {}),
    ...(codec.replayAuthorization ? { replayAuthorization: codec.replayAuthorization } : {}),
  });
}
