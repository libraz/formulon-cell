import { addrKey } from '../engine/address.js';
import { type ConditionalCellOverlay, evaluateConditional } from '../render/conditional.js';
import type { State } from '../store/store.js';
import { cellColorKey, normalizeColorKey } from './filter-colors.js';
import type { SortDirection, SortKey, SortOptions } from './sort.js';

export const compareCaseVariants = (left: string, right: string): number => {
  const n = Math.min(left.length, right.length);
  for (let i = 0; i < n; i += 1) {
    const l = left.charAt(i);
    const r = right.charAt(i);
    if (l === r) continue;
    const leftUpper = l !== l.toLowerCase();
    const rightUpper = r !== r.toLowerCase();
    if (leftUpper !== rightUpper) return leftUpper ? 1 : -1;
  }
  return 0;
};

export const normalizedSortKeys = (opts: SortOptions): SortKey[] => {
  const keys = opts.keys?.length ? opts.keys : [{ byCol: opts.byCol, direction: opts.direction }];
  const out: SortKey[] = [];
  for (const key of keys) {
    if (!Number.isInteger(key.byCol)) continue;
    const direction = key.direction === 'desc' ? 'desc' : 'asc';
    const sortOn = key.sortOn ?? 'value';
    out.push({
      byCol: key.byCol,
      direction,
      ...(sortOn !== 'value' ? { sortOn } : {}),
      ...(key.color ? { color: key.color } : {}),
      ...(key.icon ? { icon: { ...key.icon } } : {}),
      ...(key.customList ? { customList: [...key.customList] } : {}),
    });
  }
  return out;
};

const normalizeListKey = (value: string): string => value.trim().toLocaleLowerCase();

type SortValueKind = 'number' | 'text' | 'bool' | 'error' | 'blank' | 'color' | 'custom';

const customListIndex = (value: string, lists: readonly (readonly string[])[]): number | null => {
  const key = normalizeListKey(value);
  for (const candidate of lists) {
    const idx = candidate.findIndex((item) => normalizeListKey(item) === key);
    if (idx >= 0) return idx;
  }
  return null;
};

export interface CellSortKey {
  kind: SortValueKind;
  n?: number;
  s?: string;
  match?: boolean;
  customIndex?: number | null;
}

/** The conditional formatting overlays of `state`, computed once per state for an icon sort. */
const overlayCache = new WeakMap<State, ReadonlyMap<string, ConditionalCellOverlay>>();
const conditionalOverlays = (state: State): ReadonlyMap<string, ConditionalCellOverlay> => {
  let overlays = overlayCache.get(state);
  if (!overlays) {
    overlays = evaluateConditional(state);
    overlayCache.set(state, overlays);
  }
  return overlays;
};

export const sortKeyForCell = (
  state: State,
  sheet: number,
  line: number,
  key: SortKey,
  builtInLists: readonly (readonly string[])[],
  horizontal = false,
): CellSortKey => {
  const sortOn = key.sortOn ?? 'value';
  const row = horizontal ? key.byCol : line;
  const col = horizontal ? line : key.byCol;
  if (sortOn === 'cellIcon') {
    const overlay = conditionalOverlays(state).get(addrKey({ sheet, row, col }));
    return {
      kind: 'color',
      match: !!key.icon && overlay?.iconKind === key.icon.set && overlay.iconSlot === key.icon.slot,
    };
  }
  if (sortOn === 'cellColor' || sortOn === 'fontColor') {
    const fmt = state.format.formats.get(addrKey({ sheet, row, col }));
    return {
      kind: 'color',
      match: !!key.color && cellColorKey(fmt, sortOn) === normalizeColorKey(key.color),
    };
  }
  const keyCell = state.data.cells.get(addrKey({ sheet, row, col }));
  if (!keyCell) return { kind: 'blank' };
  const v = keyCell.value;
  if (sortOn === 'customList') {
    const value = v.kind === 'text' ? v.value : v.kind === 'number' ? String(v.value) : '';
    return {
      kind: 'custom',
      customIndex: value
        ? customListIndex(value, key.customList ? [key.customList] : builtInLists)
        : null,
    };
  }
  if (v.kind === 'number') return { kind: 'number', n: v.value };
  if (v.kind === 'text') return { kind: 'text', s: v.value };
  if (v.kind === 'bool') return { kind: 'bool', n: v.value ? 1 : 0 };
  if (v.kind === 'error') return { kind: 'error' };
  return { kind: 'blank' };
};

export const compareSortKeys = (
  a: CellSortKey,
  b: CellSortKey,
  direction: SortDirection,
  compareText: (left: string, right: string) => number,
  matchCase = false,
): number => {
  const dir = direction === 'desc' ? -1 : 1;
  if (a.kind === 'color' || b.kind === 'color') {
    const av = a.kind === 'color' && a.match === true ? 0 : 1;
    const bv = b.kind === 'color' && b.match === true ? 0 : 1;
    return dir * (av - bv);
  }
  if (a.kind === 'custom' || b.kind === 'custom') {
    const av =
      a.kind === 'custom' && a.customIndex != null ? a.customIndex : Number.POSITIVE_INFINITY;
    const bv =
      b.kind === 'custom' && b.customIndex != null ? b.customIndex : Number.POSITIVE_INFINITY;
    return dir * (av - bv);
  }
  // Blanks sink to bottom regardless of direction, matching spreadsheet sort.
  if (a.kind === 'blank' && b.kind === 'blank') return 0;
  if (a.kind === 'blank') return 1;
  if (b.kind === 'blank') return -1;
  const rank: Record<'number' | 'text' | 'bool' | 'error', number> = {
    number: 0,
    text: 1,
    bool: 2,
    error: 3,
  };
  if (a.kind !== b.kind) return dir * (rank[a.kind] - rank[b.kind]);
  switch (a.kind) {
    case 'number':
    case 'bool':
      return dir * ((a.n ?? 0) - (b.n ?? 0));
    case 'text':
      return (
        dir *
        (compareText(a.s ?? '', b.s ?? '') ||
          (matchCase ? compareCaseVariants(a.s ?? '', b.s ?? '') : 0))
      );
    case 'error':
      // Errors retain their source order, matching Excel's stable sort.
      return 0;
    default:
      return 0;
  }
};
