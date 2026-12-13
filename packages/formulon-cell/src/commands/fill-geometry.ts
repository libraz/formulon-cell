import { MAX_COL, MAX_ROW } from '../engine/address.js';
import type { Range } from '../engine/types.js';

/** Range arithmetic for the fill handle and directional fill. */
/** Compute the dest range for a drag from the source's bottom-right corner
 *  to a target cell (the cursor position). Spreadsheets lock the extension to
 *  whichever axis is most extended — diagonal drags don't extend both axes
 *  (unless the target is fully inside both). */
export function fillDestFor(src: Range, target: { row: number; col: number }): Range {
  // Decide whether to extend rows or cols based on which delta is larger.
  const dRow =
    target.row > src.r1 ? target.row - src.r1 : target.row < src.r0 ? src.r0 - target.row : 0;
  const dCol =
    target.col > src.c1 ? target.col - src.c1 : target.col < src.c0 ? src.c0 - target.col : 0;
  if (dRow === 0 && dCol === 0) return src;
  if (dRow >= dCol) {
    return target.row > src.r1
      ? { sheet: src.sheet, r0: src.r0, c0: src.c0, r1: target.row, c1: src.c1 }
      : { sheet: src.sheet, r0: target.row, c0: src.c0, r1: src.r1, c1: src.c1 };
  }
  return target.col > src.c1
    ? { sheet: src.sheet, r0: src.r0, c0: src.c0, r1: src.r1, c1: target.col }
    : { sheet: src.sheet, r0: src.r0, c0: target.col, r1: src.r1, c1: src.c1 };
}

/**
 * The range a fill-handle drag keeps when it is pulled back inside the source.
 * `target` is the cell under the pointer; `dx`/`dy` are the pointer's pixel offsets
 * from the handle, and the larger one decides the axis (vertical on a tie).
 * Null when the pointer is outside the source or leaves it unchanged.
 */
export function fillShrinkFor(
  src: Range,
  target: { row: number; col: number },
  delta: { dx: number; dy: number },
): Range | null {
  if (target.row < src.r0 || target.row > src.r1 || target.col < src.c0 || target.col > src.c1) {
    return null;
  }
  if (Math.abs(delta.dy) >= Math.abs(delta.dx)) {
    return target.row === src.r1 ? null : { ...src, r1: target.row };
  }
  return target.col === src.c1 ? null : { ...src, c1: target.col };
}

/** The cells a shrink from `src` down to `kept` drops: the trailing rows or columns. */
export function fillShrinkDropped(src: Range, kept: Range): Range {
  return kept.r1 < src.r1 ? { ...src, r0: kept.r1 + 1 } : { ...src, c0: kept.c1 + 1 };
}

/** The cells a fill of `src` into `dest` writes: `dest` without the source rows or columns. */
export function fillOutputRange(src: Range, dest: Range): Range {
  if (dest.r1 > src.r1) return { ...dest, r0: src.r1 + 1 };
  if (dest.r0 < src.r0) return { ...dest, r1: src.r0 - 1 };
  if (dest.c1 > src.c1) return { ...dest, c0: src.c1 + 1 };
  if (dest.c0 < src.c0) return { ...dest, c1: src.c0 - 1 };
  return dest;
}

/**
 * The range a directional fill works on. A single row or column has no source inside the
 * selection, so the fill takes the adjacent cell on the source side, as Ctrl+D / Ctrl+R do.
 */
export function fillDirectionRange(
  range: Range,
  direction: 'down' | 'right' | 'up' | 'left',
): Range {
  if (direction === 'down' && range.r0 === range.r1 && range.r0 > 0) {
    return { ...range, r0: range.r0 - 1 };
  }
  if (direction === 'up' && range.r0 === range.r1 && range.r1 < MAX_ROW) {
    return { ...range, r1: range.r1 + 1 };
  }
  if (direction === 'right' && range.c0 === range.c1 && range.c0 > 0) {
    return { ...range, c0: range.c0 - 1 };
  }
  if (direction === 'left' && range.c0 === range.c1 && range.c1 < MAX_COL) {
    return { ...range, c1: range.c1 + 1 };
  }
  return range;
}
