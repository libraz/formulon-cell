/** Visible page-band runs on each axis, and the clip to the data area. */

import { bandIndexAt, type SheetPagination } from '../../commands/pagination.js';
import { type AxisLayout, gridOriginX, gridOriginY, type ViewState } from '../geometry.js';
import type { ChromePaintContext } from './chrome-context.js';

/** A stretch of one axis that is visible on screen and belongs to one page. */
export interface BandRun {
  /** Index into `pagination.rowBands` / `colBands`. -1 before the first page. */
  band: number;
  /** Screen position of the run's first cell edge, in laid-out coordinates. */
  start: number;
  /** Screen position past the run's last cell edge. */
  end: number;
  /** The run begins at the band's own first index, so the page's leading
   *  margin is on screen above / left of it. */
  opens: boolean;
  /** The run reaches the band's last index, so the trailing margin follows. */
  closes: boolean;
  /** Screen span of the page's paper, when the run reaches a page edge. */
  paperStart?: number;
  paperEnd?: number;
}

export function runsFor(
  axis: AxisLayout,
  bands: SheetPagination['rowBands'],
  origin: number,
): BandRun[] {
  const runs: BandRun[] = [];
  for (const index of axis.visible) {
    const pos = axis.positionAt.get(index);
    const size = axis.sizeAt.get(index);
    if (pos === undefined || size === undefined) continue;
    const band = bandIndexAt(bands, index);
    const last = runs[runs.length - 1];
    if (last && last.band === band) {
      last.end = origin + pos + size;
      last.closes = band >= 0 && index === bands[band]?.end;
      continue;
    }
    runs.push({
      band,
      start: origin + pos,
      end: origin + pos + size,
      opens: band >= 0 && index === bands[band]?.start,
      closes: band >= 0 && index === bands[band]?.end,
    });
  }
  return runs;
}

/** Restrict painting to the data area so page chrome never bleeds into the
 *  row / column header rails. */
export function clipToData(pc: ChromePaintContext, state: ViewState): void {
  const { ctx, cssWidth, cssHeight } = pc;
  const ox = gridOriginX(state.layout);
  const oy = gridOriginY(state.layout);
  const left = state.layout.rtl ? 0 : ox;
  const width = Math.max(0, cssWidth - ox);
  ctx.beginPath();
  ctx.rect(left, oy, width, Math.max(0, cssHeight - oy));
  ctx.clip();
}
