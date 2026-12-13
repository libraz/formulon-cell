/** The Page Break Preview pass. */

import { pageNumberOf, type SheetPagination } from '../../commands/pagination.js';
import type { PageSetup } from '../../store/store.js';
import type { ResolvedTheme } from '../../theme/resolve.js';
import { type AxisLayout, gridOriginX, gridOriginY, mirrorX, type ViewState } from '../geometry.js';
import { wholePointAdvances } from '../text-metrics.js';
import type { ChromePaintContext } from './chrome-context.js';
import { clipToData, runsFor } from './page-runs.js';

/** A line the user can drag in Page Break Preview. */
export interface PageBreakHandle {
  axis: 'row' | 'col';
  /** A page boundary, or the trailing edge of the printed area — dragging the
   *  latter resizes the print area instead of moving a break. */
  kind: 'break' | 'printArea';
  /** Index the page starts at — the break sits immediately before it. For a
   *  print-area edge this is the last printed index. */
  index: number;
  /** Screen coordinate of the line on its own axis. */
  position: number;
  manual: boolean;
}

/** Pointer slack around a break line, in pixels. */
export const PAGE_BREAK_GRAB = 4;

/** Page Break Preview on the Mac desktop (sRGB): the non-printing area and
 *  the print-area frame. */
const MAC_PAGE_OUTSIDE = '#a0a0a0';
const MAC_PRINT_AREA_FRAME = '#0008d0';
/** Excel Mac page label: grey (150,150,150), regular, its font size a fixed
 *  share of the page width (ink 170 of 570 device px, 37 px tall). */
const MAC_PAGE_WATERMARK = '#969696';
const MAC_WATERMARK_SIZE_PER_WIDTH = 0.074;
/** Excel Mac automatic break: 2 pt dashed 9 on, 3 off, in the frame blue. */
const MAC_AUTO_BREAK = { width: 2, dash: [9, 3] } as const;

/**
 * Page Break Preview: wash out everything that will not print, frame the print
 * area, draw every page boundary, and number the pages. Runs after the cells so
 * the lines sit on top, and before the selection so the active outline still
 * reads clearly. Returns the lines the user can drag.
 */
export function paintPageBreakPreview(
  pc: ChromePaintContext,
  state: ViewState,
  theme: ResolvedTheme,
  pagination: SheetPagination,
  setup: PageSetup,
  pageLabel: (page: number) => string,
  cols: AxisLayout,
  rows: AxisLayout,
): PageBreakHandle[] {
  const { ctx, dpr, cssWidth, cssHeight } = pc;
  const layout = state.layout;
  const ox = gridOriginX(layout);
  const oy = gridOriginY(layout);
  const rowRuns = runsFor(rows, pagination.rowBands, oy);
  const colRuns = runsFor(cols, pagination.colBands, ox);
  const handles: PageBreakHandle[] = [];

  ctx.save();
  clipToData(pc, state);

  // Cells past the printed extent are still editable but never print, so they
  // get the same wash the desktop preview uses. The frame traces the printed
  // range itself, not the page it ends on — a print area of A1:F5 is framed at
  // F5 even though page 1 reaches much further.
  const liveRows = rowRuns.filter((run) => isLiveBand(pagination, run.band, 'row'));
  const liveCols = colRuns.filter((run) => isLiveBand(pagination, run.band, 'col'));
  const printBottom = trailingEdge(rows, pagination.content.row, oy, cssHeight);
  const printTrail = trailingEdge(cols, pagination.content.col, ox, cssWidth);
  const printTop = leadingEdge(rows, pagination.origin.row, oy, oy);
  const printLead = leadingEdge(cols, pagination.origin.col, ox, ox);
  const mac = wholePointAdvances(layout);
  ctx.fillStyle = mac ? MAC_PAGE_OUTSIDE : theme.pageOutside;
  ctx.fillRect(0, oy, cssWidth, Math.max(0, printTop - oy));
  ctx.fillRect(0, printBottom, cssWidth, Math.max(0, cssHeight - printBottom));
  const bandH = Math.max(0, printBottom - printTop);
  const leadW = Math.max(0, printLead - ox);
  ctx.fillRect(mirrorX(layout, ox, leadW), printTop, leadW, bandH);
  const trailW = Math.max(0, cssWidth - printTrail);
  ctx.fillRect(mirrorX(layout, printTrail, trailW), printTop, trailW, bandH);

  // Page numbers, centred on the page they belong to.
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = mac ? MAC_PAGE_WATERMARK : theme.pageNumberFg;
  for (const rowRun of liveRows) {
    // The last page is usually only part-filled, so the number centres on the
    // printed part of it rather than on the empty paper below.
    const bottom = Math.min(rowRun.end, printBottom);
    for (const colRun of liveCols) {
      const page = pageNumberOf(pagination, rowRun.band, colRun.band, setup.pageOrder);
      if (page <= 0) continue;
      // Page Break Preview keeps the continuous cell grid. Native paper
      // origins belong to Page Layout, whose gaps move each band; applying
      // them here would place the watermark far away from a narrow band.
      const trail = Math.min(colRun.end, printTrail);
      const w = trail - colRun.start;
      const h = bottom - rowRun.start;
      // Below this the number would be unreadable and would only obscure the
      // cells it sits on, so the page goes unlabelled. The desktop on the Mac
      // scales a regular-weight label with the page width instead.
      if (!mac && (w < 48 || h < 24)) continue;
      const size = mac
        ? w * MAC_WATERMARK_SIZE_PER_WIDTH
        : Math.min(72, Math.max(20, Math.min(w, h) / 3));
      ctx.font = `${mac ? 400 : 700} ${size}px ${theme.fontUi}`;
      ctx.fillText(
        pageLabel(page),
        mirrorX(layout, colRun.start + w / 2),
        rowRun.start + h / 2,
        w - 16,
      );
    }
  }

  // Break lines. The frame around the print area is the same weight as a
  // manual break, which is what the desktop preview does.
  const align = 0.5 / dpr;
  const strokeLine = (
    axis: 'row' | 'col',
    position: number,
    manual: boolean,
    index: number,
  ): void => {
    const macAuto = mac && !manual;
    ctx.strokeStyle = macAuto
      ? MAC_PRINT_AREA_FRAME
      : manual
        ? theme.pageBreakManual
        : theme.pageBreakAuto;
    ctx.lineWidth = macAuto ? MAC_AUTO_BREAK.width : (manual ? 2.5 : 1.5) / dpr;
    ctx.setLineDash(macAuto ? [...MAC_AUTO_BREAK.dash] : manual ? [] : [6 / dpr, 4 / dpr]);
    ctx.beginPath();
    if (macAuto) {
      // Centred on the page boundary.
      if (axis === 'row') {
        ctx.moveTo(ox, position);
        ctx.lineTo(cssWidth, position);
      } else {
        ctx.moveTo(position, oy);
        ctx.lineTo(position, cssHeight);
      }
    } else if (axis === 'row') {
      const y = Math.round(position) + align;
      ctx.moveTo(ox, y);
      ctx.lineTo(cssWidth, y);
    } else {
      const x = Math.round(position) + align;
      ctx.moveTo(x, oy);
      ctx.lineTo(x, cssHeight);
    }
    ctx.stroke();
    handles.push({ axis, kind: 'break', index, position, manual });
  };

  // Only the printed pages get boundaries; the blank paper past the data has
  // no breaks to show and the desktop preview leaves it plain grey.
  for (const run of rowRuns) {
    const band = pagination.rowBands[run.band];
    if (!band || !run.opens || run.band === 0) continue;
    if (!isLiveBand(pagination, run.band, 'row')) continue;
    strokeLine('row', run.start, band.manual, band.start);
  }
  for (const run of colRuns) {
    const band = pagination.colBands[run.band];
    if (!band || !run.opens || run.band === 0) continue;
    if (!isLiveBand(pagination, run.band, 'col')) continue;
    strokeLine('col', mirrorX(layout, run.start), band.manual, band.start);
  }

  // Outer frame — the printed extent's trailing edges.
  ctx.setLineDash([]);
  if (mac) {
    // The desktop boxes the printed range: 1 pt on the leading edges just
    // inside it, 3 pt on the trailing edges centred on their gridlines.
    const w = Math.max(0, printTrail - printLead);
    const h = Math.max(0, printBottom - printTop);
    ctx.fillStyle = MAC_PRINT_AREA_FRAME;
    ctx.fillRect(mirrorX(layout, printLead, 1), printTop, 1, h);
    ctx.fillRect(mirrorX(layout, printLead, w), printTop, w, 1);
    ctx.fillRect(mirrorX(layout, printTrail - 2, 3), printTop, 3, h + 1);
    ctx.fillRect(mirrorX(layout, printLead, w + 1), printBottom - 2, w + 1, 3);
  }
  ctx.strokeStyle = theme.pageBreakManual;
  ctx.lineWidth = 2.5 / dpr;
  ctx.beginPath();
  const frameBottom = Math.round(printBottom) + align;
  ctx.moveTo(ox, frameBottom);
  ctx.lineTo(cssWidth, frameBottom);
  const frameTrail = Math.round(mirrorX(layout, printTrail)) + align;
  ctx.moveTo(frameTrail, oy);
  ctx.lineTo(frameTrail, cssHeight);
  // A print area that does not start at A1 has leading edges of its own; when
  // it does start there these land on the grid origin and read as the rail.
  const frameTop = Math.round(leadingEdge(rows, pagination.origin.row, oy, oy)) + align;
  ctx.moveTo(ox, frameTop);
  ctx.lineTo(cssWidth, frameTop);
  const frameLead =
    Math.round(mirrorX(layout, leadingEdge(cols, pagination.origin.col, ox, ox))) + align;
  ctx.moveTo(frameLead, oy);
  ctx.lineTo(frameLead, cssHeight);
  if (!mac) ctx.stroke();
  // Dragging the frame grows or shrinks what prints, so it is a handle too.
  handles.push({
    axis: 'row',
    kind: 'printArea',
    index: pagination.content.row,
    position: printBottom,
    manual: true,
  });
  handles.push({
    axis: 'col',
    kind: 'printArea',
    index: pagination.content.col,
    position: mirrorX(layout, printTrail),
    manual: true,
  });

  // The line following the pointer mid-drag. The pages only reflow on drop,
  // so until then this is the only thing that moves.
  const dragPreview = state.ui.pageBreakDrag;
  if (dragPreview) {
    ctx.strokeStyle = theme.pageBreakManual;
    ctx.lineWidth = 2.5 / dpr;
    ctx.setLineDash([4 / dpr, 3 / dpr]);
    ctx.beginPath();
    if (dragPreview.axis === 'row') {
      const y = Math.round(dragPreview.position) + align;
      ctx.moveTo(ox, y);
      ctx.lineTo(cssWidth, y);
    } else {
      const x = Math.round(dragPreview.position) + align;
      ctx.moveTo(x, oy);
      ctx.lineTo(x, cssHeight);
    }
    ctx.stroke();
  }

  ctx.setLineDash([]);
  ctx.textAlign = 'left';
  ctx.restore();

  return handles;
}

/** Screen coordinate just past `index` on its axis. When the index has
 *  scrolled out of view the answer collapses to whichever end of the viewport
 *  it left by, so the wash still covers the right side of the boundary. */
function trailingEdge(axis: AxisLayout, index: number, origin: number, limit: number): number {
  const pos = axis.positionAt.get(index);
  if (pos !== undefined) return origin + pos + (axis.sizeAt.get(index) ?? 0);
  const first = axis.visible[0];
  if (first !== undefined && index < first) return origin;
  return limit;
}

/** Screen coordinate of `index`'s leading edge, clamped to the viewport when
 *  the index has scrolled out of view. */
function leadingEdge(axis: AxisLayout, index: number, origin: number, fallback: number): number {
  const pos = axis.positionAt.get(index);
  return pos === undefined ? fallback : origin + pos;
}

function isLiveBand(pagination: SheetPagination, band: number, axis: 'row' | 'col'): boolean {
  if (band < 0) return false;
  const bands = axis === 'row' ? pagination.rowBands : pagination.colBands;
  const limit = axis === 'row' ? pagination.content.row : pagination.content.col;
  const entry = bands[band];
  return !!entry && entry.start <= limit;
}
