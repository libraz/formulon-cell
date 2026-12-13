/** Chart frame anchoring: new-chart anchor, anchor patch on move/resize, default centred frame. */
import {
  AnchorEditAs,
  AnchorKind,
  type DrawingAnchorInput,
  type DrawingAnchorPatch,
} from '@libraz/formulon';
import {
  EMU_PER_PX,
  placementForPixels,
  sessionPosition,
  twoCellAnchorForPixels,
  viewportZoom,
} from '../engine/drawing-geometry.js';
import type { EngineDrawingAnchor } from '../engine/types.js';
import { cellRectUnclamped, layoutForView } from '../render/geometry.js';
import type { SpreadsheetStore } from '../store/store.js';

/** Placement of a chart frame: its anchor kind, top-left cell and offset inside it, and its size, in EMU.
 *  A zero or omitted size keeps the current one. */
export interface ChartPlacement {
  anchorKind?: AnchorKind;
  editAs?: AnchorEditAs;
  row?: number;
  col?: number;
  rowOffEmu?: number;
  colOffEmu?: number;
  widthEmu?: number;
  heightEmu?: number;
}

/** Excel's default chart frame, 360 x 216 pt. */
const DEFAULT_FRAME_CX = 4_572_000;
const DEFAULT_FRAME_CY = 2_743_200;

/** A new chart's anchor: a two-cell anchor's box is sized by the placement's size. */
export const anchorInputOf = (placement: ChartPlacement): DrawingAnchorInput => ({
  ...(placement.anchorKind === undefined ? {} : { kind: placement.anchorKind }),
  ...(placement.editAs === undefined ? {} : { editAs: placement.editAs }),
  fromRow: placement.row ?? 0,
  fromCol: placement.col ?? 0,
  fromRowOffsetEmu: placement.rowOffEmu ?? 0,
  fromColOffsetEmu: placement.colOffEmu ?? 0,
  widthEmu: placement.widthEmu ?? 0,
  heightEmu: placement.heightEmu ?? 0,
});

/** `placement` applied to a chart at `current`, as an anchor update: a two-cell anchor
 *  takes its `to` marker from the frame the placement's size spans on the current view. */
export const anchorPatchOf = (
  store: SpreadsheetStore,
  current: EngineDrawingAnchor,
  placement: ChartPlacement,
): DrawingAnchorPatch => {
  const kind = placement.anchorKind ?? current.kind;
  const from = {
    fromRow: placement.row ?? current.fromRow,
    fromCol: placement.col ?? current.fromCol,
    fromRowOffsetEmu: placement.rowOffEmu ?? current.fromRowOffsetEmu,
    fromColOffsetEmu: placement.colOffEmu ?? current.fromColOffsetEmu,
  };
  const widthEmu = placement.widthEmu || current.widthEmu;
  const heightEmu = placement.heightEmu || current.heightEmu;
  if (kind !== AnchorKind.TwoCell) return { kind, ...from, widthEmu, heightEmu };
  const frame = sessionPosition(store, {
    ...current,
    ...from,
    kind: AnchorKind.OneCell,
    widthEmu,
    heightEmu,
  });
  const to = twoCellAnchorForPixels(store, frame, placement.editAs ?? current.editAs);
  return {
    kind,
    editAs: placement.editAs ?? current.editAs,
    ...from,
    toRow: to.toRow,
    toCol: to.toCol,
    toRowOffsetEmu: to.toRowOffsetEmu,
    toColOffsetEmu: to.toColOffsetEmu,
  };
};

/** Excel's default frame centred in the visible grid, as a two-cell anchor. */
export const defaultPlacement = (store: SpreadsheetStore): ChartPlacement => {
  const state = store.getState();
  const { viewport } = state;
  const fallback: ChartPlacement = {
    anchorKind: AnchorKind.TwoCell,
    editAs: AnchorEditAs.TwoCell,
    row: viewport.rowStart,
    col: viewport.colStart,
    rowOffEmu: 0,
    colOffEmu: 0,
    widthEmu: DEFAULT_FRAME_CX,
    heightEmu: DEFAULT_FRAME_CY,
  };
  try {
    const layout = layoutForView(state);
    const zoom = viewportZoom(store);
    const first = cellRectUnclamped(layout, viewport, viewport.rowStart, viewport.colStart);
    const last = cellRectUnclamped(
      layout,
      viewport,
      viewport.rowStart + Math.max(0, viewport.rowCount - 1),
      viewport.colStart + Math.max(0, viewport.colCount - 1),
    );
    const w = (DEFAULT_FRAME_CX / EMU_PER_PX) * zoom;
    const h = (DEFAULT_FRAME_CY / EMU_PER_PX) * zoom;
    const origin: EngineDrawingAnchor = {
      kind: AnchorKind.OneCell,
      editAs: AnchorEditAs.OneCell,
      fromRow: viewport.rowStart,
      fromCol: viewport.colStart,
      fromRowOffsetEmu: 0,
      fromColOffsetEmu: 0,
      toRow: 0,
      toCol: 0,
      toRowOffsetEmu: 0,
      toColOffsetEmu: 0,
      widthEmu: DEFAULT_FRAME_CX,
      heightEmu: DEFAULT_FRAME_CY,
    };
    const placed = placementForPixels(store, origin, {
      x: Math.max(first.x, (first.x + last.x + last.w - w) / 2),
      y: Math.max(first.y, (first.y + last.y + last.h - h) / 2),
      w,
      h,
    });
    return {
      ...fallback,
      row: placed.fromRow,
      col: placed.fromCol,
      rowOffEmu: placed.fromRowOffsetEmu,
      colOffEmu: placed.fromColOffsetEmu,
      widthEmu: placed.widthEmu,
      heightEmu: placed.heightEmu,
    };
  } catch {
    return fallback;
  }
};
