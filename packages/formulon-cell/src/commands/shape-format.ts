import { displayRotation, flippedRotation } from '../engine/drawing-geometry.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type {
  SessionIllustration,
  SessionShapeKind,
  SessionShapeLineDash,
  SpreadsheetStore,
} from '../store/store.js';
import type { History } from './history.js';
import {
  canTransformIllustration,
  type SessionIllustrationPatch,
  updateSessionIllustration,
} from './session-illustration.js';

/** The fill of a shape that has not been given one and has no engine style to read: accent 1 of
 *  the default theme. */
export const DEFAULT_SHAPE_COLOR = '#156082';

/** The outline of a filled shape that has not been given one and has no engine style to read. */
export const DEFAULT_SHAPE_OUTLINE_COLOR = '#042433';

/** The outline weight of a shape that has not been given one and has no engine style to read, in
 *  points. */
export const DEFAULT_SHAPE_LINE_WIDTH = 1.5;

/** The heaviest outline the spreadsheet accepts, in points. */
export const MAX_SHAPE_LINE_WIDTH = 1584;

/** The Weight entries of Shape Outline, in points. */
export const SHAPE_LINE_WEIGHTS: readonly number[] = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

/** The Dashes entries of Shape Outline, in menu order. */
export const SHAPE_LINE_DASHES = [
  'solid',
  'roundDot',
  'squareDot',
  'dash',
  'dashDot',
  'longDash',
  'longDashDot',
  'longDashDotDot',
] as const satisfies readonly SessionShapeLineDash[];

/** Each dash style's dash and gap lengths, in multiples of the line width. */
const DASH_PATTERNS: Record<SessionShapeLineDash, readonly number[]> = {
  solid: [],
  roundDot: [0, 2],
  squareDot: [1, 1],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
  longDash: [8, 3],
  longDashDot: [8, 3, 1, 3],
  longDashDotDot: [8, 3, 1, 3, 1, 3],
  dot: [1, 3],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

/** The SVG stroke of `dash` at `width` pixels: its dash array (none for solid)
 *  and its line cap. A round dot is a zero-length dash with a round cap. */
export const shapeDashStroke = (
  dash: SessionShapeLineDash,
  width: number,
): { dasharray: string; linecap: 'round' | 'butt' } => ({
  dasharray: DASH_PATTERNS[dash].map((step) => step * width).join(' ') || 'none',
  linecap: dash === 'roundDot' ? 'round' : 'butt',
});

/** Lines and arrows are all outline; they have no fill. */
export const shapeHasFill = (item: SessionIllustration): boolean =>
  item.kind === 'shape' && item.shape !== 'line' && item.shape !== 'arrow';

/** Corner guide units: the whole shorter side, the default corner and the largest corner. */
const CORNER_ADJ_UNIT = 100000;
const DEFAULT_CORNER_ADJ = 16667;
const MAX_CORNER_ADJ = 50000;

/** The corner radius of a `w` x `h` shape, in pixels: only a rounded rectangle has one. */
export const shapeCornerRadius = (item: SessionIllustration, w: number, h: number): number =>
  item.shape === 'rounded-rectangle'
    ? ((item.cornerAdj ?? DEFAULT_CORNER_ADJ) / CORNER_ADJ_UNIT) * Math.min(w, h)
    : 0;

/** The corner guide that draws a radius of `px` pixels on a `w` x `h` shape, kept within the preset's range. */
export const cornerAdjForRadius = (px: number, w: number, h: number): number =>
  Math.min(
    MAX_CORNER_ADJ,
    Math.max(0, Math.round((px / Math.max(1, Math.min(w, h))) * CORNER_ADJ_UNIT)),
  );

/** The fill colour of a shape, or null for No Fill. */
export const shapeFillColor = (item: SessionIllustration): string | null =>
  shapeHasFill(item) && item.opacity !== 0
    ? (item.color ?? item.nativeFillStyle?.css ?? DEFAULT_SHAPE_COLOR)
    : null;

/** Whether the shape has No Outline. A zero weight also reads as off. */
const shapeOutlineHidden = (item: SessionIllustration): boolean =>
  item.lineHidden === true || item.lineWidth === 0;

/** The outline colour of a shape, or null for No Outline. A line that has not
 *  been given an outline colour is drawn in its own colour. */
export const shapeOutlineColor = (item: SessionIllustration): string | null => {
  if (shapeOutlineHidden(item)) return null;
  if (item.lineColor) return item.lineColor;
  if (!shapeHasFill(item) && item.color) return item.color;
  if (item.nativeLineStyle) return item.nativeLineStyle.css;
  return shapeHasFill(item) ? DEFAULT_SHAPE_OUTLINE_COLOR : DEFAULT_SHAPE_COLOR;
};

/** The outline weight of a shape in points, or null for No Outline. */
export const shapeOutlineWeight = (item: SessionIllustration): number | null =>
  shapeOutlineHidden(item) ? null : shapeStoredWeight(item);

/** The outline weight in points, kept while the outline is off. */
export const shapeStoredWeight = (item: SessionIllustration): number =>
  item.lineWidth || item.nativeLineStyle?.widthPt || DEFAULT_SHAPE_LINE_WIDTH;

/** The dash style of a shape's outline. */
export const shapeOutlineDash = (item: SessionIllustration): SessionShapeLineDash =>
  item.lineDash ?? 'solid';

/** The patch that gives the shape `color` as its fill, or No Fill when null. */
export const shapeFillPatch = (
  _item: SessionIllustration,
  color: string | null,
): SessionIllustrationPatch => (color === null ? { opacity: 0 } : { color, opacity: 1 });

/** The weight that turns an outline that was off back on: the one it had, or
 *  none (the default) when it was never set or was typed as zero. */
const visibleWeight = (item: SessionIllustration): number | undefined =>
  item.lineWidth || undefined;

/** The patch that gives the shape `color` as its outline, or No Outline when
 *  null. The weight is kept, so the outline comes back at it. */
export const shapeOutlinePatch = (
  item: SessionIllustration,
  color: string | null,
): SessionIllustrationPatch =>
  color === null
    ? { lineHidden: true }
    : { lineColor: color, lineHidden: undefined, lineWidth: visibleWeight(item) };

/** The patch that gives the outline `weight` points; it turns the outline on. */
export const shapeOutlineWeightPatch = (
  _item: SessionIllustration,
  weight: number,
): SessionIllustrationPatch => ({ lineWidth: weight, lineHidden: undefined });

/** The patch that gives the outline `dash`; it turns the outline on. */
export const shapeOutlineDashPatch = (
  item: SessionIllustration,
  dash: SessionShapeLineDash,
): SessionIllustrationPatch => ({
  lineDash: dash === 'solid' ? undefined : dash,
  lineHidden: undefined,
  lineWidth: visibleWeight(item),
});

/** Whether the shape's style can be changed: a shape drawn only as its
 *  bounding box has none of its own. */
export const shapeStyleEditable = (item: SessionIllustration): boolean =>
  item.kind === 'shape' && !item.nativeLocked;

/** Whether the fill can be restyled: one the cell cannot state stays as the file holds it. */
export const shapeFillEditable = (item: SessionIllustration): boolean =>
  shapeStyleEditable(item) && shapeHasFill(item) && !item.nativeFillOther;

/** Whether the outline can be restyled: one the cell cannot state stays as the file holds it. */
export const shapeOutlineEditable = (item: SessionIllustration): boolean =>
  shapeStyleEditable(item) && !item.nativeLineOther;

/** Whether Change Shape can make `item` a `kind`: lines and arrows are left out either way. */
export const shapeKindChangeable = (item: SessionIllustration, kind: SessionShapeKind): boolean =>
  shapeStyleEditable(item) && shapeHasFill(item) && kind !== 'line' && kind !== 'arrow';

const applyShapePatch = (
  store: SpreadsheetStore,
  item: SessionIllustration,
  patch: SessionIllustrationPatch,
  commandId: string,
  history: History | null,
  wb?: WorkbookHandle,
): SessionIllustration | null =>
  shapeStyleEditable(item)
    ? updateSessionIllustration(store, item.id, patch, history, wb, {
        origin: 'ribbon',
        commandId,
      })
    : null;

/** Shape Fill: one undo step. */
export function applySessionShapeFill(
  store: SpreadsheetStore,
  item: SessionIllustration,
  color: string | null,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  if (!shapeFillEditable(item)) return null;
  return applyShapePatch(store, item, shapeFillPatch(item, color), 'shapeFill', history, wb);
}

/** Shape Outline colour: one undo step. */
export function applySessionShapeOutline(
  store: SpreadsheetStore,
  item: SessionIllustration,
  color: string | null,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  if (!shapeOutlineEditable(item)) return null;
  return applyShapePatch(store, item, shapeOutlinePatch(item, color), 'shapeOutline', history, wb);
}

/** Shape Outline > Weight: one undo step. */
export function applySessionShapeOutlineWeight(
  store: SpreadsheetStore,
  item: SessionIllustration,
  weight: number,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  if (!(weight > 0) || !shapeOutlineEditable(item)) return null;
  const patch = shapeOutlineWeightPatch(item, weight);
  return applyShapePatch(store, item, patch, 'shapeOutline', history, wb);
}

/** Shape Outline > Dashes: one undo step. */
export function applySessionShapeOutlineDash(
  store: SpreadsheetStore,
  item: SessionIllustration,
  dash: SessionShapeLineDash,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  if (!shapeOutlineEditable(item)) return null;
  const patch = shapeOutlineDashPatch(item, dash);
  return applyShapePatch(store, item, patch, 'shapeOutline', history, wb);
}

/** A turn or flip of a shape or picture, which a drawn-only shape refuses. */
const applyTransformPatch = (
  store: SpreadsheetStore,
  item: SessionIllustration,
  patch: SessionIllustrationPatch,
  history: History | null,
  wb?: WorkbookHandle,
): SessionIllustration | null =>
  canTransformIllustration(item)
    ? updateSessionIllustration(store, item.id, patch, history, wb, {
        origin: 'ribbon',
        commandId: 'shapeRotate',
      })
    : null;

/** Rotate Right 90° (90) or Rotate Left 90° (-90) of a shape or picture: one undo step. */
export function applySessionShapeRotation(
  store: SpreadsheetStore,
  item: SessionIllustration,
  stepDeg: number,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  const rotationDeg = displayRotation((item.rotationDeg ?? 0) + stepDeg);
  return applyTransformPatch(store, item, { rotationDeg }, history, wb);
}

/** Flip Horizontal or Flip Vertical of a shape or picture: toggles the flag and mirrors the rotation; one undo step. */
export function applySessionDrawingFlip(
  store: SpreadsheetStore,
  item: SessionIllustration,
  axis: 'horizontal' | 'vertical',
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  const key = axis === 'horizontal' ? 'flipH' : 'flipV';
  const patch = {
    [key]: item[key] ? undefined : true,
    rotationDeg: flippedRotation(item.rotationDeg),
  };
  return applyTransformPatch(store, item, patch, history, wb);
}

/** Change Shape: a new kind with the same paint, text and frame; one undo step. */
export function applySessionShapeKind(
  store: SpreadsheetStore,
  item: SessionIllustration,
  kind: SessionShapeKind,
  history: History | null = null,
  wb?: WorkbookHandle,
): SessionIllustration | null {
  if (!shapeKindChangeable(item, kind)) return null;
  return applyShapePatch(store, item, { shape: kind }, 'shapeChangeShape', history, wb);
}
