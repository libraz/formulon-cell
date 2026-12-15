import type { ChartFill, ChartLine, DrawingColor } from '@libraz/formulon';
import {
  AnchorEditAs,
  AnchorKind,
  ColorKind,
  DrawingObjectKind,
  FontScheme,
  ShapeTextAlign,
  ShapeTextAnchor,
  ShapeTextVert,
} from '@libraz/formulon';
import {
  DEFAULT_SHAPE_COLOR,
  shapeFillColor,
  shapeHasFill,
  shapeOutlineColor,
  shapeOutlineWeight,
  shapeStoredWeight,
} from '../commands/shape-format.js';
import { writeDrawingOrder } from '../store/drawing-order.js';
import type {
  SessionFontScheme,
  SessionIllustration,
  SessionLineEnd,
  SessionNativeColor,
  SessionShapeKind,
  SessionTextAlign,
  SessionTextAnchor,
  SessionTextVert,
  SpreadsheetStore,
  State,
} from '../store/store.js';
import {
  ANCHOR_KIND_ABSOLUTE,
  drawingAnchorOf,
  placementForAnchor,
  placementForPixels,
  sameAnchor,
  sessionPosition,
  twoCellAnchorForPixels,
} from './drawing-geometry.js';
import { dashStyleOf, engineDashOf, engineLineEnd, lineEndOf, lineEndsOf } from './line-style.js';
import { argbFromCssColor, cssColorFromArgb, renderedThemeColor } from './theme-color.js';
import type { EngineDrawingAnchor } from './types.js';
import type { WorkbookHandle } from './workbook-handle.js';
import type {
  EngineShape,
  EngineShapeInput,
  EngineShapePatch,
} from './workbook-handle-drawing-objects.js';

/** Where a shape without a frame is drawn, in grid pixels. */
export const DEFAULT_ILLUSTRATION_FRAME = { x: 300, y: 88, w: 160, h: 96 } as const;

/** Outline of a shape the overlay can only approximate. */
const LOCKED_OUTLINE_COLOR = '#7f7f7f';

/** The preset geometry each saved shape kind is written as. An arrow is a
 *  connector with a triangle at its end. */
const PRST_OF_KIND: Partial<Record<SessionShapeKind, string>> = {
  rectangle: 'rect',
  'rounded-rectangle': 'roundRect',
  oval: 'ellipse',
  triangle: 'triangle',
  diamond: 'diamond',
  line: 'line',
  arrow: 'straightConnector1',
};

const KIND_OF_PRST = new Map<string, SessionShapeKind>([
  ...(Object.entries(PRST_OF_KIND) as [SessionShapeKind, string][]).map(
    ([kind, prst]) => [prst, kind] as const,
  ),
  ['straightConnector1', 'line'],
]);

/** A straight line with a triangle at its end and nothing at its start is the arrow. */
const isArrowEnds = (head: SessionLineEnd | undefined, tail: SessionLineEnd | undefined): boolean =>
  head === undefined &&
  tail?.type === 'triangle' &&
  tail.width === undefined &&
  tail.length === undefined;

/** Whether the engine can store `item`. */
const shapeIsSaved = (item: SessionIllustration): boolean =>
  item.kind === 'shape' && item.shape !== undefined && PRST_OF_KIND[item.shape] !== undefined;

const isLineKind = (kind: SessionShapeKind | undefined): boolean =>
  kind === 'line' || kind === 'arrow';

/** `#rrggbb` of a CSS colour the engine can store; null for any other. */
const hexOf = (color: string | null | undefined): string | null => {
  const argb = color ? argbFromCssColor(color) : null;
  return argb === null ? null : cssColorFromArgb(argb);
};

/** How a shape paints its fill or outline: its style's (`unset`), a solid colour, nothing, or a paint
 *  the overlay cannot draw. */
type Paint = 'unset' | 'solid' | 'none' | 'other';

const paintOf = (paint: ChartFill | ChartLine | null): Paint => {
  if (paint === null) return 'unset';
  if (paint.other) return 'other';
  if (paint.none) return 'none';
  return paint.color !== null ? 'solid' : 'unset';
};

/** Transforms that set a colour's opacity; the shape's transparency writes them. */
const ALPHA_TRANSFORMS: ReadonlySet<string> = new Set(['alpha', 'alphaMod', 'alphaOff']);

/** A paint's colour: as drawn, and as the file stores it, less the opacity the transparency writes. */
const nativeColor = (
  wb: Pick<WorkbookHandle, 'resolveColorArgb'>,
  color: DrawingColor,
): SessionNativeColor => ({
  spec: {
    base: color.base,
    transforms: color.transforms.filter((transform) => !ALPHA_TRANSFORMS.has(transform.name)),
  },
  css: cssColorFromArgb(color.resolved?.argb ?? renderedThemeColor(wb, color.base).argb),
});

/** Whether the file's colour says more than the RGB the overlay would write for it. */
const keepsNativeColor = (color: DrawingColor): boolean =>
  color.base.kind !== ColorKind.Rgb ||
  color.transforms.some((transform) => !ALPHA_TRANSFORMS.has(transform.name));

/** The transparency a paint is drawn with. */
const drawnTransparencyPct = (paint: ChartFill | null): number =>
  paint?.color?.resolvedTransparencyPct ?? paint?.transparencyPct ?? 0;

/** The colour to write for `css`: the file's own while the shape still shows it. */
const colorInput = (
  css: string,
  native: SessionNativeColor | undefined,
): string | SessionNativeColor['spec'] =>
  native !== undefined && native.css === css ? native.spec : css;

const anchorInput = (anchor: EngineDrawingAnchor) => ({
  anchor: placementForAnchor(undefined, anchor),
});

/** The fill and outline fields that write `item`'s paint. A fill or outline colour the item does
 *  not set is left out, so the shape draws its style's. */
const paintInput = (item: SessionIllustration): Pick<EngineShapeInput, 'fill' | 'line'> => {
  const input: { -readonly [K in 'fill' | 'line']?: EngineShapeInput[K] } = {};
  // A paint the cell cannot state is never written: a colour sent for it replaces it.
  if (shapeHasFill(item) && !item.nativeFillOther) {
    const color = hexOf(shapeFillColor(item) ?? undefined);
    const transparencyPct = Math.round((1 - (item.opacity ?? 1)) * 100);
    if (item.opacity === 0 || shapeFillColor(item) === null) input.fill = { none: true };
    else if (item.color !== undefined || transparencyPct > 0) {
      input.fill = {
        color: colorInput(
          color ?? (hexOf(DEFAULT_SHAPE_COLOR) as string),
          item.nativeFill ?? item.nativeFillStyle,
        ),
        ...(transparencyPct > 0 ? { transparencyPct } : {}),
      };
    }
  }
  const weight = shapeOutlineWeight(item);
  const outline = hexOf(shapeOutlineColor(item));
  const ends = lineEndsOf(item);
  const dashInput = {
    ...(item.lineDash === undefined ? {} : { dash: engineDashOf(item.lineDash) }),
    ...(ends.head ? { headEnd: engineLineEnd(ends.head) } : {}),
    ...(ends.tail ? { tailEnd: engineLineEnd(ends.tail) } : {}),
  };
  // A line's own colour is its fill colour until an outline colour is set.
  const statedOutline = item.lineColor ?? (shapeHasFill(item) ? undefined : item.color);
  if (item.nativeLineOther) {
    input.line = { widthPt: shapeStoredWeight(item), ...dashInput };
  } else if (weight === null || outline === null) {
    input.line = { none: true, widthPt: shapeStoredWeight(item), ...dashInput };
  } else if (statedOutline === undefined) {
    const own = { ...(item.lineWidth ? { widthPt: item.lineWidth } : {}), ...dashInput };
    if (Object.keys(own).length > 0) input.line = own;
  } else {
    input.line = { color: colorInput(outline, item.nativeLine), widthPt: weight, ...dashInput };
  }
  return input;
};

/** The engine's value of each text direction. */
const ENGINE_TEXT_VERT: Record<SessionTextVert, ShapeTextVert> = {
  horz: ShapeTextVert.Horz,
  vert: ShapeTextVert.Vert,
  vert270: ShapeTextVert.Vert270,
  eaVert: ShapeTextVert.EaVert,
  wordArtVert: ShapeTextVert.WordArtVert,
  wordArtVertRtl: ShapeTextVert.WordArtVertRtl,
  mongolianVert: ShapeTextVert.MongolianVert,
};

const TEXT_VERT_OF_ENGINE = new Map(
  (Object.entries(ENGINE_TEXT_VERT) as [SessionTextVert, ShapeTextVert][]).map(
    ([token, value]) => [value, token] as const,
  ),
);

/** The engine's value of each text anchor and alignment. */
const ENGINE_TEXT_ANCHOR: Record<SessionTextAnchor, ShapeTextAnchor> = {
  t: ShapeTextAnchor.Top,
  ctr: ShapeTextAnchor.Center,
  b: ShapeTextAnchor.Bottom,
  just: ShapeTextAnchor.Justify,
  dist: ShapeTextAnchor.Distributed,
};

const ENGINE_TEXT_ALIGN: Record<SessionTextAlign, ShapeTextAlign> = {
  l: ShapeTextAlign.Left,
  ctr: ShapeTextAlign.Center,
  r: ShapeTextAlign.Right,
  just: ShapeTextAlign.Justify,
  dist: ShapeTextAlign.Distributed,
  justLow: ShapeTextAlign.JustifyLow,
  thaiDist: ShapeTextAlign.ThaiDistributed,
};

const tokensOf = <T extends string, V>(map: Record<T, V>): Map<V, T> =>
  new Map((Object.entries(map) as [T, V][]).map(([token, value]) => [value, token] as const));

const TEXT_ANCHOR_OF_ENGINE = tokensOf(ENGINE_TEXT_ANCHOR);
const TEXT_ALIGN_OF_ENGINE = tokensOf(ENGINE_TEXT_ALIGN);

const FONT_SCHEME_OF_ENGINE: ReadonlyMap<FontScheme, SessionFontScheme> = new Map([
  [FontScheme.Major, 'major'],
  [FontScheme.Minor, 'minor'],
  [FontScheme.None, 'none'],
]);

/** The text insets a shape states, keyed alike on the item and the engine shape. */
const TEXT_INSET_KEYS = [
  'textInsetLeftPt',
  'textInsetTopPt',
  'textInsetRightPt',
  'textInsetBottomPt',
] as const satisfies readonly (keyof SessionIllustration & keyof EngineShape)[];

/** The text anchor, alignment and insets `shape` states. */
const textFrameFromNative = (shape: EngineShape): Partial<SessionIllustration> => {
  const item: Partial<SessionIllustration> = {};
  const anchor =
    shape.textAnchor === null ? undefined : TEXT_ANCHOR_OF_ENGINE.get(shape.textAnchor);
  if (anchor !== undefined) item.textAnchor = anchor;
  const align = shape.textAlign === null ? undefined : TEXT_ALIGN_OF_ENGINE.get(shape.textAlign);
  if (align !== undefined) item.textAlign = align;
  for (const key of TEXT_INSET_KEYS) {
    const inset = shape[key];
    if (inset !== null) item[key] = inset;
  }
  return item;
};

/** The text anchor, alignment and insets `item` states, as an insert spec. */
const textFrameInput = (item: SessionIllustration): Partial<EngineShapeInput> => {
  const input: { -readonly [K in keyof EngineShapeInput]?: EngineShapeInput[K] } = {};
  if (item.textAnchor) input.textAnchor = ENGINE_TEXT_ANCHOR[item.textAnchor];
  if (item.textAlign) input.textAlign = ENGINE_TEXT_ALIGN[item.textAlign];
  for (const key of TEXT_INSET_KEYS) {
    const inset = item[key];
    if (inset !== undefined) input[key] = inset;
  }
  return input;
};

/** The guide of a rounded rectangle that holds its corner. */
const CORNER_GUIDE = 'adj';

const isRounded = (item: SessionIllustration): boolean => item.shape === 'rounded-rectangle';

/** Overlay-only settings of a saved shape, reset so the screen shows what the
 *  file holds: only a rounded rectangle has a corner. */
const unsaveable = (item: SessionIllustration): Partial<SessionIllustration> => {
  const reset: Partial<SessionIllustration> = {};
  if (item.nativeLocked) return reset;
  if (item.cornerAdj !== undefined && !isRounded(item)) reset.cornerAdj = undefined;
  return reset;
};

/** `next` with a null for each optional member `prev` wrote and `next` leaves
 *  out, so the engine's merge removes it. A colour or weight left out of a paint
 *  that is not off goes back to the style's. */
const clearDropped = <T extends object>(next: T, prev: T | null | undefined): T => {
  const cleared: Record<string, null | false> = {};
  const keys = ['dash', 'transparencyPct', 'headEnd', 'tailEnd'];
  if (!('none' in next)) keys.push('color', 'widthPt');
  for (const key of keys) {
    if (prev && key in prev && !(key in next)) cleared[key] = null;
  }
  if (prev && 'none' in prev && !('none' in next)) cleared.none = false;
  return { ...next, ...cleared };
};

type PaintReader = Pick<WorkbookHandle, 'resolveColorArgb' | 'shapeEffectiveStyle'>;

/** The paint fields of `shape`: its own fill and outline and, where it states no colour, the one
 *  its style draws; and the text style it draws. A paint the cell cannot state is drawn in the
 *  colour the engine reads for it. */
const paintFromNative = (
  wb: PaintReader,
  sheet: number,
  shape: EngineShape,
  hasFill: boolean,
): Partial<SessionIllustration> => {
  const item: Partial<SessionIllustration> = {};
  const fill = paintOf(shape.fill);
  const line = paintOf(shape.line);
  const fillColor = shape.fill?.color;
  const lineColor = shape.line?.color;
  if ((fill === 'solid' || fill === 'other') && fillColor) {
    const color = nativeColor(wb, fillColor);
    item.color = color.css;
    if (fill === 'solid' && keepsNativeColor(fillColor)) item.nativeFill = color;
    const transparencyPct = drawnTransparencyPct(shape.fill);
    if (transparencyPct > 0) item.opacity = (100 - transparencyPct) / 100;
  } else if (fill === 'none') item.opacity = 0;
  if (fill === 'other') item.nativeFillOther = true;
  if (line === 'none') item.lineHidden = true;
  else if ((line === 'solid' || line === 'other') && lineColor) {
    const color = nativeColor(wb, lineColor);
    item.lineColor = color.css;
    if (line === 'solid' && keepsNativeColor(lineColor)) item.nativeLine = color;
  }
  if (line === 'other') item.nativeLineOther = true;
  const width = shape.line?.widthPt ?? 0;
  if (width > 0) item.lineWidth = width;
  const dash = shape.line?.dash == null ? undefined : dashStyleOf(shape.line.dash);
  if (dash !== undefined && dash !== 'solid') item.lineDash = dash;
  const styledFill = hasFill && fill === 'unset';
  const hasText = shape.kind !== DrawingObjectKind.Connector;
  const style =
    styledFill || line === 'unset' || hasText
      ? wb.shapeEffectiveStyle(sheet, shape.objectId)
      : null;
  if (style && styledFill) {
    if (style.fill.none) item.opacity = 0;
    else if (style.fill.color) {
      item.nativeFillStyle = nativeColor(wb, style.fill.color);
      const transparencyPct = drawnTransparencyPct(style.fill);
      if (transparencyPct > 0) item.opacity = (100 - transparencyPct) / 100;
    }
  }
  if (style && line === 'unset') {
    if (style.line.none) item.lineHidden = true;
    else if (style.line.color) {
      item.nativeLineStyle = {
        ...nativeColor(wb, style.line.color),
        widthPt: style.line.widthPt ?? 0,
      };
    }
  }
  if (style && hasText) {
    item.nativeTextStyle = {
      color: nativeColor(wb, style.fontColor),
      sizePt: style.fontSizePt,
      scheme: FONT_SCHEME_OF_ENGINE.get(style.fontScheme) ?? 'none',
    };
  }
  return item;
};

/** The overlay for a shape of the file, or null for a hidden one, which stays
 *  untouched in the engine. A shape the overlay cannot draw (unknown preset,
 *  bent connector, group) becomes a locked bounding box; a fill or outline it
 *  cannot state is kept as the file holds it. */
export function shapeFromNative(
  store: SpreadsheetStore,
  sheet: number,
  shape: EngineShape,
  wb: PaintReader,
): SessionIllustration | null {
  if (shape.hidden) return null;
  // A custom geometry has no preset name.
  const kind = shape.presetGeometry === null ? undefined : KIND_OF_PRST.get(shape.presetGeometry);
  // A straight line keeps its direction in its flips; other connectors and groups are not drawn.
  const locked =
    kind === undefined ||
    (shape.kind === DrawingObjectKind.Connector && kind !== 'line') ||
    shape.kind === DrawingObjectKind.Group;
  const anchor = drawingAnchorOf(shape);
  const item: SessionIllustration = {
    id: `shape-native-${sheet}-${shape.objectId}`,
    kind: 'shape',
    shape: locked || kind === undefined ? 'rectangle' : kind,
    sheet,
    ...sessionPosition(store, anchor),
    nativeObjectId: shape.objectId,
    nativeAnchor: anchor,
    nativeGeometryEditable: shape.anchor.kind !== ANCHOR_KIND_ABSOLUTE,
    ...(shape.rotationDeg !== 0 ? { rotationDeg: shape.rotationDeg } : {}),
    ...(shape.flipH ? { flipH: true as const } : {}),
    ...(shape.flipV ? { flipV: true as const } : {}),
    ...(shape.name ? { name: shape.name } : {}),
    ...(shape.description ? { alt: shape.description } : {}),
    ...(shape.textBox ? { textBox: true } : {}),
  };
  if (locked) {
    return {
      ...item,
      nativeLocked: true,
      opacity: 0,
      lineColor: LOCKED_OUTLINE_COLOR,
      lineWidth: 1,
      lineDash: 'dash',
    };
  }
  Object.assign(item, paintFromNative(wb, sheet, shape, !isLineKind(item.shape)));
  if (item.shape === 'line') {
    const head = lineEndOf(shape.line?.headEnd ?? null);
    const tail = lineEndOf(shape.line?.tailEnd ?? null);
    if (isArrowEnds(head, tail)) item.shape = 'arrow';
    else {
      if (head) item.headEnd = head;
      if (tail) item.tailEnd = tail;
    }
  }
  const corner = shape.adjustValues[CORNER_GUIDE];
  if (item.shape === 'rounded-rectangle' && corner !== undefined) {
    item.cornerAdj = corner;
  }
  const vert = shape.textVert === null ? undefined : TEXT_VERT_OF_ENGINE.get(shape.textVert);
  if (vert !== undefined) item.textVert = vert;
  Object.assign(item, textFrameFromNative(shape));
  if (shape.text) item.text = shape.text;
  return item;
}

/** The text-frame keys a shape states; a connector states none. */
const TEXT_FRAME_KEYS = [
  'textAnchor',
  'textAlign',
  'textInsetLeftPt',
  'textInsetTopPt',
  'textInsetRightPt',
  'textInsetBottomPt',
  'fontSizePt',
  'fontColor',
] as const satisfies readonly (keyof EngineShape & keyof EngineShapeInput)[];

const textFrameOf = (shape: EngineShape): Partial<EngineShapeInput> => {
  const frame: Record<string, unknown> = {};
  for (const key of TEXT_FRAME_KEYS) if (shape[key] !== null) frame[key] = shape[key];
  return frame as Partial<EngineShapeInput>;
};

/** A shape as an insert spec, or null when re-inserting it would lose paint
 *  or geometry the engine cannot take back. */
const shapeInputOf = (shape: EngineShape): EngineShapeInput | null => {
  const fill = paintOf(shape.fill);
  const line = paintOf(shape.line);
  if (
    shape.presetGeometry === null ||
    shape.kind === DrawingObjectKind.Group ||
    fill === 'other' ||
    line === 'other'
  ) {
    return null;
  }
  // Every member the outline states, so the copy keeps it.
  const lineStated = {
    ...(shape.line?.widthPt != null ? { widthPt: shape.line.widthPt } : {}),
    ...(shape.line?.dash != null ? { dash: shape.line.dash } : {}),
    ...(shape.line?.headEnd ? { headEnd: shape.line.headEnd } : {}),
    ...(shape.line?.tailEnd ? { tailEnd: shape.line.tailEnd } : {}),
    ...(shape.line?.transparencyPct != null ? { transparencyPct: shape.line.transparencyPct } : {}),
  };
  return {
    ...anchorInput(drawingAnchorOf(shape)),
    name: shape.name,
    ...(shape.description ? { description: shape.description } : {}),
    presetGeometry: shape.presetGeometry,
    rotationDeg: shape.rotationDeg,
    ...(shape.flipH ? { flipH: true } : {}),
    ...(shape.flipV ? { flipV: true } : {}),
    ...(shape.textVert !== null && shape.kind !== DrawingObjectKind.Connector
      ? { textVert: shape.textVert }
      : {}),
    ...(Object.keys(shape.adjustValues).length > 0
      ? { adjustValues: { ...shape.adjustValues } }
      : {}),
    hidden: shape.hidden,
    ...(shape.kind !== DrawingObjectKind.Connector
      ? { text: shape.text, textBox: shape.textBox, ...textFrameOf(shape) }
      : {}),
    ...(fill === 'solid' && shape.fill?.color
      ? {
          fill: {
            color: shape.fill.color,
            ...(shape.fill.transparencyPct != null
              ? { transparencyPct: shape.fill.transparencyPct }
              : {}),
          },
        }
      : {}),
    ...(fill === 'none' ? { fill: { none: true } } : {}),
    ...(line === 'solid' && shape.line?.color
      ? { line: { color: shape.line.color, ...lineStated } }
      : {}),
    ...(line === 'none' ? { line: { none: true, ...lineStated } } : {}),
  };
};

/** Shape `objectId` as the engine holds it, as an insert spec; null when it
 *  cannot be inserted again without loss. */
export function captureShapeInput(
  wb: WorkbookHandle,
  sheet: number,
  objectId: number,
): EngineShapeInput | null {
  const shape = wb.listShapes(sheet).find((candidate) => candidate.objectId === objectId);
  return shape ? shapeInputOf(shape) : null;
}

/** Capture the anchors of `sheet`'s shapes ahead of a row or column delete,
 *  which collapses the shapes it does not remove. The restorer puts the
 *  survivors back where they were once the delete is undone. */
export function captureShapeAnchors(wb: WorkbookHandle, sheet: number): () => void {
  if (!wb.capabilities.shapes) return () => undefined;
  const anchors = new Map(
    wb
      .listShapes(sheet)
      .filter((shape) => shape.anchor.kind !== ANCHOR_KIND_ABSOLUTE)
      .map((shape) => [shape.objectId, drawingAnchorOf(shape)] as const),
  );
  return () => {
    for (const shape of wb.listShapes(sheet)) {
      const anchor = anchors.get(shape.objectId);
      if (anchor && !sameAnchor(anchor, drawingAnchorOf(shape))) {
        wb.updateShape(sheet, shape.objectId, anchorInput(anchor));
      }
    }
  };
}

/** Overlay shapes mirrored into the engine. Items are matched by overlay id;
 *  the engine object id is kept per item, so a history snapshot that restores
 *  an item re-creates its shape. Hydration runs with the mirror muted. */
export class ShapeMirror {
  constructor(private readonly handle: WorkbookHandle) {}

  private last: State['illustrations'] | null = null;

  /** Sheets whose shapes were edited or removed since the last sync: the engine may have moved others. */
  private readonly touched = new Set<number>();

  /** Engine object id of each mirrored overlay item. */
  private readonly objectIds = new Map<string, number>();

  /** Each shape removed through the mirror, so a later undo puts it back as it
   *  was: from the engine's capture, at its slot in the drawing order, or else
   *  re-inserted from its description (name, text, anchor kind, geometry). */
  private readonly removed = new Map<
    string,
    {
      sheet: number;
      objectId: number;
      snapshot: Uint8Array | null;
      input: EngineShapeInput | null;
    }
  >();

  /** Adopt `state` as what the engine already carries. */
  rebase(state: State | null): void {
    this.last = state?.illustrations ?? null;
    this.objectIds.clear();
    for (const item of state?.illustrations.illustrations ?? []) {
      if (item.kind === 'shape' && item.nativeObjectId !== undefined) {
        this.objectIds.set(item.id, item.nativeObjectId);
      }
    }
  }

  /** Mark `sheet`'s shapes for a re-read at the next sync: an edit to a picture or chart can
   *  move a connector. */
  touch(sheet: number): void {
    this.touched.add(sheet);
  }

  sync(store: SpreadsheetStore): void {
    const slice = store.getState().illustrations;
    if (slice === this.last && this.touched.size === 0) return;
    const previous = this.last?.illustrations ?? [];
    this.last = slice;
    const wb = this.handle;
    if (!wb.capabilities.shapes) {
      this.touched.clear();
      return;
    }
    const before = new Map(previous.map((item) => [item.id, item] as const));
    const after = new Set(slice.illustrations.map((item) => item.id));
    for (const item of previous) {
      if (item.kind !== 'shape' || after.has(item.id)) continue;
      const objectId = this.objectIds.get(item.id);
      if (objectId === undefined) continue;
      this.forget(item.id, item.sheet, objectId);
    }
    // null drops the item: the engine refused it.
    const patches = new Map<string, Partial<SessionIllustration> | null>();
    // Sheets where a shape gained an engine object, which takes its slot from the store order.
    const placed = new Set<number>();
    for (const item of slice.illustrations) {
      const old = before.get(item.id);
      if (old === item || item.kind !== 'shape' || !shapeIsSaved(item)) continue;
      const objectId = this.objectIds.get(item.id);
      if (objectId === undefined || (old && old.sheet !== item.sheet)) {
        if (objectId !== undefined && old) this.forget(old.id, old.sheet, objectId);
        const tied = this.insert(store, item);
        patches.set(item.id, tied && { ...tied, ...unsaveable(item) });
        if (tied) placed.add(item.sheet);
      } else if (old?.kind === 'shape') {
        const patch = { ...this.update(store, objectId, old, item), ...unsaveable(item) };
        if (Object.keys(patch).length > 0) patches.set(item.id, patch);
      }
    }
    for (const sheet of this.touched) this.refreshSheet(store, slice.illustrations, sheet, patches);
    this.touched.clear();
    if (patches.size === 0) return;
    store.setState((state) => {
      const illustrations = state.illustrations.illustrations.flatMap((item) => {
        const patch = patches.get(item.id);
        if (patch === undefined) return [item];
        return patch === null ? [] : [{ ...item, ...patch }];
      });
      const next = { ...state, illustrations: { illustrations } };
      this.last = next.illustrations;
      return next;
    });
    for (const sheet of placed) writeDrawingOrder(wb, store.getState(), sheet);
  }

  /** Remove the engine shape of an overlay item, keeping its description. */
  private forget(id: string, sheet: number, objectId: number): void {
    const description = captureShapeInput(this.handle, sheet, objectId);
    const snapshot = this.handle.snapshotDrawing(sheet, objectId);
    if (description || snapshot) {
      this.removed.set(id, { sheet, objectId, snapshot, input: description });
    }
    this.handle.removeShape(sheet, objectId);
    this.objectIds.delete(id);
    this.touched.add(sheet);
  }

  /** Add to `patches` what the engine now holds for each shape of `sheet` that differs from
   *  the overlay: an edit to one drawing can move, turn or flip another (a connector). */
  private refreshSheet(
    store: SpreadsheetStore,
    items: readonly SessionIllustration[],
    sheet: number,
    patches: Map<string, Partial<SessionIllustration> | null>,
  ): void {
    const live = new Map(this.handle.listShapes(sheet).map((shape) => [shape.objectId, shape]));
    for (const item of items) {
      const objectId = this.objectIds.get(item.id);
      const shape = objectId === undefined ? undefined : live.get(objectId);
      if (item.kind !== 'shape' || item.sheet !== sheet || !shape) continue;
      const pending = patches.get(item.id);
      if (pending === null) continue;
      const now = { ...item, ...pending };
      const diff: Partial<SessionIllustration> = {};
      const anchor = drawingAnchorOf(shape);
      if (!sameAnchor(now.nativeAnchor, anchor)) {
        Object.assign(diff, {
          ...sessionPosition(store, anchor),
          nativeAnchor: anchor,
          nativeGeometryEditable: shape.anchor.kind !== ANCHOR_KIND_ABSOLUTE,
        });
      }
      if ((now.rotationDeg ?? 0) !== shape.rotationDeg) {
        diff.rotationDeg = shape.rotationDeg !== 0 ? shape.rotationDeg : undefined;
      }
      if ((now.flipH ?? false) !== shape.flipH) diff.flipH = shape.flipH ? true : undefined;
      if ((now.flipV ?? false) !== shape.flipV) diff.flipV = shape.flipV ? true : undefined;
      if (Object.keys(diff).length > 0) patches.set(item.id, { ...pending, ...diff });
    }
  }

  /** Insert `item`; returns the fields that tie it to the new shape, or null. */
  private insert(store: SpreadsheetStore, item: SessionIllustration) {
    const wb = this.handle;
    // Only the item that was removed comes back as described; a new item reusing its id does not.
    const removed = this.removed.get(item.id);
    this.removed.delete(item.id);
    const restored = removed?.objectId === item.nativeObjectId ? removed : undefined;
    const objectId =
      (restored?.snapshot && restored.sheet === item.sheet
        ? wb.restoreDrawing(item.sheet, restored.snapshot)
        : null) ??
      wb.insertShape(
        item.sheet,
        restored?.input ?? item.nativeSource ?? this.newShape(store, item),
      );
    if (objectId === null) return null;
    this.objectIds.set(item.id, objectId);
    const shape = wb.listShapes(item.sheet).find((s) => s.objectId === objectId);
    const tie = { ...tieTo(objectId, shape), ...(shape ? this.readBack(item, shape) : {}) };
    return item.nativeSource ? { ...tie, nativeSource: undefined } : tie;
  }

  /** What the engine gave a shape it inserted for `item`, where the item states nothing: its
   *  name, its default text frame, and the paint and text style its style or a text box's
   *  defaults draw. */
  private readBack(item: SessionIllustration, shape: EngineShape): Partial<SessionIllustration> {
    const read: Partial<SessionIllustration> = {
      ...(shape.name ? { name: shape.name } : {}),
      ...paintFromNative(this.handle, item.sheet, shape, shapeHasFill(item)),
      ...(isLineKind(item.shape) ? {} : textFrameFromNative(shape)),
    };
    return Object.fromEntries(
      Object.entries(read).filter(([key]) => item[key as keyof SessionIllustration] === undefined),
    );
  }

  /** The insert spec of an item the engine does not hold yet. An item that
   *  still carries its anchor keeps it; a new one is placed from its pixel frame. */
  private newShape(store: SpreadsheetStore, item: SessionIllustration): EngineShapeInput {
    const spec: EngineShapeInput = {
      presetGeometry: PRST_OF_KIND[item.shape as SessionShapeKind] as string,
      ...paintInput(item),
      ...(item.text && !isLineKind(item.shape) ? { text: item.text } : {}),
      ...(item.textBox && !isLineKind(item.shape) ? { textBox: true } : {}),
      ...(item.textVert && !isLineKind(item.shape)
        ? { textVert: ENGINE_TEXT_VERT[item.textVert] }
        : {}),
      ...(isLineKind(item.shape) ? {} : textFrameInput(item)),
      ...(item.name ? { name: item.name } : {}),
      ...(item.alt ? { description: item.alt } : {}),
      ...(item.rotationDeg !== undefined ? { rotationDeg: item.rotationDeg } : {}),
      ...(item.flipH ? { flipH: true } : {}),
      ...(item.flipV ? { flipV: true } : {}),
    };
    if (isRounded(item) && item.cornerAdj !== undefined) {
      spec.adjustValues = { [CORNER_GUIDE]: item.cornerAdj };
    }
    if (item.nativeAnchor) return { ...spec, ...anchorInput(item.nativeAnchor) };
    const frame = {
      x: item.x ?? DEFAULT_ILLUSTRATION_FRAME.x,
      y: item.y ?? DEFAULT_ILLUSTRATION_FRAME.y,
      w: item.w ?? DEFAULT_ILLUSTRATION_FRAME.w,
      h: item.h ?? DEFAULT_ILLUSTRATION_FRAME.h,
    };
    const placed = placementForPixels(
      store,
      {
        kind: AnchorKind.OneCell,
        editAs: AnchorEditAs.OneCell,
        fromRow: 0,
        fromCol: 0,
        fromRowOffsetEmu: 0,
        fromColOffsetEmu: 0,
        toRow: 0,
        toCol: 0,
        toRowOffsetEmu: 0,
        toColOffsetEmu: 0,
        widthEmu: 1,
        heightEmu: 1,
      },
      frame,
    );
    return { ...spec, anchor: placed };
  }

  /** Write what changed between `old` and `item`; returns `old` when the
   *  engine refuses, so the screen goes back to the file's state. */
  private update(
    store: SpreadsheetStore,
    objectId: number,
    old: SessionIllustration,
    item: SessionIllustration,
  ): Partial<SessionIllustration> | null {
    const input: { -readonly [K in keyof EngineShapePatch]: EngineShapePatch[K] } = {};
    const anchor = this.anchorChange(store, old, item);
    if (anchor) Object.assign(input, anchorInput(anchor));
    if (!item.nativeLocked) {
      const paint = paintInput(item);
      const oldPaint = paintInput(old);
      const same = (key: 'fill' | 'line'): boolean =>
        JSON.stringify(paint[key]) === JSON.stringify(oldPaint[key]);
      // A paint the item no longer states goes back to the style's.
      if (!same('fill')) input.fill = paint.fill ? clearDropped(paint.fill, oldPaint.fill) : null;
      if (!same('line')) input.line = paint.line ? clearDropped(paint.line, oldPaint.line) : null;
      if (item.shape !== old.shape) {
        input.presetGeometry = PRST_OF_KIND[item.shape as SessionShapeKind];
      }
      if (item.text !== old.text) input.text = item.text ?? '';
      if (item.textVert !== old.textVert) {
        input.textVert = item.textVert === undefined ? null : ENGINE_TEXT_VERT[item.textVert];
      }
      if (item.textAnchor !== old.textAnchor) {
        input.textAnchor =
          item.textAnchor === undefined ? null : ENGINE_TEXT_ANCHOR[item.textAnchor];
      }
      if (item.textAlign !== old.textAlign) {
        input.textAlign = item.textAlign === undefined ? null : ENGINE_TEXT_ALIGN[item.textAlign];
      }
      for (const key of TEXT_INSET_KEYS) {
        if (item[key] !== old[key]) input[key] = item[key] ?? null;
      }
      if (item.rotationDeg !== old.rotationDeg) input.rotationDeg = item.rotationDeg ?? 0;
      if (item.flipH !== old.flipH) input.flipH = item.flipH === true;
      if (item.flipV !== old.flipV) input.flipV = item.flipV === true;
      if (isRounded(item) && (item.shape !== old.shape || item.cornerAdj !== old.cornerAdj)) {
        if (item.cornerAdj !== undefined) input.adjustValues = { [CORNER_GUIDE]: item.cornerAdj };
        else if (item.shape === old.shape) input.adjustValues = { [CORNER_GUIDE]: null };
      }
    }
    if (Object.keys(input).length === 0) return null;
    if (this.handle.updateShape(item.sheet, objectId, input)) {
      this.touched.add(item.sheet);
      const tie = this.tie(item.sheet, objectId);
      return tie.nativeAnchor && sameAnchor(tie.nativeAnchor, item.nativeAnchor) ? null : tie;
    }
    return old;
  }

  /** The anchor `item` moved or resized to, or null when its geometry is unchanged. */
  private anchorChange(
    store: SpreadsheetStore,
    old: SessionIllustration,
    item: SessionIllustration,
  ): EngineDrawingAnchor | null {
    if (item.nativeGeometryEditable === false) return null;
    if (item.nativeAnchor && !sameAnchor(old.nativeAnchor, item.nativeAnchor)) {
      return item.nativeAnchor;
    }
    const changed: Partial<Pick<SessionIllustration, 'x' | 'y' | 'w' | 'h'>> = {};
    for (const key of ['x', 'y', 'w', 'h'] as const) {
      if (item[key] !== old[key] && item[key] !== undefined) changed[key] = item[key];
    }
    const anchor = old.nativeAnchor;
    if (!anchor || Object.keys(changed).length === 0) return null;
    if (anchor.kind === AnchorKind.TwoCell) {
      return twoCellAnchorForPixels(
        store,
        { ...sessionPosition(store, anchor), ...changed },
        anchor.editAs,
      );
    }
    const placed = placementForPixels(store, anchor, changed);
    return {
      ...anchor,
      fromRow: placed.fromRow ?? anchor.fromRow,
      fromCol: placed.fromCol ?? anchor.fromCol,
      fromRowOffsetEmu: placed.fromRowOffsetEmu ?? anchor.fromRowOffsetEmu,
      fromColOffsetEmu: placed.fromColOffsetEmu ?? anchor.fromColOffsetEmu,
      widthEmu: placed.widthEmu ?? anchor.widthEmu,
      heightEmu: placed.heightEmu ?? anchor.heightEmu,
    };
  }

  /** The fields that tie an overlay item to shape `objectId` as the engine holds it now. */
  private tie(sheet: number, objectId: number): Partial<SessionIllustration> {
    return tieTo(
      objectId,
      this.handle.listShapes(sheet).find((s) => s.objectId === objectId),
    );
  }
}

/** The fields that tie an overlay item to `shape`, engine object `objectId`. */
const tieTo = (objectId: number, shape: EngineShape | undefined): Partial<SessionIllustration> =>
  shape
    ? {
        nativeObjectId: objectId,
        nativeAnchor: drawingAnchorOf(shape),
        nativeGeometryEditable: shape.anchor.kind !== ANCHOR_KIND_ABSOLUTE,
      }
    : { nativeObjectId: objectId };
