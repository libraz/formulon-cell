import { DrawingObjectKind } from '@libraz/formulon';
import { mintDrawingId, savedDrawingIds } from '../store/drawing-order.js';
import type { SessionIllustration, SpreadsheetStore } from '../store/store.js';
import { mutators } from '../store/store.js';
import {
  ANCHOR_KIND_ABSOLUTE,
  drawingAnchorOf,
  placementForAnchor,
  placementForPixels,
  sessionPosition,
} from './drawing-geometry.js';
import { shapeFromNative } from './shapes-sync.js';
import type { EngineDrawingAnchor } from './types.js';
import type { WorkbookHandle } from './workbook-handle.js';
import type { EngineDrawingObject, EngineImage } from './workbook-handle-annotations.js';

/** Extra fields kept on a session illustration for a persisted native picture.
 * They are intentionally optional so shapes and older hosts keep their old
 * session-only representation. The main store may later promote these fields
 * to its public object slice without changing this adapter. */
interface PersistedImageFields {
  nativeObjectId: number;
  imageBytes: Uint8Array;
  imageFormat: number;
  nativeAnchor: EngineDrawingAnchor;
}

export type PersistedSessionImage = SessionIllustration & PersistedImageFields;

const base64 = (bytes: Uint8Array): string => {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return globalThis.btoa(binary);
};

const mimeForFormat = (format: number): string => {
  switch (format) {
    case 1:
      return 'image/png';
    case 2:
      return 'image/jpeg';
    case 3:
      return 'image/gif';
    case 4:
      return 'image/bmp';
    default:
      return 'application/octet-stream';
  }
};

function imageBytesToDataUrl(bytes: Uint8Array, format: number): string {
  return `data:${mimeForFormat(format)};base64,${base64(bytes)}`;
}

const imageFromNative = (
  store: SpreadsheetStore,
  sheet: number,
  object: EngineDrawingObject,
  image: EngineImage,
): PersistedSessionImage => {
  const position = sessionPosition(store, object.anchor);
  return {
    id: `image-native-${sheet}-${object.objectId}`,
    kind: 'image',
    sheet,
    src: imageBytesToDataUrl(image.bytes, image.format),
    alt: object.description || object.name,
    ...(object.name ? { name: object.name } : {}),
    ...position,
    ...(image.rotationDeg !== 0 ? { rotationDeg: image.rotationDeg } : {}),
    ...(image.flipH ? { flipH: true as const } : {}),
    ...(image.flipV ? { flipV: true as const } : {}),
    nativeObjectId: object.objectId,
    nativeGeometryEditable: object.anchor.kind !== ANCHOR_KIND_ABSOLUTE,
    imageBytes: Uint8Array.from(image.bytes),
    imageFormat: image.format,
    nativeAnchor: drawingAnchorOf(object),
  };
};

/** Run `fn` without mirroring its store writes back into the engine. */
const muted = (wb: WorkbookHandle, fn: () => void): void => {
  wb.withEngineSyncMuted(fn);
};

/** Drop the native projections of `sheet`. Overlays without a native object
 *  stay, and so do the dropped ids in the drawing order, for the re-read. */
const dropNativeProjections = (store: SpreadsheetStore, sheet: number): void => {
  store.setState((state) => {
    const illustrations = state.illustrations.illustrations.filter(
      (item) => item.sheet !== sheet || item.nativeObjectId === undefined,
    );
    return illustrations.length === state.illustrations.illustrations.length
      ? state
      : { ...state, illustrations: { illustrations } };
  });
};

/** Hydrate the pictures and shapes of `sheet` and take the engine's drawing
 * order. Charts and other drawing objects are not projected here. */
export function hydrateImagesFromEngine(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
): void {
  hydrateRestoredImages(wb, store, sheet, new Map());
}

/** {@link hydrateImagesFromEngine}, naming each object of `restored`, put back
 *  after the store dropped it, by the id it had. */
export function hydrateRestoredImages(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
  restored: ReadonlyMap<number, string>,
): void {
  if (!wb.capabilities.images && !wb.capabilities.shapes) return;
  // A second hydration follows a workbook replacement, an undo or a structure
  // edit: remove the stale native projections first, keeping the overlays that
  // have no native object yet.
  muted(wb, () => {
    // An object keeps the overlay id it had, so selection, history and its
    // place in the drawing order stay valid; a new one gets a fresh id.
    const known = new Map(
      store
        .getState()
        .illustrations.illustrations.filter(
          (item) => item.sheet === sheet && item.nativeObjectId !== undefined,
        )
        .map((item) => [item.nativeObjectId, item.id] as const),
    );
    const named = <T extends { id: string; nativeObjectId?: number }>(item: T): T => ({
      ...item,
      id:
        known.get(item.nativeObjectId) ??
        (item.nativeObjectId === undefined ? undefined : restored.get(item.nativeObjectId)) ??
        mintDrawingId(store.getState(), item.id),
    });
    dropNativeProjections(store, sheet);
    const shapes = new Map(
      (wb.capabilities.shapes ? wb.listShapes(sheet) : []).map((shape) => [shape.objectId, shape]),
    );
    for (const object of wb.listDrawingObjects(sheet)) {
      const shape = shapes.get(object.objectId);
      if (shape) {
        const item = shapeFromNative(store, sheet, shape, wb);
        if (item) mutators.upsertIllustration(store, named(item));
        continue;
      }
      // A picture without media bytes reads no image.
      if (!wb.capabilities.images || object.kind !== DrawingObjectKind.Picture) continue;
      const image = wb.getImage(sheet, object.objectId);
      if (!image) continue;
      mutators.upsertIllustration(
        store,
        named(imageFromNative(store, sheet, object, image)) as unknown as SessionIllustration,
      );
    }
    followEngineDrawingOrder(wb, store, sheet);
  });
}

/** Put the saved drawings of `sheet` in the engine's order. A drawing the
 *  engine does not hold keeps its place over the saved one under it. */
export function followEngineDrawingOrder(
  wb: WorkbookHandle,
  store: SpreadsheetStore,
  sheet: number,
): void {
  if (!wb.capabilities.drawings) return;
  mutators.followSavedDrawingOrder(store, savedDrawingIds(store.getState(), sheet, wb));
}

/** Re-read the active sheet's pictures and shapes after sheets moved or were
 * removed. Run it once the store's sheet indexes follow the edit
 * (`applySheetStructureEvent`), so each keeps its id; other sheets re-project
 * when shown. */
export function reloadImagesFromEngine(wb: WorkbookHandle, store: SpreadsheetStore): void {
  if (!wb.capabilities.images && !wb.capabilities.shapes) return;
  muted(wb, () => {
    hydrateImagesFromEngine(wb, store, store.getState().data.sheetIndex);
  });
}

export function persistentImageFromState(item: SessionIllustration): PersistedSessionImage | null {
  const candidate = item as PersistedSessionImage;
  return candidate.nativeObjectId && candidate.imageBytes && candidate.nativeAnchor
    ? candidate
    : null;
}

/** Drawing object `objectId` of `sheet` as the engine holds it, with the name it gave it. */
export function nativeDrawingObject(
  wb: WorkbookHandle,
  sheet: number,
  objectId: number,
): EngineDrawingObject | null {
  return wb.listDrawingObjects(sheet).find((candidate) => candidate.objectId === objectId) ?? null;
}

export function nativeImageAnchor(
  wb: WorkbookHandle,
  sheet: number,
  objectId: number,
): EngineDrawingAnchor | null {
  const object = nativeDrawingObject(wb, sheet, objectId);
  return object ? drawingAnchorOf(object) : null;
}

/** Move or resize one picture in place. The engine keeps the object id, crop
 * and rotation, and an imported two-cell anchor keeps its kind and `editAs`.
 * Returns false when the object cannot be re-anchored or the engine refuses. */
export function movePersistentImage(
  wb: WorkbookHandle,
  item: PersistedSessionImage,
  patch: Partial<Pick<SessionIllustration, 'x' | 'y' | 'w' | 'h'>> & {
    nativeAnchor?: EngineDrawingAnchor;
  },
  store?: SpreadsheetStore,
): boolean {
  if (
    !wb.capabilities.drawings ||
    !item.nativeObjectId ||
    !item.nativeAnchor ||
    item.nativeGeometryEditable !== true
  ) {
    return false;
  }
  if (item.nativeAnchor.kind === ANCHOR_KIND_ABSOLUTE) return false;
  // History replay passes the captured native anchor. It is already in EMU
  // and must not be interpreted as screen pixels under the current zoom or
  // viewport, which may have changed since the original edit.
  const placement = patch.nativeAnchor
    ? placementForAnchor(store, patch.nativeAnchor)
    : placementForPixels(store, item.nativeAnchor, patch);
  return wb.setDrawingAnchor(item.sheet, item.nativeObjectId, placement);
}

/** The keys of an illustration patch that turn or flip a picture rather than move it. */
export const PICTURE_TRANSFORM_KEYS = ['rotationDeg', 'flipH', 'flipV'] as const;

/** Whether `patch` states any transform key. */
export const hasPictureTransform = (patch: object): boolean =>
  PICTURE_TRANSFORM_KEYS.some((key) => key in patch);

/** Whether `patch` states anything but transform keys, which needs the picture's anchor to be editable. */
export const hasPictureAnchorChange = (patch: object): boolean =>
  Object.keys(patch).some((key) => !(PICTURE_TRANSFORM_KEYS as readonly string[]).includes(key));

/** Turn or flip one picture in place; the anchor is untouched, so a picture fixed
 *  on the sheet takes it too. Only the transform keys `patch` states are written. */
export function transformPersistentImage(
  wb: WorkbookHandle,
  item: PersistedSessionImage,
  patch: Partial<Pick<SessionIllustration, 'rotationDeg' | 'flipH' | 'flipV'>>,
): boolean {
  if (!item.nativeObjectId) return false;
  return wb.updatePicture(item.sheet, item.nativeObjectId, {
    ...('rotationDeg' in patch ? { rotationDeg: patch.rotationDeg ?? 0 } : {}),
    ...('flipH' in patch ? { flipH: patch.flipH === true } : {}),
    ...('flipV' in patch ? { flipV: patch.flipV === true } : {}),
  });
}
