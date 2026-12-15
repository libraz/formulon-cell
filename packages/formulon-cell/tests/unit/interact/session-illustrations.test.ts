import { AnchorEditAs, AnchorKind, ColorKind } from '@libraz/formulon';
import { describe, expect, it, vi } from 'vitest';
import { History } from '../../../src/commands/history.js';
import {
  InteractionController,
  registerInteractionController,
} from '../../../src/commands/interaction-controller.js';
import { viewerPolicy } from '../../../src/commands/interaction-policy.js';
import { setProtectedSheet } from '../../../src/commands/protection.js';
import {
  arrangeSessionIllustration,
  clearSessionIllustration,
  duplicateSessionIllustration,
  updateSessionIllustration,
} from '../../../src/commands/session-illustration.js';
import { DEFAULT_SHAPE_OUTLINE_COLOR } from '../../../src/commands/shape-format.js';
import { fontPointsToCssPx } from '../../../src/engine/font-units.js';
import { cssColorFromArgb } from '../../../src/engine/theme-color.js';
import { WorkbookHandle } from '../../../src/engine/workbook-handle.js';
import { attachSessionIllustrations } from '../../../src/interact/session-illustrations.js';
import { cellRectUnclamped, layoutForView } from '../../../src/render/geometry.js';
import {
  createSpreadsheetStore,
  mutators,
  type SessionIllustration,
} from '../../../src/store/store.js';
import { sheetFocusTarget } from '../../test-utils/sheet-focus.js';

const firePointer = (
  target: EventTarget,
  type: string,
  init: PointerEventInit = {},
): PointerEvent => {
  const e = new PointerEvent(type, {
    bubbles: true,
    pointerId: 1,
    button: 0,
    clientX: 0,
    clientY: 0,
    ...init,
  });
  target.dispatchEvent(e);
  return e;
};

const fireKey = (target: EventTarget, key: string, init: KeyboardEventInit = {}): KeyboardEvent => {
  const e = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key, ...init });
  target.dispatchEvent(e);
  return e;
};

describe('attachSessionIllustrations', () => {
  it('renders session image and shape overlays for the active sheet only', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'image-1',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
      alt: 'Image label',
    });
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'oval',
      sheet: 0,
      color: '#107c10',
    });
    mutators.upsertIllustration(store, {
      id: 'shape-other-sheet',
      kind: 'shape',
      shape: 'arrow',
      sheet: 1,
    });

    const handle = attachSessionIllustrations({
      host,
      store,
      labels: { picture: 'Picture overlay', shape: 'Shape overlay' },
    });

    const overlays = Array.from(host.querySelectorAll<HTMLElement>('.fc-illustration'));
    expect(overlays.map((overlay) => overlay.dataset.illustrationId)).toEqual([
      'image-1',
      'shape-1',
    ]);
    expect(host.querySelector<HTMLImageElement>('img')?.alt).toBe('Image label');
    // The oval fills its 160 x 96 box, outlined in the default outline colour.
    const oval = host.querySelector('svg ellipse[fill="#107c10"]');
    expect(oval?.getAttribute('stroke')).toBe(DEFAULT_SHAPE_OUTLINE_COLOR);
    expect(oval?.getAttribute('stroke-width')).toBe('2');
    expect([oval?.getAttribute('rx'), oval?.getAttribute('ry')]).toEqual(['80', '48']);
    expect(oval?.closest('svg')?.getAttribute('viewBox')).toBe('0 0 160 96');
    expect(overlays[0]?.getAttribute('aria-roledescription')).toBe('Picture overlay');
    expect(overlays[1]?.getAttribute('aria-roledescription')).toBe('Shape overlay');
    expect(overlays[0]?.querySelectorAll('.fc-drawing-handle')).toHaveLength(8);

    handle.detach();
  });

  it('names pictures and shapes the way Excel does, numbered among their kind', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'image-without-alt',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
    });
    mutators.upsertIllustration(store, { id: 'oval-1', kind: 'shape', shape: 'oval', sheet: 0 });
    mutators.upsertIllustration(store, { id: 'oval-2', kind: 'shape', shape: 'oval', sheet: 0 });
    mutators.upsertIllustration(store, {
      id: 'shape-without-kind',
      kind: 'shape',
      sheet: 0,
    });

    const handle = attachSessionIllustrations({ host, store });
    const overlays = Array.from(host.querySelectorAll<HTMLElement>('.fc-illustration'));

    expect(overlays.map((overlay) => overlay.getAttribute('aria-label'))).toEqual([
      'Picture 1',
      'Oval 1',
      'Oval 2',
      'Rectangle 1',
    ]);
    handle.setLabels({ ovalName: '楕円 {n}' });
    expect(
      host.querySelectorAll<HTMLElement>('.fc-illustration')[2]?.getAttribute('aria-label'),
    ).toBe('楕円 2');

    handle.detach();
  });

  it('shows the name a drawing carries over the numbered one', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'loaded-shape',
      kind: 'shape',
      shape: 'oval',
      sheet: 0,
      name: 'Sales Box',
    });
    mutators.upsertIllustration(store, {
      id: 'loaded-picture',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
      name: 'Logo',
    });
    mutators.upsertIllustration(store, { id: 'oval-2', kind: 'shape', shape: 'oval', sheet: 0 });

    const handle = attachSessionIllustrations({ host, store });
    const overlays = Array.from(host.querySelectorAll<HTMLElement>('.fc-illustration'));
    expect(overlays.map((overlay) => overlay.getAttribute('aria-label'))).toEqual([
      'Sales Box',
      'Logo',
      'Oval 2',
    ]);
    firePointer(overlays[0] as HTMLElement, 'pointerdown');
    firePointer(window, 'pointerup');
    expect(store.getState().ui.selectedObject).toEqual({ id: 'loaded-shape', name: 'Sales Box' });

    handle.detach();
    host.remove();
  });

  it('tracks native anchor offsets and dimensions through zoom and scroll', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    store.setState((state) => ({
      ...state,
      viewport: { ...state.viewport, zoom: 2, rowStart: 3, colStart: 2 },
    }));
    mutators.upsertIllustration(store, {
      id: 'imported-native',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
      nativeObjectId: 7,
      nativeGeometryEditable: false,
      nativeAnchor: {
        kind: AnchorKind.OneCell,
        editAs: AnchorEditAs.OneCell,
        fromRow: 5,
        fromCol: 6,
        fromRowOffsetEmu: 10 * 9525,
        fromColOffsetEmu: 12 * 9525,
        toRow: 0,
        toCol: 0,
        toRowOffsetEmu: 0,
        toColOffsetEmu: 0,
        widthEmu: 100 * 9525,
        heightEmu: 50 * 9525,
      },
    });

    const handle = attachSessionIllustrations({ host, store });
    const panel = host.querySelector<HTMLElement>('.fc-illustration');
    if (!panel) throw new Error('native overlay missing');
    const first = cellRectUnclamped(
      layoutForView(store.getState()),
      store.getState().viewport,
      5,
      6,
    );
    expect(Number.parseFloat(panel.style.left)).toBeCloseTo(first.x + 12 * 2);
    expect(Number.parseFloat(panel.style.top)).toBeCloseTo(first.y + 10 * 2);
    expect(Number.parseFloat(panel.style.width)).toBeCloseTo(100 * 2);
    expect(Number.parseFloat(panel.style.height)).toBeCloseTo(50 * 2);
    expect(panel.querySelector('.fc-drawing-handle')).toBeNull();

    store.setState((state) => ({
      ...state,
      viewport: { ...state.viewport, rowStart: 4, colStart: 3 },
    }));
    const repositioned = host.querySelector<HTMLElement>('.fc-illustration');
    if (!repositioned) throw new Error('native overlay missing after scroll');
    const second = cellRectUnclamped(
      layoutForView(store.getState()),
      store.getState().viewport,
      5,
      6,
    );
    expect(Number.parseFloat(repositioned.style.left)).toBeCloseTo(second.x + 12 * 2);
    expect(Number.parseFloat(repositioned.style.top)).toBeCloseTo(second.y + 10 * 2);
    handle.detach();
  });

  it('moves, resizes, deletes, and records keyboard changes through shared commands', () => {
    const host = document.createElement('div');
    host.tabIndex = -1;
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    const history = new History();
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 20,
      y: 30,
      w: 160,
      h: 96,
    });

    const handle = attachSessionIllustrations({ host, store, history });
    const overlay = host.querySelector<HTMLElement>('.fc-illustration');
    expect(overlay?.tabIndex).toBe(0);
    expect(overlay?.getAttribute('aria-roledescription')).toBe('Shape');
    if (!overlay) throw new Error('missing session illustration overlay');
    overlay.focus();

    const move = fireKey(overlay, 'ArrowRight');
    expect(move.defaultPrevented).toBe(true);
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 28, y: 30 });
    // The redrawn object keeps focus, so the next key still reaches it.
    expect(document.activeElement).toBe(host.querySelector('.fc-illustration'));
    expect(history.undo()).toBe(true);
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 20, y: 30 });
    expect(history.redo()).toBe(true);
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 28, y: 30 });

    const resize = fireKey(
      host.querySelector<HTMLElement>('.fc-illustration') ?? overlay,
      'ArrowDown',
      {
        shiftKey: true,
      },
    );
    expect(resize.defaultPrevented).toBe(true);
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ w: 160, h: 104 });

    fireKey(host.querySelector<HTMLElement>('.fc-illustration') ?? overlay, 'Delete');
    expect(store.getState().illustrations.illustrations).toHaveLength(0);
    expect(host.querySelector('.fc-illustration')).toBeNull();
    expect(document.activeElement).toBe(sheetFocusTarget(host));
    expect(history.undo()).toBe(true);
    expect(store.getState().illustrations.illustrations.map((item) => item.id)).toEqual([
      'shape-1',
    ]);

    handle.detach();
  });

  it('keeps keys from the grid under a selected object and duplicates it with Ctrl+D', () => {
    const host = document.createElement('div');
    host.tabIndex = -1;
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    const history = new History();
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 20,
      y: 30,
      w: 160,
      h: 96,
    });
    const handle = attachSessionIllustrations({ host, store, history });
    const gridKeys: string[] = [];
    const onGridKey = (e: KeyboardEvent): void => {
      gridKeys.push(e.key);
    };
    host.addEventListener('keydown', onGridKey);
    const overlay = host.querySelector<HTMLElement>('.fc-illustration');
    if (!overlay) throw new Error('missing session illustration overlay');
    firePointer(overlay, 'pointerdown');
    firePointer(window, 'pointerup');

    fireKey(overlay, 'a');
    fireKey(overlay, 'Enter');
    fireKey(overlay, 'F2');
    // The sheet's clipboard copies and pastes the selected object.
    fireKey(overlay, 'c', { ctrlKey: true });
    fireKey(overlay, 'v', { metaKey: true });
    fireKey(overlay, 'z', { ctrlKey: true });
    fireKey(overlay, 'Alt', { altKey: true });
    expect(gridKeys).toEqual(['c', 'v', 'z', 'Alt']);

    const duplicate = fireKey(overlay, 'd', { ctrlKey: true });
    expect(duplicate.defaultPrevented).toBe(true);
    expect(store.getState().illustrations.illustrations).toMatchObject([
      { id: 'shape-1', x: 20, y: 30 },
      { id: 'shape-1-copy', x: 44, y: 54 },
    ]);
    expect((document.activeElement as HTMLElement | null)?.dataset.illustrationId).toBe(
      'shape-1-copy',
    );
    expect(store.getState().ui.selectedObject?.name).toBe('Rectangle 2');
    expect(gridKeys).toEqual(['c', 'v', 'z', 'Alt']);
    expect(history.undo()).toBe(true);
    expect(store.getState().illustrations.illustrations.map((item) => item.id)).toEqual([
      'shape-1',
    ]);

    host.removeEventListener('keydown', onGridKey);
    handle.detach();
    host.remove();
  });

  it('uses shared protection gates while moving or deleting overlays', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 20,
      y: 30,
      w: 160,
      h: 96,
    });
    setProtectedSheet(store, 0, true);

    const handle = attachSessionIllustrations({ host, store });
    const overlay = host.querySelector<HTMLElement>('.fc-illustration');
    if (!overlay) throw new Error('missing session illustration overlay');

    firePointer(overlay, 'pointerdown', { clientX: 10, clientY: 10 });
    firePointer(window, 'pointermove', { clientX: 50, clientY: 50 });
    firePointer(window, 'pointerup', { clientX: 50, clientY: 50 });
    fireKey(host.querySelector<HTMLElement>('.fc-illustration') ?? overlay, 'Delete');

    expect(store.getState().illustrations.illustrations).toMatchObject([
      {
        id: 'shape-1',
        x: 20,
        y: 30,
      },
    ]);

    handle.detach();
  });

  const freeShape = (
    store: ReturnType<typeof createSpreadsheetStore>,
    patch: Partial<Parameters<typeof mutators.upsertIllustration>[1]> = {},
  ): void => {
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 20,
      y: 30,
      w: 160,
      h: 96,
      ...patch,
    });
  };

  it('selects like Excel: names itself, and leaves on an outside press or Escape', () => {
    const host = document.createElement('div');
    host.tabIndex = -1;
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    freeShape(store, { shape: 'oval' });
    const handle = attachSessionIllustrations({ host, store });
    const overlay = (): HTMLElement => {
      const found = host.querySelector<HTMLElement>('.fc-illustration');
      if (!found) throw new Error('missing session illustration overlay');
      return found;
    };

    firePointer(overlay(), 'pointerdown');
    expect(overlay().classList.contains('fc-illustration--selected')).toBe(true);
    expect(store.getState().ui.selectedObject).toEqual({ id: 'shape-1', name: 'Oval 1' });
    firePointer(window, 'pointerup');

    firePointer(host, 'pointerdown');
    expect(overlay().classList.contains('fc-illustration--selected')).toBe(false);
    expect(store.getState().ui.selectedObject).toBeNull();

    firePointer(overlay(), 'pointerdown');
    firePointer(window, 'pointerup');
    const escaped = fireKey(overlay(), 'Escape');
    expect(escaped.defaultPrevented).toBe(true);
    expect(store.getState().ui.selectedObject).toBeNull();
    expect(document.activeElement).toBe(sheetFocusTarget(host));

    handle.detach();
    host.remove();
  });

  it('moves on a drag past the threshold and records the drag as one change', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    const history = new History();
    freeShape(store);
    const handle = attachSessionIllustrations({ host, store, history });
    const overlay = host.querySelector<HTMLElement>('.fc-illustration');
    if (!overlay) throw new Error('missing session illustration overlay');

    firePointer(overlay, 'pointerdown', { clientX: 100, clientY: 100 });
    firePointer(window, 'pointermove', { clientX: 101, clientY: 101 });
    firePointer(window, 'pointerup', { clientX: 101, clientY: 101 });
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 20, y: 30 });
    expect(history.canUndo()).toBe(false);

    const panel = host.querySelector<HTMLElement>('.fc-illustration') ?? overlay;
    firePointer(panel, 'pointerdown', { clientX: 100, clientY: 100 });
    firePointer(window, 'pointermove', { clientX: 110, clientY: 105 });
    firePointer(window, 'pointermove', { clientX: 140, clientY: 120 });
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 20, y: 30 });
    expect(panel.style.left).toBe('60px');
    firePointer(window, 'pointerup', { clientX: 140, clientY: 120 });
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 60, y: 50 });
    expect(history.undo()).toBe(true);
    expect(store.getState().illustrations.illustrations[0]).toMatchObject({ x: 20, y: 30 });
    expect(history.canUndo()).toBe(false);

    handle.detach();
    host.remove();
  });

  it('resizes from any handle; a picture keeps its shape, a shape only with Shift', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    freeShape(store);
    mutators.upsertIllustration(store, {
      id: 'image-1',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
      x: 300,
      y: 30,
      w: 200,
      h: 100,
    });
    const handle = attachSessionIllustrations({ host, store });
    const grip = (id: string, name: string): HTMLElement => {
      const found = host.querySelector<HTMLElement>(
        `[data-illustration-id="${id}"] .fc-drawing-handle[data-handle="${name}"]`,
      );
      if (!found) throw new Error(`missing ${name} handle`);
      return found;
    };
    const drag = (target: HTMLElement, dx: number, dy: number, shiftKey = false): void => {
      firePointer(target, 'pointerdown', { clientX: 0, clientY: 0 });
      firePointer(window, 'pointermove', { clientX: dx, clientY: dy, shiftKey });
      firePointer(window, 'pointerup', { clientX: dx, clientY: dy, shiftKey });
    };
    const item = (id: string) =>
      store.getState().illustrations.illustrations.find((entry) => entry.id === id);

    drag(grip('shape-1', 'nw'), -20, -10);
    expect(item('shape-1')).toMatchObject({ x: 0, y: 20, w: 180, h: 106 });
    drag(grip('shape-1', 'se'), 180, 0);
    expect(item('shape-1')).toMatchObject({ w: 360, h: 106 });
    drag(grip('shape-1', 'se'), 360, 0, true);
    expect(item('shape-1')).toMatchObject({ w: 720, h: 212 });

    drag(grip('image-1', 'se'), 200, 0);
    expect(item('image-1')).toMatchObject({ x: 300, y: 30, w: 400, h: 200 });
    drag(grip('image-1', 'e'), -100, 0);
    expect(item('image-1')).toMatchObject({ w: 300, h: 200 });

    handle.detach();
    host.remove();
  });

  it('docks a dragged edge to the nearest gridline while Alt is held', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    freeShape(store);
    const handle = attachSessionIllustrations({ host, store });
    const { viewport } = store.getState();
    const layout = layoutForView(store.getState());
    const span = Array.from({ length: 12 }, (_, index) => index);
    const colEdges = span.map((col) => cellRectUnclamped(layout, viewport, 0, col).x);
    const rowEdges = span.map((row) => cellRectUnclamped(layout, viewport, row, 0).y);
    const nearest = (edges: number[], value: number): number =>
      edges.reduce((best, edge) => (Math.abs(edge - value) < Math.abs(best - value) ? edge : best));
    const drag = (target: Element, dx: number, dy: number, altKey: boolean): void => {
      firePointer(target, 'pointerdown', { clientX: 0, clientY: 0 });
      firePointer(window, 'pointermove', { clientX: dx, clientY: dy, altKey });
      firePointer(window, 'pointerup', { clientX: dx, clientY: dy, altKey });
    };
    const item = () => store.getState().illustrations.illustrations[0];
    const panel = (): HTMLElement => {
      const found = host.querySelector<HTMLElement>('.fc-illustration');
      if (!found) throw new Error('missing session illustration overlay');
      return found;
    };

    drag(panel(), 37, 3, false);
    expect(item()).toMatchObject({ x: 57, y: 33 });
    drag(panel(), 0, 5, true);
    expect(item()).toMatchObject({ x: nearest(colEdges, 57), y: nearest(rowEdges, 38) });
    // Only the dragged corner moves; the top-left edge stays on its gridline.
    const before = item();
    const se = panel().querySelector('.fc-drawing-handle[data-handle="se"]');
    if (!se || before?.x === undefined || before.y === undefined) throw new Error('missing state');
    const right = before.x + (before.w ?? 0) + 13;
    const bottom = before.y + (before.h ?? 0) + 7;
    drag(se, 13, 7, true);
    expect(item()).toMatchObject({
      x: before.x,
      y: before.y,
      w: nearest(colEdges, right) - before.x,
      h: nearest(rowEdges, bottom) - before.y,
    });

    handle.detach();
    host.remove();
  });

  it('opens the object menu on a right click and arranges the object from it', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    const history = new History();
    freeShape(store);
    freeShape(store, { id: 'shape-2', shape: 'oval', x: 60 });
    const handle = attachSessionIllustrations({ host, store, history });
    const hostMenu = vi.fn();
    host.addEventListener('contextmenu', hostMenu);
    const menu = (): HTMLElement | null =>
      document.querySelector<HTMLElement>('.fc-ctxmenu--object');
    const first = host.querySelector<HTMLElement>('[data-illustration-id="shape-1"]');
    if (!first) throw new Error('missing session illustration overlay');

    const event = new MouseEvent('contextmenu', { bubbles: true, cancelable: true });
    first.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(true);
    expect(hostMenu).not.toHaveBeenCalled();
    expect(menu()?.getAttribute('aria-label')).toBe('Rectangle 1');
    const items = Array.from(
      menu()?.querySelectorAll<HTMLButtonElement>('.fc-ctxmenu__item') ?? [],
    );
    expect(items.map((item) => [item.textContent, item.disabled])).toEqual([
      ['Bring to Front', false],
      ['Send to Back', true],
    ]);
    expect(store.getState().ui.selectedObject).toEqual({ id: 'shape-1', name: 'Rectangle 1' });

    items[0]?.click();
    expect(menu()).toBeNull();
    expect(store.getState().illustrations.illustrations.map((item) => item.id)).toEqual([
      'shape-2',
      'shape-1',
    ]);
    expect(history.undo()).toBe(true);
    expect(store.getState().illustrations.illustrations.map((item) => item.id)).toEqual([
      'shape-1',
      'shape-2',
    ]);

    const second = host.querySelector<HTMLElement>('[data-illustration-id="shape-2"]');
    if (!second) throw new Error('missing second overlay');
    fireKey(second, 'F10', { shiftKey: true });
    expect(menu()?.style.display).toBe('block');
    expect(menu()?.getAttribute('aria-label')).toBe('Oval 1');

    host.removeEventListener('contextmenu', hostMenu);
    handle.detach();
    expect(menu()).toBeNull();
    host.remove();
  });

  it('leaves the name box to a chart selected by another overlay', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    freeShape(store);
    const handle = attachSessionIllustrations({ host, store });
    mutators.setSelectedObject(store, { id: 'chart-1', name: 'Chart 1' });
    firePointer(host, 'pointerdown');
    handle.detach();
    expect(store.getState().ui.selectedObject).toEqual({ id: 'chart-1', name: 'Chart 1' });
    host.remove();
  });

  it('reauthorizes illustration mutations while a viewer policy is active', async () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    const history = new History();
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    const controller = new InteractionController({
      store,
      getWb: () => wb,
      history,
    });
    const unregister = registerInteractionController(store, controller);
    controller.setPolicy(viewerPolicy());
    mutators.upsertIllustration(store, {
      id: 'viewer-image',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
      x: 20,
      y: 30,
      w: 160,
      h: 96,
    });
    mutators.upsertIllustration(store, {
      id: 'viewer-shape',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 40,
      y: 50,
      w: 160,
      h: 96,
    });

    expect(updateSessionIllustration(store, 'viewer-image', { x: 80 }, history, wb)).toBeNull();
    expect(clearSessionIllustration(store, 'viewer-image', history, wb)).toBe(false);
    expect(duplicateSessionIllustration(store, 'viewer-image', history, wb)).toBeNull();
    expect(arrangeSessionIllustration(store, 'viewer-image', 'bring-front', history)).toBeNull();
    expect(store.getState().illustrations.illustrations.map((item) => item.id)).toEqual([
      'viewer-image',
      'viewer-shape',
    ]);
    expect(history.canUndo()).toBe(false);

    unregister();
    controller.dispose();
    wb.dispose();
    host.remove();
  });

  describe('text editing', () => {
    const setup = (shape: 'rectangle' | 'line' = 'rectangle') => {
      const host = document.createElement('div');
      document.body.appendChild(host);
      const store = createSpreadsheetStore();
      mutators.upsertIllustration(store, {
        id: 'shape-1',
        kind: 'shape',
        shape,
        sheet: 0,
        x: 100,
        y: 100,
        w: 200,
        h: 80,
      });
      const history = new History();
      const handle = attachSessionIllustrations({ host, store, history });
      const panel = host.querySelector<HTMLElement>('.fc-illustration');
      if (!panel) throw new Error('missing panel');
      return { host, store, history, handle, panel };
    };

    it('enters text editing on a double click and keeps the shape selected', () => {
      const { host, handle, panel } = setup();
      firePointer(panel, 'pointerdown');
      panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
      expect(editor).not.toBeNull();
      expect(document.activeElement).toBe(editor);
      // The caret starts at the top-left inner corner, not centred.
      expect(editor?.style.textAlign).toBe('left');
      expect(host.querySelector('.fc-illustration--selected')).not.toBeNull();
      handle.detach();
    });

    it('commits the text on leaving the editor as one undo step', () => {
      const { host, store, history, handle, panel } = setup();
      firePointer(panel, 'pointerdown');
      panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
      if (!editor) throw new Error('missing editor');
      editor.value = 'Hello';
      editor.dispatchEvent(new FocusEvent('blur'));
      expect(store.getState().illustrations.illustrations[0]?.text).toBe('Hello');
      expect(host.querySelector('.fc-illustration textarea')).toBeNull();
      history.undo();
      expect(store.getState().illustrations.illustrations[0]?.text).toBeUndefined();
      handle.detach();
    });

    describe('default text layout', () => {
      const withTheme = async (
        options?: Parameters<typeof WorkbookHandle.createDefault>[0],
        extra: { textBox?: boolean } = {},
      ) => {
        const wb = await WorkbookHandle.createDefault(options);
        const theme = wb.getWorkbookTheme();
        if (!theme) throw new Error('missing theme');
        const host = document.createElement('div');
        document.body.appendChild(host);
        const store = createSpreadsheetStore();
        mutators.upsertIllustration(store, {
          id: 'shape-1',
          kind: 'shape',
          shape: 'rectangle',
          sheet: 0,
          x: 100,
          y: 100,
          w: 200,
          h: 80,
          text: 'hello',
          ...extra,
        });
        const handle = attachSessionIllustrations({
          host,
          store,
          history: new History(),
          getWb: () => wb,
        });
        const panel = host.querySelector<HTMLElement>('.fc-illustration');
        if (!panel) throw new Error('missing panel');
        return { wb, theme, host, handle, panel };
      };

      it('draws top-left, 11 pt, in the theme body font and colour, clipped', async () => {
        const { wb, theme, handle, panel } = await withTheme();
        const text = panel.querySelector('svg text');
        expect(text?.getAttribute('text-anchor')).not.toBe('middle');
        expect(Number(text?.getAttribute('font-size'))).toBeCloseTo(fontPointsToCssPx(11), 5);
        expect(text?.getAttribute('font-family')).toBe(theme.fonts.minorLatin);
        expect(text?.getAttribute('fill')).toBe(cssColorFromArgb(theme.colors[1] as number));
        expect(Number(text?.querySelector('tspan')?.getAttribute('y'))).toBeLessThan(40);
        expect(text?.closest('svg svg')).not.toBeNull();
        handle.detach();
        wb.dispose();
      });

      it('draws in the minor face of the profile language, as cells do', async () => {
        const { wb, theme, handle, panel } = await withTheme({ locale: 'ja', platform: 'mac' });
        const face = theme.minorScripts.find((s) => s.script === 'Jpan')?.typeface;
        expect(face).toBeTruthy();
        expect(panel.querySelector('svg text')?.getAttribute('font-family')).toBe(face);
        handle.detach();
        wb.dispose();
      });

      it('writes a text box in the theme dark colour, and names it a text box', async () => {
        const { wb, theme, host, handle, panel } = await withTheme(undefined, { textBox: true });
        const dark = cssColorFromArgb(theme.colors[0] as number);
        expect(panel.querySelector('svg text')?.getAttribute('fill')).toBe(dark);
        firePointer(panel, 'pointerdown');
        expect(panel.getAttribute('aria-label')).toBe('TextBox 1');
        panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
        expect(editor?.getAttribute('aria-label')).toBe('TextBox 1');
        const probe = document.createElement('span');
        probe.style.color = dark;
        expect(editor?.style.color).toBe(probe.style.color);
        handle.detach();
        wb.dispose();
      });

      it('opens the editor with the same size, font and colour', async () => {
        const { wb, theme, host, handle, panel } = await withTheme();
        firePointer(panel, 'pointerdown');
        panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
        expect(Number.parseFloat(editor?.style.fontSize ?? '')).toBeCloseTo(
          fontPointsToCssPx(11),
          4,
        );
        expect(editor?.style.fontFamily).toContain(theme.fonts.minorLatin);
        expect(editor?.style.color).not.toBe('');
        handle.detach();
        wb.dispose();
      });
    });

    it('does not edit the text of a line', () => {
      const { host, handle, panel } = setup('line');
      panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      expect(host.querySelector('.fc-illustration textarea')).toBeNull();
      handle.detach();
    });
  });

  it('stretches a picture to fill its box, as the spreadsheet draws a picture fill', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'image-stretch',
      kind: 'image',
      sheet: 0,
      src: 'data:image/png;base64,image',
    });
    const handle = attachSessionIllustrations({ host, store });
    expect(host.querySelector<HTMLImageElement>('img')?.style.objectFit).toBe('fill');
    handle.detach();
    host.remove();
  });
});

describe('shape text drawn from the engine style and text frame', () => {
  const PX_PER_PT = 96 / 72;
  const mount = (item: Partial<SessionIllustration>, wb?: WorkbookHandle) => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const store = createSpreadsheetStore();
    mutators.upsertIllustration(store, {
      id: 'shape-1',
      kind: 'shape',
      shape: 'rectangle',
      sheet: 0,
      x: 100,
      y: 100,
      w: 200,
      h: 80,
      text: 'hello',
      ...item,
    });
    const handle = attachSessionIllustrations({
      host,
      store,
      history: new History(),
      ...(wb ? { getWb: () => wb } : {}),
    });
    const panel = host.querySelector<HTMLElement>('.fc-illustration');
    if (!panel) throw new Error('missing panel');
    return { host, handle, panel };
  };

  const styled: Partial<SessionIllustration> = {
    nativeTextStyle: {
      color: {
        spec: { kind: ColorKind.Rgb, argb: 0xff336699, theme: 0, tint: 0, indexed: 0 },
        css: '#336699',
      },
      sizePt: 18,
      scheme: 'major',
    },
    textAnchor: 'b',
    textAlign: 'ctr',
    textInsetLeftPt: 1,
    textInsetTopPt: 2,
    textInsetRightPt: 3,
    textInsetBottomPt: 4,
  };

  it('draws the colour, size and theme face of the style, placed by anchor, alignment and insets', async () => {
    const wb = await WorkbookHandle.createDefault();
    const theme = wb.getWorkbookTheme();
    const { handle, panel } = mount(styled, wb);
    const text = panel.querySelector('svg text');
    const size = fontPointsToCssPx(18);
    expect(text?.getAttribute('fill')).toBe('#336699');
    expect(Number(text?.getAttribute('font-size'))).toBeCloseTo(size, 5);
    expect(text?.getAttribute('font-family')).toBe(theme?.fonts.majorLatin);
    expect(text?.getAttribute('text-anchor')).toBe('middle');
    const line = text?.querySelector('tspan');
    expect(Number(line?.getAttribute('x'))).toBeCloseTo(PX_PER_PT + (200 - 4 * PX_PER_PT) / 2, 5);
    expect(Number(line?.getAttribute('y'))).toBeCloseTo(80 - 4 * PX_PER_PT - size * 0.6, 5);
    handle.detach();
    wb.dispose();
  });

  it('opens the editor with the insets, size and alignment it draws', async () => {
    const wb = await WorkbookHandle.createDefault();
    const { host, handle, panel } = mount(styled, wb);
    firePointer(panel, 'pointerdown');
    panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
    expect(editor?.style.textAlign).toBe('center');
    expect(Number.parseFloat(editor?.style.fontSize ?? '')).toBeCloseTo(fontPointsToCssPx(18), 4);
    expect(Number.parseFloat(editor?.style.paddingLeft ?? '')).toBeCloseTo(PX_PER_PT, 4);
    expect(Number.parseFloat(editor?.style.paddingBottom ?? '')).toBeCloseTo(4 * PX_PER_PT, 4);
    handle.detach();
    wb.dispose();
  });

  it('turns the insets with text turned a quarter', () => {
    const { handle, panel } = mount({
      ...styled,
      textAnchor: 't',
      textAlign: 'l',
      textVert: 'vert',
    });
    const line = panel.querySelector('svg text tspan');
    // Turned clockwise, the text's left edge is the shape's top and its top the shape's right.
    expect(Number(line?.getAttribute('x'))).toBeCloseTo(2 * PX_PER_PT, 5);
    expect(Number(line?.getAttribute('y'))).toBeCloseTo(
      3 * PX_PER_PT + fontPointsToCssPx(18) * 0.6,
      5,
    );
    handle.detach();
  });

  const firstLine = (panel: HTMLElement) => {
    const text = panel.querySelector('svg text');
    const line = text?.querySelector('tspan');
    return {
      anchor: text?.getAttribute('text-anchor'),
      x: Number(line?.getAttribute('x')),
      y: Number(line?.getAttribute('y')),
    };
  };

  for (const [anchor, name] of [
    ['just', 'justified'],
    ['dist', 'distributed'],
  ] as const) {
    it(`draws a ${name} anchor at the top`, () => {
      const { handle, panel } = mount({ textAnchor: anchor });
      expect(firstLine(panel).y).toBeCloseTo(3.6 * PX_PER_PT + fontPointsToCssPx(11) * 0.6, 5);
      handle.detach();
    });
  }

  for (const [align, name] of [
    ['dist', 'distributed'],
    ['thaiDist', 'Thai distributed'],
    ['just', 'justified'],
    ['justLow', 'low justified'],
  ] as const) {
    it(`draws a ${name} alignment at the left`, () => {
      const { handle, panel } = mount({ textAlign: align });
      expect(firstLine(panel)).toMatchObject({ anchor: 'start', x: 7.2 * PX_PER_PT });
      handle.detach();
    });
  }

  it('draws lines at a fixed 1.2 em line height', () => {
    const { handle, panel } = mount({ ...styled, text: 'one\ntwo' });
    const second = panel.querySelectorAll('svg text tspan')[1];
    expect(Number(second?.getAttribute('dy'))).toBeCloseTo(fontPointsToCssPx(18) * 1.2, 5);
    handle.detach();
  });

  it("draws later paragraphs with the first paragraph's alignment, size and colour", () => {
    const { handle, panel } = mount({ ...styled, text: 'one\ntwo\nthree' });
    const text = panel.querySelector('svg text');
    const lines = [...(text?.querySelectorAll('tspan') ?? [])];
    expect(lines).toHaveLength(3);
    expect(text?.getAttribute('fill')).toBe('#336699');
    expect(text?.getAttribute('text-anchor')).toBe('middle');
    for (const line of lines) {
      expect(line.getAttribute('x')).toBe(lines[0]?.getAttribute('x'));
      for (const attr of ['fill', 'font-size', 'text-anchor']) {
        expect(line.hasAttribute(attr)).toBe(false);
      }
    }
    handle.detach();
  });

  describe('text editor placed as the drawing', () => {
    const openEditor = (host: HTMLElement, panel: HTMLElement) => {
      firePointer(panel, 'pointerdown');
      panel.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      const editor = host.querySelector<HTMLTextAreaElement>('.fc-illustration textarea');
      if (!editor) throw new Error('missing editor');
      return editor;
    };
    const px = (value: string) => Number.parseFloat(value);

    for (const anchor of ['t', 'ctr', 'b'] as const) {
      it(`starts the text where it is drawn for anchor ${anchor}, and keeps it there after`, () => {
        const { host, handle, panel } = mount({ ...styled, textAnchor: anchor, text: 'a\nb' });
        const drawn = firstLine(panel);
        const editor = openEditor(host, panel);
        expect(editor.style.transform).toBe('scale(1)');
        expect(px(editor.style.width)).toBe(200);
        expect(px(editor.style.height)).toBe(80);
        expect(px(editor.style.paddingTop)).toBeCloseTo(drawn.y - fontPointsToCssPx(18) * 0.6, 5);
        expect(px(editor.style.paddingLeft)).toBeCloseTo(PX_PER_PT, 5);
        expect(px(editor.style.paddingRight)).toBeCloseTo(3 * PX_PER_PT, 5);
        editor.dispatchEvent(new FocusEvent('blur'));
        const redrawn = host.querySelector<HTMLElement>('.fc-illustration');
        if (!redrawn) throw new Error('missing panel');
        expect(firstLine(redrawn).y).toBeCloseTo(drawn.y, 5);
        handle.detach();
      });
    }

    /** The centre of the editor's first line box, in the text frame. */
    const editorFirstLineCentre = (editor: HTMLTextAreaElement) => {
      const shift = editor.style.transform.match(/translate\(0px,(-?[\d.]+)px\)$/);
      const top = shift ? Number(shift[1]) : 0;
      return top + px(editor.style.paddingTop) + (px(editor.style.fontSize) * 1.2) / 2;
    };

    it("centres the overlay's first line where the editor's first line box is centred", () => {
      for (const anchor of ['t', 'ctr', 'b'] as const) {
        const { host, handle, panel } = mount({ ...styled, textAnchor: anchor, text: 'a\nb' });
        const drawn = panel.querySelector('svg text');
        expect(drawn?.getAttribute('dominant-baseline')).toBe('central');
        const centre = firstLine(panel).y;
        expect(editorFirstLineCentre(openEditor(host, panel))).toBeCloseTo(centre, 5);
        handle.detach();
      }
    });

    it('grows past the box with text taller than it, the first line where it is drawn', () => {
      const text = Array.from({ length: 5 }, (_, index) => `line ${index}`).join('\n');
      const { host, handle, panel } = mount({ ...styled, textAnchor: 'b', text });
      const centre = firstLine(panel).y;
      expect(centre).toBeLessThan(0);
      const editor = openEditor(host, panel);
      expect(px(editor.style.paddingTop)).toBe(0);
      expect(px(editor.style.height)).toBeCloseTo(80 - (centre - fontPointsToCssPx(18) * 0.6), 5);
      expect(editorFirstLineCentre(editor)).toBeCloseTo(centre, 5);
      handle.detach();
    });

    it('moves the first line as lines are added, by the anchor', () => {
      const { host, handle, panel } = mount({ ...styled, textAnchor: 'b', text: 'a' });
      const editor = openEditor(host, panel);
      const before = px(editor.style.paddingTop);
      editor.value = 'a\nb';
      editor.dispatchEvent(new Event('input'));
      expect(px(editor.style.paddingTop)).toBeCloseTo(before - fontPointsToCssPx(18) * 1.2, 5);
      handle.detach();
    });

    it('turns with text turned a quarter, starting where it is drawn', () => {
      const { host, handle, panel } = mount({ ...styled, textAnchor: 'ctr', textVert: 'vert' });
      const drawn = firstLine(panel);
      const editor = openEditor(host, panel);
      expect(editor.style.transform).toBe('scale(1) translate(200px,0px) rotate(90deg)');
      expect(px(editor.style.width)).toBe(80);
      expect(px(editor.style.height)).toBe(200);
      expect(px(editor.style.paddingTop)).toBeCloseTo(drawn.y - fontPointsToCssPx(18) * 0.6, 5);
      expect(px(editor.style.paddingLeft)).toBeCloseTo(
        drawn.x - (80 - 2 * PX_PER_PT - 4 * PX_PER_PT) / 2,
        5,
      );
      handle.detach();
    });
  });

  it('falls back to 11 pt at the default insets without an engine style', () => {
    const { handle, panel } = mount({});
    const text = panel.querySelector('svg text');
    expect(Number(text?.getAttribute('font-size'))).toBeCloseTo(fontPointsToCssPx(11), 5);
    expect(text?.getAttribute('font-family')).toBeNull();
    const line = text?.querySelector('tspan');
    expect(Number(line?.getAttribute('x'))).toBeCloseTo(7.2 * PX_PER_PT, 5);
    expect(Number(line?.getAttribute('y'))).toBeCloseTo(
      3.6 * PX_PER_PT + fontPointsToCssPx(11) * 0.6,
      5,
    );
    handle.detach();
  });
});
