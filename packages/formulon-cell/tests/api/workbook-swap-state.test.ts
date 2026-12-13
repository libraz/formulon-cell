/**
 * A workbook swap replaces every sheet-scoped projection: merges, charts, drawings, page setup,
 * named sheet views, sheet backgrounds and the sheet view read the incoming workbook, on the
 * active sheet and on the others, and nothing of the outgoing one survives. The outcome matches
 * a fresh mount of the incoming workbook, which reads only the sheets shown so far.
 */
import { ChartPlotType } from '@libraz/formulon';
import { mount, type SpreadsheetInstance, Workbook } from '@libraz/formulon-cell';
import { afterEach, describe, expect, it } from 'vitest';
import { saveSheetView } from '../../src/commands/sheet-views.js';
import { spreadsheetInternals } from '../../src/mount/internals.js';
import { WORKBOOK_SWAP_RESET } from '../../src/mount.js';
import { createSpreadsheetStore, mutators, type State } from '../../src/store/store.js';
import { makeHost } from './helpers.js';

// Instances go first: a mounted workbook is released by its instance, not under it.
const instances: SpreadsheetInstance[] = [];
const workbooks: Workbook[] = [];
afterEach(() => {
  for (const item of instances.splice(0)) if (!item.disposed) item.dispose();
  for (const item of workbooks.splice(0)) if (!item.disposed) item.dispose();
});

const track = (wb: Workbook): Workbook => {
  workbooks.push(wb);
  return wb;
};

/** Two sheets, each with a merge, a chart, a shape, a print area and a frozen pane. */
const rich = async (): Promise<Workbook> => {
  const wb = track(await Workbook.createDefault({ locale: 'en' }));
  wb.addSheet('Second');
  for (const index of [0, 1]) {
    const s = wb.sheet(index);
    for (let r = 1; r <= 4; r += 1) s.setNumber(`B${r}`, r * (index + 1));
    s.addMerge('D2:E3');
    s.addChart({ type: ChartPlotType.Bar, range: 'B1:B4' });
    s.addShape({ text: `shape ${index}`, anchor: { fromRow: 6, fromCol: 1, toRow: 8, toCol: 3 } });
    s.setPrintArea('A1:C10');
    s.updateView({ freezeRows: 1, freezeCols: 2 });
  }
  return wb;
};

/** Two sheets and nothing on them. */
const bare = async (): Promise<Workbook> => {
  const wb = track(await Workbook.createDefault({ locale: 'en' }));
  wb.addSheet('Second');
  return wb;
};

const reload = async (make: () => Promise<Workbook>): Promise<Workbook> =>
  track(await Workbook.load((await make()).save().bytes, { locale: 'en' }));

const mountWith = async (workbook: Workbook): Promise<SpreadsheetInstance> => {
  const host = makeHost();
  const instance = await mount(host, { locale: 'en', workbook });
  instances.push(instance);
  hosts.set(instance, host);
  return instance;
};

const swap = async (instance: SpreadsheetInstance, next: Workbook): Promise<void> => {
  const swapped = new Promise((resolve) => instance.on('workbook', resolve));
  instance.update({ workbook: next });
  await swapped;
};

const hosts = new WeakMap<SpreadsheetInstance, HTMLElement>();

/** Click the sheet's tab, as a user switching sheets would. */
const selectSheet = (instance: SpreadsheetInstance, sheet: number): void => {
  const tab = hosts
    .get(instance)
    ?.querySelector<HTMLElement>(`[role="tab"][data-fc-sheet-index="${sheet}"]`);
  if (!tab) throw new Error(`no tab for sheet ${sheet}`);
  tab.click();
  expect(spreadsheetInternals(instance).store.getState().data.sheetIndex).toBe(sheet);
};

/** A named sheet view and a background picture on each sheet, as the ribbon sets them. */
const addSessionState = (instance: SpreadsheetInstance): void => {
  const { store } = spreadsheetInternals(instance);
  for (const sheet of [0, 1]) {
    selectSheet(instance, sheet);
    saveSheetView(store, `view-${sheet}-1`, `Saved ${sheet}`);
    mutators.setSheetBackgroundImage(store, sheet, `data:image/png;base64,AAA${sheet}`);
  }
  selectSheet(instance, 0);
};

/** The sheet-scoped projections of every sheet, without minted ids. */
const projection = (instance: SpreadsheetInstance) => {
  const s = spreadsheetInternals(instance).store.getState();
  return {
    sheet: s.data.sheetIndex,
    merges: [...s.merges.byAnchor.values()]
      .map((r) => `${r.sheet}:${r.r0},${r.c0}-${r.r1},${r.c1}`)
      .sort(),
    charts: s.charts.charts.map((c) => `${c.sheet}:${c.kind}`).sort(),
    illustrations: s.illustrations.illustrations.map((i) => `${i.sheet}:${i.kind}`).sort(),
    drawingOrder: s.drawings.order.length,
    pageSetup: [...s.pageSetup.setupBySheet.entries()]
      .map(([sheet, setup]) => `${sheet}:${JSON.stringify(setup.printArea ?? null)}`)
      .sort(),
    freeze: [s.layout.freezeRows, s.layout.freezeCols],
    sheetViews: s.sheetViews.views.map((v) => `${v.sheet}:${v.name}`).sort(),
    activeView: s.sheetViews.activeViewId,
    backgrounds: [...s.ui.sheetBackgroundImages.keys()].sort(),
  };
};

/** What `rich()` reads on a sheet: its own merge, chart, shape, print area and freeze. */
const richSheet = (sheet: number) => ({
  merges: [`${sheet}:1,3-2,4`],
  charts: [`${sheet}:column`],
  illustrations: [`${sheet}:shape`],
  pageSetup: `${sheet}:"A1:C10"`,
  freeze: [1, 2],
});

const sheetOf = (p: ReturnType<typeof projection>, sheet: number) => ({
  merges: p.merges.filter((m) => m.startsWith(`${sheet}:`)),
  charts: p.charts.filter((m) => m.startsWith(`${sheet}:`)),
  illustrations: p.illustrations.filter((m) => m.startsWith(`${sheet}:`)),
  pageSetup: p.pageSetup.find((m) => m.startsWith(`${sheet}:`)),
  freeze: p.freeze,
});

/** Sheet by sheet, nothing of `rich()` or of its session state is left after swapping to `bare()`. */
const expectNothingOfOutgoing = (instance: SpreadsheetInstance): void => {
  for (const sheet of [0, 1]) {
    if (sheet === 1) selectSheet(instance, 1);
    const p = projection(instance);
    expect.soft(p.merges, `merges on sheet ${sheet}`).toEqual([]);
    expect.soft(p.charts, `charts on sheet ${sheet}`).toEqual([]);
    expect.soft(p.illustrations, `shapes on sheet ${sheet}`).toEqual([]);
    expect.soft(p.drawingOrder, `drawing order on sheet ${sheet}`).toBe(0);
    expect
      .soft(
        p.pageSetup.filter((e) => !e.endsWith(':null')),
        `page setup on sheet ${sheet}`,
      )
      .toEqual([]);
    expect.soft(p.freeze, `freeze on sheet ${sheet}`).toEqual([0, 0]);
    expect.soft(p.sheetViews, `named views on sheet ${sheet}`).toEqual([]);
    expect.soft(p.activeView, `shown view on sheet ${sheet}`).toBeNull();
    expect.soft(p.backgrounds, `backgrounds on sheet ${sheet}`).toEqual([]);
  }
};

const cases: [string, () => Promise<Workbook>, () => Promise<Workbook>][] = [
  ['a new workbook', rich, bare],
  ['a loaded workbook', () => reload(rich), () => reload(bare)],
];

describe('workbook swap: sheet-scoped state', () => {
  it.each(cases)(
    'drops everything of the outgoing workbook, swapping to %s',
    async (_n, from, to) => {
      const instance = await mountWith(await from());
      selectSheet(instance, 1);
      expect(sheetOf(projection(instance), 1)).toEqual(richSheet(1));
      selectSheet(instance, 0);
      expect(sheetOf(projection(instance), 0)).toEqual(richSheet(0));
      addSessionState(instance);

      await swap(instance, await to());
      expectNothingOfOutgoing(instance);
    },
  );

  it('drops everything of an outgoing workbook the host already disposed', async () => {
    const outgoing = await rich();
    const instance = await mountWith(outgoing);
    selectSheet(instance, 1);
    selectSheet(instance, 0);
    addSessionState(instance);
    outgoing.dispose();

    await swap(instance, await bare());
    expectNothingOfOutgoing(instance);
  });

  it.each(cases)('reads the incoming workbook, swapping from %s', async (_n, to, from) => {
    const instance = await mountWith(await from());
    selectSheet(instance, 1);
    selectSheet(instance, 0);
    addSessionState(instance);

    await swap(instance, await to());
    const first = projection(instance);
    expect.soft(sheetOf(first, 0), 'sheet 0').toEqual(richSheet(0));
    // The outgoing workbook's default entry for sheet 1 must not stand in for the incoming one.
    expect
      .soft(sheetOf(first, 1).pageSetup, 'sheet 1 page setup before it is shown')
      .toBeUndefined();
    expect.soft(first.sheetViews, 'named views').toEqual([]);
    expect.soft(first.backgrounds, 'backgrounds').toEqual([]);
    selectSheet(instance, 1);
    expect.soft(sheetOf(projection(instance), 1), 'sheet 1').toEqual(richSheet(1));
  });

  it('returns every slice of the reset list to its initial value during the swap', async () => {
    const instance = await mountWith(await rich());
    selectSheet(instance, 1);
    selectSheet(instance, 0);
    addSessionState(instance);
    const { store } = spreadsheetInternals(instance);
    const seen: State[] = [];
    const unsubscribe = store.subscribe((state) => seen.push(state));

    await swap(instance, await bare());
    unsubscribe();
    const initial = createSpreadsheetStore().getState();
    for (const key of WORKBOOK_SWAP_RESET) {
      expect
        .soft(
          seen.some((state) => sameValue(state[key], initial[key])),
          `${key} passes through its initial value`,
        )
        .toBe(true);
    }
  });
});

/** Deep equality across Map and Set, for store slices. */
const sameValue = (a: unknown, b: unknown): boolean =>
  JSON.stringify(plain(a)) === JSON.stringify(plain(b));

const plain = (v: unknown): unknown => {
  if (v instanceof Map) return { map: [...v.entries()].map(([k, x]) => [plain(k), plain(x)]) };
  if (v instanceof Set) return { set: [...v].map(plain) };
  if (Array.isArray(v)) return v.map(plain);
  if (v && typeof v === 'object')
    return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, plain(x)]));
  return v;
};
