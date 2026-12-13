// While a batch scope is open, no engine edit may run with the engine in an automatic mode: such an
// edit calculates before it returns, which a batch promises to do once, at its end. The engine's own
// declarations name the edits that can calculate, so the sweeps below need no list of their own.
// The sweeps drive members with dummy arguments, so a path those cannot reach is covered only by the
// static check that no read fallback wraps an edit; a bare engine call added there escapes both.
import { readdirSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { AnchorKind, ChartPlotType } from '@libraz/formulon';
import { afterEach, describe, expect, it } from 'vitest';
import { Chart } from '../../../src/api/chart.js';
import { Drawing, Picture, Shape, Slicer } from '../../../src/api/drawing.js';
import { registerJournalOverride } from '../../../src/api/journal/index.js';
import { SheetOoxml, WorkbookOoxml } from '../../../src/api/ooxml.js';
import { Pivot } from '../../../src/api/pivot.js';
import { PivotCache } from '../../../src/api/pivot-cache.js';
import { mount } from '../../../src/api/spreadsheet/instance.js';
import { Table } from '../../../src/api/table.js';
import { installedMemberSpecs, Sheet, Workbook, workbookOf } from '../../../src/api/workbook.js';
import type { Workbook as EngineWorkbook } from '../../../src/engine/types.js';
import { WorkbookHandle } from '../../../src/engine/workbook-handle.js';
import { createHostElement, installDomStubs, uninstallDomStubs } from '../../test-utils/dom.js';

const MANUAL = 1;
const srcDir = resolve(dirname(fileURLToPath(import.meta.url)), '../../../src');

/** Engine methods whose declaration says the edit can calculate before returning. */
const countedEdits = (): ReadonlySet<string> => {
  const pkg = createRequire(import.meta.url).resolve('@libraz/formulon/package.json');
  const dts = readFileSync(join(dirname(pkg), 'dist/formulon.d.ts'), 'utf8');
  const names = new Set<string>();
  for (const [, doc, name] of dts.matchAll(/\/\*\*((?:(?!\*\/)[\s\S])*)\*\/\s*\n\s*(\w+)\s*\(/g)) {
    if (/this edit can calculate before returning/.test(doc ?? '')) names.add(name as string);
  }
  // The batch's own switch into and out of Manual.
  names.delete('setCalcMode');
  return names;
};
const COUNTED = countedEdits();

interface Recorded {
  readonly name: string;
  readonly mode: number;
}

interface Recording {
  readonly handle: WorkbookHandle;
  /** Runs `fn` with recording on and returns the counted edits it made; a throw from `fn` is
   *  swallowed, since only the mode at each engine call matters. */
  during(fn: () => unknown): Recorded[];
}

const live: WorkbookHandle[] = [];
let mounted: (() => void) | null = null;
afterEach(() => {
  mounted?.();
  mounted = null;
  for (const h of live.splice(0)) h.dispose();
});

/** A handle whose engine records every counted edit with the engine's mode at the call. */
const recordingHandle = async (): Promise<Recording> => {
  const handle = await WorkbookHandle.createDefault({});
  expect(handle.isStub, 'this test needs the real engine').toBe(false);
  live.push(handle);
  const raw = handle.engineWorkbook();
  const calls: Recorded[] = [];
  let on = false;
  const proxies = new WeakMap<object, object>();
  const targets = new WeakMap<object, object>();
  const unwrap = (value: unknown): unknown => {
    if (typeof value !== 'object' || value === null) return value;
    const target = targets.get(value);
    if (target) return target;
    if (Object.getPrototypeOf(value) !== Object.prototype) return value;
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, unwrap(v)]));
  };
  const wrap = (value: unknown): unknown => {
    if (typeof value !== 'object' || value === null) return value;
    const proto = Object.getPrototypeOf(value);
    if (proto === Object.prototype || proto === null) return value;
    if (Array.isArray(value) || ArrayBuffer.isView(value)) return value;
    const known = proxies.get(value);
    if (known) return known;
    const proxy = new Proxy(value, {
      get(target, key) {
        const member = Reflect.get(target, key, target) as unknown;
        if (typeof member !== 'function') return wrap(member);
        return (...args: unknown[]) => {
          if (on && typeof key === 'string' && COUNTED.has(key)) {
            calls.push({ name: key, mode: raw.getCalcMode() });
          }
          return wrap((member as (...a: unknown[]) => unknown).apply(target, args.map(unwrap)));
        };
      },
    });
    proxies.set(value, proxy);
    targets.set(proxy, value);
    return proxy;
  };
  Object.defineProperty(handle, 'wb', { value: wrap(raw) as EngineWorkbook });
  return {
    handle,
    during: (fn) => {
      const from = calls.length;
      on = true;
      try {
        const out = fn();
        if (out instanceof Promise) out.catch(() => undefined);
      } catch {
        // Dummy arguments may be refused.
      } finally {
        on = false;
      }
      return calls.slice(from);
    },
  };
};

const PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  ),
  (c) => c.charCodeAt(0),
);
const ANCHOR = { kind: AnchorKind.TwoCell, fromRow: 5, fromCol: 3, toRow: 9, toCol: 5 };

const seeded = (wb: Workbook) => {
  const s = wb.sheet(0);
  s.setValues('A1', [
    ['Region', 'Sales'],
    ['East', 120],
    ['West', 90],
  ]);
  return s;
};

const withCache = (wb: Workbook) => {
  seeded(wb);
  const cache = wb.addPivotCache();
  cache.setWorksheetSource({ range: 'A1:B3', sheet: wb.sheet(0) });
  cache.refresh();
  return cache;
};

/** Each member host: its facade prototype and a facade instance made on a fresh workbook. */
const HOSTS: Record<string, { readonly proto: object; make(wb: Workbook): object }> = {
  workbook: { proto: Workbook.prototype, make: (wb) => wb },
  sheet: { proto: Sheet.prototype, make: (wb) => wb.sheet(0) },
  'workbook.ooxml': { proto: WorkbookOoxml.prototype, make: (wb) => wb.ooxml },
  'sheet.ooxml': { proto: SheetOoxml.prototype, make: (wb) => wb.sheet(0).ooxml },
  table: {
    proto: Table.prototype,
    make: (wb) => seeded(wb).addTable({ range: 'A1:B3', name: 'Sales' }),
  },
  drawing: {
    proto: Drawing.prototype,
    make: (wb) => wb.sheet(0).addShape({ text: 's', anchor: ANCHOR }),
  },
  shape: {
    proto: Shape.prototype,
    make: (wb) => wb.sheet(0).addShape({ text: 's', anchor: ANCHOR }),
  },
  picture: {
    proto: Picture.prototype,
    make: (wb) => wb.sheet(0).addPicture(PNG, { anchor: ANCHOR }),
  },
  chart: {
    proto: Chart.prototype,
    make: (wb) => seeded(wb).addChart({ type: ChartPlotType.Bar, range: 'A1:B3' }),
  },
  slicer: {
    proto: Slicer.prototype,
    make: (wb) => {
      seeded(wb).addTable({ range: 'A1:B3', name: 'Sales' });
      return wb.sheet(0).addSlicer('Sales', 'Region', { anchor: ANCHOR });
    },
  },
  pivotCache: { proto: PivotCache.prototype, make: withCache },
  pivot: {
    proto: Pivot.prototype,
    make: (wb) => wb.sheet(0).addPivot({ name: 'P', cacheId: withCache(wb), anchor: 'E1' }),
  },
};

/** Arguments that name a cell well clear of the seeded data; the engine may refuse them. */
const DUMMY_ARGS = [20, 1, 1, 20, 1, 1];

type Member = readonly [label: string, hostId: string, name: string];

/** The pass-through writes of every installed member file. */
const writeMembers = (): Member[] =>
  installedMemberSpecs.flatMap(({ hostId, spec }) =>
    [...(spec.cellWrite ?? []), ...Object.values(spec.change ?? {}).flat()].map(
      (name): Member => [`${hostId}.${name}`, hostId, name as string],
    ),
  );

const ownMethods = (proto: object): string[] => {
  const names = new Set<string>();
  for (let p = proto; p !== Object.prototype; p = Object.getPrototypeOf(p)) {
    for (const name of Object.getOwnPropertyNames(p)) {
      if (name === 'constructor' || name === 'dispose') continue;
      if (typeof Object.getOwnPropertyDescriptor(p, name)?.value === 'function') names.add(name);
    }
  }
  return [...names];
};

/** Every method on each host's prototype chain: member files and class members alike. */
const facadeMethods = (): Member[] =>
  Object.entries(HOSTS).flatMap(([hostId, { proto }]) =>
    ownMethods(proto).map((name): Member => [`${hostId}.${name}`, hostId, name]),
  );

const outsideManual = (calls: readonly Recorded[]): Recorded[] =>
  calls.filter((c) => c.mode !== MANUAL);

type Callable = Record<string, (...args: unknown[]) => unknown>;

const facadeOn = async (
  hostId: string,
): Promise<{ rec: Recording; wb: Workbook; facade: Callable }> => {
  const rec = await recordingHandle();
  const wb = workbookOf(rec.handle);
  const facade = (HOSTS[hostId] as (typeof HOSTS)[string]).make(wb) as Callable;
  return { rec, wb, facade };
};

describe('engine edits inside an open batch run in Manual', () => {
  it('reads the counted edits from the engine declarations', () => {
    for (const name of ['setNumber', 'insertRows', 'addPivot', 'rename', 'addHostFunction']) {
      expect(COUNTED.has(name), name).toBe(true);
    }
  });

  it('knows every member host', () => {
    const hosts = new Set(installedMemberSpecs.map((s) => s.hostId));
    expect([...hosts].filter((id) => !(id in HOSTS))).toEqual([]);
  });

  it.each(writeMembers())('pass-through write %s', async (_label, hostId, name) => {
    const { rec, wb, facade } = await facadeOn(hostId);
    // The journal would read the slice the dummy arguments name; only the edit is under test.
    const off = registerJournalOverride(hostId, name, 'none');
    let seen: Recorded[];
    try {
      seen = rec.during(() => wb.batch(() => facade[name]?.(...DUMMY_ARGS)));
    } finally {
      off();
    }
    expect(outsideManual(seen)).toEqual([]);
    if (COUNTED.has(name)) expect(seen.map((c) => c.name)).toContain(name);
  });

  it.each(facadeMethods())('facade method %s', async (_label, hostId, name) => {
    const { rec, wb, facade } = await facadeOn(hostId);
    const seen = rec.during(() => wb.batch(() => facade[name]?.(...DUMMY_ARGS)));
    expect(outsideManual(seen)).toEqual([]);
  });

  it.each(ownMethods(WorkbookHandle.prototype))('handle method %s', async (name) => {
    const rec = await recordingHandle();
    const method = (rec.handle as unknown as Callable)[name];
    const seen = rec.during(() =>
      rec.handle.withBatchedRecalc(() => method?.call(rec.handle, 0, ...DUMMY_ARGS)),
    );
    expect(outsideManual(seen)).toEqual([]);
  });

  it('undoes and redoes sheet structure and cell edits in Manual', async () => {
    const rec = await recordingHandle();
    const wb = workbookOf(rec.handle);
    installDomStubs();
    const { host, cleanup } = createHostElement();
    const instance = await mount(host, { workbook: wb });
    mounted = () => {
      instance.dispose();
      cleanup();
      uninstallDomStubs();
    };
    instance.history.clear();
    wb.sheet(0).setNumber('A1', 1);
    const added = wb.addSheet('Extra');
    added.rename('Renamed');
    added.move(0);
    added.copy();
    const seen: Recorded[] = [];
    while (instance.history.canUndo) seen.push(...rec.during(() => instance.history.undo()));
    while (instance.history.canRedo) seen.push(...rec.during(() => instance.history.redo()));
    expect(new Set(seen.map((c) => c.name))).toEqual(
      new Set(['setNumber', 'setBlank', 'addSheet', 'rename', 'move', 'copySheet', 'removeSheet']),
    );
    expect(outsideManual(seen)).toEqual([]);
  });

  it('never wraps an engine edit in the read fallback', () => {
    const edit = new RegExp(`\\.(?:${[...COUNTED].join('|')})\\(`);
    const offenders: string[] = [];
    for (const file of readdirSync(srcDir, { recursive: true, encoding: 'utf8' })) {
      if (!file.endsWith('.ts')) continue;
      const text = readFileSync(join(srcDir, file), 'utf8');
      for (const match of text.matchAll(/\borFallback\(/g)) {
        const start = match.index ?? 0;
        let depth = 0;
        let end = start + match[0].length - 1;
        for (; end < text.length; end += 1) {
          if (text[end] === '(') depth += 1;
          else if (text[end] === ')' && --depth === 0) break;
        }
        if (edit.test(text.slice(start, end + 1))) {
          offenders.push(`${file}:${text.slice(0, start).split('\n').length}`);
        }
      }
    }
    expect(offenders).toEqual([]);
  });
});
