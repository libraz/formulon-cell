/**
 * Host functions on the Workbook: registration as a calc change that is no undo step, results an
 * ASYNC or STREAM function delivers after the edit, and what removal, Manual, disposal, a
 * workbook swap and save + load leave in the cells.
 */
import { CalcMode, type HostCall, HostFunctionMode, StatusCode } from '@libraz/formulon';
import { mount, type SpreadsheetInstance, Workbook } from '@libraz/formulon-cell';
import { afterEach, describe, expect, it } from 'vitest';
import { spreadsheetInternals } from '../../src/mount/internals.js';
import { expectFormulonError, makeHost } from './helpers.js';

const BUSY = { code: 14 };
const NAME = { code: 4 };

const live: Array<{ dispose(): void; readonly disposed?: boolean }> = [];
afterEach(() => {
  for (const item of live.splice(0).reverse()) if (!item.disposed) item.dispose();
});

const createWorkbook = async (): Promise<Workbook> => {
  const wb = await Workbook.createDefault({ locale: 'en' });
  live.push(wb);
  return wb;
};

const mountSheet = async (): Promise<SpreadsheetInstance> => {
  const instance = await mount(makeHost(), { locale: 'en' });
  live.push(instance);
  return instance;
};

/** Lets the engine's result notification, posted in a fresh microtask, run. */
const delivered = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

/** An ASYNC function whose calls wait for `settle`. */
const deferred = (wb: Workbook, name: string) => {
  const pending: Array<(value: number) => void> = [];
  wb.addHostFunction({ name, mode: HostFunctionMode.Async }, () => {
    return new Promise<number>((resolve) => pending.push(resolve));
  });
  return { settle: (value: number) => pending.shift()?.(value) };
};

/** Recalc events of a mount and the value its store holds for a cell of sheet 0. */
const watch = (instance: SpreadsheetInstance) => {
  const { store } = spreadsheetInternals(instance);
  const recalcs: number[] = [];
  instance.on('recalc', (e) => recalcs.push(e.cells.length));
  return {
    recalcs,
    shown: (row: number, col: number) => store.getState().data.cells.get(`0:${row}:${col}`)?.value,
  };
};

describe('host function registration', () => {
  it('registers, reads back and calculates a SYNC function as a calc change', async () => {
    const wb = await createWorkbook();
    const sheet = wb.sheet(0);
    sheet.setFormula('A1', '=LATER()');
    expect(sheet.getValue('A1')).toEqual(NAME);
    const parts: unknown[] = [];
    wb.on('change', (e) => parts.push(...e.parts));

    expect(
      wb.addHostFunction(
        { name: 'Later', description: 'Doubles', params: [{ name: 'n', optional: true }] },
        (_call: HostCall, n) => (typeof n === 'number' ? n * 2 : 1),
      ),
    ).toBe('Later');
    expect(sheet.getValue('A1')).toBe(1);
    sheet.setFormula('A2', '=LATER(4)');
    expect(sheet.getValue('A2')).toBe(8);
    expect(wb.getHostFunction('LATER')).toMatchObject({ name: 'Later', description: 'Doubles' });
    expect(wb.listHostFunctions().map((fn) => fn.name)).toEqual(['Later']);
    expect(wb.hasPendingHostCalls()).toBe(false);
    expect(parts).toContain('calc');
  });

  it('throws the engine error for a name a locale reads as a cell reference', async () => {
    const wb = await createWorkbook();
    expectFormulonError(
      () => wb.addHostFunction({ name: 'NOW2' }, () => 1),
      StatusCode.InvalidArgument,
    );
    expect(wb.listHostFunctions()).toEqual([]);
  });

  it('refuses names and parameter lists the TSDoc lists, and removal of an unknown name', async () => {
    const wb = await createWorkbook();
    wb.addHostFunction({ name: 'MINE' }, () => 1);
    for (const name of ['', '1ABC', 'A B', '_X', 'R1C1']) {
      expectFormulonError(() => wb.addHostFunction({ name }, () => 1), StatusCode.InvalidArgument);
    }
    expectFormulonError(
      () =>
        wb.addHostFunction(
          { name: 'ORDER', params: [{ name: 'a', optional: true }, { name: 'b' }] },
          () => 1,
        ),
      StatusCode.InvalidArgument,
    );
    for (const name of ['sum', 'TRUE', 'mine']) {
      expectFormulonError(() => wb.addHostFunction({ name }, () => 1), StatusCode.AlreadyExists);
    }
    expectFormulonError(() => wb.removeHostFunction('NOPE'), StatusCode.NotFound);
    expect(wb.listHostFunctions().map((fn) => fn.name)).toEqual(['MINE']);
  });

  it('is no undo step in a mounted spreadsheet', async () => {
    const instance = await mountSheet();
    instance.workbook.addHostFunction({ name: 'ONE' }, () => 1);
    instance.workbook.removeHostFunction('ONE');
    instance.workbook.addHostFunction({ name: 'TWO' }, () => 2);
    instance.workbook.clearHostFunctions();
    expect(instance.history.canUndo).toBe(false);
  });
});

describe('host function results delivered later', () => {
  it('publishes an ASYNC result with one recalc when it arrives', async () => {
    const instance = await mountSheet();
    const wb = instance.workbook;
    const { settle } = deferred(wb, 'FETCHED');
    const seen = watch(instance);
    wb.sheet(0).setFormula('A1', '=FETCHED()');
    expect(wb.sheet(0).getValue('A1')).toEqual(BUSY);
    expect(wb.hasPendingHostCalls()).toBe(true);
    const before = seen.recalcs.length;

    settle(42);
    await delivered();
    expect(seen.recalcs.length).toBe(before + 1);
    expect(seen.shown(0, 0)).toEqual({ kind: 'number', value: 42 });
    expect(wb.hasPendingHostCalls()).toBe(false);
  });

  it('publishes each STREAM value as it is emitted', async () => {
    const instance = await mountSheet();
    const wb = instance.workbook;
    let stream: HostCall | undefined;
    wb.addHostFunction({ name: 'LIVEV', mode: HostFunctionMode.Stream }, (call) => {
      stream = call;
      return undefined;
    });
    const seen = watch(instance);
    wb.sheet(0).setFormula('A1', '=LIVEV()');
    expect(wb.sheet(0).getValue('A1')).toEqual(BUSY);

    stream?.emit(5);
    await delivered();
    expect(seen.shown(0, 0)).toEqual({ kind: 'number', value: 5 });
    stream?.emit(6);
    await delivered();
    expect(seen.shown(0, 0)).toEqual({ kind: 'number', value: 6 });
  });

  it('keeps #BUSY! under Manual until the next recalc', async () => {
    const instance = await mountSheet();
    const wb = instance.workbook;
    wb.setCalcMode(CalcMode.Manual);
    const { settle } = deferred(wb, 'FETCHED');
    wb.sheet(0).setFormula('A1', '=FETCHED()');
    wb.recalc();
    const seen = watch(instance);

    settle(3);
    await delivered();
    expect(seen.recalcs).toEqual([]);
    expect(wb.sheet(0).getValue('A1')).toEqual(BUSY);
    wb.recalc();
    expect(wb.sheet(0).getValue('A1')).toBe(3);
    await delivered();
    expect(seen.shown(0, 0)).toEqual({ kind: 'number', value: 3 });
  });

  it('reads #NAME? at once on removal with a call pending, and a late result publishes nothing', async () => {
    const instance = await mountSheet();
    const wb = instance.workbook;
    const { settle } = deferred(wb, 'FETCHED');
    wb.sheet(0).setFormula('A1', '=FETCHED()');
    expect(wb.hasPendingHostCalls()).toBe(true);

    wb.removeHostFunction('FETCHED');
    expect(wb.sheet(0).getValue('A1')).toEqual(NAME);
    expect(wb.hasPendingHostCalls()).toBe(false);
    const seen = watch(instance);
    settle(7);
    await delivered();
    expect(seen.recalcs).toEqual([]);
    expect(seen.shown(0, 0)).toMatchObject({ kind: 'error', code: NAME.code });
  });

  it('reads #NAME? at once when every host function is cleared', async () => {
    const wb = await createWorkbook();
    const { settle } = deferred(wb, 'FETCHED');
    wb.addHostFunction({ name: 'ONE' }, () => 1);
    wb.sheet(0).setFormula('A1', '=FETCHED()');
    wb.sheet(0).setFormula('A2', '=ONE()');

    wb.clearHostFunctions();
    expect(wb.listHostFunctions()).toEqual([]);
    expect(wb.sheet(0).getValue('A1')).toEqual(NAME);
    expect(wb.sheet(0).getValue('A2')).toEqual(NAME);
    settle(7);
    await delivered();
    expect(wb.sheet(0).getValue('A1')).toEqual(NAME);
  });

  it('delivers nothing to a disposed workbook', async () => {
    const wb = await Workbook.createDefault({ locale: 'en' });
    const { settle } = deferred(wb, 'FETCHED');
    wb.sheet(0).setFormula('A1', '=FETCHED()');
    wb.dispose();
    settle(1);
    await expect(delivered()).resolves.toBeUndefined();
  });

  it('leaves the mount alone when a result reaches the workbook it swapped out', async () => {
    const kept = await createWorkbook();
    const next = await createWorkbook();
    next.sheet(0).setNumber('A1', 9);
    const instance = await mountSheet();
    const first = instance.workbook;
    const { settle } = deferred(kept, 'FETCHED');
    kept.sheet(0).setFormula('A1', '=FETCHED()');
    const fromFirst = deferred(first, 'FETCHED');
    first.sheet(0).setFormula('A1', '=FETCHED()');

    const swapped = new Promise((resolve) => instance.on('workbook', resolve));
    instance.update({ workbook: next });
    await swapped;
    expect(first.disposed).toBe(true);
    const seen = watch(instance);

    fromFirst.settle(1);
    settle(2);
    await delivered();
    expect(seen.recalcs).toEqual([]);
    expect(seen.shown(0, 0)).toEqual({ kind: 'number', value: 9 });
    expect(kept.sheet(0).getValue('A1')).toBe(2);
  });
});

describe('host functions across save and load', () => {
  it('saves the formula and its value but not the registration', async () => {
    const wb = await createWorkbook();
    wb.addHostFunction({ name: 'ANSWER' }, () => 42);
    wb.sheet(0).setFormula('A1', '=ANSWER()');
    wb.sheet(0).setFormula('B1', '=A1+1');

    const loaded = await Workbook.load(wb.save().bytes, { locale: 'en' });
    live.push(loaded);
    const sheet = loaded.sheet(0);
    expect(loaded.listHostFunctions()).toEqual([]);
    expect(sheet.getFormula('A1')).toBe('=ANSWER()');
    expect(sheet.getValue('A1')).toBe(42);
    loaded.recalc();
    expect(sheet.getValue('A1')).toBe(42);

    sheet.setFormula('A1', '=ANSWER()');
    expect(sheet.getValue('A1')).toEqual(NAME);
    expect(sheet.getValue('B1')).toEqual(NAME);
    loaded.addHostFunction({ name: 'ANSWER' }, () => 7);
    expect(sheet.getValue('A1')).toBe(7);
    expect(sheet.getValue('B1')).toBe(8);
  });
});

describe('host functions in function help', () => {
  it('offers a host function after the LAMBDA names, with its parameters and description', async () => {
    const wb = await createWorkbook();
    wb.addHostFunction(
      {
        name: 'ZZTAX',
        description: 'Tax on an amount',
        params: [{ name: 'amount' }, { name: 'rate', optional: true }],
      },
      () => 0,
    );
    wb.setDefinedName({ name: 'ZZLAM', formula: '=LAMBDA(x, x)', scope: null });

    expect(wb.suggestFunctions('=zz', 3)?.names).toEqual(['ZZLAM', 'ZZTAX']);
    expect(wb.functionCallAt('=ZZTAX(1,', 9)).toEqual({
      name: 'ZZTAX',
      args: ['amount', '[rate]'],
      argIndex: 1,
    });
    expect(wb.describeFunction('zztax')).toEqual({
      name: 'ZZTAX',
      localizedName: 'ZZTAX',
      args: ['amount', '[rate]'],
      description: 'Tax on an amount',
    });
    wb.removeHostFunction('ZZTAX');
    expect(wb.describeFunction('ZZTAX')).toBeNull();
  });

  it('reports a host function and a LAMBDA name by the spelling the workbook holds', async () => {
    const wb = await createWorkbook();
    wb.addHostFunction({ name: 'Later', params: [{ name: 'n' }] }, () => 1);
    wb.setDefinedName({ name: 'TwiceOf', formula: '=LAMBDA(x, x*2)', scope: null });
    expect(wb.suggestFunctions('=lat', 4)?.names).toContain('Later');
    expect(wb.functionCallAt('=later(1', 8)).toMatchObject({ name: 'Later', args: ['n'] });
    expect(wb.describeFunction('LATER')).toMatchObject({ name: 'Later', localizedName: 'Later' });
    expect(wb.functionCallAt('=TWICEOF(1', 10)).toMatchObject({ name: 'TwiceOf', args: ['x'] });
    expect(wb.describeFunction('twiceof')).toMatchObject({ name: 'TwiceOf', args: ['x'] });
  });

  it('lets a LAMBDA name of the same spelling shadow the host function', async () => {
    const wb = await createWorkbook();
    wb.addHostFunction({ name: 'ZZSAME', params: [{ name: 'host' }] }, () => 0);
    wb.setDefinedName({ name: 'ZZSAME', formula: '=LAMBDA(lam, lam)', scope: null });
    expect(wb.suggestFunctions('=zzs', 4)?.names).toEqual(['ZZSAME']);
    expect(wb.describeFunction('ZZSAME')).toMatchObject({ args: ['lam'], description: '' });
  });
});
