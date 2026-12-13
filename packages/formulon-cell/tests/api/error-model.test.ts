import { FormulonError, StatusCode, ValueKind } from '@libraz/formulon';
import {
  type ErrorEvent,
  mount,
  spreadsheetFailureOf,
  viewerPolicy,
  Workbook,
} from '@libraz/formulon-cell';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { workbookHandleOf } from '../../src/api/workbook.js';
import { spreadsheetInternals } from '../../src/mount/internals.js';
import { expectFailure, expectFormulonError, makeHost, thrownBy } from './helpers.js';

const disposers: Array<{ dispose(): void }> = [];

const createWorkbook = async (): Promise<Workbook> => {
  const wb = await Workbook.createDefault({ locale: 'en' });
  disposers.push(wb);
  return wb;
};

afterEach(() => {
  for (const d of disposers.splice(0).reverse()) d.dispose();
});

describe('error model: engine failures propagate untouched', () => {
  it('Workbook: an unknown sheet name', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.sheet('Nope'), StatusCode.NotFound);
  });

  it('Sheet: an invalid sheet name', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.sheet(0).rename('a/b'), StatusCode.InvalidSheetName);
  });

  it('Table: a duplicate name', async () => {
    const wb = await createWorkbook();
    const s = wb.sheet(0);
    s.addTable({ range: 'A1:B3', name: 'One' });
    const two = s.addTable({ range: 'D1:E3', name: 'Two' });
    expectFormulonError(() => two.rename('One'), StatusCode.AlreadyExists);
  });

  it('PivotCache: an unknown cache id', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.pivotCache(999), StatusCode.NotFound);
  });

  it('Pivot: an unknown pivot', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.sheet(0).pivot(0), StatusCode.IndexOutOfRange);
  });

  it('Drawing: an unknown object id', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.sheet(0).drawing(999), StatusCode.NotFound);
  });

  it('Chart: an unknown object id', async () => {
    const wb = await createWorkbook();
    expectFormulonError(() => wb.sheet(0).chart(999), StatusCode.NotFound);
  });

  it('Shape: an unknown patch key', async () => {
    const wb = await createWorkbook();
    const shape = wb
      .sheet(0)
      .addShape({ presetGeometry: 'rect', anchor: { widthEmu: 952500, heightEmu: 476250 } });
    expect(thrownBy(() => shape.update({ bogus: 1 } as never))).toBeInstanceOf(TypeError);
  });

  it('a formula that does not parse carries its parse position', async () => {
    const wb = await createWorkbook();
    const error = thrownBy(() => wb.sheet(0).setFormula('A1', '=SUM(')) as FormulonError;
    expect(error).toBeInstanceOf(FormulonError);
    expect(error.parseError).toBeDefined();
  });
});

describe('error model: argument shape', () => {
  it('throws RangeError for a non-integer, non-finite or negative coordinate', async () => {
    const wb = await createWorkbook();
    const s = wb.sheet(0);
    expect(thrownBy(() => s.setNumber(0.5, 0, 1))).toBeInstanceOf(RangeError);
    expect(thrownBy(() => s.setNumber(Number.NaN, 0, 1))).toBeInstanceOf(RangeError);
    expect(thrownBy(() => s.setNumber(2 ** 32, 0, 1))).toBeInstanceOf(RangeError);
  });

  it('throws TypeError for a boolean where a number is required', async () => {
    const wb = await createWorkbook();
    expect(thrownBy(() => wb.sheet(0).setNumber(true as never, 0, 1))).toBeInstanceOf(TypeError);
  });
});

describe('error model: formulon-cell preconditions', () => {
  it('a disposed workbook throws BindingInvalidHandle with the disposed failure', async () => {
    const wb = await Workbook.createDefault();
    wb.dispose();
    const error = expectFailure(() => wb.listSheets(), 'disposed');
    expect(error.code).toBe(StatusCode.BindingInvalidHandle);
  });

  it('opening a disabled dialog throws feature-disabled', async () => {
    const instance = await mount(makeHost(), { ui: { features: { pivotTable: false } } });
    disposers.push(instance);
    const error = expectFailure(() => instance.dialogs.open('pivotTable'), 'feature-disabled');
    expect(error.code).toBe(StatusCode.PreconditionFailed);
    expect(instance.dialogs.canOpen('pivotTable')).toBe(false);
  });

  it('a command the policy denies throws policy-denied', async () => {
    const instance = await mount(makeHost(), { policy: viewerPolicy() });
    disposers.push(instance);
    expectFailure(() => instance.commands.execute('insertRows'), 'policy-denied');
    expect(instance.commands.can('insertRows')).toBe(false);
  });

  it('a command on a protected sheet throws protected', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    await instance.workbook.sheet(0).protect();
    expectFailure(() => instance.commands.execute('insertRows'), 'protected');
  });

  it('spreadsheetFailureOf returns null for anything that is not a formulon-cell failure', () => {
    expect(spreadsheetFailureOf(new Error('x'))).toBeNull();
    expect(spreadsheetFailureOf(new FormulonError(StatusCode.NotFound, 'x'))).toBeNull();
    expect(spreadsheetFailureOf('protected')).toBeNull();
    expect(
      spreadsheetFailureOf(
        new FormulonError(StatusCode.PreconditionFailed, 'x', 'failure=protected sheet=0'),
      ),
    ).toBe('protected');
  });
});

describe('commands.can: intents', () => {
  it('decides an edit as applyChanges decides the same cells on a protected sheet', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    sheet.updateCellFormat('B1', { protection: { locked: false } });
    await sheet.protect();
    for (const at of ['A1', 'B1'] as const) {
      const allowed = instance.commands.can({ kind: 'edit', operation: 'valueEdit', at });
      const result = instance.applyChanges([{ at, input: '1' }], { history: 'record' });
      expect(result.status === 'applied', at).toBe(allowed);
    }
    expect(instance.commands.can({ kind: 'edit', operation: 'valueEdit', at: 'B1' })).toBe(true);
    expect(
      instance.commands.can({
        kind: 'edit',
        operation: 'valueEdit',
        sheet: 0,
        at: { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 1 },
      }),
    ).toBe(false);
    expect(
      instance.commands.can({ kind: 'edit', operation: 'valueEdit', at: { row: 0, col: 1 } }),
    ).toBe(true);
  });

  it('opens the hyperlink of the active cell through its command id', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    sheet.setHyperlink({ range: 'A1', target: null, location: `'${sheet.name}'!C5` });
    instance.selection.set('A1');
    expect(instance.commands.can('openHyperlink')).toBe(true);
    instance.commands.execute('openHyperlink');
    expect(instance.selection.get().active).toEqual({ row: 4, col: 2 });
  });

  it('removes a hyperlink by any cell of its range', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    sheet.setHyperlink({ range: 'A1:B2', target: null, location: `'${sheet.name}'!C5` });
    sheet.removeHyperlink('B2');
    expect(sheet.listHyperlinks()).toEqual([]);
    // The grid drops the link too: following it from A1 goes nowhere.
    instance.selection.set('A1');
    instance.commands.execute('openHyperlink');
    expect(instance.selection.get().active).toEqual({ row: 0, col: 0 });
  });

  it('answers select and copy from the policy', async () => {
    const instance = await mount(makeHost(), { policy: { ...viewerPolicy(), copy: false } });
    disposers.push(instance);
    expect(instance.commands.can({ kind: 'select' })).toBe(true);
    expect(instance.commands.can({ kind: 'copy' })).toBe(false);
    expect(instance.commands.can({ kind: 'edit', operation: 'valueEdit', at: 'A1' })).toBe(false);
  });
});

describe('instance.importCsv: the gated import', () => {
  it('imports into unlocked cells as one undo step and refuses locked ones whole', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    sheet.updateCellFormat('B1:B2', { protection: { locked: false } });
    await sheet.protect();

    const applied = instance.importCsv('1\n2', { at: 'B1' });
    expect(applied.status).toBe('applied');
    expect(sheet.getValue('B2')).toBe(2);
    instance.history.undo();
    expect(sheet.getTypedValue('B2').kind).toBe(ValueKind.Blank);

    const refused = instance.importCsv('1,2', { at: 'A1' });
    expect(refused.status).toBe('refused');
    expect(refused.rejections[0]?.code).toBe('protected');
    expect(sheet.getTypedValue('B1').kind).toBe(ValueKind.Blank);
  });

  it('reports more fields than the limit as a refusal', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const line = Array.from({ length: 400 }, () => '1').join(',');
    const text = Array.from({ length: 300 }, () => line).join('\n');
    const result = instance.importCsv(text, { at: 'A1' });
    expect(result.status).toBe('refused');
    expect(result.rejections[0]?.code).toBe('effectTooLarge');
  });
});

describe('error model: all-or-nothing batches', () => {
  it('applyChanges writes nothing when one change is refused and reports that one refusal', async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    sheet.updateCellFormat('B1', { protection: { locked: false } });
    await sheet.protect();
    const result = instance.applyChanges(
      [
        { at: 'B1', input: '2' },
        { at: 'A1', input: '1' },
      ],
      { history: 'record' },
    );
    expect(result.status).toBe('refused');
    expect(result.applied).toEqual([]);
    expect(result.rejections).toHaveLength(1);
    expect(sheet.getTypedValue('B1').kind).toBe(ValueKind.Blank);
  });

  it("gates applyChanges whatever its history mode: 'reset' on a locked cell writes nothing", async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    await sheet.protect();
    const result = instance.applyChanges([{ at: 'A1', input: '1' }], { history: 'reset' });
    expect(result.status).toBe('refused');
    expect(result.rejections).toHaveLength(1);
    expect(sheet.getTypedValue('A1').kind).toBe(ValueKind.Blank);
  });
});

describe('error model: a calculation that fails around an atomic edit', () => {
  /** A mount whose A1 and B1 iterate on each other through C1, with a progress callback that throws. */
  const mountFailingCalc = async () => {
    const instance = await mount(makeHost());
    disposers.push(instance);
    const sheet = instance.workbook.sheet(0);
    const handle = workbookHandleOf(instance.workbook);
    handle.setIterative(true, 100, 0.001);
    sheet.setNumber('C1', 1);
    sheet.setFormula('A1', '=B1+C1');
    sheet.setFormula('B1', '=A1/2');
    handle.setIterativeProgress(() => {
      throw new Error('progress failed');
    });
    const errors: ErrorEvent[] = [];
    instance.on('error', (event) => errors.push(event));
    const { store } = spreadsheetInternals(instance);
    const storeValue = (key: string) => store.getState().data.cells.get(key)?.value;
    return { instance, sheet, handle, errors, storeValue };
  };

  it('keeps an edit whose calculation failed, reports it once and undoes it in one step', async () => {
    const { instance, sheet, handle, errors, storeValue } = await mountFailingCalc();
    const result = instance.applyChanges([{ at: 'C1', input: '7' }], { history: 'record' });
    expect(result.status).toBe('applied');
    expect(sheet.getValue('C1')).toBe(7);
    expect(storeValue('0:0:2')).toEqual({ kind: 'number', value: 7 });
    await Promise.resolve();
    expect(errors).toHaveLength(1);
    expect(errors[0]?.source).toBe('engine');
    expect(errors[0]?.error).toHaveProperty('message', 'progress failed');

    instance.history.undo();
    expect(sheet.getValue('C1')).toBe(1);
    handle.setIterativeProgress(null);
    sheet.setNumber('D1', 3);
    expect(sheet.getValue('D1')).toBe(3);
  });

  it('rolls back an earlier cell when a later write is refused, and reports a failed repair pass', async () => {
    const { instance, sheet, handle, errors } = await mountFailingCalc();
    const raw = (handle as unknown as { wb: { sheet(i: number): object } }).wb;
    const proto = Object.getPrototypeOf(raw.sheet(0)) as {
      setNumber(row: number, col: number, value: number): void;
    };
    const real = proto.setNumber;
    const spy = vi.spyOn(proto, 'setNumber').mockImplementation(function (
      this: unknown,
      row: number,
      col: number,
      value: number,
    ) {
      if (row === 0 && col === 4) throw new Error('write refused');
      return real.call(this, row, col, value);
    });
    let result: ReturnType<typeof instance.applyChanges>;
    try {
      result = instance.applyChanges(
        [
          { at: 'C1', input: '7' },
          { at: 'E1', input: '9' },
        ],
        { history: 'record' },
      );
    } finally {
      spy.mockRestore();
    }
    expect(result.status).toBe('refused');
    expect(sheet.getValue('C1')).toBe(1);
    expect(sheet.getTypedValue('E1').kind).toBe(ValueKind.Blank);
    await Promise.resolve();
    expect(errors.map((event) => event.source)).toEqual(['engine']);

    handle.setIterativeProgress(null);
    sheet.setNumber('D1', 3);
    expect(sheet.getValue('D1')).toBe(3);
  });
});
