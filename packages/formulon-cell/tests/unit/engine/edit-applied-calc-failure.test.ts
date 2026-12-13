// An engine edit whose following calculation fails keeps the edit (`edit=applied` in the error
// context). The host must treat it as a failed calculation, never as a refused write.
import { FormulonError, StatusCode } from '@libraz/formulon';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  attemptWrite,
  attemptWriteStatus,
  isEditApplied,
  orFallback,
} from '../../../src/engine/result.js';
import { WorkbookHandle } from '../../../src/engine/workbook-handle.js';
import { type MountedStubSheet, mountStubSheet } from '../../test-utils/index.js';

const calcFailed = (): FormulonError =>
  new FormulonError(StatusCode.OutOfMemory, 'calculation failed', 'edit=applied');
const refused = (): FormulonError =>
  new FormulonError(StatusCode.InvalidArgument, 'refused', 'row=1');

describe('edit=applied classification', () => {
  it('recognises the applied marker among other context pairs only', () => {
    expect(isEditApplied(calcFailed())).toBe(true);
    expect(
      isEditApplied(new FormulonError(StatusCode.OutOfMemory, 'x', 'sheet_index=0 edit=applied')),
    ).toBe(true);
    expect(isEditApplied(refused())).toBe(false);
    expect(isEditApplied(new FormulonError(StatusCode.OutOfMemory, 'x', 'edit=appliedX'))).toBe(
      false,
    );
    expect(isEditApplied(new Error('edit=applied'))).toBe(false);
  });

  it('propagates a calculation failure after an applied edit instead of reporting a refusal', () => {
    expect(() =>
      attemptWrite(() => {
        throw calcFailed();
      }),
    ).toThrow('calculation failed');
    expect(() =>
      attemptWriteStatus(() => {
        throw calcFailed();
      }),
    ).toThrow('calculation failed');
    expect(() =>
      orFallback(null, () => {
        throw calcFailed();
      }),
    ).toThrow('calculation failed');
  });

  it('keeps reporting a real refusal as one', () => {
    expect(
      attemptWrite(() => {
        throw refused();
      }),
    ).toBe(false);
    expect(
      attemptWriteStatus(() => {
        throw refused();
      }),
    ).toEqual({ ok: false, status: StatusCode.InvalidArgument });
    expect(
      orFallback('fallback', () => {
        throw refused();
      }),
    ).toBe('fallback');
  });
});

describe('a cell write whose calculation fails after the engine kept it', () => {
  let sheet: MountedStubSheet | null = null;

  afterEach(() => {
    vi.restoreAllMocks();
    sheet?.dispose();
    sheet = null;
  });

  it('reaches the store once, stays undoable and rethrows the calculation error', async () => {
    const workbook = await WorkbookHandle.createDefault({});
    expect(workbook.isStub, 'this test needs the real engine').toBe(false);
    const A1 = { sheet: 0, row: 0, col: 0 };
    workbook.setNumber(A1, 1);
    sheet = await mountStubSheet({ workbook });
    sheet.instance.history.clear();

    const engineSheet = workbook.engineWorkbook().sheet(0);
    const proto = Object.getPrototypeOf(engineSheet) as {
      setNumber: (row: number, col: number, value: number) => void;
    };
    const original = proto.setNumber;
    let failNext = true;
    vi.spyOn(proto, 'setNumber').mockImplementation(function (
      this: unknown,
      row: number,
      col: number,
      value: number,
    ) {
      original.call(this, row, col, value);
      if (failNext) {
        failNext = false;
        throw calcFailed();
      }
    });
    const changes: unknown[] = [];
    sheet.instance.on('cellChange', (event) => changes.push(event.value));

    expect(() => workbook.setNumber(A1, 2)).toThrow('calculation failed');

    expect(workbook.getValue(A1)).toEqual({ kind: 'number', value: 2 });
    expect(sheet.instance.store.getState().data.cells.get('0:0:0')?.value).toEqual({
      kind: 'number',
      value: 2,
    });
    expect(changes).toEqual([{ kind: 'number', value: 2 }]);

    expect(sheet.instance.history.canUndo()).toBe(true);
    sheet.instance.history.undo();
    expect(workbook.getValue(A1)).toEqual({ kind: 'number', value: 1 });
    expect(sheet.instance.store.getState().data.cells.get('0:0:0')?.value).toEqual({
      kind: 'number',
      value: 1,
    });
  });

  it('leaves a refused write unjournaled and unannounced', async () => {
    const workbook = await WorkbookHandle.createDefault({});
    const A1 = { sheet: 0, row: 0, col: 0 };
    sheet = await mountStubSheet({ workbook });
    sheet.instance.history.clear();
    const proto = Object.getPrototypeOf(workbook.engineWorkbook().sheet(0)) as {
      setNumber: (row: number, col: number, value: number) => void;
    };
    vi.spyOn(proto, 'setNumber').mockImplementation(() => {
      throw refused();
    });
    const changes: unknown[] = [];
    sheet.instance.on('cellChange', (event) => changes.push(event.value));

    expect(() => workbook.setNumber(A1, 2)).toThrow('refused');

    expect(changes).toEqual([]);
    expect(sheet.instance.history.canUndo()).toBe(false);
  });
});
