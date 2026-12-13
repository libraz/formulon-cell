// Recalc policy against the real WASM engine — the stub exposes neither
// `partialRecalc` nor `calcMode`, so these rules can only be pinned here.
import { describe, expect, it } from 'vitest';
import type { Addr } from '../../../src/engine/types.js';
import { type ChangeEvent, WorkbookHandle } from '../../../src/engine/workbook-handle.js';

const A1: Addr = { sheet: 0, row: 0, col: 0 };
const NEAR: Addr = { sheet: 0, row: 1, col: 1 };
/** Far below anything a viewport would cover. */
const FAR: Addr = { sheet: 0, row: 500, col: 0 };

const newWb = async (): Promise<WorkbookHandle> => {
  const wb = await WorkbookHandle.createDefault({});
  expect(wb.isStub, 'these tests need the real engine').toBe(false);
  return wb;
};

const numberAt = (wb: WorkbookHandle, a: Addr): number | null => {
  const v = wb.getValue(a);
  return v.kind === 'number' ? v.value : null;
};

describe('recalc coverage', () => {
  it('recomputes dependents no matter how far they sit from the edit', async () => {
    const wb = await newWb();
    wb.setNumber(A1, 20);
    wb.setFormula(NEAR, '=A1*2');
    wb.setFormula(FAR, '=A1*3');
    expect(numberAt(wb, NEAR)).toBe(40);
    expect(numberAt(wb, FAR)).toBe(60);

    wb.setNumber(A1, 25);

    expect(numberAt(wb, NEAR)).toBe(50);
    // Regression: a viewport-scoped pass used to leave this one at 60.
    expect(numberAt(wb, FAR)).toBe(75);
    wb.dispose();
  });

  it('keeps partialRecalc available as an explicit, viewport-scoped call', async () => {
    const wb = await newWb();
    expect(wb.capabilities.partialRecalc).toBe(true);
    wb.setNumber(A1, 2);
    wb.setFormula(FAR, '=A1*3');
    expect(wb.partialRecalc(0, 0, 0, 20, 20)).not.toBeNull();
    expect(numberAt(wb, FAR)).toBe(6);
    wb.dispose();
  });
});

describe('manual calc mode', () => {
  it('holds edits until an explicit recalc', async () => {
    const wb = await newWb();
    expect(wb.capabilities.calcMode).toBe(true);
    wb.setNumber(A1, 20);
    wb.setFormula(NEAR, '=A1*2');
    expect(numberAt(wb, NEAR)).toBe(40);

    expect(wb.setCalcMode(1)).toBe(true);
    wb.setNumber(A1, 25);
    expect(numberAt(wb, NEAR)).toBe(40);

    // Calculate Now works from any mode.
    wb.recalc();
    expect(numberAt(wb, NEAR)).toBe(50);
    wb.dispose();
  });

  it('skips recalcAuto but not recalc', async () => {
    const wb = await newWb();
    wb.setNumber(A1, 1);
    wb.setFormula(NEAR, '=A1*2');
    wb.setCalcMode(1);

    wb.setNumber(A1, 4);
    wb.recalcAuto();
    expect(numberAt(wb, NEAR)).toBe(2);

    wb.recalc();
    expect(numberAt(wb, NEAR)).toBe(8);
    wb.dispose();
  });

  it('settles the sheet when the mode goes back to automatic', async () => {
    const wb = await newWb();
    wb.setNumber(A1, 3);
    wb.setFormula(NEAR, '=A1*2');
    wb.setCalcMode(1);
    wb.setNumber(A1, 7);
    expect(numberAt(wb, NEAR)).toBe(6);

    wb.setCalcMode(0);

    expect(numberAt(wb, NEAR)).toBe(14);
    wb.dispose();
  });

  it('resumes automatic recalc for later edits', async () => {
    const wb = await newWb();
    wb.setNumber(A1, 1);
    wb.setFormula(NEAR, '=A1*2');
    wb.setCalcMode(1);
    wb.setCalcMode(0);

    wb.setNumber(A1, 5);

    expect(numberAt(wb, NEAR)).toBe(10);
    wb.dispose();
  });
});

describe('recalc change event', () => {
  const recalcEvents = (wb: WorkbookHandle): { seen: ReadonlySet<string>[] } => {
    const seen: ReadonlySet<string>[] = [];
    wb.subscribe((e: ChangeEvent) => {
      if (e.kind === 'recalc') seen.push(e.dirty);
    });
    return { seen };
  };

  it('reports the cells written since the previous pass', async () => {
    const wb = await newWb();
    wb.setFormula(NEAR, '=A1*2');
    const { seen } = recalcEvents(wb);

    wb.setNumber(A1, 5);

    expect(seen).toHaveLength(1);
    expect([...(seen[0] as ReadonlySet<string>)]).toEqual(['0:0:0']);
    wb.dispose();
  });

  it('fires once for a batched write, listing every cell in it', async () => {
    const wb = await newWb();
    const { seen } = recalcEvents(wb);

    wb.withBatchedRecalc(() => {
      wb.setNumber(A1, 1);
      wb.setNumber(FAR, 2);
    });

    expect(seen).toHaveLength(1);
    expect([...(seen[0] as ReadonlySet<string>)].sort()).toEqual(['0:0:0', '0:500:0']);
    wb.dispose();
  });

  it('carries the held-back edits over to the pass that finally runs', async () => {
    const wb = await newWb();
    wb.setCalcMode(1);
    const { seen } = recalcEvents(wb);

    wb.setNumber(A1, 1);
    expect(seen).toHaveLength(0);

    wb.recalc();

    expect(seen).toHaveLength(1);
    expect([...(seen[0] as ReadonlySet<string>)]).toEqual(['0:0:0']);
    wb.dispose();
  });
});

describe('manual calc mode display text', () => {
  it('draws the held value, not one computed past the last recalc', async () => {
    const wb = await newWb();
    const C2: Addr = { sheet: 0, row: 1, col: 2 };
    const D2: Addr = { sheet: 0, row: 1, col: 3 };
    wb.setNumber({ sheet: 0, row: 1, col: 0 }, 600);
    wb.setNumber({ sheet: 0, row: 1, col: 1 }, 3);
    wb.setFormula(C2, '=A2*B2');
    wb.setFormula(D2, '=C2*1.1');
    wb.setCalcMode(1);

    wb.setNumber({ sheet: 0, row: 1, col: 1 }, 5);

    expect(numberAt(wb, C2)).toBe(1800);
    expect(wb.getDisplayText(0, 1, 2)).toBe('1800');
    expect(wb.getDisplayText(0, 1, 3)).toBe('1980');
    expect(numberAt(wb, C2)).toBe(1800);

    wb.recalc();
    expect(wb.getDisplayText(0, 1, 2)).toBe('3000');
    wb.dispose();
  });
});

describe('calculations per action in a workbook with an iterating circular reference', () => {
  const B1: Addr = { sheet: 0, row: 0, col: 1 };
  const C: (row: number) => Addr = (row) => ({ sheet: 0, row, col: 2 });

  /** A1 = B1 + 1 and B1 = A1 at one iteration per calculation: A1 counts the calculations. */
  const cyclicWb = async (): Promise<WorkbookHandle> => {
    const wb = await newWb();
    expect(wb.setIterative(true, 1, 0.001)).toBe(true);
    wb.setFormula(A1, '=B1+1');
    wb.setFormula(B1, '=A1');
    return wb;
  };
  const count = (wb: WorkbookHandle): number => numberAt(wb, A1) ?? Number.NaN;

  it('calculates once per cell edit', async () => {
    const wb = await cyclicWb();
    const before = count(wb);
    wb.setNumber(C(0), 1);
    expect(count(wb)).toBe(before + 1);
    wb.setText(C(1), 'x');
    expect(count(wb)).toBe(before + 2);
    wb.dispose();
  });

  it('calculates once for a batch of writes, counted at the outermost scope', async () => {
    const wb = await cyclicWb();
    const before = count(wb);
    wb.withBatchedRecalc(() => {
      wb.setNumber(C(0), 1);
      wb.withBatchedRecalc(() => {
        wb.setNumber(C(1), 2);
        wb.setNumber(C(2), 3);
      });
    });
    expect(count(wb)).toBe(before + 1);
    expect(numberAt(wb, C(2))).toBe(3);
    wb.dispose();
  });

  it('leaves the cycle, the mode and the dirty state alone for a batch that writes nothing', async () => {
    const wb = await cyclicWb();
    const before = count(wb);
    wb.withBatchedRecalc(() => {
      wb.getValue(C(0));
    });
    wb.withBatchedRecalc(() => undefined);
    expect(wb.calcMode()).toBe(0);
    expect(wb.engineWorkbook().hasDirtyCells()).toBe(false);
    expect(count(wb)).toBe(before);
    wb.dispose();
  });

  it('calculates once for an atomic patch and not at all for one that changes nothing', async () => {
    const wb = await cyclicWb();
    const before = count(wb);
    const patch = [0, 1, 2].map((row) => ({
      addr: C(row),
      value: { kind: 'number' as const, value: row },
      formula: null,
    }));
    wb.applyCellPatchAtomic(patch);
    expect(count(wb)).toBe(before + 1);
    wb.applyCellPatchAtomic(patch);
    expect(count(wb)).toBe(before + 1);
    wb.dispose();
  });

  it('advances once per Calculate Now and once when leaving Manual', async () => {
    const wb = await cyclicWb();
    const before = count(wb);
    wb.recalc();
    expect(count(wb)).toBe(before + 1);
    expect(wb.setCalcMode(1)).toBe(true);
    wb.setNumber(C(0), 1);
    wb.setNumber(C(1), 2);
    expect(wb.setCalcMode(0)).toBe(true);
    expect(count(wb)).toBe(before + 2);
    wb.dispose();
  });

  it.each([0, 2] as const)(
    'reports and restores the workbook mode %i around a batch that throws midway',
    async (mode) => {
      const wb = await cyclicWb();
      expect(wb.setCalcMode(mode)).toBe(true);
      const before = count(wb);
      let seen: number | null = null;
      expect(() =>
        wb.withBatchedRecalc(() => {
          wb.setNumber(C(0), 1);
          seen = wb.calcMode();
          throw new Error('stop');
        }),
      ).toThrow('stop');
      expect(seen).toBe(mode);
      expect(wb.engineWorkbook().getCalcMode()).toBe(mode);
      expect(count(wb)).toBe(before + 1);
      wb.dispose();
    },
  );

  it('applies a mode set inside a batch when the batch exits', async () => {
    const wb = await cyclicWb();
    wb.withBatchedRecalc(() => {
      wb.setNumber(C(0), 1);
      expect(wb.setCalcMode(2)).toBe(true);
      expect(wb.calcMode()).toBe(2);
    });
    expect(wb.engineWorkbook().getCalcMode()).toBe(2);
    wb.withBatchedRecalc(() => {
      wb.setNumber(C(0), 2);
      expect(wb.setCalcMode(1)).toBe(true);
    });
    expect(wb.engineWorkbook().getCalcMode()).toBe(1);
    wb.dispose();
  });
});

describe('calculations per action without a circular reference', () => {
  it('still refreshes volatile formulas on every edit', async () => {
    const wb = await newWb();
    wb.setFormula(A1, '=RAND()');
    const seen = new Set<number | null>([numberAt(wb, A1)]);
    for (let row = 1; row <= 3; row += 1) {
      wb.setNumber({ sheet: 0, row, col: 3 }, row);
      seen.add(numberAt(wb, A1));
    }
    expect(seen.size).toBe(4);
    wb.dispose();
  });
});

describe('value events of writes inside a batch', () => {
  const valueEvents = (wb: WorkbookHandle): { addr: string; next: unknown }[] => {
    const seen: { addr: string; next: unknown }[] = [];
    wb.subscribe((e: ChangeEvent) => {
      if (e.kind === 'value') seen.push({ addr: `${e.addr.row}:${e.addr.col}`, next: e.next });
    });
    return seen;
  };

  it('announces a formula written in a batch once, with its calculated value', async () => {
    const wb = await newWb();
    wb.setNumber(A1, 4);
    const seen = valueEvents(wb);
    wb.withBatchedRecalc(() => {
      wb.setFormula(NEAR, '=A1*2');
      expect(seen).toEqual([]);
    });
    expect(seen).toEqual([{ addr: '1:1', next: { kind: 'number', value: 8 } }]);
    wb.dispose();
  });

  it('announces one event per write, in write order', async () => {
    const wb = await newWb();
    const seen = valueEvents(wb);
    wb.withBatchedRecalc(() => {
      wb.setNumber(A1, 1);
      wb.setFormula(NEAR, '=A1+1');
      wb.setNumber(A1, 5);
    });
    expect(seen).toEqual([
      { addr: '0:0', next: { kind: 'number', value: 5 } },
      { addr: '1:1', next: { kind: 'number', value: 6 } },
      { addr: '0:0', next: { kind: 'number', value: 5 } },
    ]);
    wb.dispose();
  });

  it('announces the once-advanced value of an iterating cycle', async () => {
    const wb = await newWb();
    const B1: Addr = { sheet: 0, row: 0, col: 1 };
    expect(wb.setIterative(true, 1, 0.001)).toBe(true);
    wb.setFormula(B1, '=A1');
    const seen = valueEvents(wb);
    wb.withBatchedRecalc(() => {
      wb.setFormula(A1, '=B1+1');
      wb.setNumber({ sheet: 0, row: 3, col: 3 }, 1);
    });
    const announced = seen.find((e) => e.addr === '0:0')?.next;
    expect(announced).toEqual(wb.getValue(A1));
    expect(seen).toHaveLength(2);
    wb.dispose();
  });
});

describe('a circular reference with iterative calculation off', () => {
  it('keeps the previous values of the cycle and its readers instead of an error', async () => {
    const wb = await newWb();
    const B1: Addr = { sheet: 0, row: 0, col: 1 };
    const D1: Addr = { sheet: 0, row: 0, col: 3 };
    wb.setNumber(A1, 7);
    wb.setFormula(B1, '=A1');
    wb.setFormula(D1, '=B1*2');
    wb.setFormula(A1, '=B1+1');
    // A1's new formula has no previous value, so it reads 0; B1 and its reader keep theirs.
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 0 });
    expect(wb.getValue(B1)).toEqual({ kind: 'number', value: 7 });
    expect(wb.getValue(D1)).toEqual({ kind: 'number', value: 14 });
    wb.dispose();
  });
});
