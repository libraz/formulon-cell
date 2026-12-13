import { FormulonError, StatusCode } from '@libraz/formulon';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { History } from '../../../src/commands/history.js';
import { InteractionController } from '../../../src/commands/interaction-controller.js';
import type { OperationIntent } from '../../../src/commands/interaction-policy.js';
import {
  fixedFormPolicy,
  type InteractionPolicy,
  viewerPolicy,
} from '../../../src/commands/interaction-policy.js';
import {
  localizedDecisionReason,
  type RefusalLike,
} from '../../../src/commands/permission-reasons.js';
import { setProtectedSheet } from '../../../src/commands/protection.js';
import { addrKey, MAX_COL, MAX_ROW } from '../../../src/engine/address.js';
import { type Addr, type CellValue, type Range, ValueKind } from '../../../src/engine/types.js';
import { WorkbookHandle } from '../../../src/engine/workbook-handle.js';
import { dictionaries } from '../../../src/i18n/strings.js';
import { createSpreadsheetStore, mutators } from '../../../src/store/store.js';

const A1 = { sheet: 0, row: 0, col: 0 } as const;
/** The batch-result entry of an address. */
const cell = (addr: { sheet: number; row: number; col: number }) => ({
  sheet: addr.sheet,
  at: { row: addr.row, col: addr.col },
});
const B1 = { sheet: 0, row: 0, col: 1 } as const;
const D4 = { sheet: 0, row: 3, col: 3 } as const;
const SUBTOTAL_BAND = { sheet: 0, r0: 1, c0: 0, r1: MAX_ROW, c1: MAX_COL } as const;

const subtotalStructuralIntent = (
  operation: 'insertRows' | 'deleteRows',
  origin: OperationIntent['origin'],
  range: Range = SUBTOTAL_BAND,
  commandId = 'mac.data.subtotal',
  effects: OperationIntent['effects'] = [{ kind: 'range', range }],
): OperationIntent => ({
  operation,
  origin,
  commandId,
  effects,
});

describe('InteractionController', () => {
  let workbook: WorkbookHandle | undefined;
  let controller: InteractionController | undefined;

  afterEach(() => {
    controller?.dispose();
    workbook?.dispose();
    controller = undefined;
    workbook = undefined;
  });

  async function createController(
    options: { onChanged?: (result: unknown) => void; getBounds?: () => Range } = {},
  ) {
    const store = createSpreadsheetStore();
    const currentWorkbook = await WorkbookHandle.createDefault({ preferStub: true });
    workbook = currentWorkbook;
    const history = new History();
    controller = new InteractionController({
      store,
      getWb: () => currentWorkbook,
      history,
      onChanged: options.onChanged,
      getBounds: options.getBounds,
    });
    return { store, history, controller, workbook };
  }

  const edit = (addr: { sheet: number; row: number; col: number }, input: string) => ({
    type: 'cellBatch' as const,
    operation: 'valueEdit' as const,
    origin: 'editor' as const,
    changes: [{ addr, input }],
  });

  it('refuses user mutation and a host batch alike in a viewer, whatever the history mode', async () => {
    const { controller: service, workbook: wb, history } = await createController();
    service.setPolicy(viewerPolicy());

    const rejected = service.execute(edit(A1, '42'));
    expect(rejected.status).toBe('refused');
    expect(rejected.rejections[0]?.code).toBe('readOnly');
    expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
    expect(history.canUndo()).toBe(false);

    const host = service.applyChanges([{ addr: A1, input: '42' }]);
    expect(host.status).toBe('refused');
    expect(host.rejections[0]?.code).toBe('readOnly');
    expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
  });

  it("gives the controller's own refusals a built-in reason key that localizes", async () => {
    const { controller: service } = await createController();
    const refusals = [
      service.execute({
        type: 'cellBatch',
        operation: 'valueEdit',
        origin: 'editor',
        changes: [{ addr: A1, value: { kind: 'number', value: Number.NaN }, formula: null }],
      }),
      service.execute({ ...edit(A1, '1'), operation: 'bogus' as 'valueEdit' }),
      service.execute(edit({ sheet: 0, row: -1, col: 0 }, '1')),
      service.execute(edit({ sheet: 0, row: 1.5, col: 0 }, '1')),
    ];
    for (const result of refusals) {
      const [rejection] = result.rejections;
      expect(result.status).toBe('refused');
      expect(rejection?.reasonKey).toBeDefined();
      expect(localizedDecisionReason(rejection as RefusalLike, dictionaries.ja)).not.toBe(
        rejection?.reason,
      );
    }
    service.dispose();
    const disposed = service.execute(edit(A1, '1')).rejections[0];
    expect(disposed?.reasonKey).toBe('controllerDisposed');
  });

  it('keeps automatic hyperlink authorization to one non-formula cell and both write permissions', async () => {
    const { store, controller: service } = await createController();
    const autoIntent = (
      operation: 'format' | 'hyperlink',
      options: {
        origin?: OperationIntent['origin'];
        cells?: readonly Addr[];
        includesFormula?: boolean;
        commandId?: string;
      } = {},
    ): OperationIntent => ({
      operation,
      origin: options.origin ?? 'editor',
      commandId: options.commandId ?? 'editor.autoHyperlink',
      effects: [
        {
          kind: 'cells',
          cells: options.cells ?? [A1],
          ...(options.includesFormula === undefined
            ? {}
            : { includesFormula: options.includesFormula }),
        },
      ],
    });

    service.setPolicy({ operations: { valueEdit: true, format: true, hyperlink: true } });
    expect(service.canExecute(autoIntent('format')).allowed).toBe(true);
    expect(service.canExecute(autoIntent('hyperlink')).allowed).toBe(true);
    service.setPolicy({ operations: { valueEdit: true, format: true, hyperlink: false } });
    expect(service.canExecute(autoIntent('hyperlink')).allowed).toBe(false);
    service.setPolicy({ operations: { valueEdit: true, format: false, hyperlink: true } });
    expect(service.canExecute(autoIntent('format')).allowed).toBe(false);

    service.setPolicy(undefined);
    expect(service.canExecute(autoIntent('hyperlink', { cells: [A1, B1] })).allowed).toBe(false);
    expect(service.canExecute(autoIntent('hyperlink', { includesFormula: true })).allowed).toBe(
      false,
    );
    expect(service.canExecute(autoIntent('hyperlink', { origin: 'ribbon' })).allowed).toBe(false);

    mutators.setCellFormat(store, A1, { locked: false });
    for (const permissions of [
      { formatCells: true, insertHyperlinks: true },
      { formatCells: false, insertHyperlinks: true },
      { formatCells: true, insertHyperlinks: false },
    ]) {
      setProtectedSheet(store, 0, true, { permissions });
      const decision = service.canExecute(autoIntent('hyperlink'));
      expect(decision.allowed).toBe(permissions.formatCells && permissions.insertHyperlinks);
      if (!permissions.formatCells || !permissions.insertHyperlinks)
        expect(decision).toMatchObject({ allowed: false, code: 'protected' });
    }
  });

  it('uses the live workbook profile when preparing cell batch input', async () => {
    const store = createSpreadsheetStore();
    const wb = await WorkbookHandle.createDefault();
    const history = new History();
    const service = new InteractionController({ store, getWb: () => wb, history });
    try {
      expect(wb.setSpreadsheetProfileId('windows-de_DE')).toBe(true);

      const result = service.execute(edit(A1, '1,25'));

      expect(result.status).toBe('applied');
      expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 1.25 });
    } finally {
      service.dispose();
      wb.dispose();
    }
  });

  it.each([false, true])('applies the active formula input style (%s)', async (r1c1) => {
    const { store, controller: service, workbook: wb } = await createController();
    mutators.setR1C1(store, r1c1);

    const result = service.execute({
      type: 'cellBatch',
      operation: 'formulaEdit',
      origin: 'editor',
      changes: [{ addr: D4, input: '=RC5' }],
    });

    expect(result.status).toBe('applied');
    expect(wb.cellFormula(D4)).toBe(r1c1 ? '=$E4' : '=RC5');
  });

  it.each([false, true])(
    'preserves trusted formula patches in either UI style (%s)',
    async (r1c1) => {
      const { store, controller: service, workbook: wb } = await createController();
      mutators.setR1C1(store, r1c1);

      const result = service.execute({
        type: 'cellBatch',
        operation: 'formulaEdit',
        origin: 'instanceApi',
        changes: [{ addr: D4, value: { kind: 'blank' }, formula: '=RC5' }],
      });

      expect(result.status).toBe('applied');
      expect(wb.cellFormula(D4)).toBe('=RC5');
    },
  );

  it.each([
    ['windows-de_DE', '=SUMME(1,5;2)'],
    ['windows-fr_FR', '=SOMME(1,5;2)'],
  ] as const)(
    'canonicalizes raw localized input while preserving typed canonical formulas (%s)',
    async (profile, raw) => {
      const store = createSpreadsheetStore();
      const wb = await WorkbookHandle.createDefault();
      const history = new History();
      const service = new InteractionController({ store, getWb: () => wb, history });
      try {
        expect(wb.isStub).toBe(false);
        expect(wb.capabilities.formulaLocale).toBe(true);
        expect(wb.capabilities.localeFacts).toBe(true);
        expect(wb.setSpreadsheetProfileId(profile)).toBe(true);

        const result = service.execute({
          type: 'cellBatch',
          operation: 'valueEdit',
          origin: 'editor',
          changes: [
            { addr: A1, input: raw },
            { addr: B1, value: { kind: 'number', value: 3.5 }, formula: '=SUM(1.5,2)' },
          ],
        });

        expect(result.status).toBe('applied');
        expect(result.applied).toEqual([A1, B1].map(cell));
        expect(wb.cellFormula(A1)).toBe('=SUM(1.5,2)');
        expect(wb.cellFormula(B1)).toBe('=SUM(1.5,2)');
        expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 3.5 });
        expect(wb.getValue(B1)).toEqual({ kind: 'number', value: 3.5 });
      } finally {
        service.dispose();
        wb.dispose();
      }
    },
  );

  it('supports reject and explicit skip modes for mixed fixed-form paste', async () => {
    const { controller: service, workbook: wb } = await createController();
    service.setPolicy(fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }] }));

    const command = {
      type: 'cellBatch' as const,
      operation: 'paste' as const,
      origin: 'clipboard' as const,
      changes: [
        { addr: A1, input: 'left' },
        { addr: B1, input: 'right' },
      ],
    };
    const rejected = service.execute(command);
    expect(rejected.status).toBe('refused');
    expect(rejected.applied).toEqual([]);
    expect(rejected.rejections).toEqual([
      expect.objectContaining({ sheet: B1.sheet, at: { row: B1.row, col: B1.col } }),
    ]);
    expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
    expect(wb.getValue(B1)).toEqual({ kind: 'blank' });
  });

  it('requires formula permission and reauthorizes undo after policy changes', async () => {
    const { controller: service, workbook: wb, history } = await createController();
    service.setPolicy(fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }] }));

    const formula = service.execute({
      type: 'cellBatch',
      operation: 'valueEdit',
      origin: 'editor',
      changes: [{ addr: A1, input: '=1+1' }],
    });
    expect(formula.status).toBe('refused');
    expect(wb.cellFormula(A1)).toBeNull();

    const applied = service.execute(edit(A1, '7'));
    expect(applied.status).toBe('applied');
    expect(history.canUndo()).toBe(true);
    service.setPolicy(viewerPolicy());
    expect(history.undo()).toBe(false);
    expect(history.canUndo()).toBe(true);
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 7 });
  });

  it('denies a composite replay atomically when any authorization intent fails', async () => {
    const { controller: service, history } = await createController();
    const callbackLog: string[] = [];
    const valueIntent: OperationIntent = {
      operation: 'valueEdit',
      origin: 'redo',
      commandId: 'composite-value',
      effects: [{ kind: 'workbook' }],
    };
    const formatIntent: OperationIntent = {
      operation: 'format',
      origin: 'undo',
      commandId: 'composite-format',
      effects: [{ kind: 'workbook' }],
    };
    history.begin({
      replayAuthorization: {
        undo: [valueIntent, formatIntent],
        redo: [valueIntent, formatIntent],
      },
    });
    history.push({
      undo: () => callbackLog.push('first-undo'),
      redo: () => callbackLog.push('first-redo'),
    });
    history.push({
      undo: () => callbackLog.push('second-undo'),
      redo: () => callbackLog.push('second-redo'),
    });
    history.end();

    service.setPolicy({ operations: { valueEdit: true, format: false } });

    expect(history.undo()).toBe(false);
    expect(callbackLog).toEqual([]);
    expect(history.canUndo()).toBe(true);
    expect(history.canRedo()).toBe(false);

    service.setPolicy({ operations: { valueEdit: true, format: true } });
    expect(history.undo()).toBe(true);
    expect(callbackLog).toEqual(['second-undo', 'first-undo']);
  });

  it('decides Subtotal row shifts like any row insert or delete over the shifted band', async () => {
    const { controller: service, store } = await createController();
    const seen: string[] = [];
    service.setPolicy({
      defaultOperation: 'deny',
      operations: { insertRows: true, deleteRows: true },
      restrict: ({ intent, addr }) => {
        expect(addr).toBeUndefined();
        seen.push(`${intent.operation}:${intent.origin}`);
        return true;
      },
    });

    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toEqual({
      allowed: true,
    });
    expect(service.canExecute(subtotalStructuralIntent('deleteRows', 'undo'))).toEqual({
      allowed: true,
    });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'redo'))).toEqual({
      allowed: true,
    });
    expect(seen).toEqual(['insertRows:ribbon', 'deleteRows:undo', 'insertRows:redo']);

    // The command id and origin carry no extra rule: the same band decides the same way.
    expect(
      service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon', SUBTOTAL_BAND, 'other')),
    ).toEqual({ allowed: true });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'keyboard'))).toEqual({
      allowed: true,
    });

    service.setPolicy({ defaultOperation: 'allow' });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toEqual({
      allowed: true,
    });

    service.setPolicy({ defaultOperation: 'allow', operations: { insertRows: false } });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toMatchObject({
      allowed: false,
      code: 'operationDenied',
    });

    service.setPolicy({ readOnly: true, operations: { insertRows: true } });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toMatchObject({
      allowed: false,
      code: 'readOnly',
    });

    service.setPolicy({
      operations: { insertRows: true },
      editable: { ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 9, c1: 3 }] },
    });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toMatchObject({
      allowed: false,
      code: 'cellIneligible',
    });
    service.setPolicy({
      operations: { insertRows: true },
      editable: { predicate: () => true },
    });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toMatchObject({
      allowed: false,
      code: 'cellIneligible',
    });
    service.setPolicy({
      operations: { insertRows: true },
      editable: { ranges: [{ sheet: 0, r0: 0, c0: 0, r1: MAX_ROW, c1: MAX_COL }] },
    });
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toEqual({
      allowed: true,
    });

    service.setPolicy({ operations: { insertRows: true }, restrict: () => true });
    setProtectedSheet(store, 0, true);
    expect(service.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toMatchObject({
      allowed: false,
      code: 'protected',
    });
    setProtectedSheet(store, 0, false);
  });

  it('bounds a shifted band by the configured bounds and the workbook', async () => {
    const partial = await createController({
      getBounds: () => ({ sheet: 0, r0: 0, c0: 0, r1: 9, c1: 2 }),
    });
    partial.controller.setPolicy({ operations: { insertRows: true } });
    expect(
      partial.controller.canExecute(subtotalStructuralIntent('insertRows', 'ribbon')),
    ).toMatchObject({ allowed: false, code: 'outOfBounds' });
    partial.controller.dispose();
    partial.workbook.dispose();
    controller = undefined;
    workbook = undefined;

    const full = await createController({
      getBounds: () => ({ sheet: 0, r0: 0, c0: 0, r1: MAX_ROW, c1: MAX_COL }),
    });
    full.controller.setPolicy({ operations: { insertRows: true } });
    expect(full.controller.canExecute(subtotalStructuralIntent('insertRows', 'ribbon'))).toEqual({
      allowed: true,
    });
    expect(
      full.controller.canExecute(
        subtotalStructuralIntent('insertRows', 'ribbon', { ...SUBTOTAL_BAND, sheet: 99 }),
      ),
    ).toMatchObject({ allowed: false, code: 'outOfBounds' });
  });

  it('rechecks Subtotal replay under a policy and leaves ordinary history alone', async () => {
    const { controller: service, store, history } = await createController();
    const callbacks: string[] = [];
    service.setPolicy({ operations: { insertRows: true, deleteRows: true } });
    const undoIntent = subtotalStructuralIntent('deleteRows', 'undo');
    const redoIntent = subtotalStructuralIntent('insertRows', 'redo');
    history.begin({ replayAuthorization: { undo: [undoIntent], redo: [redoIntent] } });
    history.push({
      undo: () => callbacks.push('subtotal-undo'),
      redo: () => callbacks.push('subtotal-redo'),
    });
    history.end();

    setProtectedSheet(store, 0, true);
    expect(history.undo()).toBe(false);
    expect(callbacks).toEqual([]);
    setProtectedSheet(store, 0, false);
    service.setPolicy({ operations: { insertRows: true, deleteRows: false } });
    expect(history.undo()).toBe(false);
    expect(callbacks).toEqual([]);
    service.setPolicy({ operations: { insertRows: true, deleteRows: true } });
    expect(history.undo()).toBe(true);
    expect(callbacks).toEqual(['subtotal-undo']);

    service.setPolicy(undefined);
    history.push({
      undo: () => callbacks.push('ordinary-undo'),
      redo: () => callbacks.push('ordinary-redo'),
    });
    expect(history.undo()).toBe(true);
    expect(callbacks).toEqual(['subtotal-undo', 'ordinary-undo']);
  });

  it('rejects an empty composite replay authorization bundle', async () => {
    const { history } = await createController();
    let callbacks = 0;
    history.begin({ replayAuthorization: { undo: [], redo: [] } });
    history.push({
      undo: () => {
        callbacks += 1;
      },
      redo: () => {
        callbacks += 1;
      },
    });
    history.end();

    expect(history.undo()).toBe(false);
    expect(callbacks).toBe(0);
    expect(history.canUndo()).toBe(true);
  });

  it('authorizes format intents against editable cells and protection', async () => {
    const { store, controller: service } = await createController();
    const policy = fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }] });
    service.setPolicy({ ...policy, operations: { ...policy.operations, format: true } });
    const intent = (addr: Addr) => ({
      operation: 'format' as const,
      origin: 'ribbon' as const,
      commandId: 'bold',
      effects: [{ kind: 'cells' as const, cells: [addr] }],
    });

    expect(service.canExecute(intent(A1))).toEqual({ allowed: true });
    expect(service.canExecute(intent(B1))).toMatchObject({
      allowed: false,
      code: 'cellIneligible',
      addr: B1,
    });

    setProtectedSheet(store, 0, true);
    expect(service.canExecute(intent(A1))).toMatchObject({
      allowed: false,
      code: 'protected',
      addr: A1,
    });
  });

  it.each([
    ['legacy', false, false],
    ['policy', true, false],
    ['policy formula recursion', true, true],
  ] as const)(
    'reads sheetCount once per %s decision for a full row of addresses',
    async (_label, withPolicy, includesFormula) => {
      const { controller: service, workbook: wb } = await createController();
      if (withPolicy) service.setPolicy({ defaultOperation: 'allow' });
      const sheetCount = vi.spyOn(wb, 'sheetCount', 'get');
      const cells = Array.from({ length: MAX_COL + 1 }, (_, col) => ({
        sheet: 0,
        row: 0,
        col,
      }));

      const result = service.canExecute({
        operation: includesFormula ? 'valueEdit' : 'clear',
        origin: 'keyboard',
        effects: [{ kind: 'cells', cells, ...(includesFormula ? { includesFormula: true } : {}) }],
      });

      expect(result).toEqual({ allowed: true });
      expect(sheetCount).toHaveBeenCalledTimes(1);
    },
  );

  it('reads sheetCount lazily and refreshes it for each authorization decision', async () => {
    const { controller: service, workbook: wb } = await createController();
    service.setPolicy({ defaultOperation: 'allow' });
    const sheetCount = vi.spyOn(wb, 'sheetCount', 'get').mockReturnValue(2);
    const secondSheet: Addr = { sheet: 1, row: 0, col: 0 };
    const intent: OperationIntent = {
      operation: 'clear',
      origin: 'keyboard',
      effects: [{ kind: 'cells', cells: [secondSheet] }],
    };

    expect(service.canExecute(intent)).toEqual({ allowed: true });
    expect(sheetCount).toHaveBeenCalledTimes(1);

    sheetCount.mockClear();
    sheetCount.mockReturnValue(1);
    expect(service.canExecute(intent)).toMatchObject({
      allowed: false,
      code: 'outOfBounds',
      addr: secondSheet,
    });
    expect(sheetCount).toHaveBeenCalledTimes(1);
  });

  it('does not read sheetCount for invalid addresses, denied operations, or workbook-only effects', async () => {
    const { controller: service, workbook: wb } = await createController();
    const sheetCount = vi.spyOn(wb, 'sheetCount', 'get');
    service.setPolicy({ defaultOperation: 'allow', operations: { clear: false } });

    expect(
      service.canExecute({
        operation: 'clear',
        origin: 'keyboard',
        effects: [{ kind: 'cells', cells: [A1] }],
      }),
    ).toMatchObject({ allowed: false, code: 'operationDenied' });
    expect(sheetCount).not.toHaveBeenCalled();

    service.setPolicy({ defaultOperation: 'allow' });
    expect(
      service.canExecute({
        operation: 'clear',
        origin: 'keyboard',
        effects: [{ kind: 'cells', cells: [{ sheet: -1, row: 0, col: 0 }] }],
      }),
    ).toMatchObject({ allowed: false, code: 'outOfBounds' });
    expect(sheetCount).not.toHaveBeenCalled();

    expect(
      service.canExecute({
        operation: 'clear',
        origin: 'keyboard',
        effects: [{ kind: 'workbook' }],
      }),
    ).toEqual({ allowed: true });
    expect(sheetCount).not.toHaveBeenCalled();
  });

  it('maps a sheetCount getter failure to the first out-of-bounds address', async () => {
    const { controller: service, workbook: wb } = await createController();
    service.setPolicy({ defaultOperation: 'allow' });
    const sheetCount = vi.spyOn(wb, 'sheetCount', 'get').mockImplementation(() => {
      throw new Error('sheet count unavailable');
    });
    const addresses = [A1, B1];

    expect(
      service.canExecute({
        operation: 'clear',
        origin: 'keyboard',
        effects: [{ kind: 'cells', cells: addresses }],
      }),
    ).toMatchObject({ allowed: false, code: 'outOfBounds', addr: A1 });
    expect(sheetCount).toHaveBeenCalledTimes(1);
  });

  it.each(['bounds', 'editable predicate'] as const)(
    'keeps per-address sheet checks fresh when a %s callback changes the workbook',
    async (callbackKind) => {
      let currentSheetCount = 2;
      let boundsCalls = 0;
      let editableCalls = 0;
      const { controller: service, workbook: wb } = await createController({
        getBounds:
          callbackKind === 'bounds'
            ? () => {
                boundsCalls += 1;
                if (boundsCalls === 2) currentSheetCount = 1;
                return { sheet: 1, r0: 0, c0: 0, r1: 0, c1: 1 };
              }
            : undefined,
      });
      const sheetCount = vi
        .spyOn(wb, 'sheetCount', 'get')
        .mockImplementation(() => currentSheetCount);
      service.setPolicy({
        defaultOperation: 'allow',
        ...(callbackKind === 'editable predicate'
          ? {
              editable: {
                predicate: () => {
                  editableCalls += 1;
                  if (editableCalls === 1) currentSheetCount = 1;
                  return true;
                },
              },
            }
          : {}),
      });
      const first: Addr = { sheet: 1, row: 0, col: 0 };
      const second: Addr = { sheet: 1, row: 0, col: 1 };

      expect(
        service.canExecute({
          operation: 'clear',
          origin: 'keyboard',
          effects: [{ kind: 'cells', cells: [first, second] }],
        }),
      ).toMatchObject({ allowed: false, code: 'outOfBounds', addr: second });
      expect(sheetCount).toHaveBeenCalledTimes(2);
    },
  );

  it.each(['editor', 'formulaBar', 'keyboard'] as const)(
    'keeps implicit percent coercion working for %s',
    async (origin) => {
      const { store, controller: service, workbook: wb, history } = await createController();
      service.setPolicy(fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }] }));

      const result = service.execute({
        type: 'cellBatch',
        operation: 'valueEdit',
        origin,
        changes: [{ addr: A1, input: '5%' }],
      });

      expect(result.status).toBe('applied');
      expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 0.05 });
      expect(store.getState().format.formats.get(addrKey(A1))?.numFmt).toEqual({
        kind: 'percent',
        decimals: 0,
      });
      expect(history.undo()).toBe(true);
      expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
      expect(store.getState().format.formats.get(addrKey(A1))).toBeUndefined();
      expect(history.redo()).toBe(true);
      expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 0.05 });
      expect(store.getState().format.formats.get(addrKey(A1))?.numFmt).toEqual({
        kind: 'percent',
        decimals: 0,
      });
    },
  );

  it('keeps implicit percent coercion working through the trusted API path', async () => {
    const { store, controller: service, workbook: wb, history } = await createController();
    service.setPolicy(fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }] }));

    const result = service.applyChanges([{ addr: A1, input: '5%' }], {
      history: 'record',
      origin: 'instanceApi',
    });

    expect(result.status).toBe('applied');
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 0.05 });
    expect(store.getState().format.formats.get(addrKey(A1))?.numFmt).toEqual({
      kind: 'percent',
      decimals: 0,
    });
    expect(history.undo()).toBe(true);
    expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
    expect(history.redo()).toBe(true);
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 0.05 });
  });

  it('deduplicates every coordinate in a merged format authorization effect', async () => {
    const { store, controller: service } = await createController();
    mutators.mergeRange(store, { sheet: 0, r0: 0, c0: 0, r1: 1, c1: 1 });
    const requested = [A1, B1, { sheet: 0, row: 1, col: 0 }, { sheet: 0, row: 1, col: 1 }];
    let checks = 0;
    service.setPolicy({
      operations: { format: true },
      editable: {
        predicate: ({ operation }) => {
          if (operation === 'format') checks += 1;
          return true;
        },
      },
    });

    expect(
      service.canExecute({
        operation: 'format',
        origin: 'ribbon',
        commandId: 'bold',
        effects: [{ kind: 'cells', cells: requested }],
      }),
    ).toEqual({ allowed: true });
    expect(checks).toBe(4);
  });

  it('applies navigation bounds to format authorization', async () => {
    const store = createSpreadsheetStore();
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    workbook = wb;
    const history = new History();
    const service = new InteractionController({
      store,
      getWb: () => wb,
      history,
      getBounds: () => ({ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }),
    });
    controller = service;
    const policy = fixedFormPolicy({
      ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 1, c1: 0 }],
    });
    service.setPolicy({ ...policy, operations: { ...policy.operations, format: true } });

    expect(
      service.canExecute({
        operation: 'format',
        origin: 'ribbon',
        commandId: 'bold',
        effects: [{ kind: 'cells', cells: [{ sheet: 0, row: 1, col: 0 }] }],
      }),
    ).toMatchObject({ allowed: false, code: 'outOfBounds' });
  });

  it('checks formula permission on each formula cell in a mixed batch', async () => {
    const { controller: service, workbook: wb } = await createController();
    service.setPolicy({
      defaultOperation: 'allow',
      editable: {
        predicate: ({ addr, operation }) =>
          !(
            operation === 'formulaEdit' &&
            addr.sheet === A1.sheet &&
            addr.row === A1.row &&
            addr.col === A1.col
          ),
      },
    });
    const result = service.execute({
      type: 'cellBatch',
      operation: 'paste',
      origin: 'clipboard',
      changes: [
        { addr: A1, input: '=1+1' },
        { addr: B1, input: '2' },
      ],
    });
    expect(result.status).toBe('refused');
    expect(result.rejections[0]?.code).toBe('cellIneligible');
    expect(wb.cellFormula(A1)).toBeNull();
    expect(wb.getValue(B1)).toEqual({ kind: 'blank' });
  });

  it('preflights the inverse formula and keeps host batches inside navigation bounds', async () => {
    const store = createSpreadsheetStore();
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    wb.setFormula(A1, '=1+1');
    const history = new History();
    const service = new InteractionController({
      store,
      getWb: () => wb,
      history,
      getBounds: () => ({ sheet: 0, r0: 0, c0: 0, r1: 0, c1: 0 }),
    });
    service.setPolicy(fixedFormPolicy({ ranges: [{ sheet: 0, r0: 0, c0: 0, r1: 2, c1: 0 }] }));
    const deniedRecord = service.applyChanges([{ addr: A1, input: '7' }], { history: 'record' });
    expect(deniedRecord.status).toBe('refused');
    expect(wb.cellFormula(A1)).toBe('=1+1');
    const hiddenHost = service.applyChanges([{ addr: { sheet: 0, row: 1, col: 0 }, input: '8' }]);
    expect(hiddenHost.status).toBe('refused');
    expect(wb.getValue({ sheet: 0, row: 1, col: 0 }).kind).toBe('blank');
    service.dispose();
    wb.dispose();
  });

  it('rolls back a failed atomic engine patch without emitting value events', async () => {
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    const events: unknown[] = [];
    const unsubscribe = wb.subscribe((event) => events.push(event));
    const raw = (
      wb as unknown as {
        wb: {
          sheet: (index: number) => {
            setNumber: (row: number, col: number, value: number) => void;
          };
        };
      }
    ).wb.sheet(0);
    const original = raw.setNumber.bind(raw);
    let writes = 0;
    raw.setNumber = (row, col, value) => {
      writes += 1;
      if (writes === 2) throw new FormulonError(StatusCode.InvalidArgument, 'forced failure');
      return original(row, col, value);
    };

    expect(() =>
      wb.applyCellPatchAtomic([
        { addr: A1, value: { kind: 'number', value: 1 } },
        { addr: B1, value: { kind: 'number', value: 2 } },
      ]),
    ).toThrow('forced failure');
    expect(wb.getValue(A1)).toEqual({ kind: 'blank' });
    expect(wb.getValue(B1)).toEqual({ kind: 'blank' });
    expect(events).toEqual([]);
    unsubscribe();
    wb.dispose();
  });

  it('isolates throwing host and renderer observers after a committed batch', async () => {
    let notified = 0;
    const { controller: service, workbook: wb } = await createController({
      onChanged: () => {
        throw new Error('host observer');
      },
    });
    service.subscribe(() => {
      throw new Error('stale renderer');
    });
    service.subscribe(() => {
      notified += 1;
    });
    service.setPolicy({ operations: { valueEdit: true } });
    notified = 0;
    const result = service.execute(edit(A1, '3'));
    expect(result.status).toBe('applied');
    expect(notified).toBe(1);
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 3 });
  });

  it('isolates throwing workbook and history observers after commit', async () => {
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    const workbookEvents: unknown[] = [];
    wb.subscribe(() => {
      throw new Error('stale workbook observer');
    });
    wb.subscribe((event) => workbookEvents.push(event));
    expect(() =>
      wb.applyCellPatchAtomic([{ addr: A1, value: { kind: 'number', value: 5 } }]),
    ).not.toThrow();
    expect(workbookEvents.length).toBeGreaterThan(0);

    const history = new History();
    let historyNotifications = 0;
    history.subscribe(() => {
      throw new Error('stale history observer');
    });
    history.subscribe(() => {
      historyNotifications += 1;
    });
    expect(() =>
      history.push({
        undo: () => undefined,
        redo: () => undefined,
      }),
    ).not.toThrow();
    expect(history.canUndo()).toBe(true);
    expect(historyNotifications).toBe(1);
    wb.dispose();
  });

  it('keeps an edit whose recalculation failed and reports the failure after it returns', async () => {
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    wb.setNumber(A1, 1);
    wb.setFormula(B1, '=A1+1');
    const raw = (wb as unknown as { wb: { recalc: () => void } }).wb;
    const original = raw.recalc.bind(raw);
    let recalculations = 0;
    raw.recalc = () => {
      recalculations += 1;
      if (recalculations === 1) {
        throw new FormulonError(StatusCode.InvalidArgument, 'forced recalc failure');
      }
      return original();
    };
    const failures: unknown[] = [];
    wb.subscribeCalcFailures((error) => failures.push(error));
    const result = wb.applyCellPatchAtomic([{ addr: A1, value: { kind: 'number', value: 9 } }]);
    expect(result.changed).toEqual([A1]);
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 9 });
    expect(recalculations).toBe(1);
    expect(failures).toEqual([]);
    await Promise.resolve();
    expect(failures).toHaveLength(1);
    expect(failures[0]).toHaveProperty('message', 'forced recalc failure');
    wb.recalc();
    expect(wb.getValue(B1)).toEqual({ kind: 'number', value: 10 });
    wb.dispose();
  });

  it('fails closed when a JavaScript host supplies an async restriction hook', async () => {
    const { controller: service, workbook: wb } = await createController();
    service.setPolicy({
      operations: { valueEdit: true },
      restrict: (() => Promise.reject(new Error('async hook failure'))) as unknown as NonNullable<
        InteractionPolicy['restrict']
      >,
    });
    const result = service.execute(edit(A1, 'Disallowed'));
    expect(result.status).toBe('refused');
    expect(result.rejections[0]?.reason).toBe('restriction hook must be synchronous');
    expect(wb.getValue(A1).kind).toBe('blank');
  });

  it('leaves an existing history guard installed for ephemeral controllers', async () => {
    const store = createSpreadsheetStore();
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    const history = new History();
    history.setGuard(() => false);
    const ephemeral = new InteractionController({
      store,
      getWb: () => wb,
      history,
      manageHistoryGuard: false,
    });

    ephemeral.setPolicy(viewerPolicy());
    history.push({ undo: () => undefined, redo: () => undefined });
    expect(history.undo()).toBe(false);
    ephemeral.setPolicy(undefined);
    history.push({ undo: () => undefined, redo: () => undefined });
    expect(history.undo()).toBe(false);
    ephemeral.dispose();
    expect(history.undo()).toBe(false);
    wb.dispose();
  });

  it('keeps unrestricted clear batches above the authorization cap atomic', () => {
    const count = 100_001;
    const changes = Array.from({ length: count }, (_, row) => ({
      addr: { sheet: 0, row, col: 0 },
      value: { kind: 'blank' as const },
    }));

    const makeAtomicWorkbook = (): {
      workbook: WorkbookHandle;
      valueAt: (addr: Addr) => CellValue;
      atomicCalls: () => number;
      formulaScanCalls: () => number;
    } => {
      const values = new Map<string, { value: CellValue; formula: string | null }>();
      for (let row = 0; row < count; row += 1) {
        values.set(`0:${row}:0`, { value: { kind: 'number', value: row }, formula: null });
      }
      let atomicCalls = 0;
      let formulaScanCalls = 0;
      const snapshot = (a: Addr): { addr: Addr; value: CellValue; formula: string | null } => {
        const current = values.get(`0:${a.row}:0`);
        return {
          addr: { ...a },
          value: current?.value ?? { kind: 'blank' },
          formula: current?.formula ?? null,
        };
      };
      const workbook = {
        sheetCount: 1,
        cellFormula: (_a: Addr): string | null => {
          throw new Error('scalar formula lookup is not supported by this workbook');
        },
        cellFormulas: (addrs: readonly Addr[]): ReadonlyMap<string, string | null> => {
          formulaScanCalls += 1;
          return new Map(
            addrs.map((addr) => [addrKey(addr), values.get(`0:${addr.row}:0`)?.formula ?? null]),
          );
        },
        applyCellPatchAtomic: (
          patches: readonly {
            addr: Addr;
            value: CellValue;
            formula?: string | null;
          }[],
        ) => {
          atomicCalls += 1;
          const before = patches.map((patch) => snapshot(patch.addr));
          const changed: Addr[] = [];
          for (const patch of patches) {
            const key = `0:${patch.addr.row}:0`;
            const next = { value: patch.value, formula: patch.formula ?? null };
            const current = values.get(key);
            if (current?.value.kind !== next.value.kind || current?.formula !== next.formula) {
              changed.push({ ...patch.addr });
            }
            values.set(key, next);
          }
          const after = patches.map((patch) => snapshot(patch.addr));
          return { before, after, changed };
        },
      } as unknown as WorkbookHandle;
      return {
        workbook,
        valueAt: (a) => snapshot(a).value,
        atomicCalls: () => atomicCalls,
        formulaScanCalls: () => formulaScanCalls,
      };
    };

    const unrestricted = makeAtomicWorkbook();
    const unrestrictedStore = createSpreadsheetStore();
    const unrestrictedHistory = new History();
    const unrestrictedController = new InteractionController({
      store: unrestrictedStore,
      getWb: () => unrestricted.workbook,
      history: unrestrictedHistory,
    });
    const command = {
      type: 'cellBatch' as const,
      operation: 'clear' as const,
      origin: 'keyboard' as const,
      changes,
    };
    const applied = unrestrictedController.execute(command);
    expect(applied.status).toBe('applied');
    expect(applied.applied).toHaveLength(count);
    expect(unrestricted.atomicCalls()).toBe(1);
    expect(unrestricted.formulaScanCalls()).toBe(1);
    expect(unrestricted.valueAt({ sheet: 0, row: count - 1, col: 0 })).toEqual({ kind: 'blank' });
    expect(unrestrictedHistory.undo()).toBe(true);
    expect(unrestricted.atomicCalls()).toBe(2);
    expect(unrestricted.formulaScanCalls()).toBe(1);
    expect(unrestricted.valueAt({ sheet: 0, row: count - 1, col: 0 })).toEqual({
      kind: 'number',
      value: count - 1,
    });
    expect(unrestrictedHistory.redo()).toBe(true);
    expect(unrestricted.atomicCalls()).toBe(3);
    expect(unrestricted.formulaScanCalls()).toBe(1);
    expect(unrestricted.valueAt({ sheet: 0, row: count - 1, col: 0 })).toEqual({ kind: 'blank' });
    unrestrictedController.dispose();

    const restricted = makeAtomicWorkbook();
    const restrictedStore = createSpreadsheetStore();
    const restrictedHistory = new History();
    const restrictedController = new InteractionController({
      store: restrictedStore,
      getWb: () => restricted.workbook,
      history: restrictedHistory,
    });
    restrictedController.setPolicy({ defaultOperation: 'allow' });
    const rejected = restrictedController.execute(command);
    expect(rejected.status).toBe('refused');
    expect(rejected.rejections[0]?.code).toBe('effectTooLarge');
    expect(restricted.atomicCalls()).toBe(0);
    expect(restricted.formulaScanCalls()).toBe(1);
    expect(restrictedHistory.canUndo()).toBe(false);
    restrictedController.dispose();

    const denied = makeAtomicWorkbook();
    const deniedController = new InteractionController({
      store: createSpreadsheetStore(),
      getWb: () => denied.workbook,
      history: new History(),
    });
    deniedController.setPolicy(viewerPolicy());
    const policyRejected = deniedController.execute(command);
    expect(policyRejected.status).toBe('refused');
    expect(policyRejected.rejections[0]?.code).toBe('readOnly');
    expect(denied.atomicCalls()).toBe(0);
    expect(denied.formulaScanCalls()).toBe(0);
    deniedController.dispose();
  });

  /** Makes the stub's raw `setNumber` throw for the cells `refuse` picks; returns the undo. */
  const refuseRawNumbers = (
    wb: WorkbookHandle,
    refuse: (row: number, col: number, value: number) => boolean,
  ): (() => void) => {
    const raw = (wb as unknown as { wb: { sheet(index: number): object } }).wb;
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
      if (refuse(row, col, value)) throw new Error('raw write refused');
      return real.call(this, row, col, value);
    });
    return () => spy.mockRestore();
  };

  it('stops exposing a workbook whose rollback cannot restore a cell', async () => {
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    wb.setNumber(A1, 1);
    // B1's write fails, and so does putting A1 back.
    const restore = refuseRawNumbers(wb, (_row, col, value) => col === 1 || value === 1);
    try {
      expect(() =>
        wb.applyCellPatchAtomic([
          { addr: A1, value: { kind: 'number', value: 9 } },
          { addr: B1, value: { kind: 'number', value: 5 } },
        ]),
      ).toThrow('rollback failed');
      expect(() => wb.getValue(A1)).toThrow('rollback failed');
      expect(() => wb.setNumber(A1, 2)).toThrow('rollback failed');
    } finally {
      restore();
      wb.dispose();
    }
  });

  it('reports a failed repair recalculation and keeps the workbook usable', async () => {
    const wb = await WorkbookHandle.createDefault({ preferStub: true });
    wb.setNumber(A1, 1);
    const engine = (wb as unknown as { wb: { recalc(): void } }).wb;
    const original = engine.recalc.bind(engine);
    engine.recalc = () => {
      throw new FormulonError(StatusCode.InvalidArgument, 'repair recalc failure');
    };
    const failures: unknown[] = [];
    wb.subscribeCalcFailures((error) => failures.push(error));
    const restore = refuseRawNumbers(wb, (_row, col) => col === 1);
    try {
      expect(() =>
        wb.applyCellPatchAtomic([
          { addr: A1, value: { kind: 'number', value: 9 } },
          { addr: B1, value: { kind: 'number', value: 5 } },
        ]),
      ).toThrow('raw write refused');
    } finally {
      restore();
      engine.recalc = original;
    }
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 1 });
    await Promise.resolve();
    expect(failures).toHaveLength(1);
    expect(failures[0]).toHaveProperty('message', 'repair recalc failure');
    wb.setNumber(A1, 2);
    expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 2 });
    wb.dispose();
  });

  describe('data-validation parity with the direct write path', () => {
    const valueChange = (value: CellValue) => ({
      type: 'cellBatch' as const,
      operation: 'valueEdit' as const,
      origin: 'editor' as const,
      changes: [{ addr: A1, value }],
    });

    it('rejects an input change that fails a custom rule', async () => {
      const { store, controller: service, workbook: wb } = await createController();
      mutators.setCellFormat(store, A1, {
        validation: { kind: 'custom', formula: '=A1>0', allowBlank: true, errorStyle: 'stop' },
      });
      vi.spyOn(wb, 'evalFormula').mockReturnValue({
        status: { status: 0 },
        value: { kind: ValueKind.Number, number: 0 },
      } as unknown as ReturnType<typeof wb.evalFormula>);

      const result = service.execute(edit(A1, '-5'));
      expect(result.status).toBe('refused');
      expect(result.rejections[0]?.code).toBe('invalid');
    });

    it('lets a warning-severity rule through on a value change', async () => {
      const { store, controller: service, workbook: wb } = await createController();
      mutators.setCellFormat(store, A1, {
        validation: { kind: 'whole', op: 'between', a: 1, b: 10, errorStyle: 'warning' },
      });

      const result = service.execute(valueChange({ kind: 'number', value: 99 }));
      expect(result.status).not.toBe('refused');
      expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 99 });
    });

    it('records a stop rule silently when its error alert is off', async () => {
      const { store, controller: service, workbook: wb } = await createController();
      mutators.setCellFormat(store, A1, {
        validation: {
          kind: 'whole',
          op: 'between',
          a: 1,
          b: 10,
          errorStyle: 'stop',
          showErrorMessage: false,
        },
      });

      const result = service.execute(valueChange({ kind: 'number', value: 99 }));
      expect(result.status).not.toBe('refused');
      expect(wb.getValue(A1)).toEqual({ kind: 'number', value: 99 });
    });

    it('still rejects a stop-severity value change', async () => {
      const { store, controller: service } = await createController();
      mutators.setCellFormat(store, A1, {
        validation: { kind: 'whole', op: 'between', a: 1, b: 10, errorStyle: 'stop' },
      });

      const result = service.execute(valueChange({ kind: 'number', value: 99 }));
      expect(result.status).toBe('refused');
      expect(result.rejections[0]?.code).toBe('invalid');
    });
  });
});
