import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { getPageSetup, mutators } from '../../../src/store/store.js';
import { pageScaleMenuText } from '../../../src/toolbar/menu-text.js';
import { createControlDispatch } from '../../../src/toolbar/ribbon/control-dispatch.js';
import { toolbarText } from '../../../src/toolbar/ribbon-model.js';
import { type MountedStubSheet, mountStubSheet } from '../../test-utils/mount.js';

describe('toolbar/ribbon control dispatch apply', () => {
  let sheet: MountedStubSheet;
  let dispatch: ReturnType<typeof createControlDispatch>;
  const focusSheet = vi.fn();
  const projectFormatToolbar = vi.fn();

  const setup = () => getPageSetup(sheet.instance.store.getState(), 0);
  /** The prompt dialog opened by the last custom-scale command, found by its input. */
  const openPrompt = (): { input: HTMLInputElement; ok: HTMLElement; cancel: HTMLElement } => {
    const inputs = document.querySelectorAll<HTMLInputElement>(
      '.fc-tb__dlg input.fc-tb__dlg__input',
    );
    const input = inputs[inputs.length - 1];
    const footer = input?.closest('.fc-tb__dlg')?.querySelector('.fc-fmtdlg__footer');
    const ok = footer?.querySelector<HTMLElement>('.fc-fmtdlg__btn--primary');
    const cancel = footer?.querySelector<HTMLElement>('button:not(.fc-fmtdlg__btn--primary)');
    if (!input || !ok || !cancel) throw new Error('Expected an open prompt dialog.');
    return { input, ok, cancel };
  };

  beforeAll(async () => {
    sheet = await mountStubSheet();
    dispatch = createControlDispatch({
      getInst: () => sheet.instance,
      ribbonLang: 'en',
      ribbonText: toolbarText('en'),
      pageScaleText: pageScaleMenuText('en'),
      sheetEl: sheet.instance.host,
      focusSheet,
      refreshWorkbookCells: vi.fn(),
      projectFormatToolbar,
    });
  });

  afterAll(() => {
    sheet.dispose();
  });

  beforeEach(() => {
    focusSheet.mockClear();
    projectFormatToolbar.mockClear();
    mutators.setActive(sheet.instance.store, { sheet: 0, row: 0, col: 0 });
  });

  it('applies font color, fill color and number format to the active cell', () => {
    dispatch.applyRibbonControl('fontColor', '#112233');
    dispatch.applyRibbonControl('fillColor', '#445566');
    dispatch.applyRibbonControl('numberFormat', 'percent');
    expect(dispatch.currentRibbonControlValue('fontColor')).toBe('#112233');
    expect(dispatch.currentRibbonControlValue('fillColor')).toBe('#445566');
    expect(dispatch.currentRibbonControlValue('numberFormat')).not.toBe('general');
    dispatch.applyRibbonControl('fillColor', '');
    expect(dispatch.currentRibbonControlValue('fillColor')).toBe('#ffffff');
  });

  it('merges the selected range through the merge control', async () => {
    const { store } = sheet.instance;
    mutators.setRange(store, { sheet: 0, r0: 4, c0: 4, r1: 4, c1: 5 });
    dispatch.applyRibbonControl('merge', 'mergeCells');
    await vi.waitFor(() => expect(store.getState().merges.byAnchor.has('0:4:4')).toBe(true));
    expect(dispatch.currentRibbonControlValue('merge')).toBe('unmergeCells');
  });

  it('writes margin, orientation and paper size presets to the page setup', () => {
    dispatch.applyRibbonControl('marginsPreset', 'wide');
    dispatch.applyRibbonControl('orientationPreset', 'landscape');
    dispatch.applyRibbonControl('paperSizePreset', 'A3');
    expect(setup().margins).toMatchObject({ top: 1, right: 1, bottom: 1, left: 1 });
    expect(setup().orientation).toBe('landscape');
    expect(setup().paperSize).toBe('A3');
    expect(dispatch.currentRibbonControlValue('marginsPreset')).toBe('wide');
    expect(projectFormatToolbar).toHaveBeenCalledTimes(3);
  });

  it('clamps fit-to-pages and percent scale values', () => {
    dispatch.applyRibbonControl('scaleWidth', '3');
    dispatch.applyRibbonControl('scaleHeight', '500');
    expect(setup().fitWidth).toBe(3);
    expect(setup().fitHeight).toBe(99);
    dispatch.applyRibbonControl('scalePercent', '5');
    expect(setup().scale).toBe(0.1);
    expect(setup().fitWidth).toBe(0);
    expect(setup().fitHeight).toBe(0);
    dispatch.applyRibbonControl('scalePercent', '150');
    expect(setup().scale).toBe(1.5);
    expect(dispatch.currentRibbonControlValue('scalePercent')).toBe('150');
  });

  it('applies a custom percent scale entered in the dialog', async () => {
    dispatch.applyRibbonControl('scalePercent', 'custom');
    const { input, ok } = openPrompt();
    expect(input.value).toBe('150');
    input.value = '80';
    ok.click();
    await vi.waitFor(() => expect(setup().scale).toBe(0.8));
    expect(focusSheet).toHaveBeenCalled();
  });

  it('applies custom fit pages from the dialog and leaves the setup on cancel', async () => {
    dispatch.applyRibbonControl('scaleWidth', 'custom');
    const first = openPrompt();
    first.input.value = '7';
    first.ok.click();
    await vi.waitFor(() => expect(setup().fitWidth).toBe(7));

    dispatch.applyRibbonControl('scaleHeight', 'custom');
    openPrompt().cancel.click();
    await vi.waitFor(() => expect(focusSheet).toHaveBeenCalled());
    expect(setup().fitHeight).toBe(0);
  });
});
