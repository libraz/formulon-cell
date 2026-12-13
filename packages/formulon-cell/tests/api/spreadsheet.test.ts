/**
 * Consumer tests for the UI object model returned by `mount()`.
 *
 * `update(patch)` combinations are pairwise (strength 2, 13 rows, 93/93 pairs) over:
 *   profile  ∈ { minimal, standard, full }
 *   policy   ∈ { none, viewer, fixedForm }
 *   viewport ∈ { auto, fixed }
 *   toolbar  ∈ { none, ribbon }
 *   theme    ∈ { paper, ink, contrast }
 *   locale   ∈ { en, ja }
 */
import { ChartPlotType, PageOrientation, PaperSize, StatusCode, ValueKind } from '@libraz/formulon';
import {
  fixedFormPolicy,
  mount,
  type SpreadsheetInstance,
  type SpreadsheetPatch,
  viewerPolicy,
  Workbook,
} from '@libraz/formulon-cell';
import { ribbon } from '@libraz/formulon-cell/toolbar';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { workbookHandleOf } from '../../src/api/workbook.js';
import { correctTypedEntry } from '../../src/commands/autocorrect.js';
import { setComment } from '../../src/commands/comment.js';
import { executeNoteVisibilityAction } from '../../src/commands/ribbon-comment.js';
import { spreadsheetInternals } from '../../src/mount/internals.js';
import { expectFailure, expectFormulonError, makeHost } from './helpers.js';

const live: Array<{ dispose(): void }> = [];

const mountSheet = async (
  options: Parameters<typeof mount>[1] = {},
): Promise<SpreadsheetInstance> => {
  const instance = await mount(makeHost(), { locale: 'en', ...options });
  live.push(instance);
  return instance;
};

afterEach(() => {
  for (const d of live.splice(0).reverse()) d.dispose();
});

describe('spreadsheet: sub-objects', () => {
  it('selection: set, extend and read; a sheet-qualified ref switches the active sheet', async () => {
    const sheet = await mountSheet();
    sheet.workbook.addSheet('Data');
    const changes = vi.fn();
    sheet.selection.on('change', changes);
    sheet.selection.set('B2');
    sheet.selection.extend('C4');
    expect(sheet.selection.get()).toMatchObject({
      sheet: 0,
      active: { row: 1, col: 1 },
      range: { firstRow: 1, firstCol: 1, lastRow: 3, lastCol: 2 },
    });
    sheet.selection.set('Data!A1');
    expect(sheet.selection.get().sheet).toBe(1);
    expect(changes).toHaveBeenCalled();
    expect(changes.mock.calls.at(-1)?.[0]).toHaveProperty('range');
  });

  it('history: a facade write on a mounted workbook is one undo step', async () => {
    const sheet = await mountSheet();
    const s = sheet.workbook.sheet(0);
    expect(sheet.history.canUndo).toBe(false);
    sheet.workbook.batch(() => {
      s.setNumber('A1', 1);
      s.setNumber('A2', 2);
    });
    expect(sheet.history.canUndo).toBe(true);
    sheet.history.undo();
    expect(s.getTypedValue('A1').kind).toBe(ValueKind.Blank);
    expect(s.getTypedValue('A2').kind).toBe(ValueKind.Blank);
    expect(sheet.history.canRedo).toBe(true);
    sheet.history.clear();
    expect(sheet.history.canRedo).toBe(false);
  });

  it('history: repeat runs the latest repeatable action again and canRepeat tracks it', async () => {
    const sheet = await mountSheet();
    const changes = vi.fn();
    sheet.history.on('change', changes);
    expect(sheet.history.canRepeat).toBe(false);
    expect(sheet.history.repeat()).toBe(false);

    sheet.selection.set('A1');
    sheet.commands.execute('bold');
    expect(sheet.history.canRepeat).toBe(true);
    expect(changes).toHaveBeenCalled();

    sheet.selection.set('B2');
    const before = changes.mock.calls.length;
    expect(sheet.history.repeat()).toBe(true);
    expect(changes.mock.calls.length).toBeGreaterThan(before);
    expect(sheet.history.canUndo).toBe(true);

    sheet.history.clear();
    expect(sheet.history.canRepeat).toBe(false);
    expect(sheet.history.repeat()).toBe(false);
  });

  it('printDocument: builds the document from the sheet page setup the engine holds', async () => {
    const sheet = await mountSheet();
    const s = sheet.workbook.sheet(0);
    s.setText('A1', 'Quarterly');
    s.updatePageSetup({ orientation: PageOrientation.Landscape, paperSize: PaperSize.Letter });
    const doc = sheet.printDocument();
    expect(doc.html).toContain('<!DOCTYPE html>');
    expect(doc.html).toContain('Quarterly');
    expect(doc.html).toContain('@page { size: 792pt 612pt;');
    expect(doc.cssVars['--fc-print-orient']).toBe('landscape');
    expect(doc.cssVars['--fc-print-paper']).toBe('letter');

    s.updatePageSetup({ orientation: PageOrientation.Portrait });
    expect(sheet.printDocument().cssVars['--fc-print-orient']).toBe('portrait');
  });

  it('printDocument: print() renders the same document', async () => {
    const sheet = await mountSheet();
    sheet.workbook.sheet(0).setText('A1', 'Rendered');
    const host = sheet.host;
    // happy-dom's window has no print(); the render path falls back to it.
    const win = window as unknown as { print?: () => void };
    const original = win.print;
    win.print = vi.fn();
    sheet.print('pdf');
    const frame = host.querySelector('iframe');
    expect(frame?.srcdoc).toContain('Rendered');
    expect(frame?.srcdoc).toContain('@page');
    await new Promise((resolve) => setTimeout(resolve, 0));
    frame?.remove();
    win.print = original;
  });

  it('commands: a ribbon command acts on the current selection', async () => {
    const sheet = await mountSheet();
    const s = sheet.workbook.sheet(0);
    s.setNumber('A1', 7);
    sheet.selection.set('A1');
    expect(sheet.commands.can('insertRows')).toBe(true);
    sheet.commands.execute('insertRows');
    expect(s.getTypedValue('A2')).toEqual({ kind: ValueKind.Number, number: 7 });
  });

  it('dialogs: open and close by id', async () => {
    const sheet = await mountSheet();
    expect(sheet.dialogs.canOpen('format')).toBe(true);
    sheet.dialogs.open('format');
    sheet.dialogs.close('format');
  });

  it('audit: trace precedents and clear them', async () => {
    const sheet = await mountSheet();
    const s = sheet.workbook.sheet(0);
    s.setNumber('A1', 1);
    s.setFormula('B1', '=A1');
    sheet.audit.tracePrecedents('B1');
    expect(sheet.audit.list().length).toBeGreaterThan(0);
    sheet.audit.clear();
    expect(sheet.audit.list()).toEqual([]);
  });

  it('registries: cells and formulaHints share one shape', async () => {
    const sheet = await mountSheet();
    const offCell = sheet.cells.add({ id: 'stars', match: () => false, format: () => '' } as never);
    expect(sheet.cells.get('stars')).not.toBeNull();
    expect(sheet.cells.get('missing')).toBeNull();
    offCell();
    expect(sheet.cells.list()).toEqual([]);

    const offHint = sheet.formulaHints.add({ name: 'MYFN', args: ['x'] } as never);
    expect(sheet.formulaHints.has('MYFN')).toBe(true);
    offHint();
    expect(sheet.formulaHints.get('MYFN')).toBeNull();
  });

  it('typed sub-handles are null, never undefined, when their feature is off', async () => {
    const sheet = await mountSheet({
      ui: { features: { clipboard: false, formatPainter: false, borderDraw: false } },
    });
    expect(sheet.clipboard).toBeNull();
    expect(sheet.formatPainter).toBeNull();
    expect(sheet.borderDraw).toBeNull();
    expect(sheet.toolbar).toBeNull();
  });

  it('extensions: get returns null for an absent id and remove throws', async () => {
    const sheet = await mountSheet();
    expect(sheet.extensions.get('no-such-extension' as never)).toBeNull();
    expect(() => sheet.extensions.remove('no-such-extension')).toThrow();
  });
});

describe('spreadsheet: update', () => {
  it('update({}) is a no-op without an update event', async () => {
    const sheet = await mountSheet();
    const updates = vi.fn();
    sheet.on('update', updates);
    sheet.update({});
    expect(updates).not.toHaveBeenCalled();
  });

  it('merges a patch, reports the changed keys and resets a nullable key with null', async () => {
    const sheet = await mountSheet({ theme: 'ink' });
    const updates = vi.fn();
    sheet.on('update', updates);
    sheet.update({ locale: 'ja' });
    expect(sheet.options.theme).toBe('ink');
    expect(sheet.options.locale).toBe('ja');
    expect(updates).toHaveBeenCalledWith({ keys: ['locale'], source: 'api' });
    sheet.update({ policy: viewerPolicy() });
    sheet.update({ policy: null });
    expect(sheet.commands.can('insertRows')).toBe(true);
  });

  it('Show All Notes from the UI reports a user update, writes no note and leaves the file as it was', async () => {
    const sheet = await mountSheet();
    const { store } = spreadsheetInternals(sheet);
    setComment(store, { sheet: 0, row: 1, col: 1 }, 'note', workbookHandleOf(sheet.workbook));
    const formats = store.getState().format.formats;
    const saved = sheet.workbook.save();
    const updates = vi.fn();
    sheet.on('update', updates);

    // The Notes menu's Show All Notes runs this.
    executeNoteVisibilityAction({
      store,
      workbook: workbookHandleOf(sheet.workbook),
      action: 'toggle-all',
    });
    expect(updates).toHaveBeenCalledTimes(1);
    expect(updates).toHaveBeenCalledWith({ keys: ['showAllNotes'], source: 'user' });
    expect(sheet.options.showAllNotes).toBe(true);
    expect(store.getState().format.formats).toBe(formats);
    expect(sheet.workbook.save()).toEqual(saved);

    sheet.update({ showAllNotes: false });
    expect(updates).toHaveBeenLastCalledWith({ keys: ['showAllNotes'], source: 'api' });
    expect(updates).toHaveBeenCalledTimes(2);
    expect(store.getState().ui.showAllNotes).toBe(false);
  });

  it('Show/Hide Note and Show All Notes add no undo step', async () => {
    const sheet = await mountSheet();
    const { store } = spreadsheetInternals(sheet);
    setComment(store, { sheet: 0, row: 1, col: 1 }, 'note', workbookHandleOf(sheet.workbook));
    sheet.selection.set('B2');
    sheet.history.clear();
    const workbook = workbookHandleOf(sheet.workbook);
    // The Notes menu's Show/Hide Note and Show All Notes run these.
    executeNoteVisibilityAction({ store, workbook, action: 'toggle-active' });
    expect(store.getState().format.formats.get('0:1:1')?.commentVisible).toBe(true);
    executeNoteVisibilityAction({ store, workbook, action: 'toggle-all' });
    expect(sheet.options.showAllNotes).toBe(true);
    expect(sheet.history.canUndo).toBe(false);
  });

  it('reports a theme or language the user picks as a user update, and update() as the api', async () => {
    const sheet = await mountSheet({
      theme: 'paper',
      toolbar: ribbon(),
      ui: { features: { localeSwitcher: true } },
    });
    const updates = vi.fn();
    sheet.on('update', updates);
    // The Page Layout theme picker and the language menu are the user's way to these.
    sheet.toolbar?.update({ activeTab: 'pageLayout' });
    sheet.host.querySelector<HTMLElement>('[data-ribbon-command="pageTheme"]')?.click();
    sheet.host.querySelector<HTMLElement>('[data-page-theme-action="ink"]')?.click();
    expect(updates).toHaveBeenLastCalledWith({ keys: ['theme'], source: 'user' });
    expect(sheet.options.theme).toBe('ink');
    const select = sheet.host.querySelector<HTMLSelectElement>('[data-fc-locale-select]');
    if (!select) throw new Error('No language selector.');
    select.value = 'ja';
    select.dispatchEvent(new Event('change', { bubbles: true }));
    expect(updates).toHaveBeenLastCalledWith({ keys: ['locale'], source: 'user' });
    expect(sheet.options.locale).toBe('ja');

    updates.mockClear();
    sheet.update({ theme: 'contrast' });
    sheet.update({ theme: null });
    expect(updates.mock.calls).toEqual([
      [{ keys: ['theme'], source: 'api' }],
      [{ keys: ['theme'], source: 'api' }],
    ]);
    expect(sheet.options.theme).toBeUndefined();
  });

  it('keeps a watch list addressed like applyChanges, reported on change', async () => {
    const sheet = await mountSheet();
    sheet.workbook.addSheet('Data');
    const changes = vi.fn();
    sheet.watches.on('change', changes);
    sheet.watches.add({ at: 'B2' });
    sheet.watches.add({ sheet: 'Data', at: { row: 0, col: 0 } });
    sheet.watches.add({ at: 'Data!A1' });
    expect(sheet.watches.list()).toEqual([
      { sheet: 0, at: { row: 1, col: 1 } },
      { sheet: 1, at: { row: 0, col: 0 } },
    ]);
    expect(sheet.watches.has({ sheet: 1, at: 'A1' })).toBe(true);
    expect(changes).toHaveBeenCalledTimes(2);
    sheet.watches.remove({ at: 'B2' });
    expectFormulonError(() => sheet.watches.remove({ at: 'B2' }), StatusCode.NotFound);
    sheet.watches.clear();
    expect(sheet.watches.list()).toEqual([]);
    expect(changes).toHaveBeenCalledTimes(4);
  });

  it('spelling hands Review > Spelling the host checker, replaced by update and reset by null', async () => {
    const check = vi.fn((word: string) => word !== 'zork');
    const sheet = await mountSheet({ spelling: { check, suggest: () => [] } });
    const flagged = (): string | null => {
      sheet.dialogs.open('spelling');
      const word = document.querySelector<HTMLInputElement>(
        '.fc-spelling:not([hidden]) #fc-spelling-word',
      );
      sheet.dialogs.close('spelling');
      return word ? word.value : null;
    };
    sheet.workbook.sheet(0).setText(0, 0, 'zork');
    sheet.selection.set('A1');
    expect(flagged()).toBe('zork');
    expect(check).toHaveBeenCalledWith('zork', 'en');

    sheet.update({ spelling: { check: () => true, suggest: () => [] } });
    expect(flagged()).toBeNull();
    sheet.update({ spelling: null });
    expect(flagged()).toBeNull();
    sheet.workbook.sheet(0).setText(0, 0, 'teh');
    expect(flagged()).toBe('teh');
  });

  it('autoCorrect is configuration: user edits update options and report update from the user', async () => {
    const sheet = await mountSheet({
      autoCorrect: {
        entries: { en: [{ from: 'teh', to: 'the' }] },
        exceptions: { en: { firstLetter: ['approx'], initialCaps: [] } },
        replaceHyperlinks: false,
        capitalizeSentences: false,
      },
    });
    const updates = vi.fn();
    sheet.on('update', updates);
    const { store } = spreadsheetInternals(sheet);
    const checks = (): boolean[] => {
      sheet.dialogs.open('autoCorrect');
      const boxes = [
        ...document.querySelectorAll<HTMLInputElement>('.fc-autocorrect__check input'),
      ].map((box) => box.checked);
      sheet.dialogs.close('autoCorrect');
      return boxes;
    };
    // Hyperlinks, days, two capitals, sentences, as you type.
    expect(checks()).toEqual([false, true, true, false, true]);
    expect(correctTypedEntry(store, 'teh end. monday')).toBe('the end. Monday');

    sheet.dialogs.open('autoCorrect');
    const entries = (): string[] =>
      [...document.querySelectorAll('.fc-autocorrect__entry')].map(
        (entry) => entry.textContent ?? '',
      );
    expect(entries()).toEqual(['tehthe']);
    const [from, to] = document.querySelectorAll<HTMLInputElement>('.fc-autocorrect__field input');
    if (!from || !to) throw new Error('No AutoCorrect fields.');
    from.value = 'adn';
    from.dispatchEvent(new Event('input', { bubbles: true }));
    to.value = 'and';
    to.dispatchEvent(new Event('input', { bubbles: true }));
    const add = [
      ...document.querySelectorAll<HTMLButtonElement>('.fc-autocorrect__actions button'),
    ][0];
    add?.click();
    expect(entries()).toEqual(['tehthe', 'adnand']);
    sheet.dialogs.close('autoCorrect');
    expect(sheet.options.autoCorrect?.entries?.en).toEqual([
      { from: 'teh', to: 'the' },
      { from: 'adn', to: 'and' },
    ]);
    expect(updates).toHaveBeenLastCalledWith({ keys: ['autoCorrect'], source: 'user' });

    // An update replaces the configuration and is reported as the API's.
    sheet.update({ autoCorrect: null });
    expect(checks()).toEqual([true, true, true, true, true]);
    expect(updates).toHaveBeenLastCalledWith(
      expect.objectContaining({ keys: ['autoCorrect'], source: 'api' }),
    );
  });

  it('opens and closes Spelling and AutoCorrect through dialogs', async () => {
    const sheet = await mountSheet();
    sheet.workbook.sheet(0).setText(0, 0, 'teh');
    expect(sheet.dialogs.canOpen('autoCorrect')).toBe(true);
    sheet.dialogs.open('autoCorrect');
    expect(document.querySelector('.fc-autocorrect:not([hidden])')).not.toBeNull();
    sheet.dialogs.close('autoCorrect');
    expect(document.querySelector('.fc-autocorrect')).toBeNull();
    sheet.dialogs.open('spelling');
    expect(document.querySelector('.fc-spelling:not([hidden])')).not.toBeNull();
    sheet.dialogs.close('spelling');
    expect(document.querySelector('.fc-spelling')).toBeNull();
  });

  it('showAllNotes set at mount draws every note from the start', async () => {
    const sheet = await mountSheet({ showAllNotes: true });
    expect(sheet.options.showAllNotes).toBe(true);
    expect(spreadsheetInternals(sheet).store.getState().ui.showAllNotes).toBe(true);
  });

  it('update({ host }) replaces the function providers and null removes them', async () => {
    const firstRefresh = vi.fn(() => []);
    const secondRefresh = vi.fn(() => []);
    const firstCapture = vi.fn(() => 'data:image/png;base64,first');
    const secondCapture = vi.fn(() => 'data:image/png;base64,second');
    const sheet = await mountSheet({
      host: { refreshPrinterProfiles: firstRefresh, captureScreenClip: firstCapture },
    });

    sheet.update({
      host: { refreshPrinterProfiles: secondRefresh, captureScreenClip: secondCapture },
    });
    await sheet.refreshPrinterProfiles();
    expect(await sheet.captureScreenClip()).toMatchObject({ src: 'data:image/png;base64,second' });
    expect(firstRefresh).not.toHaveBeenCalled();
    expect(firstCapture).not.toHaveBeenCalled();
    expect(secondRefresh).toHaveBeenCalledTimes(1);

    sheet.update({ host: null });
    await sheet.refreshPrinterProfiles();
    expect(await sheet.captureScreenClip()).toBeNull();
    expect(secondRefresh).toHaveBeenCalledTimes(1);
    expect(secondCapture).toHaveBeenCalledTimes(1);
  });

  it('update({ ui }) leaves the theme and the toolbar the host set', async () => {
    const sheet = await mountSheet({ theme: 'contrast' });
    sheet.update({ ui: { ...sheet.options.ui, features: { slicer: true } } });
    expect(sheet.host.dataset.fcTheme).toBe('contrast');

    sheet.update({ theme: 'ink', toolbar: ribbon() });
    sheet.update({ ui: { ...sheet.options.ui, features: { slicer: false } } });
    expect(sheet.host.dataset.fcTheme).toBe('ink');
    expect(sheet.toolbar).not.toBeNull();
  });

  it('decides a dialog as the ribbon decides the command that opens it', async () => {
    const sheet = await mountSheet({ policy: viewerPolicy() });
    expect(sheet.dialogs.canOpen('format')).toBe(false);
    expect(sheet.dialogs.canOpen('goTo')).toBe(true);
    expect(sheet.dialogs.canOpen('findReplace')).toBe(true);
    expectFailure(() => sheet.dialogs.open('format'), 'policy-denied');
  });

  it('opens the Find and Replace dialog on the Mac, where Find itself is the floating panel', async () => {
    const sheet = await mountSheet({ ui: { platform: 'mac' } });
    sheet.dialogs.open('findReplace');
    expect(sheet.host.querySelector<HTMLElement>('.fc-find')?.hidden).toBe(false);
    expect(sheet.host.querySelector('.fc-findpanel:not([hidden])')).toBeNull();
  });

  it('refuses dialogs the protected sheet refuses, as the ribbon and shortcuts do', async () => {
    const sheet = await mountSheet();
    expect(sheet.dialogs.canOpen('pivotTable')).toBe(true);
    expect(sheet.dialogs.canOpen('hyperlink')).toBe(true);
    await sheet.workbook.sheet(0).protect();
    expect(sheet.dialogs.canOpen('pivotTable')).toBe(false);
    expect(sheet.dialogs.canOpen('hyperlink')).toBe(false);
    expectFailure(() => sheet.dialogs.open('pivotTable'), 'protected');
    expectFailure(() => sheet.dialogs.open('hyperlink'), 'protected');
    await sheet.workbook.sheet(0).unprotect();
    expect(sheet.dialogs.canOpen('pivotTable')).toBe(true);
    expect(sheet.dialogs.canOpen('hyperlink')).toBe(true);
  });

  it('asks the policy about the dialogs that lead straight to an edit', async () => {
    const denied = await mountSheet({ policy: viewerPolicy() });
    expect(denied.dialogs.canOpen('cfRules')).toBe(false);
    expect(denied.dialogs.canOpen('filterDropdown')).toBe(false);
    expect(denied.dialogs.canOpen('pivotTable')).toBe(false);
    expect(denied.dialogs.canOpen('watchWindow')).toBe(true);
    expectFailure(() => denied.dialogs.open('cfRules'), 'policy-denied');
    const allowed = await mountSheet({
      policy: {
        defaultOperation: 'deny',
        operations: { format: true, filter: true, pivot: true },
      },
    });
    expect(allowed.dialogs.canOpen('cfRules')).toBe(true);
    expect(allowed.dialogs.canOpen('filterDropdown')).toBe(true);
    expect(allowed.dialogs.canOpen('pivotTable')).toBe(true);
  });

  const PAIRWISE: ReadonlyArray<
    readonly [
      'minimal' | 'standard' | 'full',
      'none' | 'viewer' | 'fixedForm',
      'auto' | 'fixed',
      'none' | 'ribbon',
      'paper' | 'ink' | 'contrast',
      'en' | 'ja',
    ]
  > = [
    ['standard', 'fixedForm', 'auto', 'ribbon', 'paper', 'ja'],
    ['full', 'viewer', 'fixed', 'ribbon', 'contrast', 'en'],
    ['full', 'none', 'auto', 'none', 'ink', 'ja'],
    ['minimal', 'viewer', 'auto', 'none', 'contrast', 'ja'],
    ['minimal', 'fixedForm', 'fixed', 'none', 'ink', 'en'],
    ['standard', 'none', 'fixed', 'none', 'paper', 'en'],
    ['minimal', 'none', 'fixed', 'ribbon', 'contrast', 'ja'],
    ['standard', 'viewer', 'fixed', 'ribbon', 'ink', 'en'],
    ['full', 'none', 'auto', 'none', 'paper', 'en'],
    ['standard', 'fixedForm', 'fixed', 'ribbon', 'contrast', 'ja'],
    ['minimal', 'fixedForm', 'fixed', 'ribbon', 'paper', 'ja'],
    ['full', 'fixedForm', 'fixed', 'none', 'contrast', 'ja'],
    ['minimal', 'viewer', 'fixed', 'ribbon', 'paper', 'en'],
  ];

  it.each(PAIRWISE)(
    'applies profile=%s policy=%s viewport=%s toolbar=%s theme=%s locale=%s',
    async (profile, policy, viewport, toolbar, theme, locale) => {
      const sheet = await mountSheet();
      const patch: SpreadsheetPatch = {
        ui: { profile },
        policy:
          policy === 'viewer'
            ? viewerPolicy()
            : policy === 'fixedForm'
              ? fixedFormPolicy({ ranges: ['A1:B2'] })
              : null,
        viewport: viewport === 'fixed' ? { mode: 'fixed', range: 'A1:D10' } : { mode: 'auto' },
        toolbar: toolbar === 'ribbon' ? ribbon() : null,
        theme,
        locale,
      };
      sheet.update(patch);
      expect(sheet.options.theme).toBe(theme);
      expect(sheet.options.locale).toBe(locale);
      expect(sheet.i18n.locale).toBe(locale);
      expect(sheet.viewport.options.mode).toBe(viewport);
      expect(sheet.toolbar === null).toBe(toolbar === 'none');
      expect(sheet.commands.can('insertRows')).toBe(policy === 'none');
    },
  );
});

describe('spreadsheet: events', () => {
  it('carries the origin on cell and change events', async () => {
    const sheet = await mountSheet();
    const cells = vi.fn();
    const changes = vi.fn();
    sheet.on('cell', cells);
    sheet.on('change', changes);
    sheet.applyChanges([{ at: 'A1', input: '5' }], { history: 'record', origin: 'host:import' });
    expect(cells).toHaveBeenCalledWith(
      expect.objectContaining({
        sheet: 0,
        at: { row: 0, col: 0 },
        value: { kind: ValueKind.Number, number: 5 },
        origin: 'host:import',
      }),
    );
    expect(changes).toHaveBeenCalledTimes(1);
  });

  it('i18n announces a locale change on its own object', async () => {
    const sheet = await mountSheet();
    const changes = vi.fn();
    sheet.i18n.on('change', changes);
    sheet.update({ locale: 'ja' });
    expect(changes).toHaveBeenCalledTimes(1);
    expect(sheet.i18n.locale).toBe('ja');
  });
});

describe('spreadsheet: ownership', () => {
  it('update({ workbook }) swaps in a caller-owned workbook and disposes one the instance created', async () => {
    const sheet = await mountSheet();
    const created = sheet.workbook;
    const next = await Workbook.createDefault();
    live.push(next);
    const swapped = new Promise((resolve) => sheet.on('workbook', resolve));
    sheet.update({ workbook: next });
    expect(sheet.workbook).toBe(created);
    expect(await swapped).toEqual({ workbook: next });
    expect(sheet.workbook).toBe(next);
    expect(created.disposed).toBe(true);
    sheet.dispose();
    expect(next.disposed).toBe(false);
  });

  it('update({ workbook }) keeps the current workbook when the mount cannot switch', async () => {
    const created = await Workbook.createDefault();
    created.addSheet('Input');
    live.push(created);
    const sheet = await mountSheet({
      workbook: created,
      viewport: { mode: 'fixed', range: 'Input!A1:B2' },
    });
    const next = await Workbook.createDefault();
    live.push(next);
    const swaps = vi.fn();
    sheet.on('workbook', swaps);
    const failed = new Promise((resolve) => sheet.on('error', resolve));

    sheet.update({ workbook: next });

    expect(await failed).toMatchObject({ source: 'workbook', error: expect.any(Error) });
    expect(swaps).not.toHaveBeenCalled();
    expect(sheet.workbook).toBe(created);
    expect(sheet.options.workbook).toBe(created);
    expect(next.disposed).toBe(false);
    // The refused workbook is free again for another spreadsheet.
    const other = await mountSheet({ workbook: next });
    expect(other.workbook).toBe(next);
  });
});

describe('spreadsheet: facade write while mounted', () => {
  it('a table and a cell format written through the facade reach the UI state', async () => {
    const sheet = await mountSheet();
    const s = sheet.workbook.sheet(0);
    s.setText('A1', 'Item');
    s.setText('B1', 'Qty');
    s.addTable({ range: 'A1:B3', name: 'Stock' });
    s.updateCellFormat('B2:B3', { numberFormat: '0.00' });

    // The UI renders from its own state; read that state through the internal seam tests use.
    const { store } = spreadsheetInternals(sheet);
    const state = store.getState();
    expect(state.tables.tables.map((t) => t.name)).toEqual(['Stock']);
    expect(state.format.formats.get('0:1:1')?.numFmt).toBeDefined();

    s.setNumber('B2', 3);
    sheet.history.undo();
    expect(s.getTypedValue('B2').kind).toBe(ValueKind.Blank);
  });
});

describe('spreadsheet: the cell selection leaves a selected object', () => {
  const SELECTED_FRAME = '.fc-chart--selected, .fc-illustration--selected';

  const mountWithObjects = async () => {
    const host = makeHost();
    const sheet = await mount(host, { locale: 'en' });
    live.push(sheet);
    const s = sheet.workbook.sheet(0);
    s.setValues('A1', [
      ['Region', 'Amount'],
      ['East', 10],
      ['West', 20],
    ]);
    s.addChart({ type: ChartPlotType.Bar, range: 'B1:B3' });
    s.addShape({ text: 'x', anchor: { fromRow: 8, fromCol: 4, toRow: 10, toCol: 6 } });
    await new Promise((resolve) => setTimeout(resolve, 0));
    return { host, sheet, store: spreadsheetInternals(sheet).store };
  };

  const objectPanel = (host: HTMLElement, selector: string): HTMLElement => {
    const panel = host.querySelector<HTMLElement>(selector);
    if (!panel) throw new Error(`No ${selector}.`);
    return panel;
  };

  const ENTRIES: ReadonlyArray<readonly [string, (sheet: SpreadsheetInstance) => void]> = [
    ['selection.set', (sheet) => sheet.selection.set('A1:B3')],
    ['selection.extend', (sheet) => sheet.selection.extend('B3')],
    ['viewport.scrollTo', (sheet) => sheet.viewport.scrollTo('A1')],
  ];

  it.each(ENTRIES)(
    '%s releases a selected chart or shape, which can be selected again',
    async (_, select) => {
      for (const [selector, idKey] of [
        ['.fc-chart', 'chartId'],
        ['.fc-illustration', 'illustrationId'],
      ] as const) {
        const { host, sheet, store } = await mountWithObjects();
        objectPanel(host, selector).focus();
        expect(store.getState().ui.selectedObject).not.toBeNull();
        expect(host.querySelector(SELECTED_FRAME)).not.toBeNull();

        select(sheet);
        expect(store.getState().ui.selectedObject).toBeNull();
        expect(host.querySelector(SELECTED_FRAME)).toBeNull();

        const panel = objectPanel(host, selector);
        panel.focus();
        expect(store.getState().ui.selectedObject?.id).toBe(panel.dataset[idKey]);
        expect(host.querySelector(SELECTED_FRAME)).toBe(objectPanel(host, selector));
      }
    },
  );

  it('offers Quick Analysis for a range set while a chart was selected', async () => {
    const { host, sheet } = await mountWithObjects();
    objectPanel(host, '.fc-chart').focus();
    expect(host.querySelector('.fc-quick__button:not([hidden])')).toBeNull();
    sheet.selection.set('A1:B3');
    expect(host.querySelector('.fc-quick__button:not([hidden])')).not.toBeNull();
  });
});
