import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { History } from '../../../../src/commands/history.js';
import { WORKBOOK_THEME_PRESETS } from '../../../../src/engine/workbook-theme-presets.js';
import { en } from '../../../../src/i18n/strings.js';
import { createCellsDropdownDefaults } from '../../../../src/mount/dynamic-dropdown-defaults/cells.js';
import { createPageLayoutDropdownDefaults } from '../../../../src/mount/dynamic-dropdown-defaults/page-layout.js';
import type { SpreadsheetInstance } from '../../../../src/mount/types.js';
import { createSpreadsheetStore, mutators } from '../../../../src/store/store.js';

const menuOf = (attr: string, actions: readonly string[]): HTMLElement => {
  const menu = document.createElement('div');
  for (const action of actions) {
    const button = document.createElement('button');
    button.dataset[attr] = action;
    menu.append(button);
  }
  return menu;
};

const button = (menu: HTMLElement, selector: string): HTMLButtonElement => {
  const found = menu.querySelector<HTMLButtonElement>(selector);
  if (!found) throw new Error(`${selector} not rendered`);
  return found;
};

const presetTheme = (id: 'office' | 'gray', source = 0) => ({
  ...WORKBOOK_THEME_PRESETS[id],
  colors: [...WORKBOOK_THEME_PRESETS[id].colors],
  source,
});

describe('page layout menu state', () => {
  let capabilities: { workbookTheme: boolean };
  let theme: ReturnType<typeof presetTheme> | null;
  let instance: SpreadsheetInstance;
  const themeMenu = () => menuOf('workbookThemeAction', ['office', 'gray']);

  beforeEach(() => {
    capabilities = { workbookTheme: true };
    theme = presetTheme('gray');
    instance = {
      host: document.createElement('div'),
      store: createSpreadsheetStore(),
      history: new History(),
      workbook: { capabilities, getTheme: () => theme },
      i18n: { strings: en },
    } as unknown as SpreadsheetInstance;
  });

  afterEach(() => {
    document.body.replaceChildren();
  });

  const refreshTheme = () => {
    const menu = themeMenu();
    createPageLayoutDropdownDefaults(instance).updatePageThemeMenu?.(menu);
    return menu;
  };

  it('marks the preset the workbook theme matches as the checked tile', () => {
    const menu = refreshTheme();
    const office = button(menu, '[data-workbook-theme-action="office"]');
    const gray = button(menu, '[data-workbook-theme-action="gray"]');
    expect(gray.getAttribute('aria-checked')).toBe('true');
    expect(gray.getAttribute('aria-disabled')).toBe('false');
    expect(office.getAttribute('aria-checked')).toBe('false');
    expect(office.getAttribute('role')).toBe('menuitemradio');
  });

  it.each([
    ['the engine cannot expose a theme', () => (capabilities.workbookTheme = false)],
    ['the theme is unavailable', () => (theme = null)],
    [
      'the theme came from a source that cannot be replaced',
      () => (theme = presetTheme('gray', 2)),
    ],
    ['a sheet is protected', () => mutators.setSheetProtected(instance.store, 0, true)],
  ])('disables every workbook theme tile when %s', (_name, arrange) => {
    arrange();
    const menu = refreshTheme();
    for (const tile of menu.querySelectorAll<HTMLButtonElement>('[data-workbook-theme-action]')) {
      expect(tile.getAttribute('aria-disabled')).toBe('true');
      expect(tile.getAttribute('aria-checked')).toBe('false');
      expect(tile.title).toContain(en.ribbonMenu.themeWorkbookUnavailable);
    }
  });
});

describe('page breaks menu insert availability', () => {
  const states = (row: number, col: number) => {
    const instance = {
      host: document.createElement('div'),
      store: createSpreadsheetStore(),
      history: new History(),
      i18n: { strings: en },
    } as unknown as SpreadsheetInstance;
    mutators.setRange(instance.store, { sheet: 0, r0: row, c0: col, r1: row, c1: col });
    const menu = menuOf('pageBreakAction', ['insert', 'insert-row', 'insert-col']);
    createPageLayoutDropdownDefaults(instance).updatePageBreaksMenu?.(menu);
    const disabled = (action: string) =>
      button(menu, `[data-page-break-action="${action}"]`).getAttribute('aria-disabled');
    return { insert: disabled('insert'), row: disabled('insert-row'), col: disabled('insert-col') };
  };

  it('refuses a break at the sheet origin', () => {
    expect(states(0, 0)).toEqual({ insert: 'true', row: 'true', col: 'true' });
  });

  it('allows a column break from the first row, and a row break from the first column', () => {
    expect(states(0, 3)).toEqual({ insert: 'false', row: 'true', col: 'false' });
    expect(states(4, 0)).toEqual({ insert: 'false', row: 'false', col: 'true' });
  });
});

describe('format cells menu sheet actions', () => {
  const run = (opts: { sheets: number; mac?: boolean }) => {
    const host = document.createElement('div');
    if (opts.mac) host.dataset.fcPlatform = 'mac';
    const instance = {
      host,
      store: createSpreadsheetStore(),
      history: new History(),
      workbook: { sheetCount: opts.sheets, capabilities: { sheetMutate: true } },
      i18n: { strings: en },
    } as unknown as SpreadsheetInstance;
    const menu = menuOf('cellFormat', ['default-width', 'hide-sheet', 'unhide-sheet']);
    createCellsDropdownDefaults(instance, {
      projectFormatToolbar: () => {},
      refreshCells: () => {},
      renderSheetTabs: () => {},
    } as never).updateFormatCellsMenu?.(menu);
    return (action: string) => button(menu, `[data-cell-format="${action}"]`);
  };

  it('always disables default width and names the generic disabled reason', () => {
    const item = run({ sheets: 3 })('default-width');
    expect(item.getAttribute('aria-disabled')).toBe('true');
    expect(item.title).toContain(en.ribbon.disabled);
  });

  it('refuses to hide the only visible sheet, but not on the Mac profile', () => {
    const generic = run({ sheets: 1 })('hide-sheet');
    expect(generic.getAttribute('aria-disabled')).toBe('true');
    expect(generic.title).toContain(en.ribbonMenu.sheetHideRequiresVisibleSheet);
    expect(run({ sheets: 1, mac: true })('hide-sheet').getAttribute('aria-disabled')).toBe('false');
    expect(run({ sheets: 2 })('hide-sheet').getAttribute('aria-disabled')).toBe('false');
  });

  it('refuses to unhide when no sheet is hidden', () => {
    const item = run({ sheets: 3 })('unhide-sheet');
    expect(item.getAttribute('aria-disabled')).toBe('true');
    expect(item.title).toContain(en.ribbonMenu.sheetUnhideRequiresHiddenSheet);
  });
});
