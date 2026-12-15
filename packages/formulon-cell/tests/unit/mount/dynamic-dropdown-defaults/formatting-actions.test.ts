import { afterEach, beforeEach, describe, expect, it, type Mock, vi } from 'vitest';
import { History } from '../../../../src/commands/history.js';
import { en } from '../../../../src/i18n/strings.js';
import { createFormattingDropdownDefaults } from '../../../../src/mount/dynamic-dropdown-defaults/formatting.js';
import type { SpreadsheetInstance } from '../../../../src/mount/types.js';
import { directCellFormat } from '../../../../src/store/direct-format.js';
import { createSpreadsheetStore } from '../../../../src/store/store.js';

describe('default formatting dropdown actions', () => {
  let host: HTMLElement;
  let instance: SpreadsheetInstance;
  let env: { refreshCells: Mock<() => void>; focusSheet: Mock<() => void> };
  const capabilities = { phonetic: true, phoneticProperties: true, showPhonetic: true };

  const active = () => {
    const { selection } = instance.store.getState();
    return directCellFormat(instance.store.getState(), selection.active);
  };

  beforeEach(() => {
    host = document.createElement('div');
    document.body.appendChild(host);
    instance = {
      host,
      store: createSpreadsheetStore(),
      history: new History(),
      workbook: { capabilities },
      i18n: { strings: en },
    } as unknown as SpreadsheetInstance;
    env = { refreshCells: vi.fn(), focusSheet: vi.fn() };
  });

  afterEach(() => {
    document.body.replaceChildren();
  });

  it('wrap turns on wrapping and clears shrink-to-fit', () => {
    const { applyWrapAction } = createFormattingDropdownDefaults(instance, env);
    applyWrapAction('shrinkToFit');
    expect(active()).toMatchObject({ shrinkToFit: true, wrap: false });
    applyWrapAction('wrap');
    expect(active()).toMatchObject({ wrap: true, shrinkToFit: false });
  });

  it('phonetic show toggles the guide on the selection and refocuses the sheet', () => {
    const { applyPhoneticAction } = createFormattingDropdownDefaults(instance, env);
    applyPhoneticAction('show');
    expect(active()?.showPhonetic).toBe(true);
    expect(env.focusSheet).toHaveBeenCalledOnce();
    applyPhoneticAction('show');
    expect(active()?.showPhonetic).toBe(false);
  });

  it('phonetic edit opens the reading prompt titled from the ribbon strings', () => {
    const { applyPhoneticAction } = createFormattingDropdownDefaults(instance, env);
    applyPhoneticAction('edit');
    expect(document.body.textContent).toContain(en.ribbon.phoneticDialogTitle);
    expect(env.focusSheet).not.toHaveBeenCalled();
  });

  it('phonetic settings opens the settings dialog titled from the ribbon strings', () => {
    const { applyPhoneticAction } = createFormattingDropdownDefaults(instance, env);
    applyPhoneticAction('settings');
    expect(document.body.textContent).toContain(en.ribbon.phoneticSettings);
  });

  it('ignores an unknown phonetic action', () => {
    const { applyPhoneticAction } = createFormattingDropdownDefaults(instance, env);
    applyPhoneticAction('bogus');
    expect(document.body.textContent).toBe('');
    expect(active()?.showPhonetic).toBeUndefined();
    expect(env.focusSheet).not.toHaveBeenCalled();
  });
});
