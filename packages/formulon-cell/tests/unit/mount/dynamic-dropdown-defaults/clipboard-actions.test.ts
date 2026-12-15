import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { en } from '../../../../src/i18n/strings.js';
import { createClipboardDropdownDefaults } from '../../../../src/mount/dynamic-dropdown-defaults/clipboard.js';
import type { SpreadsheetInstance } from '../../../../src/mount/types.js';
import { sheetFocusTarget } from '../../../test-utils/sheet-focus.js';

describe('default clipboard dropdown actions', () => {
  let host: HTMLElement;
  let runShortcut: ReturnType<typeof vi.fn>;
  let instance: SpreadsheetInstance;

  beforeEach(() => {
    host = document.createElement('div');
    host.tabIndex = -1;
    document.body.appendChild(host);
    runShortcut = vi.fn(() => Promise.resolve());
    instance = {
      host,
      clipboard: { runShortcut },
      i18n: { strings: en },
    } as unknown as SpreadsheetInstance;
  });

  afterEach(() => {
    document.body.replaceChildren();
  });

  it('copy runs the host copy shortcut and returns focus to the sheet', async () => {
    const { applyCopyAction } = createClipboardDropdownDefaults(instance);
    await applyCopyAction('copy');
    expect(runShortcut).toHaveBeenCalledWith('copy');
    expect(document.activeElement).toBe(sheetFocusTarget(host));
  });

  it('copy as picture reports the cell-formatting limitation instead of copying', async () => {
    const { applyCopyAction } = createClipboardDropdownDefaults(instance);
    const pending = applyCopyAction('picture');
    const title = (en.ribbonMenu as { copyAsPicture?: string }).copyAsPicture;
    expect(title).toBeTruthy();
    expect(document.body.textContent).toContain(title);
    expect(document.body.textContent).toContain(
      en.workbookObjects.compatibilityDetails.cellFormatting,
    );
    expect(runShortcut).not.toHaveBeenCalled();

    document.querySelector<HTMLButtonElement>('.fc-fmtdlg__btn--primary')?.click();
    await pending;
    expect(runShortcut).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(sheetFocusTarget(host));
  });
});
