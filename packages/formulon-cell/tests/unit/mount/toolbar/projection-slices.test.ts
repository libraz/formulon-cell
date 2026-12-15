import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Spreadsheet } from '../../../../src/mount.js';
import { mutators } from '../../../../src/store/store.js';
import { type MountedStubSheet, mountStubSheet } from '../../../test-utils/mount.js';
import { stubHelpers } from './fixtures.js';

describe('ribbon projection on store changes', () => {
  let sheet: MountedStubSheet;
  let host: HTMLElement;

  beforeEach(async () => {
    sheet = await mountStubSheet({ locale: 'en' });
    host = document.createElement('div');
    document.body.appendChild(host);
  });

  afterEach(() => {
    sheet.dispose();
    host.remove();
  });

  it('re-projects for a slice the ribbon reads and not for one it does not', () => {
    const projected = vi.fn();
    const tb = Spreadsheet.mountToolbar(host, sheet.instance, {
      helpers: stubHelpers(),
      projectFormatToolbar: projected,
    });
    projected.mockClear();

    mutators.addWatch(sheet.instance.store, { sheet: 0, row: 2, col: 2 });
    expect(projected).not.toHaveBeenCalled();

    mutators.setActive(sheet.instance.store, { sheet: 0, row: 3, col: 1 });
    expect(projected).toHaveBeenCalledTimes(1);
    tb.dispose();
  });
});
