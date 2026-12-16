import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Spreadsheet } from '../../../../src/mount.js';
import { type MountedStubSheet, mountStubSheet } from '../../../test-utils/mount.js';
import { scaledTimeout } from '../../../timeouts.js';
import { stubHelpers } from './fixtures.js';

vi.setConfig({ testTimeout: scaledTimeout(20_000) });

describe('Spreadsheet.mountToolbar', () => {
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

  it('keeps the display-mode API working on both profiles, with the toggle on default only', () => {
    for (const platform of ['mac', 'default'] as const) {
      const tb = Spreadsheet.mountToolbar(host, sheet.instance, {
        helpers: stubHelpers(),
        platform,
      });
      expect(!!host.querySelector('.fc-tb__ribbon-display')).toBe(platform === 'default');
      expect(!!host.querySelector('[data-ribbon-toggle]')).toBe(platform === 'default');
      for (const mode of ['singleLine', 'autoHide', 'tabsOnly', 'full'] as const) {
        tb.setDisplayMode(mode);
        expect(tb.getDisplayMode()).toBe(mode);
        expect(host.querySelector(`.fc-tb__ribbon-shell--${mode}`)).toBeTruthy();
      }
      tb.setCollapsed(true);
      expect(tb.getDisplayMode()).toBe('tabsOnly');
      tb.dispose();
    }
  });
});
