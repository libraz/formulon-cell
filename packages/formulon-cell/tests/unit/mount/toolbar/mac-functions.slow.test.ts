import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { WorkbookHandle } from '../../../../src/engine/workbook-handle.js';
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

  it('reprojects More Functions after an actual mounted workbook swap', async () => {
    const first = await WorkbookHandle.createDefault();
    const second = await WorkbookHandle.createDefault();
    const empty = await WorkbookHandle.createDefault();
    const staticFallback = await WorkbookHandle.createDefault();
    expect(first.isStub).toBe(false);
    expect(second.isStub).toBe(false);
    expect(empty.isStub).toBe(false);
    expect(staticFallback.isStub).toBe(false);

    // Default native workbooks expose the same catalog. Keep the handles real
    // and vary only their catalog response so the mounted setWorkbook path is
    // exercised without replacing the projector directly.
    const setCatalog = (workbook: WorkbookHandle, names: readonly string[] | null): void => {
      Object.defineProperty(workbook, 'functionNames', {
        configurable: true,
        value: () => names,
      });
    };
    setCatalog(first, ['COUNTIF']);
    setCatalog(second, ['AVERAGE', 'CUBEVALUE']);
    setCatalog(empty, []);
    setCatalog(staticFallback, null);

    await sheet.instance.setWorkbook(first);
    const tb = Spreadsheet.mountToolbar(host, sheet.instance, {
      platform: 'mac',
      activeTab: 'formulas',
      helpers: stubHelpers(),
    });
    try {
      const panelLeaves = (category: string): string[] =>
        Array.from(
          host.querySelectorAll<HTMLButtonElement>(
            `#menu-mac-formulas-more [data-function-category-panel="${category}"] [data-ribbon-command]`,
          ),
        ).map((button) => button.dataset.ribbonCommand ?? '');

      expect(panelLeaves('statistical')).toContain('mac.function.COUNTIF');
      expect(panelLeaves('statistical')).not.toContain('mac.function.AVERAGE');

      await sheet.instance.setWorkbook(second);
      expect(panelLeaves('statistical')).toContain('mac.function.AVERAGE');
      expect(panelLeaves('statistical')).not.toContain('mac.function.COUNTIF');
      expect(panelLeaves('cube')).toContain('mac.function.CUBEVALUE');

      await sheet.instance.setWorkbook(empty);
      expect(
        host.querySelectorAll('#menu-mac-formulas-more [data-function-category-panel]'),
      ).toHaveLength(6);
      expect(
        host.querySelectorAll(
          '#menu-mac-formulas-more [data-function-category-panel] [data-ribbon-command]',
        ),
      ).toHaveLength(0);

      await sheet.instance.setWorkbook(staticFallback);
      expect(panelLeaves('statistical')).toContain('mac.function.COUNTIF');
      expect(panelLeaves('cube')).toHaveLength(0);
    } finally {
      tb.dispose();
    }
  });
});
