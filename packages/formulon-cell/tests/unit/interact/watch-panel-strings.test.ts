import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { WorkbookHandle } from '../../../src/engine/workbook-handle.js';
import { en } from '../../../src/i18n/strings/en.js';
import { ja } from '../../../src/i18n/strings/ja.js';
import type { Strings } from '../../../src/i18n/strings.js';
import { attachWatchPanel } from '../../../src/interact/watch-panel.js';
import { createSpreadsheetStore, mutators } from '../../../src/store/store.js';

type StringsHandle = ReturnType<typeof attachWatchPanel> & { setStrings(next: Strings): void };

const headerTexts = (root: ParentNode): string[] =>
  [...root.querySelectorAll('thead th:not([data-fc-col="remove"])')].map(
    (th) => th.textContent ?? '',
  );

describe('watch panel strings and focus', () => {
  let wb: WorkbookHandle;
  let host: HTMLElement;

  beforeEach(async () => {
    wb = await WorkbookHandle.createDefault({ preferStub: true });
    host = document.createElement('div');
    document.body.appendChild(host);
  });

  afterEach(() => {
    wb.dispose();
    host.remove();
  });

  it('close without a prior open leaves focus where it is', () => {
    const store = createSpreadsheetStore();
    mutators.setWatchPanelOpen(store, true);
    const handle = attachWatchPanel({ host, store, getWb: () => wb });
    const other = document.createElement('button');
    document.body.appendChild(other);
    other.focus();
    handle.close();
    expect(store.getState().ui.watchPanelOpen).toBe(false);
    expect(document.activeElement).toBe(other);
    other.remove();
    handle.detach();
  });

  it('setStrings relabels the title, buttons, empty state and column headers', () => {
    const store = createSpreadsheetStore();
    const handle = attachWatchPanel({ host, store, getWb: () => wb, strings: en }) as StringsHandle;
    const label = (sel: string) => host.querySelector(sel)?.textContent;
    expect(label('.fc-watch__title')).toBe(en.watchPanel.title);

    handle.setStrings(ja);
    expect(label('.fc-watch__title')).toBe(ja.watchPanel.title);
    expect(label('.fc-watch__btn')).toBe(ja.watchPanel.addWatch);
    const texts = [...host.querySelectorAll('.fc-watch__actions .fc-watch__btn')].map(
      (b) => b.textContent,
    );
    expect(texts).toContain(ja.watchPanel.clearAll);
    expect(host.querySelector('.fc-watch__close')?.getAttribute('aria-label')).toBe(
      ja.watchPanel.close,
    );
    expect(label('.fc-watch__empty')).toBe(ja.watchPanel.empty);
    expect(host.querySelector('.fc-watch')?.getAttribute('aria-label')).toBe(ja.watchPanel.title);
    expect(headerTexts(host)).toEqual([
      ja.watchPanel.bookHeader,
      ja.watchPanel.sheetHeader,
      ja.watchPanel.nameHeader,
      ja.watchPanel.cellHeader,
      ja.watchPanel.valueHeader,
      ja.watchPanel.formulaHeader,
    ]);
    handle.detach();
  });

  it('setStrings relabels the Mac pane tools from the Mac strings', () => {
    const fcHost = document.createElement('div');
    fcHost.className = 'fc-host';
    fcHost.dataset.fcPlatform = 'mac';
    const dock = document.createElement('div');
    dock.className = 'fc-host__taskpane-dock';
    const bottom = document.createElement('div');
    fcHost.append(dock, bottom);
    document.body.appendChild(fcHost);
    const store = createSpreadsheetStore();
    const handle = attachWatchPanel({
      host: bottom,
      store,
      getWb: () => wb,
      strings: en,
    }) as StringsHandle;

    handle.setStrings(ja);
    const tools = [...dock.querySelectorAll<HTMLElement>('.fc-watch__tool')];
    expect(tools.map((b) => b.getAttribute('aria-label'))).toEqual([
      ja.mac.watchWindow.add,
      ja.mac.watchWindow.remove,
    ]);
    expect(dock.querySelector('.fc-watch__title')?.textContent).toBe(ja.mac.watchWindow.title);
    expect(dock.querySelector('.fc-watch__close')?.getAttribute('aria-label')).toBe(
      ja.mac.watchWindow.close,
    );
    expect(headerTexts(dock)[0]).toBe(ja.watchPanel.bookHeader);
    handle.detach();
    fcHost.remove();
  });
});
