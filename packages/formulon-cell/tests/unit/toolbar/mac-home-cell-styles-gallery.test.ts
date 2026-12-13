import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, describe, expect, it } from 'vitest';
import { History } from '../../../src/commands/history.js';
import { addrKey } from '../../../src/engine/address.js';
import type { SpreadsheetInstance } from '../../../src/mount/types.js';
import { createSpreadsheetStore, mutators } from '../../../src/store/store.js';
import { createMacCellStylesGallery } from '../../../src/toolbar/ribbon/mac/home-styles-gallery.js';
import { readCssWithImports } from '../../helpers/css.js';

const build = () => {
  const host = document.createElement('div');
  host.tabIndex = -1;
  document.body.appendChild(host);
  const store = createSpreadsheetStore();
  const history = new History();
  const inst = { host, store, history, workbook: null } as unknown as SpreadsheetInstance;
  const arrow = document.createElement('button');
  arrow.dataset.ribbonCommand = 'cellStyles';
  const menu = document.createElement('div');
  menu.className = 'fc-tb__menu';
  const gallery = createMacCellStylesGallery({
    lang: 'ja',
    getInst: () => inst,
    arrow,
    menu,
  });
  document.body.appendChild(gallery);
  return { gallery, store, arrow, menu };
};

describe('Mac Home cell styles gallery', () => {
  afterEach(() => {
    document.body.replaceChildren();
  });

  it('shows the ten leading styles in two rows of five', () => {
    const { gallery } = build();
    const chips = Array.from(gallery.querySelectorAll<HTMLButtonElement>('[data-cell-style]'));
    expect(chips.map((c) => c.textContent)).toEqual([
      '標準',
      'どちらでもない',
      '悪い',
      '良い',
      'チェック セル',
      'メモ',
      'リンク セル',
      '計算',
      '警告文',
      '出力',
    ]);
    const grid = gallery.querySelector<HTMLElement>('.fc-tb__cellstyle-gallery-grid');
    expect(grid?.style.gridTemplateColumns).toBe('repeat(5, 1fr)');
    expect(chips[0]?.getAttribute('aria-pressed')).toBe('true');
  });

  it('puts the more arrow right after the swatches, followed by the existing menu', () => {
    const { gallery, arrow, menu } = build();
    const grid = gallery.querySelector('.fc-tb__cellstyle-gallery-grid');
    expect(grid?.nextElementSibling).toBe(arrow);
    expect(arrow.nextElementSibling).toBe(menu);
  });

  it('applies the clicked style to the selection', () => {
    const { gallery, store } = build();
    gallery.querySelector<HTMLButtonElement>('[data-cell-style="good"]')?.click();
    const fmt = store.getState().format.formats.get(addrKey({ sheet: 0, row: 0, col: 0 }));
    expect(fmt?.cellStyle).toBeTruthy();
    expect(gallery.querySelector('[data-cell-style="good"]')?.getAttribute('aria-pressed')).toBe(
      'true',
    );
  });
});

describe('Mac Home cell styles gallery subscription', () => {
  const watch = () => {
    const store = createSpreadsheetStore();
    let live = 0;
    const subscribe = store.subscribe.bind(store);
    store.subscribe = ((listener: Parameters<typeof subscribe>[0]) => {
      live += 1;
      const off = subscribe(listener);
      return () => {
        live -= 1;
        off();
      };
    }) as typeof store.subscribe;
    const inst = {
      host: document.createElement('div'),
      store,
      history: new History(),
      workbook: null,
    } as unknown as SpreadsheetInstance;
    const gallery = createMacCellStylesGallery({
      lang: 'ja',
      getInst: () => inst,
      arrow: document.createElement('button'),
      menu: null,
    });
    return { store, gallery, live: () => live };
  };

  afterEach(() => {
    document.body.replaceChildren();
  });

  it('drops the subscription of a strip discarded before any notification', async () => {
    const { live } = watch();
    expect(live()).toBe(1);
    await Promise.resolve();
    expect(live()).toBe(0);
  });

  it('drops the subscription at the first notification after the strip leaves the page', async () => {
    const { store, gallery, live } = watch();
    document.body.appendChild(gallery);
    await Promise.resolve();
    expect(live()).toBe(1);
    gallery.remove();
    mutators.setActive(store, { sheet: 0, row: 1, col: 0 });
    expect(live()).toBe(0);
  });
});

describe('Mac Home cell styles gallery responsive states', () => {
  const root = resolve(dirname(fileURLToPath(import.meta.url)), '../../..');
  const css = readCssWithImports(join(root, 'src/styles/platform-mac.css'));
  const block = css.slice(css.indexOf('/* Mac Home cell styles gallery')).replace(/\s+/g, ' ');
  const rule = (selector: string): string => {
    const at = block.indexOf(selector);
    return at < 0 ? '' : block.slice(block.indexOf('{', at), block.indexOf('}', at));
  };

  it('keeps the strip and its fixed width in the wide ribbon', () => {
    expect(rule('.fc-tb__cellstyle-gallery {')).toContain('width: 430px');
    expect(rule('.fc-tb__cellstyle-gallery-grid {')).toContain('display: grid');
  });

  it('hides the strip when the group condenses and shows the plain button', () => {
    const condensed = '.fc-tb__ribbon-group--condensed';
    expect(rule(`${condensed} .fc-tb__cellstyle-gallery-grid`)).toContain('display: none');
    expect(rule(`${condensed} .fc-tb__cellstyle-gallery {`)).toContain('display: contents');
    expect(rule(`${condensed} .fc-tb__cellstyle-gallery-arrow`)).toContain('background: none');
    // The arrow's icon and label are hidden only outside a condensed group.
    expect(
      rule(
        '.fc-tb__ribbon-group:not(.fc-tb__ribbon-group--condensed) .fc-tb__cellstyle-gallery .fc-tb__cellstyle-gallery-arrow.fc-tb__rb > :is(span, svg)',
      ),
    ).toContain('display: none');
  });
});

describe('Mac Home cell styles gallery teardown', () => {
  it('stops listening to the store once the owner disposes it', async () => {
    const store = createSpreadsheetStore();
    let live = 0;
    const subscribe = store.subscribe.bind(store);
    store.subscribe = ((listener: Parameters<typeof subscribe>[0]) => {
      live += 1;
      const off = subscribe(listener);
      return () => {
        live -= 1;
        off();
      };
    }) as typeof store.subscribe;
    const inst = {
      host: document.createElement('div'),
      store,
      history: new History(),
      workbook: null,
    } as unknown as SpreadsheetInstance;
    const gallery = createMacCellStylesGallery({
      lang: 'ja',
      getInst: () => inst,
      arrow: document.createElement('button'),
      menu: null,
    });
    document.body.appendChild(gallery);
    await Promise.resolve();
    expect(live).toBe(1);
    gallery.dispose();
    expect(live).toBe(0);
    gallery.dispose();
    expect(live).toBe(0);
    gallery.remove();
  });
});
