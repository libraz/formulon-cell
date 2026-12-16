import { afterEach, describe, expect, it } from 'vitest';
import { addrKey } from '../../../../src/engine/address.js';
import { dictionaries } from '../../../../src/i18n/strings.js';
import type { SpreadsheetInstance } from '../../../../src/mount/types.js';
import { createSelectColorRibbon } from '../../../../src/toolbar/ribbon/select-color.js';
import { buildRibbonModel } from '../../../../src/toolbar/ribbon-model.js';

const cleanups: Array<() => void> = [];
afterEach(async () => {
  // Let the deferred outside-press listener install before closing the pickers.
  await new Promise<void>((resolve) => setTimeout(resolve, 0));
  for (const cleanup of cleanups.splice(0)) cleanup();
});

const command = (id: string) => {
  const found = buildRibbonModel('en')
    .find((tab) => tab.id === 'home')
    ?.groups.flatMap((group) => group.commands)
    .find((c) => c.id === id);
  if (!found) throw new Error(`${id} unavailable`);
  return found;
};

const active = { sheet: 0, row: 2, col: 3 };

/** The slice of an instance the number-format sampler reads. */
const fakeInst = (value: { kind: string; value?: unknown } | null): SpreadsheetInstance =>
  ({
    store: {
      getState: () => ({
        selection: { active },
        data: { cells: new Map(value ? [[addrKey(active), { value }]] : []) },
      }),
    },
    i18n: { locale: 'en-US' },
  }) as unknown as SpreadsheetInstance;

const ribbonFor = (inst: SpreadsheetInstance | null, current = 'general') => {
  const ribbon = createSelectColorRibbon({
    ribbonLang: 'en',
    ribbonText: dictionaries.en.ribbon,
    pageScaleText: { automatic: 'Automatic', page: 'Page', pages: 'Pages' },
    getInst: () => inst,
    currentRibbonControlValue: () => current,
    applyRibbonControl: () => {},
    shouldShowFontOption: () => true,
    createRibbonIcon: () => null,
  });
  cleanups.push(() => ribbon.closeOpenRibbonDropdowns());
  return ribbon;
};

const mountControl = (el: HTMLElement): HTMLButtonElement => {
  document.body.append(el);
  cleanups.push(() => el.remove());
  const trigger = el.querySelector<HTMLButtonElement>('.fc-tb__rb-dd__btn, .fc-tb__rb-color__btn');
  if (!trigger) throw new Error('trigger unavailable');
  return trigger;
};

const rowDetail = (el: HTMLElement, value: string): string | null =>
  el.querySelector(`[role="option"][data-value="${value}"] .fc-tb__rb-dd__numfmt-subtitle`)
    ?.textContent ?? null;

describe('number format dropdown subtitles', () => {
  const open = (inst: SpreadsheetInstance | null) => {
    const ribbon = ribbonFor(inst);
    const el = ribbon.createRibbonSelect(command('numberFormat'));
    mountControl(el).click();
    return el;
  };

  it('labels only the General row when there is no instance', () => {
    const el = open(null);
    expect(rowDetail(el, 'general')).toBe(dictionaries.en.ribbon.numberFormatNoSpecific);
    expect(rowDetail(el, 'fixed')).toBeNull();
    expect(el.querySelector('[data-value="fixed"] .fc-tb__rb-dd__label')?.textContent).toBe(
      dictionaries.en.ribbon.fixedNumber,
    );
  });

  it('shows the active number under each format row', () => {
    const el = open(fakeInst({ kind: 'number', value: 1234.5 }));
    expect(rowDetail(el, 'fixed')).toBe('1234.50');
    expect(rowDetail(el, 'percent')).toBe('123450.00%');
    expect(rowDetail(el, 'scientific')).toBe('1.23E+03');
    expect(rowDetail(el, 'general')).toBe(dictionaries.en.ribbon.numberFormatNoSpecific);
    // "More formats" has no sample, so it keeps the plain label layout.
    expect(rowDetail(el, 'more')).toBeNull();
  });

  it.each([
    ['text cell', { kind: 'text', value: 'abc' }],
    ['empty cell', null],
  ])('shows no sample for a %s', (_name, value) => {
    const el = open(fakeInst(value));
    expect(rowDetail(el, 'fixed')).toBeNull();
    expect(rowDetail(el, 'general')).toBe(dictionaries.en.ribbon.numberFormatNoSpecific);
  });
});

describe('closeOpenRibbonDropdowns', () => {
  it('closes every open select and colour picker except the one named', () => {
    const ribbon = ribbonFor(null, '11');
    const a = ribbon.createRibbonSelect(command('fontSize'));
    const b = ribbon.createRibbonSelect(command('fontSize'));
    const color = ribbon.createRibbonColor(command('fontColor'));
    const triggerA = mountControl(a);
    const triggerB = mountControl(b);
    const triggerC = mountControl(color);
    triggerA.click();
    triggerC.click();
    // Opening B closes A (select) and the colour picker.
    triggerB.click();
    expect(a.classList.contains('fc-tb__rb-dd--open')).toBe(false);
    expect(triggerA.getAttribute('aria-expanded')).toBe('false');
    expect(a.querySelector('.fc-tb__rb-dd__list')).toBeNull();
    expect(color.classList.contains('fc-tb__rb-color--open')).toBe(false);
    expect(color.querySelector('.fc-tb__color-flyout')).toBeNull();
    expect(b.classList.contains('fc-tb__rb-dd--open')).toBe(true);

    // A select named as the exception survives the sweep too.
    ribbon.closeOpenRibbonDropdowns(b);
    expect(b.classList.contains('fc-tb__rb-dd--open')).toBe(true);

    // Opening the colour picker closes B.
    triggerC.click();
    expect(b.classList.contains('fc-tb__rb-dd--open')).toBe(false);
    expect(color.classList.contains('fc-tb__rb-color--open')).toBe(true);
    // An explicit exception survives the sweep.
    ribbon.closeOpenRibbonDropdowns(color);
    expect(color.classList.contains('fc-tb__rb-color--open')).toBe(true);
    ribbon.closeOpenRibbonDropdowns();
    expect(color.classList.contains('fc-tb__rb-color--open')).toBe(false);
  });
});

describe('trigger keyboard handling', () => {
  const press = (trigger: HTMLElement, k: string): KeyboardEvent => {
    const event = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true });
    trigger.dispatchEvent(event);
    return event;
  };

  it.each([
    ['select', 'fontSize', 'fc-tb__rb-dd--open', '.fc-tb__rb-dd__list'],
    ['colour', 'fontColor', 'fc-tb__rb-color--open', '.fc-tb__color-flyout'],
  ] as const)(
    'opens the %s popup on ArrowDown, Enter and Space, and closes on Escape',
    (_n, id, openClass, popup) => {
      const ribbon = ribbonFor(null, id === 'fontSize' ? '11' : '#000000');
      const el =
        id === 'fontSize'
          ? ribbon.createRibbonSelect(command(id))
          : ribbon.createRibbonColor(command(id));
      const trigger = mountControl(el);
      for (const k of ['ArrowDown', 'Enter', ' ']) {
        ribbon.closeOpenRibbonDropdowns();
        expect(el.querySelector(popup)).toBeNull();
        const event = press(trigger, k);
        expect(event.defaultPrevented).toBe(true);
        expect(el.classList.contains(openClass)).toBe(true);
        expect(el.querySelector(popup)).not.toBeNull();
      }
      const escaped = press(trigger, 'Escape');
      expect(escaped.defaultPrevented).toBe(true);
      expect(el.classList.contains(openClass)).toBe(false);
      expect(el.querySelector(popup)).toBeNull();
      // Unrelated keys neither open nor swallow the event.
      const other = press(trigger, 'a');
      expect(other.defaultPrevented).toBe(false);
      expect(el.classList.contains(openClass)).toBe(false);
    },
  );
});
