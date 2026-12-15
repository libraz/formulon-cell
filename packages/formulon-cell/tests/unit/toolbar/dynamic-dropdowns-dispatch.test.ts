import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  createDynamicDropdowns,
  type DynamicDropdownsApi,
  type DynamicDropdownsCtx,
} from '../../../src/toolbar/ribbon/dynamic-dropdowns.js';

type Spy = ReturnType<typeof vi.fn>;

/** A ctx whose every hook is a spy created on first use. */
const spyCtx = (): DynamicDropdownsCtx & Record<string, Spy> => {
  const hooks: Record<string, Spy> = {};
  return new Proxy(hooks, {
    get: (target, key: string) => {
      target[key] ??= vi.fn();
      return target[key];
    },
  }) as unknown as DynamicDropdownsCtx & Record<string, Spy>;
};

const clickOn = (api: DynamicDropdownsApi, target: Element): boolean => {
  const event = new MouseEvent('click', { bubbles: true, cancelable: true });
  Object.defineProperty(event, 'target', { value: target });
  return api.dynamicRibbonDropdownClick(event);
};

describe('dynamic ribbon dropdown dispatch', () => {
  let ctx: ReturnType<typeof spyCtx>;
  let api: DynamicDropdownsApi;
  let menu: HTMLDivElement;

  const menuButton = (attr: string, value: string): HTMLButtonElement => {
    const button = document.createElement('button');
    button.setAttribute(`data-${attr}`, value);
    menu.appendChild(button);
    return button;
  };

  beforeEach(() => {
    ctx = spyCtx();
    api = createDynamicDropdowns(ctx);
    menu = document.createElement('div');
    menu.id = 'menu-copy';
    menu.className = 'fc-tb__menu';
    document.body.appendChild(menu);
  });

  afterEach(() => {
    document.body.replaceChildren();
  });

  it.each([
    ['copy-action', 'picture', 'applyCopyAction'],
    ['phonetic-action', 'settings', 'applyPhoneticAction'],
    ['wrap-action', 'shrinkToFit', 'applyWrapAction'],
    ['arrange-action', 'bringToFront', 'applyArrangeAction'],
    ['comment-action', 'new-note', 'applyReviewCommentAction'],
    ['currency-footer', 'more', 'openCurrencyFooterAction'],
  ])('routes data-%s="%s" to ctx.%s and hides the menu', (attr, value, hook) => {
    menu.hidden = false;
    expect(clickOn(api, menuButton(attr, value))).toBe(true);
    expect(ctx[hook as string]).toHaveBeenCalledOnce();
    expect(ctx[hook as string]).toHaveBeenCalledWith(value);
    expect(menu.hidden).toBe(true);
  });

  it('applies a workbook theme preset and returns focus to the sheet', () => {
    expect(clickOn(api, menuButton('workbook-theme-action', 'office'))).toBe(true);
    expect(ctx.applyWorkbookTheme).toHaveBeenCalledWith('office');
    expect(ctx.focusSheet).toHaveBeenCalledOnce();
  });

  it('routes the custom delimiter to the custom text-to-columns prompt', () => {
    expect(clickOn(api, menuButton('text-to-columns-delimiter', 'custom'))).toBe(true);
    expect(ctx.splitTextToColumnsCustom).toHaveBeenCalledOnce();
    expect(ctx.splitTextToColumns).not.toHaveBeenCalled();
  });

  it('maps the tab delimiter escape to a tab character', () => {
    expect(clickOn(api, menuButton('text-to-columns-delimiter', '\\t'))).toBe(true);
    expect(ctx.splitTextToColumns).toHaveBeenCalledWith('\t');
  });

  it('does not run a handler for a disabled entry', () => {
    const button = menuButton('copy-action', 'picture');
    button.disabled = true;
    expect(clickOn(api, button)).toBe(true);
    expect(ctx.applyCopyAction).not.toHaveBeenCalled();
  });

  it('opens the conditional-formatting submenu panel on hover', () => {
    menu.id = 'menu-conditional';
    menu.hidden = false;
    const trigger = document.createElement('button');
    trigger.dataset.cfSubmenu = 'highlight';
    const panel = document.createElement('div');
    panel.dataset.cfPanel = 'highlight';
    panel.hidden = true;
    menu.append(trigger, panel);

    const event = new MouseEvent('mouseover', { bubbles: true });
    Object.defineProperty(event, 'target', { value: trigger });
    expect(api.dynamicRibbonDropdownHover(event)).toBe(true);
    expect(panel.hidden).toBe(false);
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
    expect(trigger.classList.contains('fc-tb__menu-item--active')).toBe(true);
  });

  it('opens the conditional-formatting submenu panel on click without closing the menu', () => {
    menu.id = 'menu-conditional';
    menu.hidden = false;
    const trigger = document.createElement('button');
    trigger.dataset.cfSubmenu = 'topbottom';
    const panel = document.createElement('div');
    panel.dataset.cfPanel = 'topbottom';
    panel.hidden = true;
    menu.append(trigger, panel);

    expect(clickOn(api, trigger)).toBe(true);
    expect(panel.hidden).toBe(false);
    expect(menu.hidden).toBe(false);
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
  });
});
