import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createBorderMenu } from '../../../src/toolbar/ribbon/border-menu.js';
import {
  createDynamicDropdowns,
  type DynamicDropdownsApi,
  type DynamicDropdownsCtx,
} from '../../../src/toolbar/ribbon/dynamic-dropdowns.js';

const spyCtx = (): DynamicDropdownsCtx =>
  new Proxy({} as Record<string, unknown>, {
    get: (target, key: string) => {
      target[key] ??= vi.fn();
      return target[key];
    },
  }) as unknown as DynamicDropdownsCtx;

describe('dynamic ribbon dropdown open and close tracking', () => {
  let api: DynamicDropdownsApi;
  const mount = (command: string, menuId: string) => {
    const button = document.createElement('button');
    button.dataset.ribbonCommand = command;
    const menu = document.createElement('div');
    menu.id = menuId;
    menu.className = 'fc-tb__menu';
    menu.hidden = true;
    menu.append(document.createElement('button'));
    document.body.append(button, menu);
    return { button, menu, spec: { command, menuId } };
  };

  beforeEach(() => {
    api = createDynamicDropdowns(spyCtx());
  });
  afterEach(() => {
    document.body.replaceChildren();
  });

  it('closes the previously opened dropdown when another one opens', () => {
    const copy = mount('copy', 'menu-copy');
    const paste = mount('paste', 'menu-paste');
    api.openDynamicRibbonDropdown(copy.spec, copy.button);
    expect(copy.menu.hidden).toBe(false);
    expect(copy.button.getAttribute('aria-expanded')).toBe('true');

    api.openDynamicRibbonDropdown(paste.spec, paste.button);
    expect(copy.menu.hidden).toBe(true);
    expect(copy.button.getAttribute('aria-expanded')).toBe('false');
    expect(paste.menu.hidden).toBe(false);
  });

  it('closes every open dropdown on a pointer press outside them', () => {
    const copy = mount('copy', 'menu-copy');
    api.openDynamicRibbonDropdown(copy.spec, copy.button);
    const outside = document.createElement('div');
    document.body.append(outside);
    const press = new MouseEvent('mousedown', { bubbles: true });
    Object.defineProperty(press, 'target', { value: outside });
    expect(api.dynamicRibbonDropdownPointerDown(press)).toBe(true);
    expect(copy.menu.hidden).toBe(true);
    expect(copy.button.getAttribute('aria-expanded')).toBe('false');
  });

  it('closes the open dropdown when focus moves to an unrelated control', () => {
    const copy = mount('copy', 'menu-copy');
    const other = document.createElement('input');
    document.body.append(other);
    api.openDynamicRibbonDropdown(copy.spec, copy.button);
    const focus = new FocusEvent('focusin', { bubbles: true });
    Object.defineProperty(focus, 'target', { value: other });
    expect(api.dynamicRibbonDropdownFocusIn(focus)).toBe(true);
    expect(copy.menu.hidden).toBe(true);
    // Nothing is open any more, so a second focus move is left alone.
    expect(api.dynamicRibbonDropdownFocusIn(focus)).toBe(false);
  });
});

describe('border menu closing and keyboard', () => {
  const ctx = () => ({
    getInst: () => null,
    sheetEl: document.createElement('div'),
    getSelectedBorderStyle: () => 'thin' as const,
    setSelectedBorderStyle: () => {},
    getSelectedBorderColor: () => '#000000',
    applyRibbonFormat: () => {},
  });
  afterEach(() => {
    document.body.replaceChildren();
  });

  it('hides the menu and returns focus to the Borders button when asked to', () => {
    const btn = document.createElement('button');
    btn.id = 'btn-borders';
    btn.setAttribute('aria-expanded', 'true');
    const menu = document.createElement('div');
    menu.id = 'menu-borders';
    document.body.append(btn, menu);
    const api = createBorderMenu(ctx());
    api.closeBorderMenu();
    expect(menu.hidden).toBe(true);
    expect(btn.getAttribute('aria-expanded')).toBe('false');
    expect(document.activeElement).not.toBe(btn);
    menu.hidden = false;
    api.closeBorderMenu(true);
    expect(menu.hidden).toBe(true);
    expect(document.activeElement).toBe(btn);
    api.detach();
  });

  it('closes the menu on Escape typed inside it', () => {
    const btn = document.createElement('button');
    btn.id = 'btn-borders';
    const menu = document.createElement('div');
    menu.id = 'menu-borders';
    const item = document.createElement('button');
    item.className = 'fc-tb__menu-item';
    menu.append(item);
    document.body.append(btn, menu);
    const api = createBorderMenu(ctx());
    item.focus();
    item.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    expect(menu.hidden).toBe(true);
    expect(document.activeElement).toBe(btn);
    api.detach();
  });
});
