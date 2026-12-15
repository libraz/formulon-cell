import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  customPivotTableStyleId,
  galleryStyleElements,
} from '../../../../src/commands/format-as-table.js';
import { WorkbookHandle } from '../../../../src/engine/workbook-handle.js';
import { Spreadsheet } from '../../../../src/mount.js';
import { mutators } from '../../../../src/store/store.js';
import { RIBBON_DYNAMIC_MENU_FIRST_COMMANDS } from '../../../../src/toolbar/ribbon/activation.js';
import {
  DYNAMIC_RIBBON_DROPDOWN_HANDLER_DATASET_KEYS,
  RIBBON_DROPDOWN_MENU_FOR_COMMAND,
} from '../../../../src/toolbar/ribbon/dynamic-dropdowns.js';
import { RIBBON_TABS } from '../../../../src/toolbar/ribbon-model.js';
import { type MountedStubSheet, mountStubSheet } from '../../../test-utils/mount.js';
import { scaledTimeout } from '../../../timeouts.js';
import {
  CONTEXTUAL_SELECTIONS,
  dynamicDropdownNoopOverrides,
  mountPivotSheet,
  stubHelpers,
} from './fixtures.js';

vi.setConfig({ testTimeout: scaledTimeout(20_000) });

describe('Spreadsheet.mountToolbar menu sweeps', () => {
  let sheet: MountedStubSheet;
  let host: HTMLElement;
  // The PivotTable tabs need a report on the real engine; the tests only read it, so they share one.
  let pivotSheet: MountedStubSheet;

  beforeAll(async () => {
    pivotSheet = await mountPivotSheet();
  });

  afterAll(() => {
    pivotSheet.dispose();
  });

  beforeEach(async () => {
    sheet = await mountStubSheet({ locale: 'en' });
    host = document.createElement('div');
    document.body.appendChild(host);
  });

  afterEach(() => {
    sheet.dispose();
    host.remove();
  });

  it(
    'wires every registered dynamic ribbon dropdown to a rendered button and menu',
    async () => {
      // A contextual tab shows only while its kind of object is selected.
      const rendered = new Set<string>();
      const contexts = [
        ...CONTEXTUAL_SELECTIONS.map((select) => () => {
          select(sheet.instance.store);
          return sheet.instance;
        }),
        () => pivotSheet.instance,
      ];
      for (const context of contexts) {
        const instance = context();
        const tb = Spreadsheet.mountToolbar(host, instance, {
          ribbonTabs: RIBBON_TABS,
          dynamicDropdowns: true,
          helpers: stubHelpers(),
        });
        expect(Array.from(tb.dropdownsApi?.DYNAMIC_RIBBON_DROPDOWN_IDS ?? []).sort()).toEqual(
          Object.values(RIBBON_DROPDOWN_MENU_FOR_COMMAND).sort(),
        );

        for (const [command, menuId] of Object.entries(RIBBON_DROPDOWN_MENU_FOR_COMMAND)) {
          // Each command is checked in the first context that renders it.
          if (rendered.has(command)) continue;
          const button = host.querySelector<HTMLButtonElement>(
            `[data-ribbon-command="${command}"]`,
          );
          if (!button) continue;
          rendered.add(command);
          const menu = host.querySelector<HTMLDivElement>(`#${menuId}`);
          expect(menu, `${command} menu`).toBeTruthy();
          expect(button.dataset.ribbonMenuId, `${command} menu id metadata`).toBe(menuId);
          expect(button.getAttribute('aria-haspopup'), `${command} aria-haspopup`).toBe('menu');
          expect(
            button.querySelector('.fc-tb__rb-split-chevron'),
            `${command} renders dropdown affordance`,
          ).toBeTruthy();
          expect(tb.dropdownsApi?.dynamicDropdownSpecForButton(button)).toEqual({
            command,
            menuId,
          });
          expect(tb.dropdownsApi?.dynamicDropdownSpecForMenu(menu as HTMLDivElement)).toEqual({
            command,
            menuId,
          });

          tb.dropdownsApi?.openDynamicRibbonDropdown({ command, menuId }, button);
          expect(menu?.hidden, `${command} opens ${menuId}`).toBe(false);
          expect(button.getAttribute('aria-expanded'), `${command} aria-expanded`).toBe('true');
          tb.dropdownsApi?.closeDynamicRibbonDropdown({ command, menuId });
          expect(menu?.hidden, `${command} closes ${menuId}`).toBe(true);
        }
        tb.dispose();
      }
      expect(new Set(Object.values(RIBBON_DROPDOWN_MENU_FOR_COMMAND)).size).toBe(
        Object.values(RIBBON_DROPDOWN_MENU_FOR_COMMAND).length,
      );
      expect([...rendered].sort()).toEqual(Object.keys(RIBBON_DROPDOWN_MENU_FOR_COMMAND).sort());
    },
    scaledTimeout(30_000),
  );

  it('opens every dropdown and gallery command menu from primary click', async () => {
    // A contextual tab shows only while its kind of object is selected.
    const misses = new Set<string>(
      Array.from(RIBBON_DYNAMIC_MENU_FIRST_COMMANDS, (c) => `${c}:missing`),
    );
    const contexts = [
      ...CONTEXTUAL_SELECTIONS.map((select) => () => {
        select(sheet.instance.store);
        return sheet.instance;
      }),
      () => pivotSheet.instance,
    ];
    for (const context of contexts) {
      const instance = context();
      const onCommand = vi.fn();
      const tb = Spreadsheet.mountToolbar(host, instance, {
        dynamicDropdowns: true,
        helpers: stubHelpers(),
        onCommand,
      });

      for (const command of RIBBON_DYNAMIC_MENU_FIRST_COMMANDS) {
        // Each command is checked in the first context that renders it.
        if (!misses.has(`${command}:missing`)) continue;
        const menuId = RIBBON_DROPDOWN_MENU_FOR_COMMAND[command];
        if (!menuId) {
          misses.add(`${command}:menu-map`);
          continue;
        }
        const button = host.querySelector<HTMLButtonElement>(`[data-ribbon-command="${command}"]`);
        const menu = host.querySelector<HTMLDivElement>(`#${menuId}`);
        if (!button || !menu) continue;
        misses.delete(`${command}:missing`);
        onCommand.mockClear();
        tb.dropdownsApi?.closeDynamicRibbonDropdown({ command, menuId });
        button.click();
        if (menu.hidden) misses.add(`${command}:closed`);
        if (button.getAttribute('aria-expanded') !== 'true') misses.add(`${command}:aria`);
        if (onCommand.mock.calls.length > 0) misses.add(`${command}:command`);
        tb.dropdownsApi?.closeDynamicRibbonDropdown({ command, menuId });
      }
      tb.dispose();
    }

    expect([...misses]).toEqual([]);
  });

  it('keeps every registered dynamic dropdown handler key represented by default menus', async () => {
    mutators.upsertCustomPivotTableStyle(sheet.instance.store, {
      id: customPivotTableStyleId('Dispatch Coverage Pivot'),
      label: 'Dispatch Coverage Pivot',
      elements: galleryStyleElements('medium', '#70ad47', 'bandedFirstCol'),
    });
    const renderedKeys = new Set<string>();
    // Circular References lists its cells when Error Checking opens, so one book holds a cycle.
    const cycleWorkbook = await WorkbookHandle.createDefault();
    cycleWorkbook.setFormula({ sheet: 0, row: 0, col: 0 }, '=B1');
    cycleWorkbook.setFormula({ sheet: 0, row: 0, col: 1 }, '=A1');
    const cycleSheet = await mountStubSheet({ locale: 'en', workbook: cycleWorkbook });
    // A contextual tab shows only while its kind of object is selected.
    const contexts = [
      ...CONTEXTUAL_SELECTIONS.map((select) => () => {
        select(sheet.instance.store);
        return sheet.instance;
      }),
      () => pivotSheet.instance,
      () => cycleSheet.instance,
    ];
    // Some menus build a profile's own rows, so both profiles count.
    for (const [context, platform] of contexts.flatMap((context) =>
      (['default', 'mac'] as const).map((platform) => [context, platform] as const),
    )) {
      const tb = Spreadsheet.mountToolbar(host, context(), {
        ribbonTabs: RIBBON_TABS,
        dynamicDropdowns: true,
        helpers: stubHelpers(),
        ...(platform === 'mac' ? { platform } : {}),
      });
      const errorChecking = host.querySelector<HTMLElement>('#menu-error-checking');
      const errorCheckingSpec =
        errorChecking && tb.dropdownsApi?.dynamicDropdownSpecForMenu(errorChecking);
      if (errorCheckingSpec) tb.dropdownsApi?.openDynamicRibbonDropdown(errorCheckingSpec);
      for (const menuId of tb.dropdownsApi?.DYNAMIC_RIBBON_DROPDOWN_IDS ?? []) {
        const menu = host.querySelector<HTMLElement>(`#${menuId}`);
        if (!menu) continue;
        for (const element of menu.querySelectorAll<HTMLElement>('*')) {
          for (const key of Object.keys(element.dataset)) renderedKeys.add(key);
        }
      }
      tb.dispose();
    }
    cycleSheet.dispose();

    const missing = Array.from(DYNAMIC_RIBBON_DROPDOWN_HANDLER_DATASET_KEYS)
      .filter((key) => !renderedKeys.has(key))
      .sort();
    expect(missing).toEqual([]);
  });

  it('consumes every rendered dynamic dropdown menu item click through the shared dispatcher', () => {
    const tb = Spreadsheet.mountToolbar(host, sheet.instance, {
      dynamicDropdowns: dynamicDropdownNoopOverrides(),
      helpers: stubHelpers(),
    });
    const missed: string[] = [];

    for (const menuId of tb.dropdownsApi?.DYNAMIC_RIBBON_DROPDOWN_IDS ?? []) {
      const menu = host.querySelector<HTMLElement>(`#${menuId}`);
      if (!menu) continue;
      for (const button of menu.querySelectorAll<HTMLButtonElement>('button')) {
        const event = new MouseEvent('click', { bubbles: true, cancelable: true });
        Object.defineProperty(event, 'target', { value: button });
        if (tb.dropdownsApi?.dynamicRibbonDropdownClick(event) !== true) {
          missed.push(`${menuId}:${button.textContent ?? ''}:${Object.keys(button.dataset)}`);
        }
      }
    }

    expect(missed).toEqual([]);
    tb.dispose();
  });
});
