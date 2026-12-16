import '../../../api/setup-dom.js';
import { afterEach, describe, expect, it } from 'vitest';
import { mount } from '../../../../src/index.js';
import { ribbon } from '../../../../src/toolbar/index.js';

afterEach(() => {
  document.body.replaceChildren();
});

const altDown = (): KeyboardEvent =>
  new KeyboardEvent('keydown', { key: 'ArrowDown', altKey: true, bubbles: true, cancelable: true });

describe('ribbon split buttons', () => {
  it.each(['default', 'mac'] as const)(
    'hand focus to the opened menu on every tab of the %s profile',
    async (platform) => {
      const host = document.createElement('div');
      document.body.appendChild(host);
      const instance = await mount(host, { locale: 'en', ui: { platform }, toolbar: ribbon() });
      try {
        const unfocused: string[] = [];
        const walked = new Set<string>();
        const tabs = Array.from(host.querySelectorAll<HTMLButtonElement>('[data-ribbon-tab]'));
        for (const tab of tabs) {
          tab.click();
          const panel =
            host.querySelector<HTMLElement>('[data-ribbon-panel]:not([hidden])') ?? host;
          const splits = Array.from(
            panel.querySelectorAll<HTMLButtonElement>(
              'button[data-ribbon-command][data-ribbon-menu-id]',
            ),
          ).filter(
            (b) =>
              !b.disabled &&
              b.getAttribute('aria-disabled') !== 'true' &&
              b.querySelector('.fc-tb__rb-split-chevron') !== null,
          );
          for (const button of splits) {
            const key = `${button.dataset.ribbonCommand}:${button.dataset.ribbonMenuId}`;
            if (!button.isConnected || walked.has(key)) continue;
            walked.add(key);
            button.focus();
            if (document.activeElement !== button) continue;
            button.dispatchEvent(altDown());
            const active = document.activeElement;
            // A hidden item cannot take focus in a browser, though jsdom lets it.
            if (
              active === button ||
              !active?.closest('[role="menu"]') ||
              active.closest('[hidden]')
            ) {
              unfocused.push(`${tab.dataset.ribbonTab}:${button.dataset.ribbonCommand}`);
            }
            document.activeElement?.dispatchEvent(
              new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
            );
          }
        }
        expect(unfocused).toEqual([]);
      } finally {
        instance.dispose();
      }
    },
    120_000,
  );
});
