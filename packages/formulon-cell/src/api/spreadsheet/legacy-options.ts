import type { AutoCorrectOptions } from '../../commands/autocorrect.js';
import type { SpellingService } from '../../commands/spelling.js';
import type { Addr } from '../../engine/types.js';
import type { WorkbookHandle } from '../../engine/workbook-handle.js';
import type { ViewportOptions } from '../../interact/navigation-policy.js';
import type { MountToolbarOptions } from '../../mount/toolbar-types.js';
import type { MountOptions } from '../../mount/types.js';
import type {
  HostProviders,
  RibbonToolbarConfig,
  SpreadsheetOptions,
  ViewportConfig,
} from './types.js';

/** The ribbon options `ribbon(options)` carries, under the names the ribbon mount reads, with
 *  `notify` called on every state change the ribbon reports. */
export const ribbonOptionsOf = (
  config: RibbonToolbarConfig,
  notify: () => void,
): MountToolbarOptions => {
  const { kind: _kind, ...options } = config as RibbonToolbarConfig & MountToolbarOptions;
  return {
    ...options,
    onTabChange: notify,
    onDisplayModeChange: notify,
    onFormulaBarChange: notify,
    onBackstageOpenChange: notify,
  };
};

/** The navigation policy a config installs; `'auto'` without `selectable` installs none, since its
 *  Tab options would have no stops to walk. */
export const legacyViewport = (
  config: ViewportConfig | null | undefined,
): ViewportOptions | undefined => {
  if (!config || (config.mode === 'auto' && !config.selectable)) return undefined;
  const { selectable } = config;
  return {
    ...(config.mode === 'fixed' ? { range: config.range } : {}),
    ...(typeof selectable === 'function'
      ? { selectable: (addr: Addr) => selectable({ addr }) }
      : selectable
        ? { selectable }
        : {}),
    ...(config.tabNavigation ? { tabNavigation: config.tabNavigation } : {}),
    ...(config.tabBoundary ? { tabBoundary: config.tabBoundary } : {}),
  };
};

export const legacyOptionsOf = (
  options: SpreadsheetOptions,
  handle: WorkbookHandle,
  hostProviders: { readonly current: HostProviders },
  spelling: { readonly current: SpellingService | undefined },
  autoCorrect: { current: AutoCorrectOptions | undefined },
  reportAutoCorrect: { readonly current: (next: AutoCorrectOptions) => void },
  customLists: { current: readonly (readonly string[])[] | undefined },
  reportCustomLists: { readonly current: (next: readonly (readonly string[])[]) => void },
  notifyRibbon: () => void,
): MountOptions => {
  const host = options.host ?? {};
  return {
    workbook: handle,
    ...(options.ui ? { ui: options.ui } : {}),
    // A switch named after a feature id reaches that feature even where `ui` has no switch of its own.
    ...(options.ui?.features ? { features: options.ui.features } : {}),
    ...(options.policy ? { policy: options.policy } : {}),
    ...(legacyViewport(options.viewport) ? { viewport: legacyViewport(options.viewport) } : {}),
    ...(options.contextMenu ? { contextMenu: options.contextMenu } : {}),
    ...(options.overlays ? { overlays: options.overlays } : {}),
    toolbar: options.toolbar != null && ribbonOptionsOf(options.toolbar, notifyRibbon),
    ...(options.theme ? { theme: options.theme } : {}),
    locale: options.locale ?? 'en',
    ...(options.strings ? { strings: options.strings } : {}),
    ...(options.extensions ? { extensions: [...options.extensions] } : {}),
    ...(host.printerProfiles ? { printerProfiles: host.printerProfiles } : {}),
    ...(host.printerProfileId ? { printerProfileId: host.printerProfileId } : {}),
    // Function providers forward to the current set, so `update({ host })` replaces them.
    getWorkbookName: () => hostProviders.current.workbookName?.() ?? null,
    refreshPrinterProfiles: async () =>
      (await hostProviders.current.refreshPrinterProfiles?.()) ?? undefined,
    captureScreenClip: () => hostProviders.current.captureScreenClip?.(),
    getFunctionArgumentHelp: (name, index, locale) =>
      hostProviders.current.functionArgumentHelp?.(name, index, locale),
    getSpellingService: () => spelling.current,
    getAutoCorrectOptions: () => autoCorrect.current,
    setAutoCorrectOptions: (next) => {
      autoCorrect.current = next;
      reportAutoCorrect.current(next);
    },
    getCustomLists: () => customLists.current,
    setCustomLists: (next) => {
      customLists.current = next;
      reportCustomLists.current(next);
    },
    ...(options.uploadStatus !== undefined ? { uploadStatus: options.uploadStatus } : {}),
    ...(options.macroRecording !== undefined ? { macroRecording: options.macroRecording } : {}),
    renderError: false,
  };
};
