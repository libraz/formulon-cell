import type { Addr } from '../engine/types.js';
import type { AccessibilityPaneHandle } from '../interact/accessibility-pane.js';
import type { attachArgHelper } from '../interact/arg-helper.js';
import type { attachAutocomplete } from '../interact/autocomplete.js';
import type { BorderDrawHandle } from '../interact/border-draw.js';
import type { attachCommentDialog } from '../interact/comment-dialog.js';
import type { attachCommentsPane } from '../interact/comments-pane.js';
import type { attachConditionalDialog } from '../interact/conditional-dialog.js';
import type { ErrorMenuHandle } from '../interact/error-menu.js';
import type { attachFormatDialog } from '../interact/format-dialog.js';
import type { FormatPainterHandle } from '../interact/format-painter.js';
import type { FxDialogHandle } from '../interact/fx-dialog.js';
import type { attachGoToDialog } from '../interact/goto-dialog.js';
import type { attachHover } from '../interact/hover.js';
import type { attachHyperlinkDialog } from '../interact/hyperlink-dialog.js';
import type { attachIterativeDialog } from '../interact/iterative-dialog.js';
import type { LocaleSwitcherHandle } from '../interact/locale-switcher.js';
import type { MacFormulaPaletteHandle } from '../interact/mac-formula-palette.js';
import type { attachNamedRangeDialog } from '../interact/named-range-dialog.js';
import type { attachPageSetupDialog } from '../interact/page-setup-dialog.js';
import type { attachPivotTableDialog } from '../interact/pivot-table-dialog.js';
import type { SessionChartsHandle } from '../interact/session-charts.js';
import type { SessionIllustrationsHandle } from '../interact/session-illustrations.js';
import type { SlicerHandle } from '../interact/slicer.js';
import type { attachStatusBar } from '../interact/status-bar.js';
import type { ViewToolbarHandle } from '../interact/view-toolbar.js';
import type { attachWatchPanel } from '../interact/watch-panel.js';
import type { WorkbookObjectsPanelHandle } from '../interact/workbook-objects.js';
import type { ErrorIndicatorClickHandler } from './error-indicator-click.js';

export type AutocompleteHandle = ReturnType<typeof attachAutocomplete>;

export interface HostFeatureState {
  formatDialog: ReturnType<typeof attachFormatDialog> | null;
  formatPainter: FormatPainterHandle | null;
  borderDraw: BorderDrawHandle | null;
  hover: ReturnType<typeof attachHover> | null;
  conditionalDialog: ReturnType<typeof attachConditionalDialog> | null;
  iterativeDialog: ReturnType<typeof attachIterativeDialog> | null;
  goToDialog: ReturnType<typeof attachGoToDialog> | null;
  fxDialog: FxDialogHandle | null;
  macFormulaPalette: MacFormulaPaletteHandle | null;
  macFormulaPaletteAnchor: Addr | null;
  unsubMacFormulaPaletteSelection: () => void;
  fxClickHandler: (() => void) | null;
  fxMouseDownHandler: ((e: MouseEvent) => void) | null;
  namedRangeDialog: ReturnType<typeof attachNamedRangeDialog> | null;
  pageSetupDialog: ReturnType<typeof attachPageSetupDialog> | null;
  pivotTableDialog: ReturnType<typeof attachPivotTableDialog> | null;
  hyperlinkDialog: ReturnType<typeof attachHyperlinkDialog> | null;
  commentDialog: ReturnType<typeof attachCommentDialog> | null;
  commentsPane: ReturnType<typeof attachCommentsPane> | null;
  statusBar: ReturnType<typeof attachStatusBar> | null;
  /** The Mac accessibility checker pane, attached with the status bar it reports to. */
  accessibilityPane: AccessibilityPaneHandle | null;
  watchPanel: ReturnType<typeof attachWatchPanel> | null;
  unsubWatchRecalc: () => void;
  unsubWatchWb: () => void;
  slicer: SlicerHandle | null;
  sessionCharts: SessionChartsHandle | null;
  sessionIllustrations: SessionIllustrationsHandle | null;
  viewToolbar: ViewToolbarHandle | null;
  localeSwitcher: LocaleSwitcherHandle | null;
  workbookObjects: WorkbookObjectsPanelHandle | null;
  unsubSlicerRecalc: () => void;
  unsubSlicerWb: () => void;
  errorMenu: ErrorMenuHandle | null;
  errorIndicatorClickHandler: ErrorIndicatorClickHandler | null;
  detachWheel: () => void;
  fxAutocomplete: AutocompleteHandle;
  fxArgHelper: ReturnType<typeof attachArgHelper> | null;
  hostShortcutsAttached: boolean;
  canvasErrorClickAttached: boolean;
}

export function createAutocompleteStub(): AutocompleteHandle {
  return {
    isOpen: () => false,
    move: (_n: number) => {},
    acceptHighlighted: () => false,
    close: () => {},
    refresh: () => {},
    setLabels: () => {},
    detach: () => {},
  };
}

export function createHostFeatureState(autocompleteStub: AutocompleteHandle): HostFeatureState {
  return {
    formatDialog: null,
    formatPainter: null,
    borderDraw: null,
    hover: null,
    conditionalDialog: null,
    iterativeDialog: null,
    goToDialog: null,
    fxDialog: null,
    macFormulaPalette: null,
    macFormulaPaletteAnchor: null,
    unsubMacFormulaPaletteSelection: (): void => {},
    fxClickHandler: null,
    fxMouseDownHandler: null,
    namedRangeDialog: null,
    pageSetupDialog: null,
    pivotTableDialog: null,
    hyperlinkDialog: null,
    commentDialog: null,
    commentsPane: null,
    statusBar: null,
    accessibilityPane: null,
    watchPanel: null,
    unsubWatchRecalc: (): void => {},
    unsubWatchWb: (): void => {},
    slicer: null,
    sessionCharts: null,
    sessionIllustrations: null,
    viewToolbar: null,
    localeSwitcher: null,
    workbookObjects: null,
    unsubSlicerRecalc: (): void => {},
    unsubSlicerWb: (): void => {},
    errorMenu: null,
    errorIndicatorClickHandler: null,
    detachWheel: (): void => {},
    fxAutocomplete: autocompleteStub,
    fxArgHelper: null,
    hostShortcutsAttached: false,
    canvasErrorClickAttached: false,
  };
}
