/** What a host supplies to the dynamic ribbon dropdowns, and which refresher serves which menu. */

import type { RibbonFillAction } from '../../../commands/fill.js';
import type { TableVariant } from '../../../commands/format-as-table.js';
import type { WorkbookThemePresetId } from '../../../engine/workbook-theme-presets.js';
import type { DialogEntry } from '../../../interact/dialog-entry.js';
import type { SpreadsheetInstance } from '../../../mount.js';
import type { SessionChartKind } from '../../../store/store.js';
import type { SessionShapeKind } from '../../illustration-types.js';
import type { RibbonFillSeriesMode } from '../fill-series.js';
import type { AutoSumFormulaName } from '../menus/formulas.js';
import { SPARKLINE_MENU_IDS } from '../sparkline-tabs.js';

export type RibbonDropdownSpec = {
  menuId: string;
  command: string;
};

export type PrintAreaAction = 'set' | 'add' | 'clear';
export type ArrangeAction =
  | 'bring-forward'
  | 'send-backward'
  | 'bring-front'
  | 'send-back'
  | 'selection-pane';
/** The Sparkline tab menu entry families, by the `data-sparkline-*` attribute that names them. */
export type SparklineMenuAction =
  | 'edit'
  | 'style'
  | 'empty'
  | 'color'
  | 'weight'
  | 'markerColor'
  | 'axis'
  | 'clear';
export type UiTheme = 'paper' | 'ink' | 'contrast';

export interface DynamicDropdownsCtx {
  getInst: () => SpreadsheetInstance | null;
  // Menus that need refresh just before they open.
  updateCalcOptionsMenu: (menu: HTMLElement) => void;
  updateWhatIfMenu: (menu: HTMLElement) => void;
  updateCellDeleteMenu: (menu: HTMLElement) => void;
  updateCellInsertMenu: (menu: HTMLElement) => void;
  updateCellStylesMenu: (menu: HTMLElement) => void;
  updateClearMenu: (menu: HTMLElement) => void;
  updateClearArrowsMenu: (menu: HTMLElement) => void;
  updateCurrencyMenu: (menu: HTMLElement) => void;
  updateDataValidationMenu: (menu: HTMLElement) => void;
  updateDefinedNamesMenu: (menu: HTMLElement) => void;
  updateErrorCheckingMenu: (menu: HTMLElement) => void;
  updateFillMenu: (menu: HTMLElement) => void;
  updateFormatCellsMenu: (menu: HTMLElement) => void;
  updateFreezeMenu: (menu: HTMLElement) => void;
  updateLinksMenu: (menu: HTMLElement) => void;
  updatePasteMenu: (menu: HTMLElement) => void;
  updateArrangeMenu: (menu: HTMLElement) => void;
  updateChartAddElementMenu: (menu: HTMLElement) => void;
  updateChartColorsMenu: (menu: HTMLElement) => void;
  updateShapeFillMenu: (menu: HTMLElement) => void;
  updateShapeOutlineMenu: (menu: HTMLElement) => void;
  updateShapeRotateMenu: (menu: HTMLElement) => void;
  updateShapeChangeMenu: (menu: HTMLElement) => void;
  updatePageBreaksMenu: (menu: HTMLElement) => void;
  updatePrintAreaMenu: (menu: HTMLElement) => void;
  updateProtectMenu: (menu: HTMLElement) => void;
  updatePageThemeMenu: (menu: HTMLElement) => void;
  updateReviewCommentsMenu: (menu: HTMLElement) => void;
  updateSortMenu: (menu: HTMLElement) => void;
  updateTableStylesMenu: (menu: HTMLElement) => void;
  updatePivotStylesMenu: (menu: HTMLElement) => void;
  updateTextOrientationMenu: (menu: HTMLElement) => void;
  updateWatchMenu: (menu: HTMLElement) => void;
  /** Optional so hosts built before it keep working; the menu then stays as built. */
  updatePivotLayoutMenu?: (menu: HTMLElement) => void;
  /** Grey the Table Design Refresh menu's commands that have nothing to run. */
  updateTableRefreshMenu?: (menu: HTMLElement) => void;
  /** List the workbook's defined names in the Mac Use in Formula menu before it opens. */
  updateUseInFormulaMenu?: (menu: HTMLElement) => void;
  /** Refresh a Sparkline tab menu (checked entries, disabled entries) before it opens. */
  updateSparklineMenu?: (menu: HTMLElement) => void;
  // Sibling menu controllers that must close when a dynamic dropdown opens.
  closeBorderMenu: (restoreFocus?: boolean) => void;
  closeFreezeMenu: (restoreFocus?: boolean) => void;
  closePrintAreaMenu: (restoreFocus?: boolean) => void;
  closeSymbolMenu: (restoreFocus?: boolean) => void;
  // CF parent menu reference — used to avoid re-handling hover on the
  // statically-wired parent.
  getConditionalMenu: () => HTMLElement | null;
  // Action handlers used by DYNAMIC_DROPDOWN_HANDLERS, kept loosely typed so
  // each host can return either void or Promise<void>.
  applyCopyAction: (action: string) => void | Promise<void>;
  applyRibbonPasteAction: (action: string) => void | Promise<void>;
  applyPivotTableAction: (action: string) => void | Promise<void>;
  applyDefinedNameAction: (action: string) => void | Promise<void>;
  applyLinksAction: (action: string) => void | Promise<void>;
  applyFillSeries: (mode?: RibbonFillSeriesMode) => void | Promise<void>;
  applyFillDirection: (
    direction: Extract<RibbonFillAction, 'down' | 'right' | 'up' | 'left' | 'flash' | 'justify'>,
  ) => void;
  applyClearAction: (action: string) => void | Promise<void>;
  applyUnderlineAction: (action: string) => void | Promise<void>;
  applyPhoneticAction: (action: string) => void | Promise<void>;
  applyWrapAction: (action: string) => void | Promise<void>;
  applyMergeAction: (action: string) => void | Promise<void>;
  applyFreezeAction: (action: string) => void;
  applyTextOrientationAction: (action: string) => void;
  applyCellInsertAction: (action: string) => void | Promise<void>;
  applyCellDeleteAction: (action: string) => void | Promise<void>;
  applyCellFormatAction: (action: string) => void | Promise<void>;
  applyPageBreakAction: (action: string) => void;
  applySheetBackgroundAction: (action: 'set' | 'clear') => void | Promise<void>;
  applyPrintAreaAction: (action: PrintAreaAction) => void;
  applyArrangeAction: (action: ArrangeAction) => void;
  /** An Add Chart Element entry for the selected chart; `more` opens its settings. */
  applyChartElementAction: (action: string) => void;
  /** A Change Colors palette for the selected chart. */
  applyChartColorsAction: (preset: string) => void;
  /** A Shape Fill colour for the selected shape; `none` is No Fill. */
  applyShapeFillAction: (color: string) => void;
  /** A Shape Outline colour for the selected shape; `none` is No Outline. */
  applyShapeOutlineAction: (color: string) => void;
  /** A Shape Outline > Weight entry, in points. */
  applyShapeOutlineWeightAction: (weight: string) => void;
  /** A Shape Outline > Dashes entry. */
  applyShapeOutlineDashAction: (dash: string) => void;
  /** A Rotate entry: `right` or `left`, a quarter turn. */
  applyShapeRotateAction: (direction: string) => void;
  /** A Change Shape tile: the shape kind. */
  applyShapeChangeAction: (kind: string) => void;
  applyUiTheme: (theme: UiTheme) => void;
  applyWorkbookTheme: (presetId: WorkbookThemePresetId) => void;
  focusSheet: () => void;
  applySortMenuAction: (action: string) => void;
  applyFindSelectAction: (action: string) => void;
  applyAutoSumFormula: (fn: AutoSumFormulaName) => void;
  applyFormulaAuditAction: (action: string) => void;
  /** Selects a Circular References entry, `sheet:row:col`. */
  selectCircularReference: (cell: string) => void;
  applyWatchAction: (action: string) => void;
  applyReviewCommentAction: (action: string) => void;
  /** `entry` names the UI entry point; the ribbon's own command id when absent. */
  applyProtectAction: (action: string, entry?: DialogEntry) => void | Promise<void>;
  applyCalcOptionAction: (action: string) => void;
  applyWhatIfAction: (action: string) => void;
  createRecommendedChartFromSelection: () => void | Promise<void>;
  createChartFromSelection: (kind: SessionChartKind) => void;
  chartKindFromAction: (action: string) => SessionChartKind;
  insertPictureFromRibbon: (action: string) => void | Promise<void>;
  insertShapeFromRibbon: (shape: SessionShapeKind) => void;
  insertTextBoxFromRibbon: () => void;
  insertScreenshotFromRibbon: (action?: string) => void | Promise<void>;
  applyScriptAction: (action: string) => void | Promise<void>;
  applyPdfAction: (action: string) => void | Promise<void>;
  /** PivotTable Design / Analyze menu action. Optional so hosts built before it
   *  keep working; the items then do nothing. */
  applyPivotLayoutAction?: (action: string) => void;
  /** Run a Table Design Refresh menu command. */
  applyTableRefreshAction?: (action: string) => void;
  /** Run an entry of a Sparkline tab menu. */
  applySparklineAction?: (kind: SparklineMenuAction, value: string) => void | Promise<void>;
  createTableFromSelection: (
    style?: string,
    color?: string,
    variant?: TableVariant,
  ) => void | Promise<void>;
  openTableStyleFooterAction: (action: string) => void | Promise<void>;
  applyPivotTableStyleFromRibbon: (styleId: string) => void | Promise<void>;
  applyCellStyleFromRibbon: (id: string) => void;
  openCellStyleFooterAction: (action: string) => void | Promise<void>;
  applyCurrencyPreset: (symbol: string) => void;
  openCurrencyFooterAction: (action: string) => void;
  splitTextToColumns: (delimiter: string) => void | Promise<void>;
  splitTextToColumnsCustom: () => void | Promise<void>;
  applyDataValidationAction: (action: string) => void;
  applyAddInAction: (action: string) => void | Promise<void>;
  applyConditionalMenuAction: (action: string, panel?: string) => void | Promise<void>;
  applySymbolAction: (symbol: string) => void | Promise<void>;
}

export interface DynamicDropdownsApi {
  DYNAMIC_RIBBON_DROPDOWN_IDS: ReadonlySet<string>;
  dynamicDropdownSpecForButton: (button: HTMLButtonElement) => RibbonDropdownSpec | null;
  dynamicDropdownSpecForMenu: (menu: HTMLElement) => RibbonDropdownSpec | null;
  dynamicDropdownButtonForSpec: (spec: RibbonDropdownSpec) => HTMLButtonElement | null;
  openDynamicRibbonDropdown: (spec: RibbonDropdownSpec, button?: HTMLButtonElement | null) => void;
  closeDynamicRibbonDropdown: (spec: RibbonDropdownSpec, restoreFocus?: boolean) => void;
  closeAllDynamicRibbonDropdowns: (exceptMenuId?: string) => void;
  closeDynamicConditionalSubmenus: (menu: HTMLElement) => void;
  openDynamicConditionalSubmenu: (menu: HTMLElement, key: string, trigger: HTMLElement) => void;
  dynamicRibbonDropdownClick: (event: MouseEvent) => boolean;
  dynamicRibbonDropdownPointerDown: (event: MouseEvent) => boolean;
  dynamicRibbonDropdownFocusIn: (event: FocusEvent) => boolean;
  dynamicRibbonDropdownHover: (event: MouseEvent) => boolean;
  dynamicRibbonDropdownKeydown: (event: KeyboardEvent) => boolean;
}

export type DynamicDropdownMenuRefresherKey = {
  [K in keyof DynamicDropdownsCtx]-?: K extends `update${string}Menu` ? K : never;
}[keyof DynamicDropdownsCtx];

export const DYNAMIC_RIBBON_DROPDOWN_MENU_REFRESHERS: Readonly<
  Record<string, DynamicDropdownMenuRefresherKey>
> = {
  'menu-arrange-objects': 'updateArrangeMenu',
  'menu-chart-add-element': 'updateChartAddElementMenu',
  'menu-chart-colors': 'updateChartColorsMenu',
  'menu-shape-fill': 'updateShapeFillMenu',
  'menu-shape-outline': 'updateShapeOutlineMenu',
  'menu-shape-rotate': 'updateShapeRotateMenu',
  'menu-shape-change': 'updateShapeChangeMenu',
  'menu-pivot-subtotals': 'updatePivotLayoutMenu',
  'menu-pivot-grand-totals': 'updatePivotLayoutMenu',
  'menu-pivot-report-layout': 'updatePivotLayoutMenu',
  'menu-pivot-blank-rows': 'updatePivotLayoutMenu',
  'menu-pivot-clear': 'updatePivotLayoutMenu',
  'menu-pivot-select': 'updatePivotLayoutMenu',
  'menu-pivot-fields-items-sets': 'updatePivotLayoutMenu',
  'menu-calc-options': 'updateCalcOptionsMenu',
  'menu-what-if': 'updateWhatIfMenu',
  'menu-cell-styles-home': 'updateCellStylesMenu',
  'menu-clear': 'updateClearMenu',
  'menu-clear-arrows': 'updateClearArrowsMenu',
  'menu-currency-home': 'updateCurrencyMenu',
  'menu-data-validation': 'updateDataValidationMenu',
  'menu-defined-names': 'updateDefinedNamesMenu',
  'menu-delete-cells': 'updateCellDeleteMenu',
  'menu-error-checking': 'updateErrorCheckingMenu',
  'menu-mac-formulas-error-check': 'updateErrorCheckingMenu',
  'menu-mac-formulas-use-in-formula': 'updateUseInFormulaMenu',
  'menu-fill': 'updateFillMenu',
  'menu-format-cells': 'updateFormatCellsMenu',
  'menu-freeze': 'updateFreezeMenu',
  'menu-insert-cells': 'updateCellInsertMenu',
  'menu-links-data': 'updateLinksMenu',
  'menu-page-breaks': 'updatePageBreaksMenu',
  'menu-page-theme': 'updatePageThemeMenu',
  'menu-paste': 'updatePasteMenu',
  'menu-print-area': 'updatePrintAreaMenu',
  'menu-protect-review': 'updateProtectMenu',
  'menu-protect-view': 'updateProtectMenu',
  'menu-review-notes': 'updateReviewCommentsMenu',
  'menu-sort': 'updateSortMenu',
  'menu-sort-home': 'updateSortMenu',
  'menu-table-refresh': 'updateTableRefreshMenu',
  [SPARKLINE_MENU_IDS.editData]: 'updateSparklineMenu',
  [SPARKLINE_MENU_IDS.style]: 'updateSparklineMenu',
  [SPARKLINE_MENU_IDS.color]: 'updateSparklineMenu',
  [SPARKLINE_MENU_IDS.markerColor]: 'updateSparklineMenu',
  [SPARKLINE_MENU_IDS.axis]: 'updateSparklineMenu',
  [SPARKLINE_MENU_IDS.clear]: 'updateSparklineMenu',
  'menu-pivot-quick-styles': 'updatePivotStylesMenu',
  'menu-table-quick-styles': 'updateTableStylesMenu',
  'menu-table-style-home': 'updateTableStylesMenu',
  'menu-text-orientation': 'updateTextOrientationMenu',
  'menu-watch-formulas': 'updateWatchMenu',
  'menu-watch-view': 'updateWatchMenu',
};
