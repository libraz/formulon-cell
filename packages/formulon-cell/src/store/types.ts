import type { ChartData, ChartKind, ChartSpec } from '../charts/types.js';
import type {
  CustomTableStyle,
  PivotTableStyleAssignment,
  TableOverlay,
} from '../commands/format-as-table.js';
import type { SheetView } from '../commands/sheet-views.js';
import type {
  Addr,
  CellValue,
  Color,
  DrawingColorInput,
  EngineDrawingAnchor,
  Range,
  SheetAxisFormatOverride,
  SheetFontOverride,
  SheetKind,
} from '../engine/types.js';
import type { EngineShapeInput } from '../engine/workbook-handle-drawing-objects.js';
import type { DatePeriodKey } from '../i18n/strings/data-objects/types.js';
import type { CellFormat, CustomCellStyle, RangeValidation } from './types/cell-format.js';
import type { ConditionalIconRef, ConditionalRule } from './types/conditional-rule.js';
import type { PageSetup } from './types/page-setup.js';

export type * from './types/cell-format.js';
export type * from './types/conditional-rule.js';
export type * from './types/page-setup.js';
export { defaultPageSetup } from './types/page-setup.js';

export type EditorMode =
  | { kind: 'idle' }
  | { kind: 'enter'; raw: string }
  | { kind: 'edit'; raw: string; caret: number };

export interface ViewportSlice {
  /** First row visible (zero-indexed). */
  rowStart: number;
  rowCount: number;
  colStart: number;
  colCount: number;
  zoom: number;
  /** Active navigation policy's fixed view rectangle, when an embedded host
   *  has installed one. This is session state only; workbook data and
   *  calculation remain unrestricted. */
  navigationRange?: Range;
  /** Grid canvas width in CSS pixels. Published by the renderer because it is
   *  the axis a right-to-left sheet mirrors about — geometry cannot place a
   *  column from the right edge without knowing where that edge is. Zero
   *  before the first measure, which reads as "no mirror yet". */
  widthPx: number;
}

export interface SelectionSlice {
  active: Addr;
  range: Range;
  /** Anchor point for shift-click extension. */
  anchor: Addr;
  /** Disjoint ranges added via Ctrl/Cmd+click. The primary `range` plus these
   *  form a non-contiguous selection. Aggregations and the renderer iterate
   *  over `[range, ...extraRanges]`. Optional so legacy callers that build a
   *  selection literal don't need to opt into multi-range. */
  extraRanges?: Range[];
}

/** Where an outline's summary row / column sits relative to its detail. */
export interface OutlineSummary {
  /** Summary rows sit below the detail rows (the default). */
  below: boolean;
  /** Summary columns sit to the right of the detail columns (the default). */
  right: boolean;
}

export interface LayoutSlice {
  /** Sheet 0 column widths in CSS pixels, indexed by col. */
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  defaultColWidth: number;
  defaultRowHeight: number;
  headerColWidth: number;
  headerRowHeight: number;
  /** Mac only: the Normal font's unrounded digit advance in points (screen px
   *  at 100%). When set, the view sizes both header strips from it and the
   *  zoom instead of the fixed `headerColWidth` / `headerRowHeight`. */
  headerDigitAdvance?: number;
  /** Number of rows pinned at the top (the desktop-spreadsheet "Freeze Panes"). 0 = none. */
  freezeRows: number;
  /** Number of cols pinned at the left. 0 = none. */
  freezeCols: number;
  /** First row of the frozen band (the scroll origin at freeze time). Absent = 0. */
  freezeOriginRow?: number;
  /** First column of the frozen band. Absent = 0. */
  freezeOriginCol?: number;
  /** The band is an unfrozen split rather than a freeze: its top/left panes
   *  scroll on their own and the divider can be dragged. */
  splitPanes?: boolean;
  /** Rows hidden by the user. Geometry returns height 0; renderer skips them. */
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
  /** `<sheetFormatPr zeroHeight>`: rows are hidden unless listed in `shownRows`. */
  defaultRowsHidden?: boolean;
  /** Rows that stay visible on a sheet whose rows are hidden by default. */
  shownRows?: Set<number>;
  /** Outline (group) level per row, 1..7. Absent or 0 means no group. The
   *  bracket gutter widens with the maximum level; collapse/expand toggle
   *  hides/shows the rows in a contiguous group. spreadsheet parity. */
  outlineRows: Map<number, number>;
  outlineCols: Map<number, number>;
  /** Summary rows / columns whose outline group is collapsed (the OOXML
   *  `collapsed` flag). Absent = none. */
  collapsedRows?: Set<number>;
  collapsedCols?: Set<number>;
  /** Width of the row outline gutter in CSS px — derived from
   *  `outlineRows` (max level × per-level slot). Maintained by outline
   *  mutators; renderer treats this as authoritative. */
  outlineRowGutter: number;
  outlineColGutter: number;
  /** Sheets whose tab is hidden (the desktop-spreadsheet "Hide Sheet"). Indexed by sheet
   *  index. Hidden sheets keep their data; only the tab is suppressed. */
  hiddenSheets: Set<number>;
  /** The subset of `hiddenSheets` a workbook marked very hidden. A spreadsheet
   *  leaves these out of its Unhide list as well as its tab bar, which is how
   *  a settings or lookup sheet is kept out of a user's reach. Every member is
   *  also in `hiddenSheets`. */
  veryHiddenSheets: Set<number>;
  /** The type of each sheet that is not a worksheet, keyed by sheet index (an engine `SheetKind`
   *  ordinal). A sheet with no entry is a worksheet. */
  sheetKinds?: Map<number, SheetKind>;
  /** Sheet tab fill colors keyed by sheet index, matching Excel's Tab Color affordance. */
  sheetTabColors: Map<number, string>;
  /** Outline summary position per sheet index. A sheet with no entry uses the
   *  defaults: summary rows below the detail, summary columns to its right. */
  outlineSummary?: Map<number, OutlineSummary>;
  /** Platform screen px per canonical CSS px (Mac 0.75). Absent means 1.
   *  Composes with zoom through `renderScale`. */
  screenScale?: number;
}

/** Snapshot of every populated cell on the active sheet. The store does not
 *  fan out engine reads to every render — it caches and invalidates on
 *  change events. */
export interface DataSlice {
  sheetIndex: number;
  cells: Map<string, { value: CellValue; formula: string | null }>;
}

/** Reference highlight surfaced by the editor while a formula is being
 *  authored. Mirrors `commands/refs.FormulaRef` shape; kept local to avoid
 *  a circular import between store and commands. */
export interface EditorRefHighlight {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
  colorIndex: number;
}

/** One part of the selected chart's data range, outlined on the grid the way
 *  Excel colours it: series names, categories (or X values) and values. */
export interface ChartSourceHighlight {
  sheet: number;
  r0: number;
  c0: number;
  r1: number;
  c1: number;
  role: 'name' | 'categories' | 'values';
}

/** A chart or picture selected on the sheet, which takes the place of the
 *  cell selection the way Excel's selected objects do. */
export interface SelectedObject {
  id: string;
  /** The name the name box shows, such as "Chart 1". */
  name: string;
}

/** Which clipboard command raised the marquee. */
export type CopyMode = 'copy' | 'cut';

/** The error-check rules with a setting of their own. Stale values follow `formatStaleValues`. */
export type ErrorCheckRuleId =
  | 'error'
  | 'twoDigitYears'
  | 'numberAsText'
  | 'inconsistent'
  | 'omitsCells'
  | 'unlocked'
  | 'emptyCells'
  | 'tableColumn'
  | 'numberFormat'
  | 'dataType';

/** Background error checking: the master switch and each rule's flag. */
export interface ErrorCheckingSettings {
  enabled: boolean;
  rules: Record<ErrorCheckRuleId, boolean>;
}

/** The settings with the master switch on and every rule flag unchanged. */
export const errorCheckingEnabled = (settings: ErrorCheckingSettings): ErrorCheckingSettings => ({
  ...settings,
  enabled: true,
});

export interface UiSlice {
  editor: EditorMode;
  hover: Addr | null;
  /** Theme id stamped on the host (`data-fc-theme`). Built-ins ship `paper`,
   *  `ink`, and `contrast`; consumers can register additional themes via
   *  custom CSS keyed off the same attribute. */
  theme: 'paper' | 'ink' | (string & {});
  /** Live preview range while dragging the fill handle. Painted as a dashed
   *  marquee; cleared when the drag ends. Null at rest. */
  fillPreview: Range | null;
  /** Drop target while dragging the selection by its border. Painted as the
   *  drag band; cleared when the drag ends. Null at rest. */
  movePreview: Range | null;
  /** Source range currently held by the internal clipboard. Painted as a
   *  dashed copy marquee, similar to "marching ants". */
  copyRange: Range | null;
  /** Disjoint clipboard ranges for Ctrl/Cmd multi-row or multi-column copies. */
  copyRanges?: Range[] | null;
  /** Whether the marquee came from a copy or a cut. A copy survives pasting so
   *  the same source can be pasted repeatedly; a cut is consumed by its first
   *  paste. Null whenever there is no marquee. */
  copyMode?: CopyMode | null;
  /** Monotonic generation for the internal clipboard marquee. Unlike the
   *  marquee coordinates themselves, this changes whenever a public copy
   *  mutator replaces or clears the session, so async clipboard fallbacks can
   *  tell a stale payload from the live one. */
  copyRevision?: number;
  /** When false, the renderer skips drawing inter-cell hairline gridlines. */
  showGridLines: boolean;
  /** When false, the renderer hides the row-number / column-letter strips. */
  showHeaders: boolean;
  /** When false, numeric zero values are painted as blank cells. */
  showZeros: boolean;
  /** Sheet direction. When true, column A sits at the right edge and columns
   *  advance leftward — the `<sheetView rightToLeft>` flag. Governs the grid's
   *  own axis, not the direction of text inside a cell (`CellFormat.textDirection`). */
  rightToLeft: boolean;
  /** When true, formula cells display the formula text instead of the
   *  evaluated value. Equivalent to the desktop-spreadsheet "Show Formulas" (Ctrl+`). */
  showFormulas: boolean;
  /** When false, the outline gutters (brackets and +/- toggles) are hidden. */
  showOutlineSymbols: boolean;
  /** Review > Show All Notes: every note is drawn whatever its own shown state. A view
   *  preference of this spreadsheet, never written to the workbook. */
  showAllNotes: boolean;
  /** View > Focus Cell: the active cell's row and column are banded. A view preference of this
   *  spreadsheet, never written to the workbook. */
  focusCell: boolean;
  /** View > Focus Cell > Show Auto-Highlight: a Find hit is banded as Focus Cell bands the active
   *  cell. A view preference of this spreadsheet, never written to the workbook. */
  autoHighlight: boolean;
  /** The cell the last Find hit selected while its Find box is open; null otherwise. */
  findHighlight: Addr | null;
  /** Formulas › Calculation Options › Format Stale Values: formula cells whose value is stale
   *  are drawn with the stale look. A host preference, never written to the workbook. */
  formatStaleValues: boolean;
  /** Preferences › Error Checking. A host preference, never written to the workbook. */
  errorChecking: ErrorCheckingSettings;
  /** Excel End mode: the next arrow key jumps to the edge of the current data region. */
  endMode: boolean;
  /** Workbook view mode surfaced by View > Workbook Views. Page Layout folds
   *  the page margins into the grid geometry and Page Break Preview overlays
   *  the page boundaries; chrome also stamps the mode on the host so themes
   *  and wrappers can react. */
  workbookView: WorkbookViewMode;
  /** Zoom in force before Page Break Preview pulled the sheet out to fit a
   *  whole page. Restored when the view closes; null outside the preview. */
  zoomBeforePreview?: number | null;
  /** Screen position of the page boundary currently being dragged in Page
   *  Break Preview. Purely transient: the pages reflow only when the pointer
   *  is released, so until then this is the whole of the drag feedback. */
  pageBreakDrag?: { axis: 'row' | 'col'; position: number } | null;
  /** Display refs in R1C1 form instead of A1 (headers, name box). Underlying
   *  storage stays A1 — only the rendered representation changes. */
  r1c1: boolean;
  /** The workbook's 1904 date system (`<workbookPr date1904>`), mirrored from
   *  the engine so every serial/date conversion reads one flag. */
  date1904?: boolean;
  /** "Set precision as displayed" (`<calcPr fullPrecision="0">`), mirrored so
   *  typed numbers round to their format as they are committed. */
  precisionAsDisplayed?: boolean;
  /** Live formula-reference highlights (desktop spreadsheets: colored borders on referenced
   *  cells while editing a formula). Empty when no formula edit is active. */
  editorRefs: EditorRefHighlight[];
  /** The selected chart or picture; while set, the cell cursor is hidden. */
  selectedObject: SelectedObject | null;
  /** The data range of the selected chart, by part; empty when no chart is selected. */
  chartSourceRefs: ChartSourceHighlight[];
  /** Which aggregate stats appear in the status bar for the active selection. */
  statusAggs: StatusAggKey[];
  /** Excel-style right-click status bar toggles beyond aggregates. */
  statusOptions: StatusBarOptions;
  /** Every AutoFilter range on the active sheet: the worksheet's own one (at
   *  most one) plus one per table. Each header row paints filter buttons. */
  filterRanges: Range[];
  /** Value-filter criteria keyed by filter range + column. Reapply uses this
   *  to recompute hidden rows after the sheet data changes. */
  filterCriteria: ValueFilterCriteria[];
  /** Sort order last applied inside each filter range; the filter buttons show
   *  its direction arrow and the file keeps it as the filter's `sortState`. */
  filterSorts?: FilterSortSpec[];
  /** Columns of each filter range whose dropdown button the file hides; their filter still
   *  applies. */
  filterHiddenButtons?: FilterHiddenButtons[];
  /** Visibility flag for the Watch Window panel. Session-only state — the
   *  panel itself reads `watch.watches` for content. */
  watchPanelOpen: boolean;
  /** Visibility flag for the Workbook Objects panel in its general (selection
   *  pane) use; false while it shows a PivotTable field list. Session-only. */
  workbookObjectsOpen: boolean;
  /** Visibility flag for the PivotTable field list. Session-only. */
  pivotFieldListOpen: boolean;
  /** Visibility flag for the Mac Comments pane. Session-only. */
  commentsPaneOpen: boolean;
  /** Whether the host shows the formula bar, as the toolbar last set it. */
  formulaBarVisible: boolean;
  /** Excel-style sheet background image URLs keyed by sheet index. These are
   *  painted behind cells for on-screen use and intentionally excluded from print. */
  sheetBackgroundImages: Map<number, string>;
  /** Selection and scroll left behind on each sheet that is not active, so
   *  returning to it restores the same view. Absent entry = never visited. */
  sheetViewMemos?: ReadonlyMap<number, SheetViewMemo>;
}

/** Per-sheet selection, scroll position, frozen-band origin and view mode. */
export interface SheetViewMemo {
  selection: SelectionSlice;
  rowStart: number;
  colStart: number;
  freezeOriginRow: number;
  freezeOriginCol: number;
  workbookView: WorkbookViewMode;
  zoomBeforePreview: number | null;
}

export interface ValueFilterCriteria {
  range: Range;
  byCol: number;
  /** Value filter: rows whose column value key is in this set are hidden. */
  hiddenValues: string[];
  /** Condition filter (number/text comparison). When present the criterion is
   *  evaluated per row and `hiddenValues` is ignored. Persisting it lets
   *  Reapply, sheet-view snapshots, and cross-column AND recompute honour
   *  condition filters the same way as value filters. */
  condition?: FilterConditionSpec;
  /** Color filter. When present, rows survive only when the target cell's fill
   *  or font color matches `color`. */
  color?: FilterColorSpec;
}

export interface FilterHiddenButtons {
  range: Range;
  /** Sheet columns whose header shows no filter button. */
  cols: number[];
}

export interface FilterSortSpec {
  range: Range;
  /** Sort levels, most significant first. */
  keys: FilterSortKey[];
}

/** One sort level of a filtered range: by value, in a custom list's order, or with one fill, font
 *  colour or conditional formatting icon first (last when descending). */
export interface FilterSortKey {
  byCol: number;
  direction: 'asc' | 'desc';
  sortOn?: 'cellColor' | 'fontColor' | 'cellIcon' | 'customList';
  /** The colour of a colour level, lower-cased; `NO_COLOR` for No Fill or Automatic. */
  color?: string;
  /** The icon of an icon level. */
  icon?: ConditionalIconRef;
  /** The list order of a custom-list level. */
  customList?: string[];
}

/** A filter by colour: rows whose cell fill or font colour is `color` (`NO_COLOR` for No Fill or an
 *  Automatic font colour), or whose conditional formatting draws `icon`. */
export type FilterColorSpec =
  | { kind: 'cellColor' | 'fontColor'; color: string }
  | { kind: 'cellIcon'; icon: ConditionalIconRef };

/** A number/text comparison used by an AutoFilter condition filter. Mirrors
 *  the operator set of the filter dropdown. */
export interface FilterConditionSpec {
  op:
    | 'equals'
    | 'notEquals'
    | 'contains'
    | 'notContains'
    | 'beginsWith'
    | 'notBeginsWith'
    | 'endsWith'
    | 'notEndsWith'
    | 'greaterThan'
    | 'greaterThanOrEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'between'
    | 'top10'
    | 'bottom10'
    | 'aboveAverage'
    | 'belowAverage'
    | 'datePeriod';
  /** Comparison operand; the lower bound for `between`, the item count or
   *  percentage for `top10`/`bottom10`, empty for the average operators and
   *  `datePeriod`. A date comparison holds the date's serial. */
  value: string;
  /** Upper bound of `between`. */
  value2?: string;
  /** What `top10`/`bottom10` count; items when omitted. */
  unit?: 'items' | 'percent';
  /** The relative period of `datePeriod`. */
  period?: DatePeriodKey;
  /** A second one-operand comparison on the same column, as a two-condition custom filter. */
  second?: { op: FilterComparisonOp; value: string };
  /** How `second` joins the first comparison; `and` when omitted. */
  join?: 'and' | 'or';
}

/** The one-operand comparisons a two-condition custom filter combines. */
export type FilterComparisonOp = Extract<
  FilterConditionSpec['op'],
  | 'equals'
  | 'notEquals'
  | 'contains'
  | 'notContains'
  | 'beginsWith'
  | 'notBeginsWith'
  | 'endsWith'
  | 'notEndsWith'
  | 'greaterThan'
  | 'greaterThanOrEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
>;

export type WorkbookViewMode = 'normal' | 'pageLayout' | 'pageBreakPreview';

/** Aggregate readouts available in the status bar. Spreadsheets ship these six. */
export type StatusAggKey = 'sum' | 'average' | 'count' | 'countNumbers' | 'min' | 'max';
export type StatusBarOptionKey =
  | 'capsLock'
  | 'numLock'
  | 'scrollLock'
  | 'uploadStatus'
  | 'macroRecording'
  | 'viewShortcuts'
  | 'zoom'
  | 'zoomSlider';

export interface StatusBarOptions {
  capsLock: boolean;
  numLock: boolean;
  scrollLock: boolean;
  uploadStatus: boolean;
  macroRecording: boolean;
  viewShortcuts: boolean;
  zoom: boolean;
  zoomSlider: boolean;
}

export interface FormatSlice {
  /** Per-cell format keyed by `addrKey`. Missing entries → defaults. */
  formats: Map<string, CellFormat>;
  /** Sparse worksheet-level font overrides. These are deliberately separate
   *  from `formats`: applying a font to all 1,048,576 × 16,384 cells must not
   *  materialise millions of empty cell records. */
  sheetFontOverrides?: Map<number, SheetFontOverride>;
  /** Sparse row/column style overrides created by full-axis selections. The
   *  map is separate from cell formats so a selected column or row never
   *  materialises the worksheet's millions of blank cells. */
  sheetAxisOverrides?: Map<number, SheetAxisFormatOverride>;
  /** Session-scoped custom named styles created from the Cell Styles gallery. */
  customCellStyles?: CustomCellStyle[];
  /** Validation rules too large to hold per cell (whole rows/columns, big
   *  blocks), kept by their `sqref` rectangles. A cell's own `validation`
   *  takes precedence over these. */
  rangeValidations?: RangeValidation[];
}

export interface MergesSlice {
  /** Per-anchor (top-left of merge) → range. Anchor key is the addrKey of the
   *  top-left cell. Cells inside the merge but not the anchor are tracked via
   *  `byCell` for fast hit-test. */
  byAnchor: Map<string, Range>;
  /** Reverse index: any cell inside a merge → its anchor key. */
  byCell: Map<string, string>;
}

export interface ConditionalSlice {
  rules: ConditionalRule[];
}

/** UI-level sparkline type; maps onto the engine `SparklineType`. */
export type SparklineKind = 'line' | 'column' | 'win-loss';

/** One sparkline: the host cell's data range and the group that styles it. */
export interface Sparkline {
  /** A1-style range, e.g. `B2:B12` or `Sheet2!B2:B12`. */
  source: string;
  /** Id of the group in `SparklineSlice.groups`. */
  group: string;
}

/** An engine sparkline group's settings: everything but its members and id. */
export type SparklineGroupSettings = Omit<
  import('@libraz/formulon').SparklineGroup,
  'sparklines' | 'id'
>;

export interface SparklineSlice {
  /** Per-host-cell sparkline keyed by `addrKey`. */
  sparklines: Map<string, Sparkline>;
  /** Settings of each group, keyed by group id. */
  groups: Map<string, SparklineGroupSettings>;
}

/** @deprecated Use `ChartKind` from `@libraz/formulon-cell/charts` instead. */
export type SessionChartKind = ChartKind;

/** Why a workbook chart is drawn as a frame and title instead of a chart. */
export type SessionChartUnsupportedReason = 'chartex' | 'multi-plot' | 'plot-type' | 'unparseable';

/** Projection of a workbook chart. The engine owns the chart; the store holds
 *  what the engine reports, re-read after every edit, recalc and structural
 *  change. Position and size come from `nativeAnchor` at draw time. */
export interface SessionChart extends Omit<ChartSpec, 'kind'> {
  /** Minted as `chart-native-${sheet}-${nativeObjectId}` when the chart is first
   *  read, and kept while the chart lives, across sheet moves. */
  id: string;
  /** Sheet hosting the chart, which can differ from the sheet of its data. */
  sheet: number;
  nativeObjectId: number;
  nativeAnchor: EngineDrawingAnchor;
  /** The chart's name in the file, as the engine gives it. */
  name?: string;
  kind: SessionChartKind | 'unsupported';
  /** The rectangle the series were split from; absent when no single range
   *  describes them. */
  source?: Range;
  /** Present when `kind` is `'unsupported'`. */
  unsupported?: { reason: SessionChartUnsupportedReason; title: string | null };
  /** A PivotChart: its series and data range follow the PivotTable. */
  pivotChart?: boolean;
  /** Series resolved against the current cell values. */
  data: ChartData;
}

export interface ChartsSlice {
  charts: readonly SessionChart[];
}

export type SessionShapeKind =
  | 'rectangle'
  | 'rounded-rectangle'
  | 'oval'
  | 'triangle'
  | 'diamond'
  | 'line'
  | 'arrow';

/** The dash style of a shape's outline. */
export type SessionShapeLineDash =
  | 'solid'
  | 'roundDot'
  | 'squareDot'
  | 'dash'
  | 'dashDot'
  | 'longDash'
  | 'longDashDot'
  | 'longDashDotDot'
  | 'dot'
  | 'sysDashDot'
  | 'sysDashDotDot';

/** The text direction a shape states (`a:bodyPr/@vert`); unset states none, which draws horizontal. */
export type SessionTextVert =
  | 'horz'
  | 'vert'
  | 'vert270'
  | 'eaVert'
  | 'wordArtVert'
  | 'wordArtVertRtl'
  | 'mongolianVert';

/** The vertical anchor of a shape's text (`a:bodyPr/@anchor`); unset states none, which draws top. */
export type SessionTextAnchor = 't' | 'ctr' | 'b' | 'just' | 'dist';

/** The alignment of a shape's text (`a:pPr/@algn`); unset states none, which draws left. */
export type SessionTextAlign = 'l' | 'ctr' | 'r' | 'just' | 'dist' | 'justLow' | 'thaiDist';

/** The theme font a shape's text takes: heading, body, or none (which Excel draws as body). */
export type SessionFontScheme = 'major' | 'minor' | 'none';

/** The text style a shape draws: its own font colour and size where it states them, else its
 *  style's. */
export interface SessionTextStyle {
  readonly color: SessionNativeColor;
  readonly sizePt: number;
  readonly scheme: SessionFontScheme;
}

/** The decoration at one end of a line. */
export type SessionLineEndType = 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';

/** A line end's width or length; an unstated size is medium. */
export type SessionLineEndSize = 'small' | 'medium' | 'large';

/** One decorated end of a line. */
export interface SessionLineEnd {
  readonly type: SessionLineEndType;
  readonly width?: SessionLineEndSize;
  readonly length?: SessionLineEndSize;
}

/** A colour as the file stores it, with the CSS colour it renders to. */
export interface SessionNativeColor {
  /** The colour as written back: a plain colour, or a base with its transforms. */
  readonly spec: Color | DrawingColorInput;
  readonly css: string;
}

/** Illustration overlay. Pictures with a nativeObjectId are stored in the workbook. */
export interface SessionIllustration {
  nativeObjectId?: number;
  /** False for an absolute anchor, which the engine cannot re-anchor. */
  nativeGeometryEditable?: boolean;
  imageBytes?: Uint8Array;
  imageFormat?: number;
  nativeAnchor?: EngineDrawingAnchor;
  id: string;
  kind: 'shape' | 'image';
  shape?: SessionShapeKind;
  src?: string;
  /** A picture's alt text; a shape's description in the file. */
  alt?: string;
  /** A shape's name in the file; unset takes the engine's default. */
  name?: string;
  /** The shape is a text box. */
  textBox?: boolean;
  /** The engine spec a copy of a saved shape is inserted from; cleared once inserted. */
  nativeSource?: EngineShapeInput;
  sheet: number;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  /** A shape's fill colour; a line's colour while `lineColor` is unset. */
  color?: string;
  /** A shape's outline colour. */
  lineColor?: string;
  /** The file's fill colour, written back as is while the fill still shows its `css`. */
  nativeFill?: SessionNativeColor;
  /** The file's outline colour, written back as is while the outline still shows its `css`. */
  nativeLine?: SessionNativeColor;
  /** The fill the shape's style draws while `color` is unset; the shape states none of its own. */
  nativeFillStyle?: SessionNativeColor;
  /** The outline colour and weight the shape's style draws while no outline colour is set. */
  nativeLineStyle?: SessionNativeColor & { readonly widthPt: number };
  /** A rounded rectangle's corner in 1/100000 of its shorter side, the file's own unit; unset draws
   *  the preset's default. Only a rounded rectangle has one. */
  cornerAdj?: number;
  /** A shape's outline weight in points; kept while the outline is off. */
  lineWidth?: number;
  /** The shape has No Outline; its weight stays in `lineWidth`. */
  lineHidden?: boolean;
  /** A shape's outline dash style; unset is solid. */
  lineDash?: SessionShapeLineDash;
  /** The decoration at a line's start, and at its end. An arrow is a line with a
   *  triangle at the end; the kind stands for that pair when neither is stated. */
  headEnd?: SessionLineEnd;
  tailEnd?: SessionLineEnd;
  /** A shape's text direction, kept as the file states it. */
  textVert?: SessionTextVert;
  /** A shape's text anchor and alignment, kept as the file states them. */
  textAnchor?: SessionTextAnchor;
  textAlign?: SessionTextAlign;
  /** A shape's text insets in points, kept as the file states them; unset draws 7.2/3.6 pt. */
  textInsetLeftPt?: number;
  textInsetTopPt?: number;
  textInsetRightPt?: number;
  textInsetBottomPt?: number;
  /** The text style the engine reads for the shape; never written back. */
  nativeTextStyle?: SessionTextStyle;
  /** A shape's fill opacity, opaque when unset; 0 is No Fill. */
  opacity?: number;
  /** A shape's text, lines joined with `\n`. */
  text?: string;
  /** A shape's or picture's rotation in degrees as the file stores it (may be
   *  negative or 360 and over), kept raw so it is written back unchanged; drawn
   *  normalised. */
  rotationDeg?: number;
  /** Flipped horizontally in its own frame, before the rotation. */
  flipH?: true;
  /** Flipped vertically in its own frame, before the rotation. */
  flipV?: true;
  /** A loaded shape the overlay can only approximate (unknown preset, bent
   *  connector, group): drawn as its bounding box, and only its anchor is
   *  written back. */
  nativeLocked?: boolean;
  /** The file's fill is one the cell cannot state (a shaded colour, gradient,
   *  pattern or picture); it is never written, so it stays as the file holds it. */
  nativeFillOther?: boolean;
  /** The file's outline is one the cell cannot state; only its weight and dash are written. */
  nativeLineOther?: boolean;
}

export interface IllustrationsSlice {
  illustrations: readonly SessionIllustration[];
}

/** The stacking order of every chart, picture and shape, back to front, by id.
 *  A sheet's stack is the subsequence of its objects. An id stays after its
 *  object is removed, so a restored object returns to its slot. */
export interface DrawingsSlice {
  order: readonly string[];
}

/** Cells the user has pinned in the Watch Window. Session-only — desktop spreadsheets
 *  parity: watches don't survive workbook close, and they aren't recorded
 *  in the undo stack. Order is insertion order. */
export interface WatchSlice {
  watches: readonly Addr[];
}

/** A single trace arrow drawn from a precedent or to a dependent.
 *  `kind: 'precedent'` arrows flow `from` (source cell) → `to` (active cell);
 *  `kind: 'dependent'` arrows flow `from` (active cell) → `to` (cell that
 *  reads from it). Painters distinguish the two visually. */
export interface TraceArrow {
  kind: 'precedent' | 'dependent';
  from: Addr;
  to: Addr;
}

/** Trace-precedents / trace-dependents arrows currently visible. Session-only;
 *  not recorded in the undo stack — spreadsheets keep trace arrows out of the
 *  history journal too. Each `tracePrecedents()` / `traceDependents()` call
 *  appends to `items`; `clearTraces()` empties the list. */
export interface TracesSlice {
  items: readonly TraceArrow[];
}

/** Per-cell triangle suppression for the error-indicator overlay. Key is
 *  `addrKey` (`sheet:row:col`). Session-only, NOT history-tracked — the spreadsheet's
 *  "Ignore Error" affordance only suppresses the marker for the current
 *  session and doesn't survive a reload. */
export interface ErrorIndicatorSlice {
  ignoredErrors: Set<string>;
  /** Excel-style "Circle Invalid Data" marks. Session-only; populated on demand
   *  from Data Validation > Circle Invalid Data and cleared by Clear
   *  Validation Circles. */
  validationCircles: Set<string>;
}

export interface PageSetupSlice {
  /** Per-sheet page-setup map, keyed by sheet index. Sheets without an
   *  entry fall back to `defaultPageSetup()`. History-tracked. */
  setupBySheet: Map<number, PageSetup>;
}

/** A single spreadsheet-style slicer attached to one column of one spreadsheet Table.
 *  `selected` is the user's current chip selection — empty array means "all
 *  values pass" (no filter). The optional `x`/`y` coordinates anchor the
 *  floating panel relative to the host; absent = default offset. */
export interface SlicerSpec {
  /** Unique id within the workbook. Used as React-style key + state map key. */
  id: string;
  /** Engine-side `TableSummary.name`. */
  tableName: string;
  /** Column header text (matches one of `TableSummary.columns`). */
  column: string;
  /** Current chip selection. Empty array == include-all. */
  selected: readonly string[];
  /** Optional anchor x relative to the host. */
  x?: number;
  /** Optional anchor y relative to the host. */
  y?: number;
  /** Optional panel size in pixels; the file stores it as the anchor's extent. */
  w?: number;
  h?: number;
  /** Sheet hosting the slicer; unset shows it on every sheet. */
  sheet?: number;
  caption?: string;
  /** Slicer style name; unset is no style. */
  style?: string;
  /** Number of chip columns. */
  columnCount?: number;
  /** The engine anchor the panel is drawn from, so it scrolls with the sheet. */
  nativeAnchor?: EngineDrawingAnchor;
  /** Engine slicer settings the panel does not model, kept so an update does
   *  not reset them. `name` identifies the slicer in the engine. */
  native?: SlicerNativeSettings;
}

export interface SlicerNativeSettings {
  name: string;
  rowHeight: number;
  sortOrder: number;
  crossFilter: number;
}

/** History-tracked slice carrying every active slicer. The collection is
 *  immutable — mutators rebuild the array. */
export interface SlicersSlice {
  slicers: readonly SlicerSpec[];
}

/** Session-level Format-as-Table overlays. Full ListObject authoring is
 *  engine-gated; this slice gives the UI spreadsheet-style table visuals today. */
export interface TablesSlice {
  tables: readonly TableOverlay[];
  customTableStyles?: readonly CustomTableStyle[];
  customPivotTableStyles?: readonly CustomTableStyle[];
  pivotTableStyles?: readonly PivotTableStyleAssignment[];
}

export interface SheetViewsSlice {
  views: readonly SheetView[];
  /** The named view shown, `TEMPORARY_SHEET_VIEW_ID` for the temporary view, null for Default. */
  activeViewId: string | null;
  /** The view New opened, until Keep names it or leaving it discards it. */
  temporary: SheetView | null;
  /** Default's state, held while a sheet view is shown in its place. */
  defaultView: SheetView | null;
}

/** A `<protectedRange>`. `range` is the first area; `extraAreas` holds the
 *  rest of a multi-area `sqref`. */
export interface AllowedEditRange {
  id: string;
  title: string;
  range: Range;
  extraAreas?: readonly Range[];
  /** Plain text typed this session; never written to a file. */
  password?: string;
  /** The 16-bit verifier of a loaded file's `password` attribute. */
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
  /** Opaque `securityDescriptor`, kept verbatim. */
  securityDescriptor?: string;
}

/** Workbook-level sheet-protection state. Each protected sheet is keyed by
 *  its index; the value records the supplied legacy password plus the
 *  permission flags mirrored from `<sheetProtection>`. Cell-level locks live
 *  on `CellFormat.locked`; this slice owns the sheet-side protection state. */
export interface SheetProtectionPermissions {
  objects?: boolean;
  scenarios?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
}

export interface SheetProtectionPasswordHash {
  algorithmName: string;
  hashValue: string;
  saltValue: string;
  spinCount: number;
}

export interface SheetProtectionState {
  /** Plain text typed this session; never written to a file. */
  password?: string;
  /** The 16-bit verifier (four hex digits) of a loaded file's `password`
   *  attribute. */
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
  permissions?: SheetProtectionPermissions;
}

/** Workbook structure lock (`lockStructure`); password fields as on
 *  `SheetProtectionState`. */
export interface WorkbookStructureProtectionState {
  password?: string;
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
}

/** The Locked flag of a sheet's row and column styles, read from the engine: what a cell with no
 *  format of its own inherits (row style first, then column style, else locked). */
export interface SheetAxisLocks {
  readonly rows: ReadonlyMap<number, boolean>;
  readonly cols: readonly {
    readonly first: number;
    readonly last: number;
    readonly locked: boolean;
  }[];
}

export interface ProtectionSlice {
  protectedSheets: Map<number, SheetProtectionState>;
  workbookStructure?: WorkbookStructureProtectionState;
  allowedEditRanges: readonly AllowedEditRange[];
  /** Password-guarded ranges unlocked this session; never saved or undone. */
  unlockedAllowedRanges?: ReadonlySet<string>;
  /** Per sheet, the lock its row and column styles give unformatted cells. */
  axisLocks?: ReadonlyMap<number, SheetAxisLocks>;
}

export interface ThreadedCommentsSlice {
  bySheet: ReadonlyMap<number, readonly import('@libraz/formulon').ThreadedComment[]>;
  persons: readonly import('@libraz/formulon').Person[];
}

export interface State {
  threadedComments: ThreadedCommentsSlice;
  viewport: ViewportSlice;
  selection: SelectionSlice;
  layout: LayoutSlice;
  data: DataSlice;
  ui: UiSlice;
  format: FormatSlice;
  merges: MergesSlice;
  conditional: ConditionalSlice;
  sparkline: SparklineSlice;
  charts: ChartsSlice;
  illustrations: IllustrationsSlice;
  drawings: DrawingsSlice;
  watch: WatchSlice;
  traces: TracesSlice;
  errorIndicators: ErrorIndicatorSlice;
  pageSetup: PageSetupSlice;
  slicers: SlicersSlice;
  tables: TablesSlice;
  sheetViews: SheetViewsSlice;
  protection: ProtectionSlice;
}
