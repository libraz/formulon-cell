import type { CellAddress, CellRect, Value } from '@libraz/formulon';
import type { AutoCorrectOptions } from '../../commands/autocorrect.js';
import type {
  EditablePredicateContext,
  InteractionPolicy,
} from '../../commands/interaction-policy.js';
import type { PrinterProfile } from '../../commands/printer-profile.js';
import type { SpellingService } from '../../commands/spelling.js';
import type { ExtensionInput } from '../../extensions/index.js';
import type { ThemeName } from '../../extensions/types.js';
import type { SpreadsheetUiOptions } from '../../extensions/ui-options.js';
import type { DeepPartial, Locale, Strings } from '../../i18n/strings.js';
import type { ContextMenuOptions } from '../../interact/context-menu-options.js';
import type { FunctionArgumentHelpProvider } from '../../interact/mac-formula-palette.js';
import type { OverlayOptions } from '../../interact/overlay-portal.js';
import type { StatusBarUploadStatus } from '../../interact/status-bar.js';
import type { ScreenClipCapture } from '../../mount/types.js';
import type { ChangeBatchResult } from '../change-batch.js';
import type { ChangedCell, ChangeOrigin, SheetRef, Workbook } from '../workbook.js';

/** Where the cursor may go, in either viewport mode. */
interface ViewportNavigation {
  /** The cells the cursor may move to: A1 ranges (text without a sheet name applies to every
   *  sheet; a list constrains only the sheets it names) or a predicate that receives `{ addr }`,
   *  as `policy.editable`'s does. Tab walks the fixed range, or else the bounding rectangle of the
   *  list. */
  readonly selectable?:
    | readonly string[]
    | ((ctx: Pick<EditablePredicateContext, 'addr'>) => boolean);
  /** `'editable'` moves Tab between the cells a policy lets the user edit. */
  readonly tabNavigation?: 'normal' | 'editable';
  /** At the last Tab stop, `'stop'` keeps focus in the grid and `'leave'` lets the browser move
   *  focus on. The default is `'stop'`, or `'leave'` when the grid is the spreadsheet's only
   *  region. Without a viewport range or selectable cells Tab has no edge, so in a grid-only
   *  mount the keyboard leaves through the page's own F6 or browser chrome; give the grid a
   *  viewport range or selectable cells to let Tab leave at the edge. It applies only while the
   *  grid handles keys (the `shortcuts` feature). */
  readonly tabBoundary?: 'stop' | 'leave';
}

/** The whole sheet; the Tab options take effect only with `selectable`. */
interface AutoViewport extends ViewportNavigation {
  readonly mode: 'auto';
}

/** A fixed range the view and the selection stay inside. */
interface FixedViewport extends ViewportNavigation {
  readonly mode: 'fixed';
  /** A1 range, optionally sheet-qualified (`'Input!A1:D20'`). */
  readonly range: string;
}

/** The visible region: the whole sheet, or a fixed range the selection stays inside. */
export type ViewportConfig = AutoViewport | FixedViewport;

/** The ribbon toolbar to mount inside the host; create it with `ribbon()` from `./toolbar`. */
export interface RibbonToolbarConfig {
  readonly kind: 'ribbon';
}

/** Host-side providers the spreadsheet calls; replace them with `update({ host })`. */
export interface HostProviders {
  /** The file name or title the Watch Window shows. */
  readonly workbookName?: () => string | null;
  /** Printer profiles the print and PDF flow chooses from. */
  readonly printerProfiles?: readonly PrinterProfile[];
  /** Id of the active printer profile; the best match for the page setup when omitted. */
  readonly printerProfileId?: string;
  /** Re-reads the printer list; called by `refreshPrinterProfiles()`. */
  readonly refreshPrinterProfiles?: () =>
    | readonly PrinterProfile[]
    | null
    | Promise<readonly PrinterProfile[] | null>;
  /** Captures a screen region for Insert > Screenshot; called by `captureScreenClip()`. */
  readonly captureScreenClip?: ScreenClipCapture;
  /** Per-argument help for the Mac formula palette. */
  readonly functionArgumentHelp?: FunctionArgumentHelpProvider;
}

/** A host formula hint: what autocomplete and the argument helper show for a name. It does not add
 *  a worksheet function; the calculator never calls it. */
export interface FormulaHint {
  /** Function name, matched case-insensitively. */
  readonly name: string;
  /** Argument labels; wrap an optional one in brackets (`'[step]'`). */
  readonly args?: readonly string[];
  readonly description?: string;
}

/** What `mount` takes. */
export interface SpreadsheetOptions {
  /** The workbook to show; the caller keeps owning it. Omitted: the instance creates and owns one. */
  readonly workbook?: Workbook;
  /** Fills the workbook the instance creates; not allowed together with `workbook`. */
  readonly seed?: (workbook: Workbook) => void;
  readonly ui?: SpreadsheetUiOptions;
  /** Restricts what the user may do; `null` lifts every restriction. */
  readonly policy?: InteractionPolicy | null;
  readonly viewport?: ViewportConfig;
  readonly contextMenu?: ContextMenuOptions;
  readonly overlays?: OverlayOptions;
  /** The ribbon to mount above the grid; `null` for none. */
  readonly toolbar?: RibbonToolbarConfig | null;
  readonly theme?: ThemeName;
  /**
   * UI language and the workbook's calculation profile. Defaults to `'en'`.
   *
   * The formula profile follows the tag's language subtag, and its region or script where the
   * profiles differ (`zh-TW`, `zh-Hant`), at `mount` and at `update` alike: `de-Latn-DE` and a
   * custom `de-brand` both select German. A tag whose language has no profile keeps the current
   * one (`update`) or the default (`mount`). To change UI text without moving the formula profile,
   * use `strings` or `i18n.override`.
   */
  readonly locale?: Locale | (string & {});
  /** Overrides on top of the locale's strings. */
  readonly strings?: DeepPartial<Strings>;
  readonly extensions?: readonly ExtensionInput[];
  readonly formulaHints?: readonly FormulaHint[];
  /** The spell checker Review > Spelling asks; by default a short list of common English typos,
   *  which passes every word of other languages. */
  readonly spelling?: SpellingService;
  /** AutoCorrect: the replacement lists per language and the switches. By default the desktop's
   *  symbol replacements, such as `(c)` → `©`. The user's edits update it and emit `update` with
   *  `source: 'user'`. */
  readonly autoCorrect?: AutoCorrectOptions;
  /** The user's custom lists, each a list of entries in order, which custom-list sorting and
   *  AutoFill follow after the locale's built-in day and month lists. Lists the user adds or deletes
   *  in the Custom Lists dialog update it and emit `update` with `source: 'user'`; the built-in
   *  lists are never part of it. */
  readonly customLists?: readonly (readonly string[])[];
  readonly host?: HostProviders;
  readonly uploadStatus?: StatusBarUploadStatus;
  readonly macroRecording?: boolean | null;
  /** Review > Show All Notes: draws every note, whatever each note's own Show/Hide state. A view
   *  preference of this spreadsheet; the workbook and its saved file do not change. The user's
   *  toggle updates it and emits `update` with `source: 'user'`. Defaults to `false`. */
  readonly showAllNotes?: boolean;
  /** Cancels the mount; an aborted signal rejects with its reason. */
  readonly signal?: AbortSignal;
}

/** What `update` takes: any option except the mount-only `seed` and `signal`. A `null` resets a
 *  nullable key to its default. */
export type SpreadsheetPatch = {
  readonly [K in Exclude<keyof SpreadsheetOptions, 'seed' | 'signal'>]?:
    | SpreadsheetOptions[K]
    | null;
};

/** The current selection. */
export interface SelectionState {
  /** Index of the active sheet. */
  readonly sheet: number;
  readonly active: CellAddress;
  /** The range the active cell is in. */
  readonly range: CellRect;
  /** Every selected range, the active one first. */
  readonly ranges: readonly CellRect[];
}

/** What a batch of host or user changes did, and where it came from. */
export interface ChangeEvent extends ChangeBatchResult {
  readonly origin: ChangeOrigin;
}

/** One cell whose value changed. */
export interface CellEvent {
  readonly sheet: number;
  readonly at: CellAddress;
  readonly value: Value;
  readonly origin: ChangeOrigin;
}

/** The instance now shows another workbook. */
export interface WorkbookEvent {
  readonly workbook: Workbook;
}

/** A recalculation ran; `cells` are the writes it answered (dependents are not listed). */
export interface RecalcEvent {
  readonly cells: readonly ChangedCell[];
}

/** These option keys were set. From `update` the keys are those the patch passed, whether or not
 *  a value differs from the current one; a `'user'` update lists a key only when its value changed. */
export interface UpdateEvent {
  readonly keys: readonly (keyof SpreadsheetPatch)[];
  /** `'api'` for a call to `update`; `'user'` when the user changed an option from the UI: the
   *  theme, the language, Show All Notes or AutoCorrect. */
  readonly source: 'api' | 'user';
}

/** A failure after `mount` resolved that no call could throw: an extension's setup, a host
 *  provider's rejection, a deferred engine failure (`'engine'`: a calculation that failed after an
 *  edit was applied, or while one was rolled back; the edit's outcome stands), or a workbook swap
 *  the mount could not make (`'workbook'`; the instance keeps its current workbook). */
export interface ErrorEvent {
  readonly error: unknown;
  readonly source: 'extension' | 'host' | 'engine' | 'workbook';
}

/** The print document of a sheet: a complete, self-contained HTML document whose `@page` rules
 *  carry the sheet's page setup. */
export interface SheetPrintDocument {
  /** The document, ready to load into a frame and print. */
  readonly html: string;
  /** The page setup as resolved values (paper size token, margins, scale, ...), so a caller can
   *  read what the document was built with without parsing the HTML. */
  readonly cssVars: Readonly<Record<string, string>>;
}

/** Events of a {@link SpreadsheetInstance}. */
export interface SpreadsheetInstanceEvents {
  change: ChangeEvent;
  cell: CellEvent;
  workbook: WorkbookEvent;
  recalc: RecalcEvent;
  error: ErrorEvent;
  update: UpdateEvent;
}

/** A host or import write: text as typed, or a value with an optional formula. `at` may be
 *  sheet-qualified; an omitted `sheet` means the active sheet. */
export type CellChange =
  | { readonly sheet?: SheetRef; readonly at: string | CellAddress; readonly input: string }
  | {
      readonly sheet?: SheetRef;
      readonly at: string | CellAddress;
      readonly value: Value;
      readonly formula?: string | null;
    };

/** How `applyChanges` treats the undo history: `'record'` makes the batch one undo step,
 *  `'reset'` clears the history afterwards. */
export interface ApplyChangesOptions {
  readonly history: 'reset' | 'record';
  readonly origin?: ChangeOrigin;
}
