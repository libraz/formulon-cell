import { type CalcMode, type ErrorCode, type FontScheme, WorkbookFormat } from '@libraz/formulon';
import type { History } from '../commands/history.js';
import { excelSerialFromParts } from '../format/date-serial.js';
import type { SpreadsheetStore } from '../store/store.js';
import { addrKey, parseAddrKey, rectOfRange } from './address.js';
import { CALC_MODE_AUTO_NO_TABLE, CALC_MODE_MANUAL, type CalcModeCode } from './calc-mode.js';
import { detectCapabilities } from './capabilities.js';
import { type ExternalLinkKind, externalLinkKindLabel } from './external-links.js';
import {
  emptyLoadDiagnostics,
  emptySaveDiagnostics,
  type LoadDiagnostics,
  loadDiagnosticsFromEngine,
  type SaveDiagnostics,
  saveDiagnosticsFromEngine,
} from './file-diagnostics.js';
import {
  engineFormulaText,
  localeOrdinalForSpreadsheetProfile,
  localizeFormula,
} from './function-locale.js';
import type { LoadOptions } from './loader.js';
import { isUsingStub, loadFormulon } from './loader.js';
import {
  attemptWrite,
  isEditApplied,
  isFormulonError,
  orFallback,
  orFallbackEdit,
  withWriteHook,
} from './result.js';
import { sheetHasCells } from './sheet-kind.js';
import { engineProfileIdFor, type SpreadsheetPlatform } from './spreadsheet-profile.js';
import { StoreMirror } from './store-mirror.js';
import type {
  Addr,
  CellRect,
  CellValue,
  EngineCapabilities,
  Formulon,
  FunctionMetadataProvider,
  Range,
  Sheet,
  SpreadsheetProfileId,
  Workbook,
} from './types.js';
import { fromEngineValue, fromRangeCell, writeCell } from './value.js';
import { installAnnotationsMethods } from './workbook-handle-annotations.js';
import { installChartsMethods } from './workbook-handle-charts.js';
import { installConditionalFormatMethods } from './workbook-handle-conditional-format.js';
import { installDataTablesMethods, isDataTableFormula } from './workbook-handle-data-tables.js';
import { installDrawingObjectsMethods } from './workbook-handle-drawing-objects.js';
import { installFormulasMethods } from './workbook-handle-formulas.js';
import { installLayoutMethods } from './workbook-handle-layout.js';
import { installPivotMethods } from './workbook-handle-pivot.js';
import { installPivotCacheMethods } from './workbook-handle-pivot-cache.js';
import { installPrintMethods } from './workbook-handle-print.js';
import { installProtectionMethods } from './workbook-handle-protection.js';
import { installStylesMethods } from './workbook-handle-styles.js';
import { installTableStylesMethods } from './workbook-handle-table-styles.js';
import { installTablesMethods } from './workbook-handle-tables.js';
import { installValidationMethods } from './workbook-handle-validation.js';

export type ChangeListener = (e: ChangeEvent) => void;

interface AtomicValueBatchMeta {
  readonly id: number;
  readonly index: number;
  readonly size: number;
  readonly formula: string | null;
}

export type ChangeEvent =
  | { kind: 'value'; addr: Addr; next: CellValue; atomicBatch?: AtomicValueBatchMeta }
  | { kind: 'recalc'; dirty: ReadonlySet<string> }
  | { kind: 'sheet-add'; index: number; name: string }
  | { kind: 'sheet-rename'; index: number; name: string }
  | { kind: 'sheet-remove'; index: number }
  | { kind: 'sheet-move'; from: number; to: number }
  | { kind: 'sheet-copy'; source: number; index: number; name: string };

/** A store-originated write the engine refused. */
export type WriteRefusal = { kind: 'sheetPr'; sheet: number };

/** Store slice a non-cell write through the public facade touched; the mount re-hydrates it. */
export type FacadeChangeKind =
  | 'format'
  | 'comments'
  | 'threadedComments'
  | 'layout'
  | 'view'
  | 'names'
  | 'table'
  | 'autoFilter'
  | 'drawing'
  | 'pivot'
  | 'sparklineGroups'
  | 'print'
  | 'cf'
  | 'validation'
  | 'protection'
  | 'calc';

/** A non-cell facade write: its kind, the sheet it touched (`null` for workbook scope) and, for a
 *  write to a range of cells, that range. */
export interface FacadeChange {
  readonly kind: FacadeChangeKind;
  readonly sheet: number | null;
  readonly range?: CellRect;
}

/** Snapshot of one cell's full state — enough to restore it on undo. */
export interface CellSnapshot {
  addr: Addr;
  value: CellValue;
  formula: string | null;
}

/** One literal/formula write accepted by the atomic adapter boundary. A
 * formula of `null` explicitly removes an existing formula. */
export interface CellPatch {
  readonly addr: Addr;
  readonly value: CellValue;
  readonly formula?: string | null;
}

interface CellPatchAtomicResult {
  readonly before: readonly CellSnapshot[];
  readonly after: readonly CellSnapshot[];
  readonly changed: readonly Addr[];
}

const UNDO_LIMIT = 100;

/** Functions whose result depends on which rows are hidden. */
/** Engine file format of each save format name. */
const SAVE_FORMAT = { xlsx: WorkbookFormat.Xlsx, xlsb: WorkbookFormat.Xlsb } as const;

/** Family and point size of a workbook font, as the public getters report it. */
type FontFace = { name: string; size: number };

/** Engine's size for a font record that states none. */
const UNSTATED_FONT_SIZE_PT = 11;

const sameCellValue = (a: CellValue, b: CellValue): boolean => {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case 'blank':
      return true;
    case 'number':
      return b.kind === 'number' && Object.is(a.value, b.value);
    case 'bool':
      return b.kind === 'bool' && a.value === b.value;
    case 'text':
      return b.kind === 'text' && a.value === b.value;
    case 'error':
      return b.kind === 'error' && a.code === b.code && a.text === b.text;
  }
};

const sameCellSnapshot = (a: CellSnapshot, b: CellSnapshot): boolean =>
  a.addr.sheet === b.addr.sheet &&
  a.addr.row === b.addr.row &&
  a.addr.col === b.addr.col &&
  a.formula === b.formula &&
  sameCellValue(a.value, b.value);

/** Options of `save` / `saveWithDiagnostics`. */
export interface WorkbookSaveOptions {
  /** An internal copy rather than a user save: skips the recalculation
   *  Manual mode runs before saving, so the live workbook stays as it was. */
  snapshot?: boolean;
}

/**
 * Boundary between the WASM Workbook and the rest of the UI. Nothing else
 * in the codebase touches the raw engine. Keeps the dispose contract honest.
 */
export class WorkbookHandle {
  readonly capabilities: EngineCapabilities;

  /** The platform an engine without profiles reports; a profile-capable engine reads it from its
   *  profile instead. */
  private profilelessPlatform: SpreadsheetPlatform = 'default';

  /** Desktop platform the workbook lays out for. On a profile-capable engine this is the
   *  profile's platform, so the engine's column geometry and this value cannot disagree; setting
   *  it moves the profile to that platform in the same language and recalculates. */
  get geometryPlatform(): SpreadsheetPlatform {
    const profile = this.spreadsheetProfileId();
    if (profile === null) return this.profilelessPlatform;
    return profile.startsWith('mac-') ? 'mac' : 'default';
  }

  set geometryPlatform(platform: SpreadsheetPlatform) {
    this.profilelessPlatform = platform;
    const profile = this.spreadsheetProfileId();
    if (profile === null || this.geometryPlatform === platform) return;
    const language = profile.slice(profile.indexOf('-') + 1);
    const next = `${platform === 'mac' ? 'mac' : 'windows'}-${language}` as SpreadsheetProfileId;
    // A manual-calculation book keeps its cached values, as the desktop leaves it at open.
    if (this.setSpreadsheetProfileId(next)) this.recalcAuto();
  }

  private readonly module: Formulon;

  private readonly wb: Workbook;

  private readonly listeners = new Set<ChangeListener>();

  private readonly refusalListeners = new Set<(refusal: WriteRefusal) => void>();
  private readonly calcFailureListeners = new Set<(error: unknown) => void>();
  private readonly facadeListeners = new Set<(change: FacadeChange) => void>();

  private disposed = false;
  private recoveryFailure: Error | null = null;
  private loadLosses: LoadDiagnostics = emptyLoadDiagnostics();
  private saveLosses: SaveDiagnostics = emptySaveDiagnostics();
  private nextAtomicBatchId = 1;

  /** Per-cell inverse history. Each setX pushes one entry; undo replays
   *  it back. Used as a fallback when no `History` is attached. When a
   *  shared History is attached (mount.ts does this), entries route there
   *  instead so format/layout/value undo stay in lockstep. */
  private undoStack: CellSnapshot[] = [];

  private redoStack: CellSnapshot[] = [];

  /** Suppresses journal capture while we're applying an undo/redo. */
  private replaying = false;

  /** Optional shared history. When set, every setX captures a before/after
   *  snapshot pair and pushes a closure entry instead of using the local
   *  stack. */
  private history: History | null = null;

  private readonly storeMirror = new StoreMirror(this);

  /** Host-injected localized function documentation, merged over the
   *  engine's structural `functionMetadata()` result. `null` until a host
   *  calls `setFunctionMetadataProvider`. */
  // biome-ignore lint/correctness/noUnusedPrivateClassMembers: read/written via the internals() cast in workbook-handle-formulas.ts
  private functionMetadataProvider: FunctionMetadataProvider | null = null;

  /** Depth of the enclosing `withBatchedRecalc` scopes. While above zero,
   *  writes only mark the batch dirty; one recalc runs on exit. */
  private recalcBatchDepth = 0;

  private pendingRecalc = false;

  /** The calc mode the outermost batch moved the engine off to defer calculation to its exit,
   *  or null while the engine holds the workbook's own mode. */
  private batchCalcMode: CalcModeCode | null = null;

  /** Value events of writes made while a batch holds Manual: announced once the batch's
   *  calculation has run, so no observer sees a pre-calculation value. */
  private heldValueEvents: Extract<ChangeEvent, { kind: 'value' }>[] = [];

  /** Cells written since the last recalc pass — the `recalc` event's payload. */
  private dirtySinceRecalc = new Set<string>();

  private constructor(module: Formulon, wb: Workbook) {
    this.module = module;
    this.wb = wb;
    this.capabilities = detectCapabilities(module);
    this.recalcDay = this.currentDay();
  }

  /** The day the workbook's calculation judges by: the pinned clock when one is set, else the
   *  local date. Read at each recalculation, so it moves when the values would. */
  private recalcDay: { readonly year: number; readonly month: number; readonly day: number };

  private currentDay(): { year: number; month: number; day: number } {
    const pinned = this.isStub ? null : orFallback(null, () => this.wb.getPinnedNow());
    if (pinned) return { year: pinned.year, month: pinned.month, day: pinned.day };
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() + 1, day: now.getDate() };
  }

  /** The serial of the day of the last recalculation (see `recalcDay`), the `today` of
   *  time-period conditional formats. NaN when the date has no serial. */
  recalcTodaySerial(): number {
    const date1904 = this.isStub ? false : orFallback(false, () => this.wb.getDate1904());
    const { year, month, day } = this.recalcDay;
    return excelSerialFromParts(year, month, day, { date1904 }) ?? Number.NaN;
  }

  /** Create a new workbook with the defaults `platform`'s desktop spreadsheet gives one for
   *  `locale`: the engine's profile for that pair states the font, row height and column width,
   *  and sheets added later take the same defaults. Rejects when the profile cannot load. A stub
   *  engine has no profiles, so a stub book carries no profile defaults. */
  static async createDefault(
    opts: LoadOptions & { locale?: string; platform?: SpreadsheetPlatform } = {},
  ): Promise<WorkbookHandle> {
    const { locale, platform = 'default', ...loadOptions } = opts;
    const module = await loadFormulon(loadOptions);
    const wb = isUsingStub(module)
      ? module.Workbook.createDefault()
      : module.Workbook.createForProfile(engineProfileIdFor(locale ?? 'en', platform));
    const handle = new WorkbookHandle(module, wb);
    handle.geometryPlatform = platform;
    handle.publishHostResults();
    return handle;
  }

  /** Load `.xlsx` / `.xlsb` bytes. Given `locale` or `platform`, the book opens under that
   *  pair's engine profile, so it needs no profile switch later and a manual-calculation book
   *  keeps the stale state the file carries. A stub engine has no profiles. */
  static async loadBytes(
    bytes: Uint8Array,
    opts: LoadOptions & { locale?: string; platform?: SpreadsheetPlatform } = {},
  ): Promise<WorkbookHandle> {
    const { locale, platform, ...loadOptions } = opts;
    const module = await loadFormulon(loadOptions);
    const underProfile = !isUsingStub(module) && (locale !== undefined || platform !== undefined);
    const wb = underProfile
      ? module.Workbook.load(bytes, {
          profileId: engineProfileIdFor(locale ?? 'en', platform ?? 'default'),
        })
      : module.Workbook.load(bytes);
    const handle = new WorkbookHandle(module, wb);
    if (platform !== undefined) handle.geometryPlatform = platform;
    handle.publishHostResults();
    handle.loadLosses = loadDiagnosticsFromEngine(wb.getDiagnostics());
    return handle;
  }

  /** Calculates the results host functions deliver after the edit that called them, once per
   *  delivery turn, as an edit does. A delivery with nothing left to calculate (a late result of a
   *  removed function) publishes nothing; Manual keeps `#BUSY!` until the next recalc. */
  private publishHostResults(): void {
    if (this.isStub) return;
    this.wb.setHostResultListener(() => {
      if (this.wb.hasDirtyCells()) this.recalcAuto();
    });
  }

  /** True when the JS fallback stub is providing the engine surface. */
  get isStub(): boolean {
    return isUsingStub(this.module);
  }

  get version(): string {
    return this.module.getVersion();
  }

  /**
   * Font a cell falls back to when its format states no family or size — the
   * baseline every authored font record is built from, and the one stripped
   * back out when engine records are hydrated into the store.
   *
   * Font 0 is that record, for a loaded workbook and for a new one alike —
   * a new book's comes from its engine profile.
   */
  get workbookDefaultFont(): (FontFace & { scheme?: FontScheme }) | null {
    this.assertAlive();
    const font = this.getFontRecord(0);
    if (!font) return null;
    return { name: font.name, size: font.sizePt ?? UNSTATED_FONT_SIZE_PT, scheme: font.scheme };
  }

  /**
   * Font used for display when a cell has no explicit family or size.  This is
   * deliberately resolved through the current workbook theme, while
   * `workbookDefaultFont` remains the raw record used for writeback so a
   * theme-linked `scheme` is never lost.
   *
   * The returned size is still in native points. Callers that paint or measure
   * cells must convert it to CSS pixels at that surface boundary.
   */
  get workbookDisplayFont(): FontFace | null {
    this.assertAlive();
    const resolved = this.getResolvedFontRecord(0);
    if (resolved) return { name: resolved.name, size: resolved.sizePt ?? UNSTATED_FONT_SIZE_PT };
    const fallback = this.workbookDefaultFont;
    return fallback ? { name: fallback.name, size: fallback.size } : null;
  }

  get sheetCount(): number {
    this.assertAlive();
    return this.wb.sheetCount;
  }

  sheetName(idx: number): string {
    this.assertAlive();
    return this.wb.hasSheet(idx) ? this.ws(idx).name : `Sheet${idx + 1}`;
  }

  /** Index of the sheet named `name` under the engine's name-identity rule; null when none. */
  sheetIndexByName(name: string): number | null {
    this.assertAlive();
    return this.wb.hasSheet(name) ? this.wb.sheet(name).index : null;
  }

  /** Append a new empty sheet. Returns the index of the newly added sheet,
   *  or -1 on failure. Emits a `sheet-add` event so the UI can append a tab. */
  addSheet(name?: string): number {
    this.assertAlive();
    const proposed = name ?? this.uniqueSheetName();
    const idx = orFallbackEdit(-1, () => this.wb.addSheet(proposed).index);
    if (idx < 0) return -1;
    this.emit({ kind: 'sheet-add', index: idx, name: proposed });
    return idx;
  }

  /** Rename the sheet at `idx`. Returns false on failure (e.g. duplicate name)
   *  or when the engine doesn't expose `renameSheet`. Emits `sheet-rename`. */
  renameSheet(idx: number, name: string): boolean {
    this.assertAlive();
    if (!this.capabilities.sheetMutate || !this.wb.hasSheet(idx)) return false;
    if (!attemptWrite(() => this.ws(idx).rename(name))) return false;
    this.emit({ kind: 'sheet-rename', index: idx, name });
    return true;
  }

  /** Remove the sheet at `idx`. Returns false on failure (e.g. last sheet) or
   *  when the engine doesn't expose `removeSheet`. Emits `sheet-remove`. */
  removeSheet(idx: number): boolean {
    this.assertAlive();
    if (!this.capabilities.sheetMutate || !this.wb.hasSheet(idx)) return false;
    if (!attemptWrite(() => this.wb.removeSheet(idx))) return false;
    this.emit({ kind: 'sheet-remove', index: idx });
    return true;
  }

  /** Move the sheet at `from` to position `to` (post-removal index). Returns
   *  false on failure or when the engine doesn't expose `moveSheet`. Emits
   *  `sheet-move`. */
  moveSheet(from: number, to: number): boolean {
    this.assertAlive();
    const count = this.wb.sheetCount;
    if (!this.capabilities.sheetMutate || !this.wb.hasSheet(from)) return false;
    if (!Number.isInteger(to) || to < 0 || to >= count) return false;
    // `move` names a position of the current list; `to` is the final one.
    if (!attemptWrite(() => this.ws(from).move(to > from ? to + 1 : to))) return false;
    this.emit({ kind: 'sheet-move', from, to });
    return true;
  }

  /** Copy the sheet at `source` so the copy lands at `before` (the sheet count
   *  appends), named `name` or, when omitted, by the engine (`Src (2)`).
   *  Returns the copy's index, or -1 on failure or when the engine doesn't
   *  mutate sheets. The active sheet does not change. Emits `sheet-copy`. */
  copySheet(source: number, before: number, name?: string): number {
    this.assertAlive();
    const count = this.wb.sheetCount;
    if (!this.capabilities.sheetMutate || !this.wb.hasSheet(source)) return -1;
    if (!Number.isInteger(before) || before < 0 || before > count) return -1;
    let index: number;
    let copied: string;
    this.beforeEngineWrite();
    try {
      const sheet = this.wb.copySheet(source, {
        insertBefore: before,
        ...(name !== undefined ? { newName: name } : {}),
      });
      index = sheet.index;
      copied = sheet.name;
    } catch (e) {
      if (!isFormulonError(e)) throw e;
      return -1;
    }
    this.emit({ kind: 'sheet-copy', source, index, name: copied });
    return index;
  }

  private uniqueSheetName(): string {
    const existing = new Set(this.wb.listSheets().map((ws) => ws.name));
    let i = this.wb.sheetCount + 1;
    while (existing.has(`Sheet${i}`)) i += 1;
    return `Sheet${i}`;
  }

  getValue(a: Addr): CellValue {
    this.assertAlive();
    if (!this.wb.hasSheet(a.sheet)) return { kind: 'blank' };
    try {
      return fromEngineValue(this.ws(a.sheet).getTypedValue(a.row, a.col));
    } catch (e) {
      if (!isFormulonError(e)) throw e;
      return { kind: 'blank' };
    }
  }

  /** Wire a shared history into cell writes. Pass `null` to detach. The local
   *  fallback stack is cleared whenever attachment changes — entries from one
   *  source must not interleave with the other. */
  attachHistory(h: History | null): void {
    this.history = h;
    this.undoStack.length = 0;
    this.redoStack.length = 0;
  }

  /** Attach the owning spreadsheet store so changes to formats, AutoFilter and
   * page-setup state are immediately mirrored to the engine before an `.xlsx`
   * can be saved. */
  attachStore(store: SpreadsheetStore | null): void {
    this.storeMirror.attach(store);
  }

  /** Detach only the expected owner. A stale asynchronous mount must not
   *  unsubscribe a newer spreadsheet using the same external workbook. */
  detachStore(expectedStore: SpreadsheetStore): void {
    this.storeMirror.detach(expectedStore);
  }

  /** Re-read `sheet`'s shapes into the attached store after an edit that can move them. */
  refreshDrawings(sheet: number): void {
    this.storeMirror.refreshDrawings(sheet);
  }

  /** Runs hydration without turning imported filter XML or print settings
   * into a UI-authored replacement. The store subscription still records the
   * new baseline. */
  withEngineSyncMuted<T>(fn: () => T): T {
    return this.storeMirror.withMuted(fn);
  }

  setNumber(a: Addr, value: number): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setNumber(a.row, a.col, value),
      () => ({ kind: 'number', value }),
    );
  }

  setText(a: Addr, value: string): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setText(a.row, a.col, value),
      () => ({ kind: 'text', value }),
    );
  }

  setBool(a: Addr, value: boolean): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setBool(a.row, a.col, value),
      () => ({ kind: 'bool', value }),
    );
  }

  setError(a: Addr, errorCode: number): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setError(a.row, a.col, errorCode as ErrorCode),
      () => this.getValue(a),
    );
  }

  setBlank(a: Addr): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setBlank(a.row, a.col),
      () => ({ kind: 'blank' }),
    );
  }

  setFormula(a: Addr, formula: string): void {
    this.assertAlive();
    this.writeCell(
      a,
      () => this.ws(a.sheet).setFormula(a.row, a.col, this.formulaForEngine(formula)),
      () => this.getValue(a),
    );
  }

  /** One journaled cell write: the engine write, its recalc and the value event. A calculation
   *  that fails after the engine kept the write still journals and announces it, then throws. */
  private writeCell(a: Addr, write: () => void, next: () => CellValue): void {
    let calcFailure: unknown = null;
    this.withJournal(a, () => {
      this.beforeEngineWrite();
      try {
        write();
      } catch (e) {
        if (!isEditApplied(e)) throw e;
        calcFailure = e;
      }
      if (calcFailure === null) this.scheduleRecalc(a);
      else this.dirtySinceRecalc.add(addrKey(a));
      this.emit({ kind: 'value', addr: a, next: next() });
    });
    if (calcFailure !== null) throw calcFailure;
  }

  /**
   * Render canonical stored formula text with the active profile's display
   * grammar for formula-bar and inline-editor display. This does not change
   * `cellFormula`, save output, or any formula used for engine references.
   */
  getFormulaForDisplay(formula: string): string {
    this.assertAlive();
    // formulon 0.13 can localize the complete formula grammar (function
    // names, separators, decimal literals, booleans, and error spellings).
    // Use that surface when present; the alias-only helper below remains the
    // compatibility path for older engine packages.
    if (this.capabilities.formulaLocale) return this.localizeFormulaText(formula);
    return localizeFormula(
      this,
      formula,
      localeOrdinalForSpreadsheetProfile(this.spreadsheetProfileId()),
    );
  }

  /** Apply a set of cell writes as one adapter transaction. The raw engine is
   * written without the ordinary per-cell journal/event path, then recalculated
   * once. A setter or read-back failure restores touched cells and repairs
   * dependent caches before reporting rejection; a failed repair pass goes to
   * `subscribeCalcFailures` and the rejection still stands. A calculation
   * failure after every write landed keeps the edits, leaves them dirty and
   * goes to `subscribeCalcFailures`. If a restore write fails, the handle rejects subsequent reads/writes until
   * it is replaced. */
  applyCellPatchAtomic(patches: readonly CellPatch[]): CellPatchAtomicResult {
    this.assertAlive();
    const unique = new Map<string, { patch: CellPatch }>();
    for (const patch of patches) {
      const addr = patch.addr;
      if (
        !Number.isInteger(addr.sheet) ||
        !Number.isInteger(addr.row) ||
        !Number.isInteger(addr.col) ||
        addr.sheet < 0 ||
        addr.row < 0 ||
        addr.col < 0
      ) {
        throw new Error('applyCellPatchAtomic: invalid address');
      }
      const key = addrKey(addr);
      unique.set(key, {
        patch:
          typeof patch.formula === 'string'
            ? { ...patch, formula: this.formulaForEngine(patch.formula) }
            : patch,
      });
    }

    const requested = [...unique.values()];
    const beforeSnapshots = this.captureCellSnapshots(requested.map((entry) => entry.patch.addr));
    const entries = requested.map((entry, index) => ({
      ...entry,
      before: beforeSnapshots[index] as CellSnapshot,
    }));
    const before = entries.map((entry) => entry.before);
    const changedEntries = entries.filter((entry) => {
      const formula = entry.patch.formula ?? null;
      return !sameCellSnapshot(entry.before, {
        addr: entry.patch.addr,
        value: entry.patch.value,
        formula,
      });
    });
    if (changedEntries.length === 0) {
      return { before, after: before, changed: [] };
    }

    for (const entry of changedEntries) this.noteWriteBefore(entry.before);
    const pendingBefore = this.pendingRecalc;
    const dirtyBefore = new Set(this.dirtySinceRecalc);
    const manual = this.isManualCalcMode();
    let after: CellSnapshot[] = [];
    let calcFailure: unknown = null;
    try {
      let written = false;
      try {
        // The patch is one edit: the engine calculates once, when the deferring scope closes.
        this.withDeferredCalc(() => {
          for (const entry of changedEntries) {
            this.writeRawCell(entry.patch.addr, entry.patch.value, entry.patch.formula ?? null);
            this.dirtySinceRecalc.add(addrKey(entry.patch.addr));
          }
          written = true;
        });
      } catch (error) {
        // Closing the scope can calculate; a failure there leaves every write in place.
        if (!written) throw error;
        calcFailure = error;
      }
      // In manual calculation mode, engine dirty flags remain pending but no
      // automatic recalc event is emitted, matching ordinary setters. Inside a
      // batch the outermost scope settles.
      if (!manual && this.recalcBatchDepth > 0) this.pendingRecalc = true;
      else {
        if (!manual && calcFailure === null) {
          try {
            this.settleEngine();
          } catch (error) {
            calcFailure = error;
          }
        }
        this.pendingRecalc = false;
      }
      after = this.captureCellSnapshots(entries.map((entry) => entry.patch.addr));
    } catch (error) {
      // Restore in reverse order. Direct engine calls intentionally bypass the
      // journal and event paths, so rollback cannot create observable events.
      let restoreFailure: unknown = null;
      let repairFailure: unknown = null;
      try {
        this.withDeferredCalc(() => {
          for (let i = changedEntries.length - 1; i >= 0; i -= 1) {
            const entry = changedEntries[i];
            if (!entry) continue;
            try {
              this.writeRawCell(entry.patch.addr, entry.before.value, entry.before.formula);
            } catch (restoreError) {
              restoreFailure ??= restoreError;
            }
          }
        });
      } catch (scopeError) {
        // Restore writes report themselves above; what is left is the scope's closing calculation.
        repairFailure ??= scopeError;
      }
      this.pendingRecalc = pendingBefore;
      this.dirtySinceRecalc = dirtyBefore;
      if (!manual && repairFailure === null) {
        try {
          // A failed C++ recalc may have changed dependent caches before
          // returning an error. Restore the inputs first, then force one
          // repair pass before reporting the original transaction failure.
          this.settleEngine();
        } catch (repairError) {
          repairFailure = repairError;
        }
      }
      if (restoreFailure) {
        const detail =
          restoreFailure instanceof Error ? restoreFailure.message : 'engine rollback failed';
        this.recoveryFailure = new Error(`applyCellPatchAtomic rollback failed: ${detail}`);
        throw this.recoveryFailure;
      }
      if (repairFailure !== null) this.reportCalcFailure(repairFailure);
      throw error;
    }

    const changed = changedEntries.map((entry) => entry.patch.addr);
    const changedSet = new Set(changedEntries);
    const atomicBatchId = this.nextAtomicBatchId;
    this.nextAtomicBatchId += 1;
    const atomicBatchSize = changedEntries.length;
    let atomicBatchIndex = 0;
    for (let i = 0; i < entries.length; i += 1) {
      const entry = entries[i];
      const snapshot = after[i];
      if (!entry || !snapshot || !changedSet.has(entry)) continue;
      this.emit({
        kind: 'value',
        addr: entry.patch.addr,
        next: { ...snapshot.value },
        atomicBatch: {
          id: atomicBatchId,
          index: atomicBatchIndex,
          size: atomicBatchSize,
          formula: snapshot.formula,
        },
      });
      atomicBatchIndex += 1;
    }
    if (calcFailure !== null) this.reportCalcFailure(calcFailure);
    else if (!manual) this.emitRecalc();
    return { before, after, changed };
  }

  /** Coalesce the recalcs of a multi-cell write into a single pass. Bulk
   *  writers (paste, fill, sort, structure edits) wrap their loop in this so
   *  an N-cell write costs one recalc instead of N. Scopes nest; the recalc
   *  runs when the outermost one exits, including on a thrown error so a
   *  partially-applied write is never left stale. An explicit `recalc()`
   *  inside the scope still runs immediately and supersedes what is pending.
   *  The engine calculates a workbook with a circular reference on every edit
   *  in an automatic mode, so the scope holds it in Manual from its first
   *  write to its exit; a scope that writes nothing calculates nothing. */
  withBatchedRecalc<T>(fn: () => T): T {
    this.recalcBatchDepth += 1;
    let result: T;
    try {
      result =
        this.recalcBatchDepth === 1 ? withWriteHook(() => this.beforeEngineWrite(), fn) : fn();
    } catch (error) {
      // The caller must see fn's error even if the settling recalc also throws.
      this.recalcBatchDepth -= 1;
      try {
        this.settleBatchedRecalc();
      } catch {
        // superseded by `error`
      }
      throw error;
    }
    this.recalcBatchDepth -= 1;
    this.settleBatchedRecalc();
    return result;
  }

  /** Internal hook: called before an engine write. Inside a batch, the first one moves an
   *  automatic workbook to Manual until the outermost scope exits. */
  beforeEngineWrite(): void {
    if (this.recalcBatchDepth === 0 || this.batchCalcMode !== null || this.disposed) return;
    const mode = this.calcMode();
    if (mode === null || mode === CALC_MODE_MANUAL) return;
    this.wb.setCalcMode(CALC_MODE_MANUAL as CalcMode);
    this.batchCalcMode = mode;
  }

  /** Runs `fn` as one batch scope whose writes the engine calculates once, at its exit. */
  private withDeferredCalc(fn: () => void): void {
    this.recalcBatchDepth += 1;
    try {
      this.beforeEngineWrite();
      fn();
    } finally {
      this.recalcBatchDepth -= 1;
      if (this.recalcBatchDepth === 0) this.restoreBatchCalcMode();
    }
  }

  /** Puts back the mode the batch deferred calculation from; in a workbook with a circular
   *  reference the engine calculates the batch's writes as it does. */
  private restoreBatchCalcMode(): void {
    const mode = this.batchCalcMode;
    if (mode !== null) {
      this.batchCalcMode = null;
      this.wb.setCalcMode(mode as CalcMode);
    }
    this.releaseHeldValues();
  }

  /** Announces the held value events in write order, each with the cell's value as it reads now. */
  private releaseHeldValues(): void {
    const held = this.heldValueEvents;
    if (held.length === 0) return;
    this.heldValueEvents = [];
    const sheets = this.wb.sheetCount;
    for (const e of held) {
      this.emit(e.addr.sheet < sheets ? { ...e, next: this.getValue(e.addr) } : e);
    }
  }

  private settleBatchedRecalc(): void {
    if (this.recalcBatchDepth !== 0 || this.disposed) return;
    this.restoreBatchCalcMode();
    if (this.pendingRecalc) this.recalcAuto();
  }

  /** Recompute after a row/column visibility change. The engine dirties
   *  SUBTOTAL/AGGREGATE cells itself but never recalcs on its own; inside a
   *  batch the pass waits for the outermost exit. */
  noteVisibilityChanged(): void {
    this.assertAlive();
    if (this.recalcBatchDepth > 0) {
      this.pendingRecalc = true;
      return;
    }
    this.recalcAuto();
  }

  /** Recompute after a write at `a`, or leave it to the enclosing batch.
   *  Always a full pass: the engine only evaluates cells it has marked dirty,
   *  so this is already incremental, and unlike `partialRecalc` it can't leave
   *  an off-screen dependent holding a stale value. */
  private scheduleRecalc(a: Addr): void {
    this.dirtySinceRecalc.add(addrKey(a));
    if (this.recalcBatchDepth > 0) {
      this.pendingRecalc = true;
      return;
    }
    this.recalcAuto();
  }

  /** True while the workbook sits in Manual calc mode, where edits accumulate
   *  as engine-side dirty cells until someone asks for a recalc. */
  private isManualCalcMode(): boolean {
    return this.calcMode() === CALC_MODE_MANUAL;
  }

  /** Recalc triggered by an edit rather than by the user. Skipped in Manual
   *  calc mode; `recalc()` stays unconditional so Calculate Now (F9) works
   *  from any mode. */
  recalcAuto(): void {
    this.assertAlive();
    if (this.isManualCalcMode()) {
      // The engine keeps the dirty flags, so the next recalc still catches up.
      this.pendingRecalc = false;
      return;
    }
    this.pendingRecalc = false;
    this.settleEngine();
    this.emitRecalc();
  }

  /** Calculates what an automatic-mode edit left dirty. An edit to a workbook with a circular
   *  reference has calculated already; an explicit recalc would advance its cycles again. */
  private settleEngine(): void {
    if (!this.isStub && !this.wb.hasDirtyCells()) return;
    this.wb.recalc();
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  /** Legacy local undo. Returns false when a shared History is attached —
   *  callers should use `History.undo()` directly in that case. */
  undo(): boolean {
    this.assertAlive();
    if (this.history) return false;
    const snap = this.undoStack.pop();
    if (!snap) return false;
    const current = this.captureSnapshot(snap.addr);
    this.replay(snap);
    this.redoStack.push(current);
    return true;
  }

  redo(): boolean {
    this.assertAlive();
    if (this.history) return false;
    const snap = this.redoStack.pop();
    if (!snap) return false;
    const current = this.captureSnapshot(snap.addr);
    this.replay(snap);
    this.undoStack.push(current);
    return true;
  }

  /** Calculate Now (F9). The engine's pass computes data tables itself
   *  except under Automatic Except for Data Tables, where F9 asks for them. */
  recalc(): void {
    this.runRecalc(true, false);
  }

  /** Calculate Full (Ctrl+Alt+F9): every formula, whether or not the engine holds it dirty. */
  recalcFull(): void {
    this.runRecalc(true, true);
  }

  private runRecalc(withDataTables: boolean, full: boolean): void {
    this.assertAlive();
    // A full pass covers whatever a batch had queued up.
    this.pendingRecalc = false;
    if (full) this.wb.recalcFull();
    else this.wb.recalc();
    if (
      withDataTables &&
      this.capabilities.dataTables &&
      this.calcMode() === CALC_MODE_AUTO_NO_TABLE
    ) {
      this.wb.recalcDataTables();
    }
    this.emitRecalc();
  }

  /** Recompute only formulas whose dependency closure intersects the given
   *  rectangle. Returns the number of cells the engine actually evaluated, or
   *  `null` when the engine doesn't expose `partialRecalc`. Falls back to a
   *  full `recalc()` on engines without the capability so callers can use
   *  this as a drop-in optimization.
   *
   *  Opt-in only: dirty cells outside the rectangle stay dirty and keep their
   *  previous value until a later pass reaches them, so this is for hosts that
   *  knowingly trade freshness off screen for a faster first paint. Cell
   *  writes never take this path. */
  partialRecalc(
    sheet: number,
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
  ): number | null {
    this.assertAlive();
    if (!this.capabilities.partialRecalc) {
      this.recalc();
      return null;
    }
    const recomputed = this.ws(sheet).recalcViewport({ firstRow, firstCol, lastRow, lastCol });
    this.emitRecalc();
    return recomputed;
  }

  /** Iterate over every populated cell on a sheet. Used for initial paint.
   *  Yields nothing for a sheet that is not a worksheet.
   *  Loaded PivotTables are projected after physical cells so the evaluated
   *  layout is what the grid displays when a pivot overlaps cached values. */
  *cells(sheet: number): Generator<{ addr: Addr; value: CellValue; formula: string | null }> {
    if (!sheetHasCells(this, sheet)) return;
    yield* this.physicalCells(sheet);
    yield* this.pivotCells(sheet);
  }

  /** Iterate over cells physically stored by the workbook model, excluding
   *  evaluated overlays such as PivotTable projections. */
  *physicalCells(
    sheet: number,
  ): Generator<{ addr: Addr; value: CellValue; formula: string | null }> {
    this.assertAlive();
    if (!sheetHasCells(this, sheet)) return;
    for (const e of this.ws(sheet).listCells()) {
      yield {
        addr: { sheet, row: e.row, col: e.col },
        value: fromRangeCell(e),
        formula: e.formula,
      };
    }
  }

  /** Read populated cells within a range, including evaluated spill cells and pivot overlays. */
  *cellsInRange(
    range: Range,
    pageSize = 65536,
  ): Generator<{ addr: Addr; value: CellValue; formula: string | null }> {
    this.assertAlive();
    if (!Number.isInteger(pageSize) || pageSize < 1 || pageSize > 65536) {
      throw new RangeError('cellsInRange pageSize must be between 1 and 65536');
    }
    if (!this.capabilities.rangeEnumeration) {
      for (const entry of this.cells(range.sheet)) {
        if (
          entry.addr.row >= range.r0 &&
          entry.addr.row <= range.r1 &&
          entry.addr.col >= range.c0 &&
          entry.addr.col <= range.c1
        )
          yield entry;
      }
      return;
    }
    let cursor: number | null = null;
    const cursors = new Set<number>();
    do {
      const result = this.ws(range.sheet).getCellsInRange(rectOfRange(range), {
        cursor,
        limit: pageSize,
      });
      for (const entry of result.cells) {
        yield {
          addr: { sheet: range.sheet, row: entry.row, col: entry.col },
          value: fromRangeCell(entry),
          formula: entry.formula,
        };
      }
      cursor = result.nextCursor;
      if (cursor !== null) {
        if (cursors.has(cursor)) throw new Error('getCellsInRange returned a repeated cursor');
        cursors.add(cursor);
      }
    } while (cursor !== null);
    for (const entry of this.pivotCells(range.sheet)) {
      if (
        entry.addr.row >= range.r0 &&
        entry.addr.row <= range.r1 &&
        entry.addr.col >= range.c0 &&
        entry.addr.col <= range.c1
      )
        yield entry;
    }
  }

  /** Stored formula in relative R1C1 notation, including the leading equals sign. */
  cellFormulaR1C1(a: Addr): string | null {
    this.assertAlive();
    if (!this.capabilities.formulaR1C1 || !this.wb.hasSheet(a.sheet)) return null;
    return orFallback(null, () => this.ws(a.sheet).getFormulaR1C1(a.row, a.col));
  }

  cellFormula(a: Addr): string | null {
    this.assertAlive();
    if (this.capabilities.formulaRead) return this.ws(a.sheet).getFormula(a.row, a.col);
    for (const e of this.ws(a.sheet).listCells()) {
      if (e.row === a.row && e.col === a.col) return e.formula;
    }
    return null;
  }

  /** Read formulas for unique requested cells using sparse direct reads when
   * available, or one physical enumeration per touched sheet. Missing cells
   * and physical literals are represented by null, and the returned map keeps
   * the first occurrence order of the requested addresses. TABLE formulas are
   * resolved through physical entries because direct reads may synthesize them. */
  cellFormulas(addrs: readonly Addr[]): ReadonlyMap<string, string | null> {
    this.assertAlive();
    return this.readFormulaMap(addrs, false);
  }

  /** Strict formula enumeration used only by the atomic snapshot boundary.
   * Unlike the public best-effort reader, a failed physical entry cannot be
   * mistaken for a literal cell while a transaction is in flight. */
  private readAtomicFormulas(addrs: readonly Addr[]): ReadonlyMap<string, string | null> {
    return this.readFormulaMap(addrs, true);
  }

  private readFormulaMap(
    addrs: readonly Addr[],
    strict: boolean,
  ): ReadonlyMap<string, string | null> {
    const requested = new Map<string, Addr>();
    for (const a of addrs) requested.set(addrKey(a), a);
    const formulas = new Map<string, string | null>();
    if (requested.size === 0) return formulas;

    const bySheet = new Map<number, Map<string, string>>();
    for (const [key, a] of requested) {
      formulas.set(key, null);
      let sheet = bySheet.get(a.sheet);
      if (!sheet) {
        sheet = new Map();
        bySheet.set(a.sheet, sheet);
      }
      sheet.set(`${a.row}:${a.col}`, key);
    }

    for (const [sheet, targets] of bySheet) {
      let ws: Sheet;
      try {
        ws = this.ws(sheet);
      } catch (error) {
        if (!strict) throw error;
        const message = error instanceof Error ? error.message : 'sheet read failed';
        throw new Error(`atomic formula read at sheet:${sheet}: ${message}`);
      }

      if (this.capabilities.formulaRead) {
        // A cell outside the used range holds no formula, so only the targets inside it cost a read.
        let used: CellRect | null;
        try {
          used = ws.getUsedRange();
        } catch (error) {
          if (strict) {
            const message = error instanceof Error ? error.message : 'used range read failed';
            throw new Error(`atomic formula read at sheet:${sheet}: ${message}`);
          }
          continue;
        }
        for (const [coordinateKey, key] of targets) {
          const a = requested.get(key);
          if (!a) continue;
          if (
            !used ||
            a.row < used.firstRow ||
            a.row > used.lastRow ||
            a.col < used.firstCol ||
            a.col > used.lastCol
          ) {
            targets.delete(coordinateKey);
            continue;
          }
          let formula: string | null;
          try {
            formula = ws.getFormula(a.row, a.col);
          } catch (error) {
            if (strict) {
              const message = error instanceof Error ? error.message : 'formula read failed';
              throw new Error(`atomic formula read at ${addrKey(a)}: ${message}`);
            }
            targets.delete(coordinateKey);
            continue;
          }
          if (isDataTableFormula(formula)) continue;
          formulas.set(key, formula);
          targets.delete(coordinateKey);
        }
        if (targets.size === 0) continue;
      }

      // The stub has no direct read, and a TABLE() cell reads its formula from the stored entry.
      try {
        for (const e of ws.listCells()) {
          const coordinateKey = `${e.row}:${e.col}`;
          const key = targets.get(coordinateKey);
          if (key === undefined) continue;
          formulas.set(key, e.formula);
          targets.delete(coordinateKey);
          if (targets.size === 0) break;
        }
      } catch (error) {
        if (strict) {
          const message = error instanceof Error ? error.message : 'cell list read failed';
          throw new Error(`atomic formula read at sheet:${sheet}: ${message}`);
        }
      }
    }
    return formulas;
  }

  save(options?: WorkbookSaveOptions): Uint8Array {
    return this.saveWithDiagnostics('xlsx', options).bytes;
  }

  /** Loss counters captured when the file was read. All zero for workbooks
   *  not loaded from bytes and on engines without `readDiagnostics`. */
  loadDiagnostics(): LoadDiagnostics {
    return { ...this.loadLosses };
  }

  /** Loss counters of the most recent save; all zero before the first one. */
  lastSaveDiagnostics(): SaveDiagnostics {
    return { ...this.saveLosses };
  }

  /** Serialize the workbook and report what the writer dropped or deferred.
   *  Engines without `saveWithDiagnostics` save `.xlsx` plainly and report
   *  zeros; they cannot write `.xlsb`. */
  saveWithDiagnostics(
    format: 'xlsx' | 'xlsb' = 'xlsx',
    options: WorkbookSaveOptions = {},
  ): {
    bytes: Uint8Array;
    diagnostics: SaveDiagnostics;
  } {
    this.assertAlive();
    if (format === 'xlsb' && !this.capabilities.xlsbSave) {
      throw new Error('save: this engine cannot write .xlsb');
    }
    this.storeMirror.flushViewState();
    // Manual calculation still recalculates before saving unless the
    // workbook turned that off.
    const calcOnSave = this.isManualCalcMode() && this.calcSettings()?.calcOnSave !== false;
    if (calcOnSave && !options.snapshot) {
      this.recalc();
      this.storeMirror.refreshCells();
    }
    // The engine save runs the Manual-mode calc-on-save itself, so a snapshot turns it off.
    const suspend = calcOnSave && options.snapshot === true;
    if (suspend) this.setCalcSetting('calcOnSave', false);
    let raw: ReturnType<typeof this.wb.saveWithDiagnostics>;
    try {
      raw = this.wb.saveWithDiagnostics(SAVE_FORMAT[format]);
    } finally {
      if (suspend) this.setCalcSetting('calcOnSave', true);
    }
    this.saveLosses = saveDiagnosticsFromEngine(raw);
    return { bytes: raw.bytes, diagnostics: { ...this.saveLosses } };
  }

  /** External-link records carried by the workbook in `<externalReferences>`
   *  document order. Empty for fresh workbooks and packages whose source
   *  archive had no `<externalReferences>` block. Returns `[]` when the
   *  engine doesn't expose `getExternalLinks`. */
  getExternalLinks(): ReadonlyArray<{
    index: number;
    relId: string;
    partPath: string;
    target: string;
    targetExternal: boolean;
    kind: ExternalLinkKind;
  }> {
    this.assertAlive();
    if (!this.capabilities.externalLinks) return [];
    return orFallback([], () => this.wb.listExternalLinks()).map((r) => ({
      index: r.bookNumber,
      relId: r.relId,
      partPath: r.partPath,
      target: r.target ?? '',
      targetExternal: r.targetExternal,
      kind: externalLinkKindLabel(r.kind),
    }));
  }

  /** Snapshot of OOXML "passthrough" parts (charts, drawings, pivots, etc.)
   *  preserved verbatim by the engine. Surfaced as a badge so users know
   *  these objects exist even though the UI doesn't render them. */
  getPassthroughs(): { path: string }[] {
    this.assertAlive();
    return orFallback([], () => this.wb.ooxml.listPassthroughs()).map((path) => ({ path }));
  }

  // Internal hooks for the public facade (src/api). The facade calls the engine handles itself and
  // reports through these so journaling, recalc scheduling and change events stay in one place.

  /** The raw engine workbook. */
  engineWorkbook(): Workbook {
    this.assertAlive();
    return this.wb;
  }

  /** The engine module this workbook was created by. */
  engineModule(): Formulon {
    this.assertAlive();
    return this.module;
  }

  /** The History cell writes are journaled into, or `null` for a headless workbook. */
  attachedHistory(): History | null {
    return this.history;
  }

  /** Before-state of one cell, for the facade's batch rollback and undo entry. */
  captureCell(a: Addr): CellSnapshot {
    this.assertAlive();
    return this.captureSnapshot(a);
  }

  /** Runs an engine write of the cell at `a` that the caller journals itself, then schedules the
   *  recalc and announces the new value. */
  writeCellUnjournaled(a: Addr, write: () => void): void {
    this.writeCellsUnjournaled([a], write);
  }

  /** `writeCellUnjournaled` for one engine write that covers every cell of `cells`. */
  writeCellsUnjournaled(cells: readonly Addr[], write: () => void): void {
    this.assertAlive();
    if (this.changeTrackers.length > 0)
      for (const a of cells) this.noteWriteBefore(this.captureSnapshot(a));
    this.beforeEngineWrite();
    write();
    for (const a of cells) {
      this.scheduleRecalc(a);
      this.emit({ kind: 'value', addr: a, next: this.getValue(a) });
    }
  }

  /** Writes cells back to snapshots without journaling, announcing each value. */
  restoreCells(snapshots: readonly CellSnapshot[]): void {
    this.assertAlive();
    for (let i = snapshots.length - 1; i >= 0; i -= 1) {
      const snap = snapshots[i];
      if (snap) this.replay(snap);
    }
  }

  /** Announces a sheet-list change the facade made on the engine directly. */
  noteSheetChange(e: Extract<ChangeEvent, { kind: `sheet-${string}` }>): void {
    this.assertAlive();
    this.emit(e);
  }

  /** Announces a non-cell facade write and schedules the recalc it may need. */
  noteFacadeChange(change: FacadeChange): void {
    this.assertAlive();
    for (const fn of [...this.facadeListeners]) {
      try {
        fn(change);
      } catch {
        // Observers are advisory, as for `emit`.
      }
    }
    if (this.recalcBatchDepth > 0) this.pendingRecalc = true;
    else this.recalcAuto();
  }

  /** Announces that the engine refused a write the store had accepted; the store is already back at
   *  the engine's value. */
  noteWriteRefused(refusal: WriteRefusal): void {
    for (const fn of [...this.refusalListeners]) {
      try {
        fn(refusal);
      } catch {
        // Observers are advisory, as for `emit`.
      }
    }
  }

  /** Announces a calculation failure no call could throw, after the write that met it returned. */
  private reportCalcFailure(error: unknown): void {
    queueMicrotask(() => {
      if (this.disposed) return;
      for (const fn of [...this.calcFailureListeners]) {
        try {
          fn(error);
        } catch {
          // Observers are advisory, as for `emit`.
        }
      }
    });
  }

  /** Subscribes to calculation failures of atomic cell writes: the edit stands, or was rolled back,
   *  and its dependents stay dirty. */
  subscribeCalcFailures(fn: (error: unknown) => void): () => void {
    this.calcFailureListeners.add(fn);
    return () => this.calcFailureListeners.delete(fn);
  }

  /** Subscribes to engine refusals of store-originated writes. */
  subscribeWriteRefusals(fn: (refusal: WriteRefusal) => void): () => void {
    this.refusalListeners.add(fn);
    return () => this.refusalListeners.delete(fn);
  }

  /** Subscribes to non-cell facade writes. */
  subscribeFacadeChanges(fn: (change: FacadeChange) => void): () => void {
    this.facadeListeners.add(fn);
    return () => this.facadeListeners.delete(fn);
  }

  subscribe(fn: ChangeListener): () => void {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  dispose(): void {
    if (this.disposed) return;
    this.storeMirror.attach(null);
    this.disposed = true;
    this.listeners.clear();
    this.facadeListeners.clear();
    this.refusalListeners.clear();
    this.calcFailureListeners.clear();
    this.wb.dispose();
  }

  /** Open change trackers, innermost last: per cell, its content before the first write. */
  private changeTrackers: Map<string, CellSnapshot | null>[] = [];

  /** Record `before` as the content of its cell ahead of a write, for every open tracker. */
  private noteWriteBefore(before: CellSnapshot): void {
    if (this.replaying) return;
    const key = addrKey(before.addr);
    for (const tracker of this.changeTrackers) if (!tracker.has(key)) tracker.set(key, before);
  }

  /**
   * Run `fn` and report the cells whose content (value, or formula for a formula cell) it
   * changed. A cell written with the content it already had is not reported.
   */
  trackChangedCells<T>(fn: () => T): { value: T; changed: Addr[] } {
    const tracker = new Map<string, CellSnapshot | null>();
    this.changeTrackers.push(tracker);
    let value: T;
    try {
      value = fn();
    } finally {
      this.changeTrackers.splice(this.changeTrackers.lastIndexOf(tracker), 1);
    }
    const changed: Addr[] = [];
    for (const [key, before] of tracker) {
      const addr = parseAddrKey(key);
      if (!addr) continue;
      const after = this.captureSnapshot(addr);
      const same =
        before !== null &&
        before.formula === after.formula &&
        (after.formula !== null || sameCellValue(before.value, after.value));
      if (!same) changed.push(addr);
    }
    return { value, changed };
  }

  private emit(e: ChangeEvent): void {
    // A value announced by a path that recorded no prior content counts as changed.
    if (e.kind === 'value' && this.changeTrackers.length > 0 && !this.replaying) {
      const key = addrKey(e.addr);
      for (const tracker of this.changeTrackers) if (!tracker.has(key)) tracker.set(key, null);
    }
    if (e.kind === 'value' && this.batchCalcMode !== null) {
      this.heldValueEvents.push(e);
      return;
    }
    // Events are emitted only after the engine commit. Listener failures must
    // therefore stay isolated from the committed workbook and from siblings.
    for (const fn of [...this.listeners]) {
      try {
        fn(e);
      } catch {
        // Host/render observers are advisory and cannot roll back an engine.
      }
    }
  }

  /** Announce a completed recalc pass and reset the dirty accumulator. */
  private emitRecalc(): void {
    this.recalcDay = this.currentDay();
    const dirty = this.dirtySinceRecalc;
    this.dirtySinceRecalc = new Set();
    this.emit({ kind: 'recalc', dirty });
  }

  private assertAlive(): void {
    if (this.disposed) throw new Error('WorkbookHandle is disposed');
    if (this.recoveryFailure) throw this.recoveryFailure;
  }

  /** Whether {@link assertAlive} would pass. */
  // biome-ignore lint/correctness/noUnusedPrivateClassMembers: read via the internals() cast in mount.ts
  private isAlive(): boolean {
    return !this.disposed && this.recoveryFailure === null;
  }

  private captureSnapshot(a: Addr): CellSnapshot {
    return { addr: a, value: this.getValue(a), formula: this.cellFormula(a) };
  }

  private readAtomicValue(a: Addr): CellValue {
    try {
      return fromEngineValue(this.ws(a.sheet).getTypedValue(a.row, a.col));
    } catch (error) {
      const message = error instanceof Error ? error.message : 'value read failed';
      throw new Error(`atomic value read at ${addrKey(a)}: ${message}`);
    }
  }

  private captureCellSnapshots(addrs: readonly Addr[]): CellSnapshot[] {
    const formulas = this.readAtomicFormulas(addrs);
    return addrs.map((a) => ({
      addr: a,
      value: this.readAtomicValue(a),
      formula: formulas.get(addrKey(a)) ?? null,
    }));
  }

  private writeRawCell(a: Addr, value: CellValue, formula: string | null): void {
    const ws = this.ws(a.sheet);
    if (formula !== null) ws.setFormula(a.row, a.col, formula);
    else if (value.kind === 'number') ws.setNumber(a.row, a.col, value.value);
    else if (value.kind === 'bool') ws.setBool(a.row, a.col, value.value);
    else if (value.kind === 'text') ws.setText(a.row, a.col, value.value);
    else if (value.kind === 'error') ws.setError(a.row, a.col, value.code as ErrorCode);
    else ws.setBlank(a.row, a.col);
  }

  /** Handle of the sheet at `index`. */
  private ws(index: number): Sheet {
    return this.wb.sheet(index);
  }

  /**
   * Formulon's stored formula grammar is canonical even when the active host
   * profile displays German/French aliases. Keep this normalization at the
   * two engine formula write boundaries (`setFormula` and atomic patches) so
   * typed input, paste, commands, and trusted host changes persist portable
   * formulas.
   */
  private formulaForEngine(formula: string): string {
    return engineFormulaText(this, formula);
  }

  /** Capture before/after, run the mutation, and push to the active history.
   *  When a shared History is attached we capture a closure pair; otherwise
   *  fall back to the local snapshot stack. */
  private withJournal(a: Addr, fn: () => void): void {
    if (this.replaying) {
      fn();
      return;
    }
    const before = this.captureSnapshot(a);
    this.noteWriteBefore(before);
    fn();
    if (this.history) {
      const after = this.captureSnapshot(a);
      this.history.push({
        undo: () => this.replay(before),
        redo: () => this.replay(after),
      });
      return;
    }
    this.undoStack.push(before);
    if (this.undoStack.length > UNDO_LIMIT) this.undoStack.shift();
    this.redoStack.length = 0;
  }

  /** Restore the cell to a captured snapshot without journaling. */
  private replay(snap: CellSnapshot): void {
    this.replaying = true;
    try {
      writeCell(this, snap.addr, snap.value, snap.formula);
    } finally {
      this.replaying = false;
    }
  }
}

installAnnotationsMethods(WorkbookHandle);
installChartsMethods(WorkbookHandle);
installConditionalFormatMethods(WorkbookHandle);
installDataTablesMethods(WorkbookHandle);
installDrawingObjectsMethods(WorkbookHandle);
installFormulasMethods(WorkbookHandle);
installLayoutMethods(WorkbookHandle);
installPivotMethods(WorkbookHandle);
installPivotCacheMethods(WorkbookHandle);
installPrintMethods(WorkbookHandle);
installProtectionMethods(WorkbookHandle);
installStylesMethods(WorkbookHandle);
installTablesMethods(WorkbookHandle);
installTableStylesMethods(WorkbookHandle);
installValidationMethods(WorkbookHandle);

export { addrKey };
