# Changelog

All notable changes to `@libraz/formulon-cell` are documented here. The
format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/);
versioning is [SemVer](https://semver.org/).

## Unreleased

### Performance

- The ribbon follows the sheet with less work per change: each update finds its buttons in one pass over the ribbon instead of one per command, looks Mac function menus up by id, skips the second update a ribbon rebuild already made, skips the update entirely when a change touches nothing the ribbon shows (charts, pictures, drawings, slicers, watches), leaves an unchanged style gallery strip in place, and draws each built-in table style swatch once per theme and copies it, where every ribbon rebuild drew all sixty again for the Format as Table menu.

## 0.17.0 — 2026-12-16

Requires `@libraz/formulon` 0.21.0. `@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version. For the engine's changes to inserted shapes, shape names and default row heights, see the engine's [Upgrading from 0.20 to 0.21](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.21.md) guide.

### Changed

- **Breaking:** A shape, text box, picture or chart inserted from the ribbon takes the name the engine gives it: the word for its kind in the workbook profile's language and the object id less one, so a rectangle, a text box and a picture inserted in that order are `Rectangle 1`, `TextBox 2` and `Picture 3`. Before, each kind was numbered on its own in the UI language. The word follows the workbook profile, not the UI language. Ink objects take the engine's picture name. Code that looked a drawing up by its default name reads the name from the inserted object instead.
- **Breaking:** A shape inserted from the ribbon is drawn and saved with the theme style the engine gives it (the accent fill, a darker outline and light text), and a text box with the engine's white fill and grey outline, instead of colours the component wrote for it. A fill or outline the user sets is written as the shape's own and replaces only that part; clearing it returns the shape to its style.
- Shape text is drawn with the shape's text anchor, alignment and insets, and in the font colour, size and theme font (heading or body) the shape draws with, where it was always drawn top-left at 11 pt in the body font. The in-place text editor uses the same box, insets, anchor and line height, so text stays where it is when editing starts and ends.

### Added

- `Shape.getEffectiveStyle()` on the workbook facade: the fill, outline, font scheme, font colour and font size a shape is drawn with once its style is resolved against the theme. `Shape.getProperties()` carries the engine's text-frame keys (`textAnchor`, `textAlign`, `textInsetLeftPt`, `textInsetTopPt`, `textInsetRightPt`, `textInsetBottomPt`, `fontSizePt`, `fontColor`).

### Fixed

- Rows: a workbook whose only sheet hides rows by default shows its rows at the Normal font's height (25 px on Japanese Windows profiles) instead of the 20 px platform default.

### Known limitations

- A shape text anchor of justify (`just`) is drawn as top.
- A shape text anchor of distributed (`dist`) is drawn as top.
- A shape text alignment of distributed (`dist`) is drawn as left.
- A shape text alignment of Thai distributed (`thaiDist`) is drawn as left.
- A shape text alignment of justify (`just`) is drawn as left.
- A shape text alignment of low justify (`justLow`) is drawn as left.
- A shape's line spacing is drawn as a fixed 1.2 em line height.
- A shape's second and later paragraphs are drawn with the first paragraph's alignment, size and colour.

## 0.16.0 — 2026-12-14

Requires `@libraz/formulon` 0.20.0. `@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version. For the engine's changes to circular references, edit errors and recalculation, see the engine's [Upgrading from 0.19 to 0.20](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.20.md) guide.

### Changed

- **Breaking:** Each user action and each `workbook.batch()` calculates once, after its last write, and a batch that writes nothing calculates nothing. `cell` events for writes inside a batch arrive after that calculation with the calculated values, in the same number and order; a listener that re-read a cell or called `recalc()` to see a formula's result can drop that step.
- **Breaking:** A loaded sheet that declares no default row height draws at the profile's Normal-font height, 20 px on English and 25 px on Japanese Windows profiles, where every language drew about 19.4 px before. New workbooks declare their height and are unchanged. On Mac profiles a Normal font in the built-in height table keeps its height, and any other Normal font now takes the engine's default row height instead of 102/7 pt. To keep a fixed layout, declare the height with `sheet.updateFormatDefaults({ defaultRowHeightPt })`.
- **Breaking:** A write whose calculation fails after the write keeps the write. A `Workbook` or `Sheet` setter throws `FormulonError` whose context includes `edit=applied`; an edit through the grid or `applyChanges` returns `status: 'applied'` and reports the failure as an `error` event with `source: 'engine'`. The write's own result says whether the edit stands; an `error` event with `source: 'engine'` reports a calculation that failed, and can also accompany a refused batch whose repair calculation failed while it was rolled back.
- **Breaking:** From the engine: with iterative calculation off, the cells of a circular reference and the formulas that read them keep their previous values, or 0, instead of `#REF!`; with iterative calculation on, every `workbook.recalc()` advances each iterating cycle by one step, so call it once per step rather than as a refresh. See the engine's upgrade guide for the conditions.
- **Breaking:** `ExtensionContext.resolve(id)` returns `null` for an extension that is not loaded, where it returned `undefined`; an extension compares the result with `null`.
- **Breaking:** `printerProfilesFromHostDevices(devices)` requires its device list and always returns a list; the host checks for a missing list before calling it.

### Added

- Host functions on `Workbook`: `addHostFunction(input, callback)` registers a function formulas can call by name and returns the name as registered; `removeHostFunction(name)`, `clearHostFunctions()`, `getHostFunction`, `listHostFunctions` and `hasPendingHostCalls`. ASYNC and STREAM results are calculated as they arrive, and a cell reads `#BUSY!` under manual calculation until the next recalc. A registration is neither an undo step nor saved, and removing a function turns the cells that call it to `#NAME?` at once. In a loaded workbook, a cell that calls a function not registered keeps its saved value until the cell is calculated again, for example by editing it; `workbook.recalc()` alone does not recalculate it. `addHostFunction` throws `InvalidArgument` for a name that is not a function name or reads as a cell reference, and for a required parameter after an optional one; it throws `AlreadyExists` for a built-in, a reserved word or a name already registered. `removeHostFunction` throws `NotFound` for an unknown name.
- The formula editor offers host functions in autocomplete and argument help as it offers LAMBDA names, under the name as registered, with an optional parameter shown as `[name]`.
- The root entry re-exports the engine's host-function types: `HostArea`, `HostCall`, `HostCaller`, `HostFunction`, `HostFunctionCallback`, `HostFunctionInput`, `HostFunctionMode`, `HostParam`, `HostParamInput`, `HostParamKind`, `HostReference`. They are types only; take `HostFunctionMode`'s runtime values from `@libraz/formulon`.

### Fixed

- Formulas: function help and autocomplete show a LAMBDA name as the workbook spells it instead of in capitals.
- Conditional formatting: undoing an edit to a rule's thresholds, data-bar endpoints, icons or borders restores the rule, and editing a rule duplicated in Manage Rules no longer changes the rule it was copied from, so Cancel leaves the original as it was.
- Charts and drawings: `selection.set`, `selection.extend` and `viewport.scrollTo` release a selected chart, shape or picture, so the Quick Analysis button appears for the new range.
- Workbook swap: replacing the mounted workbook with `update({ workbook })` no longer leaves the previous workbook's merges, charts, drawing order and page setup on sheets other than the active one, or its named sheet views and sheet background pictures on the new workbook.
- Disposal order: a mounted instance can be disposed, or given its next workbook, after the host has disposed the workbook it passed in. `dispose()` reports no error, and editor or formula-bar input left on the old workbook does not carry over to the new one.

## 0.15.3 — 2026-11-23

`@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version.

### Fixed

- Charts and drawings: pictures, charts and slicers follow a column width or row height changed through `Sheet.setColumnWidth` and `setRowHeight`.
- Charts and drawings: a picture stretches to fill its box instead of being letterboxed inside it.
- Slicers: a slicer panel sits at its anchor in the grid instead of being offset over the ribbon and formula bar.
- Slicers: an anchored slicer panel takes its anchor's size instead of the floating panel's minimum width.
- Ribbon: `ribbon({ activeTab: 'tableDesign' })` opens Table Design when the selection is in a table at mount, and falls back to Home rather than File when it is not.
- Ribbon: Insert Slicer explains that the command is turned off when the slicer feature is disabled, instead of doing nothing.

## 0.15.2 — 2026-11-23

`@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version.

### Fixed

- PivotTables: the field list stays closed after its close button until Field List turns it back on; Field List shows as pressed while the list is open and hides it on a second click.
- Tables: the totals row, banding and other range-anchored objects follow rows and cells inserted or deleted through `Sheet.insertCells`, `insertRows` and `deleteRows`.
- Filtering: an AutoFilter applied through the workbook facade (`setAutoFilter` then `applyAutoFilter` on a sheet or table) hides the excluded rows in the grid.
- Charts: pie and doughnut charts that vary colours by point colour each slice, including a chart changed to a pie or doughnut through Change Chart Type.
- Charts and drawings: charts, pictures and shapes are clipped to the cell area, so they no longer cover the sheet tabs or the status bar.
- Rendering: under a dark theme, automatic text on a filled cell (table stripes, cell, conditional-format and PivotTable style fills) draws in the workbook's dark text colour.
- Rendering: a conditional-format fill paints on a blank cell inside the rule's range, including a cell opened by an insert-and-shift.
- Rendering: the grid no longer flashes black for a frame when its host changes size after the first paint.
- Quick Analysis: the button and panel sit just outside the selection's bottom-right corner instead of over the column headers; the button hides while a chart or picture is selected; the panel widens so a long-label tab row is not clipped.
- Ribbon: dropdowns, lists and colour palettes open above charts, shapes and grid controls, and open at their button inside a host that uses CSS containment or a transform; opening a colour palette no longer scrolls the host.
- Chrome: the status bar zoom controls and the name box text stay clear in a narrow host, and a squeezed aggregate no longer shows a clipped character beside the filter count.
- API: `viewport.scrollTo(ref)` scrolls the target cell into view instead of only moving the active cell.

## 0.15.1 — 2026-11-23

`@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version.

### Fixed

- Rendering: bottom-aligned text in Calibri and Aptos Narrow sits 4 pt above the cell's bottom edge, so it no longer clips against the row above in default-height rows.
- Rendering: a viewport resize that invalidates the grid again keeps a single frame pending, so no frame paints after the spreadsheet is disposed.

## 0.15.0 — 2026-11-23

Requires `@libraz/formulon` 0.19.0. `@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` are released at the same version. For the engine's own record, enum and error-model changes, see the engine's "Upgrading from 0.18 to 0.19" guide (`docs/releases/upgrading-0.19.md` in the formulon repository).

### Changed

- **Breaking:** Requires `@libraz/formulon` 0.19.0, and engine records follow its model: engine failures surface as `FormulonError` (optional list reads still fall back to an empty list); records use the engine's types and field names (font `sizePt`, fill `foreground` / `background`, `Color` with `argb` in place of `ColorSpec` / `colorArgb`, `EffectiveStyle`, `WorkbookTheme`, `Pagination`, `AutoFilterEval`); absent values read `null` instead of `-1` or `''` (a chart without a title reads `null`); enums use the engine's numbering (`PivotSortOrder`, `ComparisonOperator` in validations, conditional formats and custom filters, `AnchorKind`, `AnchorEditAs`, `ChartAxisCrosses`, `ChartLegendPosition`, `WorkbookFormat`) and names (`FilterOperator` is gone; `ChartBlanksAs` / `SparklineEmptyCells` → `BlanksAs`, `PivotDateGrouping` → `PivotDatePeriod`, `PivotFilterType` → `PivotFilterKind`, `PivotAxis.Col` → `Column`, `PivotCellKind.ColLabel` / `ColSubtotal` → `ColumnLabel` / `ColumnSubtotal`, `PivotShowValuesAs.*Col` → `*Column`, `ChartPlotType.Chartex` → `Extended`); conditional-format reads return the engine's rule records with formula operands keeping their leading `=`.
- **Breaking:** `mount(host, options)` returns a `SpreadsheetInstance` class and the `Workbook` / `Sheet` facade (`Workbook.createDefault`, `Workbook.load`, `workbook.sheet(ref)`) replaces `Spreadsheet.mount` and `WorkbookHandle`. `Workbook.createDefault` rejects when its profile cannot load, `{ engine: 'stub' }` selects the stub, `workbook.engine === 'stub'` replaces `isUsingStub()`, and `WorkbookHandle.capabilities` / `EngineCapabilities` are gone (a member the stub lacks throws `FormulonError` with `StatusCode.NotImplemented`). `evaluateFormulaArray` is `Sheet.evaluateTypedFormulaArray(at, formula)` or `Sheet.evaluateFormulaArray(at, formula)`; `getProfileId()` returns the engine's ids (`'win-365-en_US'`, `'mac-365-ja_JP'`); `save()` returns `{ bytes, format, losses }`; row and column sizes are set in points and characters.
- **Breaking:** `SpreadsheetInstance` members: the `set*` methods (`setPolicy`, `setViewportOptions`, `setContextMenu`, `setOverlayOptions`, `setUi`, `setExtensions`, `setLocale`, `setTheme`, `setToolbar`, `setWorkbook`, `setUploadStatus`, `setMacroRecording`, `setFeatures`, `setPrinterProfiles`, `setPrinterProfileId`) are keys of `update(patch)`, where `null` restores a default; the `open*` methods, `closeFindReplace`, `closeWatchWindow` and `toggleWatchWindow` are `dialogs.open(id, options)` / `dialogs.close(id)`; `followActiveHyperlink` is `commands.execute('openHyperlink')`; `pasteSpecial` is `clipboard.pasteSpecial`; `undo` / `redo` are `history.*`; `recalc` is `workbook.recalc()`; `use` / `remove` are `extensions.add` / `remove`; `off` is the disposer `on` returns; protection, slicer and trace methods moved to `Sheet` and `audit`; `store`, `formula` and `features` are gone; `formatPainter` and `borderDraw` are `null` when off.
- **Breaking:** Instance events are `on('change' | 'cell' | 'workbook' | 'recalc' | 'update' | 'error')`, `selection.on('change')` and `i18n.on('change')`, replacing `changeBatch`, `cellChange` (the payload drops the formula), `workbookChange`, `selectionChange`, `localeChange` and `themeChange`; `RecalcEvent.dirty` is `RecalcEvent.cells` (`ChangedCell[]`).
- **Breaking:** `applyChanges` takes `CellChange` items (`{ sheet?, at, input }` or `{ sheet?, at, value, formula? }`, `at` in A1 or `{ row, col }`, `value` an engine `Value`) and a required options argument (`history` has no default; `origin` is built-in or `host:`-prefixed). It is all or nothing, decided by the policy and sheet protection in every history mode. Every cell-write batch returns one `ChangeBatchResult`: `status` is `'applied'` or `'refused'` (`'noop'` and `'rejected'` are gone), `applied` lists changed cells, `rejections` (formerly `rejected`) holds the one `BatchRejection { sheet, at, code, reason }`, and there is no `revision`. `pasteSpecial` returns a `ChangeBatchResult` instead of a boolean. `InteractionPolicy.batchDenied`, `BatchDeniedMode` and the `moveCells` operation are removed (cut, drag-move and Insert Copied Cells are decided as paste and insert), and the `'unsupported'` permission code is `'effectTooLarge'`.
- **Breaking:** The `viewport` option is a `ViewportConfig`, `{ mode: 'auto' }` or `{ mode: 'fixed', range }` with an A1 `range`, for `mount` and `update` alike, replacing `ViewportOptions`; `selectable` lists A1 ranges and its predicate receives `{ addr }`; in `'auto'` mode the Tab options need `selectable`; an unset `tabBoundary` is `'stop'`, or `'leave'` when the grid is the only region; `autoExpand` is gone.
- **Breaking:** The `'excel365'` UI profile is gone (`'full'` is the default and what it matched), and no profile shows a ribbon by itself: the ribbon mounts only with the `toolbar` option (`toolbar: ribbon()`), and the `ribbon` feature switch and resolved field are gone.
- **Breaking:** The sheet's grid, not the mount element, takes keyboard focus and is the sheet's one tab stop; keys reach the grid only when pressed in it. Focus the sheet with `instance.focus()`.
- **Breaking:** Command ids. Review: `showHideNoteReview` and `showAllNotesReview` are gone, `showCommentsReview` and `notesReview` are new (Comments holds New Comment, Delete, Previous, Next and Show Comments; Notes is one dropdown). Automate: `mac.automate.gallery` is gone (View Scripts › Samples). View: `mac.view.zeros` is gone (Zero values is in Preferences, `dialogs.open('preferences', { pane: 'view' })`; the default profile keeps `viewZeros` and throws `unsupported-platform` for `preferences`); `mac.view.sheetViewSave` and `mac.view.sheetViewDelete` are gone, `mac.view.sheetViewKeep`, `mac.view.sheetViewExit`, `mac.view.sheetViewNew` and `mac.view.sheetViewOptions` are new; `mac.view.show` is gone, with `mac.view.gridlines`, `mac.view.formulaBar` and `mac.view.headings` kept and `mac.view.navigation`, `mac.view.ruler`, `mac.view.dataTypeIcons` and `mac.view.cellFocus` new.
- **Breaking:** `MountToolbarOptions` (from `/toolbar`) keeps `hooks`, `ribbonTabs`, `activeTab` and `formulaBarVisible` and gains `displayMode` and `signal`; every other option is gone (`platform`, `lang`, `text`, `menuText`, `helpers`, `menus`, `createBackstageView`, `ribbonDisplayMode`, `collapsed`, `theme`, `borderStyle`, `borderColor`, `commandDelegation`, `interceptCommand`, `dynamicDropdowns`, `focusSheet`, `refreshCells`, `refreshZoom`, `projectFormatToolbar`, `showMessage`, `applyRibbonFormat`, `onCommand`), and the `on*Change` callbacks are `Toolbar.on('change')` plus `Toolbar.update(patch)` (`onThemeChange` is the instance's `on('update')`). `instance.toolbar` is an `InstanceRibbon` whose `update` and `execute` replace the `set*` / `get*` methods and `applyCommand`. The ribbon hook `insert.createTable` takes no argument.
- **Breaking:** `CellRegistry` is `instance.cells` (`add`, `remove`, `get`, `list`, `on('change')`; formatters are `CellFormatter`). `History` keeps `clear`, drops `push`, `begin`, `end`, `abort`, `isReplaying`, `setRepeat`, `setGuard`, `repeatLast` and `subscribe`, exposes `canUndo` / `canRedo` / `canRepeat` as properties and adds `repeat()` and `on('change')`.
- **Breaking:** `ExtensionContext` carries `workbook`, `spreadsheet` (`ExtensionSpreadsheet`) and the `I18n` view instead of `store`, `history`, `getWb` and `onWorkbookChange`; `ExtensionHandle.rebindWorkbook` is gone. `SpreadsheetUiOptions` has no `theme` or `advancedFeatures`; their switches joined `features`.
- **Breaking:** `@libraz/formulon-cell/charts`: `CategoryChartData.categories` is `ChartCategory[]` (`categoryIds` gone, `categoryFormatCode` → `categoryNumberFormat`), series `values` / `states` are `points` (`CategoryChartPoint[]`), `formatCode` / `xFormatCode` → `numberFormat` / `xNumberFormat`, `ChartValueFormatter` returns a string or `null`, `formatTick` and `linearScale` take option objects, and the `DataLabelSpec` alias is gone.
- **Breaking:** `Strings` has a required `mac` section holding the former `macData`, `macSparkline`, `macSlicer`, `macWorkbookStats`, `macInk`, `macContextMenu` and `macHomeRibbon`; keys no part of the UI reads are removed (mostly in `ribbonMenu` and `pivotTableDialog`, plus `conditionalMenu`, `toolbar`, `ribbon`, `reviewReports`, `contextMenu`, `cfRulesDialog`, `namedRangeDialog`, `conditionalDialog`, `workbookObjects`, `findReplace`, `formatDialog`, `backstage`, `goToDialog` and six `mac.*` keys); `ribbonMenu.insertShiftDown` / `insertShiftRight` / `deleteShiftUp` / `deleteShiftLeft` → `cellShiftDialog.shiftDown` / `shiftRight` / `shiftUp` / `shiftLeft`, and `ribbonMenu.rowHeightLabel` / `colWidthLabel` → `dimensionDialog.*`. A complete custom locale pack follows the built-in files under `@libraz/formulon-cell/i18n/<locale>`.
- **Breaking:** `@libraz/formulon-cell/i18n/*` resolves only the locale files (`de`, `en`, `fr`, `ja`, `ko`, `th`, `zh`). `i18n/controller` and `i18n/locale-for-strings` have no replacement; `BUILT_IN_LOCALES`, `Locale`, `Strings` and `DeepPartial` come from the root; `BuiltInLocale`, `isBuiltInLocale`, `builtInLocaleFor`, `dictionaries`, `defaultStrings`, `dictionaryLocaleFor` and `mergeStrings` are gone.
- **Breaking:** The legacy `functions` mount option and `formula.evaluate` are gone; custom functions are LAMBDA defined names, and `formulaHints` describes calls for the cell editor.
- **Breaking:** Adapters (`@libraz/formulon-cell-react`, `@libraz/formulon-cell-vue`) no longer re-export core names; import them from `@libraz/formulon-cell` and `/toolbar`. `Spreadsheet` props are the `SpreadsheetOptions` keys plus the adapter's own, applied with `update` on change (no remount for inline literals; refusals reach `onError` / `@error`), with `features` → `ui.features`, the host callbacks under `host`, `toolbar` taking `ribbon()` or `null`, and the `functions` prop gone. Refs hold `{ spreadsheet }` instead of `instance`, and the hooks or composables take the instance and return `null` until mounted.
- **Breaking:** Adapter events: React `onReady`, `onChange`, `onCell`, `onWorkbook`, `onRecalc`, `onUpdate`, `onSelectionChange`, `onLocaleChange`, `onError` (`onChangeBatch`, `onCellChange`, `onWorkbookChange`, `onThemeChange` renamed); Vue emits `ready`, `change`, `cell`, `workbook`, `recalc`, `update`, `selectionChange`, `localeChange`, `error` (`change-batch`, `cellChange`, `workbookChange`, `themeChange` renamed); React `onSelectionChange` receives a `SelectionState`.
- **Breaking:** Adapter `SpreadsheetToolbar` takes `spreadsheet` and one `hooks: RibbonHooks` object in place of `instance`, `onSpellingReview`, `onAccessibilityCheck`, `onRunScript`, `onDrawPen`, `onDrawEraser`, `onTranslate`, `onAddIn`, `dropdownActions` and `locale`; React uses `activeTab` / `onTabChange` / `defaultActiveTab` and `onReady` (was `onToolbarReady`), Vue `v-model:activeTab`. The React `Toolbar` alias, the Vue `./toolbar.vue` subpath and both `./toolbar.css` subpaths are gone; load `@libraz/formulon-cell/styles/toolbar.css`.
- Keys pressed in a modal dialog stay in the dialog and no longer reach host-page, ribbon, backstage or title-bar key handlers; a host shortcut that must still see them registers with `addEventListener('keydown', fn, true)`.
- The state library the core uses is a regular dependency, not a peer dependency; hosts no longer install it for the core.
- A new default-profile workbook, and every sheet added to it, takes its language profile's theme-linked minor font and default row height (18.75 pt for Japanese, 15 pt otherwise); a stub workbook carries no locale font. Theme font names come from the engine, so switching the UI language shows that language's theme face.
- A locale tag with a script or custom subtag (`de-Latn-DE`, `de-brand`, `zh-Hant`) selects its language's formula profile at mount, on `update({ locale })` and with an explicit input locale.
- Interaction policy and protection gating: a drag (move, right-button fill, page-layout rulers and breaks, table resize) starts when the policy allows its operation and is decided again on drop; the slicer extension asks the policy as `slicerInsert` and `slicerDelete`; on a protected sheet formatting commands need the Format cells option, Define Name, Create from Selection and Data Validation are unavailable, and Clear Hyperlinks needs Insert hyperlinks; a validation-list pick is an authorized, undoable entry.
- Insert Cells and Delete Cells run in the engine, moving formulas, merges, conditional formats, validations, notes, comments and tables with the cells and refusing a shift that would push data off the sheet (the stub refuses them); the Table Design total-row toggle shifts the cells below the table.
- Formulas read back as the engine stores them: a deleted range on another sheet keeps its sheet qualifier (`=Sheet1!#REF!`), structured references use the short form, the formula bar shows the stored text after a commit, and legacy array formulas are no longer outlined as spills.
- XLSB saves keep pictures, charts, shapes, notes, threaded comments, AutoFilters and page setup; content the binary writer cannot hold is named and the save offers `.xlsx` instead, which `saveWithPrompts` resolves (or `null` when cancelled).
- New tables take the workbook's default table style (Table Style Medium 2 when none is set); table and PivotTable style galleries, their context menus and the Duplicate/Modify flow follow the desktop.
- Ribbon layout follows the desktop on every tab: the panel inset, collapse from the active tab, side-by-side full-height buttons with two-line labels, group reduction for narrow windows, and per-tab layouts and menus for Insert, Formulas, Review, Page Layout, Draw, Automate and View; Insert Slicer is in the Table tab's Tools group, and Calculation Options no longer lists Enable Iterative Calculation.
- Ribbon group titles, control labels, dialog and pane wording follow the desktop's strings in every locale on the Mac profile (the default profile's English is unchanged), and no UI string names the desktop product.
- Refusals are visible and localized: a too-large range reads "Selection is too large." and an engine failure "Can’t complete this action." as an alert (title-less on the Mac); refusal reasons in the ribbon, context menu and validation alerts are in the UI language, while the API `reason` stays English with its `code`.
- Merge, sheet-delete, drag-overwrite and Find-not-found warnings use the desktop's compact alert; Edit Sparklines and the Axis dialog refuse a range spanning rows and columns with an alert that keeps the dialog open.
- The cell context menu follows the desktop order, with New Comment (a threaded comment) beside New Note, and Edit Note, Delete Note and Show/Hide Note on a cell with a note.
- A report filter field takes item selection only, and a range-sourced PivotTable refuses `pivotFilters` on fields other than row or column fields; the PivotTable tabs stay hidden on a protected sheet that does not allow using PivotTables.
- Formula autocomplete treats a LAMBDA defined name as a function and matches anywhere in a function's name; on the Mac, names and table names are grouped above Functions.
- Escape in a docked pane (Watch Window, PivotTable Fields, and on the Mac Accessibility, Workbook Links and the Formula Builder) moves focus to the sheet and leaves the pane open; Shift+Tab after a formula-bar edit moves left on the default profile.
- A sheet may be named `History` on the Mac profile.

### Added

- `ChangeBatchResult.range`: the rectangle a batch wrote, or `null` when refused or across sheets.
- `SpreadsheetInstance.refreshPrinterProfiles()` resolves with the printer profiles in effect after the refresh, or `null` when none was ever supplied.
- `Workbook` members for file parts, sheets, formatting, formula localization, protection, cell styles, the default font, theme colours and fonts, defined names, tables, table styles, pivot caches, calculation mode and iteration, people, external links, `engineVersion` and `[Symbol.dispose]`; `Sheet.copy`, `Sheet.findAll` and `Sheet.replaceAll`.
- `Workbook.suggestFunctions`, `functionCallAt` and `describeFunction` give a host's own formula input what the formula editor shows, in the workbook profile's language.
- Instance API: `focus()`, `importCsv` (gated, all or nothing, one undo step), `watches`, `measureRowHeights`, `printDocument()`, `[Symbol.dispose]`, `commands.can(intent)` (`CommandIntent`), the `openHyperlink` command, `selection.extend`, `viewport.scrollTo` and `viewport.zoomPercent`; `update` reports UI-picked themes and languages with `source: 'user'`.
- Options: `showAllNotes`, `spelling` (`SpellingService`), `autoCorrect` (`AutoCorrectOptions`, `AutoCorrectEntry`, `AutoCorrectExceptions`) and `customLists`.
- Exported types for the facade, instance, events and ribbon (`InstanceRibbon` among them); `spreadsheetFailureOf(error)`; `PermissionDecision.reasonKey`; `ContextMenuItem.checked`; A1 strings in `EditableCells`; `ThemeName` includes `'contrast'`.
- `@libraz/formulon-cell/adapter` exports what the React and Vue packages share for binding props: `SPREADSHEET_OPTION_KEYS`, `optionsFromProps`, `patchFromOptions`, `ribbonHooksKey`, `forwardRibbonHooks`, `isLiveSpreadsheet`, `subscribeToSpreadsheet`, `subscribeToSelection`, `subscribeToLocale`, `sameProp`, `propsPatch`, `reconcileProps`, `SpreadsheetSubscriber`.
- `@libraz/formulon-cell/toolbar` exports the ribbon search family (`buildRibbonSearchIndex`, `queryRibbonSearchIndex`, `projectDisabledReason`) and icons (`createExcelRibbonSvg`, `ExcelRibbonIconName`); `/extensions` names its factories `conditional`, `gotoSpecial`, `hyperlink`, `iterative`, `namedRanges`, `pageSetup` and `validation`, keeping the old names as aliases; `/charts` adds `ChartSpec.showHiddenData` and a closed `ChartPrimitiveRole` with `'frame'` and `'unsupported'`.
- Spelling dialog (Review > Spelling, F7, `dialogs.open('spelling')`): word by word with Ignore Once, Ignore All, Add, Change, Change All, Suggest, Undo Last and Delete for repeated words, over cell text and notes.
- AutoCorrect: per-language replacement lists and capitalization switches applied as you type in cells and the formula bar, edited in AutoCorrect Options (`dialogs.open('autoCorrect')`) or from Spelling.
- Create Names dialog for Create from Selection: top row, left column, bottom row and right column in any combination, created as one undo step with the desktop's label-to-name rules.
- Convert to Comments turns every note into a threaded comment as one undo step; the Mac Comments pane toggles from Show Comments.
- Sheet Views on the View tab: Switch Sheet View, New, Keep, Exit and the Sheet View Options window (Rename, Duplicate, Delete, Switch to), with undoable switching.
- Floating Find panel (⌘F, ribbon Find) with sheet or workbook scope, previous and next, and More Options leading to Find and Replace, which keeps this session's searches.
- Focus Cell on the Mac View tab bands the active cell's row and column; Show Auto-Highlight bands a Find hit. Both are view settings, never saved.
- Column filters: date conditions (comparisons, relative periods, quarters, months, All Dates in the Period), Begins With / Ends With text conditions and their negations, two-condition custom filters, a year/month/day date checklist, and on the Mac sort and filter by colour or icon; all read back from the file.
- Sort by cell colour, font colour or conditional-formatting icon, and by custom list (Custom Lists dialog), saved with the sort level.
- PivotTable filters offer every desktop condition, including Date Filters and Top/Bottom by items, percent or sum; the PivotTable Options dialog edits the report's options, and PivotTable Analyze › Show has +/- Buttons and Field Headers (`pivotButtons`, `pivotHeaders`).
- Table Design Table Styles strip and Tools group (Summarize with PivotTable, Remove Duplicates, Convert to Range, Insert Slicer); the table and PivotTable style dialog for new, modified and duplicated styles; gallery Clear; `pivotQuickStyles` and `tableInsertSlicer` command ids. Custom styles keep every element and stripe size through a save.
- Sparkline tab (Edit Data, type, Show, Style, colours, Axis, Group, Ungroup, Clear) with its `sparkline*` command ids, and sparklines draw every group setting from the file.
- Formulas › Error Checking › Circular References, Calculation Options › Format Stale Values and Compatibility Version; stale formula values are drawn struck through with an error-check indicator, and a manually calculated workbook keeps the stale values its file carries (`Workbook.load` with `locale` or `platform` opens it under that profile).
- Ctrl+Alt+F9 and Ctrl+Alt+Shift+F9 recalculate every formula (no Mac key); F6 and Shift+F6 cycle focus between the ribbon, Name Box, grid, sheet tab, status bar and docked panes.
- Mac Preferences window with View, Calculation, AutoCorrect and Error Checking panes, navigation and search (`dialogs.open('preferences', { pane })`).
- Use in Formula lists the workbook's names; Pick From Drop-down List (context menu, Alt+Down); Remove Duplicates reports what it removed; Check Accessibility › Format as Table and Unmerge Cells (`mac.review.accessibility.formatTable`, `mac.review.accessibility.unmerge`).
- Shapes and pictures flip and rotate (`Picture.update` takes `rotationDeg`, `flipH`, `flipV`); line ends, dash styles, rounded-rectangle corners and shape text direction load, draw, save and copy; glued connectors follow their shapes.
- Charts draw their file's chart-area and plot-area fill and outline; chartsheets open showing their chart, with cell commands refused there.

### Removed

- **Breaking:** Root entry, old mount and events: `Spreadsheet`, `MountOptions`, `CellChangeEvent`, `DefaultDynamicDropdownsOptions`, `LocaleChangeEvent`, `SelectionChangeEvent`, `SpreadsheetEventHandler`, `SpreadsheetEventName`, `SpreadsheetEvents`, `ThemeChangeEvent`, `ToolbarInstance`, `ToolbarInstanceRef`, `WorkbookChangeEvent`, `createDefaultDynamicDropdownsCtx`. `ChangeEvent` now names the `on('change')` payload.
- **Breaking:** Root entry, `WorkbookHandle` and engine-layer records (use the facade): `Addr`, `CellPatch`, `CellPatchAtomicResult`, `CellSnapshot`, `CellValue`, `ChangeListener`, `EngineCapabilities`, `FileLossEntry`, `FileLossId`, `FileLossPhase`, `FunctionMetadataResult`, `LOCALE_TAGS`, `LoadDiagnostics`, `LoadOptions`, `PIVOT_SHOW_AS_BASE_NEXT`, `PIVOT_SHOW_AS_BASE_PREVIOUS`, `PhoneticProperties`, `PhoneticRun`, `PivotAggregation`, `PivotAxis`, `PivotCalendar`, `PivotCell`, `PivotDataFieldSpec`, `PivotDateGrouping`, `PivotFieldSpec`, `PivotFilterSpec`, `PivotFilterType`, `PivotFilterValueKind`, `PivotLayoutResult`, `PivotShowValuesAs`, `PivotSortOrder`, `PivotTableSummary`, `Range`, `SaveDiagnostics`, `SheetVisibility`, `SpreadsheetCompatibilityId`, `SpreadsheetCompatibilityItem`, `SpreadsheetCompatibilityStatus`, `SpreadsheetCompatibilitySummary`, `SpreadsheetProfileId`, `WORKBOOK_OBJECT_KINDS`, `WorkbookHandle`, `WorkbookHandlePivotMethods`, `WorkbookObjectKind`, `WorkbookObjectRecord`, `WorkbookSaveOptions`, `classifyWorkbookObjectPath`, `fileLossEntries`, `formatCell`, `hasLoadLosses`, `hydrateTableOverlaysFromEngine`, `isSpreadsheetFeatureAvailable`, `isSpreadsheetFeatureWritable`, `isUsingStub`, `listWorkbookObjects`, `spreadsheetCompatibilityItem`, `spreadsheetCompatibilityStatus`, `summarizePivotTables`, `summarizeSpreadsheetCompatibility`, `tableOverlaysFromEngine`, `workbookObjectExtension`, `workbookObjectKindCounts`, `workbookObjectKindLabel`, `workbookObjectName`, `workbookObjectsByKind`.
- **Breaking:** Root entry, UI store and mutators (no replacement; the instance API covers the state): `CellAlign`, `CellBorderSide`, `CellBorderStyle`, `CellBorders`, `CellFormat`, `CellGradientFill`, `CellGradientStop`, `CellVAlign`, `CellValidation`, `ChartsSlice`, `ConditionalIconRef`, `ConditionalIconSet`, `ConditionalRule`, `ConditionalScalePoint`, `ConditionalSlice`, `CustomCellStyle`, `ErrorIndicatorSlice`, `FormatSlice`, `MergesSlice`, `NegativeStyle`, `NumFmt`, `PageMargins`, `PageOrientation`, `PageSetup`, `PageSetupSlice`, `PaperSize`, `ProtectionSlice`, `SessionChart`, `SessionChartKind`, `SessionChartUnsupportedReason`, `SlicerNativeSettings`, `SlicerSpec`, `SlicersSlice`, `Sparkline`, `SparklineGroupSettings`, `SparklineKind`, `SparklineSlice`, `SpreadsheetStore`, `State`, `StatusAggKey`, `ThreadedCommentsSlice`, `TracesSlice`, `ValidationErrorStyle`, `ValidationListSource`, `ValidationMeta`, `ValidationOp`, `WatchSlice`, `WorkbookViewMode`, `createSpreadsheetStore`, `getPageSetup`, `mutators`.
- **Breaking:** Root entry, CSV, custom-function and viewport types: `ViewportOptions`, `ExportOptions`, `ImportCSVOptions`, `ImportResult`, `exportCSV`, `importCSV` (use `Sheet.importCsv` / `exportCsv` or `instance.importCsv`), `CustomFunction`, `CustomFunctionMeta`, `CustomFunctionReturn`, `FormulaRegistry`.
- **Breaking:** Root entry, session-only features with no saved form (use `Sheet.addSlicer` / `addChart` / `addTable`): `ChartMutationAuthorization`, `CreateSessionChartOptions`, `CreateSlicerOptions`, `CreateSlicerResult`, `CustomTableStyle`, `FormatAsTableOptions`, `SessionChartLabels`, `SessionChartPatch`, `SessionChartSeriesInput`, `SessionChartsHandle`, `SheetView`, `SheetViewPatch`, `SheetViewSnapshotInput`, `SheetViewSort`, `SheetViewStoreResult`, `TableColumnTotals`, `TableNameError`, `TableOverlay`, `TableOverlayPatch`, `TableStyle`, `TableTotalsFunction`, `activateSheetView`, `addSessionChartSeries`, `applySheetView`, `captureSheetView`, `clearIgnoredCellErrors`, `clearSessionChart`, `clearSessionChartsInRange`, `clearSlicerSelection`, `clearTable`, `clearTablesInRange`, `createSessionChart`, `createSlicer`, `defaultTableOverlay`, `deleteSheetView`, `engineTableOverlays`, `findSheetView`, `findSlicerTable`, `formatAsTable`, `ignoreCellError`, `isBandedRow`, `isCellErrorIgnored`, `isHeaderRow`, `isTotalRow`, `listSessionCharts`, `listSlicerValues`, `listSlicers`, `listTableOverlays`, `recomputeSlicerFilters`, `removeSessionChartSeries`, `removeSlicer`, `removeTable`, `resolveSlicerSpec`, `restoreCellErrorIndicator`, `saveSheetView`, `sessionChartById`, `sessionChartsForRange`, `sessionTableOverlays`, `setSlicerSelected`, `tableForCell`, `tableOverlayAt`, `tableOverlayById`, `toggleCellErrorIgnored`, `updateSessionChart`, `updateSlicer`, `updateTableOverlay`, `upsertSheetView`, `upsertTable`.
- **Breaking:** Root entry, interaction and history internals (use `applyChanges`, `commands` and `history`): `CellBatchCommand`, `CellBatchOperation`, `CellChangeInput`, `HistoryEntry`, `HistoryTransaction`, `InteractionController`, `InteractionControllerOptions`, `OperationEffect`, `OperationIntent`, `Origin`, `canRedo`, `canUndo`, `redo`, `undo`.
- **Breaking:** Root entry, store-and-handle command helpers (use `commands.execute`, `dialogs.open`, the facade, `audit`, `watches`, `Sheet.findAll` / `replaceAll`): `ActiveSignature`, `AllowedEditRangeOptions`, `AutoSumFunction`, `AutofitOptions`, `BorderPreset`, `BuildPrintDocumentOptions`, `CSVDelimiter`, `CSVEncodeOptions`, `CSVParseOptions`, `ClipboardCell`, `ClipboardSnapshot`, `CommentEntry`, `CopyResult`, `CreatePivotTableOptions`, `CreatePivotTableResult`, `DefinedNameAttrs`, `DefinedNameDeleteResult`, `DefinedNameEntry`, `DefinedNameMutationResult`, `ExternalLinkKind`, `ExternalLinkRecord`, `ExternalLinksSummary`, `FUNCTION_SIGNATURES`, `FindMatch`, `FindOptions`, `FormulaScanOptions`, `HyperlinkEntry`, `MarginPreset`, `PageSetupEntry`, `PageSetupPatch`, `PasteOperation`, `PasteSpecialOptions`, `PasteSpecialResult`, `PasteWhat`, `PivotFieldItemVisibility`, `PivotSourceField`, `PrintDocument`, `QuickAnalysisAction`, `QuickAnalysisActionId`, `QuickAnalysisGroup`, `QuickAnalysisInput`, `RibbonFillAction`, `STATUS_AGGREGATE_KEYS`, `SelectionStats`, `SheetProtectionOptions`, `SparklineEntry`, `StatusAggregateEntry`, `TableOption`, `TableRenameResult`, `WORKBOOK_SAVE_FORMATS`, `WorkbookSaveFormat`, `WorkbookSaveLoss`, `WorkbookSaveOutcome`, `XlsbContentLossId`, `addAllowedEditRange`, `addConditionalRule`, `addSheet`, `addTraceArrow`, `applyPasteSpecial`, `applyTextScriptToRange`, `autoSum`, `autofitColWidth`, `autofitColsWidth`, `autofitRowHeight`, `autofitRowsHeight`, `buildPrintDocument`, `clearConditionalRules`, `clearConditionalRulesInRange`, `clearFormat`, `clearHyperlink`, `clearSparkline`, `clearSparklinesInRange`, `clearTraceArrows`, `clearWatchedCells`, `conditionalRulesForRange`, `copy`, `countUniqueRangeCells`, `createPivotTableFromRange`, `cut`, `deleteCols`, `deleteDefinedName`, `deleteRows`, `enabledQuickAnalysisActions`, `findActiveSignature`, `findAll`, `formatNumber`, `hyperlinkAt`, `insertCols`, `insertRows`, `isQuickAnalysisActionEnabled`, `isSheetProtected`, `isWatched`, `listComments`, `listConditionalRules`, `listDefinedNames`, `listEngineHyperlinks`, `listExternalLinks`, `listHyperlinks`, `listPageSetups`, `listSparklines`, `pageSetupForSheet`, `protectedSheetPassword`, `quickAnalysisActionById`, `removeConditionalRuleAt`, `removeDuplicates`, `renameActiveTable`, `replaceAll`, `resetPageSetup`, `resolvePrinterProfileBounds`, `setHyperlink`, `setPageSetup`, `setPrintTitleCols`, `setPrintTitleRows`, `setProtectedSheet`, `setRowsHeight`, `setSparkline`, `setTableColumnFunction`, `setWatchWindowOpen`, `sparklineAt`, `statusAggregateValue`, `suggestFunctions`, `summarizeExternalLinks`, `textToColumns`, `toggleProtectedSheet`, `toggleTableOption`, `toggleWatchCell`, `traceDependents`, `tracePrecedents`, `unwatchCell`, `upsertDefinedName`, `visibleStatusAggregates`, `watchCell`, `whenSheetPasswordsHashed`, `writeWorkbook`.
- **Breaking:** Root entry, ribbon, dialog and editor internals (configure the ribbon with `ribbon()` and `mountToolbar`): `ActiveState`, `ApplyRibbonCommandDeps`, `ArgHelperLabels`, `AutoSumFormulaName`, `AutocompleteLabels`, `BORDER_PRESETS`, `BORDER_STYLES`, `ConditionalApplyFormatControls`, `ConditionalApplyFormatLabels`, `ConditionalApplyFormatOptions`, `ConditionalDialogOpenOptions`, `ConditionalFormatDialogStyle`, `ConditionalFormatStyleOption`, `ConditionalFormatStyleStrings`, `ContextMenuDeps`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_ATTRS`, `DYNAMIC_RIBBON_DROPDOWN_HANDLER_DATASET_KEYS`, `DYNAMIC_RIBBON_DROPDOWN_MENU_REFRESHERS`, `DynamicDropdownMenuRefresherKey`, `DynamicDropdownsApi`, `DynamicDropdownsCtx`, `DynamicDropdownsUiTheme`, `EMPTY_ACTIVE_STATE`, `ErrorTriangleHit`, `ErrorTriangleKind`, `FONT_FAMILIES`, `FONT_SIZES`, `FUNCTION_DESCRIPTIONS`, `FunctionCategory`, `FxDialogOpenOptions`, `GridHitState`, `RIBBON_KEYSHORTCUTS`, `RIBBON_TAB_LABELS`, `RangePickerControlOptions`, `ReportDialogLabels`, `ReportItem`, `ReportOptions`, `ResolvedTheme`, `ReviewCell`, `ReviewCellValue`, `RibbonActivationEntry`, `RibbonActivationKind`, `RibbonActivationSpec`, `RibbonCommandTableMutator`, `RibbonDropdownSpec`, `RibbonFillSeriesMode`, `RibbonMenuFactory`, `RibbonMenus`, `RibbonRenderHelpers`, `RibbonReportItem`, `RibbonReportLang`, `RibbonRuntime`, `RibbonUiState`, `SHAPE_CONTEXTUAL_RIBBON_TABS`, `ScriptCommand`, `SpreadsheetCompatibilityReportItem`, `TABLE_CONTEXTUAL_RIBBON_TABS`, `TableVariantId`, `ToolbarLang`, `ToolbarMenuText`, `ToolbarText`, `TotalsChevron`, `ValidationChevron`, `analyzeAccessibilityCells`, `analyzeSpellingCells`, `appendConditionalApplyFormatControls`, `applyConditionalStylePreview`, `applyPatchToConditionalApplyControls`, `applyPresetPatchToConditionalApplyControls`, `applyRibbonCommand`, `attachContextMenu`, `attachRangePickerButton`, `buildFileLossReport`, `buildSpreadsheetCompatibilityReport`, `collectConditionalApplyPatch`, `conditionalStyleFromValue`, `conditionalStyleOptions`, `createDynamicDropdowns`, `de`, `dictionaries`, `dictionaryLocaleFor`, `en`, `fr`, `full`, `gridHitState`, `isRibbonActivatableCommand`, `ja`, `ko`, `localizeBorderPresets`, `localizeBorderStyles`, `minimal`, `openDataTableDialog`, `parseScriptCommand`, `presets`, `projectActiveState`, `projectDisabledState`, `reportDialogLabels`, `resolveFlags`, `resolveTheme`, `ribbonActivatableCommandIds`, `ribbonActivatableCommands`, `ribbonActivatableSurfaceCommandIds`, `ribbonActivatableSurfaceCommands`, `ribbonActivationCategories`, `ribbonActivationCommandIds`, `ribbonActivationEntries`, `ribbonActivationEntriesForCommands`, `ribbonActivationForCommand`, `ribbonSurfaceCommandIds`, `ribbonSurfaceCommands`, `ribbonTabLabel`, `showConditionalFormatCustomStyleDialog`, `showReport`, `standard`, `th`, `updateRangePickerLabel`, `zh`.
- **Breaking:** Root entry, with no replacement: `inferPivotFieldItems`, `inferPivotSourceFields` (use `PivotCache.listFields` / `listFieldSharedItems`), `openHostMenuFirstDropdown`, `chooseWorkbookSaveFormat` and `workbookSaveFormats` (`SAVE_FORMATS` and `SaveFormat` are exported); `saveWorkbookWithPrompts` / `SaveWorkbookWithPromptsOptions` are `saveWithPrompts(spreadsheet, { format, host })` / `SaveWithPromptsOptions` in `/toolbar`.
- **Breaking:** Moved from the root entry to `@libraz/formulon-cell/toolbar`: `BuildRibbonModelOptions`, `BuildRibbonSearchIndexOptions`, `CHART_CONTEXTUAL_RIBBON_TABS`, `CONTEXTUAL_RIBBON_TABS`, `DisabledReasonProjectionOptions`, `EXCEL365_MAC_RIBBON_TABS`, `EXCEL365_STANDARD_RIBBON_TABS`, `MountToolbarOptions`, `OPTIONAL_RIBBON_TABS`, `PICTURE_CONTEXTUAL_RIBBON_TABS`, `RIBBON_TABS`, `RibbonCommand`, `RibbonDisplayMode`, `RibbonGroupModel`, `RibbonHooks`, `RibbonOption`, `RibbonProfile`, `RibbonSearchItem`, `RibbonSearchItemKind`, `RibbonSearchUsagePrior`, `RibbonTab`, `RibbonTabModel`, `buildRibbonModel`, `buildRibbonSearchIndex`, `projectDisabledReason`, `queryRibbonSearchIndex`; `Spreadsheet.mountToolbar` is `mountToolbar` there, resolving a `Toolbar`.
- **Breaking:** Moved from the root entry to `@libraz/formulon-cell/extensions`: `ALL_FEATURE_IDS`, `Extension`, `ExtensionContext`, `ExtensionHandle`, `ExtensionInput`, `FeatureFlags`, `FeatureId`, `ResolvedSpreadsheetUiOptions`, `allBuiltIns`, `charts`, `clipboard`, `conditionalDialog`, `contextMenu`, `findReplace`, `formatDialog`, `formatPainter`, `goToSpecialDialog`, `hoverComment`, `hyperlinkDialog`, `isFeatureDefaultOff`, `iterativeDialog`, `namedRangeDialog`, `pageSetupDialog`, `pasteSpecial`, `pivotTableDialog`, `quickAnalysis`, `resolveSpreadsheetUiOptions`, `slicer`, `statusBar`, `validationList`, `viewToolbar`, `watchWindow`, `wheel`, `workbookObjects`.
- **Breaking:** Moved from the root entry to `@libraz/formulon-cell/charts`: `CategoryChartData`, `CategoryChartSeries`, `ChartAxisSpec`, `ChartData`, `ChartDataLabelSpec`, `ChartDataLabelsSpec`, `ChartEmptyCellMode`, `ChartFillSpec`, `ChartFilterSpec`, `ChartGrouping`, `ChartKind`, `ChartLabelPosition`, `ChartLegendSpec`, `ChartLineSpec`, `ChartMarkerSpec`, `ChartPlotBounds`, `ChartPointState`, `ChartPointStyleSpec`, `ChartPrimitive`, `ChartPrimitiveRole`, `ChartPrimitiveTag`, `ChartScatterStyle`, `ChartScene`, `ChartSeriesDirection`, `ChartSeriesStyleSpec`, `ChartSpec`, `ChartValueFormatter`, `XYChartData`, `XYChartPoint`, `XYChartSeries`, `formatChartNumber`, `formatChartValue`, `layoutChart`, `layoutUnsupportedChart`.
- **Breaking:** Removed from `@libraz/formulon-cell/extensions`: `presets`, `full`, `minimal`, `standard` (use `ui.profile` or `resolveSpreadsheetUiOptions({ profile }).features`), `resolveFlags`, `DEFAULT_OFF_FEATURE_IDS` (use `isFeatureDefaultOff`), `dedupeById`, `flattenExtensions`, `sortByPriority`, and the root-only `ThemeName`, `resolveSpreadsheetPlatform`, `SpreadsheetUiOptions`, `SpreadsheetUiProfile`, `SpreadsheetPlatform`, `ResolvedSpreadsheetPlatform` and `SpreadsheetFeatureSwitches`.

### Fixed

- Accessibility: ribbon dropdowns and labelled buttons include their visible text in their accessible names, the Number Format dropdown shows its focus ring, and Mac zoom buttons and the formula bar input meet the minimum target size.
- Packaging: the published package no longer ships declaration maps, and its declarations keep their doc comments.
- Keyboard: Shift+F3 opens Insert Function, Alt+Down opens split-button menus, menus follow native menu keys, list-like panes take one tab stop with arrow-key navigation, docked panes keep Tab and arrow keys, Tab in the formula bar commits and moves on, Return in dialogs no longer presses OK during IME composition or from a focused button or list, and Escape closes Calculation Options from any control.
- Focus: closing a dialog, panel or pane returns focus to the control that opened it, or to the grid; backstage Escape leaves focus on the File tab; panes, Find, filter dropdowns and the comment editor take focus as they open and no longer pull it back later.
- Mac dialog layout no longer overlaps labels and controls in any language, and Home, File, Text to Columns, Format Cells, Go To Special, Page Setup, protection and Find labels match the desktop's.
- Rendering: Mac column and row headers use the Normal font at the cell text size, bottom-aligned text sits at the desktop offset at every size and zoom, and popovers sit on whole pixels.
- PivotTables: column widths follow the Autofit option on every path, filters of every kind survive report edits, date filters parse in the workbook locale, and `update({ workbook })` with a PivotTable selected no longer fails.
- Column filters: zero and (Blanks) order correctly, unrepresentable file criteria open without a chosen condition while still filtering, custom-list sorts are kept with the filter, hidden filter buttons stay hidden, and switching conditions that hide the same rows is its own undo step.
- Time-period conditional formats judge by the last recalculation's date (or the engine's pinned clock) and match again for rules from a loaded file.
- Styles: built-in cell styles are recognised by id whatever their saved name, a new table style may not reuse another's name, custom styles show as current, and styles made after the ribbon is shown appear in their gallery at once.
- Sparklines: oversized sources are refused, and flat date axes, win/loss baselines, quoted sheet names, all-equal values, single values and date-ordered lines draw correctly.
- Insert Slicer adds every chosen field as one undo step and targets only the active table; a refused slicer click leaves focus on its alert.
- A hyperlink or note removed through the workbook API leaves the grid too; double-clicked Format Painter stays on; sheet names shaped like references or numbers are quoted in the Mac Subtotal and Consolidate dialogs.
- A data validation rule whose formula the engine respells is still checked by the engine.
- Formula editing: one undo takes back a reference picked with the arrow keys or the pointer as a whole in browsers on Windows and Linux, as it does on macOS.
- The print document's end-of-sheet comments heading follows the UI strings.
- Controls that would do nothing are no longer offered: Draw tab Pen and Eraser without a drawing hook, and context-menu items whose dialog is turned off.

## 0.14.0 — 2026-11-02

### Added

- Stacked vertical text (`rotation: 'vertical'`, OOXML text rotation 255) is read from and written back to the workbook and painted one character per line; wrapped text stacks into columns laid right to left. The Format Cells Orientation tile toggles it, and the ribbon's Vertical Text item applies it instead of a 90 degree rotation and shows as active.
- `--fc-cell-auto-fg` (`ResolvedTheme.cellAutoFg`) is the automatic cell text colour: pure black in the paper and contrast themes, following `--fc-fg` in ink. Text, number, boolean and error values in the paper theme use it, and the Mac platform no longer colours booleans green.

### Changed

- Grid rules, fills, borders and text are drawn on device pixels the way the desktop spreadsheet draws them: gridlines sit on each cell's trailing rule, shared border edges resolve by style precedence with matching joins and dash phases, and text shares a row baseline. The selection outline, fill handle and in-cell editor frame line up with the new rules.
- Left, right and centre-aligned text, indented text and formula results overflow into empty neighbours in the direction their alignment implies, and the gridlines and border edges they cross are hidden. Fills and borders no longer stop overflow; shrink-to-fit text never overflows.
- Rotated, wrapped and underlined text, conditional-format icon sets, data bars, the list-validation dropdown button, the note marker, the error indicator and row numbers take the desktop sizes and placement. Icon sets are redrawn per family and follow the cell's vertical alignment and the sheet zoom; gradient data bars fade to the bar colour mixed 82% toward white.
- Column and row headings use the workbook's Normal font.
- The Format Cells dialog follows the desktop layout: the number tab's sample shows only the formatted value, vertical alignment has no General entry, the border preset is Inside, the line-style gallery uses the desktop order, protection checkboxes stack, and Japanese alignment labels are added.
- The ribbon's currency and percent buttons use desktop-style tooltips.
- General numbers never group thousands, and General scientific notation drops trailing mantissa zeros (`1E+20`).

### Fixed

- Engine colours with a zero alpha byte, common in files from other writers, no longer paint fills, colour scales and data bars transparent.
- Theme fonts without a charset resolve through the script face of the profile the workbook was opened with, so a Japanese-profile sheet gets its theme typeface and the matching default row height, and switching the UI language keeps the faces the book opened with. `WorkbookHandle.fontScriptProfile` holds that profile.
- The error indicator marks only formula cells whose result is an error, and a bare `=NA()` is not flagged.
- The active cell clears only its own surface, so range shading under the rules it owns stays visible.
- Editing a merged cell frames the whole merge.
- The find and replace panel stays within a short host and scrolls its body while the title bar, tabs and footer stay in view.
- A column or row resize cursor is no longer cleared by pointer moves over the grid.
- AutoFit returns a single line in the Normal font to the default row height.

## 0.13.0 — 2026-10-31

### Added

- Keyboard point mode for formulas, in the cell editor and the formula bar. At an empty operand position (after `=`, an operator, a comma or an open parenthesis) the arrow keys insert a reference to the neighbouring cell and keep moving or extending it; F2 switches between edit and point mode, typing into a cell starts in point mode, and a reference picked with the mouse continues with the next arrow key. Ctrl+Arrow in point mode jumps to the edge of the data, and on the grid it stays fast across long gaps of empty cells.
- Ctrl+Z (Cmd+Z on a Mac) in the cell editor and the formula bar undoes within the formula draft and Ctrl+Y or Ctrl+Shift+Z redoes, separately from the sheet's undo stack.
- With R1C1 references on, formulas are read relative to the edited cell: the cell editor, F4 and the reference highlight resolve `R[-1]C[2]` against the cell being edited, references to other workbooks are converted when the entry is committed, and Ctrl+Enter fills the selection with the formula.
- A URL typed into a cell becomes a hyperlink when the editor commits.
- A row with no explicit height grows to fit the largest font size in it, so a larger font no longer clips and a smaller one no longer leaves extra space. The height follows format changes made in the workbook file and is used for layout, painting and hit-testing.
- `--fc-tb-on-accent` is the foreground colour for text and icons on the toolbar accent, used by the ribbon, backstage and command bar.

### Changed

- **Breaking:** The root entry point exports only the documented API: the names the documentation, the React and Vue packages and the demos use, and the types their signatures refer to. The remaining internal names are no longer exported. Type re-exports of `@libraz/formulon` are removed; import those types from `@libraz/formulon`.
- Dialogs for Find and Replace, Manage Rules, Evaluate Formula, External Links, Iterative Calculation and Cell Styles share the Format Cells dialog's look. Confirm buttons are ordered by platform, single-page dialogs size to their content, and native controls and focus rings take the theme accent.
- Dark-theme dialogs use recessed lists and inputs, and the status bar border is neutral.
- Copy, Cut and context-menu clipboard refresh plan the copied range without building the text, so the copied-band outline no longer localizes formulas it never shows.
- Conditional formats are evaluated only for the rows and columns on screen, frozen panes included, instead of the whole rule range.
- The demo toolbar's save, undo, redo and search icons and the avatar take their colour from the toolbar instead of fixed colours.

### Fixed

- A formula being edited keeps its text while the pointer or the keyboard picks references, and F9 in the formula bar previews the result only while editing. F9 and a clicked R1C1 reference resolve against the cell being edited even after the active cell moves, and F4 and Cmd+T no longer rewrite a read-only formula display. Text results in the preview escape embedded quotes.
- Sheet names with apostrophes or spaces are read correctly in references, a function call followed by a space is no longer taken for a range intersection, and a caret inside a quoted sheet name, a string or a structured-reference header no longer offers function completions.
- Formula suggestions line up with the caret, Tab and Enter complete into an existing parenthesis, and names with special characters in structured references are escaped in completions.
- The Format Cells dialog shows a mixed state for a selection whose cells differ, including cells that inherit a row or column format, and whole-sheet font and number format changes apply quickly.
- Cell formats resolve from the row or column format a cell inherits, and named styles are written back for the workbook's built-in styles; a workbook with no styles starts with Normal.
- Copying a whole sheet copies only the area holding cells, formats or merges, and Cut refuses a whole-sheet selection without replacing the clipboard. Pasting values from text or a rectangle is one engine write and one undo step.
- Popup menus, chip buttons and context menus are created in the host element's own document, so they work in an iframe. A menu opened from the keyboard appears at the active cell and closes when the window is resized.
- The Mac formula palette and Insert Function resolve localized function names the same way, and opening the palette on a disposed workbook no longer throws.
- A doughnut chart without series no longer shrinks its plot for an empty legend, and unnamed series are measured with their own index.
- The object menu keeps one highlighted item as focus and pointer move, and Enter or Space does nothing unless an enabled item has focus.
- The ribbon tab rail no longer shows a scrollbar over the tabs on a narrow window, so a click right after scrolling the rail selects the tab instead of landing on the scrollbar.
- Choosing a colour from a ribbon dropdown closes the menu and returns focus to the button before the command runs, so a command that takes focus keeps it.
- The icon-set threshold input rule applies only to the icon-set rows of the conditional format dialog.

## 0.12.0 — 2026-10-30

### Added

- `WorkbookHandle.createDefault()` and `loadBytes()` take `locateFile`, passed to the engine to resolve its `.wasm` URL for hosts that serve it from a CDN or a sub-path.
- Every stylesheet rule sits in a declared cascade layer, and the ribbon toolbar bundle has its own `fc.chrome` layer. A host whose own unlayered element resets override the spreadsheet's styles can restore them with `revert-layer`, as `styles/README.md` describes.
- Arrow keys, Tab, the move after Enter and movement inside a selection skip hidden rows and columns and step over merged cells. On a Mac, Tab moves along a row and Return goes back to the column where the Tab run started.

### Changed

- The hit targets a grid paints (fill handle, validation and totals chevrons, error triangles, outline toggles, page-view handles) belong to that grid. `gridHitState(grid)` returns them and replaces `getErrorTriangleHits()`.
- Painting, navigation and editing do less work on large sheets: number and date formatters, text segmenters, spill error checks and merged-cell diagonal borders are cached, the status bar sums a whole row or column without scanning the sheet, the screen-reader mirror is updated in place, and the ribbon is rebuilt only when the interaction policy changes.
- Copy and Paste read only the copied range from the workbook instead of the whole sheet, and pasting a copied band of values and formulas is one engine write and one undo step.

### Fixed

- Two spreadsheets on one page no longer hit-test each other's fill handle, validation dropdown, totals picker or error indicators, and their conditional formats are no longer recomputed on every frame.
- Only the topmost dialog handles Escape, Tab and a backdrop click, so closing a nested dialog no longer closes the one below it. The name manager focuses New when it opens and returns focus to New or Edit after its editor closes.
- Tab cycles through a dialog's controls with a radio group as one stop. Enter on a dialog button keeps its own action, and the Enter that confirms IME input no longer submits the dialog.
- The Insert Cells and Delete Cells direction dialog keeps keyboard focus while open, submits with Enter on a direction, shows which direction has focus, and closes with the spreadsheet.
- Context menus, the sheet-tab menu, the status-bar chooser and the object menu close when focus leaves them or on Tab, fit a short window and scroll, and right-clicking the status bar no longer opens the cell menu.
- A context menu keeps one highlighted item as the pointer or keyboard moves between a submenu and its parent, and the mini toolbar shows whether the active cell (or its merge) is bold, italic, underlined or aligned.
- Custom selects skip disabled options, cannot be opened while disabled, and close on Tab, focus loss, an outside click or the window losing focus.
- Manage Rules lists each conditional-format rule once, and Space, Enter and Delete on a rule's own controls keep their normal meaning.
- After the named-range delete confirmation, focus returns to the Delete button or the list, and the confirmation fits long names.

## 0.11.0 — 2026-10-27

### Added

- A selected chart outlines its data on the grid in the spreadsheet's colours: series names in red, categories (or X values) in purple, values in blue. The outline is published as `state.ui.chartSourceRefs` and set, with the selected object, by `mutators.setSelectedObject`.
- Chart data points show a tooltip with the series, point and value; pie and doughnut slices add their share of the total. `sessionCharts` strings gain `pointTooltip` and `pointValue`.
- Double-clicking a chart opens its settings, and Escape or a press outside the chart deselects it.
- A selected chart, picture or shape takes the place of the cell selection: the name box shows its name the way the spreadsheet numbers objects (`Chart 1`, `Picture 1`, `Oval 2`), the formula bar is empty, and the cell cursor, range shading, fill handle and header highlight are hidden. The selection is published as `state.ui.selectedObject`. `sessionCharts` strings gain `objectName`.
- Pictures and shapes have their own `sessionIllustrations` strings, with the spreadsheet's object names in all seven locales. `attachSessionIllustrations` takes them as `labels` and its handle gains `setLabels`.
- Right-clicking a chart, picture or shape opens its own menu instead of the cell menu, also from Shift+F10 or the context-menu key. A chart's menu offers Change Chart Type, Select Data and Format Chart Area, which open the matching settings tab, and every object can be brought to the front or sent to the back. `arrangeSessionChart` reorders a chart among its sheet's charts as one undo step. `sessionCharts` strings gain `changeChartType`, `selectData`, `formatChartArea`, `bringToFront` and `sendToBack`; `sessionIllustrations` strings gain `bringToFront` and `sendToBack`.
- Holding Alt while moving or sizing a chart, picture or shape docks the dragged edges to the nearest gridlines.
- Ctrl+D (Cmd+D on a Mac) duplicates the selected chart, picture or shape on top, offset from the original, and selects the copy. `duplicateSessionChart` copies a chart with every setting the engine stores, as one undo step.
- A selected chart adds the Chart Design and Format tabs to the end of the ribbon, in the accent colour. A chart inserted or pasted opens Chart Design, and the ribbon goes back to the tab it was on once the chart is left. Chart Design adds, moves and removes axis titles, the chart title, data labels, gridlines and the legend, recolours the series with a palette, switches rows and columns, and opens the data and chart type settings; Format opens the format settings, moves the chart forward or backward and opens the Selection Pane. Each change is one undo step. `buildRibbonModel` takes `contextualTabs` (`CHART_CONTEXTUAL_RIBBON_TABS`), the instance gains `openChartSettings`, and `applySessionChartElement`, `applySessionChartColors` and `switchSessionChartRowColumn` do the same from code.
- A selected shape adds the Shape Format tab and a selected picture the Picture Format tab, opened when the object is inserted like Chart Design. Shape Format fills a shape and colours its outline from the theme and standard colours, or takes either away, without one changing the other; lines and arrows have an outline only. Both tabs, and the chart's Format tab, move the object forward or backward and open the Selection Pane. Each change is one undo step. A shape's outline has its own `lineColor`, a `lineWidth` of 0 is No Outline and an `opacity` of 0 is No Fill. `SHAPE_CONTEXTUAL_RIBBON_TABS`, `PICTURE_CONTEXTUAL_RIBBON_TABS` and `CONTEXTUAL_RIBBON_TABS` name the tabs, and `selectedSessionIllustration`, `applySessionShapeFill` and `applySessionShapeOutline` do the same from code.
- Shape Outline sets the outline's weight, from ¼ pt to 6 pt, and its dashes, from Solid to Long Dash Dot Dot, in submenus beside the colours; a weight or dash turns a missing outline back on. `lineWidth` is in points and `lineDash` holds the dash; `applySessionShapeOutlineWeight` and `applySessionShapeOutlineDash` do the same from code, each as one undo step.
- Copy, Cut and Paste act on a selected chart, picture or shape, from the keyboard or the ribbon. Paste places the object with its top-left corner at the active cell, on any sheet, and selects it; a pasted chart keeps charting the cells it was copied from. Cut takes the object off the sheet at once. A copy of cells, or text copied in another application, replaces the copied object. `copySessionChart` / `pasteSessionChart` and `copySessionIllustration` / `pasteSessionIllustration` do the same from code, each paste as one undo step. `attachSessionCharts` and `attachSessionIllustrations` select an object another part of the sheet puts in `state.ui.selectedObject`.
- Typed error literals such as `#N/A` and `#DIV/0!` are stored as error values, with the German and French spellings in those locales. `CoercedInput` gains an `error` kind.
- Tables keep their style name, stripes, first and last column flags and totals row, with per-column totals functions, in the workbook; renaming goes through `updateTable`. A Table Design ribbon tab edits the name, the Header Row, Total Row and banding toggles and the totals function; the Header and Total Row toggles grow or shrink the table and shift the cells below as the desktop spreadsheet does. Custom table and pivot styles are supported, each table has its own AutoFilter (a sheet keeps one filter per table), Format as Table is refused over another table, and table edits, removals and undo reach the saved file.
- PivotTables are edited and deleted from the definition stored in the workbook, which supplies fields, order, data fields, number formats, item visibility and grand totals. Fields can be removed from the report and subtotals set to Automatic or Custom. Captions (Row Labels, Grand Total, (blank)) and new value field names follow the UI language, typing over a pivot is refused with the spreadsheet's message, New Worksheet places the report at A3 and creating one is a single undo step. Right-clicking a pivot cell opens a pivot menu, and Summarize By lists all eleven aggregations.
- Shapes, sparklines and table slicers are written to the workbook and restored on load, with undo. Shape properties the file format cannot store (arrows, dashes, corner radius, fractional opacity, rotated, grouped or gradient geometry) are disabled in the UI instead of being dropped on save.
- Workbook structure protection stores a hashed password, and Allow Edit Ranges has a manager dialog that is unavailable on a protected sheet. A range with a password asks for it once per session before the first edit, on every path that writes cells: paste, fill, AutoFill, Clear, AutoSum, Text to Columns, sort, find and replace, formatting, merge, hyperlinks, comments, Remove Duplicates, the formula bar and the date and time shortcuts. Edits that touch locked cells outside every allowed range are refused before any prompt, and the date and time shortcuts no longer write locked cells on a protected sheet. `verifyWorkbookStructurePassword` checks a structure password.
- Defined names keep their comment and hidden attribute; hidden names stay out of the pickers. Names accept Japanese and other non-ASCII text, Create from Selection keeps Japanese labels, New Name refuses duplicates and renaming is one undo step. The Name Box jumps to ranges on other sheets, takes sheet-qualified and multi-area references and shows the name of a matching range, and the cell editor suggests defined and table names beside functions.
- View settings are saved per sheet and restored on load: Show Formulas, Show Outline Symbols (Ctrl+8), outline collapse state, rows hidden by default, the view mode (Normal, Page Layout, Page Break Preview) and its zoom, the selected tab, the active sheet, and each sheet's selection and scroll position. View > Split adds draggable split bars and switches with Freeze Panes. Freeze Panes, Freeze Top Row and Freeze First Column freeze from the scroll position, Unfreeze scrolls back, and the divider is a themable rule (`--fc-freeze-rule`). `applyFreezeMode` and `FreezeMode` are exported.
- Calculation options are saved and applied: recalculate before saving, the R1C1 reference style, precision as displayed (stored constants and new entries are rounded, as one undo step) and the 1904 date system, which every date and serial conversion follows. What-If Analysis > Data Table and Goal Seek are on both ribbons; `{=TABLE()}` results are read-only and every write path refuses edits into a result block, and the Automatic except tables policy skips them on recalculation.
- Font outline, shadow, condense and extend, and gradient fills, survive reformatting, and Format Cells gains Fill Effects and, on the Mac ribbon, Outline and Shadow. Conditional-format icon sets can use a custom icon for each level (`customIcons`), the set names map to the right artwork, and `ConditionalIconSet` gains `arrowsGray3`, `arrows4`, `arrowsGray4`, `arrowsGray5`, `signs3`, `traffic4`, `redToBlack4`, `symbolsCircled3` and `ratings4`.
- Show Note, Hide Note and Show All Notes are saved with the workbook, and a shown note stays shown through sort, shift, cut and paste.
- Save As offers `.xlsb`. Before content the binary writer drops is lost, a warning lists the categories. `writeWorkbook`, `saveWorkbookWithPrompts` and `chooseWorkbookSaveFormat` are exported. `loadDiagnostics()` and `lastSaveDiagnostics()` report what a file lost on load and save, and the compatibility report lists the non-zero counters as warning rows with their counts.
- Capability probes and compatibility entries cover each feature above, with strings in all seven locales.
- Zoom runs from 10% to 400% with a status-bar slider centred on 100%; the zoom buttons and the wheel step to the next 10%.
- Number formats paint their `[Red]` and `[ColorN]` colour tags and `*x` repeat fills on screen and in print. The font size list adds 22, 26, 48 and 72.
- The grid renders each platform's sheet geometry: a mounted workbook is created for the active platform, the Mac profile lays out columns, rows and cell text at 1 pt per screen pixel, and the geometry switches at runtime. Column widths and row heights snap to whole screen pixels, a row can be up to 409 pt, and the Mac default row height is recomputed from the Normal font unless the sheet pins it with a custom height. On the Mac profile the cell context menu is the native-style menu and the Home ribbon follows the desktop Mac layout.
- Row Height takes points and Column Width takes characters of the Normal font; the field opens with the selection's shared size and a size of zero hides the rows or columns. Rows and columns can shrink to one screen pixel.
- Go To lists range names and the last four jumps and accepts names, sheet-qualified and multi-area references. Go To Special offers the desktop spreadsheet's options, including current region and array, row and column differences, precedents and dependents, last cell, visible cells and the conditional-format and validation choices. `findMatchingRanges` and `selectionFromRanges` replace `findMatchingCells` and `GoToScope`.
- Phonetic guides are shown only on cells whose Show Phonetic flag is on, and a Phonetic Settings dialog sets the guide's kana form (hiragana, full- or half-width katakana) and alignment. The two phonetic buttons become one Show/Hide split button.
- Ctrl/Cmd+click on an in-document link goes to its sheet and selects the target, and every cell of a range link is clickable.
- Traditional Chinese tags (`zh-Hant`, `zh-TW`, `zh-HK`, `zh-MO`) use the Traditional Chinese Windows and Mac profiles instead of Simplified.
- Hyperlink locations, validation formula limits and list sources, AutoFilter colour criteria and sort state, named cell styles, conditional-format priority and Stop If True, Date Occurring rules, sheet tab colours, the outline summary position, first-page and even-page headers and footers, and pictures moved by row, column or sheet edits are saved and read back. Data > Outline gains the summary-below and summary-right toggles.

### Changed

- Gridlines and the header rules are one CSS pixel at every display scale, snapped to device pixels, instead of one device pixel. A shaded range keeps a 1px gap in the sheet colour inside its border, and the accent bar of a selected header covers the rule beside the header and one pixel inside it. On a Mac the gridline, header, rule and range shading colours are the ones Excel for Mac paints. `ResolvedTheme` gains `headerBg` and `headerRule`, read from `--fc-header-bg` and `--fc-header-rule`.
- The colour palettes of the ribbon, the Borders menu, Shape Format and the Format Cells dialog show the workbook theme's colours, each over its five lighter and darker variants as the spreadsheet paints them, and follow a theme change. A new workbook shows the default theme's colours instead of an older theme's, and each swatch is named by its role, such as "Accent 1, Lighter 80%". `themeColorColumns` builds the grid from a theme and `syncColorPaletteTheme` updates a palette already shown.
- A shape fills its whole frame, whatever its proportions, with its outline centred on the edge. A new shape is filled solid in accent 1 of the default theme with a 1.5 pt dark outline, as the spreadsheet draws one, and its outline no longer follows the fill colour. `DEFAULT_SHAPE_COLOR` moves to the shape format commands, beside `DEFAULT_SHAPE_OUTLINE_COLOR` and `DEFAULT_SHAPE_LINE_WIDTH`.
- The chart frame follows the desktop spreadsheet: the title is drawn inside the chart, the frame is flat with a hairline border, a selected chart has eight sizing handles, and the elements, styles and filters buttons sit outside its right edge as icons. A chart moves from a press anywhere on it, and a Shift-dragged corner keeps its shape. `sessionCharts` strings gain `elementsButton`, `stylesButton` and `filtersButton`.
- Automatic value axes are scaled the way the spreadsheet scales them: a twentieth of the data span is added as headroom and the bound is rounded out to a major unit of 1, 2 or 5 times a power of ten that leaves at least five intervals. A positive axis starts at zero unless the data spans less than a sixth of its maximum. The default column chart of values up to 15 now runs from 0 to 16 in steps of 2.
- Chart titles are 14 px, and a horizontal legend is centred under or over the chart.
- Selecting one chart, picture or shape leaves the one selected before, so the selected object and its ribbon tabs always agree.
- A press on the ribbon no longer deselects a selected chart, picture or shape, and Page Layout's Arrange menu moves a selected chart.
- A chart, picture or shape inserted from the ribbon or from Quick Analysis is selected and takes the keyboard focus, so it can be moved, copied or deleted at once. `createRibbonChartFromSelection`, `createRibbonShapeFromSelection` and `createRibbonImageFromSelection` select what they insert.
- A data label that would run off the chart is moved back inside it instead of being shortened.
- Pictures and shapes are selected and sized like charts: eight sizing handles, a press anywhere moves the object once it travels a few pixels, the frame follows the pointer and the drag is recorded as one undo step, and Escape or a press outside deselects. A picture keeps its shape from a corner; a shape keeps it with Shift.
- Typed input is parsed the way the desktop spreadsheet parses it in each of the seven locales, checked against a capture from the desktop application. A General cell now picks up the number format the desktop spreadsheet attaches: `#,##0` for grouped numbers, `0.00E+00` for exponents, the system short date for dates, `# ?/?` for mixed fractions, and the locale's currency format with no decimals for whole amounts. Month/day (`1/5`), year/month, CJK and Japanese-era dates, date + time pairs, hour-only AM/PM times and fractional seconds are recognised, and month names follow the locale. Booleans and errors must be typed without surrounding spaces, and German and French accept only their own spellings.
- AutoFill extends a selection the way the desktop spreadsheet does in each of the seven locales, checked against a capture from the desktop application. A lone date steps by a day and a lone time by an hour, dates on one day of the month step by months, and irregular dates repeat. Day and month names come from the locale's own built-in lists, ordinals such as `1st` step where the locale supports them, and `Q3`, `Qtr 3` and similar labels wrap after 4 where the spreadsheet wraps them. In a mixed source, each run of numbers or numbered text steps on its own. The Fill Series option makes a lone number count up. Sorting by a custom list uses the same locale lists.
- Accounting formats are written the way the desktop spreadsheet writes them in the workbook's locale, built from the engine's built-in accounting codes, instead of one pattern for every locale. A loaded accounting format keeps its code, including formats with the symbol after the amount or without a symbol. The Comma and Currency cell styles use the locale's accounting formats, and in Japanese the red-minus number and currency formats, with the yen sign before the minus, as the spreadsheet does. An accounting `NumFmt` may carry its `pattern`. A loaded currency format keeps its code the same way, so `"¥"#,##0;[Red]"¥"\-#,##0` is no longer rewritten with a locale tag, and a currency `NumFmt` may carry its `pattern` too. Increase Decimal and Decrease Decimal change the places of a currency or accounting format, keeping its layout. `applyCellStyle` and `applyCellStyleByName` take the same `context` as `applyCellStyleToSelection`, so a workbook passed there sets the style's locale; `applyCellStyle` now returns whether it applied.
- **Breaking:** `addAllowedEditRange` returns `string | null`: `null` when the sheet is protected, where it used to add the range anyway.
- **Breaking:** `workbookStructurePassword` is deprecated; use `verifyWorkbookStructurePassword`, which checks a password against the stored hash.
- **Breaking:** `WorkbookHandle.saveWithDiagnostics('xlsb')` throws on an engine without binary save instead of returning `.xlsx` bytes. Check `capabilities.xlsbSave` first.
- **Breaking:** `ConditionalIconSet` has nine new members, so a `switch` over it that must be exhaustive needs the new cases.
- **Breaking:** A new table is styled `TableStyleMedium2` (accent 1) instead of the previous blue, and `DEFAULT_TABLE_COLOR` is `#4472c4`. `setFreezePanes` no longer takes a history argument, since freezing is a view setting and not an undo step.
- Depends on `@libraz/formulon` 0.18.0 (through 0.17.0). The engine stores tables, pivot definitions, shapes, sparklines, slicers, workbook protection, view and calculation settings, font effects, gradient fills, note visibility and each sheet's view state, reports what a file lost on load and save, writes `.xlsb`, and resolves locale-only number formats and theme fonts by the workbook's profile.

### Removed

- The chart close button, the `close` string of `sessionCharts`, and the `closeLabel` option of `attachSessionCharts`. Delete removes a selected chart.
- The `closeLabel`, `pictureLabel`, `shapeLabel` and `resizeLabel` options of `attachSessionIllustrations`, and the `resize` string of `sessionCharts`.
- The pixel prompts for row height and column width, and their strings.

### Fixed

- Charts and anchored pictures scroll off with their anchor cell instead of sticking to the first visible column or row, and they pass under the headers and frozen panes.
- Keys pressed while a chart, picture or shape is selected no longer type into, move or copy the active cell under it; Undo, Redo and other sheet shortcuts still work.
- A duplicated imported picture is placed offset from the original instead of exactly on top of it.
- Charts, pictures and shapes are drawn on their anchor cells; they sat one formula-bar height too high. `attachSessionCharts` and `attachSessionIllustrations` take a `layer` to draw over, whose corner is the grid's.
- A chart, picture or shape keeps keyboard focus after it is moved or resized with the arrow keys, so the next key still reaches it, and focus returns to the sheet when Undo takes a selected object away.
- The `workbookObjects()` extension factory duplicates, deletes and edits workbook pictures in the workbook, as the default objects pane does, instead of leaving them unchanged.
- The long date format offered for Japanese and Chinese was missing its closing quote and displayed the date serial.
- Loading a number format no longer drops the backslash-escaped currency symbol or the parentheses of a negative section, and date, time and custom formats keep their quoted literals and locale tags. `h:mm` is read as a time rather than a date-time.
- Number and currency formats whose negatives are parenthesized pad positive values with `_)`, as the desktop spreadsheet writes them, so positives line up with negatives.
- The Row Height and Column Width entries of the header context menu now open their dialogs.
- Page Layout fills the last printed page with the blank rows and columns after the data, preview pages keep their whole sheet of paper, and Mac pages break on the sheet's own column widths.
- Theme fonts resolve through the font charset's script face, so Japanese, Korean, Chinese and Thai workbooks no longer all take the Japanese face; the theme is read once per workbook, which removes a repaint slowdown on theme-linked fonts.
- Loaded currency format codes are kept as written, accounting formats and named styles follow the workbook locale, and Increase and Decrease Decimal step accounting formats correctly.
- A menu that focuses its first item on open no longer shows that item's screen tip.
- The active cell stays at the origin when a selection is extended.
- Switching sheets keeps each sheet's selection, scroll position and freeze origin, and sparklines, shapes, watches and marks follow sheet moves, removals and row or column edits.
- A workbook swap resets sparklines, slicers and other session objects, and re-hydrating validation replaces a sheet's rules instead of adding to stale ones.
- A style-list change no longer wipes the links and validations of a sheet that was never hydrated.
- A first conditioned section of a number format takes the values no condition matches, and red negatives paint as `FF0000`.

## 0.10.0 — 2026-10-20

### Added

- Charts module, exported as `@libraz/formulon-cell/charts`. `layoutChart` lays out column, bar, line, area, pie, doughnut and scatter charts independently of the renderer. The module also provides chart and series types, scales with logarithmic axes, number formatting, data-label options, scatter line fitting and style resolution.
- Session charts render through the charts module and have a settings panel. It covers chart type and grouping, series direction, empty-cell handling, axes (including log scale and label position), legend, data labels, and series and point formatting. Chart edits respect sheet protection and the interaction policy, and support undo/redo.
- Charts in loaded workbooks are read and edited through the engine's chart API, and they save back to XLSX. Charts the module cannot draw show a placeholder.
- Chart series can be added and removed from the settings panel or with `addSessionChartSeries` / `removeSessionChartSeries`. Both support undo/redo, and the last series cannot be removed. The series name must be a cell reference.
- Pivot value-field settings list every show-values-as kind, including the new % Of, % Running Total In, Rank Smallest to Largest and Rank Largest to Smallest. The base field and base item selects appear only for the kinds that use them. `PivotShowValuesAs` gains `PercentOf`, `PercentOfRunningTotal`, `RankAscending` and `RankDescending`.
- Pictures can be reordered in the engine (bring forward / send backward).

### Changed

- Update `@libraz/formulon` to 0.16.0. The engine adds a chart API, stores formula text the way the spreadsheet stores entered text (`1.50` reads back as `1.5`), and resolves built-in number format ids to the active profile's locale.
- `WorkbookHandle.removeImage` is renamed to `removeDrawing` and now acts on charts as well as pictures. It is joined by `setDrawingAnchor`, `setDrawingZOrder`, `snapshotDrawing` and `restoreDrawing`. `EngineCapabilities` gains `drawings` and `charts`.
- `SessionChartKind` is a deprecated alias of `ChartKind`.

### Removed

- The root exports `SessionChartSeriesPoint`, `sessionChartSeries`, `applyChartsSnapshot`, `captureChartsSnapshot` and `recordChartsChange`. Chart data comes from the charts module, and chart history goes through the operation history.

## 0.9.1 — 2026-10-14

### Changed

- Update `@libraz/formulon` to 0.15.2, including Windows Excel arithmetic rounding and collation, XLSB differential formats, and pivot tables that open in Excel.
- `WorkbookHandle.setPivotFieldSort` takes a `PivotSortOrder` (`Descending`, `Ascending`, `Manual`) in place of the `ascending` flag. `PivotSortOrder` is exported from the package root.
- Defined names read back without a leading `=`, matching names loaded from a file. `upsertDefinedName` and `createDefinedNamesFromSelection` return entries in that stored form. The Name Manager and the Name Box list still show references with a leading `=`.
- Icon-set rules with fewer than N-1 thresholds for an N-icon set are no longer written to the workbook; they still render locally. An empty threshold list writes the default thresholds.
- Conditional-format font differences that do not set a size no longer write one, so the rule leaves the cell's font size unchanged.
- `mountToolbar` now defaults to the standard ribbon tab set (`EXCEL365_STANDARD_RIBBON_TABS`, or the Mac set on macOS) when `ribbonTabs` is omitted. Pass `RIBBON_TABS` or `[...EXCEL365_STANDARD_RIBBON_TABS, ...OPTIONAL_RIBBON_TABS]` explicitly to keep the Draw, Automate and Acrobat tabs.

### Removed

- `CellRegistry.registerEditor`, `resolveEditor` and the `CellEditorEntry` / `CellEditorHandle` types. Registered editors were never mounted.
- The `ui.lockTheme` option, which had no effect.
- The `@libraz/formulon-cell/extensions/*` subpath export. Import extension factories from `@libraz/formulon-cell/extensions`.

### Fixed

- React and Vue `SpreadsheetToolbar` fall back to the core Spelling, Accessibility and Translate reports and the core script and add-in actions when the matching callback prop is omitted. A provided `onRunScript` / `onAddIn` handles only its own menu item.
- Autocomplete and the argument helper show a custom function's `meta.args` signature.
- The stylesheet header no longer claims that `mount()` injects styles at runtime.
- The File tab only switches the active tab and fires `onTabChange('file')`; hosts render their own backstage from that callback. The docs for `createBackstageView`, `setBackstageOpen` and `onTabChange` now say so.
- Back and Escape now close the backstage opened through `setBackstageOpen(true)` and restore the previously active tab. Other backstage actions remain host-handled.

## 0.9.0 — 2026-10-12

### Added

- Localized ribbon screen tips on hover and keyboard focus, with platform shortcuts, viewport clamping and Escape dismissal.
- Seven built-in locales (English, Japanese, German, French, Chinese, Korean and Thai), synchronized calculation profiles, and `instance.setLocale()` for runtime switching.
- Explicit locale and comma/semicolon delimiter options for CSV import/export.
- An opt-in language selector controlled by `features.localeSwitcher`, including live visibility changes.
- Locale-aware scalar input, numeric editing and clipboard text. German and French function aliases and boolean tokens follow the active profile.
- Native formula conversion for localized input and display, including decimal, argument and array separators, boolean and error tokens. Stored formulas retain canonical syntax.
- Typed AutoFilter hydration and native filter evaluation, with the existing evaluator retained for color criteria.
- Native validation of proposed values for supported rules and paged enumeration for Circle Invalid Data. Custom formulas retain the local input validator because native evaluation reads saved workbook values.
- Threaded comments with replies, editing, resolution, navigation and undo/redo. Authors and threads persist in XLSX; legacy notes remain separate.
- Native image insertion, deletion and geometry edits with undo/redo, original image bytes and XLSX save/load. Loaded images are read-only to preserve drawing metadata; native picture reordering remains unavailable.
- Workbook theme color and font presets in Page Layout, including the Mac ribbon. Theme edits support undo/redo independently of the app's paper/ink/contrast theme.
- Native detailed pagination for print, including page dimensions, repeated titles and placement. Interactive page views use native geometry for layouts representable by the grid; multiple or overlapping print areas retain the local preview paginator.
- AutoFit row height and column width across disjoint multi-range selections. Each range keeps its own cross-axis span, rows or columns selected more than once take the largest fit, and one undo restores all of them.

### Changed

- Update `@libraz/formulon` to 0.15.1, including measured Mac locale collation, locale tags in number formats and native row and column style records, and migrate named-style writes to its record API.
- Require Node.js 22 or later for all three packages.
- Narrow ribbon groups in stages when space runs short: labels wrap, then large buttons become stacked rows, then icon-only rows. Command order stays the same.
- Give function-library, calculation, view, help, arrange and selection-pane commands dedicated icons on the default and Mac ribbons.
- Use native range enumeration for populated-cell searches and native formula reads for A1/R1C1 display.

### Fixed

- Keep ribbon commands reachable on narrow screens, prevent translated labels from collapsing icons, and use the measured German and French font-control glyphs.
- Convert font sizes between native points and public CSS pixels, and synchronize point-based ribbon controls with cell painting, editing, dialogs and autofit.
- Preserve open dialog, find, comment and filter drafts when a locale switch is rejected.
- Parse localized conditional-format thresholds and canonicalize custom conditional-format and validation formulas when committed.
- Evaluate conditional-format formulas through the workbook profile and invalidate their display cache after locale changes.
- Show Watch Window values and formulas in the current profile and accept a live `getWorkbookName` callback in core, React and Vue.
- Use the current locale for number-format shortcuts and F4 repeat after a language switch, and keep workbook shortcuts out of native select controls.
- Associate language-switch failures with the selector for assistive technology, refresh repeated failure notices, and allow long notices to wrap.
- Preserve the active calculation profile for standalone formula evaluation while keeping workbook cells and names isolated.
- Localize scientific notation, Show Formulas and HTML/TSV clipboard output using the active language profile.
- Roll back newly registered named styles when a later catalog write fails, and retain built-in style ids 48–53.
- Convert engine column widths in characters and row heights in points to CSS pixels. Read sheet defaults and clear removed row-height overrides back to auto.
- Preserve XF apply flags, quote prefixes and protection metadata across format edits.
- Resolve theme, indexed and automatic colours for cell-format projection while retaining the original selectors for save/load.
- Render inherited row and column styles without writing them back as direct cell formatting, and use native display formatting where applicable.
- Preserve absolute and mixed references when editing formulas displayed in R1C1 notation.
- Restore native style records, whole-sheet font and row/column formats when undoing or redoing cell, row and column insertion and deletion, including inserted copied cells.
- Widen a styled row or column span when a row or column is inserted inside it, without saving the new gap as an explicit default style.
- Stop Goal Seek from reporting a stale workbook when the saved file differs only in archive timestamps.
- Wrap cell text at locale-aware word boundaries, so text without spaces such as Japanese or Chinese wraps instead of overflowing, and break oversized words without splitting grapheme clusters. Wrapped lines, padding and indent stay consistent across zoom levels, and AutoFit row height counts the same lines the grid draws.
- Show the function name in the active language in the cell editor and formula-bar argument helpers.
- Show a hyperlink's screen tip on hover when the cell has no comment.
- Use the full font name, including its theme font role, as the tooltip and accessible name of font dropdown options.
- Stop dialogs and the filter dropdown from moving focus to their initial field after the user has already started typing in another field, which sent the typed text to the wrong input.

## 0.8.0 — 2026-10-04

### Added

- Opt-in Mac platform profile. `ui.platform` accepts `'default'` (the default), `'mac'`, or `'auto'` to detect it from the browser; `resolveSpreadsheetPlatform` exposes the same resolution. The Mac profile mounts its own ribbon tab set, Mac keyboard shortcuts, and a Draw tab with an ink layer. `RibbonProfile` and `BuildRibbonModelOptions` select the tab set for hosts that build the ribbon model themselves.
- A nonmodal formula argument palette for the Mac profile. It suspends an in-progress cell or formula-bar edit and restores it on Cancel, edits the function call under the caret of a compound formula without rewriting the text around it, and records insertions in Recent.
- `MountOptions.getFunctionArgumentHelp` supplies per-argument hints and reference links to the palette. The React and Vue components accept it as a prop and export `FunctionArgumentHelp` and `FunctionArgumentHelpProvider`.
- Goal Seek, Consolidate, Subtotal, Insert Sparkline, Insert Slicer, and Workbook Statistics dialogs. Subtotal's structural changes go through the interaction policy and are undoable.
- Function Arguments and the function picker read the live workbook catalog, group functions into family categories (`FunctionCategory`), and keep a Recent list. `FxDialogOpenOptions` opens the dialog on a category.
- Multi-range selections: modifier-drag adds ranges, navigation moves within them, Ctrl/Cmd+Enter fills every selected cell, and ribbon formatting and Clear apply to every area after authorizing each one.
- Named styles apply across the selected areas using their included format groups. Format Cells gains an underline style selector.
- `AutofitOptions` for `autofitColWidth` / `autofitRowHeight`, and `formatA1Cell`.

### Changed

- Dialog format changes undo and redo against the engine as well as the store, and restore both if replay fails.
- Ribbon state updates index buttons by command once per update instead of querying each command.

### Fixed

- Input on a merged cell is validated and written at the merge anchor, and protection is checked across every cell of the merge.
- The inline editor stays open with the typed text when a workbook write fails, and reports the failure.
- Editor, formula bar, Backspace, and ribbon Clear commit through the registered interaction controller, so the policy and validation rules apply to each of them. Selection fill validates every target before writing.
- Inverted selection ranges are normalized instead of rejected, and whole-row and whole-column checks agree across selection mutators.
- Ctrl+Enter in the formula bar fills the selection when no controller is registered.
- Composite undo and redo are re-authorized against the current policy.
- Double-click fill unmerges the destination, and text scripts applied to a range recalculate once.
- Autofit measures in the rendered cell font and reserves room for the table header button.
- Manual calculation mode is read through the engine's `calcMode()`.
- Function syntax renders from one formatter, autocomplete accepts dotted function names, and engine and built-in descriptions use the same catalog locale.
- The conditional-format formula splitter tracks nested parentheses, braces, and brackets.
- The context menu keeps the format intent and clears range unions.
- Host features resolve the workbook lazily after `setWorkbook`.
- The ribbon display menu stays above a peeking ribbon, and Custom Sort takes focus synchronously.

## 0.7.0 — 2026-10-01

### Added

- Restricted embedding. `MountOptions.policy` authorizes every user mutation (edit, clear, paste, fill, structure, sheet, export) through one command service shared by the editor, formula bar, clipboard, keyboard, pointer, context menu, and ribbon; undo and redo re-check the current policy. `fixedFormPolicy(ranges)` and `viewerPolicy()` cover the common cases, and `policy.restrict(context)` adds host-specific denials. Omitting `policy` keeps the previous behaviour.
- The `embedded` UI profile mounts only the grid, with features, ribbon, and print off until enabled. `viewport` keeps navigation, selection, and rendering inside a fixed range; `contextMenu` selects built-in items, transforms them, or hands the menu to the host.
- Runtime setters `setPolicy`, `setViewportOptions`, `setContextMenu`, `setOverlayOptions`, `setUi`, and `setToolbar`, plus `applyChanges` for trusted host updates and a `changeBatch` event for policy-aware batches.
- `OverlayOptions.root` places menus and dialogs inside a host modal or fullscreen element. Without it, overlays follow the nearest open dialog or fullscreen element that contains the sheet.
- The React and Vue components accept `ui`, `policy`, `viewport`, `contextMenu`, `overlays`, and `toolbar` props and apply changes without re-mounting. React reports batches through `onChangeBatch`; Vue emits `change-batch`.
- `WorkbookHandle.applyCellPatchAtomic` writes a batch of cell patches with one recalc and restores the touched cells if the engine fails.
- Whole-row and whole-column copy and cut can be inserted as bands (`insertCopiedBand`), keeping formulas, formats, merges, notes, and row/column sizes, including across sheets, as a single undo step. `HistoryTransaction` and `captureSnapshotFromCopyResult` are exported for hosts that drive the same path.
- Data bars gain min/max scale points, axis position and colour, negative fill, borders, and solid fill; icon sets gain a per-threshold comparison operator.

### Changed

- **Breaking:** `PivotDateGrouping.Week` is replaced by `Days`. Use `Days` with `intervalDays: 7` for weekly buckets.
- Update the engine dependency to `@libraz/formulon` 0.12.0 and adapt status-bearing accessor results. The default single-threaded WASM loads without COOP/COEP headers.
- Register pivot number formats as engine format IDs and align pivot data fields and filters with the engine API.
- Formula references follow structural edits: inserting or deleting rows, columns, and cell bands, sorting, filling, cut-and-paste, and band moves rewrite references (including cross-sheet, whole-row/column, and structured references) instead of leaving them pointing at the old cells. Edits that would push content past the sheet edge are rejected before anything is written.
- Fill uses a least-squares linear trend for numeric series and tiles mixed formula/value sources with shifted references.
- Merging validates the range, carries visual formatting and perimeter borders, and refuses ranges that overlap a table.
- Repeated and transposed pastes fill the selected destination range, and oversized pastes are refused.
- Split conditional-format formula types, parsing, and evaluation from rule rendering.

### Fixed

- Paste falls back to the internal clipboard payload when the system clipboard cannot be read, and ignores a payload from an older copy.
- Cell format changes made through a bound store are mirrored to the engine, and loading a workbook no longer writes back what it just read.
- The format dialog previews the active cell's actual value with the real number format.
- Split buttons open their menu from the chevron, and disabled ribbon buttons ignore clicks.
- AutoSum treats the non-anchor cells of a merge as occupied.
- Sorting and context-menu sorts are undoable and carry comments and error values with their rows.
- Retry WASM initialization after a failed load.
- Render React children after asynchronous spreadsheet mount and support object or array selectors in `useSpreadsheet`.
- Reset Vue selection and locale state and release subscriptions when the spreadsheet instance is cleared.
- Preserve conditional-format icon floors, data-bar direction, and gradient settings across workbook load and save. Align bar geometry and gradients with the sheet and rule direction.
- Keep engine result status properties out of public array results and suppress late mount error callbacks after React unmounts.
- Preserve strict icon comparisons and scale signed data bars within each side of the zero axis.
- Preserve pivot decimal formats during hydration, update row and column field order during creation and editing, and name all supported aggregations consistently.

## 0.6.0 — 2026-08-23

### Added

- Worksheet print settings round-trip through xlsx. The Page Setup record was
  a session-only UI model because the engine offered getters and no setters;
  now every control that maps to an OOXML attribute is hydrated from a loaded
  workbook and written back on save — orientation, paper size, scale,
  fit-to-page, margins, print options, header/footer, print area, print titles,
  manual page breaks, and the attributes beside the engine's typed setter
  (black and white, draft quality, cell comments, cell errors, page order,
  first page number, print quality). A sheet whose paper is outside the sizes
  the UI names keeps its OOXML code in the new `PageSetup.paperSizeCode` and
  saves back on that paper rather than being silently re-papered as A4.

  `PageSetup.printableBounds` is the one field that stays session state, and
  for a reason rather than a gap: it records a physical printer's minimum
  margins, which OOXML has no concept of. `page-setup` joins the workbook
  compatibility summary so a host can say which of the two a workbook gets.

- Sheet tabs carry the three-state visibility a workbook can express, not just
  hidden-or-not. `LayoutSlice.veryHiddenSheets` records the subset a workbook
  marked very hidden, and the tab menu's Unhide list leaves those out — which
  is the whole point of the state, and what a spreadsheet's own Unhide dialog
  does. Hiding and unhiding no longer quietly demotes a very-hidden sheet to
  plain hidden on save. The tab menu gains an entry that states it, and
  `setSheetTabVisibility` is the command behind it; `setSheetHidden` stays the
  two-state form and now refuses to demote a very-hidden tab, matching the
  engine's own flag setter.

- A PivotTable filter can select the blank member of a field. The filter item
  list was built from labels alone, and the blank member has none, so it was
  dropped from the checklist entirely and a filter could never name it. Items
  now carry the cache index `<item x="N">` addresses them by, the blank member
  is listed under a `(blank)` placeholder, and the writeback states each item
  by index through `addPivotFieldItemAt`. A field whose members were inferred
  from the projected layout rather than read out of the cache has no index, and
  still goes by label.

- The iterative-calculation dialog opens on the settings the workbook actually
  carries. It had no way to read them back, so a file that arrived with
  iteration switched on still showed the dialog's own defaults, and clicking OK
  wrote those defaults over the file's.

- Phonetic guides are addressed span by span. `WorkbookHandle` gains
  `getCellPhoneticRuns` / `setCellPhoneticRuns`, and `commands/phonetic`
  exports `phoneticReading`, `phoneticReadingAt` and `setPhoneticReading` —
  the last being what a single-field editor should call, since it declines to
  overwrite a guide's spans with a reading the user did not change.

- `WorkbookHandle` gains `getIterative`, `setSheetVisibility`,
  `setWorkbookDefaultFont`, the print accessors (`getSheetPageSetup` /
  `setSheetPageSetup`, `getSheetPageMargins` /
  `setSheetPageMargins`, `getSheetPrintOptions` / `setSheetPrintOptions`,
  `getSheetHeaderFooter` / `setSheetHeaderFooter`, `getSheetPrintArea` /
  `setSheetPrintArea`, `getSheetPrintTitles` / `setSheetPrintTitles`,
  `getSheetPageBreaks` / `setSheetPageBreaks`, `getSheetPageSetupXml` /
  `setSheetPageSetupXml`, `getSheetPageSetupExtras` / `setSheetPageSetupExtras`)
  and the `printSettings` / `printSettingsXml` / `pageBreaks` /
  `sheetVisibility` / `iterativeSettings` / `pivotItemByCacheIndex` /
  `phoneticRuns` / `defaultFont` capability flags. `getSheetView` now reports
  `visibility` beside `tabHidden`, and `getPivotTables` reports
  `fieldItemIndexes` beside `fieldItems`.

  `setSheetPageSetupExtras` merges into the raw `<pageSetup>` fragment the
  engine keeps as its writer's source of truth, so an attribute neither side
  models — `copies`, or an `r:id` naming the sheet's printerSettings part —
  survives the write untouched. `mergePageSetupFragment` is exported for a host
  that needs to reach an attribute this package does not name.

### Changed

- The engine dependency moves to `@libraz/formulon` 0.11.1.

- `WorkbookHandle.withAutoFilterSyncMuted` is now `withEngineSyncMuted`: the
  bound store mirrors page setup as well as AutoFilter into the engine, and one
  scope suppresses both.

- A new workbook states its locale default font as font 0, through the new
  `WorkbookHandle.setWorkbookDefaultFont`, rather than appending it to the font
  table. The engine now seeds a fresh workbook's style table with the records a
  spreadsheet writes, so an appended font would have left index 0 — and with it
  every cell carrying no format at all — on the seeded Calibri. An engine that
  cannot restate its default falls back to naming the locale font on each
  formatted cell.

- `CellFormat.phonetic` carries the guide's runs (`readonly PhoneticRun[]`)
  rather than one string. A phonetic guide annotates spans of the cell text,
  and OOXML stores one `<rPh>` block per span, so the single-string model could
  only ever hold the readings run together — see the round-trip fix below. Read
  the editor's view of a guide with the exported `phoneticReading`.

### Fixed

- A partially annotated phonetic guide survives an edit. Every format sync
  rewrote the cell's guide as one reading for the whole cell, so touching any
  format on a cell whose furigana annotated its kanji separately collapsed the
  spans into a single whole-string annotation. Guides are now read and written
  span by span, and the phonetic editor — which offers one field, and so can
  only state a whole-cell reading — leaves the guide alone when the reading
  comes back unchanged. Each run is drawn centred over the span it annotates
  instead of all of them centred over the cell.

  A guide travels with the format it belongs to, so the writeback trims it to
  the spans that cover the target cell's own text — pasting formats onto a
  shorter cell would otherwise state runs reaching past the end of the string,
  which the engine takes verbatim and writes into the file.

- A font's `<scheme>` theme link survives a format edit. The link is what keeps
  a font tracking the workbook theme; records authored from UI state carried
  none, so bolding a cell rewrote its font as a literal name. The link now
  carries while the cell stays on the workbook's body font, and is dropped only
  when a family is named explicitly — which is the edit that genuinely picks a
  literal typeface.

- Data-validation writeback keeps rejecting blank cells only where the rule
  says so. The engine flipped `addValidation`'s `allowBlank` default from true
  to false; the writeback already spelled the field explicitly on every rule,
  so no stored rule changes meaning.

## 0.5.1 — 2026-08-20

### Added

- `WorkbookHandle.withBatchedRecalc(fn)` collapses a multi-cell write into a
  single recalc. Scopes nest, and the pass runs when the outermost one exits —
  including when the body throws, so a partially applied write is never left
  stale. Every bulk writer goes through it: paste, paste special, insert copied
  cells, fill, sort, remove duplicates, filter, text to columns, structure
  edits, find and replace, import, and undo / redo replay.
- `WorkbookHandle.recalcAuto()` is the edit-driven recalc, kept apart from
  `recalc()` so Calculate Now stays unconditional while the automatic passes
  can be suppressed.

### Changed

- Every cell write recalcs through the handle. `setNumber`, `setText`,
  `setBool`, `setError`, and `setBlank` schedule a pass, so dependents settle
  after an edit without the host calling `recalc()` itself.
- Manual calc mode is enforced here instead of being round-trip metadata the
  engine ignores: it suppresses the automatic pass after a write, and leaving
  Manual runs the recalc those edits were denied. `recalc()` stays
  unconditional in every mode.
- `RecalcEvent.dirty` carries the cells written since the previous pass — the
  edits the recalc was answering — rather than a set reported by the engine.
  Dependents recomputed by the pass are not listed, and the set is empty for a
  recalc no edit triggered.
- Ribbon icons are composed from a shared icon kit rather than written as
  literal path data: one canvas and optical size, a five-step stroke scale, a
  closed palette, and shared primitives for arrow heads, sheet frames, corner
  badges, and letterforms, with the artwork split into per-category glyph
  modules. Individual icons shift slightly as their colours and stroke widths
  move onto the shared scale. An icon segment gained optional `fillRule` and
  `transform`, so a host painting the exported ribbon icon paths through its
  own SVG serializer has to honour both — otherwise the icons carrying a
  letterform land at the wrong size and position.

### Fixed

- The cell-format dialog announced the format title while its heading read
  Data Validation. `role="dialog"` sits on the overlay, but the mode-specific
  accessible name was written to the panel inside it, so assistive technology
  never saw the name the dialog was opened under.
- The ribbon display-options menu ignored Escape when it had been opened by
  click. Opening the menu re-renders the ribbon, which drops focus back to the
  document, and Escape was only handled from the menu's own options.

### Removed

- `WorkbookHandle.setViewportHint()` and `clearViewportHint()`, along with the
  partial-recalc-on-write path they fed. `partialRecalc()` is still available
  but opt-in: dirty cells outside its rectangle keep their previous value until
  a later pass reaches them, which is not a trade a cell write should make on
  the host's behalf.

## 0.5.0 — 2026-08-19

### Added

- Page Layout and Page Break Preview are now rendered views rather than a mode
  stamped on the host. Page gutters and ruler bands fold into the grid geometry
  through `PagedLayout`, so cell rects, hit-testing, and the axis layouts shift
  without every painter learning about pages. The renderer paints the desk and
  paper, page frames, header and footer slots, rulers, break lines, the
  out-of-print wash, and a page-number watermark. Page boundaries come from the
  same band splitter the print path uses, so an on-screen break lands where the
  printed document splits. Break lines and the print-area frame are draggable,
  the Page Layout rulers set page margins, and header and footer slots are
  editable in place. Entering Page Break Preview zooms out to fit a page and
  restores the previous zoom on the way out. New `pageView` strings (`en` / `ja`)
  and page-view color tokens across the `paper`, `ink`, and `contrast` themes.
- Right-to-left sheets mirror the whole grid axis. `<sheetView rightToLeft>` is
  hydrated on load and writable through `setSheetRightToLeft`; arrow keys,
  `Alt+PageUp` / `Alt+PageDown`, horizontal wheel scrolling, and column-resize
  drags follow the visual direction, while Tab stays in index order. The header
  wedge, AutoFilter chevron, row-number strip, freeze divider, and the in-cell
  error / validation / comment / lock affordances anchor to the mirrored side,
  and overflow, centre-across, general alignment, and indent follow reading
  order. `colLeftEdge` is renamed `colLeadingEdge`, and geometry functions that
  emit or consume a screen x now take the `ViewLayout` / `ViewState` pair
  projected by `layoutForView`.
- Spreadsheet keyboard and interaction parity: End mode with status-bar state
  and current-region `Ctrl+A` expansion, Backspace clearing only the active
  cell, IME-composition-guarded shortcuts, `Alt+Down` opening a validation
  dropdown, repeat-last-action (`F4`) for format commands, an Insert / Delete
  Cells direction dialog, an Open Hyperlink context-menu entry with scheme
  validation, and direct shortcuts for number formats, insert/delete cells,
  hide/unhide rows and columns, filter, table, flash fill, and new sheet. Host
  shortcuts are derived from the ribbon's own ARIA shortcut declarations.
- The copy marquee has a full lifecycle. A `copyMode` (`'copy' | 'cut'`) field
  records which command raised it, so a copy marquee stands across repeat pastes
  while a cut marquee is consumed by its first paste. Escape and entering edit
  mode cancel copy mode, Enter is a one-shot paste that ends it, and row/column
  inserts and deletes shift or drop the marquee so it keeps outlining the copied
  band. Row and column header menus gain Insert Copied Cells, which opens as
  many whole rows or columns as the copied band is deep or wide and pastes into
  them.
- OOXML cell-format fidelity: the full fill-pattern repertoire with a pattern
  gallery in the Format Cells dialog, underline variants (single / double /
  accounting) with double-underline painting, the full border-style repertoire
  with SVG line samples, extended horizontal and vertical alignment, negative-
  number sections and locale-tagged currency tokens in generated format codes,
  a Fraction number category replacing Date & Time, superscript / subscript,
  justify-last-line for distributed alignment, and cell phonetic guides painted
  above the base text. The dialog also has a `dxf` mode so conditional
  formatting can edit a custom format, plus 2/3-color-scale style selection.
- Named cell styles are written as real OOXML styles: every referenced style
  becomes a `cellStyleXfs` + `cellStyle` pair carrying its `builtinId`, a
  style's own formatting stays on its style-xf row, and each styled cell points
  at it through `xfId` — so editing a style reaches every cell using it instead
  of collapsing into direct formatting. Format as Table persists a real
  `ListObject`, and AutoFilter definitions survive a save and are cleared on
  removal. Named cell styles, loaded tables, Format as Table, phonetic guides,
  and AutoFilter are reported as writable in the compatibility summary.
- `sheetView` display flags (`showGridLines`, `showHeaders`, `showZeros`,
  `rightToLeft`) are hydrated on load and written back, with `showZeros`
  plumbed into the grid paint context so zero values can be blanked.
- `DEFAULT_OFF_FEATURE_IDS` and `isFeatureDefaultOff(id)` are exported, so a
  host rendering a feature-toggle UI reads a flag the same way `resolveFlags`
  resolves it instead of hard-coding the default-off list.
- `openHostMenuFirstDropdown` and `RIBBON_HOST_MENU_FIRST_COMMANDS` are
  exported for split buttons whose menu is the entry point when the host owns
  the actions behind it (`script`, `addIn`). Pass the helper straight through
  as `mountToolbar`'s `interceptCommand`: it opens the dropdown for those
  commands and returns `false` for everything else, so the default dispatch
  still runs. Both framework adapters now use it instead of carrying their own
  copy.
- `formatSheetAbsoluteRange` is exported for rendering a range the way the
  desktop dialogs present one — sheet-qualified and absolute.

### Changed

- The flat View toolbar (`viewToolbar`) now ships default-off, alongside
  `watchWindow` and `slicer`, and no longer appears in `allBuiltIns()`. The
  ribbon's View tab already carries every control it offered — Zero Values and
  the right-to-left toggle were added there to complete it — and a second
  always-visible strip for the same commands has no desktop counterpart. Hosts
  that want the strip can still switch the flag on or compose the
  `viewToolbar()` factory explicitly.
- The engine dependency moves to `@libraz/formulon` 0.10.0 and its style-record
  model. `getCellXf`, `getFontRecord`, `getFillRecord`, and `getBorderRecord`
  return whole records, so indent, text rotation, shrink-to-fit, reading order,
  `xfId`, and colour provenance survive a round trip. The adapter-local
  `TableInput` and `CellXf` shims are gone now that the engine ships them.
- The Format Cells dialog moves the font and border color palettes into
  flyouts opened from a chevron beside each color input, placed as fixed panels
  clamped to the viewport and closed on tab switch, outside mousedown, dialog
  close, or a first Escape that no longer closes the dialog itself.
- The ribbon icon artwork is redrawn with heavier strokes and larger glyph
  counters so a glyph stays legible at ribbon size. The set of icon keys is
  unchanged, so no control changes which icon it resolves to.
- The READMEs lead with what the library is and when to reach for it, state the
  current compatibility scope (which workbook workflows are ready and which UI
  areas are not yet on par), add a Non-goals section, and normalize the badge
  sets across the root and package READMEs.
- The accessibility mirror is a valid ARIA grid. Cells were being emitted
  straight into the live region, which made every `gridcell` parentless and
  turned each selection change into an announcement of the whole mirror. The
  mirror is now `grid` → `rowgroup` → `row` → `gridcell`, and the polite
  announcer is a separate node outside the grid. Mirrored cell ids change from
  `<id>-a11y-viewport-cell-<r>-<c>` to `<id>-a11y-cell-<r>-<c>`, rows are
  addressable as `<id>-a11y-row-<r>`, `aria-owns` is gone from the grid, and
  `ExtensionContext.a11y` now points at the live region rather than the mirror
  container.
- The Create Table and Create PivotTable range fields show sheet-qualified
  absolute references (`Sheet1!$A$1:$B$3`), matching how the desktop dialogs
  present them. Create PivotTable also defaults to New Worksheet instead of
  Existing Worksheet; the destination picker stays disabled until Existing
  Worksheet is selected.
- Ribbon chrome meets WCAG 2.2 AA: group labels carry enough contrast at 10px,
  the ribbon display toggle and the stacked group buttons are at least 24x24,
  the Home tab's dense groups fit the panel without horizontal overflow, and
  the table-style gallery is a capped scrollable panel instead of growing past
  the viewport.
- `@libraz/formulon-cell-vue` re-exports the `Toolbar` alias instead of
  importing its own SFC to alias it. The self-import was a module cycle that
  read the default binding during evaluation, which threw before the component
  existed.
- The toolchain is pinned through `mise.toml` (Node 22, Yarn 4.18) instead of a
  `volta` block.

### Fixed

- A superseded instance can no longer tear down the live overlay portal. The
  portal is stamped with the claiming host's instance id, and a disposing
  instance skips removal when the portal no longer belongs to it — so a remount
  of the same host cannot detach the container the live instance renders its
  menus, dialogs, and dropdowns into.
- The inline editor stays welded to its cell. It repositions and resizes from a
  store subscription, so viewport, layout, and format changes during an edit
  follow the cell; a cell scrolled under the frozen band or the headers parks
  the editor outside the grid clip rect, keeping DOM focus, caret, and IME
  composition alive. The editor also takes the cell's own fill and text color
  and drops its radius, ring, and shadow transition so an edit reads as in
  place.
- Ribbon commands take focus when clicked. WebKit follows the macOS convention
  of not focusing a `<button>` on click, so ribbon keyboard navigation and any
  dialog that restores focus to the command that opened it both lost their
  anchor there. Whatever the command focuses next — a menu item, a dialog
  field, the sheet — still wins.

## 0.4.0 — 2026-07-05

### Added

- `Spreadsheet.mount(host, { toolbar: true })` builds the ribbon toolbar inside
  the host in a single call — no separate `mountToolbar` wiring — and exposes it
  as `instance.toolbar` (`null` when not requested). The ribbon shell is
  inserted at the top of `.fc-host` through a `display: contents` host, so it
  becomes the first item in the host's flex column with the grid filling the
  rest, and it shares the host's `data-fc-theme`. `instance.dispose()` tears the
  toolbar down with everything else.
- `mount`'s `toolbar` option now also accepts a `MountToolbarOptions` object, not
  just `true`. Pass one to add backstage content (`createBackstageView`), custom
  hooks, submenu factories, a ribbon-tab profile, or lifecycle callbacks while
  keeping the single-call mount — the fields you set are merged over (and
  override) the built-in defaults (locale-derived language, dynamic dropdowns),
  and the toolbar is still wired against the freshly mounted instance for you.
  Embeds that need a fully separate toolbar host can still call
  `Spreadsheet.mountToolbar` directly.

### Changed

- All floating UI (context menus, dialogs, tooltips, dropdowns, popovers) now
  mounts into a single per-instance overlay portal appended to `<body>` and
  tagged with the host's `data-fc-theme`, instead of being teleported directly
  onto `<body>` with theme tokens hand-copied onto each overlay. Overlays now
  inherit paper / ink / contrast tokens through normal CSS cascade, so a new
  theme token reaches every overlay automatically — no per-overlay forwarding
  list to keep in sync. Removed the `inheritHostTokens` helper and its
  hard-coded token allow-list. This also fixes the dark-theme context-menu
  glyph regression structurally: `--fc-menu-icon-filter` now flows to the menu
  like any other token.
- Single CSS entry: `@libraz/formulon-cell/styles.css` now includes the ribbon
  toolbar styles, so it is the only stylesheet an embedder needs (grid +
  toolbar + all three palettes). The individual `styles/paper.css`,
  `styles/ink.css`, `styles/contrast.css`, and `styles/toolbar.css` exports
  remain for granular setups.
- The ribbon toolbar's CSS class prefixes are unified from `demo__*` / `app__*`
  to a single `fc-tb__*` (e.g. `demo__ribbon-shell` / `app__menu-item` →
  `fc-tb__ribbon-shell` / `fc-tb__menu-item`), matching the grid's `fc-*` /
  `fc-host__*` convention. Hosts that styled or queried ribbon markup by class
  should update the prefix or, preferably, target the stable `data-ribbon-*`
  attributes instead. The published toolbar stylesheet also no longer ships the
  reference demo app's own page-shell styling (brand bar, options panel, preset
  picker, feature toggles, event log); that CSS moved to the demo apps, so the
  bundle now contains only genuine toolbar chrome.
- The ribbon toolbar's overridable theme tokens are renamed from `--demo-*` to
  `--fc-tb-*` (e.g. `--demo-ribbon-bg` → `--fc-tb-ribbon-bg`), so the public
  override surface no longer ships under a `demo` name and cannot collide with
  the grid's `--fc-*` tokens. Embedders that overrode `--demo-*` must switch to
  the `--fc-tb-*` names. Internal ribbon class names are unchanged; hosts should
  target the `data-ribbon-*` attributes rather than class names.
- One brand accent across grid and toolbar. When the ribbon is mounted inside
  `.fc-host` (single-call `mount({ toolbar })`, or any `SpreadsheetToolbar` whose
  host descends from the grid host), `--fc-tb-accent` / `--fc-tb-accent-strong`
  now fall back to the grid's `--fc-accent` / `--fc-accent-strong`, and
  `--fc-tb-accent-soft` derives from the resolved accent. A single
  `.fc-host { --fc-accent: … }` override now themes both surfaces — no more
  setting the grid and toolbar accents separately. Standalone toolbars (host not
  under `.fc-host`) keep the `--fc-tb-*` literals, which now match the grid's
  per-theme accent so both mount modes look identical (the ink ribbon accent
  moves from its former independent value to the shared theme accent).
- One theme vocabulary across grid and toolbar. The ribbon toolbar now reads
  the same `paper` / `ink` / `contrast` values off the shared `data-fc-theme`
  attribute, instead of a separate `light` / `dark` / `contrast` vocabulary on
  its own `data-theme` attribute. Put `data-fc-theme` on a common ancestor of
  the grid and toolbar — or just drive `instance.setTheme(name)` — and both
  surfaces theme together through CSS cascade. `MountToolbarOptions.theme`,
  `ToolbarInstance.getTheme()` / `setTheme()`, and the `onThemeChange` callback
  now speak `ThemeName` (`paper` / `ink` / `contrast`).

### Fixed

- Picking a palette from the ribbon's Page Layout → Themes gallery now actually
  re-themes the grid. The tiles emit the grid's `ThemeName` directly, so a
  selection reaches `setTheme()` instead of stamping an unmatched
  `data-fc-theme="dark"` that left the grid unstyled.
- The distributed toolbar stylesheet no longer ships demo-page globals
  (`* { box-sizing }`, `html, body, #root` sizing, and a `body { background }`
  rule). Embedding the toolbar previously restyled the host page's `<body>`;
  those rules now live in the demo apps where they belong.
- Context-menu item padding is still re-asserted unlayered, so an aggressive
  host `button { padding: 0 }` reset (as shipped by VitePress, Tailwind
  preflight, or normalize.css) cannot collapse it and clip the keyboard-shortcut
  hints against the menu's right edge.

## 0.3.1 — 2026-07-04

### Added

- Upgraded to the formulon 0.9.5 calc engine.
- Array-aware F9 formula preview: an array- or spill-returning selection now
  renders as a spreadsheet array constant (`{a,b;c,d}`) instead of collapsing
  to its top-left value, backed by the engine's ad-hoc `evaluateFormulaArray`.
  Exposed as `WorkbookHandle.evaluateFormulaArray` behind the new
  `arrayFormulaEvaluation` capability, with a scalar fallback when the engine
  does not provide it.
- Host-injectable function metadata: `WorkbookHandle.setFunctionMetadataProvider`
  merges localized signature / description / alias overrides over the engine's
  structural function catalog, resolved by locale-override → entry-default →
  engine-value precedence. Ships the pure `mergeFunctionMetadata` helper and
  re-exports the `EvalArrayResult` and `FunctionMetadata*` types.

## 0.3.0 — 2026-07-04

### Added

- Ribbon toolbar, dialogs, and menu chrome are now built once in
  `@libraz/formulon-cell` and shared by every host. `Spreadsheet.mountToolbar`
  gained the full ribbon activation model, dynamic-dropdown dispatcher, and
  dialog set (Sort, Text to Columns, Remove Duplicates, Advanced Filter,
  Conditional Formatting, PivotTable, sheet/view, and protection dialogs).
- Full desktop-spreadsheet-style chrome: backstage/file menu, printer profile
  picker, command search, key tips, and drawing/illustration tools (shapes
  with corner-radius editing, duplicate, and line/opacity controls).
- PivotTable creation dialog with per-field value settings (summarize-by,
  number format, show-values-as) and pivot cache refresh.
- Conditional formatting gains standard-deviation-based rules and
  formula-driven ranges, backed by a statistical- and lookup-aware formula
  evaluator, with rule edits now written back to the workbook.
- Hyperlink display text and full-fidelity cell snapshots (formatting,
  comments, hyperlinks) now survive clipboard copy/paste and xlsx
  export/round-trip.
- Named ranges can be scoped to the active sheet instead of always being
  workbook-global.
- Comments are hydrated via engine-wide enumeration where the underlying
  engine supports it, instead of per-cell lookups only.
- Print/export: pagination tiling, repeating title columns, "fit to N pages"
  scaling, and PDF export are exposed as first-class commands.
- Data tools: color-based sort/filter and improved filter/slicer semantics.
- Format-as-Table now routes through a dedicated Create Table dialog from
  the Home tab.
- Formula preview (F9) is evaluated through the real engine instead of a
  static stub, and gains keyboard-navigable results.
- Spreadsheet-style border drawing UI, paste of previously copied cells, and
  a number-format dropdown were added to the toolbar.
- The canvas grid now exposes ARIA grid semantics, and dialogs, popovers,
  and menus gained keyboard navigation and focus handling.
- New `ja`/`en` strings for pivot layout, named-range scope, and
  fill-preview UI.
- Core now publishes building blocks for hosts that extend or audit the
  ribbon: `ribbonActivationEntries`, `ribbonSurfaceCommandIds`,
  `DYNAMIC_RIBBON_DROPDOWN_HANDLER_ATTRS`, `attachRangePickerButton`,
  `appendConditionalApplyFormatControls`, `conditionalStyleOptions`,
  `showReport`, `reportDialogLabels`, `projectDisabledReason`, and
  `projectDisabledState`.
- `SpreadsheetToolbar` (React/Vue) gained `onError` and `onToolbarReady`
  props to surface toolbar mount failures and access the mounted toolbar
  instance, plus expanded ribbon type re-exports.

### Changed

- **React and Vue `SpreadsheetToolbar` components were rewritten from
  framework-native ribbon implementations into thin adapters over
  `Spreadsheet.mountToolbar`.** The documented prop surface (`instance`,
  `activeTab`, `onTabChange`, `locale`, the review/drawing/script hook
  callbacks) is unchanged and additive-only, but the internal DOM
  structure, CSS class names, and any previously-importable sub-components
  are not preserved. Hosts that styled or queried internal ribbon markup
  directly should switch to the `data-ribbon-*` attributes exposed by core.
- Floating UI (dialogs, dropdowns, popovers) now uses a consistent z-index
  tier so it reliably layers above host-provided modals.
- Grid header, ribbon, and dialog styling were realigned to a consistent
  desktop-spreadsheet baseline.

### Fixed

- Toolbar instances and dialogs no longer leak listeners/DOM on dispose.
- Dialogs are portaled to `document.body` so they no longer clip inside
  scrollable/overflow-hidden hosts; clipboard shortcuts route correctly and
  the cell editor keeps focus more reliably during interaction.
- Range-scanning commands (formula preview, reference rewriting, and
  similar bulk operations) now guard against unbounded selections to avoid
  slowdowns on very large ranges.
- The format submenu is registered in the dynamic-dropdown dispatch keys so
  its ribbon dropdown opens correctly.
- Self-package imports resolve to relative paths, producing clean library
  builds without unresolved import warnings.

## 0.2.0 — 2026-05-11

### Added

- Viewport zoom is now applied uniformly to geometry and hit-testing.
  `colWidth`, `rowHeight`, `frozenColsWidth`, `frozenRowsHeight`,
  `colX`, `rowY`, `cellRect`, `hitTest`, `buildColLayout`, and
  `buildRowLayout` accept an optional `ViewportSlice` argument and
  multiply visible dimensions by `viewport.zoom`. Default zoom is `1`,
  so existing callers continue to work unchanged.
- React and Vue companion packages now publish a `SpreadsheetToolbar`
  ribbon component sharing the same tab model and command surface.

### Fixed

- General-format numbers that overflow their column shrink to fit
  before falling back to `####` (released in 0.1.1, documented here).

## 0.1.1 — 2026-05-11

### Changed

- Reinstated `publishConfig.provenance: true` after configuring npm
  trusted-publisher (OIDC) bindings for the three packages.

### Fixed

- Render: shrink overflowing General-format numbers before falling
  back to `####`.

## 0.1.0 — 2026-05-11

Initial public release.

### Added

- `Spreadsheet.mount()` with extension-based composition. Built-in
  extensions: formula bar, status bar, context menu, find/replace, format
  dialog, format painter, conditional formatting, named ranges, hyperlink
  dialog, paste-special, validation, autocomplete, hover comments,
  clipboard, wheel scroll, keymap.
- `presets.minimal() / .standard() / .full()` for one-line setups.
- Runtime i18n via `instance.i18n.setLocale / extend / register`. `ja` and
  `en` ship in the box; new locales can be registered at runtime.
- `paper` / `ink` themes wired through `data-fc-theme` attribute and CSS
  custom properties — paint canvas reads the same tokens.
- WASM loaded via the portable `new URL(asset, import.meta.url)` pattern,
  so the package works under any modern bundler. Falls back to an
  in-memory stub when `crossOriginIsolated` is unavailable.

[0.13.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.13.0
[0.12.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.12.0
[0.11.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.11.0
[0.10.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.10.0
[0.9.1]: https://github.com/libraz/formulon-cell/releases/tag/v0.9.1
[0.9.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.9.0
[0.8.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.8.0
[0.7.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.7.0
[0.6.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.6.0
[0.5.1]: https://github.com/libraz/formulon-cell/releases/tag/v0.5.1
[0.5.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.5.0
[0.4.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.4.0
[0.3.1]: https://github.com/libraz/formulon-cell/releases/tag/v0.3.1
[0.3.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.3.0
[0.2.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.2.0
[0.1.1]: https://github.com/libraz/formulon-cell/releases/tag/v0.1.1
[0.1.0]: https://github.com/libraz/formulon-cell/releases/tag/v0.1.0
