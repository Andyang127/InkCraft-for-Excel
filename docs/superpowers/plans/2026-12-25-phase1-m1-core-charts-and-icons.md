# Phase 1 (M1 Core Loop: Full M1 Charts, Style Rollback, EMF/300 DPI Export, Settings & Brand Icons) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Deliver the complete **M1 Core Loop (`v0.1.0-m1`)** across Excel (2016–365) and WPS Spreadsheet: all 9 M1 charts (Pareto, SPC I/MR, Histogram, Boxplot, Gantt, Dumbbell, Tornado, Quadrant, Lollipop), publication compliance tools (denoise, theme switch, lossless K/M unit scale, LRU style rollback), lossless EMF + 300 DPI PNG export, persistent settings & rolling logs, and Nano Banana brand `.ico` + Ribbon PNG icon assets wired into both Excel `getImage`, WPS `ribbon.xml`, and Inno Setup.

**Architecture:** All mathematical chart layouts, validation rules, and LRU snapshot stores live isomorphically in `InkCraft.Core` (C#/.NET 4.8) and `src/InkCraft.Wps/src/` (TypeScript), pinned to shared JSON fixtures under `shared/test-cases/` (`< 1e-9` parity tolerance). Host-side binders (`ExcelM1ChartBinder` / `wpsM1ChartBinder`) plug directly into Phase 0C's transactional refresh engine, role-aware restyler, and collision-free layout engine; Excel export reads `CF_ENHMETAFILE` from `CopyPicture` via Win32 + GDI+ without ever resizing `ChartObject`; brand icons are generated via Nano Banana into `shared/assets/` and embedded into both `.xll`, WPS `dist/assets/`, and Inno Setup.

**Tech Stack:** C# / .NET Framework 4.8 (Excel-DNA 1.8.0, WPF, GDI+ `System.Drawing`, Win32 Clipboard/EMF P/Invoke, MSTest), TypeScript / ES2020 (WPS JSAPI, esbuild, Vitest), Nano Banana (`image-generator`), Inno Setup 6.7.3 Unicode.

**Spec:** [docs/InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (§1.3, §2, §4.1–4.3, §5.2–5.4, §6.1–6.5, §7.4–7.5, §8.1, §9.2, §10 PoC-4)

## Global Constraints

- **Offline & Zero-Admin Redline:** Zero outbound network requests; never modify `Program Files`, WPS `oem.ini`, or require UAC (`PrivilegesRequired=lowest`); never force-kill `EXCEL.EXE`, `et.exe`, `wps.exe`, or `wpsoffice.exe`; always preserve existing `OPEN`/`OPEN1..N` entries (including `/A "FormulaUDF.UDF"`).
- **Dual-Host Parity & Formula Floor:** C# (`InkCraft.Core`) and TS (`InkCraft.Wps`) must pass identical `shared/test-cases/*.json` fixtures within `1e-9`; all live formulas must be Excel 2016 + WPS safe (no `XLOOKUP`, `FILTER`, `UNIQUE`, dynamic array `#`, or CSE `FREQUENCY`).
- **Ribbon Copy & Visibility:** Tab label `墨语`; 4-character plain-text group names (no Unicode Emoji in group headers); `activeMilestone: "M1"` in `shared/rules/ribbon-config.json` hides all unimplemented M2/M3 buttons (zero gray placeholder buttons).
- **Series-Role & Export Redlines:** Denoise, theme switch, unit scale, and style rollback must obey `seriesRoles` (never paint `transparentSpacer` or alter `thresholdBand`/`referenceLine`/`outlier`/`labelHelper`); Excel export MUST use `CopyPicture` + `CF_ENHMETAFILE` + GDI+ and MUST NEVER resize `ChartObject.Width/Height`; WPS export MUST honestly display host DPI limits.
- **Installer Encoding:** `installer/InkCraft.iss` MUST stay UTF-8 with BOM (`EF BB BF`) and `tests/fixtures/InkCraft_Benchmark.xlsx` MUST strip `<x15ac:absPath .../>`.

## Review Focus

1. **SPC Blank-Cell Pairing & Zero-Variance Degeneration:** When an SPC series contains blank rows in the middle, moving ranges $MR_i$ must pair *adjacent non-blank observations* (not blank-adjacent pairs), and $\overline{MR}=0$ or $s=0$ must emit `IC-W001` without NaN/Infinity control limits. (Pinned in Task 1)
2. **Pareto Case-Insensitive Merge & "其他/Others" Right-Pinning:** Mixed-case labels (`"Bug"`, `" bug "`, `"BUG"`) must merge under first-seen casing, while `"其他"`, `"其它"`, and `"Others"` (trimmed, case-insensitive) must merge into a single rightmost `"其他"` bar even if its value exceeds other categories; any negative value must fail with `IC-E002` and all-zero sum with `IC-E011`. (Pinned in Task 1)
3. **Gantt & Tornado Negative/Inverted Input Rejection + Axis Safety:** Gantt duration $\le 0$ or `endDate < startDate` and Tornado negative values must fail with `IC-E002` before touching the sheet; Tornado must apply `0;0;0` format and `xlCategory.TickLabelPosition = Low` so labels never collide with negative bars. (Pinned in Task 2 & Task 3)
4. **EMF Clipboard Restoration & Multi-DPI Exact Pixel Dimensions:** Excel EMF/PNG export must always release the Win32 `HENHMETAFILE` handle and restore prior user clipboard text/data inside `finally` even when GDI+ rendering throws, and a `480×300 pt` chart at `300 DPI` must render at exact `2000×1250 px` without mutating `ChartObject.Width/Height`. (Pinned in Task 5)
5. **Style Rollback Cross-Sheet Isolation & `RangeVisual` Rejection:** Two charts both named `"Chart 1"` on `Sheet1` and `Sheet2` must never collide in the 20-entry LRU `StyleSnapshotStore`, workbook close must evict its entries, and running unit scale / denoise / rollback on a Waffle `RangeVisual` must return `IC-E006`. (Pinned in Task 4)

---

### Task 1: M1 Statistical Calculators (Pareto & SPC I-MR / 3σ)

**Files:**
- Create: `shared/test-cases/pareto.json`
- Create: `shared/test-cases/spc.json`
- Create: `src/InkCraft.Core/Charts/ParetoCalculator.cs`
- Create: `src/InkCraft.Core/Charts/SpcCalculator.cs`
- Create: `src/InkCraft.Wps/src/charts/pareto.ts`
- Create: `src/InkCraft.Wps/src/charts/spc.ts`
- Test: `tests/InkCraft.Core.Tests/M1StatsCalculatorsTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1StatsParity.test.ts`

**Interfaces:**
- Consumes: `ChartCalculationResult<T>`, `SeriesRoleEntry`, `ChartWarning`, `ErrorCodes` (`IC-E002`, `IC-E011`, `IC-W001`).
- Produces:
  - C#: `ParetoCalculator.Calculate(IReadOnlyList<ParetoItemInput> items) -> ChartCalculationResult<ParetoPlan>`
  - C#: `SpcCalculator.Calculate(IReadOnlyList<SpcPointInput> points, SpcOptions? options = null) -> ChartCalculationResult<SpcPlan>`
  - TS: `calculatePareto(items: ParetoItemInput[]): ChartCalculationResult<ParetoPlan>`
  - TS: `calculateSpc(points: SpcPointInput[], options?: SpcOptions): ChartCalculationResult<SpcPlan>`

- [ ] **Step 1: Author shared Pareto & SPC fixtures (`shared/test-cases/pareto.json`, `shared/test-cases/spc.json`)**

Include cases for: Pareto normal merge + `"其他"`/`"其它"`/`"Others"` forced right even when largest + tie stable sort + negative (`IC-E002`) + zero sum (`IC-E011`); SPC Mode A I-MR ($E_2=2.660, D_3=0, D_4=3.267$) with blank-cell skipping + outlier detection + `clampLclToZero`, Mode B $3\sigma$ (`STDEV.S`), $n<2$ (`IC-E011`), and constant-value zero-variance (`IC-W001`).

- [ ] **Step 2: Write failing MSTest & Vitest tests (`M1StatsCalculatorsTests.cs`, `m1StatsParity.test.ts`)**

Assert exact `ParetoPlan` bar order, merged sums, cumulative ratios (`< 1e-9`), `80%` threshold, and `SpcPlan` `Cl`/`Ucl`/`Lcl`/`MrBar`/`UclMr`/`OutlierIndices` (`< 1e-9`) plus `SeriesRoles` (`primary`, `referenceLine`, `outlier`).

- [ ] **Step 3: Run tests to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj -c Release` and `npm --prefix src/InkCraft.Wps test`
Expected: FAIL (missing `ParetoCalculator` / `SpcCalculator` / `pareto.ts` / `spc.ts`).

- [ ] **Step 4: Implement isomorphic `ParetoCalculator` & `SpcCalculator` in C# and TypeScript**

Lock SPC constants `E2 = 2.660`, `D3 = 0.0`, `D4 = 3.267`, `D2 = 1.128`; compute Mode B sample SD with denominator `n - 1`; preserve stable sort order on Pareto ties and first-seen casing on case-insensitive merges.

- [ ] **Step 5: Run tests to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS (0 warnings, 0 errors).

```bash
git add shared/test-cases/pareto.json shared/test-cases/spc.json src/InkCraft.Core/Charts/ParetoCalculator.cs src/InkCraft.Core/Charts/SpcCalculator.cs src/InkCraft.Wps/src/charts/pareto.ts src/InkCraft.Wps/src/charts/spc.ts tests/InkCraft.Core.Tests/M1StatsCalculatorsTests.cs tests/InkCraft.Wps.Tests/m1StatsParity.test.ts
git commit -m "feat(m1): add isomorphic Pareto and SPC I-MR/3-sigma calculators"
```

---

### Task 2: M1 High-Frequency Derived Calculators (Gantt, Dumbbell, Tornado, Quadrant, Lollipop)

**Files:**
- Create: `shared/test-cases/m1-derived.json`
- Create: `src/InkCraft.Core/Charts/GanttCalculator.cs`
- Create: `src/InkCraft.Core/Charts/DumbbellCalculator.cs`
- Create: `src/InkCraft.Core/Charts/TornadoCalculator.cs`
- Create: `src/InkCraft.Core/Charts/QuadrantCalculator.cs`
- Create: `src/InkCraft.Core/Charts/LollipopCalculator.cs`
- Create: `src/InkCraft.Wps/src/charts/gantt.ts`
- Create: `src/InkCraft.Wps/src/charts/dumbbell.ts`
- Create: `src/InkCraft.Wps/src/charts/tornado.ts`
- Create: `src/InkCraft.Wps/src/charts/quadrant.ts`
- Create: `src/InkCraft.Wps/src/charts/lollipop.ts`
- Test: `tests/InkCraft.Core.Tests/M1DerivedCalculatorsTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1DerivedParity.test.ts`

**Interfaces:**
- Consumes: `ChartCalculationResult<T>`, `SeriesRoleEntry`, `ErrorCodes`.
- Produces:
  - C#: `GanttCalculator.Calculate`, `DumbbellCalculator.Calculate`, `TornadoCalculator.Calculate`, `QuadrantCalculator.Calculate`, `LollipopCalculator.Calculate`
  - TS: `calculateGantt`, `calculateDumbbell`, `calculateTornado`, `calculateQuadrant`, `calculateLollipop`

- [ ] **Step 1: Author shared `shared/test-cases/m1-derived.json` fixture**

Cover: Gantt duration mode + inclusive end-date mode (`end = start + days - 1`) + `duration <= 0` / `end < start` (`IC-E002`); Dumbbell positive/negative/zero delta + `labelHelper` X-floor; Tornado left-negated + negative input (`IC-E002`); Quadrant mean/median/custom crosshair + Q1–Q4 counts; Lollipop positive/negative/zero stem lengths.

- [ ] **Step 2: Write failing MSTest & Vitest parity tests**

Assert every numeric output (`< 1e-9`), `SeriesRoles` (`transparentSpacer`, `primary`, `accent`, `referenceLine`, `labelHelper`), and `IC-E002`/`IC-E011` error paths.

- [ ] **Step 3: Run tests to verify RED**

Run: `dotnet test` & `npm --prefix src/InkCraft.Wps test`
Expected: FAIL (missing types/modules).

- [ ] **Step 4: Implement all 5 calculators in C# and TypeScript**

Ensure every calculator attaches exact `SeriesRoles` so downstream restyling/denoise protects spacers, reference lines, and label helpers automatically.

- [ ] **Step 5: Run tests to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.

```bash
git add shared/test-cases/m1-derived.json src/InkCraft.Core/Charts/ src/InkCraft.Wps/src/charts/ tests/InkCraft.Core.Tests/M1DerivedCalculatorsTests.cs tests/InkCraft.Wps.Tests/m1DerivedParity.test.ts
git commit -m "feat(m1): add isomorphic Gantt, Dumbbell, Tornado, Quadrant, and Lollipop calculators"
```

---

### Task 3: Dual-Host M1 Chart Binding, Refresh Integration & `ListObject` Auto-Tracking

**Files:**
- Create: `src/InkCraft.Excel/Engine/ExcelM1ChartBinder.cs`
- Create: `src/InkCraft.Wps/src/engine/wpsM1ChartBinder.ts`
- Modify: `src/InkCraft.Excel/Engine/ExcelChartRefreshEngine.cs`
- Modify: `src/InkCraft.Wps/src/engine/wpsChartRefreshEngine.ts`
- Modify: `src/InkCraft.Excel/Styling/ExcelChartThemeStyler.cs`
- Modify: `src/InkCraft.Wps/src/styling/wpsChartThemeStyler.ts`
- Modify: `src/InkCraft.Excel/Engine/ExcelChartStatePreserver.cs`
- Modify: `src/InkCraft.Wps/src/engine/wpsChartStatePreserver.ts`
- Test: `tests/InkCraft.Core.Tests/M1EngineTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1ChartEngine.test.ts`

**Interfaces:**
- Consumes: Task 1 & Task 2 calculators, `ExcelListObjectResolver`, `CanvasLayoutEngine`, `ExcelTransactionalAuxManager` / `wpsTransactionalAuxManager`.
- Produces:
  - `ExcelChartRefreshEngine.CreateFromSelection` & `RefreshChart` supporting all 9 M1 chart types (`pareto`, `spc`, `histogram`, `boxplot`, `gantt`, `dumbbell`, `tornado`, `quadrant`, `lollipop`) + `bar_reverse`/`mekko`/`rose`.
  - `createWpsChartFromSelection` & `refreshWpsChart` with identical 9 M1 chart type support.

- [ ] **Step 1: Write failing tests in `m1ChartEngine.test.ts` and `M1EngineTests.cs`**

Test: creating and refreshing Pareto (secondary 0–100% axis + 80% dashed line), SPC (single I chart + optional I+MR `ChartGroup` with shared `groupId`), Gantt (transparent start spacer + reverse category axis), Tornado (`Overlap = 100`, `0;0;0` format, `TickLabelPositionLow`), Quadrant (crosshair lines + low tick labels), Lollipop (0-baseline stems + `labelHelper`), Dumbbell (live `=MAX(0,...)` error bars + hollow `sPre` ring preserved on restyle), plus `ChartStatePreserver` keeping user-deleted title hidden (`hadTitle = false`).

- [ ] **Step 2: Run tests to verify RED**

Run: `npm --prefix src/InkCraft.Wps test`
Expected: FAIL (`IC-E006` unsupported chart type for `pareto`/`spc`/`gantt`/`tornado`/`quadrant`/`lollipop`/`dumbbell`).

- [ ] **Step 3: Implement `ExcelM1ChartBinder.cs`, `wpsM1ChartBinder.ts`, wire `ExcelListObjectResolver`, and sweep Phase 0C deferred minors (#1, #6, #7, #8)**

- Wire `ExcelListObjectResolver.TryResolve(selection)` in `ExcelChartRefreshEngine` so selections inside a `ListObject` record table-backed source bounds.
- Fix Histogram `sourceRangeA1` to skip the header row (`StartRow + 1`) so numeric headers are never counted in `COUNTIFS`.
- Preserve hollow ring styling on Dumbbell `sPre` and consistent box color across Boxplot lower/upper halves during `RestyleChart`.
- Record `HadTitle` in `ChartStatePreserver` so deleted titles stay deleted across refresh.

- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.

```bash
git add src/InkCraft.Excel/Engine/ src/InkCraft.Excel/Styling/ src/InkCraft.Wps/src/engine/ src/InkCraft.Wps/src/styling/ tests/InkCraft.Core.Tests/M1EngineTests.cs tests/InkCraft.Wps.Tests/m1ChartEngine.test.ts
git commit -m "feat(m1): bind all 9 M1 charts to dual-host creation and transactional refresh engine"
```

---

### Task 4: Publication Compliance Tools (Lossless K/M Unit Scale & Group-Aware LRU Style Rollback)

**Files:**
- Create: `src/InkCraft.Core/Styling/StyleSnapshotStore.cs`
- Create: `src/InkCraft.Core/Styling/NumberFormatCatalog.cs`
- Create: `src/InkCraft.Excel/Styling/ExcelStyleRollbackManager.cs`
- Create: `src/InkCraft.Excel/Styling/ExcelUnitScaleService.cs`
- Create: `src/InkCraft.Wps/src/styling/styleSnapshotStore.ts`
- Create: `src/InkCraft.Wps/src/styling/wpsStyleRollbackManager.ts`
- Create: `src/InkCraft.Wps/src/styling/wpsUnitScaleService.ts`
- Modify: `src/InkCraft.Core/InkCraft.Core.csproj` (embed `shared/rules/number-formats.json`)
- Test: `tests/InkCraft.Core.Tests/M1StyleAndRollbackTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1StyleAndRollback.test.ts`

**Interfaces:**
- Consumes: `shared/rules/number-formats.json`, `InkCraftMetadata.SeriesRoles`, `InkCraftMetadata.GroupId`.
- Produces:
  - C# / TS `StyleSnapshotStore`: `Put(key, snapshot)`, `TryGet(key)`, `RemoveByWorkbook(workbookId)`, LRU max capacity `20`, composite key `wbId|sheetId|objectOrGroupId|kind`.
  - `ExcelUnitScaleService.ApplyUnitScale(chartObj, unitKey)` / `applyWpsUnitScale(chartObj, unitKey)`: applies `0.0,"K"` or `0.0,,"M"` to value axis & non-auxiliary series data labels without mutating cells; rejects `RangeVisual` with `IC-E006`.
  - `ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj)` & `RestoreSelected(wb, sheet, chartObj)` (group-aware when `groupId` is present).

- [ ] **Step 1: Write failing tests (`M1StyleAndRollbackTests.cs`, `m1StyleAndRollback.test.ts`)**

Test: LRU eviction at 21st entry, cross-sheet `"Chart 1"` isolation (`Sheet1` vs `Sheet2`), `RemoveByWorkbook` cleanup, `K`/`M` format codes loaded from `shared/rules/number-formats.json`, `RangeVisual` returning `IC-E006`, and `transparentSpacer` untouched during unit scale & rollback.

- [ ] **Step 2: Run tests to verify RED**

Run: `dotnet test` & `npm --prefix src/InkCraft.Wps test`
Expected: FAIL.

- [ ] **Step 3: Implement `StyleSnapshotStore`, `NumberFormatCatalog`, rollback managers, and unit scale services (C# + TS)**

Hook Excel workbook close event in `AddInEntry.cs` to call `StyleSnapshotStore.RemoveByWorkbook`.

- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.

```bash
git add src/InkCraft.Core/InkCraft.Core.csproj src/InkCraft.Core/Styling/ src/InkCraft.Excel/Styling/ src/InkCraft.Excel/AddInEntry.cs src/InkCraft.Wps/src/styling/ tests/InkCraft.Core.Tests/M1StyleAndRollbackTests.cs tests/InkCraft.Wps.Tests/m1StyleAndRollback.test.ts
git commit -m "feat(m1): add lossless K/M unit scaling and group-aware LRU style rollback"
```

---

### Task 5: High-DPI & Vector Export Pipeline (PoC-4 + M1 EMF / 300 DPI PNG)

**Files:**
- Create: `src/InkCraft.Core/Export/ExportGeometry.cs`
- Create: `src/InkCraft.Excel/Export/Win32EmfClipboardExporter.cs`
- Create: `src/InkCraft.Excel/Export/ExcelChartExportService.cs`
- Create: `src/InkCraft.Wps/src/export/wpsChartExportService.ts`
- Test: `tests/InkCraft.Core.Tests/M1ExportPipelineTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1ExportService.test.ts`

**Interfaces:**
- Consumes: `ExcelChartStatePreserver`, `InkCraftMetadata` (`objectModel`, `groupId`), `HostCallGuard`.
- Produces:
  - `ExportGeometry.CalculatePixelSize(double widthPt, double heightPt, int dpi) -> (int WidthPx, int HeightPx)` (`480×300 pt @ 300 DPI == 2000×1250 px`).
  - `ExcelChartExportService.ExportChartOrGroup(dynamic wb, dynamic sheet, dynamic target, ExportOptions options) -> ExportResult` (supports `.emf`, `.png` at 150/300/600 DPI with white or transparent background, and `ChartGroup` grid-stitch or batch folder export).
  - `exportWpsChart(chartObj, options) -> WpsExportResult` (honest host-DPI metadata; never falsely labels 96 DPI as 300 DPI).

- [ ] **Step 1: Write failing tests (`M1ExportPipelineTests.cs`, `m1ExportService.test.ts`)**

Test: `ExportGeometry.CalculatePixelSize(480, 300, 300) == (2000, 1250)`, `150 DPI == (1000, 625)`, `600 DPI == (4000, 2500)`, group grid canvas calculation, GDI+ metafile rasterization from an in-memory EMF produces exact pixel dimensions & PNG magic bytes, and WPS export reports honest `effectiveDpi` + disclaimer.

- [ ] **Step 2: Run tests to verify RED**

Run: `dotnet test` & `npm --prefix src/InkCraft.Wps test`
Expected: FAIL.

- [ ] **Step 3: Implement `ExportGeometry`, `Win32EmfClipboardExporter`, `ExcelChartExportService`, and `wpsChartExportService`**

In `Win32EmfClipboardExporter`: save/restore user clipboard data inside `finally`, call `CopyPicture(1 /* xlScreen */, -4147 /* xlPicture */)`, extract `CF_ENHMETAFILE (14)` via `GetClipboardData` + `GetEnhMetaFileBits`, render PNG with `Graphics` (`HighQualityBicubic`, `AntiAlias`, `ClearTypeGridFit`, `SetResolution(dpi, dpi)`), and NEVER touch `ChartObject.Width`/`Height`.

- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.

```bash
git add src/InkCraft.Core/Export/ src/InkCraft.Excel/Export/ src/InkCraft.Wps/src/export/ tests/InkCraft.Core.Tests/M1ExportPipelineTests.cs tests/InkCraft.Wps.Tests/m1ExportService.test.ts
git commit -m "feat(m1): add Win32 EMF + GDI+ 300 DPI PNG export pipeline and WPS honest export"
```

---

### Task 6: Settings Persistence, Rolling Logs & Redacted Diagnostics

**Files:**
- Create: `src/InkCraft.Core/Config/InkCraftSettings.cs`
- Create: `src/InkCraft.Core/Config/SettingsStore.cs`
- Create: `src/InkCraft.Core/Diagnostics/RollingFileLogger.cs`
- Create: `src/InkCraft.Excel/Dialogs/SettingsDialog.xaml`
- Create: `src/InkCraft.Excel/Dialogs/SettingsDialog.xaml.cs`
- Create: `src/InkCraft.Wps/src/config/wpsSettingsStore.ts`
- Test: `tests/InkCraft.Core.Tests/M1SettingsAndLoggerTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m1SettingsStore.test.ts`

**Interfaces:**
- Consumes: `PathRedactor`.
- Produces:
  - `SettingsStore`: atomic `.tmp` + replace persistence at `%LOCALAPPDATA%\InkCraft\settings.json` (`defaultAuxMode`, `includeHiddenRows`, `defaultThemeId`, `defaultExportDpi`, `logLevel`); `ResetDefaults()`.
  - `RollingFileLogger`: `%LOCALAPPDATA%\InkCraft\logs\inkcraft.log`, `2 MB` rotation limit, retains 3 archives (`inkcraft.log.1..3`), `ReadLastEntryRedacted()`.
  - `loadWpsSettings()` / `saveWpsSettings()`: tries `wps.FileSystem` at shared path, falls back cleanly to `localStorage` and sets `storageBackend: 'localStorage'`.

- [ ] **Step 1: Write failing tests (`M1SettingsAndLoggerTests.cs`, `m1SettingsStore.test.ts`)**

Test: atomic save/load round-trip, corrupt JSON graceful fallback to defaults, `RollingFileLogger` rotates when exceeding configured byte threshold (test with small threshold `1024` bytes) and keeps at most 3 rotated files, `ReadLastEntryRedacted` strips username paths, and WPS falls back to `localStorage` when `wps.FileSystem` throws.

- [ ] **Step 2: Run tests to verify RED**

Run: `dotnet test` & `npm --prefix src/InkCraft.Wps test`
Expected: FAIL.

- [ ] **Step 3: Implement `SettingsStore`, `RollingFileLogger`, WPF `SettingsDialog`, and `wpsSettingsStore.ts`**

Wire `SettingsStore` defaults into `ExcelChartRefreshEngine` / `wpsChartRefreshEngine` and attach `ReadLastEntryRedacted()` + settings summary into the About dialog diagnostics.

- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.

```bash
git add src/InkCraft.Core/Config/ src/InkCraft.Core/Diagnostics/ src/InkCraft.Excel/Dialogs/ src/InkCraft.Wps/src/config/ tests/InkCraft.Core.Tests/M1SettingsAndLoggerTests.cs tests/InkCraft.Wps.Tests/m1SettingsStore.test.ts
git commit -m "feat(m1): add atomic settings.json store, 2MB rolling file logger, and WPF/WPS settings UI"
```

---

### Task 7: Nano Banana Brand `.ico` + Ribbon PNG Icon Pack & M1 Ribbon Activation

**Files:**
- Create: `shared/assets/inkcraft.ico` (multi-resolution 16/32/48/256 px ICO generated from Nano Banana master logo)
- Create: `shared/assets/icons/*.png` (32×32 crisp PNG icons for every M1 Ribbon button: `pareto`, `spc`, `histogram`, `boxplot`, `gantt`, `dumbbell`, `tornado`, `more_derived`, `quadrant`, `lollipop`, `audit_pane`, `denoise`, `theme`, `unit_scale`, `restore_style`, `export`, `settings`, `about`)
- Modify: `shared/rules/ribbon-config.json` (`activeMilestone: "M1"`)
- Modify: `src/InkCraft.Excel/InkCraft.Excel.csproj` (embed `shared/assets/icons/*.png`)
- Modify: `src/InkCraft.Excel/Ribbon/Ribbon.xml` & `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs` (add `getImage="GetButtonImage"`, all M1 4 groups, remove/hide PoC-only buttons under `M1`)
- Modify: `src/InkCraft.Wps/ribbon.xml`, `src/InkCraft.Wps/src/ribbonHandlers.ts`, `src/InkCraft.Wps/scripts/build.mjs` (copy `shared/assets/icons/*.png` to `dist/assets/icons/`, bind `image="assets/icons/..."` on every WPS Ribbon button, wire all M1 handlers)
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml/.cs` & `src/InkCraft.Wps/taskpane.html` + `src/InkCraft.Wps/src/taskpane.ts` (add all 9 M1 charts to selector + clear stale dirty banner on chart switch, sweeping Phase 0C Deferred Minor #2)
- Test: `tests/InkCraft.Core.Tests/RibbonVisibilityTests.cs` (update/add M1 visibility & icon resource presence assertions)
- Test: `tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts`

**Interfaces:**
- Consumes: Task 3–6 services, `RibbonVisibilityEvaluator`, `image-generator` (Nano Banana).
- Produces:
  - Excel `InkCraftRibbon.GetButtonImage(IRibbonControl control) -> Bitmap` loading embedded `shared/assets/icons/<key>.png`.
  - WPS `dist/ribbon.xml` with valid relative `image="assets/icons/<key>.png"` for every M1 button and matching exported `window.On...` handlers.

- [ ] **Step 1: Generate Brand Master Icon & Icon Grid via Nano Banana (`image-generator`) and slice/pack crisp 32×32 PNGs + multi-size `.ico`**

Use `image-generator` with a unified minimal flat-vector 「墨语蓝橙」 (`#1F77B4` + `#FF7F0E` + `#1F2328`) publication icon prompt, then convert/resize cleanly with GDI+ (`HighQualityBicubic`) into `shared/assets/inkcraft.ico` (16/32/48/256 px) and every 32×32 PNG under `shared/assets/icons/`.

- [ ] **Step 2: Write failing tests verifying M1 Ribbon visibility, embedded Excel icon resources, and WPS `ribbon.xml` icon file existence (`m1RibbonAndIcons.test.ts`, `RibbonVisibilityTests.cs`)**

Assert: under `activeMilestone: "M1"`, all 4 M1 groups and M1 buttons are visible, all M2/M3 buttons are hidden, every `image="..."` in `src/InkCraft.Wps/ribbon.xml` resolves to an actual PNG in `shared/assets/icons/`, and `shared/assets/inkcraft.ico` starts with valid ICO header (`00 00 01 00`).

- [ ] **Step 3: Run tests to verify RED**

Run: `dotnet test` & `npm --prefix src/InkCraft.Wps test`
Expected: FAIL.

- [ ] **Step 4: Wire M1 Ribbon XML, `GetButtonImage`, WPS icon copy in `build.mjs`, M1 handlers, and 9-chart TaskPane selector**

- [ ] **Step 5: Run full C# and WPS build + tests to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal` and `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build`
Expected: PASS (`dist/assets/icons/*.png` present).

```bash
git add shared/assets/ shared/rules/ribbon-config.json src/InkCraft.Excel/ src/InkCraft.Wps/ tests/InkCraft.Core.Tests/ tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts
git commit -m "feat(m1): add Nano Banana brand .ico and Ribbon icons and activate M1 Ribbon"
```

---

### Task 8: M1 Benchmark Workbook Upgrade, Live Excel 2024 Verification & `0.1.0-m1` Installer

**Files:**
- Modify: `tests/fixtures/InkCraft_Benchmark.xlsx` (add M1 chart benchmark sheets: Pareto, SPC I+MR, Gantt, Tornado, Quadrant, Lollipop; strip `<x15ac:absPath .../>`)
- Modify: `tests/InkCraft.Core.Tests/Phase0bReviewRegressionsTests.cs` (extend OOXML audit to verify M1 sheets + zero `absPath`)
- Modify: `installer/InkCraft.iss` (bump version to `0.1.0-m1`, set `SetupIconFile=..\shared\assets\inkcraft.ico`, ship `inkcraft.ico` into `{app}` and set `UninstallDisplayIcon={app}\inkcraft.ico` & Start Menu icons; keep UTF-8 BOM)
- Create: `docs/superpowers/poc-reports/m1-core-loop-report.md`

- [ ] **Step 1: Run live headless Excel 2024 COM verification script**

Verify on live Excel 2024:
1. Build M1 charts (Pareto, SPC I+MR, Gantt, Tornado, Quadrant, Lollipop) into `tests/fixtures/InkCraft_Benchmark.xlsx` (stripping `absPath`).
2. Execute `ExcelChartExportService` on a `480×300 pt` chart to produce `.emf` + `300 DPI` `.png` and assert exact `2000×1250 px` output, non-empty EMF header, untouched `ChartObject.Width/Height`, and preserved clipboard text.

- [ ] **Step 2: Update `installer/InkCraft.iss` (`0.1.0-m1` + `inkcraft.ico`) and compile with Inno Setup**

Verify UTF-8 BOM (`239,187,191`) and run `& 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe' installer\InkCraft.iss`.
Expected: `installer\Output\InkCraft-Setup-0.1.0-m1.exe` compiles cleanly.

- [ ] **Step 3: Run full verification suite, write `m1-core-loop-report.md`, and commit**

Run:
- `dotnet build InkCraft.sln -c Release --no-restore && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal`
- `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build`
Expected: 100% PASS, 0 warnings, 0 errors.

```bash
git add installer/InkCraft.iss tests/fixtures/InkCraft_Benchmark.xlsx tests/InkCraft.Core.Tests/ docs/superpowers/poc-reports/m1-core-loop-report.md
git commit -m "chore(m1): release 0.1.0-m1 with full M1 charts, EMF/300DPI export, and brand icons"
```
