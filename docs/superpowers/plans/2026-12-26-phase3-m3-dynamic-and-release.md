# Phase 3 / M3 (Dynamic Interaction, Safe Cleanup & v0.1.0 Release) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Deliver the M3「动态交互」4-tool group (`绑定超表`, `动态名称`, `控件联动`, `空值断点`), safe `ChartGroup`/`RangeVisual` cleanup in both TaskPanes, 4 Fluent Light icons, full 6-group Ribbon activation (`activeMilestone: "M3"`), and the final `v0.1.0` release installer (`InkCraft-Setup-0.1.0.exe`).

**Architecture:** Isomorphic pure rule/formula engines (`DynamicInteractionRules.cs` in C# and `dynamicInteractionRules.ts` in TypeScript) validated against shared JSON parity fixtures (`shared/test-cases/m3-dynamic.json`), paired with thin host adapters (`ExcelDynamicInteractionService.cs` and `wpsDynamicInteractionService.ts`) using non-volatile Excel 2016–365 & WPS universal formulas (`INDEX+MATCH`, `IF/ISERROR/ISBLANK/NA()`, native Data Validation dropdowns).

**Tech Stack:** .NET Framework 4.8 (C# / WPF / Excel-DNA 1.8.0), TypeScript / esbuild / Vitest (WPS JSAPI), PowerShell GDI+ icon generator, Inno Setup 6.7.3 Unicode.

**Spec:** `docs/InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md` (§4.1, §5.4, §5.5, §7.2, §7.3)

## Global Constraints

- Offline-only: zero external network requests, zero telemetry, zero admin/UAC privilege escalation.
- Excel 2016–365 & WPS universal compatibility: strictly non-volatile `INDEX+MATCH` (zero `OFFSET`, zero CSE array formulas, zero `XLOOKUP`/`UNIQUE`/`FILTER`).
- Non-destructive safety: never overwrite user formulas in-place; never force-kill Excel/WPS; preserve existing `OPEN = /A "FormulaUDF.UDF"`.
- Zero `MessageBox.Show` in Excel C#; zero `alert`/`confirm`/`prompt` and zero detached `window.wps.*` native calls in WPS TS.
- All Ribbon buttons on BOTH Excel & WPS must declare non-empty `screentip` and `supertip` with zero forbidden copy words (`俗称`, `探活`, `测试编辑态`, `交付关于`, `PoC`).

## Review Focus

1. **Quoted/special sheet names in `INDEX+MATCH` dynamic names & `NA()` mirror formulas** (e.g., `Q1 销售'表`): single quotes must be escaped as `''` and wrapped in `'...'` so Excel/WPS never reject the formula.
2. **Existing `ListObject` / named-range collision on `BindTable` & `DynamicName`**: must reuse existing `ListObject` without throwing COM error and skip/disambiguate colliding `_InkCraft_Dyn_*` names with clean rollback on failure.
3. **Ineligible chart types on `NaBreak`** (e.g., Clustered Column, Stacked Bar, Pie, 3D charts): must reject upfront with `IC-E006` before writing any mirror column, and emit `IC-W001` on Excel 2016 permanent builds where `#N/A as empty cell` is unavailable.
4. **WPS `file:///` `nativex.dll` `this`-binding & `PluginStorage` IPC**: all 4 new M3 WPS Ribbon handlers (`OnBindTable`, `OnDynamicName`, `OnControlLink`, `OnNaBreak`) must pass strict `this === window.wps` sandbox smoke checks without detaching `ShowDialog` or `CreateTaskPane`.
5. **Safe destructive cleanup (`ChartGroup` delete & `RangeVisual` clear)**: must require explicit user confirmation (WinUI 3 destructive confirm dialog in Excel, inline confirm bar in WPS TaskPane) and never delete unrelated charts or user data cells outside the managed `groupId` / `_InkCraft_Range_<id>`.

---

### Task 1: Isomorphic M3 Dynamic Interaction Rules & Formula Generators (C# + TS)

**Files:**
- Create: `shared/test-cases/m3-dynamic.json`
- Create: `src/InkCraft.Core/Dynamic/DynamicInteractionRules.cs`
- Create: `src/InkCraft.Wps/src/dynamic/dynamicInteractionRules.ts`
- Test: `tests/InkCraft.Core.Tests/M3DynamicInteractionTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m3DynamicInteraction.test.ts`

**Interfaces:**
- Produces (C# `InkCraft.Core.Dynamic.DynamicInteractionRules`):
  - `BuildTableName(string id) -> string`
  - `BuildDynamicNameEntry(string sheetName, int startRow, int colIndex, bool isNumeric, string id) -> DynamicNameSpec`
  - `BuildControlLinkPlan(string sheetName, GridRect sourceRect, IReadOnlyList<string> headers, GridRect auxStart) -> ControlLinkPlan`
  - `CheckNaBreakEligibility(int xlChartType, bool is3D) -> NaBreakEligibility`
  - `BuildNaMirrorFormula(string sourceCellRef, bool convertErrorsToNa) -> string`
  - `NeedsExcel2016NaGapWarning(int hostMajorVersion, int hostBuildNumber) -> bool`
- Produces (TS `src/InkCraft.Wps/src/dynamic/dynamicInteractionRules.ts`):
  - Exact isomorphic functions: `buildTableName`, `buildDynamicNameEntry`, `buildControlLinkPlan`, `checkNaBreakEligibility`, `buildNaMirrorFormula`, `needsExcel2016NaGapWarning`.

- [ ] **Step 1: Write shared fixtures `shared/test-cases/m3-dynamic.json` and failing C# + TS unit tests**
- [ ] **Step 2: Run MSTest & Vitest to confirm RED**
- [ ] **Step 3: Implement `DynamicInteractionRules.cs` and `dynamicInteractionRules.ts`**
- [ ] **Step 4: Run MSTest & Vitest to confirm GREEN (exact parity)**
- [ ] **Step 5: Commit Task 1**

---

### Task 2: Dual-Host Dynamic Interaction Services (`ExcelDynamicInteractionService` + `wpsDynamicInteractionService`)

**Files:**
- Create: `src/InkCraft.Excel/Dynamic/ExcelDynamicInteractionService.cs`
- Create: `src/InkCraft.Wps/src/dynamic/wpsDynamicInteractionService.ts`
- Test: `tests/InkCraft.Wps.Tests/m3DynamicEngine.test.ts`

**Interfaces:**
- Consumes: Task 1 rules, `ExcelAuxAreaWriter` / `wpsAuxWriter`, `ExcelChartThemeStyler` / `wpsChartThemeStyler`, `CanvasLayoutEngine`, `ErrorCodes`.
- Produces:
  - `BindTable(wb, sheet, selectionRange, activeChartObj)`
  - `CreateDynamicNames(wb, sheet, selectionRange)`
  - `CreateControlLinkedChart(wb, sheet, selectionRange, themeId, canvasPreset, auxMode)`
  - `ApplyNaBreakMirror(wb, sheet, selectionRange, activeChartObj, convertErrorsToNa, hostVersion)`

- [ ] **Step 1: Write failing `m3DynamicEngine.test.ts` covering all 4 workflows, MergeCells (`IC-E003`), ineligible chart (`IC-E006`), and rollback**
- [ ] **Step 2: Run Vitest to confirm RED**
- [ ] **Step 3: Implement `ExcelDynamicInteractionService.cs` and `wpsDynamicInteractionService.ts`**
- [ ] **Step 4: Run `.NET build` + Vitest to confirm GREEN**
- [ ] **Step 5: Commit Task 2**

---

### Task 3: Safe `ChartGroup` Delete & `RangeVisual` Clear + TaskPane Polish (Excel + WPS)

**Files:**
- Modify: `src/InkCraft.Excel/Engine/ExcelChartRefreshEngine.cs` (`DeleteManagedObjectOrGroup`)
- Modify: `src/InkCraft.Wps/src/engine/wpsChartRefreshEngine.ts` (`deleteWpsManagedObjectOrGroup`)
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml` & `.xaml.cs`
- Modify: `src/InkCraft.Wps/taskpane.html` & `src/InkCraft.Wps/src/taskpane.ts`
- Test: `tests/InkCraft.Wps.Tests/m3DynamicEngine.test.ts`

**Interfaces:**
- Produces: `DeleteManagedObjectOrGroup(wb, sheet, activeChartOrSelection)` (C#) & `deleteWpsManagedObjectOrGroup(wb, sheet, activeChartOrSelection)` (TS).

- [ ] **Step 1: Add failing tests for `ChartGroup` multi-member deletion and `RangeVisual` (`_InkCraft_Range_*`) safe clear**
- [ ] **Step 2: Run Vitest to confirm RED**
- [ ] **Step 3: Implement C# & TS safe delete/clear methods and wire UI buttons with explicit confirmation in both TaskPanes**
- [ ] **Step 4: Run full build + tests to confirm GREEN**
- [ ] **Step 5: Commit Task 3**

---

### Task 4: 4 M3 Fluent Light Icons, Glossary Copy & Full 6-Group `M3` Ribbon Activation

**Files:**
- Modify: `tools/generate-brand-icons.ps1` (add `bind_table.png`, `dyn_name.png`, `ctrl_link.png`, `na_break.png`)
- Modify: `shared/copy/terminology-glossary.json` (add 4 M3 control copy entries)
- Modify: `shared/rules/ribbon-config.json` (`"activeMilestone": "M3"`, exclude duplicate `ic_btn_audit_pane`)
- Modify: `src/InkCraft.Excel/InkCraft.Excel.csproj`, `src/InkCraft.Excel/Ribbon/Ribbon.xml`, `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs`
- Modify: `src/InkCraft.Wps/ribbon.xml`, `src/InkCraft.Wps/src/ribbonIcons.ts`, `src/InkCraft.Wps/src/ribbonHandlers.ts`
- Modify: `tests/InkCraft.Core.Tests/SharedContractsTests.cs`, `tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts`, `tests/InkCraft.Wps.Tests/uiWinUI3AndCopyGuard.test.ts`

- [ ] **Step 1: Generate 4 new Fluent Light PNG icons (`bind_table`, `dyn_name`, `ctrl_link`, `na_break`)**
- [ ] **Step 2: Update `terminology-glossary.json`, `ribbon-config.json`, Excel & WPS Ribbon XML/handlers/icons**
- [ ] **Step 3: Update icon/contract tests & run full test suite + 34-handler WPS strict-`this` smoke check**
- [ ] **Step 4: Commit Task 4**

---

### Task 5: `v0.1.0` Release Version Bump, Live Excel 2024 COM Verification & Final Installer

**Files:**
- Modify: `installer/InkCraft.iss` (`MyAppVersion "0.1.0"`, `InkCraft-Setup-0.1.0.exe`)
- Modify: version badges (`v0.1.0-m2` -> `v0.1.0`) in `InkCraftRibbon.cs`, `SettingsDialog.xaml`, `AboutDialog.xaml`, `PocTaskPaneControl.xaml`, `settings.html`, `about.html`, `taskpane.html`, `settings.ts`, `about.ts`, `taskpane.ts`
- Create: `docs/superpowers/poc-reports/m3-v010-release-report.md`

- [ ] **Step 1: Bump version strings to `0.1.0` and rebuild full `.NET` + `WPS` bundles**
- [ ] **Step 2: Run live Excel 2024 COM `-STA` M3 verification (`BindTable`, `DynamicName`, `ControlLink`, `NaBreak`, `ChartGroup` delete) & headless WPF render check**
- [ ] **Step 3: Compile `installer/Output/InkCraft-Setup-0.1.0.exe` and verify installer metadata & tests**
- [ ] **Step 4: Write `m3-v010-release-report.md`, commit, and present final branch-integration menu**
