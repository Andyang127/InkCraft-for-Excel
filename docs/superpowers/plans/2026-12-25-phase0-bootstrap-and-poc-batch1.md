# InkCraft Phase 0: Monorepo Bootstrap & PoC Batch 1 (`PoC-1` + `PoC-9` + `PoC-6`) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Initialize the InkCraft monorepo with shared baseline contracts and deliver tested, runnable PoC Batch 1 artifacts (`PoC-1` WPS offline loading, `PoC-9` Excel PE-bitness + `OPEN`/`OPEN1..N` atomic registration + host call guard, `PoC-6` Excel WPF & WPS JSAPI task panes) with verified real-machine evidence on this workstation.

**Architecture:** A single monorepo containing JSON-driven shared contracts (`shared/`), a pure `.NET Framework 4.8` core library (`src/InkCraft.Core`) for algorithms/escaping/installer transactions, an Excel-DNA WPF add-in (`src/InkCraft.Excel`, dual x86/x64 `.xll`), a TypeScript WPS JSAPI add-in (`src/InkCraft.Wps`), and an Inno Setup 6 Unicode installer (`installer/InkCraft.iss`). Pure logic is developed strictly test-first with MSTest (`InkCraft.Core.Tests`) and Vitest (`InkCraft.Wps.Tests`) before compiling binaries and executing live Excel/WPS verification.

**Tech Stack:** C# / `.NET Framework 4.8` (built via installed `dotnet` SDK 8/10 + .NET 4.8 Targeting Pack), `ExcelDna.AddIn`, WPF, MSTest, TypeScript + Node `v24.16.0` + Vitest, Inno Setup 6 (`C:\Program Files (x86)\Inno Setup 6\ISCC.exe`).

**Spec:** [InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (`v0.1.0-draft-r7`) and [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库 v1.0.md](../../../Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md) (`v1.1`).

> **Scope Note (Roadmap Decomposition):** Per the spec (§1.5, §2, §10), full v0.1.0 delivery is split into sequential plans: **Phase 0A (this plan: Bootstrap + PoC Batch 1)** → **Phase 0B (PoC Batch 2 & 3 → Spec Freeze)** → **M1** → **M2** → **M3**. Do not build M1 business charts until PoC-1~9 freeze the spec.

---

## Global Constraints

- **License:** `MIT` (no GPL/AGPL dependencies; generate `THIRD-PARTY-NOTICES.txt` before freeze).
- **Offline Privacy & Privilege Redlines:** Zero external network requests and zero telemetry. If WPS blocks `file:///` in `publish.xml`, loopback is strictly restricted to `127.0.0.1` (never `0.0.0.0`). Never modify `Program Files` or WPS `oem.ini`; installer must enforce `PrivilegesRequired=lowest` and deploy to `%LOCALAPPDATA%\InkCraft`.
- **Process Safety:** Installer/uninstaller must detect running `EXCEL.EXE`, `et.exe`, `wps.exe`, `wpsoffice.exe` and prompt the user to close them — never force-kill processes.
- **Excel Registry & Bitness Safety:** Detect Excel bitness via PE header `Machine` field (`0x014C` → x86 `InkCraft-AddIn.xll`; `0x8664` → x64 `InkCraft-AddIn64.xll`) of the resolved `excel.exe`, never via OS bitness. Office 2016–365 options live at `HKCU\Software\Microsoft\Office\16.0\Excel\Options` with keys `OPEN`, `OPEN1`, `OPEN2`, ... (never `OPEN0`). Preserve all non-InkCraft entries (e.g., this machine's existing `OPEN = /A "FormulaUDF.UDF"`).
- **Ribbon Naming & Visibility:** Tab label is `墨语` (2 chars), group labels are 4-char plain text with zero Emoji, developer handle `andy127` never appears on the Ribbon; unimplemented/excluded controls hidden via `getVisible` + `shared/rules/ribbon-config.json`.
- **Host Call Protection:** All Excel COM calls route through `HostCallGuard` (catches `0x80010001` & `0x8001010A`, retries max 2 times @ 150 ms without `DoEvents`, returns `IC-E012`, enforces global reentrancy lock, restores `ScreenUpdating`/`Calculation`/`EnableEvents`/`DisplayAlerts` in `finally`).
- **WPS JSAPI Performance:** Never read/write cells one-by-one over WebView IPC; always batch 2D arrays via `Range.Value2`.
- **Diagnostics Redaction:** Never include user cell data, business workbook names, or raw Windows usernames in logs/diagnostics; redact paths to `<USERPROFILE>` / `<LOCALAPPDATA>`.

## Review Focus

1. **Coexisting non-XLL Excel `OPEN` entries with flags (e.g., `OPEN = /A "FormulaUDF.UDF"` or `/R "C:\foo\bar.xll"`):** Parser must leave unrelated entries byte-for-byte intact, register InkCraft at the next free slot (`OPEN1`), and on uninstall remove only InkCraft's exact normalized path without deleting or corrupting existing add-ins. *(Pinned in Task 2)*
2. **Corrupted or truncated `install-manifest.json` during upgrade/uninstall:** Loader must refuse automated `OPEN*` compaction and enter read-only repair guidance mode instead of guessing or wiping registry keys. *(Pinned in Task 2)*
3. **Missing `%APPDATA%\kingsoft\wps\jsaddons\` directory & Chinese user-profile paths in `publish.xml`:** Writer must auto-create parent directories, write UTF-8 without BOM, URI-encode Chinese paths cleanly, and preserve existing unrelated `<jsplugin>` nodes. *(Pinned in Task 4)*
4. **COM `RPC_E_CALL_REJECTED` (`0x80010001`) while Excel is in cell-edit mode or user double-clicks a Ribbon/TaskPane action:** Guard must retry at most twice (150 ms), surface `IC-E012` cleanly without crashing, reject concurrent re-entrant clicks via global lock, and restore host state flags even on exception. *(Pinned in Task 3)*
5. **Metadata JSON > 255 characters & sheet names containing single quotes/spaces/brackets/Chinese (`'Q1 (2026) - O'Brien'!A1`):** Formula escaper must double internal single quotes and wrap sheet names; chunked fallback serializer must split payloads into ≤ 200-char segments and round-trip losslessly. *(Pinned in Task 2)*

---

## File Structure Overview

- `.gitignore`, `LICENSE`, `README.md`, `InkCraft.sln` — Repo hygiene, MIT license, solution root.
- `shared/rules/themes.json`, `shared/rules/number-formats.json`, `shared/rules/ribbon-config.json`, `shared/decision-tree/decision-tree.json` — Single-source JSON contracts shared across C# and TypeScript.
- `src/InkCraft.Core/` — Pure `net48` C# library:
  - `Formula/SheetNameEscaper.cs` — Excel/WPS sheet-name & reference escaping.
  - `Metadata/InkCraftMetadata.cs`, `Metadata/MetadataChunker.cs` — `schemaVersion: 1` model, `<!--INKCRAFT:{...}-->` envelope & ≤ 200-char chunk codec.
  - `Install/PeBitnessDetector.cs` — Reads PE `Machine` field from `excel.exe`.
  - `Install/ExcelOpenRegistryPlanner.cs` — Pure transactional `OPEN`/`OPEN1..N` parser, exact-path matcher, diff-rollback & compactor.
  - `Install/InstallManifestStore.cs` — Atomic `.tmp` → validate → replace manifest I/O with corruption guard.
  - `Diagnostics/PathRedactor.cs` — `<USERPROFILE>` / `<LOCALAPPDATA>` redaction helper.
  - `Host/ErrorCodes.cs`, `Host/IHostStateController.cs`, `Host/HostCallGuard.cs` — Pure COM retry, reentrancy lock, `try/finally` state restorer, and `IC-E012` mapping (kept in `InkCraft.Core` so unit tests need no COM runtime).
- `tests/InkCraft.Core.Tests/` — MSTest suite (`net48`) covering all `InkCraft.Core` modules, `HostCallGuard`, shared JSON validation, and isolated `InstallerCli` integration tests.
- `src/InkCraft.Excel/` — Excel-DNA `.xll` (x86/x64) PoC add-in:
  - `Host/ExcelHostStateController.cs` — Live Excel `Application` implementation of `IHostStateController`.
  - `Ribbon/InkCraftRibbon.cs` & `Ribbon/Ribbon.xml` — `墨语` tab with milestone `getVisible`.
  - `TaskPane/PocTaskPaneHost.cs` & `TaskPane/PocTaskPaneControl.xaml(.cs)` — DPI-aware WPF `CustomTaskPane` with active-chart selection sync.
  - `AddInEntry.cs` — `IExcelAddIn` lifecycle & `SheetSelectionChange` / chart-activation hook.
- `src/InkCraft.Wps/` — TypeScript WPS JSAPI PoC add-in + Vitest tests (`tests/InkCraft.Wps.Tests/`):
  - `package.json`, `tsconfig.json`, `vitest.config.ts`, `ribbon.xml`, `index.html`, `taskpane.html`.
  - `src/wpsBatchAdapter.ts` — Batched `Range.Value2` reader & host capability probe.
  - `src/taskpane.ts` — `CreateTaskPane` controller & active-chart sync.
  - `src/ribbonHandlers.ts` — `OnAddinLoad`, `GetVisible`, PoC action handlers.
  - `tools/publishXml.ts` — Safe UTF-8 no-BOM `publish.xml` upsert/remove with backup & URI encoding.
  - `tools/loopbackServer.ts` — Pure `127.0.0.1`-only static file server fallback for PoC-1.
- `installer/InkCraft.iss` & `installer/tools/InkCraft.InstallerCli/` — Inno Setup 6 Unicode script (`PrivilegesRequired=lowest`) delegating PE detection, `OPEN*` transactions, manifest atomic writes, and `publish.xml` edits to a small `net48` CLI backed by `InkCraft.Core`.
- `docs/superpowers/poc-reports/poc-batch1-report.md` — Live-machine verification evidence for `PoC-1`, `PoC-9`, and `PoC-6`.

---

### Task 1: Git Repository Bootstrap, Monorepo Layout & Shared JSON Contracts

**Files:**
- Create: `.gitignore`
- Create: `LICENSE`
- Create: `README.md`
- Create: `InkCraft.sln`
- Create: `shared/rules/themes.json`
- Create: `shared/rules/number-formats.json`
- Create: `shared/rules/ribbon-config.json`
- Create: `shared/decision-tree/decision-tree.json`
- Create: `src/InkCraft.Core/InkCraft.Core.csproj`
- Create: `tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj`
- Create: `tests/InkCraft.Core.Tests/SharedContractsTests.cs`

**Interfaces:**
- Produces: Git repo on `main`, `InkCraft.sln` referencing `InkCraft.Core` and `InkCraft.Core.Tests`, and validated JSON files under `shared/rules/` & `shared/decision-tree/` matching spec `v0.1.0-draft-r7` §4.1, §5.4, §8.1 and KB §7.1.

- [ ] **Step 1: Initialize Git repo and `.gitignore` (preserving `.agents/plugins/superpowers/`)**

Run: `git init -b main`
Create `.gitignore` ignoring `bin/`, `obj/`, `node_modules/`, `dist/`, `.vs/`, `*.user`, `installer/Output/`, and `.agents/plugins/superpowers/` (so the cloned plugin repo does not become an untracked nested git repo). Create `LICENSE` (`MIT`, `Copyright (c) 2026 andy127`) and a concise `README.md` linking both spec/KB docs.

- [ ] **Step 2: Create `shared/` baseline JSON contracts**

Populate:
- `shared/rules/themes.json`: exact hex palettes for `ink_blue_orange`, `academic_okabe`, `business_slate`, bullet grayscales (`#BFBFBF`, `#D9D9D9`, `#EFEFEF`, actual `#1F2328`, target `#D62728`), gauge 3-band (`#D55E00`, `#F0E442`, `#009E73`) & 5-band (`#D55E00`, `#E69F00`, `#F0E442`, `#56B4E9`, `#009E73`), typography (`微软雅黑`, `Arial`, `Calibri`, canvas `480x300 pt`, title `14 pt`, subtitle `10 pt`, axis/label `9 pt`, gridline `#E5E5E5` `0.75 pt`).
- `shared/rules/number-formats.json`: verified `K` (`0.0,"K"`) and `M` (`0.0,,"M"`) templates; explicitly marks `wan` as `mode: "scaledHelperColumn"` (no pure custom format).
- `shared/rules/ribbon-config.json`: `tabId: "ic_tab_main"`, `tabLabel: "墨语"`, all 6 groups (`ic_grp_native`, `ic_grp_stats`, `ic_grp_derived`, `ic_grp_audit`, `ic_grp_dynamic`, `ic_grp_delivery`) and all controls mapped to `milestone: "M1" | "M2" | "M3"` plus `excludedControlIds: []`.
- `shared/decision-tree/decision-tree.json`: full decision tree matching KB §7.1 covering all 17 native categories + all 14 high-order charts.

- [ ] **Step 3: Create `InkCraft.sln`, `InkCraft.Core.csproj` (`net48`), `InkCraft.Core.Tests.csproj` (`net48` + MSTest) and write the failing contract test**

Create `tests/InkCraft.Core.Tests/SharedContractsTests.cs`:

```csharp
[TestClass]
public class SharedContractsTests
{
    [TestMethod]
    public void ThemesJson_ContainsThreeThemesAndExactDefaultColors() { /* asserts 3 themes, ink_blue_orange accent #1F77B4/#FF7F0E, gauge 3/5 bands */ }

    [TestMethod]
    public void RibbonConfig_HasSixPlainTextFourCharGroupsAndNoEmoji() { /* asserts 6 groups, each label length == 4, no surrogate/emoji chars, excludedControlIds present */ }

    [TestMethod]
    public void NumberFormats_DefinesKAndMAndForbidsPureCustomWan() { /* asserts K="0.0,\"K\"", M="0.0,,\"M\"", wan.mode=="scaledHelperColumn" */ }

    [TestMethod]
    public void DecisionTree_CoversAll14HighOrderCharts() { /* asserts all 14 chart keys present */ }
}
```

- [ ] **Step 4: Run `dotnet test` to verify solution builds and shared contract tests pass**

Run: `dotnet test InkCraft.sln --verbosity normal`
Expected: `Passed! - Failed: 0, Passed: 4`

- [ ] **Step 5: Commit**

```bash
git add .gitignore LICENSE README.md InkCraft.sln shared/ src/InkCraft.Core/InkCraft.Core.csproj tests/InkCraft.Core.Tests/
git commit -m "chore: bootstrap InkCraft monorepo and shared JSON contracts"
```

---

### Task 2: `InkCraft.Core` Installer Transactions, PE Bitness Detector, Formula Escaper & Metadata Chunker (`PoC-9` Core TDD)

**Files:**
- Create: `src/InkCraft.Core/Install/PeBitnessDetector.cs`
- Create: `src/InkCraft.Core/Install/ExcelOpenRegistryPlanner.cs`
- Create: `src/InkCraft.Core/Install/InstallManifestStore.cs`
- Create: `src/InkCraft.Core/Formula/SheetNameEscaper.cs`
- Create: `src/InkCraft.Core/Metadata/InkCraftMetadata.cs`
- Create: `src/InkCraft.Core/Metadata/MetadataChunker.cs`
- Create: `src/InkCraft.Core/Diagnostics/PathRedactor.cs`
- Create: `tests/InkCraft.Core.Tests/PeBitnessDetectorTests.cs`
- Create: `tests/InkCraft.Core.Tests/ExcelOpenRegistryPlannerTests.cs`
- Create: `tests/InkCraft.Core.Tests/InstallManifestStoreTests.cs`
- Create: `tests/InkCraft.Core.Tests/FormulaAndMetadataTests.cs`

**Interfaces:**
- Consumes: `net48` BCL + `Newtonsoft.Json` (or `System.Text.Json` via `net48` NuGet — pin `Newtonsoft.Json` 13.x for zero-friction `net48` compatibility).
- Produces:
  - `PeBitness PeBitnessDetector.DetectFromFile(string exePath)` (`PeBitness`: `X86`, `X64`, `Unknown`) and `DetectFromStream(Stream s)`
  - `OpenRegistryPlan ExcelOpenRegistryPlanner.PlanRegister(IDictionary<string, string> existingEntries, string targetXllPath)`
  - `OpenRegistryPlan ExcelOpenRegistryPlanner.PlanUnregister(IDictionary<string, string> existingEntries, string targetXllPath)`
  - `InstallManifestLoadResult InstallManifestStore.TryLoad(string path)` (distinguishes `Missing`, `Loaded`, `Corrupted` for read-only repair mode) and `void SaveAtomic(string path, InstallManifest manifest)`
  - `string SheetNameEscaper.EscapeSheetName(string sheetName)` & `string BuildRangeRef(string sheetName, string a1Range)`
  - `string MetadataEnvelope.AppendOrReplace(string existingAltText, InkCraftMetadata meta)` & `InkCraftMetadata? MetadataEnvelope.TryExtract(string altText)`
  - `IReadOnlyList<KeyValuePair<string, string>> MetadataChunker.Chunk(string id, string json, int maxChunkLen = 200)` & `string MetadataChunker.Reassemble(IDictionary<string, string> entries, string id)`
  - `string PathRedactor.Redact(string text, string userProfile, string localAppData)`

- [ ] **Step 1: Write failing tests for PE bitness detection and `OPEN`/`OPEN1..N` transactional planning (Review Focus #1 & #2)**

Write `PeBitnessDetectorTests.cs`, `ExcelOpenRegistryPlannerTests.cs`, and `InstallManifestStoreTests.cs`:
- `DetectFromStream_ReturnsX86_ForMachine0x014C` and `DetectFromStream_ReturnsX64_ForMachine0x8664` and `DetectFromStream_ReturnsUnknown_ForNonPeHeader` (synthetic minimal MZ/PE byte buffers, plus real `C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE` integration check when file exists).
- `PlanRegister_PreservesExistingFormulaUdfInOpen_AndAddsInkCraftAtOpen1` — input `{ ["OPEN"] = "/A \"FormulaUDF.UDF\"" }`, expects `Set["OPEN1"] = "\"C:\\...\\InkCraft-AddIn64.xll\""`, `OPEN` untouched, `DiffRollback` removes only `OPEN1`.
- `PlanRegister_ReplacesExistingInkCraftPath_IdempotentlyWithoutDuplicating` — ignores case/trailing slashes/quotes and preserves `/R` on unrelated entries.
- `PlanUnregister_RemovesExactNormalizedPathAndCompactsWithoutOpen0` — input `{ ["OPEN"] = "/A \"FormulaUDF.UDF\"", ["OPEN1"] = "\"C:\\Users\\张三\\AppData\\Local\\InkCraft\\InkCraft-AddIn64.xll\"", ["OPEN2"] = "/R \"D:\\Other\\OtherInkCraftLike.xll\"" }` → deletes `OPEN2`, moves Other add-in to `OPEN1`, leaves `OPEN` untouched; verifies substring `"InkCraft"` in `OtherInkCraftLike.xll` is NOT falsely matched.
- `InstallManifestStore_SaveAtomic_WritesCleanJsonAndNoLeftoverTmp` & `TryLoad_ReturnsCorrupted_OnTruncatedJson` (proves read-only repair guard).

- [ ] **Step 2: Run tests to verify they fail**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --filter "FullyQualifiedName~PeBitness|FullyQualifiedName~ExcelOpen|FullyQualifiedName~InstallManifest"`
Expected: FAIL (types not yet defined).

- [ ] **Step 3: Implement `PeBitnessDetector`, `ExcelOpenRegistryPlanner`, and `InstallManifestStore`**

Implement exact PE DOS header (`e_lfanew` at offset `0x3C`) → `PE\0\0` signature → `Machine` `uint16` check (`0x014C` / `0x8664`); exact `OPEN`/`OPEN1..N` parser handling `/A`, `/R`, quoted and unquoted paths with `Path.GetFullPath` normalization and minimal diff-rollback record; atomic manifest write (`path + ".tmp"` → parse-verify → `File.Replace` / `File.Move`).

- [ ] **Step 4: Run installer-core tests to verify they pass**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --filter "FullyQualifiedName~PeBitness|FullyQualifiedName~ExcelOpen|FullyQualifiedName~InstallManifest"`
Expected: PASS (0 failures).

- [ ] **Step 5: Write failing tests for `SheetNameEscaper`, `InkCraftMetadata`/`MetadataChunker` (> 255 chars), and `PathRedactor` (Review Focus #5)**

Write `FormulaAndMetadataTests.cs`:
- `EscapeSheetName_HandlesSpacesParensHyphensChineseAndSingleQuotes` — `"Q1 (2026) - O'Brien 销售"` → `"'Q1 (2026) - O''Brien 销售'"`.
- `MetadataEnvelope_PreservesExistingUserAltText_OnAppendAndUpdate` — user alt text `"Sales Chart"` stays intact alongside `<!--INKCRAFT:{...}-->`.
- `MetadataChunker_SplitsPayloadOver255CharsInto200CharChunks_AndRoundTripsLosslessly` — tests a 1,200-char JSON payload; verifies every chunk value length `<= 200` and key pattern `_InkCraft_Meta_<id>_<index>`.
- `PathRedactor_ReplacesLocalAppDataBeforeUserProfile_CaseInsensitive` — no raw username leaks.

- [ ] **Step 6: Run tests to verify failure, implement modules, then re-run full `InkCraft.Core.Tests`**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --verbosity normal`
Expected: PASS (all tests green, 0 failures).

- [ ] **Step 7: Commit**

```bash
git add src/InkCraft.Core/ tests/InkCraft.Core.Tests/
git commit -m "feat(core): add PE bitness detector, OPENx transaction planner, manifest store, formula escaper and metadata chunker"
```

---

### Task 3: Excel-DNA PoC Add-in, `HostCallGuard` (`IC-E012`) & WPF `CustomTaskPane` (`PoC-9` + `PoC-6` Excel)

**Files:**
- Create: `src/InkCraft.Core/Host/ErrorCodes.cs`
- Create: `src/InkCraft.Core/Host/IHostStateController.cs`
- Create: `src/InkCraft.Core/Host/HostCallGuard.cs`
- Create: `src/InkCraft.Excel/InkCraft.Excel.csproj`
- Create: `src/InkCraft.Excel/Host/ExcelHostStateController.cs`
- Create: `src/InkCraft.Excel/Ribbon/Ribbon.xml`
- Create: `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs`
- Create: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml`
- Create: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml.cs`
- Create: `src/InkCraft.Excel/TaskPane/PocTaskPaneHost.cs`
- Create: `src/InkCraft.Excel/AddInEntry.cs`
- Create: `tests/InkCraft.Core.Tests/HostCallGuardTests.cs`
- Modify: `InkCraft.sln`

**Interfaces:**
- Consumes: `InkCraft.Core` (`PathRedactor`, `MetadataEnvelope`), `shared/rules/ribbon-config.json`.
- Produces:
  - `GuardResult<T> HostCallGuard.Execute<T>(Func<T> action, bool suspendHostUi = false)` (pure-testable with injected `IHostStateController` and `Action<int> sleep`)
  - Packed `InkCraft-AddIn.xll` (32-bit) and `InkCraft-AddIn64.xll` (64-bit) displaying the `墨语` Ribbon tab with PoC buttons (`PoC 面板` / `环境诊断`) and WPF `CustomTaskPane` syncing active selection/chart status in `< 300 ms`.

- [ ] **Step 1: Write failing tests for `HostCallGuard` retry, `IC-E012`, reentrancy lock, and `finally` state restoration (Review Focus #4)**

Create `tests/InkCraft.Core.Tests/HostCallGuardTests.cs` targeting `InkCraft.Core.Host.HostCallGuard`:
- `Execute_RetriesTwiceOnRpcCallRejected_AndSucceedsOnThirdAttempt` (verifies `0x80010001` retried twice with 150 ms sleep).
- `Execute_ReturnsIcE012_WhenRpcRetryLaterPersistsPastMaxRetries` (verifies `0x8001010A` after 2 retries returns `ErrorCode == "IC-E012"`).
- `Execute_RejectsReentrantCallWhileBusy_WithIcE012` (concurrent second invocation fails fast without executing action).
- `Execute_RestoresHostStateInFinally_EvenWhenActionThrows` (verifies `Suspend()` called once and `Restore()` called once on exception).

- [ ] **Step 2: Run tests to verify failure, implement `HostCallGuard` in `InkCraft.Core/Host/`, and verify green**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --filter "FullyQualifiedName~HostCallGuard"`
Expected: PASS (4/4).

- [ ] **Step 3: Scaffold `src/InkCraft.Excel` (`net48`, `<UseWPF>true</UseWPF>`, `ExcelDna.AddIn` package) and add to `InkCraft.sln`**

Implement:
- `Ribbon/Ribbon.xml` (`http://schemas.microsoft.com/office/2009/07/customui`): tab `墨语` (`ic_tab_main`), PoC group controlled by `getVisible` backed by `ribbon-config.json` + PoC feature flag, buttons for opening WPF Task Pane, inspecting current selection/chart (exercising `HostCallGuard` & `IC-E012`), and copying redacted diagnostics.
- `TaskPane/PocTaskPaneControl.xaml(.cs)` & `PocTaskPaneHost.cs`: WPF `UserControl` hosted in WinForms `ElementHost` via Excel-DNA `CustomTaskPaneFactory.CreateCustomTaskPane`, subscribed to `Application.SheetSelectionChange` & `Workbook.SheetActivate` + lightweight chart-selection refresh (`< 300 ms`), showing active object type (`Chart` / `Range`), dimensions, DPI scale factor, and a button to test COM guard while in cell-edit mode.
- `AddInEntry.cs`: clean `AutoOpen` / `AutoClose` unregistering event handlers.

- [ ] **Step 4: Build `InkCraft.Excel` and verify both 32-bit and 64-bit packed `.xll` outputs exist**

Run: `dotnet build InkCraft.sln -c Release`
Verify: `src/InkCraft.Excel/bin/Release/net48/InkCraft.Excel-AddIn-packed.xll` and `InkCraft.Excel-AddIn64-packed.xll` (or configured `InkCraft-AddIn.xll` / `InkCraft-AddIn64.xll`) are produced with exit code 0; re-run `dotnet test InkCraft.sln -c Release`.

- [ ] **Step 5: Commit**

```bash
git add InkCraft.sln src/InkCraft.Core/Host/ src/InkCraft.Excel/ tests/InkCraft.Core.Tests/HostCallGuardTests.cs
git commit -m "feat(excel): add HostCallGuard, Excel-DNA PoC add-in and WPF CustomTaskPane"
```

---

### Task 4: WPS JSAPI PoC Add-in, Safe `publish.xml` Tooling, `127.0.0.1` Loopback Fallback & `CreateTaskPane` (`PoC-1` + `PoC-6` WPS)

**Files:**
- Create: `src/InkCraft.Wps/package.json`
- Create: `src/InkCraft.Wps/tsconfig.json`
- Create: `src/InkCraft.Wps/vitest.config.ts`
- Create: `src/InkCraft.Wps/ribbon.xml`
- Create: `src/InkCraft.Wps/index.html`
- Create: `src/InkCraft.Wps/taskpane.html`
- Create: `src/InkCraft.Wps/src/wpsBatchAdapter.ts`
- Create: `src/InkCraft.Wps/src/ribbonHandlers.ts`
- Create: `src/InkCraft.Wps/src/taskpane.ts`
- Create: `src/InkCraft.Wps/tools/publishXml.ts`
- Create: `src/InkCraft.Wps/tools/loopbackServer.ts`
- Create: `tests/InkCraft.Wps.Tests/publishXml.test.ts`
- Create: `tests/InkCraft.Wps.Tests/wpsBatchAdapter.test.ts`
- Create: `tests/InkCraft.Wps.Tests/loopbackServer.test.ts`

**Interfaces:**
- Consumes: `shared/rules/ribbon-config.json`.
- Produces:
  - `string upsertPublishXml(existingXml: string | null, entry: WpsPluginEntry): string` & `string removePublishXml(existingXml: string, pluginName: string): string` & `void writePublishXmlAtomic(xmlPath: string, content: string)` (UTF-8 no BOM, auto-creates parent dir, URI-encodes Chinese paths).
  - `string toWpsFileUrl(localDirPath: string): string` (properly encodes Chinese path segments as `file:///C:/.../`).
  - `LoopbackHandle startLoopbackServer(rootDir: string, port?: number)` (hard-binds `127.0.0.1` only; rejects path traversal `..`).
  - `BatchSelectionSnapshot readSelectionBatched(app: WpsAppLike)` (single `Range.Value2` read + `UsedRange` intersection + active chart detection).
  - Buildable static WPS add-in bundle (`src/InkCraft.Wps/dist/`) ready for `publish.xml` registration.

- [ ] **Step 1: Initialize `src/InkCraft.Wps` Node/TypeScript/Vitest package and write failing tests (Review Focus #3)**

Create `package.json` (devDependencies: `typescript`, `vitest`, `esbuild`), configure `vitest.config.ts` with `include: ['../../tests/InkCraft.Wps.Tests/**/*.test.ts']`, and run `npm install`.
Write failing tests in `tests/InkCraft.Wps.Tests/`:
- `publishXml.test.ts`:
  - `createsPublishXmlAndMissingParentDir_Utf8NoBom` (asserts first 3 bytes are NOT `0xEF 0xBB 0xBF` and missing `jsaddons/` dir is created).
  - `preservesUnrelatedJsPluginNodes_OnUpsertAndRemove`.
  - `uriEncodesChinesePathCorrectly_ForFileUrl` (`C:\Users\张三\AppData\Local\InkCraft\wps` → `file:///C:/Users/%E5%BC%A0%E4%B8%89/AppData/Local/InkCraft/wps/`).
- `loopbackServer.test.ts`:
  - `bindsStrictlyTo127001_ServesIndexHtml_AndBlocksPathTraversal` (verifies `address().address === '127.0.0.1'`, `GET /index.html` returns 200, `GET /../secret` returns 403/404).
- `wpsBatchAdapter.test.ts`:
  - `readsSelectionViaSingleValue2Call_NeverCellByCell` (mock WPS `Range` counts property calls; verifies `Value2` called once and `Cells` called zero times).

- [ ] **Step 2: Run Vitest to verify tests fail**

Run: `npm --prefix src/InkCraft.Wps test`
Expected: FAIL (modules not yet implemented).

- [ ] **Step 3: Implement `publishXml.ts`, `loopbackServer.ts`, `wpsBatchAdapter.ts`, `ribbonHandlers.ts`, `taskpane.ts`, `ribbon.xml`, `index.html`, `taskpane.html`**

- `ribbon.xml`: declares tab `墨语` (`ic_tab_main`), PoC group, buttons for `打开自检窗格` (`CreateTaskPane`), `批量读取选区` (`readSelectionBatched`), and `环境诊断`.
- `taskpane.ts`: polls/listens for selection & active chart change (`< 300 ms`), displays object type, dimensions, DPI `devicePixelRatio`, and diagnostic summary.
- Add `build` script in `package.json` bundling JS + copying `ribbon.xml`, `index.html`, `taskpane.html` into `src/InkCraft.Wps/dist/`.

- [ ] **Step 4: Run Vitest and build WPS bundle**

Run: `npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build`
Expected: All Vitest tests PASS and `src/InkCraft.Wps/dist/ribbon.xml` + `index.html` + `taskpane.html` + bundled JS exist.

- [ ] **Step 5: Commit**

```bash
git add src/InkCraft.Wps/ tests/InkCraft.Wps.Tests/
git commit -m "feat(wps): add WPS JSAPI PoC add-in, CreateTaskPane, safe publish.xml tool and 127.0.0.1 loopback server"
```

---

### Task 5: Inno Setup 6 Installer Skeleton (`PrivilegesRequired=lowest`) & Live-Machine PoC Batch 1 Verification (`PoC-1` + `PoC-9` + `PoC-6`)

**Files:**
- Create: `installer/tools/InkCraft.InstallerCli/InkCraft.InstallerCli.csproj`
- Create: `installer/tools/InkCraft.InstallerCli/Program.cs`
- Create: `installer/InkCraft.iss`
- Create: `tests/InkCraft.Core.Tests/InstallerCliIntegrationTests.cs`
- Create: `docs/superpowers/poc-reports/poc-batch1-report.md`
- Modify: `InkCraft.sln`

**Interfaces:**
- Consumes: `InkCraft.Core` (`PeBitnessDetector`, `ExcelOpenRegistryPlanner`, `InstallManifestStore`), built `.xll` binaries from Task 3, built WPS bundle from Task 4.
- Produces:
  - `InkCraft.InstallerCli.exe` supporting subcommands: `probe`, `install-excel`, `uninstall-excel`, `install-wps`, `uninstall-wps` (all idempotent, atomic manifest-backed, zero `oem.ini` writes, process-check guard refusing to run while `EXCEL`/`et`/`wps`/`wpsoffice` are active).
  - Compiled `installer/Output/InkCraft-Setup-0.1.0-poc1.exe` via `C:\Program Files (x86)\Inno Setup 6\ISCC.exe`.
  - Verified `docs/superpowers/poc-reports/poc-batch1-report.md` containing fresh real-machine evidence for `PoC-1`, `PoC-9`, and `PoC-6`.

- [ ] **Step 1: Build `InkCraft.InstallerCli` and write integration tests on isolated temp registry/filesystem paths**

Implement `Program.cs` wrapping `PeBitnessDetector`, `ExcelOpenRegistryPlanner` (targeting configurable registry subkey so unit/integration tests run against a throwaway HKCU test key `HKCU\Software\InkCraftTest\Options` before touching real Office), `InstallManifestStore`, and UTF-8 no-BOM `publish.xml` upsert/remove (C# mirror matching Task 4 contract). Add MSTest integration test in `InkCraft.Core.Tests` verifying full `install → verify OPEN & OPEN1 → uninstall → verify OPEN preserved` cycle on an isolated HKCU test key + temp directory with Chinese path (`测试用户`).

- [ ] **Step 2: Run integration tests to verify full register/unregister/rollback cycle passes**

Run: `dotnet test InkCraft.sln -c Release --verbosity normal`
Expected: PASS (0 failures).

- [ ] **Step 3: Author `installer/InkCraft.iss` (`PrivilegesRequired=lowest`, Unicode) and compile with Inno Setup 6**

Configure `DefaultDirName={localappdata}\InkCraft`, Pascal `[Code]` check detecting `EXCEL.EXE`, `et.exe`, `wps.exe`, `wpsoffice.exe` (prompts user to close; never kills), and `[Run]` / `[UninstallRun]` invoking `InkCraft.InstallerCli.exe`.
Run: `& 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe' installer\InkCraft.iss`
Expected: Exit code `0`, `installer\Output\InkCraft-Setup-0.1.0-poc1.exe` created.

- [ ] **Step 4: Execute Live-Machine PoC Batch 1 Verification (`PoC-9` + `PoC-6` Excel + `PoC-1`/`PoC-6` WPS)**

1. Run `InkCraft.InstallerCli.exe probe` against real machine → verify `EXCEL.EXE` (`16.0.18526.20118`) detected as `X64`, existing `OPEN = /A "FormulaUDF.UDF"` detected.
2. Register PoC Excel x64 `.xll` at `OPEN1` and WPS PoC via `%APPDATA%\kingsoft\wps\jsaddons\publish.xml` (`file:///` first; if WPS blocks `file:///`, switch to `127.0.0.1` loopback per spec §1.4 & record exact behavior).
3. Launch Excel & WPS (or execute automated COM/UI verification + user visual confirmation for WPS cold-start ×3 & Excel edit-mode click `IC-E012` + WPF/WPS TaskPane DPI & `< 300 ms` sync).
4. Test clean uninstall & verify `OPEN = /A "FormulaUDF.UDF"` remains intact and `publish.xml` InkCraft node is cleanly removed.
5. Record all real command outputs, versions, timings, and pass/fail conclusions in `docs/superpowers/poc-reports/poc-batch1-report.md`.

- [ ] **Step 5: Commit**

```bash
git add InkCraft.sln installer/ tests/InkCraft.Core.Tests/ docs/superpowers/poc-reports/poc-batch1-report.md
git commit -m "feat(installer): add Inno Setup installer, InstallerCli and PoC Batch 1 verification report"
```
