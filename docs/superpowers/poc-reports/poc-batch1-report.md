# PoC 批次一验证报告（`PoC-1` + `PoC-9` + `PoC-6`）

- **日期**：2026-12-25
- **分支**：`phase0-bootstrap-and-poc-batch1`
- **基线规格**：[InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (`v0.1.0-draft-r7`)
- **测试主机环境**：
  - OS：Windows（中文路径仓库 `...\PC 软件拓展\墨语表格增强`）
  - Excel：`C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE`（`16.0.18526.20118`，实测 PE 头为 `X64`）
  - 既有 Excel 加载项注册表：`HKCU\Software\Microsoft\Office\16.0\Excel\Options\OPEN = /A "FormulaUDF.UDF"`
  - WPS：`%LOCALAPPDATA%\kingsoft\WPS Office\12.1.0.16417\office6\et.exe`（`%APPDATA%\kingsoft\wps\jsaddons\publish.xml` 初始不存在）
  - 构建工具链：`.NET SDK 10.0.402` + `.NET Framework 4.8 Targeting Pack`、Node `v24.16.0`、Inno Setup `6.7.3`

---

## 1. 自动化构建、单元测试与本机探测实证（已通过）

| 探针 / 检查项 | 验证命令与对象 | 实测输出与结论 | 状态 |
| :--- | :--- | :--- | :---: |
| **共享契约（Task 1）** | `dotnet test InkCraft.sln -c Release` (`SharedContractsTests`) | `themes.json`（3 套色盲友好配色 + 仪表盘 3/5 段）、`ribbon-config.json`（6 组 4 字无 Emoji）、`number-formats.json`（禁用纯格式“万”）、`decision-tree.json`（14/14 高阶图）全通过（4/4） | **PASS** |
| **PoC-9 核心（PE 位数 + `OPENx` + 清单 + 转义/分片 + 升级替换）** | `dotnet test InkCraft.sln -c Release` (`PeBitnessDetectorTests`, `ExcelOpenRegistryPlannerTests`, `InstallManifestStoreTests`, `FormulaAndMetadataTests`, `InstallerCliIntegrationTests`, `ReviewFindingsRegressionTests`) | 实测本机 `EXCEL.EXE` PE 头识别为 `X64`；隔离 HKCU 注册表验证保留 `OPEN = /A "FormulaUDF.UDF"`、注册 `OPEN1`、x86↔x64 升级替换无残留、卸载紧缩重排无 `OPEN0`；损坏 `install-manifest.json` 阻断并进入只读修复模式；`XDocument` 写 UTF-8 无 BOM `publish.xml`；`EscapeHtml` + Base64 分片（Excel 公式长 ≤255）及缩容尾部防护全通过 | **PASS** |
| **PoC-9 宿主调用保护层与 Ribbon 门禁** | `dotnet test InkCraft.sln -c Release` (`HostCallGuardTests`, `ReviewFindingsRegressionTests`) | 覆盖直抛与 `TargetInvocationException` 包装的 `0x80010001`/`0x8001010A` 重试（2×150 ms → `IC-E012`）、后台非阻塞探活（0 休眠防 UI 冻结）、重入锁、`Suspend()` 中途抛错仍 `Restore()`、统一里程碑 `RibbonVisibilityEvaluator`（全套 MSTest **34/34** 通过） | **PASS** |
| **PoC-6 Excel 产物** | `dotnet build InkCraft.sln -c Release` | 0 警告 0 错误，生成自包含双位数单文件 `.xll`：`InkCraft-AddIn.xll`（32 位）与 `InkCraft-AddIn64.xll`（64 位），均已内嵌 `InkCraft.Excel`、`InkCraft.Core` 与 `Newtonsoft.Json`，含 `墨语` Ribbon 与 WPF `CustomTaskPane` | **PASS** |
| **PoC-1 & PoC-6 WPS 产物与工具** | `npm --prefix src/InkCraft.Wps run typecheck && npm test && npm run build` | `tsc --noEmit` 0 错误；Vitest **9/9** 通过（含空交集防全列 `Value2` IPC、任务窗格零 `Value2` 轻量同步、`<jsplugins/>` 与成对标签兼容、相对路径规范化、统一 `ribbonVisibility` 门禁、纯 `127.0.0.1` 回环防目录穿越）；`dist/` 打包完成 | **PASS** |
| **PoC-9 Inno Setup 安装包** | `ISCC.exe installer\InkCraft.iss` | 编译成功（3.047 s），产物 `installer\Output\InkCraft-Setup-0.1.0-poc1.exe`（2,896,475 字节），`PrivilegesRequired=lowest`，在 `PrepareToInstall` 与 `InitializeSetup/Uninstall` 双重进程互斥，Pascal `[Code]` 显式捕获 `InstallerCli` 退出码并在退出码 `4` 时弹出只读修复指引 | **PASS** |
| **PoC-9 本机实时探测** | `InkCraft.InstallerCli.exe probe` | 成功识别 `EXCEL.EXE` (`16.0.18526.20118`, `X64`)、现有 `OPEN = /A "FormulaUDF.UDF"`、缺失 `publish.xml` 及正在运行的 `runningHosts: ["EXCEL"]` | **PASS** |

---

## 2. 桌面交互实测与后续待办

- [x] **Excel & WPS 菜单加载确认（`PoC-1` + `PoC-9`）**：已在本机实测通过——修复 `Ribbon.xml` 的 `QuerySelect` → `DataRefreshAll`、WPS `publish.xml` 补全 `enable="true"` 并部署至 `%APPDATA%\kingsoft\wps\jsaddons\InkCraft_0.1.0\` 后，Excel 与 WPS 均已成功呈现「墨语」选项卡，且卸载正常。
- [x] **Windows 11 安装/卸载鲁棒性加固（`PoC-9`）**：已完成 Inno Setup 6 中文界面（`ChineseSimplified.isl` + UTF-8 BOM）、`MinVersion=10.0`、`ArchitecturesInstallIn64BitMode=x64compatible`、Win32 `CreateToolhelp32Snapshot` 零 Shell 进程探测、同版本重运行“修复/重新安装 vs 卸载”原生 TaskDialog、升级/降级检测、损坏清单只读保护、以及卸载时可选保留/清除用户配置。
- [ ] **视觉图标资产待办（后续以 Nano Banana 统一生成）**：WPS 菜单项当前缺少自定义图标与安装包 `.ico` 图标，计划后续统一使用 Nano Banana 生成 `shared/assets/` 图标集与 `InkCraft.ico` 并挂载到 Ribbon 与安装包。
- [ ] **WPF/WPS 任务窗格交互与编辑态 `IC-E012` 最终复核**：运行新版中文安装包后复核任务窗格高 DPI 缩放、`< 300 ms` 切换同步与编辑态 `IC-E012` 拦截。
