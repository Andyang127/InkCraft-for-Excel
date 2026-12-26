# 墨语 · InkCraft — 100% 规格书闭环补齐实施计划（方案 A：P0 + P1 + P2 全量收口）

- **日期**：2026-12-26
- **分支**：`feat/spec-100-percent-closure`（自 `main` `f8167ce` 切出）
- **目标**：逐条清零全项目审计发现的 11 项缺口（P0 4 项 + P1 5 项 + P2 2 项），实现与 `docs/` 下全部 18 份文档 100% 一致。

## 批次划分与交付物

### Batch 1：合规清单与共享规范补全（#1 合规、#5 Schema、#6 审计规则）
1. `THIRD-PARTY-NOTICES.txt`：完整核对 Excel-DNA (zlib)、Newtonsoft.Json (MIT)、esbuild (MIT)、TypeScript (Apache-2.0)、Vitest (MIT)、Inno Setup (BSD-like) 等全部依赖许可证。
2. `shared/rules/audit-rules.json`：黄金 6 项规范单一数据源（默认占位标题词库、数据墨水比、主题色板、直接标注适用图类与系列上限 `<= 3`、大数缩写阈值 `>= 10000` 及中文「万」缩放辅助列、交付防变形导出入口）。
3. `shared/schemas/chart-params-schemas.json` + 17 款独立 `<chartType>.json`（遵循 `x-ui-section` / `x-ui-control` / `x-ui-exclusiveGroup` / `x-ui-visibleWhen` 方言），并实现双端 `ChartSchemaCatalog`（C# & TS）+ 单元测试。

### Batch 2：核心红线、降级载体、导出双模式、黄金 6 项与组级减负（#2, #3, #4, #6, #7, #9）
1. **#2 (`IC-E007`)**：双端建图前置拦截（`rows > 10000 || cols > 20` 在读值前弹确认窗，取消返 `IC-E007` 零副作用）。
2. **#3 (元数据降级载体 §7.3)**：`ExcelMetadataPersistence.cs` 实现 `ShapeRange.AlternativeText` → `Workbook.CustomXMLParts (urn:inkcraft:metadata:v1)` → `MetadataChunker` 分片隐藏定义名称 `_InkCraft_Meta_<id>_0..N`（记 `IC-E010`）三级容错读写。
3. **#4 (华夫饼与图表组双模式导出 §7.5)**：Excel `OnExportImage` 支持识别 `_InkCraft_Range_*` 走 `ExportRangeVisual`；识别 `ChartGroup` 弹 WinUI 3 选卡切换「按布局拼接单图 / 批量导出至文件夹」。
4. **#6 (黄金 6 项规范自检 + 直接标注 + 中文「万」缩放列 + 快捷导出 §5.4)**：升级 `ExcelChartAudit` / `wpsChartAudit` 对齐 `audit-rules.json` 黄金 6 条，新增「一键直接标注（非辅助系列 ≤ 3）」与中文「万」缩放辅助列复制新图，并在双端 TaskPane 加入快捷导出入口。
5. **#7 (`ChartGroup` 整组单位减负 §5.4)**：Excel & WPS `OnUnitScale` 支持按 `GroupId` 整组应用 K/M 并按组保存撤销快照。
6. **#9 (WPS 隐藏行降级显式提示 §5.6)**：WPS `includeHiddenRows=false` 若无法读取行隐藏属性，显式输出 `IC-W001` 警告。

### Batch 3：Schema 驱动三段式参数/二次编辑弹窗 + 动态交互双入口（#5, #8）
1. **#5 (三段式配置驱动参数弹窗 + 二次编辑 §4.2 / §4.3)**：
   - 扩展双端 `CreateChartRequest` 与图表绑定器，完整贯通 SPC（模式 A/B、LCL 截断 0、附加 MR）、箱线图（`INC`/`EXC`）、直方图（Scott/箱宽/箱数）、玫瑰图（面积/半径比例）、仪表盘（3/5 段）、面板图（折线/柱/面积 + 列数）、阶梯图（`hv`/`vh`）。
   - Excel 新增无边框 WinUI 3 `ChartParamDialog.xaml(.cs)`；WPS 新增 `chart-params.html` + `src/chartParams.ts`（接入 `build.mjs` + `PluginStorage` IPC），默认参数可直接点「确定」出图；选中同类受控图表时自动进入「二次编辑 / 刷新 / 新建 / 删除」分流模式。
2. **#8 (动态交互进阶双入口 §5.5)**：
   - `绑定超表` 第二入口：选中已有普通图表时解析 `=SERIES()` 源区转 `ListObject` 并重绑图表；
   - `控件联动` 第二入口：选中已有图表时在其旁追加下拉控制单元格与 `INDEX+MATCH` 代理区并重绑原图；
   - `空值断点` 增强：镜像列生成后弹窗询问是否立即重定向当前折线/散点图至镜像列，并在 Excel 2019+/365 尝试启用 `#N/A` 空距显示。

### Batch 4：CI/CD、绿色免安装 ZIP、文档冻结与最终 `v0.1.0` 重打包（#1, #10, #11）
1. `.github/workflows/ci-and-release.yml`：Windows 全自动构建、单测、Inno Setup 安装包与绿色 ZIP + `SHA256SUMS.txt`。
2. `tools/build-portable-zip.ps1`：一键产出 `installer/Output/InkCraft-Portable-0.1.0.zip`（含 `register.cmd` / `unregister.cmd`、`InkCraft.InstallerCli.exe`、双位数 `.xll`、WPS 离线包、`THIRD-PARTY-NOTICES.txt`）。
3. 冻结 `docs/` 两份主文档头部状态为「冻结基线 v0.1.0」，全面更新 `README.md`。
4. 全量测试 + 实机 Excel 2024 COM 验收 + 无边框 WPF 7 窗体渲染审计 + 重编 `InkCraft-Setup-0.1.0.exe` 与 `InkCraft-Portable-0.1.0.zip` + 归档最终全项审计报告。
