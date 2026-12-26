# 墨语 · InkCraft — 100% `docs/` 全量规格闭环验收报告

- **分支**：`feat/spec-100-percent-closure`
- **日期**：2026-12-26
- **开源仓库**：`https://github.com/Andyang127/InkCraft-for-Excel`
- **结论**：对照 [docs](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/docs) 下全部 18 份规范与计划文档审计出的 **11 项缺口（P0 4 项 + P1 5 项 + P2 2 项）已 100% 全部清零落地并实机通过验收**。

---

## 一、11 项规格缺口 100% 闭环对照表

| # | 优先级 | 原缺口项 | 落地实现与源码证据 | 状态 |
| :-: | :-: | :--- | :--- | :-: |
| 1 | P0 | `THIRD-PARTY-NOTICES.txt`、文档冻结与 `README.md` 同步 | 生成 [THIRD-PARTY-NOTICES.txt](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/THIRD-PARTY-NOTICES.txt)（并打入安装包/绿包）；两份主文档状态冻结为 `冻结基线 v0.1.0`；全面升级 [README.md](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/README.md)；全仓 GitHub 地址统一为 `https://github.com/Andyang127/InkCraft-for-Excel`（无 `.git` 后缀）。 | ✅ |
| 2 | P0 | 性能红线 `IC-E007` 前置确认 | 在 Excel 与 WPS `CreateFromSelection` 读取 `.Value2` 之前校验 `rows > 10,000 || series > 20`，弹 WinUI 3 确认窗，取消立即返 `IC-E007` 零副作用（已覆盖单测断言 `valueRead === false`）。 | ✅ |
| 3 | P0 | 元数据三级降级持久化（§7.3） | 新增 [ExcelMetadataPersistence.cs](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Excel/Metadata/ExcelMetadataPersistence.cs) 实现 `ShapeRange.AlternativeText` → `Workbook.CustomXMLParts (urn:inkcraft:metadata:v1)` → `MetadataChunker` 分片隐藏名称 `_InkCraft_Meta_<id>_0..N`（记 `IC-E010`）三级容错读写，接入 `ExcelAuxAreaWriter`。 | ✅ |
| 4 | P0 | 华夫饼 `RangeVisual` 导出 & `ChartGroup` 拼接/批量双模式（§7.5） | 升级 Excel `OnExportImage`：选中图表组时弹 WinUI 3 选卡切换「按原网格拼接单图 / 批量导出至文件夹」；未选图表时自动定位 `_InkCraft_Range_*` 华夫饼区域走 `ExportRangeVisual`。 | ✅ |
| 5 | P1 | 17 款 `shared/schemas/*.json` 配置驱动三段式参数与二次编辑弹窗（§4.2 / §4.3） | 新增 17 份 `shared/schemas/<chartType>.json`（遵循 `x-ui-section` / `x-ui-control` / `x-ui-exclusiveGroup` / `x-ui-visibleWhen` 方言）、双端 `ChartSchemaCatalog`、Excel 无边框 [ChartParamDialog.xaml](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Excel/Dialogs/ChartParamDialog.xaml) 与 WPS [chart-params.html](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Wps/chart-params.html)，完整打通 SPC（I-MR/$3\sigma$/LCL截断0）、直方图（Scott/箱宽/箱数）、箱线图（`INC`/`EXC`）、玫瑰图（面积/半径）、仪表盘（3/5段）、面板图（折线/柱/面积 + 列数）及二次编辑/刷新/删除分流。 | ✅ |
| 6 | P1 | 黄金 6 项规范自检 + 规则 4 直接标注 + 规则 5 中文「万」缩放列 + 规则 6 快捷导出（§5.4） | 新增 [audit-rules.json](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/shared/rules/audit-rules.json)；升级双端 `ChartAudit` 对齐黄金 6 条（占位标题检测、数据墨水比、字体色彩、直接标注、大数 $\ge 10,000$ 减负、交付防变形）；新增 `ApplyDirectLabels`（拒绝面积图与 $>3$ 系列）；新增中文「万」`/10000` 缩放辅助列复制新图；双端工作台内置「一键直接标注」与「一键导出高清图片」按钮。 | ✅ |
| 7 | P1 | `ChartGroup` 整组单位减负（§5.4） | Excel `ApplyUnitScaleToGroup` 与 WPS `applyWpsUnitScaleToGroup` 按 `GroupId` 整组应用 K/M 格式并保存组级回滚快照。 | ✅ |
| 8 | P1 | 动态交互双入口与镜像重定向（§5.5） | `BindTable` 支持解析原生图表 `=SERIES(...)` 自动转超表并重绑；`CreateControlLinkedChart` 支持为已有图表直接追加下拉联动；`ApplyNaBreakMirror` 支持弹窗确认后同步将二维折线/散点图数据源重定向至非破坏性镜像列。 | ✅ |
| 9 | P1 | WPS 隐藏行 API 不可用显式降级警告（§5.6） | WPS `filterWpsHiddenRows` 在 `includeHiddenRows=false` 且宿主行隐藏属性不可读时显式输出 `IC-W001` 警告，绝不静默变更口径。 | ✅ |
| 10 | P2 | GitHub Actions CI/Release 工作流（§9.2） | 新增 [ci-and-release.yml](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/.github/workflows/ci-and-release.yml)，自动执行 `.NET 4.8` 构建、MSTest、WPS Typecheck/Build/Vitest、Inno Setup 编译、绿色 ZIP 打包与 `SHA256SUMS.txt` 产出。 | ✅ |
| 11 | P2 | 绿色免安装 ZIP 包与一键注册/反注册脚本（§9.2） | 新增 [build-portable-zip.ps1](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/tools/build-portable-zip.ps1)，内置 `register.cmd` / `unregister.cmd`、双位数 `.xll`、WPS 离线包、`InkCraft.InstallerCli.exe`、`LICENSE` 与 `THIRD-PARTY-NOTICES.txt`。 | ✅ |

---

## 二、最终全量验证与交付物

* **.NET Release 构建**：`0` 警告，`0` 错误；MSTest **100 / 100 通过**。
* **WPS TypeScript / Bundle / Vitest**：`0` 错误；Vitest **34 / 34 文件，107 / 107 用例通过**（含全部 34 个 WPS Ribbon `onAction` 严格 `this` 绑定沙箱测试）。
* **Excel 7 枚无边框 WinUI 3 WPF 弹窗渲染**：**7 / 7 渲染通过**（含新 `ChartParamDialog` `520×594`）。
* **实机 Excel 2024 COM（`16.0 Build 18526`）验证**：**6 / 6 全链路通过**（含 `ApplyNaBreakMirror` 镜像重定向）。
* **最终交付产物与校验和（`installer/Output/SHA256SUMS.txt`）**：
  * [InkCraft-Setup-0.1.0.exe](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/installer/Output/InkCraft-Setup-0.1.0.exe) — `SHA256: D204B72886A806F72CBD2A62E85C916EB8695BAF53B8FA945991819D44196F9D`
  * [InkCraft-Portable-0.1.0.zip](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/installer/Output/InkCraft-Portable-0.1.0.zip) — `SHA256: 0F896F93DCDA52DEFFAE17EFDDEE2FAE60CF6B6377E65DC9F62727F127E33884`
