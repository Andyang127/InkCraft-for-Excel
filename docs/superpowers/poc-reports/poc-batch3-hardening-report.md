# Phase 0C · 出版级样式、零遮挡排版、动态联动、数据增减鲁棒性与三态任务窗格验收报告

- **版本**：`v0.1.0-poc3`（安装包：`installer/Output/InkCraft-Setup-0.1.0-poc3.exe`，`3,022,105` 字节）
- **开发分支**：`phase0c-engine-hardening`
- **基准计划**：[2026-12-25-phase0c-engine-hardening-and-ux.md](../plans/2026-12-25-phase0c-engine-hardening-and-ux.md)
- **脱敏基准工作簿**：[InkCraft_Benchmark.xlsx](../../../tests/fixtures/InkCraft_Benchmark.xlsx)

---

## 1. 全量自动化验证矩阵

| 验证维度 | 命令 | 实测结果 |
| :--- | :--- | :--- |
| C# 全量构建 + 双 `.xll` 打包 | `dotnet build InkCraft.sln -c Release` | **PASS**（0 警告 / 0 错误） |
| C# 单元测试（含 OOXML 审计 + 脏数据/排版/主题测试） | `dotnet test InkCraft.sln -c Release --no-build` | **PASS**（65/65 通过，失败 0） |
| WPS TypeScript 类型检查 | `npm --prefix src/InkCraft.Wps run typecheck` | **PASS**（`tsc --noEmit` 0 错误） |
| WPS 单元测试（含同构指纹/事务刷新/三态任务窗格/审查回归） | `npm --prefix src/InkCraft.Wps test` | **PASS**（15 文件，46/46 通过） |
| WPS 离线包构建 | `npm --prefix src/InkCraft.Wps run build` | **PASS**（`src/InkCraft.Wps/dist/` 完整产出） |
| 实机 Excel 2024 端到端动态增删行刷新 | `LiveRefreshE2E`（无头 COM） | **PASS**（建图 → +3 冲突扩行迁移 → 缩行清尾 → `IC-E011` 非破坏中止） |
| Win11 中文安装程序打包 | `ISCC.exe installer\InkCraft.iss` | **PASS**（UTF-8 BOM `EF BB BF`，`InkCraft-Setup-0.1.0-poc3.exe` 编译成功） |

---

## 2. 四大支柱落地清单

1. **出版级视觉精修（`ThemeRegistry` + 角色保护换肤器 v2）**：
   - 统一加载 `shared/rules/themes.json` 3 套色盲友好主题（`墨语蓝橙` / `学术 Okabe-Ito` / `商业灰阶高亮`）。
   - `RestyleChart` / `restyleWpsChart` 严格读取 `seriesRoles`，保护 `transparentSpacer`、`thresholdBand`、`referenceLine`、`labelHelper` 不被误改。
   - `BoxplotCalculator` / `boxplot.ts` 对 $Q_1 < 0$ 自动启用统一 `BaselineOffset` 偏移基线，根除负值箱体跨 0 轴错位。
2. **零遮挡智能排版（`CanvasLayoutEngine` + `AuxResizePlanner`）**：
   - `shared/rules/layout-presets.json` 内置 4 种画布预设（`标准报告 480×300`、`PPT 16:9 560×315`、`Word A4 双栏 360×240`、`仪表板紧凑卡 440×272`）。
   - 扫描 `UsedRange` 与已有图表外接矩形，自动落位零遮挡网格槽位；辅助区支持 `_InkCraft_Data` 独立表与同表安全右侧双轨托管。
3. **动态联动与数据增减鲁棒性（`DataSanitizer` + `DynamicRangeExpander` + `TransactionalAuxManager` + `ChartStatePreserver`）**：
   - 哑铃图（`=MAX(0, D-C)` / `=MAX(0, C-D)`）、子弹图（`=MAX(0, Med-Poor)` / `=MAX(0, Good-Med)`）、直方图（`COUNTIFS`）全面升级为 Excel 2016 & WPS 兼容实时公式。
   - FNV-1a 64-bit UTF-8 跨端一致内容指纹实现脏数据检测；扩行冲突自动原子迁移、缩行先重绑系列再清尾行、脏数据（`#N/A`/文本/空区/$n<2$）非破坏性中止、刷新全程保真用户手工位置与自定义标题。
4. **双端三态交互式侧边任务窗格（Excel WPF + WPS WebView）**：
   - **数据选区态**：支持直接基于选中的真实数据区选图类、选 3 套主题、选 4 种画布预设、选辅助区模式一键生成。
   - **墨语图表态**：支持检测源数据变更、一键无损刷新（自动适配增删行）、角色保护实时换肤与预设改尺寸。
   - **原生图表态**：实时执行 6 项出版规范自检（字体/标题/去噪/虚线网格/图例/刻度）并支持一键精修。

---

## 3. 全分支独立代码审查加固清单（4 Critical + 8 Important 已全量 TDD 闭环）

1. **刷新白名单与自引用防护（Critical #1）**：双端刷新引擎强制白名单校验（`bar_reverse`/`histogram`/`boxplot`/`mekko`/`rose`），并对 `sourceRange == auxRange` 的门禁样板图返回 `IC-E006` 拒绝破坏性改写。
2. **WPS 箱形图动态绑定对齐（Critical #2 & Important #7/#8）**：补齐 WPS `boxplot` 完整堆叠柱 + 自定义上下须误差线 + 均值/离群点散点叠加（全部正确扣除 `baselineOffset`），重绑前清空旧系列防残留，并在偏移非零时标注坐标轴偏移说明、透传计算器警告。
3. **仪表盘指针换肤保真（Critical #3）**：`RestyleChart` / `restyleWpsChart` 仅重绘 `pointer` 系列 `Points(2)` 指针切片，严保 `Points(1)`/`Points(3)` 透明切片不被染实。
4. **C#/TS 64-bit 指纹跨端严格同构（Critical #4）**：双端统一采用规范科学记数法（`0.############E+0` / `toExponential(12)` 去尾零）+ `-0 -> 0` 归一化 + 严格数值正则（拒收 `0x10` 与畸形千分位 `"1,2"`），共享夹具锁定跨端 16 位十六进制一致指纹 `4189f39725ec28b1`。
5. **事务回滚、合并单元格与宿主边界加固（Important #5/#6/#9/#10/#11/#12）**：原地覆盖失败快照回滚 + 缩列清理矩形 `TailColClearRect`；WPS `ListObjects` 占用检测；刷新前对扩行后 `newRect` 校验 `MergeCells`（`IC-E003`）；编辑态 `app.Ready` 与独立 `ChartSheet` 安全防误重置；探测窗口分层扩探（200→5000 行并封顶 `1048576`）；最小列数前置校验（`IC-E001`）与绑定失败自动回滚。
