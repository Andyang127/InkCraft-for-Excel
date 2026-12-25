# Phase 0B · PoC 批次二（`PoC-8 + PoC-3 + PoC-2`）验证与门禁报告

- **版本**：`v0.1.0-poc2`（安装包：`installer/Output/InkCraft-Setup-0.1.0-poc2.exe`，`2,953,563` 字节）
- **开发分支**：`phase0b-poc-batch2`
- **基准规格**：[InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md)（`v0.1.0-draft-r7`）与 [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库 v1.0.md](../../Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md)（`v1.1`）
- **生成工作簿基准**：[InkCraft_Benchmark.xlsx](../../../tests/fixtures/InkCraft_Benchmark.xlsx)（由实机 Microsoft Excel 2024 COM 无头实测生成并保存）

---

## 1. 跨语言核心算法同构验证（C# `net48` vs TypeScript）

全部 8 组基准向量存放于 `shared/test-cases/*.json`（`histogram`、`boxplot`、`gauge`、`bullet`、`mekko`、`rose`、`waffle`、`panel`），由 MSTest（`InkCraft.Core.Tests`）与 Vitest（`InkCraft.Wps.Tests`）共同读取校验，数值精度容差 `< 1e-9`。

| 验证维度 | 命令 | 实测结果 |
| :--- | :--- | :--- |
| C# 全量构建 + 双 `.xll` 打包 | `dotnet build InkCraft.sln -c Release` | **PASS**（0 警告 / 0 错误，产出 `InkCraft-AddIn.xll` 与 `InkCraft-AddIn64.xll`） |
| C# 单元测试（含 8 组基准向量、Ribbon `imageMso` & OOXML 审计） | `dotnet test InkCraft.sln -c Release --no-build` | **PASS**（57/57 通过，失败 0，跳过 0） |
| WPS TypeScript 类型检查 | `npm --prefix src/InkCraft.Wps run typecheck` | **PASS**（`tsc --noEmit` 0 错误） |
| WPS 单元测试（含 8 组基准向量 + 批读写/降级探针 + 跨端回归） | `npm --prefix src/InkCraft.Wps test` | **PASS**（8 文件，27/27 通过） |
| WPS 离线包构建 | `npm --prefix src/InkCraft.Wps run build` | **PASS**（`src/InkCraft.Wps/dist/` 完整产出） |
| Win11 中文安装程序打包 | `ISCC.exe installer\InkCraft.iss` | **PASS**（UTF-8 BOM `EF BB BF`，`InkCraft-Setup-0.1.0-poc2.exe` 编译成功） |

---

## 2. 实机 Excel 2024 COM 全量实测与关键工程裁决

通过纯晚绑定 `IDispatch`（规避 Office/WPS 并存时的 PIA `TYPE_E_CANTLOADLIBRARY` 冲突）驱动本机 **Microsoft Excel 2024 x64** 依次执行 `Poc2StatsBuilder`、`Poc3PrimitivesBuilder`、`Poc8DerivedBuilder`，实测结果：

- **生成图表总数**：**12 个**（PoC-2：2 个；PoC-3：2 个；PoC-8：8 个，含 4 子图 Panel `ChartGroup`）+ 1 个 `_InkCraft_Data` 华夫饼 `RangeVisual`。
- **元数据与角色一致性**：`ValidMetadata = 12/12`，`SeriesCollection.Count == SeriesRoles.Count` 匹配率 **100%**。
- **Excel 2016 兼容 `COUNTIFS` 实时求值**：`PoC2_统计图验证` 工作表经 `CalculateFull()` 实算频数总和 = `10`（与 10 条原始样本完全吻合，零 `FREQUENCY()` 数组公式）。
- **华夫饼防污染落位**：写入独立 `_InkCraft_Data` 表（`RowHeight=18, ColumnWidth=2.6, NumberFormat=";;;"`, 条件格式 `<= 13`），注册命名区域 `_InkCraft_Range_IC_POC8_WAFFLE = _InkCraft_Data!$A$2:$J$11`。

### 实机 COM 与整分支 OOXML 深度审计捕获并闭环修复的关键缺陷

1. **水平子弹图组合限制与误差线枚举修正（重要裁决）**：实机 Excel 2024 COM 严格禁止 `xlBarStacked (58)` 与 `xlXYScatter (-4169)` 混排（抛出 `HRESULT: 0xB0D70194`）。已裁决并同步至双端构建器：目标竖线改由次轴 `xlBarClustered (57)`（`Overlap=100, GapWidth=180`）叠加 `xlY (1)` + `xlErrorBarTypeFixedValue (1)` 误差线（`FixedValue=0.01`, `EndStyle=xlCap`, `#D62728`, `2.5pt`）绘制，OOXML 审计确认 `chart6.xml` 为 `<c:errValType val="fixedVal"/>`；WPS 端 `ErrorBar` 抛错时自动启用红色边框兜底。
2. **南丁格尔玫瑰图稀疏标签截断修复**：`SetSourceData` 在首列前 44 行为空标签时会将 45 行误判为多行系列标题，导致第一扇区截断（仅绘 316/360 顶点）；双端改用显式 `SeriesCollection().NewSeries()` 绑定 `.Name`/`.XValues`/`.Values`，OOXML 审计确认 `chart8.xml` 4 个系列均为单单元格 `<c:tx>` 且 `ptCount="360"`。
3. **哑铃图多余默认 Y 误差线消除**：`xlXYScatter` 在 `ErrorBar(xlX, ...)` 前调用 `HasErrorBars = true` 会额外生成默认 `fixedVal=1` 的 Y 向误差线；移除前置开关后，OOXML 审计确认 `chart3.xml` 仅保留 1 组 `<c:errDir val="x"/>`。
4. **双端元数据信封与工作表转义对齐**：统一 WPS 写入 `<!--INKCRAFT:{...}-->`（与 Excel `MetadataEnvelope` 完全互通），对齐 `escapeSheetName` 无条件单引号转义；补齐辅助区 `HasFormula` + `ListObjects` + 表格行列边界防覆盖探测；脱敏清除 `InkCraft_Benchmark.xlsx` 中 Excel 自动保存的本机 `absPath`。
5. **边界数值与小样本防御**：`HistogramCalculator` / `histogram.ts` 增加 1000 箱上限拦截（防止极小 `binWidth` 整数溢出/死循环）与动态小数标签精度；`BoxplotCalculator` 无离群点时裁剪多余第 5 角色并对 `Q1 < 0` 发出 `IC-W001`；`PanelLayoutCalculator` 对常数 Y 自动扩展纵轴上下限防止 COM `MinimumScale == MaximumScale` 报错。

---

## 3. PoC 批次二范围门禁矩阵（Excel 实测 vs WPS 交互实机验收清单）

> **统一门禁红线（规格 §1.1, §10）**：下表任意单个 PoC-8 衍生图表若在 **Excel 或 WPS 任一端**出现严重渲染退化且无可靠降级方案，冻结 v0.1.0 前必须直接移除，并同步删减 §1.1 列明的 **6 处**关联项；绝不以朴素 N 点雷达图冒充南丁格尔玫瑰图。

| 批次项 | 图表 / 原语 | 关键实现方案 | Excel 2024 实机 COM | WPS 离线构建 & 单测 | WPS 实机视觉复核（待用户点击「探针验证」菜单验收） |
| :--- | :--- | :--- | :---: | :---: | :---: |
| **PoC-2** | 直方图 (Histogram) | `COUNTIFS` + 零间距传统柱形图 | **PASS**（实算和=10） | **PASS**（单次批写 Formula） | [ ] 确认 3 柱无缝拼接且修改样本值自动重算 |
| **PoC-2** | 箱形图 (Boxplot) | `QUARTILE.INC` 堆积柱 + 误差须线 + 均值/离群点散点 | **PASS**（5 系列对齐） | **PASS**（含误差线降级探针） | [ ] 确认底座透明、箱体居中、上下须与离群点可见 |
| **PoC-3** | 哑铃图（误差线 & 单元格标签） | 散点 + 区域引用水平误差线 + `msoChartFieldRange` | **PASS**（零报错） | **PASS**（异常自动降级 `referenceLine`） | [ ] 确认横向连线与区域名标签显示正常（或触发降级标志） |
| **PoC-3** | 条形逆序 & `K`/`M` 格式 | `ReversePlotOrder=True` + `NextToAxis` + `0.0,,"M"` | **PASS**（轴置顶生效） | **PASS**（断言 `TickLabelPosition=4`） | [ ] 确认数值轴位于顶部且显示 `M` 单位 |
| **PoC-8 #1** | 仪表盘 (Gauge) | 圆环半圆透明 + 次轴总和 200 指针饼图 (`270°`) | **PASS**（2 系列对齐） | **PASS**（0%/100% 居中已单测） | [ ] 确认指针指向 74 分且下半圆完全隐藏 |
| **PoC-8 #2** | 子弹图 (Bullet) | 堆积灰阶条形 + 次轴窄条形 + 次轴误差线 `xlCap` 红标 | **PASS**（5 系列对齐） | **PASS**（同步裁决方案） | [ ] 确认灰阶背景、深色实际条与红色目标竖标对齐 |
| **PoC-8 #3** | 不等宽柱 (Mekko) | 最大余数法 100 行堆积面积图（单次批写） | **PASS**（3 系列对齐） | **PASS**（单次 101 行批写） | [ ] 确认 3 列不同宽度与高度呈阶梯块状无串色 |
| **PoC-8 #4** | 南丁格尔玫瑰图 (Rose) | 360 顶点 `xlRadarFilled`（零半径隔断 + 面积开方） | **PASS**（4 系列对齐） | **PASS**（360 顶点同构） | [ ] 确认呈平滑圆弧扇面而非 4 边形尖角雷达 |
| **PoC-8 #5** | 华夫饼图 (Waffle) | `_InkCraft_Data` 10×10 单元格条件格式 `<= 13` | **PASS**（命名区域生效） | **PASS**（独立表落位校验） | [ ] 确认 10×10 方格左下起亮 13 格且不污染原表行高 |
| **PoC-8 #6** | 面板小多图 (Panel) | 2×2 `ChartGroup` 共享 `groupId` 与统一 Y 轴上下限 | **PASS**（4 子图同轴） | **PASS**（4 子图同构） | [ ] 确认 4 幅子图网格整齐、纵轴范围统一 |

---

## 4. 本机交互复核指引（升级安装与双端一键验证）

1. 关闭 Excel 与 WPS 后运行 `installer/Output/InkCraft-Setup-0.1.0-poc2.exe`（可同时验证从 `0.1.0-poc1` 升级至 `0.1.0-poc2` 的中文向导体验）。
2. 分别打开 **Excel** 与 **WPS 表格**，在顶部 **「墨语」** 选项卡的 **「探针验证」** 下拉菜单依次点击：
   - **PoC-2 统计图**
   - **PoC-3 误差格式**
   - **PoC-8 衍生门禁**
3. 对照第 3 节勾选 WPS 视觉复核项；若 6 项衍生图在 WPS 中均达到清晰可读标准，即可冻结 v0.1.0 完整图表范围并推进 Phase 1（M1 生产内核与规范自检面板）。
