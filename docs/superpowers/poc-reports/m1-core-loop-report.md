# Phase 1 · M1 核心闭环验收报告（`v0.1.0-m1`）

- **版本**：`v0.1.0-m1`（Win11 中文离线安装包：`installer/Output/InkCraft-Setup-0.1.0-m1.exe`）
- **开发分支**：`phase1-m1-core-loop`
- **实现计划**：[2026-12-25-phase1-m1-core-charts-and-icons.md](../plans/2026-12-25-phase1-m1-core-charts-and-icons.md)
- **脱敏基准工作簿**：[InkCraft_Benchmark.xlsx](../../../tests/fixtures/InkCraft_Benchmark.xlsx)（新增 `M1_核心闭环验证` 工作表，共 7 张 M1 实机图表）

---

## 1. 全量自动化与实机验证矩阵

| 验证维度 | 命令 / 实机探针 | 实测结果 |
| :--- | :--- | :--- |
| C# 全量 Release 构建 + 双 `.xll` 打包 | `dotnet build InkCraft.sln -c Release --no-restore` | **PASS**（0 警告 / 0 错误，18 枚图标已嵌入 `.xll`） |
| C# 单元测试（含 M1 统计/衍生算法、LRU、EMF、设置、OOXML） | `dotnet test InkCraft.sln -c Release --no-build` | **PASS**（77 / 77 通过，失败 0） |
| WPS TypeScript 类型检查 | `npm --prefix src/InkCraft.Wps run typecheck` | **PASS**（`tsc --noEmit` 0 错误） |
| WPS 单元测试（含 M1 算法同构、9 图引擎、回滚、导出、图标校验） | `npm --prefix src/InkCraft.Wps test` | **PASS**（22 文件，60 / 60 通过） |
| WPS 离线包构建（含 18 枚 Ribbon 图标） | `npm --prefix src/InkCraft.Wps run build` | **PASS**（`dist/assets/icons/*.png` 完整产出） |
| **实机 Excel 2024 M1 建图 + PoC-4 EMF/300 DPI PNG 导出** | `LiveM1Runner`（无头 COM） | **PASS**（7 图生成；图框 `480×300` 零缩放；EMF `75,088` 字节；PNG 精确 `2000×1250 px`；剪贴板原文 `INKCRAFT_CLIPBOARD_CANARY` 完整还原；K 单位减负与回滚通过） |
| Win11 中文安装程序打包（含 `inkcraft.ico`） | `ISCC.exe installer\InkCraft.iss` | **PASS**（UTF-8 BOM `EF BB BF`，`InkCraft-Setup-0.1.0-m1.exe` 编译成功） |

---

## 2. M1 核心交付清单

1. **全量 M1 统计与高频衍生图表（9 图双端同构 + 动态刷新）**：
   - **统计图表（4 项）**：排列图（Pareto，含大小写合并、“其他”强制置右、0–100% 次轴与 80% 虚线）、控制图（SPC I 图 + 可选 MR 移动极差副图 `ChartGroup`，锁定 GB/T 4091 常量 $E_2=2.660, D_3=0, D_4=3.267$ + 3σ 模式）、直方图（`COUNTIFS` 跳过表头行）、箱形图（支持负值偏移与离群点）。
   - **高频衍生图（5 项）**：甘特图（透明占位 + 逆序分类 + 工期校验）、哑铃图（实时 `=MAX(0,...)` 误差线 + 换肤保真 `sPre` 空心圆环）、旋风图（`Overlap=100%` + `0;0;0` 去负号 + 分类贴左）、四象限图（均值/中位数十字基准线）、棒棒糖图（0 基线垂直杆 + `labelHelper`）。
2. **规范校验与无损回滚**：
   - 接入 `shared/rules/number-formats.json` 实现无损自定义单位减负（`K` = `0.0,"K"`，`M` = `0.0,,"M"`，拒绝纯格式“万”与华夫饼 `RangeVisual`）。
   - 落地 20 槽位跨表隔离组级 LRU 样式回滚快照（`StyleSnapshotStore` + `ExcelStyleRollbackManager` / `wpsStyleRollbackManager`）。
3. **高清与矢量导出管线（PoC-4 + M1）**：
   - Excel 端通过 `CopyPicture(xlScreen, xlPicture)` → Win32 `CF_ENHMETAFILE` → 无损 `.emf` 或 GDI+ 150/300/600 DPI `.png`（含剪贴板重试保护与 `ChartGroup` 拼接/批量导出），严禁缩放图框；WPS 端诚实标注 96 DPI 原生上限。
4. **本地设置、滚动日志与品牌图标资产**：
   - 原子读写 `%LOCALAPPDATA%\InkCraft\settings.json` 与 2 MB × 3 份滚动脱敏日志 `%LOCALAPPDATA%\InkCraft\logs\inkcraft.log` + WPF 高 DPI 设置弹窗 + WPS `FileSystem`/`localStorage` 双级降级。
   - 生成多分辨率品牌图标 `shared/assets/inkcraft.ico`（16/32/48/256 px）及 18 枚 32×32 PNG Ribbon 按钮图标，正式激活 `activeMilestone: "M1"`（4 大分组全量挂接图标，隐藏未开放 M2/M3 入口）。
