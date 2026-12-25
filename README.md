# 墨语 · InkCraft

> 墨语 · InkCraft｜Excel (2016–365) & WPS 表格专业图表增强工具集

纯本地离线运行 · 零联网请求 · 零数据上传 · MIT 开源。

## 文档索引

* [工程规格说明书（v0.1.0-draft-r7）](./docs/InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md)
* [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库（v1.1）](./docs/Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md)
* [Phase 0 实施计划](./docs/superpowers/plans/2026-12-25-phase0-bootstrap-and-poc-batch1.md)
* [PoC 批次一验证报告](./docs/superpowers/poc-reports/poc-batch1-report.md)

## 仓库结构

* `shared/` — 跨端共享规范（配色主题、数字格式、Ribbon 配置、全量选型决策树、基准测试集）
* `src/InkCraft.Core/` — C# (`.NET Framework 4.8`) 纯算法与事务核心库
* `src/InkCraft.Excel/` — Excel-DNA (`.xll` x86/x64) + WPF 加载项
* `src/InkCraft.Wps/` — TypeScript + WPS JSAPI 加载项
* `installer/` — Inno Setup 6 Unicode 免管理员安装包与安装事务 CLI
* `tests/` — MSTest (`InkCraft.Core.Tests`) 与 Vitest (`InkCraft.Wps.Tests`) 单元测试
