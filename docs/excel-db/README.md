# Excel <-> JSON 无损双向转换系统（文档集）

本文档集用于指导并约束“Excel 与 JSON 无损双向转换系统”的需求、范围、架构、详细设计、测试与验收，并驱动工程实现迭代。

截至 2026-03-13：工程已在 `OfficeHelperCpp` 中落地 M3 最小链路（Excel -> ExcelJsonV0 -> Excel + L1 校验），并提供 CLI 与单元测试（详见 [00-sdlc-status.md](./00-sdlc-status.md) 与 [10-user-manual.md](./10-user-manual.md)）。

## 目标（摘要）

- Excel（`.xlsx/.xls`）-> JSON：将工作簿中**数据、格式、结构元素**完整抽取为可读、可编辑的 JSON 表达。
- JSON -> Excel：在不破坏未修改内容的前提下，将 JSON 变更**精准回写**并导出，做到与原文件一致（“无损”）。

> 说明：对 `.xlsx/.xlsm`（OOXML 包）可通过“包级复制 + 定点补丁”实现工程上可验证的无损回环；对 `.xls`（BIFF 二进制）要达到相同级别无损与可编辑性风险极高，范围与验收在 [02-scope.md](./02-scope.md) 中明确。

## 文档索引

- [00-sdlc-status.md](./00-sdlc-status.md)：SDLC 阶段状态与阶段总结（持续更新）
- [01-requirements.md](./01-requirements.md)：需求报告
- [02-scope.md](./02-scope.md)：范围说明书（边界、交付物、验收标准）
- [03-architecture.md](./03-architecture.md)：系统架构设计文档
- [04-detailed-design.md](./04-detailed-design.md)：详细设计文档（JSON 结构、映射、算法）
- [05-wbs.md](./05-wbs.md)：任务清单（WBS）
- [06-issue-log.md](./06-issue-log.md)：问题日志（含参考资源链接）
- [07-test-plan.md](./07-test-plan.md)：测试计划与用例设计
- [08-acceptance-report.md](./08-acceptance-report.md)：验收报告模板
- [09-project-summary.md](./09-project-summary.md)：项目总结报告模板
- [10-user-manual.md](./10-user-manual.md)：使用手册（M3 最小链路已落地，持续补全）

## JSON Schema

- [schema/excel-json.schema.json](./schema/excel-json.schema.json)：Excel JSON 格式校验 Schema（Draft 2020-12）

## 工程入口（代码）

- C++ API：
  - `OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(...)`
  - `OfficeHelper::OfficeHelperWrapper::WriteExcelFromJson(...)`
  - `OfficeHelper::OfficeHelperWrapper::VerifyExcelRoundtripL1(...)`
- CLI：
  - `OfficeHelperCppDemo --mode excel2json ...`
  - `OfficeHelperCppDemo --mode json2excel ...`
  - `OfficeHelperCppDemo --mode verify-excel ...`
  - ExcelJsonV0 存储模式：`--storage inline|sidecar --sidecar-dir <dir>`
