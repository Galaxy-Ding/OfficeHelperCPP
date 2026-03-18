# 从 docs/modify 提取的“本仓库需要改代码”清单（可执行版）

生成日期: 2026-03-17

本文件的目标是回答两件事：

1. `docs/modify/*.md` 里哪些内容属于 **OfficeHelperCPlusPlus（本仓库）** 必须整改的代码点。
2. 每个整改点对应到 **本仓库模块/文件**，以及验收/回归口径。

## 0.1 源文档分类速览（23 份）

说明：这里的“是否需要改代码”指是否要求 **本仓库 OfficeHelperCpp** 新增/修复能力；纯结论/计划类文档不计入“改代码点”，但会作为验收口径输入。

- `00_migration_research_conclusion.md`：结论汇总（输入来源，间接影响改代码点）。
- `01_probe_generated_index.md`：对比报告索引（证据索引，间接影响）。
- `02_excel_read_dataflow_comparison.md`：触发 sharedStrings 顺序缺陷（改代码：CHG-EXCEL-001）。
- `03_excel_write_dataflow_comparison.md`：写回语义对齐要求（可能需改代码：json2excel 语义/类型策略）。
- `04_word_write_dataflow_comparison.md`：Word header/footer 不覆盖（改代码：CHG-WORD-001）。
- `05_excel_module_detail_dataflow_comparison.md`：公式缺失导致阻断（改代码：CHG-EXCEL-002）。
- `06_requirements.md`：约束与验收口径（计划/约束输入）。
- `07_project_scope.md`：范围（计划/约束输入）。
- `08_system_architecture.md`：架构（计划/约束输入）。
- `09_detailed_design.md`：设计（计划/约束输入）。
- `10_task_list.md`：任务（计划/约束输入）。
- `11_issue_log.md`：问题日志（计划/约束输入）。
- `12_test_plan.md`：测试计划（计划/约束输入）。
- `13_acceptance_plan.md`：验收计划（计划/约束输入）。
- `14_acceptance_checklist.md`：验收清单（计划/约束输入）。
- `15_final_acceptance_report_template.md`：验收报告模板（计划/约束输入）。
- `16_word_template_fill_dataflow_comparison.md`：WordRunner demo 与真实链路差距（改代码：CHG-WORD-001）。
- `17_pptx_replacement_research.md`：PPTX 渲染去 COM 缺口（改代码：CHG-PPTX-001）。
- `18_final_acceptance_report_current.md`：当前“不通过”基线（验收输入）。
- `19_development_modification_plan.md`：实施方案（计划/约束输入）。
- `20_interface_spec.md`：接口契约（改代码：CHG-GEN-001 与各功能契约固化）。
- `21_knowledge_transfer.md`：交接（间接影响）。
- `22_project_summary_report_current.md`：项目总结（间接影响）。
- `23_third_party_engine_evaluation.md`：三方引擎选型（改代码：CHG-EXCEL-002、CHG-PPTX-001 的前置决策与合规）。

## 0. 约定与边界

- 本仓库核心代码位于：`OfficeHelperCpp/`
- 主要交付形态：`OfficeHelperCppDemo.exe`（CLI）与静态库/API（见 `OfficeHelperCpp/include/api/*`）
- 下游工程（调研文档里出现的 OfficeIntegratedToolNew）不在本仓库，本文件只落“本仓库该补齐什么能力”。

## 1. Excel（XLSX）

### CHG-EXCEL-001 修复 sharedStrings/richText 拼接顺序导致的文本异常

来源证据：

- `docs/modify/02_excel_read_dataflow_comparison.md` 关键发现：表头 `立项编码` 在 canonical 中异常为 `项编码立`，会导致列误匹配。
- `docs/modify/11_issue_log.md` ISSUE-EXCEL-001。

本仓库落点（高置信）：

- [excel_reader.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/api/excel_reader.cpp) 中 `ParseSharedStrings(...)` 使用栈 DFS（LIFO）遍历 XML 子节点，`w:t` 文本拼接顺序可能被反转，导致 richText/run 场景下字符序列错乱。

整改目标：

- `extract-excel --profile semantic_l1` 输出的 canonical JSON 中，sharedStrings 解引用后的 `cell.value` 必须稳定、按文档顺序拼接。

回归/验收：

- 保持 `docs/modify/02_excel_read_dataflow_comparison.md` 对应样例 diff=0。
- 新增/补齐单测：含 `<si><r><t>...</t></r>...</si>` 的 sharedStrings richText 顺序验证（建议放到 `OfficeHelperCpp/tests/unit`）。

---

### CHG-EXCEL-002 公式单元格结果缺失：输出缓存值 +（可选）提供公式计算能力

来源证据：

- `docs/modify/05_excel_module_detail_dataflow_comparison.md`：公式单元格只见 `f` 无 `v/value`，导致模组明细计算 diff 大量不一致。
- `docs/modify/11_issue_log.md` ISSUE-EXCEL-002。

本仓库现状（从代码确认）：

- [excel_reader.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/api/excel_reader.cpp) 已解析 `<f>` 与 `<v>`，并写入 `cell["f"]`、`cell["v"]`；但当 XLSX 中确实不存在 `<v>`（未计算/未缓存）时，canonical 无法凭空给出结果。

整改目标（分两层交付，必须明确验收口径）：

1. **缓存值补齐**：当 `<v>` 存在时，保证 canonical/compat 输出能稳定暴露结果（并在接口文档里明确 `v/value` 的语义）。
2. **公式计算补齐（阻断项）**：当 `<v>` 不存在时，提供不依赖 Office/COM 的公式计算能力，使 `docs/modify/05_excel_module_detail_dataflow_comparison.md` 可达 diff=0。

设计/实现选项（需在 `23_third_party_engine_evaluation.md` 留档并锁定）：

- A. 在本仓库引入 C++ 可分发的公式引擎库（优先）；
- B. 引入外部可分发进程作为公式引擎（例如 sidecar），由 CLI/库封装统一调用；
- C. 受限解释器：仅覆盖当前模板集合用到的公式语法与函数集（工程化成本可控，但需要维护覆盖清单）。

回归/验收：

- `docs/modify/05_excel_module_detail_dataflow_comparison.md` diff=0 为硬门槛（若目标为“全量替换”）。

## 2. Word（DOCX）

### CHG-WORD-001 从“固定 demo”升级为“可配置、可覆盖真实模板链路”的模板填充能力

来源证据：

- `docs/modify/16_word_template_fill_dataflow_comparison.md` 结论：WordRunner demo 不能覆盖真实链路（header/footer、字段集配置、书签定位等）。
- `docs/modify/11_issue_log.md` ISSUE-WORD-001。

本仓库落点（明确存在现成 demo，但能力边界与调研结论一致）：

- [word_template_filler.hpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/include/api/word_template_filler.hpp) / [word_template_filler.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/api/word_template_filler.cpp)
  - 目前是“固定占位符集合（Version/Name/Action/ImgDevFrontlooking）+ 固定处理范围（document.xml）+ 随机替换值”的验证程序。
- [word_runner_main.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/word_runner_main.cpp)
  - 以配置文件驱动 `word_to_json/json_to_word/word_fill_test`，但 `word_fill_test` 仍是固定 demo。

整改目标（面向“下游真实工程可用”）：

- 支持按“业务字段集（key->value）”配置替换，而不是固定 demo。
- 覆盖 docx parts：至少 `word/document.xml` + `word/header*.xml` + `word/footer*.xml`。
- 支持跨 run 替换并保持样式（当前 demo 的 ReplaceRangeAcrossTextNodes 思路可复用）。
- 支持图片插入与关系更新（当前 demo 已包含关系与 media part 的基础写入逻辑，可扩展为通用能力）。
- 支持（可选但在调研结论里属于阻断项）书签插入/定位信息输出，用于“替换报告截图定位”链路。

回归/验收：

- 以 `docs/modify/16_word_template_fill_dataflow_comparison.md` 的 GAP 清零为验收目标（至少 header/footer 不再残留占位符）。

## 3. PowerPoint（PPTX）

### CHG-PPTX-001 增加 Slide 渲染导图能力（slide -> image），且不得依赖 Office/COM

来源证据：

- `docs/modify/17_pptx_replacement_research.md`：JSON 抽取已落地，但渲染仍依赖 COM；OfficeHelperCPP CLI 未暴露渲染接口。
- `docs/modify/11_issue_log.md` ISSUE-PPTX-001。

本仓库落点：

- [demo_main.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/demo_main.cpp) CLI 当前命令集中未包含“pptx render to image”模式。
- `OfficeHelperCpp/include/api/powerpoint_reader.hpp`/`powerpoint_writer.hpp` 当前面向 JSON 抽取与写回，不包含渲染输出接口。

整改目标：

- CLI 新增渲染模式（示例：`--mode render-pptx --input <pptx> --output <dir>`），输出每页 slide 的 PNG/JPG + 元信息（尺寸/DPI/耗时/错误）。
- 方案不得依赖 Office/COM；允许引入非 COM 三方渲染引擎，但需合规留档并锁定版本（见 NFR-006）。

回归/验收：

- 新增渲染对比报告与 artifacts（对应 `docs/modify/01_probe_generated_index.md` 预留的 `25_pptx_render_dataflow_comparison.md` 思路），并在验收清单中可勾选通过。

## 4. 通用工程化（CLI/接口/可观测）

### CHG-GEN-001 CLI 输出契约与错误可诊断性固化

来源证据：

- `docs/modify/20_interface_spec.md`：CLI/JSON 契约与 stdout/stderr 落盘要求。
- `docs/modify/11_issue_log.md` ISSUE-ENV-002（PowerShell stdout 重定向编码风险）。

本仓库落点：

- [demo_main.cpp](/D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/OfficeHelperCpp/src/demo_main.cpp) 已在 help 中提示 `--stdout` 风险，但需要在接口文档与实现层进一步固化“输出/错误/日志/产物路径”的约束。

整改目标：

- 下游使用统一以 `--output` 写文件为主，stdout 仅作为可选能力；错误时给出可定位信息（参数、工作目录、输入输出路径、耗时、失败原因）。
- JSON schema 版本化并在输出中明确标识（format_version）。
