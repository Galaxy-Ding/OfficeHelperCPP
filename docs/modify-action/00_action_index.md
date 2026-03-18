# OfficeHelperCPlusPlus 整改行动文档集（modify-action）

生成日期: 2026-03-17

## 1. 这套文档解决什么问题

`docs/modify` 目录下的文档主要是“替换调研结论/对比证据/验收口径”，其中大量内容指向“下游工程（OfficeIntegratedToolNew）如何替换到 OfficeHelperCPP”。

本目录 `docs/modify-action` 是把这些结论“反向落到本仓库（OfficeHelperCPlusPlus / OfficeHelperCpp）需要改什么代码、怎么改、如何测试与验收”的行动化版本，用于：

- 识别：哪些结论属于 **本仓库代码需要整改**（而不是下游工程适配）。
- 整理：将整改项收敛成可交付的 **需求/范围/架构/设计/任务/问题/测试/验收** 文档体系。
- 落地：后续开发、测试、验收以本目录文档为准，并保留与 `docs/modify` 的证据引用关系。

## 2. 核心结论（从 docs/modify 汇总）

以 2026-03-17 的调研证据为准（见 `docs/modify/18_final_acceptance_report_current.md`）：

- Excel：`extract-excel` 基础可用，但存在 sharedStrings/richText 拼接顺序导致表头文本异常的风险（影响列匹配）。此外，公式单元格在“无缓存值”的场景下无法对齐旧链路，需要公式计算能力补齐。
- Word：当前能力可证明“跨 run 文本替换 + 插图”的基础实现存在（WordRunner/Filler），但不覆盖 header/footer，且缺少书签/定位信息等面向真实报告链路的能力。
- PPTX：JSON 抽取链路可用；但 Slide 渲染导图（slide -> image）能力缺失，且下游目标要求去除 Office COM 依赖。

## 3. 文件清单（本目录）

- `01_code_change_extraction.md`: 从 `docs/modify` 提取“本仓库必须改代码”的条目，落到具体模块/文件与交付标准。
- `06_requirements.md`: 工程需求说明（面向 OfficeHelperCpp 的能力补齐）。
- `07_project_scope.md`: 项目范围（In/Out，阶段划分）。
- `08_system_architecture.md`: 系统架构（模块划分与数据流）。
- `09_detailed_design.md`: 详细技术设计（关键实现点与接口/数据结构建议）。
- `10_task_list.md`: 任务清单（可执行）。
- `11_issue_log.md`: 问题日志（含风险与缓解）。
- `12_test_plan.md`: 测试计划（回归口径与用例矩阵）。
- `13_acceptance_plan.md`: 验收计划（验收输入、方式、角色）。
- `14_acceptance_checklist.md`: 验收清单（可勾选）。
- `15_final_acceptance_report_template.md`: 最终验收报告模板。
- `18_final_acceptance_report_current.md`: 当前验收状态（基线，便于持续更新）。
- `19_development_modification_plan.md`: 开发整改实施方案（路线图）。
- `20_interface_spec.md`: 接口规范（CLI/JSON 契约，面向下游工程的稳定输出）。
- `21_knowledge_transfer.md`: 知识转移（如何复现、如何定位问题、如何交接）。
- `23_third_party_engine_evaluation.md`: 三方引擎选型与合规记录（公式/渲染）。

## 4. 上游证据（docs/modify）

本行动文档集引用但不复制以下关键证据：

- 结论与验收基线：`docs/modify/00_migration_research_conclusion.md`、`docs/modify/18_final_acceptance_report_current.md`
- 对比报告：`docs/modify/02_*.md`、`docs/modify/03_*.md`、`docs/modify/04_*.md`、`docs/modify/05_*.md`、`docs/modify/16_*.md`、`docs/modify/17_*.md`
- 产物：`docs/modify/artifacts/*`
