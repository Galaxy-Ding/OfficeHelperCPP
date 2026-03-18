# 验收计划（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 1. 验收目标

- 核心业务链路在替换后可用，且关键输出与旧实现一致。
- 对阻断项（公式/书签/渲染）形成明确处理结论：纳入实现并通过验收，或明确不在范围并达成一致。

补充约束（2026-03-17 决策）:
- DR-001: 不允许混合方案，因此阻断项 **必须纳入实现并通过验收**。
- DR-002: 去 COM 是硬门槛，因此 PPTX 渲染/截图链路不得依赖 Office/COM。

## 2. 验收输入

- 需求文档: `06_requirements.md`
- 调研结论: `00_migration_research_conclusion.md`
- 对比报告（证据）:
  - `02_excel_read_dataflow_comparison.md`
  - `03_excel_write_dataflow_comparison.md`
  - `04_word_write_dataflow_comparison.md`
  - `05_excel_module_detail_dataflow_comparison.md`
  - `16_word_template_fill_dataflow_comparison.md`
  - `17_pptx_replacement_research.md`
- 产物目录: `docs/modify/artifacts/*`
- 验收报告:
  - 当前调研结论版: `18_final_acceptance_report_current.md`

## 3. 验收方式

- 以“样例输入 + probe 重跑 + diff=0”为硬门槛。
- 对 OfficeHelperCPP 外部进程调用进行失败注入测试（路径不存在、输出目录不可写、输入损坏），验证错误信息与日志可定位。

## 4. 验收角色

- 需求方（业务负责人）：确认输出一致性与范围取舍。
- 开发负责人：确认实现满足需求与可维护。
- 测试/QA：执行 probe 与回归用例。
