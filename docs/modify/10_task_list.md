# 任务清单（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 阶段 1（建议优先做，低风险）

0. 决策确认（开工门槛）
   - 确认 DR-001/DR-002（见 `06_requirements.md`）
   - 输出: 范围/验收口径签字版本（更新 `07_project_scope.md`、`13_acceptance_plan.md`、`14_acceptance_checklist.md`）

1. Excel 方案总表读取替换
   - 实现 `OfficeHelperCPPExcelProjectListReader`（canonical -> projectList）
   - 补齐表头异常处理（`立项编码` -> `项编码立` 等）与列匹配防误命中
   - 替换 `ExcelCacheService` 的内部加载实现
   - 回归: `02_excel_read_dataflow_comparison.md` diff=0

2. Excel Task1 写回替换
   - 实现 ops 生成器（空值跳过、number/date 类型推断）
   - 以 `json2excel` 替换 `ClosedXmlExcelProcessor.UpdateExcelFromMappedData`
   - 回归: `03_excel_write_dataflow_comparison.md` diff=0

3. CI/回归体系
   - 将 probe 用例固化成可重复运行脚本/命令（至少本地可复现）
   - 引入 golden artifacts（diff 为验收依据）
   - 要求: probe 失败时 stdout/stderr 必须落盘到 `docs/modify/artifacts/*`

## 阶段 2（阻断项解决）

4. Excel 模组明细公式计算方案决策与落地
   - 评估：OfficeHelperCPP 扩展公式计算 vs 引入第三方公式引擎 vs 受限公式解释器（DR-003，需合规）
   - 原型验证: 针对 `E26/E27/...` 等典型公式单元格跑通
   - 回归: `05_excel_module_detail_dataflow_comparison.md` diff=0

5. Word 能力补齐
   - 约束: 不允许保留 OpenXML 旧链路（DR-001）
   - 输出: 定义 operations 与 JSON schema，补齐 header/footer、bookmark、image、跨 run
   - 回归: `16_word_template_fill_dataflow_comparison.md` GAP 清零

## 阶段 3（可选，高成本）

6. PPTX 渲染导图替换 COM
   - 约束: 去 COM 是硬门槛（DR-002），因此该任务不再是“可选”，必须完成
   - 技术路线评审与 PoC
   - 允许: 引入第三方渲染引擎（DR-003，需合规）
   - 性能与兼容性验证
   - 输出: 新增渲染对比报告与 artifacts（纳入 `01_probe_generated_index.md`）

## 文档交付（贯穿全程）

7. 接口与约定固化
   - 输出: `20_interface_spec.md`（CLI 调用、JSON schema、错误约定、文件约定）

8. 知识转移与交接
   - 输出: `21_knowledge_transfer.md`

9. 项目总结
   - 输出: `22_project_summary_report_current.md`（调研结论版），实施完成后更新为最终总结
