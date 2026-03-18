# 开发改造实施方案（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17
文档定位: 从“调研结论”走向“可交付改造”的实施说明书（面向开发/测试/验收）。

## 1. 背景与目标

- 背景: 当前工程的 Office 处理链路同时依赖 ClosedXML/OpenXML/Office COM；目标是引入 `OfficeHelperCPP`（优先以 CLI 形式 `OfficeHelperCppDemo.exe`）逐步替换并建立可复现的验收证据链。
- 总目标: 在不依赖安装 Office 的前提下，覆盖 `xlsx/docx/pptx` 的关键读写链路，并保证“关键数据流输出与旧实现一致”。

调研与证据入口:
- 调研结论总报告: `00_migration_research_conclusion.md`
- 当前验收结论（调研结论版）: `18_final_acceptance_report_current.md`
- 证据目录: `docs/modify/artifacts/*`

## 2. 当前能力结论（以 2026-03-17 为准）

通过（样例 diff=0）:
- Excel 方案总表读取（canonical -> projectList）：`02_excel_read_dataflow_comparison.md`
- Excel Task1 模板写回（ops -> json2excel）：`03_excel_write_dataflow_comparison.md`
- PPTX -> JSON 抽取：`17_pptx_replacement_research.md`

阻断项（当前无法“完全替换”）:
- Excel 模组明细依赖公式重算：`05_excel_module_detail_dataflow_comparison.md`
- Word 真正模板填充对齐（header/footer/字段集配置/书签链路）：`04_word_write_dataflow_comparison.md`、`16_word_template_fill_dataflow_comparison.md`
- PPTX slide 渲染导图去 COM：`17_pptx_replacement_research.md`

## 3. 关键决策（开工门槛）

必须先明确（见 `06_requirements.md`）:
- DR-001 是否接受“混合方案”（部分链路保留 ClosedXML/OpenXML/COM）。
- DR-002 “不依赖安装 Office/去 COM”是否为硬性验收门槛（直接决定 PPTX 渲染链路是否必须替换）。

已确认决策（2026-03-17）:
- DR-001: 不允许混合方案
- DR-002: 去 COM 是硬门槛
- DR-003: 允许引入新的非 COM 第三方渲染/公式引擎（要求无收费争议，见 NFR-006）

## 4. 实施范围与阶段交付

### 阶段 1（基座改造，立刻收益，但不具备最终验收资格）

交付目标:
- Excel 方案总表读取替换到 OfficeHelperCPP canonical。
- Excel Task1 写回替换到 OfficeHelperCPP json2excel。
- PPTX 抽取链路统一到 OfficeHelperCPP CLI（保持现状，补齐封装与日志）。
- 建立可复现闭环: probe 一键生成报告 + artifacts，作为验收硬证据。

验收口径:
- `02/03/17` 报告对应样例 diff=0。
- CLI 调用失败时 stdout/stderr 必须可定位并落盘到 artifacts。
- 注意: 该阶段不包含 Excel 公式、Word header/footer+书签、PPTX 渲染去 COM 的交付，因而 **不能** 作为最终验收通过依据（DR-001/DR-002）。

### 阶段 2（阻断项解决）

交付目标（必须全部完成）:
- Excel 公式计算: 提供不依赖 Office/COM 的公式计算能力（可引入第三方引擎，DR-003），达到 `05_excel_module_detail_dataflow_comparison.md` diff=0。
- Word: 补齐真实模板链路能力（header/footer + 可配置字段集替换 + 跨 run + 插图 + 书签/定位信息输出），达到 `16_word_template_fill_dataflow_comparison.md` 关键缺口关闭。
- PPTX: 提供 slide 渲染/导图/截图输出能力并去除 COM 依赖（DR-002）。

阶段 2 前置交付物（强制）:
- 第三方引擎选型与合规评审记录（见 `23_third_party_engine_evaluation.md`）

验收口径:
- Excel 模组明细对齐: `05_excel_module_detail_dataflow_comparison.md` diff=0。
- Word 模板能力对齐: `16_word_template_fill_dataflow_comparison.md` 中列出的 header/footer/插图/跨 run 检查项无 GAP。
- PPTX 渲染: 新增渲染对比证据与 artifacts，并在 `14_acceptance_checklist.md` 中勾选通过。

### 阶段 3（可选，高成本）

交付目标:
- 性能、兼容性、回归体系增强（更多模板/版式/公式覆盖）。

验收口径:
- 形成稳定的像素级或版式级标准，并以 golden artifacts 固化回归（适用于 PPTX 渲染与 Word 图片落地）。

## 5. 技术改造清单（落地到工程）

必须做（与阶段 1 绑定）:
- CLI 调用统一封装（参数、工作目录、输出校验、超时、日志），避免散落在各模块。
- Excel read: canonical JSON 解析 + header 归一化（含别名表）+ 防“过宽正则”误命中。
- Excel write: ops 生成器（空值跳过、number/date 推断、日期写 OA date double）+ json2excel 调用。
- 产物与日志: 统一 artifacts 目录结构，便于 diff 与验收。

建议做（降低后续成本）:
- 形成接口文档与 JSON 约定，避免“实现先行，后期补文档”导致的二次返工（见 `20_interface_spec.md`）。

## 6. 风险与缓解

- Excel canonical 表头字符序列异常导致列误命中: 先做 C# 兜底（别名表 + 收敛 FindColumn），并推动 OfficeHelperCPP 修复（见 `02_excel_read_dataflow_comparison.md`）。
- OpenCCNET/Jieba 资源路径问题导致列匹配漂移: 明确工作目录策略或资源路径策略（见 `11_issue_log.md`）。
- Excel 公式计算属于研发体量与风险高点: 必须先做 PoC 再承诺全量（见 `05_excel_module_detail_dataflow_comparison.md`）。
- PPTX 去 COM 渲染属于高成本项: 若是硬门槛，需单独立项并提前定义验收标准（见 `17_pptx_replacement_research.md`）。

## 7. 测试与验收

- 测试计划: `12_test_plan.md`
- 验收计划: `13_acceptance_plan.md`
- 验收清单: `14_acceptance_checklist.md`
- 当前结论验收报告: `18_final_acceptance_report_current.md`
