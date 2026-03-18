# OfficeHelperCPP 整改需求说明（面向本仓库 OfficeHelperCpp）

生成日期: 2026-03-17

## 1. 目标

补齐 `OfficeHelperCpp`（静态库 + `OfficeHelperCppDemo.exe` CLI）能力，使其可支撑下游工程实现“无需安装 Office、去除 Office COM”的 Office 文件处理链路，覆盖：

- Excel（XLSX）读取与写回
- Word（DOCX）模板填充/替换/插图/定位信息输出
- PPTX JSON 抽取与 Slide 渲染导图（slide -> image）

调研证据入口（上游来源）：

- `docs/modify/00_migration_research_conclusion.md`
- `docs/modify/18_final_acceptance_report_current.md`
- `docs/modify/11_issue_log.md`

## 2. 关键决策（硬约束）

这些决策来自 `docs/modify/06_requirements.md`，在本仓库中等价为“必须补齐能力，不能把缺口留给下游旧链路”：

- DR-001 不允许混合方案：不得要求下游继续依赖旧链路（ClosedXML/OpenXML/Office COM）来补齐能力缺口。
- DR-002 去 COM 是硬门槛：PPTX 渲染导图不得依赖 Office/COM。
- DR-003 允许引入新的非 COM 第三方引擎：但必须满足可分发、许可清晰、无商业授权争议（见 NFR-006）。

## 3. 功能需求（FR）

### FR-EXCEL-READ-001 canonical 表头文本稳定性

- 输入：`extract-excel --profile semantic_l1..l5` 的 XLSX。
- 输出：canonical JSON 中 sharedStrings 解引用后的 `cell.value` 文本稳定、按文档顺序拼接。
- 约束：不得出现字符序列异常导致的表头误匹配风险（证据见 `docs/modify/02_excel_read_dataflow_comparison.md`）。

### FR-EXCEL-READ-002 公式单元格结果可用

- 输入：包含公式单元格的 XLSX（含“无缓存值”场景）。
- 输出：canonical JSON 对公式单元格提供可用结果：
  - 当 `<v>` 缓存值存在时：稳定输出（接口文档明确 `v/value` 语义）。
  - 当 `<v>` 不存在时：提供不依赖 Office/COM 的公式计算能力（第三方引擎或自研受限解释器）。
- 验收硬门槛：能支撑上游 `docs/modify/05_excel_module_detail_dataflow_comparison.md` 达到 diff=0 的回归口径。

### FR-EXCEL-WRITE-001 json2excel 写回语义对齐

- 输入：ops/ExcelJsonV0（现有 `json2excel`）写回。
- 输出：写回 XLSX 语义与下游旧实现对齐（空值跳过、数值/日期类型一致、样式保留）。
- 约束：CLI 模式/JSON schema 版本化，错误可诊断。

### FR-WORD-FILL-001 DOCX 模板填充（真实链路可用）

在现有 “word_fill_test 固定 demo” 基础上升级为可配置能力：

- 覆盖 parts：`word/document.xml` + `word/header*.xml` + `word/footer*.xml`。
- 替换能力：按业务字段集（key->value）可配置替换，支持跨 run，且尽量保持原样式。
- 图片能力：支持按占位符或定位点插图，并更新 rels/media。
- 定位能力：支持（可选但在全量替换目标中为必需）书签插入/定位信息输出，用于下游“截图定位”链路。

验收口径：`docs/modify/16_word_template_fill_dataflow_comparison.md` 中的 GAP 项关闭（至少 header/footer 不残留占位符）。

### FR-PPTX-IMAGE-001 PPTX Slide 渲染导图（去 COM）

- 输入：pptx。
- 输出：每页 slide 的 PNG/JPG + 元信息（尺寸/DPI/耗时/错误原因）。
- 约束：不得依赖 Office/COM（DR-002）。
- 交付：CLI 新增渲染模式与稳定接口约定，并提供可复现的对比 artifacts。

## 4. 非功能需求（NFR）

- NFR-001 可复现：提供固定输入样例与 golden artifacts，回归以 diff/校验为准。
- NFR-002 可观测：外部引擎/进程调用必须记录命令行、工作目录、耗时、stdout/stderr（失败时落盘）。
- NFR-003 兼容性：Windows 中文路径可用（库内部统一 UTF-8/宽路径策略）。
- NFR-004 性能：大文件/大表格有上限与可配置过滤（现有 `--max-cells-per-sheet` 等继续保留并明确语义）。
- NFR-005 接口稳定：JSON schema 版本化，字段语义明确，避免下游反复适配。
- NFR-006 第三方合规：新增依赖需记录版本/许可/NOTICE 义务与可分发性结论（见 `23_third_party_engine_evaluation.md`）。
