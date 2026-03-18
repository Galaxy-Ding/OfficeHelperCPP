# OfficeHelperCPP 全量替换验收报告（当前调研结论版）

生成日期: 2026-03-17

本报告用于记录“以 OfficeHelperCPP 完全替换 Office 读写（pptx/word/excel）”在 **当前代码与当前 OfficeHelperCPP 能力** 下的验收结论。该版本基于 `docs/modify` 下的 probe 对比证据与 artifacts 生成，属于调研阶段的“结论验收”，不代表已完成产品级改造交付。

## 决策补充（2026-03-17）

- DR-001: 不允许混合方案（不得保留 ClosedXML/OpenXML/COM 旧链路作为交付形态）
- DR-002: 去 COM 是硬门槛（PPTX 渲染/截图必须去除 Office COM）
- DR-003: 允许引入新的非 COM 第三方渲染/公式引擎（要求无收费争议，需满足 NFR-006）

因此:
- 本报告中的“不通过/阻断项”结论不只是“调研缺口”，而是后续实施必须补齐的交付项。

## 1. 验收范围

- Excel（XLSX）
  - 方案总表读取（用于 PackingSpec Excel 匹配）
  - Task1 模板写回（按 A1 写值的 patch）
  - 模组明细计算读取（按配置读取单元格 + 公式重算）
- Word（DOCX）
  - 模板字段替换（跨 run）
  - 页眉/页脚字段替换
  - 插图（ImgDev*）
  - （可选）书签输出用于替换报告截图定位
- PowerPoint（PPTX）
  - PPTX -> JSON 抽取（解析链路）
  - Slide -> Image 导图/截图（渲染链路）

## 2. 验收标准（核心）

- 替换后关键业务数据流输出与旧实现一致（或在文档中明确差异与可接受性）
- 不依赖安装 Office（若目标为“彻底去 COM”则需验证）
- 关键链路具备可复现实证（输入样例、输出产物、diff/检查项）

## 3. 验收结果（按功能）

### 3.1 Excel

- 方案总表读取: **通过**
  - 证据: `docs/modify/02_excel_read_dataflow_comparison.md`
  - 结论: 样例数据 diff=0；但存在 canonical 表头字符序列异常风险（需保留兼容策略或推动 OfficeHelperCPP 修复）。

- Task1 模板写回: **通过**
  - 证据: `docs/modify/03_excel_write_dataflow_comparison.md`
  - 结论: patched cells diff=0；需严格对齐旧语义（空值跳过、日期写 OA date 等）。

- 模组明细计算读取（公式重算）: **不通过（阻断项）**
  - 证据: `docs/modify/05_excel_module_detail_dataflow_comparison.md`
  - 根因: 旧链路依赖 `RecalculateAllFormulas()` 得到公式计算结果；OfficeHelperCPP canonical 在多处公式单元格只有 `f` 无 `v/value`，无法对齐旧侧计算值。

### 3.2 Word

- 最小替换可跑通: **部分通过**
  - 证据: `docs/modify/04_word_write_dataflow_comparison.md`

- 模板填充（跨 run/插图/页眉页脚）对齐现有链路: **不通过（能力缺口）**
  - 证据: `docs/modify/16_word_template_fill_dataflow_comparison.md`
  - 结论: OfficeHelperCPP 自带 WordRunner 的 `word_fill_test` 能证明“跨 run 文本替换 + 插图”基础能力，但不覆盖 header/footer，且是固定 demo（占位符与替换值不可按业务字段集配置），无法直接替代当前工程的 `OpenXmlWordProcessor` 链路。
  - 额外缺口: 书签输出用于“替换报告截图定位”目前仍依赖旧 OpenXML 实现。

### 3.3 PPTX

- PPTX -> JSON 抽取: **通过（已落地）**
  - 证据: `docs/modify/17_pptx_replacement_research.md`

- Slide -> Image 导图/截图（去 COM）: **不通过（阻断项）**
  - 证据: `docs/modify/17_pptx_replacement_research.md`
  - 根因: 当前工程依赖 PowerPoint COM 导图；OfficeHelperCPP CLI/help 未暴露渲染导图接口，无法直接替换。

## 4. 最终结论

在 2026-03-17 的现状下，“**完全替换**（含 Excel 公式重算、Word 页眉页脚+书签+插图、PPTX 渲染导图去 COM）” **验收不通过**。

若要达成完全替换，需在下一阶段选择并落地至少两条能力补齐路线：

- Excel：公式计算（OfficeHelperCPP 扩展 / 引入公式引擎 / 受限解释器 / 或接受混合方案保留 ClosedXML）
- Word：header/footer 覆盖 + 可配置字段集替换 +（可选）书签/定位信息输出（OfficeHelperCPP 扩展或接受混合方案保留 OpenXML）
- PPTX：渲染导图（新增渲染引擎或 OfficeHelperCPP 扩展，定义像素级/版式级验收标准）

## 5. 附录：证据索引

- `docs/modify/00_migration_research_conclusion.md`
- `docs/modify/01_probe_generated_index.md`
- `docs/modify/02_excel_read_dataflow_comparison.md`
- `docs/modify/03_excel_write_dataflow_comparison.md`
- `docs/modify/04_word_write_dataflow_comparison.md`
- `docs/modify/05_excel_module_detail_dataflow_comparison.md`
- `docs/modify/16_word_template_fill_dataflow_comparison.md`
- `docs/modify/17_pptx_replacement_research.md`
- `docs/modify/artifacts/`

## 6. 签字

- 验收人:
- 日期:
- 结论: 通过 / 不通过
