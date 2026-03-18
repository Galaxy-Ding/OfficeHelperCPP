# 项目范围说明（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 1. In Scope（计划覆盖）

- Excel 方案总表读取：用 OfficeHelperCPP canonical 替换 ClosedXML 读取。
- Excel Task1 模板写回：用 OfficeHelperCPP json2excel operations 替换 ClosedXML 写回。
- PPTX 抽取 JSON：继续使用/统一到 OfficeHelperCPP CLI（当前已使用）。
- Excel 模组明细：替换公式重算链路，提供不依赖 Office/COM 的公式计算能力（DR-001，允许引入第三方引擎，见 DR-003）。
- Word：替换真实模板填充能力（正文 + header/footer + 跨 run + 插图 + 书签/定位信息），不得保留 OpenXML 旧链路（DR-001）。
- PPTX：替换 slide 渲染导图/截图能力，去除 PowerPoint COM（DR-002）。
- 对比与回归：建设/固化 probe 与 golden artifacts，作为验收依据。

第三方依赖边界:
- 允许引入新的非 COM 第三方渲染/公式引擎（见 `06_requirements.md` 的 DR-003/NFR-006）。
- 禁止引入存在商业授权/收费争议的组件。

对应证据:
- `02_excel_read_dataflow_comparison.md`
- `03_excel_write_dataflow_comparison.md`
- `17_pptx_replacement_research.md`

## 2. Out of Scope（不在范围）

由于 DR-001（不允许混合方案）与 DR-002（去 COM 硬门槛）已确认，本改造 **不允许** 通过保留 ClosedXML/OpenXML/COM 的方式降低范围；原先列为阻断项的能力均已转为 In Scope。

## 3. 分阶段建议

### 阶段 1（可落地，但不具备最终验收资格）
- 交付: Excel 方案总表读取、Task1 写回、PPTX 抽取统一；probe + 报告体系完善；为阻断项实现提供稳定基座。
- 说明: 在 DR-001/DR-002 约束下，阶段 1 只能算“工程改造基座完成”，不能作为最终验收通过条件。

### 阶段 2（必须实现的能力补齐）
- 交付: Excel 公式计算落地；Word header/footer+书签+插图+跨 run 替换落地；PPTX 渲染导图去 COM 落地。

### 阶段 3（优化与扩展）
- 交付: 性能优化、兼容性增强（更多模板/更多公式/更多 PPTX 版式），以及更严格的像素级/版式级回归体系。
