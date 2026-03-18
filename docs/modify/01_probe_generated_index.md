# OfficeHelperCPP 替换调研输出（由 Probe 生成）

生成时间: 2026-03-17 11:04:25

本目录内的对比报告由临时探针程序生成，用于评估 OfficeHelperCPP CLI 是否能替换当前工程的 Office 读写实现。

## 报告索引
- Excel 读取对比: `02_excel_read_dataflow_comparison.md`
- Excel 写入对比: `03_excel_write_dataflow_comparison.md`
- Word 写入对比: `04_word_write_dataflow_comparison.md`
- Excel 模组明细计算读取对比: `05_excel_module_detail_dataflow_comparison.md`
- Excel 公式计算对比（预留）: `24_excel_formula_calc_dataflow_comparison.md`
- PPTX 渲染对比（预留）: `25_pptx_render_dataflow_comparison.md`

## 关键结论（初稿）
- Excel 读取: 在样例 Excel 上已实现 old/new diff=0（输出项目列表完全一致）。但需要注意：canonical 表头在该样例中将 `立项编码` 表现为 `项编码立`，新侧必须做兼容别名或推动 OfficeHelperCPP 修复 sharedStrings/richText 顺序问题。
- Excel 写入: 在样例模板上已实现 patched cells diff=0。新侧 operations 需要严格对齐旧 ClosedXML 的类型推断与跳过规则（空字符串不写、日期写 OA Date double）。
- Excel 模组明细计算: probe 会对比 `ModuleDetailService`（ClosedXML）与 OfficeHelperCPP canonical 单元格读取 + 同规则计算的结果；该报告用于确认“按配置读取 A1 单元格并计算字段”的场景是否可替换。
- Word 写入: 当前仅验证了 `word/document.xml` 内的占位符替换可跑通（通过 pre-scan 获取 paragraph_index）。但 OfficeHelperCPP operations 仍不覆盖 header/footer，也不支持插入书签/插图；无法直接替代当前工程“替换报告截图定位”的书签链路。

## Additional Reports (Auto-added)
- Word template fill research: `16_word_template_fill_dataflow_comparison.md`
- PPTX replacement research: `17_pptx_replacement_research.md`
- Excel formula calc comparison (Reserved): `24_excel_formula_calc_dataflow_comparison.md`
- PPTX render comparison (Reserved): `25_pptx_render_dataflow_comparison.md`
