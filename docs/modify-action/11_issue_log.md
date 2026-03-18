# 问题日志（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本文件是对 `docs/modify/11_issue_log.md` 的行动化版本：每条问题都要求能落到本仓库整改点与回归口径。

## ISSUE-EXCEL-001 sharedStrings/richText 文本顺序异常

- 现象：表头字符序列异常（例如 `立项编码` -> `项编码立`）。
- 影响：下游按表头定位列会误匹配，读取到错误数据列。
- 证据：`docs/modify/02_excel_read_dataflow_comparison.md`
- 代码落点：`OfficeHelperCpp/src/api/excel_reader.cpp` 的 `ParseSharedStrings`
- 缓解：修复遍历顺序 + 新增单测 + 增加诊断字段（可选）

## ISSUE-EXCEL-002 公式单元格无缓存值导致结果缺失（阻断）

- 现象：公式单元格只有 `f`，缺少可用的结果值。
- 影响：模组明细等依赖公式重算的业务无法对齐。
- 证据：`docs/modify/05_excel_module_detail_dataflow_comparison.md`
- 处理：引入公式计算能力（第三方引擎或受限解释器），且不得依赖 Office/COM
- 验收：diff=0 口径硬门槛（见 `06_requirements.md`）

## ISSUE-WORD-001 Word 模板填充能力不足（header/footer、字段集配置、书签）

- 现象：现有 WordRunner/Filler 是固定 demo，不覆盖 header/footer，缺少书签/定位信息输出。
- 影响：真实报告链路无法完全替换旧实现。
- 证据：`docs/modify/16_word_template_fill_dataflow_comparison.md`
- 处理：升级为 `WordTemplateEngine`，支持可配置替换/插图/书签，覆盖 parts

## ISSUE-PPTX-001 PPTX 渲染导图缺失且下游要求去 COM（阻断）

- 现象：缺少 slide -> image 渲染模式。
- 影响：无法满足“去 COM”硬约束。
- 证据：`docs/modify/17_pptx_replacement_research.md`
- 处理：新增 `PptxRenderer` + CLI mode，允许非 COM 三方引擎，但需合规留档

## ISSUE-ENV-001 Windows 编码/路径与 stdout 重定向风险

- 现象：PowerShell 5.1 重定向 stdout 可能导致 UTF-16/乱码；中文路径需要统一处理。
- 影响：自动化脚本/回归产物可能不可解析。
- 证据：`docs/modify/11_issue_log.md` ISSUE-ENV-002（上游）
- 处理：默认使用 `--output` 写文件；库内部统一 UTF-8/宽路径策略；失败时落盘 stdout/stderr

## ISSUE-LICENSE-001 新增第三方引擎的许可与可分发风险

- 风险：引擎若存在商业授权争议或不可分发，会导致最终交付失败。
- 处理：选型必须输出合规记录、锁定版本、维护 NOTICE（见 `23_third_party_engine_evaluation.md`）
