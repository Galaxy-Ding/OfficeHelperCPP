# OfficeHelperCPP 替换改造需求说明（调研结论对齐版）

生成日期: 2026-03-17

## 1. 目标

在不依赖安装 Office 的前提下，替换本工程所有 Office 读写能力（pptx/docx/xlsx），并保证关键业务输出与现有实现一致。

注: 调研结论显示存在多个阻断点（Excel 公式计算、Word 书签/插图、PPTX 渲染导图）。本需求文档同时给出“全替换目标”与“可落地分阶段目标”，供决策。

## 1.1 关键决策点（必须先明确）

- DR-001 是否接受“混合方案”
  - 混合方案示例: Excel 模组明细保留 ClosedXML 的 `RecalculateAllFormulas`；Word 书签/插图/页眉页脚保留 OpenXML；PPTX 导图渲染保留 COM。
  - 若不接受混合方案: 需要在 OfficeHelperCPP（或新引擎）侧补齐 Excel 公式计算、Word header/footer+bookmark+image、PPTX slide 渲染导图三项能力。
  - 本项目决策: **不允许混合方案**（2026-03-17 确认）。

- DR-002 “不依赖安装 Office/去 COM”是否为硬性验收门槛
  - 若是: PPTX slide 导图/截图链路必须替换 COM（见 `17_pptx_replacement_research.md` 与 `18_final_acceptance_report_current.md`）。
  - 若否: 需在范围/验收中明确“可保留 COM”的边界，并在最终验收报告中签字确认。
  - 本项目决策: **去 COM 是硬门槛**（2026-03-17 确认）。

- DR-003 允许引入第三方（非 COM）引擎的边界
  - 允许: 引入新的 **非 COM** 第三方渲染/公式引擎，用于 PPTX 渲染与 Excel 公式计算等能力补齐。
  - 禁止: 引入存在商业授权/收费争议的第三方组件（例如以“非商业许可证/商业购买”为前提的库）。
  - 要求: 每个第三方依赖必须明确许可证、版本与 NOTICE/归因要求，并通过合规检查（见 NFR-006）。
  - 本项目决策: **允许引入新的非 COM 第三方引擎（无收费争议）**（2026-03-17 确认）。

证据与结论入口:
- 调研总报告: `00_migration_research_conclusion.md`
- 最终验收报告（当前调研结论版）: `18_final_acceptance_report_current.md`

## 2. 功能需求（FR）

### FR-EXCEL-READ-001 方案总表读取一致性
- 输入: 配置指定的方案总表 Excel（`templates.excel`），支持 sheetName/headerRow。
- 输出: `List<Dictionary<string, object>>`（字段键: `ProjectCode/SchemeCode/Name/Action/Type/ModificationAction`）。
- 一致性: 输出列表在相同样例输入上与现有 `ExcelMatcherClosedXml` 完全一致（顺序与字段值一致）。
- 证据用例: `docs/modify/02_excel_read_dataflow_comparison.md` 对应样例应保持 diff=0。

### FR-EXCEL-WRITE-001 Task1 模板写入一致性
- 输入: Task1 Excel 模板 + 映射数据（table -> A1 -> string）。
- 输出: 生成的 xlsx 文件。
- 一致性: 对映射中的目标单元格，旧（ClosedXML）与新（OfficeHelperCPP ops）写回后读出值一致。
- 旧语义对齐要求:
  - 空字符串跳过不写
  - 数字字符串写 number
  - 日期字符串写 OA Date double（与 ClosedXML 写 DateTime 一致）
- 证据用例: `docs/modify/03_excel_write_dataflow_comparison.md` 对应样例应保持 diff=0。

### FR-EXCEL-READ-002 模组明细计算一致性（阻断项）
- 输入: 用户选择的 Excel（通常为 Task1 输出），按 `module_detail_config.yaml` 指定 A1 单元格读取并计算 69 个字段。
- 输出: `Dictionary<string, object>`（字段名见配置）。
- 一致性: 与现有 `ModuleDetailService.CalculateAllModuleDetailFields` 完全一致。
- 当前状态: 调研显示 OfficeHelperCPP canonical 缺少公式计算结果，无法仅靠读取替代（见 `docs/modify/05_excel_module_detail_dataflow_comparison.md`）。
- 解决路径（已决策，必须实现）:
  - 必须提供 **不依赖 Office/COM** 的公式计算能力（可在 OfficeHelperCPP 或 C# 新组件侧实现，也可引入第三方公式引擎，见 DR-003），并在样例上达到 diff=0。
  - 允许“受限公式解释器”作为第一版落地形态，但必须覆盖当前模板所需公式集合（至少覆盖 `05_excel_module_detail_dataflow_comparison.md` 中抽样公式场景）。
  - 不允许以“保留旧 provider/旧链路”的方式规避该需求（DR-001）。

### FR-WORD-WRITE-001 Word 模板占位符替换
- 输入: Word 模板 + 字段字典（含跨 run 占位符、表格、header/footer）。
- 输出: 替换后的 docx。
- 一致性: 替换后与旧实现语义一致（至少文本层面一致）。
- 当前差距:
  - OfficeHelperCPP operations 依赖 paragraph_index 且只覆盖 document.xml
  - 缺 header/footer
  - 缺跨 run 与格式保持策略（当前 probe 未覆盖）
- 解决路径（已决策，必须实现）:
  - 必须在 OfficeHelperCPP（或等价的非 OpenXML SDK 方案）侧补齐:
    - 覆盖 `word/document.xml` + `word/header*.xml` + `word/footer*.xml` 的替换能力
    - 跨 run 占位符替换（不依赖 paragraph_index 的脆弱定位）
    - 插图写入（ImgDev*）
  - 不允许保留 OpenXML 旧链路（DR-001）。

### FR-WORD-REPORT-001 替换报告截图定位（书签链路）
- 输入: 替换项清单。
- 输出: 用于截图定位的书签信息 + 截图产物。
- 当前差距: OfficeHelperCPP 未提供书签插入 op；截图链路当前依赖 Office/COM。
- 解决路径（已决策，必须实现）:
  - 必须提供书签插入/定位信息输出能力，满足“截图定位”所需的数据流。
  - 截图链路不得依赖 Office/COM（DR-002）。

### FR-PPTX-READ-001 PPTX 抽取 JSON
- 输入: pptx。
- 输出: 现网消费的 JSON schema（canonical 或 compat view）。
- 一致性: 与现有工程使用的 OfficeHelperCPP 输出一致（当前已在用）。

### FR-PPTX-IMAGE-001 PPTX 导出图片（阻断项）
- 输入: pptx。
- 输出: slide 图片（png/jpg）与元信息（分辨率、裁剪等）。
- 当前差距: 工程仍依赖 PowerPoint COM；OfficeHelperCPP 文档/CLI 未提供渲染能力证据。
- 解决路径（已决策，必须实现）:
  - 必须提供 PPTX slide 渲染/导出图片能力，且不得依赖 Office/COM（DR-002）。
  - 验收必须提供“像素级/版式级”之一的标准，并以 golden artifacts 固化回归。

## 3. 非功能需求（NFR）

- NFR-001 可复现性: 每条对比用例必须可通过 probe 一键重跑复现（产物落 `docs/modify/artifacts`）。
- NFR-002 稳定性: 不依赖安装 Office；尽量避免 COM。
- NFR-003 性能: 对大 Excel（> 200k cells）抽取不应显著拖慢主流程；必要时引入 `include_sheet/include_range` 限定。
- NFR-004 可观测性: 对外部进程调用（OfficeHelperCppDemo）要记录命令、耗时、输出路径与错误信息。
- NFR-005 兼容性: 路径 UTF-8/中文路径必须可用（OfficeHelperCPP 文档约定 UTF-8，Windows 侧做兼容）。
- NFR-006 三方合规: 任一新增第三方依赖必须满足:
  - 许可证清晰且可分发（推荐 Apache-2.0/MIT/BSD/MPL/LGPL 等；不接受“仅非商业可用”类许可）
  - 不引入商业授权/收费争议
  - 在仓库内沉淀依赖清单（名称/版本/许可证/NOTICE 义务/来源），并通过发布前检查

## 4. 验收证据要求（硬门槛）

本改造的“是否达标”以可复现证据为准，至少应包含:

- Probe 报告:
  - `01_probe_generated_index.md`
  - `02_excel_read_dataflow_comparison.md`
  - `03_excel_write_dataflow_comparison.md`
  - `04_word_write_dataflow_comparison.md`
  - `05_excel_module_detail_dataflow_comparison.md`
  - `16_word_template_fill_dataflow_comparison.md`
  - `17_pptx_replacement_research.md`
- 产物目录: `docs/modify/artifacts/*`
- 验收报告（调研结论版或实施后最终版）:
  - 当前结论版: `18_final_acceptance_report_current.md`
