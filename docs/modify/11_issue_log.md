# 问题日志（OfficeHelperCPP 替换调研与改造）

生成日期: 2026-03-17

## 已发现问题（调研阶段）

### ISSUE-EXCEL-001 canonical 表头字符序列异常
- 现象: 样例中 `立项编码` 在 canonical JSON 表现为 `项编码立`，会导致列匹配误命中。
- 影响: Excel 方案总表读取可能读错列，输出与旧实现不一致。
- 证据: `02_excel_read_dataflow_comparison.md` 的“关键发现”。
- 建议:
  - 推动 OfficeHelperCPP 修复 sharedStrings/richText 拼接顺序
  - C# 侧短期加别名表与更严格列匹配策略

### ISSUE-EXCEL-002 模组明细公式单元格无缓存值（阻断）
- 现象: canonical JSON 的公式单元格仅有 `f` 无 `v/value`，新侧读取结果为 0。
- 影响: `ModuleDetailService` 旧实现能 `RecalculateAllFormulas` 得到正确值，新侧无法对齐。
- 证据: `05_excel_module_detail_dataflow_comparison.md`。
- 建议:
  - 决策并落地公式计算方案（保留 ClosedXML / 引入引擎 / 受限解释器）
  - 更新: DR-001 已确认不允许混合方案，因此“保留旧 provider/旧链路”不再是可选项，必须落地非 COM 的公式计算能力（可引入第三方引擎，DR-003）。

### ISSUE-WORD-001 Word operations 能力缺口（书签/header/footer/插图）
- 现象: OfficeHelperCPP CLI/operations 仅覆盖 document.xml 的段落级替换，且依赖 paragraph_index。
- 影响: 无法直接替代旧 OpenXML 的完整能力，尤其是替换报告截图定位（书签）。
- 证据: `04_word_write_dataflow_comparison.md`、`16_word_template_fill_dataflow_comparison.md`。
- 建议:
  - 明确是否允许混合方案；否则扩展 OfficeHelperCPP
  - 更新: DR-001 已确认不允许混合方案，因此必须扩展 OfficeHelperCPP（或等价非 OpenXML 方案）补齐 header/footer+书签+插图+跨 run。

### ISSUE-PPTX-001 PPTX 导图/截图链路依赖 COM（阻断）
- 现象: 工程仍用 PowerPoint COM 导出图片。
- 影响: 无法做到“不依赖安装 Office”的完全替换。
- 建议:
  - 明确是否必须替换渲染；若必须，单独立项 PoC
  - 更新: DR-002 已确认去 COM 为硬门槛，因此必须实现非 COM 的 PPTX 渲染链路并纳入验收。

### ISSUE-LICENSE-001 第三方引擎许可与分发风险
- 现象: 为补齐 Excel 公式计算与 PPTX 渲染去 COM，可能需要引入第三方引擎/二进制分发包。
- 影响: 若许可证不清晰或存在商业授权争议，会导致交付不可用或后期整改成本极高。
- 建议:
  - 选型必须产出评估记录与许可证清单（见 `23_third_party_engine_evaluation.md`）
  - 禁止“仅非商业可用/商业购买”类许可（见 `06_requirements.md` NFR-006）

### ISSUE-ENV-001 OpenCCNET/Jieba 资源依赖当前工作目录（易踩坑）
- 现象: OpenCCNET 初始化会按当前工作目录查找 `JiebaResource/Dictionary` 等资源。
- 影响: 表头繁简转换失败将导致列匹配漂移，进而使“old vs new diff”失去意义。
- 证据: `02_excel_read_dataflow_comparison.md` 的“运行环境注意”；probe 代码中已强制切换 `CurrentDirectory`（见 `tools/OfficeHelperMigrationProbe/Program.cs`）。
- 建议: 正式实现中明确工作目录策略或资源路径策略，并在日志中输出最终资源定位结果。

### ISSUE-ENV-002 PowerShell 5.1 stdout 重定向可能产生 UTF-16（导致 JSON 乱码）
- 现象: OfficeHelperCPP CLI help 明确提示 PowerShell 5.1 的 `--stdout > out.json` 可能产生 UTF-16/乱码。
- 影响: probe/自动化脚本若使用 stdout 重定向生成 JSON，会导致后续解析失败或误差。
- 证据: `docs/modify/artifacts/pptx_replacement/officehelpercpp_help.txt`。
- 建议: 统一使用 `--output <json>`，或使用 `cmd.exe` 重定向；必要时为脚本加编码自检。
