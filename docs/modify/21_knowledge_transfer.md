# 知识转移文档（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17
面向对象: 新接手的开发/测试/运维人员，用于快速理解“为什么要替换、替换到哪、怎么复现与验收、常见坑如何排查”。

## 1. 项目目标与现状一句话

- 目标: 以 OfficeHelperCPP（优先 CLI）替代工程内 ClosedXML/OpenXML/Office COM 的 Office 读写能力，并用可复现证据验证“关键输出一致”。
- 现状（2026-03-17 调研结论）: Excel 方案总表读取与 Task1 写回可替换；PPTX 抽取已落地；Excel 公式重算、Word header/footer+书签链路、PPTX 渲染导图去 COM 仍是阻断项（见 `18_final_acceptance_report_current.md`）。
 - 决策（2026-03-17）: DR-001 不允许混合方案，DR-002 去 COM 硬门槛，DR-003 允许引入非 COM 第三方引擎（无收费争议）。

## 2. 关键文档入口（建议阅读顺序）

1. `00_migration_research_conclusion.md`（总结与决策点）
2. `18_final_acceptance_report_current.md`（当前验收结论，明确“通过/不通过”与阻断项）
3. `06_requirements.md`、`07_project_scope.md`（目标与范围，含 DR-001/DR-002）
4. `08_system_architecture.md`、`09_detailed_design.md`（架构与实现思路）
5. `12_test_plan.md`、`13_acceptance_plan.md`、`14_acceptance_checklist.md`（测试与验收）
6. `20_interface_spec.md`（CLI/JSON 约定，工程封装建议）

## 3. 工程里哪些地方在用 OfficeHelperCPP

- CLI 路径约定:
  - `<repoRoot>\\tools\\officehelpercpp\\OfficeHelperCppDemo.exe`
- PPTX 抽取链路:
  - 已在使用 OfficeHelperCPP CLI（见 `17_pptx_replacement_research.md`）

## 4. 如何一键复现调研报告（probe）

probe 项目:
- `<repoRoot>\\tools\\OfficeHelperMigrationProbe\\OfficeHelperMigrationProbe.csproj`

运行方式（仓库根目录）:
```powershell
dotnet build .\\tools\\OfficeHelperMigrationProbe\\OfficeHelperMigrationProbe.csproj -c Release
dotnet run --project .\\tools\\OfficeHelperMigrationProbe\\OfficeHelperMigrationProbe.csproj -c Release
```

输出位置:
- 报告: `<repoRoot>\\docs\\modify\\01_probe_generated_index.md` 以及对应的 `02/03/04/05/16/17` 报告
- 产物: `<repoRoot>\\docs\\modify\\artifacts\\*`

probe 的关键设计点:
- 启动时强制 `CurrentDirectory` 到 probe 输出目录，以避免 OpenCCNET/Jieba 资源定位失败导致列匹配漂移（见 `tools/OfficeHelperMigrationProbe/Program.cs`）。

## 5. 常见问题与排查路径

### 5.1 Excel 表头匹配错列（读出的列完全不对）

现象:
- canonical 表头出现字符序列异常（例如 `立项编码` 变成 `项编码立`），导致 `FindColumn` 误命中 `立项原因归类` 等列。

排查:
- 先看 `02_excel_read_dataflow_comparison.md` 的“关键发现”
- 打开 artifacts:
  - `docs/modify/artifacts/excel_project_list_old.json`
  - `docs/modify/artifacts/excel_project_list_new.json`
  - `docs/modify/artifacts/excel_project_list_officehelpercpp_canonical.json`

处理建议:
- C# 侧短期兜底: 表头别名表 + 收敛“过宽正则”
- 中长期: 推动 OfficeHelperCPP 修复 sharedStrings/richText 拼接顺序

### 5.2 Excel 模组明细大量字段不一致（公式相关）

现象:
- `05_excel_module_detail_dataflow_comparison.md` 显示 50/69 字段不一致。

根因:
- 旧链路用 ClosedXML `RecalculateAllFormulas` 获得公式计算值；canonical 多处单元格只有 `f` 无 `value`（见 `05_excel_module_detail_dataflow_comparison.md`）。

下一步:
- DR-001/DR-002/DR-003 已确认，下一步是完成公式计算引擎落地（第三方引擎/扩展 OfficeHelperCPP/受限解释器），并以 `05_excel_module_detail_dataflow_comparison.md` diff=0 作为回归硬门槛。

### 5.3 Word 占位符残留（尤其 header/footer）

现象:
- 新输出 docx 仍包含 `ProjectCode/Name/...` 等占位符文本。

排查:
- `04_word_write_dataflow_comparison.md`：按 part 统计残留（document/header/footer）
- `16_word_template_fill_dataflow_comparison.md`：用真实模板对比 WordRunner vs OpenXML 的缺口

结论:
- 仅靠当前 `replace_text(paragraph_index)` 难以覆盖 header/footer 与可配置字段集，书签链路也缺 op。

### 5.4 PPTX 导图/截图仍依赖 COM

现象:
- `ImageExporter.cs` 使用 PowerPoint COM 导出 slide PNG。

结论:
- OfficeHelperCPP CLI help 未暴露渲染导图接口，当前无法“完全替换”（见 `17_pptx_replacement_research.md`）。

### 5.5 PowerShell stdout 重定向导致 JSON 乱码

现象:
- 通过 `--stdout > out.json` 生成的 JSON 乱码或不可解析。

原因:
- PowerShell 5.1 重定向可能产生 UTF-16（CLI help 已提示）。

处理:
- 统一使用 `--output <path>`（见 `20_interface_spec.md`）。

## 6. 交接清单（建议）

- [ ] 仓库内 `tools\\officehelpercpp\\OfficeHelperCppDemo.exe` 已就位且可运行 `--help`
- [ ] probe 可在干净环境运行并生成 `docs/modify` 报告与 artifacts
- [ ] `06/07/08/09/12/13/14/20` 文档已按最新结论对齐
- [ ] DR-001/DR-002 已确认并记录在需求/范围/验收文档中
