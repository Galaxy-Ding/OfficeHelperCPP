# 接口文档（OfficeHelperCPP CLI/JSON 约定与工程封装）

生成日期: 2026-03-17
适用范围: OfficeIntegratedToolNew 调用 `OfficeHelperCppDemo.exe`（OfficeHelperCPP CLI）进行 `xlsx/docx/pptx` 抽取与回写。

## 1. 组件与路径约定

- CLI 可执行文件:
  - 约定路径: `<repoRoot>\\tools\\officehelpercpp\\OfficeHelperCppDemo.exe`
  - probe 使用该路径（见 `tools/OfficeHelperMigrationProbe/ProbeRunner.cs`）。

- 调研证据/回归产物:
  - `<repoRoot>\\docs\\modify\\*.md`
  - `<repoRoot>\\docs\\modify\\artifacts\\*`

## 2. CLI 命令与参数约定

CLI help 证据: `docs/modify/artifacts/pptx_replacement/officehelpercpp_help.txt`。

### 2.1 通用约定

- 成功标准:
  - 进程退出码 `0`
  - `--output` 指定的文件存在且可解析（JSON/Office 文件）
- 失败标准:
  - 退出码非 0 或输出文件不存在/不可解析
  - 必须落盘 stdout/stderr 与参数（用于排障与验收）

PowerShell 注意:
- PowerShell 5.1 下不建议使用 `--stdout > out.json`（可能产生 UTF-16/乱码）；统一使用 `--output <path>`。

### 2.2 PPTX 抽取

- 命令:
  - `OfficeHelperCppDemo --mode extract --input <pptx> --output <json>`
  - 或按项目需要使用 `extract-canonical-compat`
- 输出:
  - canonical JSON（或 compat_view）
- 工程现状:
  - 已在使用 OfficeHelperCPP CLI（见 `17_pptx_replacement_research.md`）。

### 2.3 XLSX 抽取（canonical）

- 命令:
  - `OfficeHelperCppDemo --mode extract-excel --input <xlsx> --output <json> --profile semantic_l1`
- 输出:
  - `excel_canonical_v1` JSON（示例见 `docs/modify/artifacts/excel_project_list_officehelpercpp_canonical.json`）。

### 2.4 XLSX 写回（ops -> xlsx）

- 命令:
  - `OfficeHelperCppDemo --mode json2excel --input <ops_json> --output <xlsx>`
- 输入 JSON（ops）格式（示例见 `docs/modify/artifacts/excel_write/ops_table-0.json`）:
```json
{
  "source_file": "D:\\path\\to\\template.xlsx",
  "operations": [
    { "type": "set_cell_value", "sheet_index": 1, "cell": "F11", "value": "text" },
    { "type": "set_cell_value", "sheet_index": 1, "cell": "G11", "value": 123.45 },
    { "type": "set_cell_value", "sheet_index": 1, "cell": "H11", "value": 46097.0 }
  ]
}
```

字段说明:
- `source_file`: 作为回写基础的模板 xlsx 路径
- `operations[]`:
  - `type`: 当前使用 `set_cell_value`
  - `sheet_index`: 1-based
  - `cell`: A1 地址
  - `value`: string 或 number

### 2.5 DOCX 抽取（roundtrip JSON）

- 命令:
  - `OfficeHelperCppDemo --mode extract-word --input <docx> --output <json>`
- 输出:
  - `docx_roundtrip_v1` JSON（示例见 `docs/modify/artifacts/word_write/template.docx.json`）。

### 2.6 DOCX 写回（create-word）

- 命令:
  - `OfficeHelperCppDemo --mode create-word --input <json> --output <docx>`
- 输入 JSON:
  - 允许携带 `package.docx_bytes_base64` 作为无损 roundtrip 基础
  - 可携带 `operations[]` 对基础包做最小修改回写
  - 证据示例: `docs/modify/artifacts/word_write/template_patched.json`

当前已观察到的 operations（来自 `template.docx.json` 的 `writer_support.supported_operations`）:
- `set_paragraph_text`
- `replace_text`
- `set_table_cell_text`
- `insert_image`

当前 probe 使用的替换操作（示例，见 `template_patched.json`）:
```json
{
  "type": "replace_text",
  "paragraph_index": 3,
  "find": "Name",
  "replace": "方案名称X",
  "replace_all": true
}
```

已知限制（影响“完全替换”可达性）:
- `replace_text` 需要 `paragraph_index`，且本次调研显示其主要作用于 `word/document.xml`，header/footer 覆盖不足（见 `04_word_write_dataflow_comparison.md`、`16_word_template_fill_dataflow_comparison.md`）。
- 书签链路（用于“替换报告截图定位”）目前无对应 op（见 `06_requirements.md` 的 FR-WORD-REPORT-001）。

## 2.7 目标扩展接口（DR-001/DR-002 下必须新增）

本节为“需要新增/扩展的 CLI 能力”定义接口目标，用于对齐 OfficeHelperCPP 后续扩展开发与工程集成。

### 2.7.1 Excel 公式计算（目标能力）

目标:
- 支持在“无缓存值的公式单元格”场景下计算出与旧链路一致的数值（见 `05_excel_module_detail_dataflow_comparison.md`）。

建议新增 CLI（两种形态，二选一）:
- 形态 A: `calc-excel`（推荐，职责清晰）
  - `OfficeHelperCppDemo --mode calc-excel --input <xlsx> --output <json> --include-range <Sheet!A1:Z99> ...`
  - 输出: 指定范围内的 `(A1 -> value)` 计算结果表（或直接输出与 canonical 合并后的结构）
- 形态 B: `extract-excel` 增强
  - 增加 `--calc-formulas 1`，让 canonical 对公式单元格填充 `value`

工程侧接口建议:
- `Task ExtractExcelWithFormulaAsync(string xlsxPath, string outJsonPath, string profile, bool calcFormulas)`

实现备注（允许第三方引擎）:
- 允许引入第三方公式计算引擎实现该能力（DR-003），但必须满足 `06_requirements.md` 的 NFR-006。

### 2.7.2 Word 全 part 替换与书签/定位信息输出（目标能力）

目标:
- 替换覆盖 `document.xml` + `header*.xml` + `footer*.xml`
- 跨 run 占位符替换不依赖 paragraph_index
- 支持插图与书签插入（用于“截图定位”）

建议扩展 `create-word` operations（示例命名，最终以 OfficeHelperCPP 实现为准）:
- `replace_text_all_parts`
  - `{ type, find, replace, match: "plain|word_placeholder", parts: ["document","header","footer"], replace_all }`
- `insert_bookmark`
  - `{ type, bookmark_name, location: { part, anchor: "placeholder|paragraph|run", ... } }`
- `emit_bookmark_index`
  - `{ type, output_json }` 生成“截图定位”所需的定位信息（part/段落/页码不可直接保证，需定义工程可用的定位模型）

工程侧接口建议:
- `Task CreateWordFromTemplateAsync(string templateDocx, WordOps ops, string outDocx, string? bookmarkIndexJsonOut)`

### 2.7.3 PPTX 渲染导图/截图（目标能力，去 COM）

目标:
- 输入 pptx，输出每页 slide 的图片（png/jpg）与元信息（尺寸/DPI），不得依赖 Office/COM（DR-002）。

建议新增 CLI:
- `render-pptx`
  - `OfficeHelperCppDemo --mode render-pptx --input <pptx> --output <outDir> --format png --dpi 150 --slides 1,2,3`
  - 输出:
    - `<outDir>/slide-001.png ...`
    - `<outDir>/render_report.json`（包含尺寸、耗时、失败原因等）

工程侧接口建议:
- `Task RenderPptxAsync(string pptxPath, string outDir, PptxRenderOptions options)`

实现备注（允许第三方引擎）:
- 允许引入第三方渲染引擎/二进制（例如 headless 渲染服务或离线渲染器）实现该能力（DR-003），但必须满足 NFR-006 并可在无 Office 环境运行。

## 5. 第三方依赖合规要求（必须遵守）

本项目允许引入第三方引擎用于能力补齐，但每个依赖必须满足:
- 许可证明确且可分发，且不引入商业授权/收费争议（见 `06_requirements.md` NFR-006）
- 版本锁定（可复现构建），并提供依赖清单与 NOTICE/归因文件
- 若引入外部二进制（例如渲染器），需明确安装/打包方式、运行时探测逻辑与故障提示

## 3. JSON 数据结构摘要（用于工程侧解析/生成）

### 3.1 Excel canonical（excel_canonical_v1）

关键结构（示例见 `excel_project_list_officehelpercpp_canonical.json`）:
- 顶层:
  - `format_version: "excel_canonical_v1"`
  - `sheets[]`
- sheet:
  - `cells`: 以 A1 地址为 key 的字典
- cell（常见字段）:
  - `t`: 单元格类型（例如 `s` 表示 sharedString）
  - `v`: 原始值（例如 sharedString index）
  - `value`: 解引用后的字符串值（用于业务匹配）
  - `f`: 公式文本（注意: 可能存在 `f` 但无 `value` 的阻断场景，见 `05_excel_module_detail_dataflow_comparison.md`）

### 3.2 Word roundtrip（docx_roundtrip_v1）

关键结构（示例见 `docs/modify/artifacts/word_write/template.docx.json`）:
- `package.docx_bytes_base64`: 原始 docx 的 base64（用于无损 roundtrip）
- `document.blocks_summary/feature_flags`: 统计信息（用于能力探测）
- `writer_support.supported_operations`: 当前 CLI 支持的写回操作枚举

## 4. C# 工程封装建议（接口级约定）

建议在工程内对 CLI 做统一封装，避免散落调用:
- `OfficeHelperCppCli`
  - `Task ExtractExcelAsync(string xlsxPath, string outJsonPath, string profile)`
  - `Task Json2ExcelAsync(string opsJsonPath, string outXlsxPath)`
  - `Task ExtractWordAsync(string docxPath, string outJsonPath)`
  - `Task CreateWordAsync(string inJsonPath, string outDocxPath)`
  - `Task ExtractPptxAsync(string pptxPath, string outJsonPath, bool compatView)`

通用约束:
- 每次调用必须记录:
  - exe 版本与路径
  - args
  - working directory
  - start/end/elapsed
  - stdout/stderr 文件路径（失败时必须保留）
- 输出校验:
  - JSON: 可解析，且 `format_version` 符合预期
  - Office 文件: 文件存在且大小 > 0（必要时再做二次校验）
