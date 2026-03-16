# OfficeHelperCpp Word/Excel API 调研与接入过程

更新时间: 2026-03-12

## 1. 背景与目标

现状:

- `OfficeIntegratedToolNew` (C#/.NET 6) 已接入 `OfficeHelperCppDemo.exe` 用于 `PPTX -> JSON` 的提取链路。
- Word/Excel 在该 C# 工程内目前走的是 C# 侧能力:
  - Excel: `ClosedXML`
  - Word: `DocumentFormat.OpenXml`

本调研目标:

1. 盘点 `OfficeHelperCPlusPlus` (C++) 工程已经提供的 Word/Excel API 与 CLI 能力。
2. 判断是否能在 `OfficeIntegratedToolNew` 中“接入/适配”这些 Word/Excel 能力。
3. 给出可执行的接入方案与风险点。

## 2. 调研范围与输入

### 2.1 代码与文档入口 (C++ 工程)

核心对外 API (C++ 静态封装):

- `OfficeHelperCpp/include/api/office_helper_wrapper.hpp`
- `OfficeHelperCpp/src/api/office_helper_wrapper.cpp`

CLI (当前 C# 工程实际调用的入口 exe 对应源码):

- `OfficeHelperCpp/src/demo_main.cpp` 生成 `OfficeHelperCppDemo.exe`

Word 专用 runner (辅助验证/调试用):

- `OfficeHelperCpp/src/word_runner_main.cpp`

Excel/兼容性选项:

- `OfficeHelperCpp/include/api/excel_read_options.hpp`
- `OfficeHelperCpp/include/api/compatibility_options.hpp`

单测/示例 (包含 Word/Excel API 使用方式):

- `OfficeHelperCpp/tests/unit/test_office_document_api.cpp`

### 2.2 当前集成方式 (C# 工程)

PPTX 提取器 (调用 CLI):

- `OfficeIntegratedToolNew/Infrastructure/FileProcessing/PowerPoint/OfficeHelperCppCliExtractor.cs`

Word/Excel 现有处理实现:

- `OfficeIntegratedToolNew/Infrastructure/FileProcessing/Word/OpenXmlWordProcessor.cs`
- `OfficeIntegratedToolNew/Infrastructure/FileProcessing/Excel/ClosedXmlExcelProcessor.cs`

配置:

- `OfficeIntegratedToolNew/config/app_settings.yaml` (`pptx_extractor.provider=officehelpercpp_cli`)

## 3. C++ 工程提供了哪些 Word API

### 3.1 C++ 静态封装 API (OfficeHelperWrapper)

来源: `OfficeHelperWrapper` 类。

- `AnalyzeWordToCanonicalJson(filePath) -> std::string`
  - 输入: `.docx` 路径 (注释写明 UTF-8)
  - 输出: canonical JSON 字符串; 失败时返回包含 `error` 字段的 JSON
- `AnalyzeWordToFile(filePath, outputPath) -> bool`
  - 输入: `.docx` 路径 + 输出 `.json` 路径
  - 输出: 是否成功
- `WriteWordFromJson(jsonData, outputPath) -> bool`
  - 输入: Word JSON 字符串 + 输出 `.docx` 路径
  - 输出: 是否成功

补充: `word_template_filler` 提供了模板占位符替换与图片插入的“验证型”能力，但目前它不属于 `OfficeHelperWrapper` 的通用对外 API，偏测试/工具链用途:

- `WordTemplateFiller::FillAndVerify(inputDocx, outputDocx) -> report`

### 3.2 CLI 能力 (OfficeHelperCppDemo.exe)

`OfficeHelperCppDemo.exe` 已支持:

- `--mode extract-word --input <docx> --output <json>`
- `--mode create-word --input <json> --output <docx>`

说明:

- 这意味着无需再做新的 native 导出接口，直接复用当前“CLI 调用”模式即可把 Word 能力接进 C# 工程。

## 4. C++ 工程提供了哪些 Excel API

### 4.1 C++ 静态封装 API (OfficeHelperWrapper)

- `AnalyzeExcelToCanonicalJson(filePath) -> std::string`
- `AnalyzeExcelToCanonicalJson(filePath, options) -> std::string`
- `AnalyzeExcelToFile(filePath, outputPath) -> bool`
- `AnalyzeExcelToFile(filePath, outputPath, options) -> bool`
- `WriteExcelFromJson(jsonData, outputPath) -> bool`

Excel 读选项:

- `ExcelReadOptions.profile`
  - `skeleton` (默认)
  - `semantic_l1..l5`
- `include_sheets`, `include_ranges`
- `resolve_shared_strings`
- `include_style_table`
- `max_cells_per_sheet`

### 4.2 CLI 能力 (OfficeHelperCppDemo.exe)

`OfficeHelperCppDemo.exe` 已支持:

- `--mode extract-excel --input <xlsx> --output <json>`
- `--mode extract-excel-full --input <xlsx> --stdout` (默认 `semantic_l5`)

可用参数:

- `--profile skeleton|semantic_l1|...|semantic_l5`
- `--include-sheet <sheetName>` (可重复)
- `--include-range <Sheet1!A1:C30>` (可重复)
- `--resolve-shared-strings 1|0`
- `--include-style-table 1|0`
- `--max-cells-per-sheet <int>`
- `--stdout` (注意 Windows PowerShell 5.1 重定向可能出现 UTF-16/乱码; 优先用 `--output`)

## 5. 结论 1: Word/Excel “能力已存在”，未接入主要是 C# 工程封装缺失

当前 `OfficeIntegratedToolNew` 只封装了 `PPTX` 的 CLI 提取:

- 代码层面: `OfficeHelperCppCliExtractor` 只提供 `ExtractRawJsonAsync(string pptxPath, ...)`
- 语义层面: 报错信息、临时文件扩展名、配置字段名均以 `pptx_extractor` 为中心

但 C++ CLI 本身已经支持:

- `extract-word`
- `extract-excel` / `extract-excel-full`
- `create-word`

因此:

- “接入 Word/Excel 提取到 JSON”属于**可适配**，工作量偏小，主要是 C# 侧增加一层通用 runner/抽象与配置。
- “接入 Word/Excel 写出 (生成 docx/xlsx)”是否适配要看 C# 工程目前的数据格式。当前 C# 工程生成 Word/Excel 的方式不是基于 `OfficeHelperCpp` 的 canonical JSON，因此直接替换为 `WriteWordFromJson/WriteExcelFromJson` 会引入“JSON schema 生产/映射”的大改动。

## 6. 接入方案调研 (按风险/工作量从低到高)

### 方案 A: 仅接入 Word/Excel 的 “extract -> canonical JSON” (推荐作为第一步)

目标:

- 在 `OfficeIntegratedToolNew` 中可选地调用 `OfficeHelperCppDemo.exe` 解析 `.docx/.xlsx` 并落盘 JSON。

改动点 (C#):

1. 抽象一个通用的 CLI runner，例如 `OfficeHelperCppCliRunner`:
   - 入参: `mode`, `inputPath`, `outputPath`, `timeoutSeconds`
   - 复用当前 `OfficeHelperCppCliExtractor.RunOnceAsync` 的进程启动、PATH 追加、stdout/stderr 记录等逻辑
2. 为 Word/Excel 增加对应的服务/接口:
   - `IWordExtractor` / `IExcelExtractor` (或更通用的 `IOfficeExtractor`)
3. 配置扩展:
   - 新增 `word_extractor` / `excel_extractor` 配置段，或复用一个 `officehelpercpp_cli` 段并在调用时指定 mode

风险与注意:

- 编码/路径:
  - C++ CLI 使用 `main(char** argv)`，在 Windows 下遇到非 ASCII 路径存在失败风险。
  - 目前 `demo_main.cpp` 对 Excel 做了“拷贝到 ASCII 临时路径”规避，但 `extract-word` 没做。
  - 当前 C# 提取器做了“失败后重试 ASCII 临时路径”的逻辑，但临时文件扩展名写死为 `.pptx`，需要扩展为按输入文件类型生成 `.docx/.xlsx`。

验收方式:

- 用 `OfficeHelperCppDemo.exe --mode extract-word/extract-excel` 对 `OfficeHelperCPlusPlus/test_word`、`test_excel` 里的样本跑通，JSON 内不包含 `error` 字段。

### 方案 B: 把 Word 输出链路切换为 `create-word` (不建议直接上)

原因:

- `create-word` 需要输入符合 `docx_roundtrip_v1` 的 canonical JSON。
- 当前 C# 工程的 Word 输出是“对模板 docx 做占位符替换 + 插图等”，其输入是业务字段字典，不是 `OfficeHelperCpp` 的 canonical JSON。
- 若强行切换，需要新增 “字段字典 -> canonical docx JSON” 的映射层，等价于重写一套 Word 生成器。

适用场景:

- 未来希望实现 `docx -> json -> docx` 的 round-trip、或希望统一 C++ 侧编辑能力时再考虑。

### 方案 C: 直接 P/Invoke 调 native DLL (不建议作为第一选择)

现状:

- `OfficeHelperWrapper` 是 C++ 类静态方法，不是 `extern "C"` 导出。

要走 DLL 方式需要:

- 新增 C ABI 导出层 (例如 `OfficeHelper_AnalyzeWordToFile(const char* utf8, ...)`)
- 或增加 C++/CLI 桥接工程
- 再处理部署时的依赖 DLL、x86/x64、运行库版本等

相比 CLI 方式:

- 复杂度显著更高，但运行性能和调用开销可能更好。

## 7. 当前建议 (落地顺序)

建议按如下顺序推进:

1. 先做方案 A (extract-only)，把 Word/Excel 提取到 canonical JSON 的链路打通，做成可配置、可回退。
2. 若业务确实需要 “用 C++ 来生成 Word/Excel”，再评估 JSON schema 生产/映射成本，单独立项推进方案 B/C。

