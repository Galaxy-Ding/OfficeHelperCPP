# OfficeHelperCpp Word/Excel 接入结论

更新时间: 2026-03-12

## 结论摘要

1. `OfficeHelperCPlusPlus` (C++) **已经提供** Word 与 Excel 的解析/写出 API。
2. `OfficeHelperCppDemo.exe` (CLI) **已经支持** `extract-word` 与 `extract-excel` 模式，因此在 `OfficeIntegratedToolNew` (C#) 中接入 Word/Excel 的“提取到 JSON”属于**可直接适配**。
3. 若要把 C# 工程当前的 Word/Excel 生成链路完全替换为 C++ 的 `WriteWordFromJson/WriteExcelFromJson`，需要先解决“业务字段 -> canonical JSON”的映射问题，属于**中到大改动**，不建议作为第一步。

## 本工程提供的 API 清单 (面向调用方)

### Word

- C++ API:
  - `OfficeHelperWrapper::AnalyzeWordToCanonicalJson(filePath) -> string`
  - `OfficeHelperWrapper::AnalyzeWordToFile(filePath, outputJsonPath) -> bool`
  - `OfficeHelperWrapper::WriteWordFromJson(jsonText, outputDocxPath) -> bool`
- CLI:
  - `OfficeHelperCppDemo.exe --mode extract-word --input <docx> --output <json>`
  - `OfficeHelperCppDemo.exe --mode create-word --input <json> --output <docx>`

### Excel

- C++ API:
  - `OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(filePath) -> string`
  - `OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(filePath, ExcelReadOptions) -> string`
  - `OfficeHelperWrapper::AnalyzeExcelToFile(filePath, outputJsonPath) -> bool`
  - `OfficeHelperWrapper::AnalyzeExcelToFile(filePath, outputJsonPath, ExcelReadOptions) -> bool`
  - `OfficeHelperWrapper::WriteExcelFromJson(jsonText, outputXlsxPath) -> bool`
- CLI:
  - `OfficeHelperCppDemo.exe --mode extract-excel --input <xlsx> --output <json> [--profile ...]`
  - `OfficeHelperCppDemo.exe --mode extract-excel-full --input <xlsx> --stdout` (默认 semantic_l5)

## “是否可以适配”结论

### 可以适配的部分 (建议做)

- 在 `OfficeIntegratedToolNew` 中新增 Word/Excel 的 CLI 调用封装，复用 `OfficeHelperCppDemo.exe`:
  - 用于 `.docx/.xlsx -> canonical JSON`
  - 作为调试、对齐、数据抽取的统一入口

理由:

- 无需引入新的 native DLL 调用方式
- 与当前 PPTX 接入方式一致 (同样是 CLI)

### 不建议直接适配的部分 (除非业务明确要求)

- 直接用 `create-word`/`WriteWordFromJson` 替换当前 C# Word 模板占位符替换链路
- 直接用 `WriteExcelFromJson` 替换当前 ClosedXML 写入链路

原因:

- C# 工程当前的 Word/Excel 生成输入是“字段字典/映射后的单元格数据”，并非 `OfficeHelperCpp` 的 canonical JSON。
- 替换意味着要新增一套 JSON schema 生产与维护体系，风险与成本更高。

## 风险点与处理建议

1. 非 ASCII 路径:
   - C++ CLI 使用 `main(char** argv)`，Windows 下存在非 ASCII 参数/路径解析失败风险。
   - 现状: Excel 模式在 CLI 内部已做 ASCII 临时拷贝规避; Word 模式未做。
   - 建议: C# 侧 runner 对 `.pptx/.docx/.xlsx` 统一做“失败后 ASCII 临时路径重试”，且临时文件扩展名与输入一致。
2. 输出 JSON 编码/重定向:
   - `--stdout` 在 Windows PowerShell 5.1 中可能出现 UTF-16/乱码。
   - 建议: 生产场景优先 `--output <json>`。

## 推荐落地路径

1. 先接入 Word/Excel 的 `extract-*` 到 JSON (最小改动、可回退)。
2. 等 JSON 抽取链路稳定后，再根据业务需要评估是否引入 “JSON -> Word/Excel 写出” 的重构。

