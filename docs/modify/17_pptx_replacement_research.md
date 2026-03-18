# PPTX 替换调研（OfficeHelperCPP 提取链路 vs COM 导图链路）

生成时间: 2026-03-17 11:04:25

## 结论概览
- PPTX -> JSON: 本工程当前已在使用 OfficeHelperCPP CLI（`pptx_extractor.provider=officehelpercpp_cli`），可视为“已替换/已落地”。
- PPTX Slide -> Image(截图/导图): 本工程仍依赖 PowerPoint COM（`Infrastructure/FileProcessing/Image/ImageExporter.cs`）。OfficeHelperCPP CLI 当前未暴露渲染导图接口，因此无法做到“完全替换”。

## 输入与产物
- 样例 PPTX: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\temp\方案報告(改造-單機-連線)-版本20251120更新.pptx`
- ArtifactsDir: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\pptx_replacement`
- OfficeHelperCPP extract 输出 JSON: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\pptx_replacement\方案報告(改造-單機-連線)-版本20251120更新_officehelpercpp_extract.json`
- OfficeHelperCPP CLI help 记录: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\pptx_replacement\officehelpercpp_help.txt`

## 数据流替换点（工程内现状）
- `Presentation/WindowsForms/Forms/MainForm.cs`：通过 `OfficeHelperCppCliExtractor.ExtractRawJsonAsync(...)` 调用 CLI，得到 raw JSON，后续 TitleEnricher/业务解析基于该 JSON 继续处理。
- `Infrastructure/FileProcessing/PowerPoint/OfficeHelperCppCliExtractor.cs`：封装 CLI 调用与输出落盘。

## 阻断点（完全替换不可达）
- `Infrastructure/FileProcessing/Image/ImageExporter.cs` 使用 `PowerPoint.Application` COM 打开 PPTX 并导出 slide PNG。该能力在 OfficeHelperCPP 的 CLI help/commands 中未出现（见 artifacts 内 help 记录），因此当前无法用 OfficeHelperCPP 直接替换。
- 若必须去除 COM 依赖，需要新增独立渲染方案（第三方渲染引擎或 OfficeHelperCPP 扩展）并定义像素级/版式级验收标准。
