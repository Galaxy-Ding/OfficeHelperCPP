# PPTX（最后做）文档索引与预留

本目录用于 PowerPoint（`.pptx`）Patch/CRUD 的后续阶段设计与交付。

对齐现状：

- `OfficeHelperWrapper` 已支持 PPT 的 Analyze（canonical/compat/legacy）与基于模板写回：
  - `AnalyzePowerPointToCanonicalJson*`
  - `WritePowerPointFromJson(templatePath, jsonData, outputPath)`
- PPT 的结构化模型在 `OfficeHelperCpp/include/models/json/*` 已较完整（slide/shape/picture/table 等）。

后续进入 PPTX 阶段时建议优先落地：

1. ReplaceText（按 slide + shape id）
2. ReplaceImage（按 shape id）
3. AddSlide/DeleteSlide（基于 layout）

文档（占位，后续补全）：

1. [01-MVP范围与接口预留.md](01-MVP范围与接口预留.md)

