# 系统架构方案（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本文件定义本仓库 `OfficeHelperCpp` 的目标架构拆分与关键数据流，便于把“调研结论/阻断项”落到可实现的模块边界。

## 1. 现状（以代码为准）

- CLI：`OfficeHelperCppDemo.exe`
  - 实现入口：`OfficeHelperCpp/src/demo_main.cpp`
  - 已包含：PPTX 抽取、Excel 抽取（canonical）、ExcelJsonV0 写回、Word 抽取/写回（JSON roundtrip）等命令。
- Excel canonical 抽取：`OfficeHelperCpp/src/api/excel_reader.cpp`
  - sharedStrings 解析与单元格 `<f>/<v>` 解析在此完成。
- Word demo 填充：`OfficeHelperCpp/include/api/word_template_filler.hpp` + `OfficeHelperCpp/src/api/word_template_filler.cpp`
  - 目前是固定 demo，不具备下游真实链路所需配置与 header/footer 覆盖。
- PPTX 渲染导图：当前无“slide -> image”能力（调研结论也确认 CLI 未暴露接口）。

## 2. 目标架构（建议：模块化能力补齐）

将能力拆成 5 个明确组件，便于测试与替换：

- `ExcelCanonicalExtractor`：XLSX -> canonical JSON（含 sharedStrings 稳定、可选公式求值）。
- `ExcelFormulaEngine`：公式求值（可内置库/外部引擎/受限解释器），对 extractor 提供统一接口。
- `WordTemplateEngine`：docx parts 遍历、字段集替换、跨 run 保样式、插图、书签/定位信息输出。
- `PptxExtractor`：pptx -> JSON（保持现有）。
- `PptxRenderer`：pptx -> images（去 COM），允许外部引擎但需封装在统一调用与可观测框架内。

通用基础设施：

- `ProcessRunner`（如需外部引擎）：负责参数/工作目录、超时、stdout/stderr 落盘、错误归因。
- `ArtifactsManager`：固定产物目录结构，用于回归与验收（golden baseline、diff report、logs）。

## 3. 关键数据流（示意）

### 3.1 Excel 读取（canonical + 公式求值）

`XLSX -> Zip -> sharedStrings/worksheets -> cells{A1:{t,s,f,v,value}}`

- sharedStrings：必须按文档顺序拼接（修复 `ParseSharedStrings`）。
- formulas：当 `<v>` 缓存值缺失时，通过 `ExcelFormulaEngine` 求值填充（或另行输出求值结果字段）。

### 3.2 Word 模板填充

`DOCX(zip) -> parts(document/header/footer) -> paragraph/run/text nodes -> replace/insert -> write docx`

- 替换：按字段集替换，支持跨 run。
- 插图：写入 `word/media/*` 并维护 `*.rels`。
- 定位：书签/定位信息（输出为 JSON report 或写回 docx）。

### 3.3 PPTX 渲染导图（去 COM）

`PPTX -> RendererEngine -> slide-XXX.png + render_report.json + logs`

- 输出必须包含每页元信息（尺寸、耗时、失败原因）。
- 回归以 artifacts 固化（像素级或版式级标准在测试/验收文档中定义）。

## 4. 架构图（简化）

```mermaid
flowchart LR
  subgraph CLI["OfficeHelperCppDemo.exe"]
    C1["Excel Canonical Extract"]
    C2["ExcelJsonV0 json2excel"]
    C3["Word Extract/Create"]
    C4["PPTX Extract"]
    C5["PPTX Render (New)"]
  end

  subgraph Excel["Excel"]
    X1["ExcelCanonicalExtractor"]
    X2["ExcelFormulaEngine (New)"]
  end

  subgraph Word["Word"]
    W1["WordTemplateEngine (Upgrade)"]
  end

  subgraph Pptx["PPTX"]
    P1["PptxExtractor (Existing)"]
    P2["PptxRenderer (New)"]
  end

  subgraph Infra["Infra"]
    I1["ProcessRunner (Optional)"]
    I2["ArtifactsManager"]
  end

  C1 --> X1
  X1 --> X2
  C3 --> W1
  C4 --> P1
  C5 --> P2
  P2 --> I1
  X2 --> I1
  CLI --> I2
```
