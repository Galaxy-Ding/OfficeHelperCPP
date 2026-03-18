# 系统架构方案（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 1. 现状（简述）

- PPTX 抽取: 已通过 `OfficeHelperCppDemo.exe`（`officehelpercpp_cli` provider）完成替换。
- Excel:
  - 方案总表读取: `ExcelMatcherClosedXml`（ClosedXML）
  - Task1 写回: `ClosedXmlExcelProcessor`（ClosedXML）
  - 模组明细: `ModuleDetailService`（ClosedXML + 公式重算）
- Word: `OpenXmlWordProcessor`（OpenXML，含 header/footer、跨 run、插图、书签）
- PPTX 导图/截图: `ImageExporter`（PowerPoint COM）

## 2. 目标架构（推荐：分层适配）

建议把“Office 能力”统一抽象为可替换接口，以便逐步迁移与灰度：

- `IOfficeExcelReader`
- `IOfficeExcelWriter`
- `IOfficeWordWriter`
- `IPptxExtractor`
- `IPptxRenderer`（若后续替换渲染）

实现层提供两套：
- `*ClosedXml/*OpenXml/*Com`（旧）
- `*OfficeHelperCppCli`（新，外部进程调用）

并通过配置（app_settings.yaml）或 DI 选择 provider。

决策约束:
- 若 DR-001（`06_requirements.md`）要求“不可混合”: 需要在 OfficeHelperCPP 或新引擎侧补齐公式计算、Word header/footer+bookmark+image、PPTX 渲染三项能力后，才能让所有接口都落在 `*OfficeHelperCpp*` 实现上。
  - DR-003 已确认允许引入第三方（非 COM）引擎，因此“新引擎侧”可以落到独立组件（例如公式计算引擎、渲染引擎）并由工程封装统一对外。

## 3. 关键数据流（示意）

### 3.1 Excel 读取（方案总表）

旧: `XLSX -> ClosedXML -> header match -> projectList`

新: `XLSX -> OfficeHelperCppDemo(extract-excel) -> canonical JSON -> header match -> projectList`

### 3.2 Excel 写入（Task1）

旧: `template.xlsx + mapping -> ClosedXML -> out.xlsx`

新: `template.xlsx + mapping -> ops.json -> OfficeHelperCppDemo(json2excel) -> out.xlsx`

### 3.3 Excel 模组明细（阻断）

旧: `xlsx -> ClosedXML -> RecalculateAllFormulas -> read cells -> compute fields`

新（仅 canonical）: `xlsx -> extract-excel -> read cells`（缺公式计算结果，需额外能力）

## 4. 运维/可观测性

- 对 OfficeHelperCPP CLI 调用要统一封装：
  - 记录 `exe path/args/workingDir`
  - 记录耗时（start/end）
  - stdout/stderr（失败时写入日志与 artifacts）
  - 输出文件存在性校验

## 5. 研发验证闭环（必须存在）

- 外部依赖:
  - `tools/officehelpercpp/OfficeHelperCppDemo.exe`（OfficeHelperCPP CLI）
- 探针/证据:
  - `tools/OfficeHelperMigrationProbe`：一键生成对比报告与 artifacts
  - `docs/modify/*`、`docs/modify/artifacts/*`：作为验收依据（见 `18_final_acceptance_report_current.md`）

## 6. 架构图（简化）

```mermaid
flowchart LR
  subgraph App["OfficeIntegratedToolNew (C#)"]
    A["业务流程"]
    X1["IOfficeExcelReader"]
    X2["IOfficeExcelWriter"]
    W1["IOfficeWordWriter"]
    P1["IPptxExtractor"]
    P2["IPptxRenderer (optional)"]
  end

  subgraph Old["旧实现"]
    OX["OpenXML"]
    CX["ClosedXML"]
    COM["Office COM"]
  end

  subgraph New["新实现候选"]
    CLI["OfficeHelperCppDemo.exe (CLI)"]
  end

  A --> X1
  A --> X2
  A --> W1
  A --> P1
  A --> P2

  X1 -->|"旧"| CX
  X2 -->|"旧"| CX
  W1 -->|"旧"| OX
  P2 -->|"旧"| COM

  X1 -->|"新"| CLI
  X2 -->|"新"| CLI
  W1 -->|"新 (需补齐)"| CLI
  P1 -->|"新"| CLI
  P2 -->|"新 (缺口)"| CLI
```
