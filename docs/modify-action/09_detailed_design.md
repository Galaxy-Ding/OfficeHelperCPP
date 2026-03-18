# 详细技术设计（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本设计文档只覆盖“调研结论里明确的阻断项/高风险点”，并把实现落到本仓库具体文件与可测的验收口径。

## 1. Excel：sharedStrings/richText 文本顺序修复

### 1.1 问题复盘（证据）

见：

- `docs/modify/02_excel_read_dataflow_comparison.md`
- `docs/modify/11_issue_log.md` ISSUE-EXCEL-001

典型现象：表头 `立项编码` 在 canonical 输出中异常为 `项编码立`，导致下游按表头定位列时误匹配。

### 1.2 根因定位（本仓库代码）

文件：

- `OfficeHelperCpp/src/api/excel_reader.cpp`

函数：

- `ParseSharedStrings(const std::string& xml)`

当前实现通过栈 DFS 遍历 `si` 节点下所有子节点，遇到 `t` 节点就拼接 `node.text()`；但对子节点的入栈顺序是“从前到后 push，后进先出 pop”，会把 richText/run 场景下的文本顺序反转，从而造成字符序列异常。

### 1.3 修改方案

目标：sharedStrings 的拼接顺序严格按 XML 文档顺序（pre-order）进行。

推荐修改（任选其一，倾向 A）：

- A. 递归遍历（最清晰）：以“按 children 顺序递归”的方式收集 `t` 文本。
- B. 仍用栈但按逆序入栈：遍历 children 时从后往前 push，保证 pop 时顺序与文档一致。

### 1.4 测试设计

- 新增单测样例：包含 `<si><r><t>立</t></r><r><t>项</t></r>...</si>` 的 sharedStrings richText。
- 断言：解析结果必须为 `立项...`，且不会被反转。

## 2. Excel：公式结果缺失与公式计算能力补齐

### 2.1 现状与限制

现状（代码）：

- `OfficeHelperCpp/src/api/excel_reader.cpp` 在读取单元格时会解析：
  - `<f>` -> `cell["f"]`
  - `<v>` -> `cell["v"]`

但当 XLSX 中确实不存在 `<v>`（未缓存计算结果）时，canonical 仍然只有公式文本，无法得到数值结果。

证据：

- `docs/modify/05_excel_module_detail_dataflow_comparison.md`

### 2.2 输出契约建议（接口层）

在 `docs/modify-action/20_interface_spec.md` 中需要明确：

- `cell.f`：公式文本（如果存在）。
- `cell.v`：XLSX 原始 `<v>` 文本（如果存在）。
- `cell.value`：业务侧可直接消费的“可读值”（字符串/数字），至少对 sharedStrings 要稳定；对公式可约定：
  - 若有 `<v>`：`value` 取解析后的缓存结果；
  - 若无 `<v>`：在启用求值时填充，否则缺失并给出 `feature_flags.has_formulas_without_cached_values` 之类的诊断标记。

### 2.3 公式计算引擎（实现层）

目标：在不依赖 Office/COM 的前提下，对齐下游“模组明细计算”场景所需公式集合，最终以 `docs/modify/05_excel_module_detail_dataflow_comparison.md` diff=0 为验收。

建议拆分：

- `ExcelFormulaEngine`（接口）：
  - `EvaluateCell(sheet, cellRef) -> value`
  - `EvaluateRange(sheet, range) -> map`
- `ExcelFormulaEngineImpl`（实现）：
  - 选型 A：内置 C++ 可分发库
  - 选型 B：外部引擎进程（ProcessRunner 调用，输出 JSON）
  - 选型 C：受限解释器（仅覆盖当前模板使用的函数/语法）

评审与合规：见 `docs/modify-action/23_third_party_engine_evaluation.md`。

### 2.4 测试与回归

- 单测：针对典型单元格引用（同 sheet/跨 sheet）、`+ - * /`、`IF` 等核心函数最小集。
- 集成回归：复用 `docs/modify/artifacts/excel_module_detail/input.xlsx.canonical.json` 与对比口径，固化为本仓库 tests/integration 的黄金用例。

## 3. Word：从固定 demo 升级为可配置模板引擎

### 3.1 现状

当前 `WordTemplateFiller::FillAndVerify(...)`（文件：`OfficeHelperCpp/src/api/word_template_filler.cpp`）具备：

- 跨 run 文本替换（段落内拼接 `w:t` 节点序列后按区间替换，尽量保持样式）。
- 插图写入与关系更新的基础能力（能写入 `word/media/*`，并维护 `document.xml.rels` 等）。

但它仍是固定 demo：

- 占位符集合固定（Version/Name/Action/ImgDevFrontlooking）。
- 处理范围固定（只遍历 `word/document.xml`）。
- 不支持 header/footer。
- 不支持书签/定位信息输出。

### 3.2 目标能力拆分

新增组件：`WordTemplateEngine`（建议在 `OfficeHelperCpp/src/api` 或 `OfficeHelperCpp/src/core` 下落地）。

核心接口建议：

- 输入：
  - `input_docx_path`
  - `replacements`: `map<string,string>`
  - `images`: `[{placeholder_or_bookmark, image_path, sizing}]`
  - `options`: `include_headers=true/false`, `include_footers=true/false`, `emit_report=true/false` 等
- 输出：
  - `output_docx_path`
  - `report.json`（可选）：替换命中数、图片写入关系 id、书签/定位信息等

### 3.3 parts 遍历策略

最低可行覆盖：

- `word/document.xml`
- `word/header*.xml`
- `word/footer*.xml`

实现建议：

1. 打开 docx（zip）。
2. 枚举 `word/*.xml`，筛选 document/header/footer。
3. 对每个 part 执行“段落内跨 run 替换”算法（复用现有 ReplaceRangeAcrossTextNodes）。
4. 对图片插入：在目标 part 对应的 `*.rels` 写入关系，并在 `word/media/` 写入二进制。
5. 对书签：在指定位置插入 `w:bookmarkStart` / `w:bookmarkEnd`（需要定义定位点来源：占位符、搜索文本、结构路径等）。

### 3.4 测试与验收

- 回归：以 `docs/modify/16_word_template_fill_dataflow_comparison.md` 的检查项作为验收清单子集（至少 header/footer 不残留占位符）。
- 单测：跨 run 替换、space preserve、图片关系写入、bookmark 插入。

## 4. PPTX：新增 slide -> image 渲染（去 COM）

### 4.1 新增 CLI 模式

在 `OfficeHelperCpp/src/demo_main.cpp` 增加新模式（示例名）：

- `--mode render-pptx --input <pptx> --output <dir>`

输出目录建议结构：

- `<dir>/render_report.json`：每页元信息与错误
- `<dir>/rendered/slide-001.png ...`
- `<dir>/stdout.txt`、`<dir>/stderr.txt`（若使用外部引擎）
- `<dir>/engine_name_version.txt`（引擎与版本锁定，便于复现与合规）

### 4.2 引擎封装与可观测

如果采用外部引擎（调研建议 LibreOffice headless），需要封装：

- 参数构造（含工作目录、输出路径）
- 超时与失败归因
- stdout/stderr 落盘

### 4.3 回归口径

渲染回归需定义可执行标准（写入测试/验收文档）：

- 像素级 diff（允许阈值）或版式级 diff（更复杂但更语义）。

最低可落地：像素级 diff + 阈值，并固化 baseline 到 artifacts。
