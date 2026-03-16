# 系统架构设计文档

## 1. 设计原则

- 无损优先：未修改内容必须“按原样保留”，避免全量重写导致漂移。
- 可编辑优先：JSON 要能稳定定位到 Excel 内部对象，并能定点回写。
- 可扩展：对未建模元素先做到“不丢失”，逐步扩大可编辑覆盖面。
- 可测试：转换与回写要可自动化验证（L1 口径）。

## 2. 总体架构（推荐：OOXML 包级 Round-trip）

针对 `.xlsx/.xlsm`，将 Excel 视为“ZIP 包 + XML parts + 二进制资源 + relationships”。核心策略：

1. 读取阶段：解包并建立 **manifest**（parts 清单、ContentTypes、rels 图）。
2. 抽象阶段：对“可编辑域”构建结构化 JSON（如单元格、样式、图片锚点、表格定义）。
3. 保真阶段：对“暂不建模域”保存原始 part（内联或 sidecar 引用），以便回写时原样复制。
4. 回写阶段：以原始包为基准，复制所有未改 parts；对变更点应用精确补丁并更新必要的关系与索引。

该架构的关键点是：**默认不重新序列化整个文件**，而是“复制 + 补丁”，从而使无损可被验证。

## 3. 模块划分

1. Package I/O（包读写）
   - 解析 ZIP/OPC：列出 parts、读取/写入二进制与 XML
   - 读取/维护 `[Content_Types].xml` 与 `_rels/.rels`
2. Relationship Graph（关系图）
   - 建立 `*.rels` 依赖图：sheet -> drawing -> image，sheet -> table，workbook -> styles/sharedStrings/theme 等
3. OOXML Parsers（可编辑域解析器）
   - Workbook/Sheets：维度、视图、冻结窗格、筛选、合并等
   - Cells：值/类型/公式、sharedStrings 引用、样式引用（xfId）
   - Styles：number formats、fonts、fills、borders、cellXfs
   - Drawings/Images：anchor、extents、rId 资源定位
   - Tables（ListObject）：table 定义与 autoFilter
   - Header/Footer：文本与资源引用（高风险项分阶段）
4. JSON Codec（JSON 编解码）
   - 读写规范化 JSON（字段语义化、按行组织）
   - 可选 sidecar：assets 与 raw parts 的引用策略
5. Patch Engine（补丁引擎）
   - 将“JSON 变更”映射为对某些 parts 的 XML patch 与二进制替换
   - 维护：rels 更新、content types 更新、id 分配策略
6. Verifier（无损/差异验证）
   - L1 校验：基于 part hash 的差异分析与白名单
   - 修改回写校验：差异归因（只允许相关 parts 变化）
7. CLI/Integration（命令行与集成）
   - `excel2json`, `json2excel`, `verify`, `diff-report`
   - 未来可被 C++ 主工程调用（子进程或库嵌入）

## 4. 数据流（文本版）

1. `excel2json`
   - Input Excel -> Unzip -> Build manifest/rels -> Parse editable domain -> Emit `A.json` (+ sidecar)
2. `json2excel`
   - Load `A.json` (+ sidecar) -> Determine change set -> Copy original parts -> Apply patches -> Repack -> Output Excel
3. `verify`
   - Compare original vs roundtrip -> Part-level diff -> Report

## 5. 技术栈选型（原则性结论）

为满足“无损 + 可编辑”，优先选择能操作 OOXML 包与 XML 的技术栈，而不是仅依赖高层 Excel 读写库：

- 推荐核心能力：ZIP/OPC、XML 解析与修改、关系文件维护、二进制资源管理。
- 高层库（openpyxl、xlsxwriter 等）可用于辅助读取某些结构，但不应作为“整体写回”的唯一手段。

语言建议：

- Python：开发效率高，适合构建原型与工具链（CLI、验证器、差异报告）。
- C++：若后续需要与现有 OfficeHelperCpp 深度集成，可将包级逻辑迁移/复刻到 C++（libzip + XML parser）。

## 6. 扩展机制

- 插件式解析器：每类元素（图片、表格、页眉页脚等）以“part 类型/路径匹配 + 解析/补丁实现”注册。
- JSON `extensions` 字段：允许按命名空间增加字段，避免破坏兼容。

## 7. 工程落地（截至 2026-03-13）

已在 `OfficeHelperCpp` 中实现并可运行的最小链路：

- Excel -> ExcelJsonV0：导出 `package.parts/relationships/contentTypes`，并尽量从现有语义 JSON 映射 `sheets[].rows/cells`。
- ExcelJsonV0 -> Excel：支持从 `package.parts[].storage.inlineBase64` 重建 ZIP；当存在 `operations[]` 时复用现有 patch 引擎。
- Verifier：提供 L1（part-level sha256）校验与差异报告。

对应入口：

- C++ API：`OfficeHelper::OfficeHelperWrapper`（`AnalyzeExcelToExcelJsonV0` / `WriteExcelFromJson` / `VerifyExcelRoundtripL1`）
- CLI：`OfficeHelperCppDemo --mode excel2json|json2excel|verify-excel`
