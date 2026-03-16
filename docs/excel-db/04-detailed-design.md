# 详细设计文档（JSON 结构、映射、关键算法）

## 1. 设计目标

- JSON 可读：字段语义化，工作表数据优先“按行组织”。
- JSON 可回写：每个可编辑对象必须可稳定定位到 OOXML part 与节点（或至少定位到 part 并可重建片段）。
- 无损回环：未修改 parts 原样复制；未建模对象以 raw part 形式保留（或引用）。

## 2. JSON 顶层结构（v0 草案）

对应 Schema：`schema/excel-json.schema.json`

建议顶层字段：

- `formatVersion`：例如 `"0.1.0"`
- `metadata`：生成器信息、时间戳、源文件名、源文件 hash
- `package`：OPC/OOXML manifest（parts、rels、content types），支持 `inline/sidecar`
- `workbook`：工作簿级信息与 sheet 列表
- `styles`：样式表的结构化视图（可选：也可仅引用原始 `xl/styles.xml` 并提供结构化索引）
- `sheets[]`：每个工作表的结构化信息（rows/cells、合并、列宽行高、视图等）
- `assets`：二进制资源（图片、VBA、主题等），建议 content-addressed（sha256）
- `rawParts`（可选）：未建模/暂不编辑的 part 原始内容（xml 文本或 base64）
- `extensions`（可选）：扩展字段

## 3. 工作表数据组织（按行优先）

### 3.1 行组织结构

- `sheets[i].rows[]`：按 `r`（行号，从 1 开始）排序
- 每行包含：
  - `height`、`hidden`
  - `cells[]`：按列序（A,B,C... 或数字索引）排列

### 3.2 单元格对象（核心字段建议）

- `addr`：如 `"B3"`
- `type`：`"s"|"n"|"b"|"d"|"e"|"blank"|"formula"`
- `v`：原始值（保持类型：数字为 number，布尔为 boolean，日期为 ISO8601 字符串或 number+格式）
- `text`：显示文本（用于人类阅读与回写前对比；不作为唯一事实源）
- `formula`：如 `"SUM(A1:A3)"`（与 `type=formula` 配合）
- `styleRef`：对 `styles` 的引用（如 `xfId` 或规范化 styleId）
- `merge`：若为合并区域的一部分，记录 `masterAddr` 与 `range`
- `raw`（可选）：保留原始 XML 片段或关键属性（用于高保真回写）

> 注意：Excel 中“显示文本”依赖样式（数字格式）与本地化；`text` 适合作为审阅与 diff 辅助，但回写应以 `v/type/formula/styleRef` 为准。

## 4. 样式映射策略

### 4.1 原则

- 优先使用 OOXML 原生索引（如 cellXfs 的 `xfId`/下标）以降低重排风险。
- JSON 中可提供“易读 style 对象”，但最终回写应映射到 `styles.xml` 的受控修改：
  - 若仅修改某单元格样式：可选择“克隆并新增 xf”，避免影响复用同一 xf 的其他单元格。

### 4.2 结构化 styles 建议

- `styles.numberFormats[]`
- `styles.fonts[]`
- `styles.fills[]`
- `styles.borders[]`
- `styles.cellXfs[]`（xf 对象包含对 font/fill/border/numFmt 的引用）

## 5. 图片与 Drawing（OOXML）

### 5.1 定位与资源

典型链路：

- `sheetN.xml` -> 关系到 `drawingN.xml`（`r:id`）
- `drawingN.xml` -> `a:blip` 引用图片关系 `r:embed`
- `drawingN.xml.rels` -> 指向 `xl/media/imageX.png`

JSON 中建议记录：

- `images[]`：`id`、`sheet`、`anchor`（oneCell/twoCell + offsets）、`extents`、`rotation/crop`（若可提取）
- `assetRef`：指向 `assets[]`（sha256 + path/base64）

### 5.2 回写策略（首期建议）

- 允许“替换图片二进制”但保持 anchor/extents 不变（或按 JSON 改动更新 drawing XML）。
- 未涉及图片的 drawing parts 原样复制。

## 6. 表格（ListObject / Table）

常见链路：

- `sheetN.xml` 含 `tableParts`，通过 rel 指向 `xl/tables/tableM.xml`
- `tableM.xml` 定义范围、列、样式与 autoFilter

JSON 建议字段：

- `tables[]`：`name`、`ref`（如 `"A1:D10"`）、`headerRowCount`、`style`、`autoFilter`、`sortState`（若存在）

回写：

- 首期以“不丢失”为底线，逐步开放可编辑字段（范围/样式/筛选）。

## 7. 页眉页脚（Header/Footer）

工作表 `sheetN.xml` 可包含 `headerFooter`（odd/even/first），并可能与 VML/drawing 关系相关（尤其是图片）。

策略建议：

- 首期：结构化保存文本字段（left/center/right），并保留相关 raw parts 以保证不丢失。
- 后续：引入专用解析器处理页眉页脚图片与其关系链（高复杂度项）。

## 8. 包级 Manifest 与 Raw Parts（无损关键）

### 8.1 Manifest

JSON 必须能表示：

- part 列表（路径、contentType、hash）
- relationships（source part -> {Id, Type, Target, TargetMode}）
- content types（默认/覆盖）

### 8.2 Raw Parts

对未建模或暂不编辑的 parts，提供两种方式：

1. `rawParts` 内联（适合小文件）
2. sidecar：在 `parts/` 目录保留原始字节，JSON 仅引用路径与 hash

## 9. 关键算法（高层）

### 9.1 Excel -> JSON（OOXML）

1. 解包 ZIP
2. 解析 `[Content_Types].xml` 与 `*.rels`，生成 manifest 与关系图
3. 解析核心 parts：
   - `xl/workbook.xml` 与 `xl/_rels/workbook.xml.rels`
   - `xl/worksheets/sheet*.xml`
   - `xl/styles.xml`、`xl/sharedStrings.xml`（如存在）
   - drawings、tables、media
4. 生成结构化 `workbook/styles/sheets/assets`
5. 对未解析 parts：存入 `rawParts` 或 sidecar 引用

### 9.2 JSON -> Excel（OOXML）

1. 读取 JSON + sidecar
2. 计算变更集（哪些对象被改动，影响哪些 parts）
3. 基于原始包复制所有 parts
4. 对受影响 parts：
   - 读取原始 XML
   - 应用补丁（增删改节点/属性）
   - 更新对应 rels/content types（若新增/替换资源）
5. 重新打包输出

## 10. 版本化与兼容

- `formatVersion` 必须递增并遵循语义化版本。
- 允许 `extensions` 扩展字段；解析器对未知字段采取“忽略但保留”的策略（当 rawParts 存在时尤其重要）。

## 11. 已实现范围（截至 2026-03-13）

- ExcelJsonV0 导出：
  - `package.storage.mode=inline`
  - `package.parts[].storage.inlineBase64`（支持不依赖 source_file 的回放）
  - `package.storage.mode=sidecar` + `package.storage.sidecarDir`（减少 JSON 体积）
  - `package.parts[].storage.sidecarPath`（导出 part bytes 到 sidecar 目录）
  - `package.relationships` 与 `package.contentTypes`
  - `workbook.sheets` 与 `sheets[]` 的基础信息
  - `sheets[].rows/cells`：尽量从现有语义 JSON 视图映射（按行组织）
- ExcelJsonV0 回放/回写：
  - 无 `operations[]`：直接从 `package.parts` 重建 ZIP
  - 有 `operations[]`：先重建临时 xlsx，再复用 patch 引擎写回（最小增量）
- L1 校验：
  - 解包后逐 part 计算 sha256，对比差异并输出 JSON 报告
  - 支持 allowlist（按 part 前缀过滤差异），用于编辑回写场景的“允许变化白名单”落地

未实现（后续里程碑）：

- “修改归因白名单”（允许变化 parts 的规则化与 CI 化）
- 结构化编辑意图（`sheets/rows/cells`）到 patch engine 的自动映射
