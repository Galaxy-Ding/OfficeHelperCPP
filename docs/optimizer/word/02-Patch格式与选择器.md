# Word Patch 格式与选择器（MVP）

## 1. 总体约定

Patch 不单独作为文件格式引入，先复用你们现有 writer 的约定：

- 在 Word JSON 顶层使用 `operations` 数组（兼容 `edit_ops`）
- 每个 operation 是 object，包含 `type` 与必要参数

## 2. 选择器（Selector）MVP

WordReader 当前可稳定输出：

- `semantic.lines[*].paragraph_index`（1-based）

MVP 优先用“索引选择器”：

- `paragraph_index`：定位段落
- `table_index`：定位第 N 个表格（1-based，按 `document.xml` 出现顺序）
- `row_index`/`col_index`：定位表格单元格（1-based）

可选扩展（非 MVP，但 Patch 格式可预留）：

- `placeholder_text`：定位包含占位符的 run/text
- `match`：文本搜索（contains/regex）+ `occurrence`

## 3. Operation 规范（MVP）

### 3.1 ReplaceText（段落级）

1) 直接覆盖段落文本：

```json
{
  "type": "set_paragraph_text",
  "paragraph_index": 3,
  "text": "新内容"
}
```

2) 段落内 find/replace（新增）：

```json
{
  "type": "replace_text",
  "paragraph_index": 3,
  "find": "旧字符串",
  "replace": "新字符串",
  "replace_all": true
}
```

### 3.2 UpdateTableCell

```json
{
  "type": "set_table_cell_text",
  "table_index": 1,
  "row_index": 2,
  "col_index": 3,
  "text": "单元格新内容"
}
```

约束（MVP）：

- 行列必须在实际范围内，否则 operation 失败
- 先只改“文本内容”，不改 cell 样式

### 3.3 InsertImage（inline）

按段落索引插入：

```json
{
  "type": "insert_image",
  "paragraph_index": 5,
  "image_path": "d:/imgs/a.png",
  "width_emu": 1905000,
  "height_emu": 1143000
}
```

按占位符替换插入（推荐，更稳定）：

```json
{
  "type": "insert_image",
  "placeholder_text": "{{IMG_1}}",
  "image_path": "d:/imgs/a.png",
  "width_emu": 1905000,
  "height_emu": 1143000,
  "remove_placeholder": true
}
```

说明：

- `width_emu/height_emu` 以 EMU 表示尺寸（PPT/Word OpenXML 常用）；也可后续支持 px/mm。
- MVP 只支持插入到 `word/document.xml` 正文，不处理 header/footer。

## 4. 执行语义

1. operations 逐条顺序执行
2. 任一 operation 失败：
   - MVP 建议：整体失败（不产出部分修改结果）
   - 后续可扩展：失败可继续并返回 report（applied/skipped）
