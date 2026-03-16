# Excel Patch/CRUD MVP 范围与里程碑

## 1. MVP 目标

围绕 Excel 的“表格数据”实现可控修改并写回 xlsx：

- UpdateTableCell：单元格增删改（值/公式/样式/数值格式）
- ReplaceText：对指定 sheet/range 内单元格字符串做搜索替换

说明：

- Excel 的“表格”概念在 MVP 内等价为：sheet + cell/range（并不强依赖 Excel Table 对象）。

## 2. 不做/延后（MVP 之外）

- 插入图片（drawing parts）与图表修改
- 复杂样式（条件格式、主题色、富文本 runs）
- 跨文件外链的修复与重写

## 3. 分阶段里程碑（建议）

### M1：UpdateTableCell（直接映射现有 writer）

- `set_cell_value`
- `clear_cell`（删除：清空单元格内容；可选清空样式）
- `set_cell_formula`
- `set_cell_style`（直接引用 style_id）
- `set_cell_format`（按属性生成/复用样式并应用到单元格）
  - 字体：font.name
  - 字号：font.size
  - 字体颜色：font.color
  - 字体样式：font.bold / font.italic / font.underline / font.strike
  - 单元格填充：fill.color（MVP：纯色填充）
  - 数值格式：number_format.numFmtId 或 number_format.format_code

### M2：ReplaceText（展开为 set_cell_value）

- 读取 JSON 中的 cell 值（依赖 ExcelReader semantic profile）
- 对匹配的 cell 生成新的 `set_cell_value` operations（可选同时下发 `set_cell_format`）
