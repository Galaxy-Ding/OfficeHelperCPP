# Excel Patch 格式与选择器（MVP）

## 1. 总体约定

与现有 writer 对齐：

- Excel JSON 顶层使用 `operations` 数组
- 每个 operation 必须能映射到 `excel_writer.cpp` 已支持的类型，或由“Patch 预处理器”展开成这些类型

## 2. 选择器（Selector）MVP

ExcelWriter 侧目前通过 operation 里的 sheet 信息来解析目标 sheet（见 `ResolveSheetPath`）。

MVP 建议统一使用：

- `sheet_name`：工作表名（推荐）
- `sheet_index`：工作表序号（备选）
- 单元格：`cell`（A1，如 "B2"）
- 区域：`range`（A1:A9）

## 3. Operation 规范（MVP）

### 3.1 UpdateTableCell（设置单元格值）

```json
{
  "type": "set_cell_value",
  "sheet_name": "Sheet1",
  "cell": "B2",
  "value": "hello"
}
```

value 支持：

- string/number/bool/null（由 writer 侧转成字符串或数值类型）

### 3.2 UpdateTableCell（设置公式）

```json
{
  "type": "set_cell_formula",
  "sheet_name": "Sheet1",
  "cell": "C2",
  "formula": "SUM(A1:A10)"
}
```

### 3.3 ReplaceText（MVP 作为“逻辑操作”，需要展开）

ReplaceText 建议作为一个高层 operation，执行前先被展开为一组 `set_cell_value`：

```json
{
  "type": "replace_text",
  "sheet_name": "Sheet1",
  "range": "A1:D20",
  "find": "旧",
  "replace": "新",
  "replace_all": true
}
```

展开规则（MVP）：

- 仅对“字符串单元格”生效
- 仅替换单元格显示文本（不触碰公式单元格）

### 3.4 UpdateTableCell（删除/清空单元格）

```json
{
  "type": "clear_cell",
  "sheet_name": "Sheet1",
  "cell": "C3",
  "clear_style": false
}
```

### 3.5 UpdateTableCell（设置样式：引用 style_id）

```json
{
  "type": "set_cell_style",
  "sheet_name": "Sheet1",
  "cell": "B2",
  "style_id": 3
}
```

### 3.6 UpdateTableCell（设置格式：font/fill/number_format）

```json
{
  "type": "set_cell_format",
  "sheet_name": "Sheet1",
  "cell": "B2",
  "font": { "name": "Calibri", "size": 12, "bold": true, "italic": false, "underline": true, "strike": false, "color": "#FF0000" },
  "fill": { "color": "#FFFF00", "pattern": "solid" },
  "number_format": { "format_code": "0.00" }
}
```

### 3.7 set_merge（合并/取消合并）

```json
{
  "type": "set_merge",
  "sheet_name": "Sheet1",
  "range": "A1:C1",
  "mode": "add"
}
```

## 4. 执行语义

建议实现顺序：

1. 预处理：把 `replace_text` 展开为 `set_cell_value`
2. 将展开后的 operations 交给现有 ExcelWriter 执行
