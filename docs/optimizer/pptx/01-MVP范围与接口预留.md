# PPTX Patch/CRUD（后续阶段）MVP 范围与接口预留

## 1. 为什么后做

相比 Word/Excel：

- PPT 的元素层级与布局更复杂（shape tree、layout/master、占位符、theme）
- Writer 已经较成熟，但“增量编辑”需要更稳定的元素 id 与选择器体系

## 2. 预留 Patch 方向（建议）

与 Word/Excel 一致，仍沿用 `operations`（或 `commands`）数组，但 selector 以：

- `slide_index` 或 `slide_id`
- `shape_id`（需要在 Analyze JSON 中稳定输出）

操作类型预留：

- `replace_text`（shape 内）
- `replace_image`（picture）
- `add_slide`、`delete_slide`

## 3. 与现有 JSON 模型对齐

后续以你们现有 `PresentationJsonData/SlideJsonData/ShapeJsonData/TableJsonData` 为核心数据结构，Patch 直接作用于该模型，然后由 writer 落盘。

