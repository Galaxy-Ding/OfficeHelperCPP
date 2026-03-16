# Word Patch/CRUD MVP 范围与里程碑

## 1. MVP 目标

在“结构化 JSON”层对 Word 内容做可控修改，并写回 docx：

- ReplaceText：替换指定范围的文本（MVP 先支持段落内、或按段落索引）
- InsertImage：在指定位置插入图片（MVP 以“锚点/占位符”或“段落索引”）
- UpdateTableCell：更新表格指定单元格文本（MVP 以表格序号 + 行列）

关键约束：

- ReplaceText/UpdateTableCell 必须保留原有格式与结构（不允许通过重建段落/单元格来实现）。

## 2. 不做/延后（MVP 之外）

- 复杂样式编辑（run 级别字体/颜色/强调等）
- 浮动图片（anchor）、环绕方式、裁剪
- 跨 header/footer/footnotes/endnotes/comments 的编辑
- 复杂表格样式、合并单元格编辑

## 3. 成功标准

1. 对同一个输入 docx：
   - Analyze 生成 JSON（包含 `package.docx_bytes_base64`）
   - 在 JSON 的 `operations` 中加入 Patch 操作
   - WriteFromJson 输出 docx
2. 输出 docx 能被 Word 打开且无修复提示
3. 输出 docx 再 Analyze，可在 `semantic` 中观察到变更结果

## 4. 分阶段里程碑（建议）

### M1：ReplaceText（段落级）

- 新增 `replace_text` 操作
- 支持按 `paragraph_index` 在段落内替换（不重建段落）
- 可选：支持 `find/replace`（段落内替换）

### M2：UpdateTableCell（基础）

- WordReader：补充 `semantic.tables`（至少能定位表格序号、行列、单元格文本）
- WordWriter：新增 `set_table_cell_text`（按 table_index/row/col）

### M3：InsertImage（基础 inline）

- WordWriter：新增 `insert_image`（inline picture）
- 支持锚点：
  - 方案 A：按 `paragraph_index`，在该段落末尾追加图片 run
  - 方案 B：按 `placeholder_text`，用图片替换占位符 run
