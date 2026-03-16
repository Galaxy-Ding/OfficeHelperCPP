# Word 文档索引（Patch/CRUD MVP）

本目录专注 Word（`.docx`）的 Patch/CRUD MVP：`ReplaceText`、`InsertImage`、`UpdateTableCell`，并补齐该子域的“需求-设计-实现-测试-验收-排障”闭环文档。

对齐现状：

- 读取：`OfficeHelperCpp/src/api/word_reader.cpp` 已输出 `semantic.lines`、`semantic.images`、`semantic.tables`，并支持“无损 roundtrip 包字节” (`package.docx_bytes_base64`)。
- 写入：`OfficeHelperCpp/src/api/word_writer.cpp` 已支持 `operations`：`set_paragraph_text`、`replace_text`、`set_table_cell_text`、`insert_image`。

## 标准交付文档

1. [01-需求说明书.md](01-需求说明书.md)
2. [02-架构设计文档.md](02-架构设计文档.md)
3. [03-接口文档设计.md](03-接口文档设计.md)
4. [04-代码修改说明文档.md](04-代码修改说明文档.md)
5. [05-测试文档.md](05-测试文档.md)
6. [06-验收文档.md](06-验收文档.md)
7. [07-验收报告.md](07-验收报告.md)
8. [08-故障排查文档.md](08-故障排查文档.md)

## 旧版草案（已被上面文档吸收，可不再阅读）

1. [01-MVP范围与里程碑.md](01-MVP范围与里程碑.md)
2. [02-Patch格式与选择器.md](02-Patch格式与选择器.md)
3. [03-实现设计与改动点.md](03-实现设计与改动点.md)
4. [04-测试用例与验收.md](04-测试用例与验收.md)
