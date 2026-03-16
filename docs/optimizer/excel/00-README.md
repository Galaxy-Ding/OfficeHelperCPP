# Excel 文档索引（Patch/CRUD MVP）

本目录专注 Excel（`.xlsx`）的 Patch/CRUD MVP：以单元格为中心的 ReplaceText 与 UpdateTableCell（单元格更新）。

对齐现状：

- `OfficeHelperCpp/src/api/excel_writer.cpp` 已实现 `operations` 执行框架，支持：
  - `set_cell_value`
  - `set_cell_formula`
  - `set_cell_style`
  - `set_cell_format`（font/fill/number_format）
  - `clear_cell`
  - `set_merge`

因此 Excel MVP 的核心是：

1. 定义一套对外 Patch 规范（映射到现有 operation types）
2. 补充 ReplaceText（把“搜索替换”展开为一组 set_cell_value）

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
