# optimizer 文档索引

本目录用于沉淀“Office 结构化数据 + 可编辑 API + 跨语言 C ABI”的一整套可落地设计与交付文档，覆盖需求到验收的闭环。

## 文档列表

1. [01-需求说明书.md](01-需求说明书.md)
2. [02-架构设计文档.md](02-架构设计文档.md)
3. [03-接口设计文档-CPP.md](03-接口设计文档-CPP.md)
4. [04-接口设计文档-CABI-CSharp.md](04-接口设计文档-CABI-CSharp.md)
5. [05-代码修改说明文档.md](05-代码修改说明文档.md)
6. [06-测试文档.md](06-测试文档.md)
7. [07-验收文档.md](07-验收文档.md)
8. [08-验收报告.md](08-验收报告.md)
9. [09-故障排查文档.md](09-故障排查文档.md)

## 术语约定

- “结构化数据”：你们当前的 JSON 模型（参见 `OfficeHelperCpp/include/models/json/*`）及其版本化演进。
- “CRUD”：针对 Word/Excel/PPTX 内容的增删改查（文本、图片、表格、样式等）。
- “整文档读写”：`OfficeHelper::OfficeHelperWrapper::Analyze*To*` 与 `Write*FromJson` 一类 API。
- “增量编辑”：在结构化数据层做局部变更并落盘（建议用 Patch/Command 的方式实现）。

