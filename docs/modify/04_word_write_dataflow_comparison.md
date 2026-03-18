# Word 写入数据流对比报告（占位符替换）

## 测试对象
- 模板: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\template\發包規範_20251107.docx`
- 旧输出: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_write\old.docx` (OpenXML: 替换 + 书签 + 可选插图)
- 新输出: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_write\new.docx` (OfficeHelperCPP create-word + operations)

## 重要约束（本次调研结论核心）
- OfficeHelperCPP 当前 `replace_text` 操作需要 `paragraph_index`，且仅作用于 `word/document.xml`。
- 当前工程旧实现会替换 header/footer，并为替换项插入书签用于“替换报告截图定位”；OfficeHelperCPP 暂无书签插入 op。

## 替换结果（按 docx part 检查占位符是否仍存在）

### Part: `word/document.xml`

| Placeholder | Old contains? | New contains? | New paragraph hits |
|---|---:|---:|---|
| `Action` | NO | NO | `3,71,209,527` |
| `ImgDevFrontlooking` | NO | YES | `` |
| `Name` | NO | NO | `3,20,71,209,230,527` |
| `ProjectCode` | NO | NO | `` |
| `Version` | NO | NO | `8` |

### Part: `word/header1.xml`

| Placeholder | Old contains? | New contains? |
|---|---:|---:|
| `Action` | NO | NO |
| `ImgDevFrontlooking` | NO | NO |
| `Name` | NO | NO |
| `ProjectCode` | NO | YES |
| `Version` | NO | NO |

### Part: `word/footer1.xml`

| Placeholder | Old contains? | New contains? |
|---|---:|---:|
| `Action` | NO | YES |
| `ImgDevFrontlooking` | NO | NO |
| `Name` | NO | YES |
| `ProjectCode` | NO | NO |
| `Version` | NO | NO |

## Diff 产物
- `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_write\word_replacement_diff.json`

## 结论
- 如果新输出仍包含占位符，通常原因是: 该占位符出现在 header/footer 或其他 part；或者占位符跨 run/字段结构导致简单 replace 未命中。
- 即便替换命中，若需要维持“替换报告截图定位”，仍需要新增: 书签插入能力（OfficeHelperCPP 扩展，或保留 OpenXML 在报告链路）。
