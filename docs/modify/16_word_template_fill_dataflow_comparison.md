# Word 模板填充/插图/页眉页脚 替换调研（Old(OpenXML) vs OfficeHelperCPP WordRunner）

生成时间: 2026-03-17 11:04:23

## 输入与产物
- 模板: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\template\發包規範_20251107.docx`
- ArtifactsDir: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_template_fill`
- 旧输出(OpenXML): `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_template_fill\old_openxml_filled.docx`
- 新输出(OfficeHelperWordRunner word_fill_test): `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\word_template_fill\new_officehelpercpp_wordrunner_filled.docx`

## 检查项（按“是否可完全替换”关键点）
- 文本替换是否支持跨 run（模板内 `Action` 常被拆分为 `A` + `ction`）
- 是否覆盖 `word/header*.xml` / `word/footer*.xml`（本工程现有实现会替换）
- 是否支持插图（ImgDev*）以及关系/媒体 part 的写入

## 结果对比（占位符残留计数，按 docx part）

统计口径：
- `TextCount`：只统计 `w:t` 文本节点内容中的命中次数（用于判断“占位符文本是否还在”）。
- `RawXmlCount`：对整个 part 的 XML 做子串计数（会把属性/描述字段也算进去，用于解释类似插图的 `descr` 元数据）。

| Part | Placeholder | Old TextCount | New TextCount | Old RawXmlCount | New RawXmlCount | 结论(TextCount) |
|---|---:|---:|---:|---:|---:|---|
| `word/document.xml` | `Action` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/document.xml` | `ImgDevFrontlooking` | 0 | 0 | 0 | 2 | OK (both removed) |
| `word/document.xml` | `Name` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/document.xml` | `ProjectCode` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/document.xml` | `Version` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/footer1.xml` | `Action` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/footer1.xml` | `ImgDevFrontlooking` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/footer1.xml` | `Name` | 0 | 1 | 0 | 1 | GAP (new kept) |
| `word/footer1.xml` | `ProjectCode` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/footer1.xml` | `Version` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/header1.xml` | `Action` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/header1.xml` | `ImgDevFrontlooking` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/header1.xml` | `Name` | 0 | 0 | 0 | 0 | OK (both removed) |
| `word/header1.xml` | `ProjectCode` | 0 | 1 | 0 | 1 | GAP (new kept) |
| `word/header1.xml` | `Version` | 0 | 0 | 0 | 0 | OK (both removed) |

## 图片/关系写入对比（粗粒度）

| 指标 | Old(OpenXML) | New(WordRunner) | 说明 |
|---|---:|---:|---|
| `word/media/*` 文件数 | 8 | 9 | 仅粗略判断“是否新增 media part” |
| document.xml.rels 图片关系数(contains `relationships/image`) | 8 | 8 | 仅粗略统计，非精确 schema 校验 |

## 结论（是否可完全替换）

- `OfficeHelperWordRunner word_fill_test` 能证明 OfficeHelperCPP 具备“跨 run 文本替换 + 插图”的基础实现，但该任务是固定 demo（占位符集合固定、替换值随机、且只处理 `word/document.xml`）。
- 对于本工程真实链路：现有 `OpenXmlWordProcessor` 会处理 header/footer，并支持按业务字段集替换、插图、以及可选书签输出（用于后续截图定位）。WordRunner demo 无法直接覆盖这些功能，因此不能作为“完全替换”的落地方案。
- 若坚持全替换：需要扩展 OfficeHelperCPP Word operations/runner，至少补齐 header/footer 遍历 + 可配置 key->value 替换 +（可选）书签/定位信息输出；否则只能接受混合方案（保留 OpenXML）。
