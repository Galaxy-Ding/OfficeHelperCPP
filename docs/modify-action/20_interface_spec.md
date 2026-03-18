# 接口规范
生成日期: 2026-03-18

本文件固化 `OfficeHelperCppDemo.exe` 当前对外 CLI 契约，重点覆盖本轮整改新增或变更的接口。

## 1. 通用约定

- 成功退出码: `0`
- 失败退出码: 非 `0`
- 失败时应保留可诊断信息:
  - `stdout.txt`
  - `stderr.txt`
  - `run_meta.json`
- Windows PowerShell 5.1 下，如需稳定 JSON 输出，优先使用 `--output <path>`，避免直接将原生命令 stdout 重定向到文件。

## 2. Word 模板填充

### 2.1 CLI

```bash
OfficeHelperCppDemo --mode fill-word-template --input <template.docx> --output <filled.docx> --config <request.json> [--report <report.json>]
```

参数:
- `--input`: 输入模板 DOCX
- `--output`: 输出 DOCX
- `--config`: 模板填充请求 JSON
- `--report`: 可选，输出填充报告 JSON

### 2.2 请求 JSON

最小结构:

```json
{
  "options": {
    "include_headers": true,
    "include_footers": true
  },
  "replacements": [
    { "key": "{{NAME}}", "value": "Alice", "scope": "document" }
  ],
  "images": [
    {
      "placeholder": "{{IMG_1}}",
      "image_path": "D:/path/to/image.png",
      "scope": "document",
      "width_emu": 1905000,
      "height_emu": 1143000
    }
  ],
  "bookmarks": [
    {
      "name": "BM_CAPTURE",
      "anchor_text": "TargetText",
      "scope": "document",
      "placement": "around"
    }
  ]
}
```

字段说明:
- `scope`: `all | document | header | footer | <exact part path>`
- `placement`: `before | after | around`
- `include_headers`: 是否处理 `word/header*.xml`
- `include_footers`: 是否处理 `word/footer*.xml`

### 2.3 报告 JSON

报告字段最小集:

```json
{
  "ok": true,
  "error": null,
  "processed_part_count": 3,
  "text_replacement_count": 3,
  "image_insert_count": 1,
  "bookmark_insert_count": 1,
  "processed_headers": true,
  "processed_footers": true,
  "modified_parts": [],
  "unresolved_placeholders": [],
  "part_reports": [],
  "bookmark_reports": []
}
```

## 3. PPTX 渲染出图

### 3.1 CLI

```bash
OfficeHelperCppDemo --mode render-pptx --input <input.pptx> --output <output_dir> [--soffice <path>] [--render-timeout-sec <n>]
```

参数:
- `--input`: 输入 PPTX
- `--output`: 输出目录
- `--soffice`: 可选，指定 LibreOffice `soffice.com/soffice.exe`
- `--render-timeout-sec`: 可选，超时秒数，默认 `300`，`0` 表示不超时

`--soffice` 未提供时，程序按以下顺序解析:
- CLI 显式传入路径
- 环境变量 `OFFICEHELPER_SOFFICE`
- 常见安装目录 / PATH

### 3.2 输出目录结构

最小产物集:

- `<output_dir>/render_report.json`
- `<output_dir>/rendered/slide-001.png`
- `<output_dir>/engine_name_version.txt`
- `<output_dir>/stdout.txt`
- `<output_dir>/stderr.txt`

### 3.3 render_report.json 关键字段

```json
{
  "tool": "PptxRenderer",
  "engine": "libreoffice",
  "status": "ok",
  "input_pptx": "D:/path/input.pptx",
  "output_dir": "D:/path/output_dir",
  "slide_count": 1,
  "duration_ms": 14735,
  "soffice_path": "D:/path/soffice.com",
  "soffice_version": "LibreOffice 26.2.1.2 620(Build:2)",
  "process": {
    "started": true,
    "exit_code": 0,
    "timed_out": false,
    "duration_ms": 13613
  },
  "slides": [
    {
      "index": 1,
      "ok": true,
      "dst": "D:/path/output_dir/rendered/slide-001.png"
    }
  ]
}
```

## 4. 当前验收基线对应样例

### Word

- 自动化验证: `OfficeHelperCppTest_WordRoundTrip.exe`

### PPTX render

- 验收样例目录: `docs/all-test/render-pptx-20260318-acceptance/`
- 样例输入: `test_ppt/all/_verify_tmp/sample_001.pptx`
- 样例引擎: LibreOffice 26.2.1.2
