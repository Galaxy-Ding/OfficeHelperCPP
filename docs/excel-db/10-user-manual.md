# 使用手册（M3 最小链路已落地）

截至 2026-03-13：已在 `OfficeHelperCpp` 中落地 ExcelJsonV0 的导出、回放/回写与 L1（part-level）校验，并提供命令行工具 `OfficeHelperCppDemo`。

## 1. 构建

本仓库已包含可用的 CMake 工程 `OfficeHelperCpp/`。若你本地已有构建目录，可直接在对应的 `bin/<Config>/` 下找到可执行文件。

## 2. 命令行（OfficeHelperCppDemo）

以下示例以 Release 构建产物为例：

### 2.1 Excel -> ExcelJsonV0

```bash
OfficeHelperCppDemo --mode excel2json --input A.xlsx --output A.exceljsonv0.json --profile semantic_l1
```

说明：

- 支持两种存储模式：
  - `--storage inline`（默认）：JSON 内联 Base64（文件可能很大）
  - `--storage sidecar`：JSON 仅保存索引与 hash，parts 写入 sidecar 目录
- `--profile` 控制读取语义视图（用于填充 `sheets[].rows/cells`），不影响 `package.parts` 的原始 part 保存。

sidecar 示例：

```bash
OfficeHelperCppDemo --mode excel2json --input A.xlsx --output A.exceljsonv0.json --storage sidecar --sidecar-dir A.exceljsonv0.json.sidecar
```

### 2.2 ExcelJsonV0 -> Excel（回放/回写）

```bash
OfficeHelperCppDemo --mode json2excel --input A.exceljsonv0.json --output A.roundtrip.xlsx
```

说明：

- 若 JSON 中包含 `package.parts[].storage.inlineBase64` 且无 `operations[]`，会直接重建 ZIP（用于“未修改回放”链路）。
- 若 JSON 中为 sidecar（`package.storage.mode=sidecar`），会从 `package.storage.sidecarDir` + `part.storage.sidecarPath` 读取 bytes 并重建 ZIP。
- 若 JSON 同时包含 `operations[]`，会先重建临时 xlsx，再复用现有 patch 引擎写回。

### 2.3 L1 无损校验（part-level sha256）

```bash
OfficeHelperCppDemo --mode verify-excel --original A.xlsx --roundtrip A.roundtrip.xlsx --output A.verify.json
```

输出为 JSON 报告，包含：

- `passed`
- `missing_parts` / `extra_parts`
- `mismatched_parts[]`（逐 part 的 sha256 差异）

允许变化白名单（前缀 allowlist）：

当你已知“只改了某些 parts”，可以在校验时加入 `--allow-part-prefix`（可重复），让校验忽略这些前缀下的差异并给出 `ignored_*` 列表：

```bash
OfficeHelperCppDemo --mode verify-excel --original A.xlsx --roundtrip A.edited.xlsx --output A.verify.json --allow-part-prefix xl/worksheets/
```

## 3. 如何修改 JSON（当前实现状态）

当前阶段（M3）以“未修改回放 L1 通过”为目标，结构化编辑能力仍在后续里程碑逐步完善。若需要“可编辑回写”，目前可通过 legacy 的 `operations[]` 补丁表达来实现部分单元格/样式/合并等回写（见范围与计划）。

### 3.1 operations[]（当前可用的最小回写能力）

`operations[]` 位于 JSON 顶层（与 ExcelJsonV0 结构可并存）。每条 operation 需要通过以下之一定位工作表：

- `sheet_path`（优先）：例如 `xl/worksheets/sheet1.xml`
- `sheet_index`（1-based）：例如 `1`
- `sheet_name`：例如 `Sheet1`

已支持（截至 2026-03-13）：

- 单元格：
  - `set_cell_value`：设置单元格值（字符串会写入 `inlineStr`）
  - `clear_cell`：清空单元格（可选 `clear_style`）
  - `set_cell_formula`：设置公式（可选 `cached_value`、`result_type`）
  - `set_cell_style`：设置 cell 的 `s` 样式 id
  - `set_cell_format`：最小格式补丁（会修改 `xl/styles.xml`，并更新 cell 的 `s`）
- 合并：
  - `set_merge`：`mode=add|remove`，对 `mergeCells` 增删
- 行/列属性（M4）：
  - `set_row` / `set_row_props`：`row`（或 `r`），可选 `height`、`hidden`
  - `set_col` / `set_col_props`：`col`（或 `min/max`），可选 `width`、`hidden`

示例：

```json
{
  "source_file": "A.xlsx",
  "operations": [
    { "type": "set_cell_value", "sheet_index": 1, "cell": "A1", "value": "hello" },
    { "type": "set_cell_formula", "sheet_index": 1, "cell": "B1", "formula": "SUM(1,2)", "cached_value": 3 },
    { "type": "set_merge", "sheet_index": 1, "range": "A1:B1", "mode": "add" },
    { "type": "set_row", "sheet_index": 1, "row": 2, "height": 18.0, "hidden": true },
    { "type": "set_col", "sheet_index": 1, "col": 2, "width": 12.0, "hidden": true }
  ]
}
```

## 4. 常见问题

### 4.1 为什么 JSON 文件很大？

因为 `inline` 模式会把所有 OPC parts（包括图片等二进制）进行 Base64 内联。若希望 JSON 更小，请使用 `--storage sidecar` 导出。
