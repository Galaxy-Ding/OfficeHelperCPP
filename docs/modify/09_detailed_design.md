# 详细设计说明（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 1. Excel 方案总表读取（替换点设计）

### 1.1 输入/输出契约
- 输入: `templates.excel` 配置（path/filename/sheet_name/header_row_num）
- 输出: `List<Dictionary<string, object>>`（键固定）

### 1.2 新实现核心步骤
1. 调用 `OfficeHelperCppDemo --mode extract-excel --profile semantic_l1 --output <json>`
   - 说明: PowerShell 5.1 下不建议使用 `--stdout > out.json`（可能产生 UTF-16/乱码），优先 `--output`（见 `docs/modify/artifacts/pptx_replacement/officehelpercpp_help.txt`）。
2. 解析 canonical JSON 的 `sheets[*].cells{A1: {t/v/value...}}`
3. 用 headerRow 生成 `headers` 映射，并用现有 `FindColumn` 规则定位列
4. 遍历数据行生成结果，保持与旧实现完全一致的“空行跳过”规则

### 1.3 已知兼容性坑
- canonical 表头文本异常（样例: `立项编码` -> `项编码立`）
  - 需要: 兼容别名表 + 收敛过宽正则，或推动 OfficeHelperCPP 修复
- OpenCC 资源依赖当前工作目录
  - 需要: 程序启动时固定工作目录到包含 `JiebaResource/Dictionary` 的目录，或明确资源查找路径。
  - probe 里已采取措施: `Directory.SetCurrentDirectory(AppDomain.CurrentDomain.BaseDirectory);`（见 `tools/OfficeHelperMigrationProbe/Program.cs`）。

## 2. Excel Task1 写回（替换点设计）

### 2.1 输入/输出契约
- 输入: `Dictionary<table, Dictionary<A1, string>>`
- 输出: `out.xlsx`（每个 table 一份）

### 2.2 新实现写回语义
对齐 `ClosedXmlExcelProcessor` 的类型推断与跳过规则：
- `""`：跳过，不写
- `double.TryParse` 成功：写 number
- `DateTime.TryParse` 成功：写 OA Date double
- 其他：写 string

### 2.3 operations JSON 格式
- `source_file`: 模板路径
- `operations[]`: `{type:"set_cell_value", sheet_index:<1-based>, cell:"F11", value:<string|number>}`

示例（来自 `docs/modify/artifacts/excel_write/ops_table-0.json`）:
```json
{
  "source_file": "D:\\...\\template_mozumingxi.xlsx",
  "operations": [
    { "type": "set_cell_value", "sheet_index": 1, "cell": "F11", "value": "模组名称ABC" },
    { "type": "set_cell_value", "sheet_index": 1, "cell": "G11", "value": 123.45 },
    { "type": "set_cell_value", "sheet_index": 1, "cell": "H11", "value": 46097.0 }
  ]
}
```

## 3. Excel 模组明细（公式计算阻断，决策设计）

现状: 旧实现依赖 `RecalculateAllFormulas`。

OfficeHelperCPP canonical:
- 可能仅提供 `f`（公式），不提供 `v/value`（结果）

需要做决策：
- 约束: DR-001 不允许保留“旧 provider/旧链路”的混合方案；DR-003 允许引入新的非 COM 第三方引擎（需合规）。
- 方案 A：引入第三方公式计算引擎（非 COM），在 C# 侧完成公式计算与取值
- 方案 B：扩展 OfficeHelperCPP，使其在 `extract-excel` 时可计算并填充公式单元格的 `value`
- 方案 C：受限公式解释器（仅支持当前模板公式集合），以最低成本覆盖现有模板

设计输出应包含：
- 选择方案的理由（成本/风险/可维护性）
- 覆盖的公式语法范围
- 回归验证策略（golden 输入/输出）

## 4. Word（替换点设计）

### 4.1 旧实现能力清单（OpenXmlWordProcessor）
- header/footer 替换
- 跨 run 占位符替换与格式保持
- 插图（ImgDev*）
- 插入书签用于替换报告截图定位

### 4.2 OfficeHelperCPP 当前可用能力（基于 CLI/help）
- `extract-word` / `create-word`
- operations: `replace_text`（需要 paragraph_index，且只覆盖 document.xml）

补充: 从 probe 产物看，`create-word` 输入 JSON 目前可携带的 writer 支持操作包含:
- `set_paragraph_text`
- `replace_text`
- `set_table_cell_text`
- `insert_image`
证据: `docs/modify/artifacts/word_write/template.docx.json`。

若坚持替换：
- 必须扩展 Word operations 支持:
  - part 选择（header/footer）
  - 书签插入/查询
  - 图片插入
  - run 级别文本模型（避免 paragraph_index + 简单字符串替换的脆弱性）

## 5. PPTX（替换点设计）

- 抽取: 已使用 OfficeHelperCPP
- 渲染: 当前 COM，若替换需单独设计渲染方案（不在本阶段默认范围）

## 6. CLI 调用封装（通用设计要求）

对 `OfficeHelperCppDemo.exe` 的调用建议集中到单一封装点（例如 `OfficeHelperCppCli`），并统一实现:
- 参数与工作目录管理（避免 OpenCC 资源路径问题、中文路径问题）
- stdout/stderr 落盘与错误归因
- 输出文件存在性与 JSON 基本可解析性校验
- 耗时统计与超时策略

接口与输入输出约定建议固化到: `20_interface_spec.md`。
