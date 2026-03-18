# Excel 写入数据流对比报告（模板按单元格写值）

## 测试对象
- 模板: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\tools\OfficeHelperMigrationProbe\bin\Release\net6.0-windows\template\template_mozumingxi.xlsx`
- 旧输出: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_write\old\task1_Page0.xlsx` (ClosedXML)
- 新输出: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_write\new\task1_table-0.xlsx` (OfficeHelperCPP json2excel ops)

## 数据流（旧 vs 新）
- 旧实现（ClosedXML）:
  - 打开模板 -> 按地址写入 -> 类型推断（number / datetime / string）-> SaveAs 输出
- 新实现（OfficeHelperCPP）:
  - 生成 operations JSON（`set_cell_value`）-> `json2excel` 写回 -> 输出 XLSX

## 本次写入规则（为了与旧实现一致）
- 空字符串值跳过（不生成 `set_cell_value`），与当前 `ClosedXmlExcelProcessor` 行为保持一致。
- 数字字符串按 InvariantCulture 解析为 number。
- 日期字符串按 InvariantCulture 解析为 DateTime，并写入 OA Date double（例如 `2026-03-16` -> `46097`），以匹配 ClosedXML 写入 DateTime 的存储语义。

## 结果摘要
- 发生不一致的单元格数: `0`

## Diff 产物
- `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_write\patched_cells_diff.json`

## 结论
- 若 patched cells 全一致，说明 OfficeHelperCPP 的 operations 写回可覆盖当前 ClosedXML 的核心写入语义（按地址写值，保留模板样式）。
- 若不一致，优先排查数值/日期类型转换与单元格格式化差异。
