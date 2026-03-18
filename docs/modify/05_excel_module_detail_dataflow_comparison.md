# Excel 读取数据流对比报告（模组明细计算）

## 测试对象
- 输入 XLSX: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_write\old\task1_Page0.xlsx`
- OfficeHelperCPP canonical: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_module_detail\input.xlsx.canonical.json`

## 对比方法
- 旧实现: `ModuleDetailService.CalculateAllModuleDetailFields` (ClosedXML 读取单元格，并尝试 `RecalculateAllFormulas`)
- 新实现候选: `extract-excel --profile semantic_l1` -> probe 读取指定 A1 单元格 -> 按相同计算规则执行 cell/sum/expression/constant

## 结果摘要
- 旧字段数: `69`
- 新字段数: `69`
- 字段值不一致数: `50`
- 旧有但新缺失字段: `0`
- 新有但旧缺失字段: `0`

## Diff 产物
- `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_module_detail\module_detail_diff.json`

## 关键发现（阻断项线索）
- 本次样例中，多个关键单元格为公式单元格；ClosedXML 旧实现会 `RecalculateAllFormulas` 得到计算值。
- OfficeHelperCPP canonical 在这些单元格上只提供了 `f`（公式文本），但没有提供 `v/value`（缓存计算结果），因此仅靠 canonical 无法得到与旧实现一致的数值。

代表性证据（从 canonical JSON 抽样）：
- canonical JSON: E26 has formula but no cached value (keys: f,s). f='設計開發段-01-V1.6'!M12+'設計開發段-01-V1.6'!M16+'設計開發段-01-V1.6'!M20+'設計開發段-01-V1.6'!M24+'設計開發段-01-V1.6'!M35+'設計開發段-01-V1.6'!M41
- canonical JSON: E27 has formula but no cached value (keys: f,s). f='設計開發段-01-V1.6'!N29+'設計開發段-01-V1.6'!N41
- canonical JSON: E38 has formula but no cached value (keys: f,s). f='設計開發段-01-V1.6'!M54
- canonical JSON: E40 has formula but no cached value (keys: f,s). f='設計開發段-01-V1.6'!M57

## 结论
- 如果 diff=0，则说明 OfficeHelperCPP 的 Excel canonical 单元格值流足以替代 ClosedXML 读取，用于当前“按配置读 A1 单元格 -> 计算字段”的场景。
- 若存在差异，优先排查公式重算（旧侧可能重算成功但新侧无法计算，只能读取缓存值/或没有缓存值）、数值解析规则（千分位/百分比/科学计数法）、以及目标 sheet 选择策略。
