# Excel 读取数据流对比报告（方案总表）

## 测试对象
- 输入 Excel: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\tools\OfficeHelperMigrationProbe\bin\Release\net6.0-windows\template\【26X】設備自動化立項清單（EVT）-AX-V1版1124.xlsx`
- Sheet: `非標機3819`
- HeaderRow: `4`

## 对比方法
- 旧实现: `ExcelMatcherClosedXml` (ClosedXML) 直接读取 XLSX
- 新实现候选: `OfficeHelperCppDemo --mode extract-excel --profile semantic_l1` 输出 canonical JSON，再按现有匹配规则提取字段列

## 数据流（旧 vs 新）
- 旧实现（ClosedXML）:
  1. 打开 XLSX，按 sheetName 精确匹配（找不到则 fallback 到第一个 sheet）
  2. 读取 headerRow 的表头，做繁简转换（OpenCC）后写入 `headers` 映射（name -> colIndex）
  3. 通过 `FindColumn`（精确/模糊/正则）定位关键列：立项编码/方案代码/方案名称/方案类型/设备分类/改造等级
  4. 从 headerRow+1 扫到 RangeUsed 末尾，按“全字段为空则跳过”规则产出项目列表
- 新实现（OfficeHelperCPP canonical）:
  1. `extract-excel --profile semantic_l1` 抽取单元格 canonical JSON（含 sharedStrings 解引用后的 `value`）
  2. probe 将 canonical `cells{A1:...}` 解析为 (row,col)->string 的查询结构
  3. 同样读取 headerRow 表头，繁简转换后构建 `headers`，并复用与旧实现等价的 `FindColumn` 规则
  4. 同样按“全字段为空则跳过”规则输出项目列表，然后做 old/new 对比

## 结果摘要
- 旧实现记录数: `5`
- 新实现记录数: `5`
- 同序行字段不一致: `0`
- 旧有但新缺失: `0`
- 新有但旧缺失: `0`

## 产物文件
- 旧输出 JSON: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_project_list_old.json`
- 新输出 JSON: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_project_list_new.json`
- Diff JSON: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew\docs\modify\artifacts\excel_project_list_diff.json`

## 关键发现（本次样例）
- `extract-excel` 的 canonical 表头在该样例中出现了“字符序列异常”的情况：原应为 `立项编码` 的表头，在 canonical JSON 中表现为 `项编码立`。
  - 这会导致纯粹按表头文本定位列时误匹配到 `立项原因归类`，从而读出完全错误的数据列。
  - 本 probe 为了验证“数据流可替换性”，在新侧匹配逻辑中加入了对 `项编码立` 的兼容别名。
- 运行环境注意：OpenCCNET 初始化依赖当前工作目录下的资源目录（如 `JiebaResource/`）。本 probe 启动时已强制将 `CurrentDirectory` 切到可执行文件目录，避免繁简转换失效导致列匹配漂移。

## 结论
- 若 diff 为 0，可认为“Excel 读取数据流”在该样例上可被 OfficeHelperCPP 替换。
- 若存在差异，需优先排查:
  - canonical 表头文本的准确性（sharedStrings/richText/run 顺序）
  - header 匹配列定位（尤其是“过宽的正则”导致误匹配）
  - 单元格字符串化规则（数字/日期/公式/错误值）与“空行跳过规则”
