# 测试计划（Test Plan）

## 1. 测试目标

- 验证 Excel -> JSON -> Excel 的无损性满足 [02-scope.md](./02-scope.md) 定义的 L1 口径。
- 验证对 JSON 的定点修改能精准生效，且未修改部分保持不变。
- 覆盖基础数据类型、格式、复杂元素与边界异常场景。

## 2. 测试范围

- 首期：`.xlsx/.xlsm`（OOXML）
- `.xls`：不纳入首期无损可编辑验收（仅记录评估结论与后续计划）

## 3. 测试类型

### 3.1 单元测试

- 已落地（截至 2026-03-13）：
  - `OfficeHelperCppTest_Sha256`：SHA-256 已知向量校验（保障 L1 hash 基础正确性）
  - `OfficeHelperCppTest_ExcelJsonV0Roundtrip`：最小样例的 ExcelJsonV0 no-op round-trip，L1 校验通过
  - `OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip`：sidecar 导出/回放 no-op round-trip，L1 校验通过
  - `OfficeHelperCppTest_ExcelWriterM4Ops`：M4 可编辑回写最小集回归（值/公式/样式/合并/行列属性）
  - `OfficeHelperCppTest_ExcelL1Allowlist`：L1 allowlist（允许变化白名单前缀）过滤差异的回归

- OOXML part 解析：rels、content types、workbook/sheet/styles/sharedStrings
- 样式映射与克隆策略（避免污染共享 xf）
- patch engine：对 XML 节点增删改、关系更新、资源替换
- 资产存储（base64/sidecar）与 hash 校验

### 3.2 集成测试（端到端）

- `Excel -> JSON -> Excel`：
  - 未修改 round-trip：L1 校验通过
  - 修改回写：仅允许相关 parts 变化，其他 parts hash 不变

已落地（截至 2026-03-13）：

- CLI 端到端最小链路：
  - `OfficeHelperCppDemo --mode excel2json`
  - `OfficeHelperCppDemo --mode json2excel`
  - `OfficeHelperCppDemo --mode verify-excel`

### 3.3 手动验证

- 视觉比对：图片位置、页眉页脚、复杂样式、分页/打印设置等
- Office 打开检查：无修复提示、无对象丢失提示、渲染一致

## 4. 校验方法（L1 口径）

### 4.1 Part 级 hash 校验

- 对原始包与导出包解压，逐个 part 计算 hash（建议 sha256）。
- 允许变化白名单（示例，最终以实现与评审为准）：
  - `docProps/core.xml` 的 `dcterms:modified`
  - 若引入排序/规范化可能导致的 XML 空白差异：应避免；必须记录归因并更新规则

### 4.2 修改归因规则

- 若只修改 `sheet1` 的某些单元格：
  - 允许变化：`xl/worksheets/sheet1.xml`、可能的 `xl/sharedStrings.xml`、可能的 `xl/styles.xml`
  - 不允许变化：无关 sheet、无关 drawings、无关 media 等

## 5. 测试用例设计（按用户需求分类）

> 建议将样例 Excel 放入 `test_excel/` 下新增子目录（后续实现阶段执行），并为每个用例提供：
> - 输入 Excel
> - 期望 JSON（或关键字段断言）
> - 修改后的 JSON（用于回写用例）
> - 期望差异说明（允许变化 parts 列表）

### 5.1 基础功能用例

- TC-B01：空工作簿（仅 1 个空 sheet）
- TC-B02：仅文本/数字/日期/布尔的简单表格
- TC-B03：含公式（SUM、IF、跨 sheet 引用）

### 5.2 格式覆盖用例

- TC-F01：字体（颜色、粗体、斜体、下划线、字号、字体名）
- TC-F02：单元格背景/边框（不同线型/颜色）、对齐（水平/垂直/换行/旋转）
- TC-F03：合并单元格（多区域）、不同数字格式（货币/百分比/科学计数法/自定义格式）
- TC-F04：行高/列宽/隐藏行列

### 5.3 复杂元素用例

- TC-C01：多张图片（不同 anchor、不同尺寸、PNG/JPEG）
- TC-C02：结构化表格（ListObject）含表头、筛选、排序（若有）
- TC-C03：页眉页脚：文字（左/中/右），区分首页/奇偶页
- TC-C04：页眉页脚含图片（首期作为“不丢失”验证）

### 5.4 边界与异常用例

- TC-E01：大文件（10000+ 行，多个 sheet）
- TC-E02：特殊字符（emoji、CJK、组合字符）、超长文本、换行
- TC-E03：损坏的 xlsx（zip 缺 part、xml 非法）应优雅报错并给出诊断信息

### 5.5 回归测试用例（JSON 修改回写）

- TC-R01：修改某单元格背景色，验证仅相关 parts 变化
- TC-R02：替换某张图片二进制，验证图片仍在原位置/尺寸不变
- TC-R03：调整页眉文字，验证其他对象不变

## 6. 测试环境与工具

- 操作系统：Windows（与现有工程一致）
- Office：建议安装 Microsoft Excel 用于手动验证（非强依赖于实现）
- 自动化工具（已部分落地）：
  - part hash：内置 SHA-256（用于 L1 校验）
  - zip/OPC：内置 ZipArchive/ZipArchiveWriter
  - L1 校验：`VerifyExcelRoundtripL1` 与 `OfficeHelperCppDemo --mode verify-excel`

## 7. 输出物

- 测试用例清单与样例文件
- 自动化测试脚本与报告（JUnit/XML 或 Markdown）
- L1 差异报告（标注允许变化与异常变化）
