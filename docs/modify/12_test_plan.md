# 测试计划（OfficeHelperCPP 替换改造）

生成日期: 2026-03-17

## 1. 测试目标

- 验证替换后输出与旧实现一致（功能正确性）。
- 验证在中文路径、复杂表头、数值/日期/公式等典型场景下行为稳定。
- 对外部进程调用（OfficeHelperCppDemo）验证错误可诊断性（日志/产物齐全）。

## 2. 测试范围

- Excel 方案总表读取
- Excel Task1 写回（按 A1 写值）
- Excel 模组明细计算（重点：公式单元格）
- Word 占位符替换（正文/表格/header/footer、跨 run、插图、书签）
- PPTX 抽取与（若纳入）导图渲染

## 3. 测试方法

### 3.1 对比测试（golden）
- 以同一份输入文件，跑旧实现与新实现，产出结构化 diff：
  - JSON 对比（字段级）
  - Excel 单元格对比（指定 cell list）
  - Word 文本扫描 + 结构化检查（document/header/footer/书签）

### 3.2 复现工具（probe）
- 使用 `tools/OfficeHelperMigrationProbe` 一键生成:
  - `02_excel_read_dataflow_comparison.md`
  - `03_excel_write_dataflow_comparison.md`
  - `04_word_write_dataflow_comparison.md`
  - `05_excel_module_detail_dataflow_comparison.md`
  - `16_word_template_fill_dataflow_comparison.md`
  - `17_pptx_replacement_research.md`

建议运行方式（在仓库根目录）:
```powershell
dotnet build .\\tools\\OfficeHelperMigrationProbe\\OfficeHelperMigrationProbe.csproj -c Release
dotnet run --project .\\tools\\OfficeHelperMigrationProbe\\OfficeHelperMigrationProbe.csproj -c Release
```
说明:
- probe 启动时会将 `CurrentDirectory` 固定到 probe 输出目录，避免 OpenCCNET 资源路径问题（见 `tools/OfficeHelperMigrationProbe/Program.cs`）。
- 需要确保 `tools\\officehelpercpp\\OfficeHelperCppDemo.exe` 存在，否则 probe 会失败。

### 3.3 边界用例
- Excel:
  - 表头繁体/简体混用
  - 合并单元格表头、多行表头
  - 公式单元格（无缓存值、有缓存值、外部引用）
  - 数值格式：百分比、千分位、科学计数法
  - 日期：文本日期 vs 日期序列
- Word:
  - 占位符跨 run
  - header/footer
  - 表格内占位符
  - 图片插入占位符
  - 书签插入与定位
- PPTX:
  - title/subtitle fallback（若使用）
  - 不同版式/多母版

## 3.4 去 COM 渲染与公式计算的回归口径（新增）

- Excel 公式:
  - 核心回归以 `05_excel_module_detail_dataflow_comparison.md` diff=0 为准
  - 对“计算引擎差异”不做人工口头解释，必须以 artifacts 对齐输出为准

- PPTX 渲染:
  - 需要定义像素级或版式级标准
  - 推荐最小可落地: 像素级对比允许阈值（例如每像素 RGB 误差阈值 + 少量像素比例阈值），并将渲染输出固化到 `docs/modify/artifacts/*`
  - 对不同机器字体/渲染差异需要额外定义“字体包/渲染环境”一致性策略

## 4. 通过准则

- 所有“必须一致”的用例 diff=0。
- 对“已知阻断项”，要么给出解决方案并在验证用例上通过，要么明确范围不包含并在验收中签字确认。
