# 测试计划（OfficeHelperCPP 整改）

生成日期: 2026-03-17

## 1. 测试目标

- 功能正确性：整改后关键输出与预期一致（以黄金样例/对比口径为准）。
- 稳定性：中文路径、复杂表头、公式、跨 run 替换等典型坑位可回归。
- 可诊断：失败时能从 artifacts/logs 快速定位原因。

## 2. 测试范围

- Excel：
  - sharedStrings/richText 顺序与解引用稳定性
  - 公式单元格：缓存值读取 + 无缓存值的求值链路
  - json2excel 写回语义（类型/空值/样式保持）
- Word：
  - 跨 run 替换（document/header/footer）
  - 字段集配置替换（key->value）
  - 图片插入与关系写入
  - 书签插入/定位信息输出
- PPTX：
  - JSON 抽取回归
  - slide -> image 渲染回归（去 COM）

## 3. 测试方法

- 单元测试：`OfficeHelperCpp/tests/unit/*`
  - sharedStrings 顺序
  - Word 跨 run 替换算法与 xml:space preserve
  - rels/media 写入与 bookmark 插入
  - sidecar 路径防护、渲染参数输入校验、空请求拒绝等安全防护
- 功能测试：`OfficeHelperCpp/tests/integration/test_cli_functional.cpp`
  - `fill-word-template` CLI 成功链路
  - `render-pptx` 失败注入后的 artifacts / `run_meta.json` 留档
- 安全测试：`OfficeHelperCpp/tests/unit/test_security_guards.cpp`
  - ExcelJsonV0 sidecar 绝对路径拒绝
  - ExcelJsonV0 sidecar `..` 路径穿越归一化/阻断
  - PPTX 渲染输入缺失、非法引擎错误报告
  - Word 模板空请求拒绝
- 性能测试：`OfficeHelperCpp/tests/integration/test_performance_smoke.cpp`
  - Excel `semantic_l1` 读取 smoke benchmark
  - Word 模板填充 smoke benchmark
  - PPTX canonical 读取 smoke benchmark
- 集成测试：`OfficeHelperCpp/tests/integration/*`
  - Excel 公式求值与对比
  - PPTX 渲染输出结构与可重复性（含 render_report）
  - Word 真实样例批量兼容性
  - PPTX 多样例批量兼容性
- 黄金回归（golden artifacts）：
  - 将关键输入样例与基线输出固化到 artifacts（或 tests data），回归以 diff/校验为准。

## 4. 通过准则

- sharedStrings 顺序问题不再复现，并有单测覆盖。
- Excel 公式求值链路通过回归口径（目标 diff=0）。
- Word header/footer 不再残留占位符，且书签/定位信息输出满足下游链路需求。
- PPTX 渲染链路可在无 Office/COM 环境运行，并输出完整 artifacts（含日志与元信息）。
- CLI 外部入口有自动化功能验证，失败注入场景具备 artifacts 留档。
- 安全测试覆盖路径穿越、非法输入与空请求拒绝等防护点。
- 性能 smoke 测试具备可重复执行的门槛值与指标输出。
