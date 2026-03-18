# 知识转移与交接（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本文件用于新接手人员快速理解：目标是什么、代码在哪、怎么复现与回归、常见坑如何排查。

## 1. 一句话目标

补齐 `OfficeHelperCpp` 的 Excel 公式、Word header/footer/书签、PPTX 渲染去 COM 三大阻断能力，使下游工程可实现“全量替换 + 去 COM”。

## 2. 关键入口（本仓库）

- 核心代码：`OfficeHelperCpp/`
- CLI：`OfficeHelperCppDemo.exe`
  - 源码入口：`OfficeHelperCpp/src/demo_main.cpp`
  - 构建输出：`OfficeHelperCpp/out/build/**/bin/Release/OfficeHelperCppDemo.exe`
- Excel canonical：`OfficeHelperCpp/src/api/excel_reader.cpp`
  - sharedStrings 修复点：`ParseSharedStrings`
- Word demo（需升级）：`OfficeHelperCpp/src/api/word_template_filler.cpp`
- Word Runner（配置驱动 demo）：`OfficeHelperCpp/src/word_runner_main.cpp` + `OfficeHelperCpp/config/word_runner_config.json`

## 3. 如何构建与运行（本仓库）

以当前仓库结构为准，构建方式由 `OfficeHelperCpp/CMakeLists.txt` 决定。

建议最小验证：

1. 构建 `OfficeHelperCppDemo.exe`
2. 运行 `--help` 确认命令集与参数
3. 选取 `test_excel/test_word/test_ppt` 下的样例输入，跑一遍抽取/写回/对比

## 4. 如何回归与验收

- 回归口径总入口：`docs/modify-action/12_test_plan.md`
- 验收清单：`docs/modify-action/14_acceptance_checklist.md`
- 阻断项对齐目标：
  - Excel 公式：目标 diff=0（上游证据：`docs/modify/05_excel_module_detail_dataflow_comparison.md`）
  - Word header/footer：上游 GAP 清零（`docs/modify/16_word_template_fill_dataflow_comparison.md`）
  - PPTX 渲染：新增渲染对比 artifacts 与回归标准

## 5. 常见坑与排查

- Excel 表头字符序列异常：
  - 优先检查 `ParseSharedStrings` 遍历顺序（`OfficeHelperCpp/src/api/excel_reader.cpp`）。
- 公式结果为缺失/0：
  - 检查公式单元格是否存在 `<v>` 缓存值；无缓存则必须走公式引擎。
- Word 替换命中但 header/footer 残留：
  - 确认 parts 遍历是否包含 `word/header*.xml` 与 `word/footer*.xml`。
- PPTX 渲染差异大：
  - 检查字体与渲染环境是否固化；渲染回归必须有可执行标准与阈值。
