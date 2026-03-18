# 验收检查清单
生成日期: 2026-03-18

说明:
- 本清单对应 `docs/modify-action/07_project_scope.md` 中 Stage 1 + Stage 2 的必交付范围。
- Stage 3 属于优化与扩展项，不作为当前批次测试验收阻断条件。

## Excel

- [x] sharedStrings/richText 顺序问题已修复，不再出现 canonical 表头字符顺序异常。
- [x] 公式单元格在存在 `<v>` 缓存值时可稳定读取。
- [x] 公式单元格在缺少 `<v>` 缓存值时可由非 Office/COM 路线求值。
- [x] Excel 相关回归与集成测试通过。
- [x] `json2excel` 写回语义维持现有契约。

证据:
- `docs/all-test/test-report-20260318-140721.md`
- `OfficeHelperCppTest_ExcelJsonRead.exe`
- `OfficeHelperCppTest_ExcelJsonIntegration.exe`
- `OfficeHelperCppTest_ExcelWriterM4Ops.exe`

## Word

- [x] `document/header/footer` 均支持字段集替换，且不残留占位符。
- [x] 跨 run 替换已覆盖测试样例，关键样式节点仍保留。
- [x] 图片插入后 `media` 与 `rels` 写入正确。
- [x] bookmark 插入与定位报告输出已覆盖测试。
- [x] Word 模板引擎任务 5 已完成并收口到公共接口与 CLI。

证据:
- `docs/all-test/test-report-20260318-140721.md`
- `OfficeHelperCppTest_WordRoundTrip.exe`
- `OfficeHelperCpp/src/api/word_template_filler.cpp`
- `OfficeHelperCpp/src/demo_main.cpp`

## PPTX

- [x] PPTX -> JSON 抽取链路回归通过。
- [x] PPTX slide -> image 渲染链路可用，且不依赖 Office/COM。
- [x] 已在具备 LibreOffice 26.2.1.2 `soffice.com` 可执行文件的验收环境里真实执行一次 `render-pptx`。
- [x] 渲染产物完整留档: `render_report.json`、图片、stdout/stderr、引擎版本文件。
- [x] 当前阶段验收口径已固定为“真实渲染成功 + 报告 `status=ok` + 图片/日志完整留档”；像素级自动 diff 可继续作为 Stage 3 优化项推进。

证据:
- `docs/all-test/test-report-20260318-140721.md`
- `docs/all-test/render-pptx-20260318-acceptance/render_report.json`
- `docs/all-test/render-pptx-20260318-acceptance/rendered/slide-001.png`
- `docs/all-test/render-pptx-20260318-acceptance/stdout.txt`
- `docs/all-test/render-pptx-20260318-acceptance/stderr.txt`
- `docs/all-test/render-pptx-20260318-acceptance/engine_name_version.txt`

## 通用

- [x] CLI/JSON 契约已版本化并补齐可诊断输出。
- [x] 失败场景下可落盘 `run_meta.json`、stdout/stderr 与参数信息。
- [x] 第三方引擎路线已有合规与选型记录。
- [x] 当前基线已具备推动测试验收条件。
- [x] 单元测试、功能测试、安全测试、性能测试、集成测试均已纳入自动化并通过。
- [x] Stage 3 本轮新增验证已覆盖 CLI 成功链路、失败注入、安全防护、性能 smoke 与兼容性样本扩充。

证据:
- `docs/modify-action/20_interface_spec.md`
- `docs/modify-action/23_third_party_engine_evaluation.md`
- `docs/all-test/test-report-20260318-140721.md`
- `docs/all-test/stage3-validation-20260318.md`

## Stage 3 验证

- [x] `Functional/CLI`：`fill-word-template` 成功链路与 `render-pptx` 失败注入链路已自动化验证。
- [x] `Security`：sidecar 绝对路径拒绝、`..` 路径穿越防护、渲染非法输入、Word 空请求拒绝均已验证。
- [x] `Performance`：Excel/Word/PPTX smoke benchmark 已执行并输出指标。
- [x] `Integration`：Word 4 个样例、PPTX 8 个样例的兼容性批量验证已通过。

证据:
- `docs/all-test/test-report-20260318-140721.md`
- `docs/all-test/stage3-validation-20260318.md`
