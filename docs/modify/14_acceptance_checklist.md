# 验收清单（Checklist）

生成日期: 2026-03-17

## Excel

- [ ] 方案总表读取：`02_excel_read_dataflow_comparison.md` diff=0
- [ ] 表头异常处理已覆盖（至少包含 `立项编码` -> `项编码立` 的样例）
- [ ] Task1 写回：`03_excel_write_dataflow_comparison.md` diff=0
- [ ] Task1 写回语义对齐（空值跳过、数字/日期类型推断）
- [ ] 模组明细计算：`05_excel_module_detail_dataflow_comparison.md` diff=0（DR-001 不允许混合方案，必须替换）

## Word

- [ ] 正文占位符替换通过（含跨 run）
- [ ] header/footer 占位符替换通过（若纳入）
- [ ] 插图（ImgDev*）通过（若纳入）
- [ ] 书签插入与替换报告截图定位通过（若纳入）
- [ ] `04_word_write_dataflow_comparison.md` 对应证据齐全
- [ ] `16_word_template_fill_dataflow_comparison.md` 对应证据齐全（用于覆盖真实模板的 header/footer/插图差异）

说明:
- 在 DR-001 下，header/footer/插图/书签链路不允许作为“可选项”被排除，必须通过。

## PPTX

- [ ] 抽取 JSON 链路工作正常（现有 provider 维持）
- [ ] Slide 导出图片链路不依赖 Office/COM 且通过验收（DR-002 硬门槛）
- [ ] `17_pptx_replacement_research.md` 对应证据齐全

## 通用

- [ ] probe 可在干净环境重复运行并生成 artifacts
- [ ] 错误日志可定位（CLI 调用失败时）
- [ ] 中文路径可用
