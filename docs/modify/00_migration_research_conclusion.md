# OfficeHelperCPP 全量替换调研结论报告（OfficeIntegratedToolNew）

生成日期: 2026-03-16

## 0. 背景与目标

目标: 以 `OfficeHelperCPP` (OfficeHelperCppDemo.exe/静态库) 替换本工程当前所有 Office 读写能力, 覆盖 `pptx/docx/xlsx`，并确保关键数据流输出与现网实现一致。

调研输入:
- OfficeHelperCPP 最新 API 文档: `D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\docs\api\OfficeHelperCpp_API_Usage.md`
- 本工程: `D:\pythonf\c_sharp_project\demo1\OfficeIntegratedToolNew`

调研输出证据目录:
- `docs/modify/*.md`: 对比报告
- `docs/modify/artifacts/*`: 对比用 JSON/Excel/Word 等产物
- 临时探针: `tools/OfficeHelperMigrationProbe`（可重复运行生成同样报告）

## 1. 调研方法（统一流程）

对每一条“Office 相关功能”做以下动作:
1. 识别旧实现数据流（输入 -> 处理 -> 输出/副产物）。
2. 找到 OfficeHelperCPP 的候选替代接口（CLI mode 或静态库能力）。
3. 用 probe 做同一份样例输入的 old vs new 对比，落地到可复现的 artifacts:
   - old 输出（旧实现产物）
   - new 输出（OfficeHelperCPP 产物）
   - diff（结构化差异）
4. 给出“可替换性结论 + 必要改动点 + 风险/边界”。

## 2. 功能覆盖清单与可替换性结论（总览）

结论标记:
- ✅ 可替换（在样例上 old/new diff=0）
- ⚠️ 可替换但需改动（需要适配/修复后才能稳定一致）
- ❌ 当前不可替换（存在阻断能力差距）

### 2.1 Excel（XLSX）

- ✅/⚠️ 方案总表读取（用于 PackingSpec Excel 匹配）
  - 证据: `02_excel_read_dataflow_comparison.md`（diff=0）
  - 结论: 在样例上可替换，但存在表头文本异常风险（见“关键差异”）。

- ✅ Task1 模板写入（按 A1 单元格写值）
  - 证据: `03_excel_write_dataflow_comparison.md`（patched cells diff=0）
  - 结论: 可替换，但必须严格对齐旧写入语义（空值跳过、数字/日期类型推断等）。

- ❌ 模组明细计算读取（按配置读 A1 + 公式重算）
  - 证据: `05_excel_module_detail_dataflow_comparison.md`（不一致字段 50/69）
  - 根因: 旧实现会 `RecalculateAllFormulas` 得到公式计算值；OfficeHelperCPP canonical 在多处公式单元格仅提供 `f`（公式），没有 `v/value`（缓存结果），无法得到相同数值。

### 2.2 Word（DOCX）

- ⚠️ 文本占位符替换（仅 `word/document.xml`）
  - 证据: `04_word_write_dataflow_comparison.md`
  - 结论: 能跑通最小替换，但当前 OfficeHelperCPP operations 需要 `paragraph_index` 且不覆盖 header/footer，也缺书签/插图能力，无法直接替代现有完整链路（尤其是“替换报告截图定位”）。

### 2.3 PowerPoint（PPTX）

- ✅ PPTX 抽取（pptx -> JSON）
  - 现状: 工程已在用 OfficeHelperCPP CLI（`pptx_extractor.provider=officehelpercpp_cli`）。

- ❌ PPTX 渲染/导出图片（slide -> image）
  - 现状: 工程仍依赖 PowerPoint COM（`ImageExporter.cs`）。
  - OfficeHelperCPP 文档/CLI 未提供 slide 渲染为图片的接口证据，因此“完全替换”在该子链路上当前不可达。

## 3. 关键差异与必须改动点（按影响排序）

### 3.1 Excel 读取：canonical 表头文本异常（⚠️）

在样例 Excel 的 canonical JSON 中，表头 `立项编码` 表现为 `项编码立`，导致按表头定位列时可能误匹配到 `立项原因归类`，最终读取到完全错误的数据列。

处理建议（二选一或组合）:
- A. 推动 OfficeHelperCPP 修复 sharedStrings/richText/run 拼接顺序，保证 canonical 表头文本稳定正确（推荐）。
- B. 在 C# 适配层增加表头归一化与别名表（短期兜底），并收敛 `FindColumn` 的“过宽正则”避免误命中。

### 3.2 Excel 写入：写值语义需对齐（⚠️）

为了做到与现有 `ClosedXmlExcelProcessor` 完全一致，新侧写回必须对齐:
- 空字符串: 旧实现跳过不写，新侧也必须跳过。
- 数字: 按 InvariantCulture 写入 number。
- 日期: 旧实现写入 DateTime（落到 OA Date double），新侧必须写入 OA Date double（例如 `2026-03-16` -> `46097`），否则会变成“文本日期”导致差异。

### 3.3 Excel 模组明细：公式计算阻断（❌）

旧链路依赖公式重算（ClosedXML 计算引擎）；OfficeHelperCPP 当前未提供公式计算能力，也无法保证 canonical 提供缓存值。

可选路径:
- A. 不追求“全替换”，保留 ClosedXML 仅用于该链路（会违背“完全替换”目标）。
- B. 扩展 OfficeHelperCPP：引入公式计算引擎或提供“读取公式缓存值/强制计算”能力（工作量与风险较大）。
- C. 针对当前模板公式集合实现“受限公式解释器”（只支持 `+ - * / IF` 与引用），用读取到的跨 sheet 单元格值自行计算（工程化成本高，但可控）。

### 3.4 Word：书签/页眉页脚/插图能力缺口（❌/⚠️）

现有 `OpenXmlWordProcessor` 支持:
- header/footer 替换
- 跨 run 占位符替换与格式保持
- 插图（ImgDev*）
- 插入书签用于替换报告截图定位

OfficeHelperCPP 当前 CLI/operations 未覆盖上述能力，因此若坚持“完全替换”，需要:
- 扩展 OfficeHelperCPP Word operations（支持 header/footer、bookmark、image、跨 run 文本模型）。
或
- 保留 OpenXML/现有实现（则非全替换）。

### 3.5 PPTX：渲染导图链路缺口（❌）

PowerPoint COM 导图/截图输出无法用当前 OfficeHelperCPP 文档/CLI 证明可替代。若坚持全替换，需要新增 PPTX 渲染能力（例如基于第三方渲染库或自研）。

## 4. 推荐迁移策略（现实可落地）

建议分阶段推进，否则“全替换”会被公式计算与 Word/PPTX 渲染两处阻断拖死。

阶段 1（低风险立刻收益）:
- Excel 方案总表读取：迁移到 OfficeHelperCPP canonical（同时补齐表头异常兜底）。
- Excel Task1 写回：迁移到 OfficeHelperCPP json2excel operations（按旧语义写入）。
- PPTX 抽取：维持现状（已使用 OfficeHelperCPP）。

阶段 2（能力补齐）:
- Excel 模组明细：确定“保留 ClosedXML”还是“公式解释器/引擎扩展”路线。
- Word：确定“保留 OpenXML”还是扩展 OfficeHelperCPP Word operations。

阶段 3（可选，成本高）:
- PPTX 渲染导图（替换 COM）。

## 5. 必须确认的决策点（推进下一步前）

1. 不接受“非完全替换”的混合方案（例如保留 ClosedXML 的公式重算与 OpenXML 的书签/插图链路）？
2. 若坚持完全替换:
   - Excel 公式计算由谁实现OfficeHelperCPP 侧？
   - Word 的书签/页眉页脚/插图能力由 OpenXML实现？
   - PPTX 渲染导图（替换 COM），在网络上搜索可以实现的可落地方案。
