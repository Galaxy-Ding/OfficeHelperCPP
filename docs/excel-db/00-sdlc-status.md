# SDLC 阶段状态与总结

当前日期：2026-03-13（Asia/Shanghai）

## 阶段划分

1. 需求分析（已完成：v0）
2. 架构设计（已完成：v0）
3. 详细设计（已完成：v0）
4. 核心开发（进行中：M3 已落地）
5. 测试与验证（进行中：已新增 v0 round-trip 单测与 L1 校验工具）
6. 验收与交付（待开始）

## 阶段 1：需求分析（初版总结）

### 产出

- 已产出需求报告初版：[01-requirements.md](./01-requirements.md)
- 已明确范围与“无损”可验证定义草案：[02-scope.md](./02-scope.md)

### 关键结论

- 若目标包含“100% 保留并可编辑回写”，推荐以 `.xlsx/.xlsm` 为主战场，采用 **OOXML 包级 Round-trip** 思路：未修改的 part 原样复制，修改点通过精确补丁写回，从而实现可验的无损回环。
- 对 `.xls`（二进制 BIFF）要做到同等“无损 + 可编辑”属于高风险/高成本项，需要在范围/里程碑中分阶段处理（详见范围说明书）。

### 已识别技术难点（需求阶段）

- Excel 复杂元素覆盖面巨大：图片锚点、表格（ListObject）、页眉页脚图片、条件格式、数据验证、批注/线程批注、图表/形状、主题、打印与分页、宏（VBA）等。
- “与原文档完全一致”的判定口径需严格定义（字节级一致、包内容一致、Excel 打开渲染一致等），否则验收不可执行。

### 问题回顾与处理

- 问题：仅用高层库（如 openpyxl/xlsxwriter）重写文件通常会导致未支持元素丢失或重排，难以保证“无损”。
  - 处理：将无损定义为“**未修改部分按原始 OOXML part 原样复制**”，并在 JSON 中保留未建模 part 的原始信息（或引用），用补丁方式修改指定 part。
- 问题：JSON 既要可读又要全量，图片等二进制会导致 JSON 体积膨胀。
  - 处理：定义两种存储模式：`inline`（单 JSON，内联 Base64）与 `sidecar`（JSON 引用外部 assets/parts）。

## 阶段 2：架构设计（v0 总结）

### 产出

- 架构文档 v0：[03-architecture.md](./03-architecture.md)
- 工程内落地：在 `OfficeHelperCpp` 中新增 ExcelJsonV0 导出与 L1 校验 API，并在 Demo CLI 中提供 `excel2json/json2excel/verify-excel` 命令。

### 关键结论

- Excel 的“可验无损”以 **L1（包内 part 字节一致）** 为首期验收口径。
- Round-trip 采用“复制 + 补丁”的方式：未修改的 part 原样复用；需要修改的 part 通过 XML patch 精确改动，避免全量重写导致漂移。

## 阶段 3：详细设计（v0 总结）

### 产出

- 详细设计文档 v0：[04-detailed-design.md](./04-detailed-design.md)
- JSON Schema v0：[schema/excel-json.schema.json](./schema/excel-json.schema.json)

### 关键结论

- `package.parts[]` 持有每个 part 的 `sha256` 与 `inlineBase64`（首期默认 inline），从而做到不依赖 `source_file` 的可移植回放。
- `VerifyExcelRoundtripL1` 以“解包后逐 part sha256 对比”的方式输出差异报告，可用于 CI 自动化验收。

## 阶段 4：核心开发（当前阶段：M3 最小链路完成）

### 本阶段完成项（截至 2026-03-13）

- Excel -> ExcelJsonV0（含 manifest/parts/relationships/contentTypes + sheet rows/cells 映射）
- ExcelJsonV0 -> Excel（无操作：重建 ZIP；有操作：在重建包基础上复用现有 patch 引擎写回）
- L1 校验：Excel vs Roundtrip Excel 的 part-level sha256 校验与报告输出

### 本阶段总结（M3）

- 可运行入口已齐备：C++ API + CLI + 单元测试。
- 质量闭环（code-review 后修正）：
  - 修复 `json2excel` 在有 `operations[]` 时使用固定临时文件名导致的并发/覆盖风险，改为唯一临时路径。
  - 增加 SHA-256 已知向量单测，保障 L1 校验的 hash 基础可靠。
- 已知限制（进入下一阶段前需处理/明确）：
  - `package.storage.mode=inline` 会导致 JSON 体积较大；已补齐 `sidecar` 模式用于大文件（见下方增量完成项）。
  - L1 校验默认仍为严格“全 part 一致”；已补齐 allowlist（按 part 前缀过滤差异），更细的“自动归因规则”仍待增强。

### 增量完成项（M4 最小回写能力，截至 2026-03-13）

- 在现有 `operations[]` 补丁写回能力基础上，补齐行/列属性回写：
  - `set_row`：row height/hidden
  - `set_col`：col width/hidden
- 新增回归单测覆盖值/公式/样式/合并/行列属性的最小集：`OfficeHelperCppTest_ExcelWriterM4Ops`

### 下一阶段（M5 前置）进入条件

- 先实现 sidecar 存储（减少 JSON 体积），再实现“允许变化白名单/归因规则”的 L1 校验增强（你已确认顺序）。

### 增量完成项（Sidecar 存储，截至 2026-03-13）

- `excel2json` 支持 `--storage sidecar --sidecar-dir ...` 导出：JSON 不再内联 Base64，parts 写入 sidecar 目录。
- `json2excel` 支持读取 sidecar 并回放重建 Excel。
- 新增单测：`OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip`（sidecar no-op round-trip + L1 通过）。

### 增量完成项（L1 allowlist/归因基础，截至 2026-03-13）

- `verify-excel` 新增 `--allow-part-prefix`（可重复）：对差异按 part 前缀进行 allowlist 过滤，并在报告中输出 `ignored_*` 字段。
- 新增单测：`OfficeHelperCppTest_ExcelL1Allowlist`（严格 L1 失败，allowlist 后通过）。
