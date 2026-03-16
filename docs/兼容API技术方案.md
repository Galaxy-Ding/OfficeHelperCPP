# 兼容API技术方案

## 1. 文档信息
- 项目：OfficeHelperCpp
- 版本：v1.0（排期版）
- 日期：2026-03-05
- 目标：在**不改变现有业务入口使用方式**前提下，实现新工程对旧 `debug.json` 格式的兼容输出，并将 `TitleDetector + YAML 配置` 全链路纳入本工程，供新旧 API 统一调用。

## 2. 背景与目标
当前新工程可完成 `pptx -> json`，但输出结构与旧工程存在系统性差异，尤其在以下方面：
1. `master_slides` 结构：新工程为嵌套（master->layouts），旧工程为平铺。
2. `title` 相关：新工程仅占位，未实现旧链路完整标题检测。
3. 多个字段缺失或字段语义不同（`design_index/master_index/title_*`、`table`、`line` 扩展字段等）。

本方案目标：
1. 新增兼容 API，输出与旧 `debug.json` 一致。
2. 新旧工程 API 均接入本工程统一的 Title 能力，实现完整链路：
   - `TitleDetector`
   - `TitleConfigManager(YAML)`
   - 元素级检测调用（等价旧 `ElementReader.cs#L105`）
3. 在格式一致基础上，做到关键字段和值一致，并提供自动差异报告。

## 3. 约束与原则
1. 本阶段为技术方案与排期，不改代码。
2. 兼容能力必须可开关，不影响现有 canonical 输出。
3. Title 规则配置必须外置 YAML，支持版本切换。
4. 兼容输出先对齐旧合同（Contract First），再做优化。

## 4. 目标架构

### 4.1 分层
1. `Extractor`：PPTX 解析层（现有 `PresentationReader/SlideReader/Element` 体系）。
2. `Title Engine`：标题检测层（新增，统一实现）。
3. `Adapter`：合同适配层（canonical -> legacy debug json）。
4. `API Facade`：统一 API 门面（新旧 API 入口均调用同一内核）。

### 4.2 数据流
1. `pptx -> canonical model`
2. `canonical model + title_yaml -> 标题检测与回填`
3. `model -> legacy adapter -> legacy debug json`
4. `json -> diff validator -> 报告`

## 5. API定义（拟定）

### 5.1 新工程 C++ API
1. `AnalyzePowerPointToCanonicalJson(input_pptx, options) -> json`
2. `AnalyzePowerPointToLegacyJson(input_pptx, compat_options) -> json`
3. `AnalyzePowerPointToLegacyJsonFile(input_pptx, output_json, compat_options) -> bool`
4. `CompareWithLegacyJson(generated_json, baseline_json, compare_options) -> diff_report`

`compat_options`（建议）：
1. `compat_mode`: `legacy_debug_v1`
2. `title_yaml_path`: 标题规则配置路径
3. `title_config_version`: 配置版本
4. `strict_schema`: 严格字段校验
5. `strict_values`: 严格值校验
6. `emit_diff_report`: 是否输出差异报告

### 5.2 旧工程 API（并入本工程后的统一门面）
1. 保持旧调用语义：`ToJson()` 输出 legacy 格式。
2. 旧 API 内部改为调用本工程 `AnalyzePowerPointToLegacyJson`。
3. Title 逻辑不再各自维护，统一走本工程 Title Engine。

## 6. Title全链路并入方案（硬性要求）

## 6.1 目标能力对齐
需完整覆盖旧链路语义（参考旧工程）：
1. `ElementReader` 级别触发标题检测。
2. `TitleConfigManager` 从 YAML 加载并支持版本。
3. `TitleDetector` 支持：
   - 一级标题
   - 二级标题
   - 位置匹配（IOU）
   - 字号匹配（含 tolerance）
   - `position || font` 判定策略
4. 检测结果写回元素与 slide 级汇总字段。

## 6.2 标题字段输出要求
在 legacy 输出中必须包含并对齐：
1. `title`
2. `sub_title`
3. `second_title`
4. `title_shape_index`
5. `title_shape_name`
6. `title_level`

## 6.3 YAML配置规范
建议配置项：
1. `versions.default`
2. `versions.{version}.title`
3. `versions.{version}.title_size`
4. `versions.{version}.iou_threshold`
5. `versions.{version}.second_title`
6. `versions.{version}.second_title_size`
7. `versions.{version}.second_title_iou_threshold`
8. `versions.{version}.read_picture_data`

## 7. 旧新字段映射表（核心）

| 旧字段路径 | 新侧来源 | 变换规则 | 现状 |
|---|---|---|---|
| `master_slides[]`(平铺) | `master_slides[].shapes + master_slides[].layouts[]` | 反嵌套平铺输出 | 未对齐 |
| `master_slides[].page_number` | master index / layout index | 按旧规则编号 | 缺失 |
| `master_slides[].title` | master/layout 名称 + 标题检测 | 生成旧语义标题 | 缺失 |
| `content_slides[].design_index` | slide->master 映射 | 按旧 index 规则回填 | 缺失 |
| `content_slides[].master_index` | slide->master 映射 | 按旧 index 规则回填 | 缺失 |
| `content_slides[].layout_index` | `layout_index` | 按旧索引体系重算 | 部分不一致 |
| `content_slides[].title` | TitleDetector | 规则检测与回填 | 当前为空 |   
| `content_slides[].sub_title` | TitleDetector | 规则检测与回填 | 大量不一致 |
| `content_slides[].second_title` | TitleDetector | 二级标题文本回填 | 缺失 |
| `content_slides[].title_shape_index` | shapes 序列 | 标题shape索引定位 | 缺失 |
| `content_slides[].title_shape_name` | shapes 名称 | 标题shape名称回填 | 缺失 |
| `content_slides[].title_level` | TitleDetector | 标题等级回填 | 缺失 |
| `shapes[].special_type` | element type/detail | 补默认值（如 rectangle） | 部分缺失 |
| `shapes[].start_x/y/end_x/y` | line geometry | 线段坐标提取并格式化 | 缺失 |
| `shapes[].table.*` | table component | 按旧结构完整展开 | 缺失 |
| `shapes[].line.begin/end_arrow_*` | line component | 补齐旧字段 | 缺失 |
| `shapes[].line.dash_style_code` | line style enum | 输出 code | 缺失 |
| `shapes[].line.transparency` | line transparency | 数值归一 | 缺失 |

## 8. 差异闭环机制

### 8.1 输出物
1. `legacy_output.json`
2. `diff_report.json`
3. `diff_report.csv`
4. `summary.txt`

### 8.2 校验维度
1. 结构层：路径、字段、类型一致。
2. 计数层：slides 数量、shapes 数量、类型分布一致。
3. 值层：`page_number/layout_index/title/sub_title/box/rotation/hastext/...` 一致。

### 8.3 差异分类
1. `MISSING_FIELD`
2. `EXTRA_FIELD`
3. `TYPE_MISMATCH`
4. `VALUE_MISMATCH`
5. `COUNT_MISMATCH`

## 9. 验收标准（可执行）

## 9.1 样本范围
必须覆盖你提供的 10 对 `pptx + debug.json`。

## 9.2 格式验收（P0）
1. 10/10 文件 `strict_schema=true` 下通过。
2. `missing_field=0`
3. `extra_field=0`
4. `type_mismatch=0`

## 9.3 数值验收（P0）
1. `page_number` 全量一致。
2. `layout_name` 全量一致。
3. `title/sub_title/second_title/title_*` 全量一致。
4. `shape_count_mismatch=0`
5. 关键几何字段（`box/rotation/start_x/start_y/end_x/end_y`）一致率 100%。

## 9.4 回归验收（P1）
1. canonical API 结果不被兼容改造破坏（回归测试全通过）。
2. 兼容 API 与旧工程基准对比稳定（连续 3 次结果一致）。

## 10. 实施计划与排期

| 阶段 | 工作项 | 产出 | 预计工时 |
|---|---|---|---|
| S1 | 合同冻结与样本基线固化 | 字段字典、schema、基线报告 | 1.5 人天 |
| S2 | Title Engine 并入（YAML+Detector+调用链） | 可复用 title 模块 | 3.0 人天 |
| S3 | Legacy Adapter（结构平铺与字段补齐） | `AnalyzePowerPointToLegacyJson` | 4.0 人天 |
| S4 | line/table/geometry 旧字段补齐 | 关键缺失字段归零 | 4.0 人天 |
| S5 | 差异报告与自动化验收脚本 | diff 工具链 | 2.0 人天 |
| S6 | 联调与回归 | 验收报告、发布说明 | 2.5 人天 |

总计：**17 人天**（1人约 3.5 周；2人并行约 2 周）。

## 11. 并行分工建议
1. 方向A：Title Engine + API 门面（S2 + S3）
2. 方向B：字段补齐 + 验收工具（S4 + S5）
3. 汇合：联调、回归、验收（S6）

## 12. 风险与应对

| 风险 | 影响 | 概率 | 应对 |
|---|---|---|---|
| 旧索引语义（design/master/layout）与新解析不一致 | `layout_index` 持续不一致 | 高 | 先冻结旧索引算法，按旧算法重算 |
| Title 规则依赖模板差异 | `title/sub_title` 偏差大 | 高 | YAML 版本化 + 文件族配置 |
| table/line 字段历史包袱重 | schema 长期不收敛 | 中高 | 先 P0 字段，分批扩展 P1 |
| 组内 children 层级差异 | shape 数量/位置差异 | 中 | adapter 增加扁平/保层双策略 |
| 编码与文本规范差异 | 中文乱码、字符串误判 | 中 | 统一 UTF-8-SIG 读写规范 |

## 13. 里程碑
1. M1（第3天）：Title 链路跑通，样本可产出非空 `title/sub_title`。
2. M2（第7天）：schema 差异收敛到 < 20 项。
3. M3（第10天）：schema 0 差异，进入值对齐。
4. M4（第14天）：10/10 全量通过，出验收报告。

## 14. 本次决策结论
1. **按你的要求**：Title 完整实现纳入本工程，且新旧 API 都统一使用该实现。
2. 兼容 API 采用“内核统一 + 适配输出”方案，避免双实现分叉。
3. 本文档作为排期基线；进入实施前仅需补充负责人和开始日期。

## 15. 执行前输入清单（人工已经确认）
1. `legacy_debug_v1` 作为唯一目标合同版本。
2. title YAML 首版按旧工程默认阈值直接迁移。
3. 10个样本为 P0 强制门禁集。
4. 旧工程 API 由本工程提供 DLL/CLI 适配层替换实现。
