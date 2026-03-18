# 项目范围说明（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本范围面向本仓库 `OfficeHelperCPlusPlus/OfficeHelperCpp`，目标是补齐能力以支撑下游工程“全量替换 + 去 COM”。

## 1. In Scope（必须交付）

- Excel：
  - sharedStrings/richText 文本顺序修复（避免 canonical 表头字符序列异常）。
  - 公式单元格结果可用：输出缓存值 + 公式计算能力补齐（不依赖 Office/COM）。
  - `json2excel` 写回语义保持与既有对齐（空值跳过、日期写入等）。
- Word：
  - 模板填充能力从固定 demo 升级为可配置：字段集替换、跨 run、覆盖 header/footer。
  - 图片插入能力工程化（按定位点插入，rels/media 维护）。
  - 书签/定位信息输出能力（用于“截图定位”类链路）。
- PPTX：
  - 保持 JSON 抽取链路稳定（现有能力）。
  - 新增 slide -> image 渲染导图链路，且不得依赖 Office/COM。
- 工程化：
  - CLI/JSON 契约版本化、错误可诊断、stdout/stderr 落盘策略固化。
  - 测试与验收 artifacts 体系：可重复运行、可回归对比。

## 2. Out of Scope（本阶段不承诺）

- 与“全量替换”无关的功能扩展（例如新增大量 PPTX 写回特性、复杂排版编辑能力等），除非作为渲染/填充的必要前置。
- 不可分发或存在商业授权争议的第三方组件集成（违反 NFR-006）。

## 3. 阶段建议（便于推进但不改变最终目标）

说明：调研文档里存在“分阶段交付”的建议，但在 DR-001/DR-002 硬约束下，阻断项最终都必须补齐。

- 阶段 1（低风险基础整改）：
  - 修复 Excel sharedStrings 顺序问题。
  - 固化 CLI 契约与日志/产物落盘。
  - 完善测试基座与 golden artifacts 机制。
- 阶段 2（阻断项能力补齐）：
  - Excel 公式计算落地并达成 diff=0 回归口径。
  - Word header/footer + 字段集替换 + 定位能力落地。
  - PPTX 渲染去 COM 落地并形成验收口径。
- 阶段 3（优化与扩展）：
  - 性能优化、覆盖更多模板/公式/版式，扩大回归样例集。
