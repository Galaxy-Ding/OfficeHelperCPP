# Excel S7 文档索引（语义读取增强）

> 目的：在 S1-S6 已达成“骨架读取 + 最小编辑 + 复杂对象透传保真 + 包一致性门禁 + 用例验收”的基础上，
> 进入 S7，补齐“按层级的语义读取能力”，并同步扩展测试矩阵与验收口径。

## 1. S7 目标（What）
- 从“标签识别/透传”升级到“可被程序消费的结构化读取”。
- 不破坏既有 `excel_canonical_v1` 的兼容性：以“新增可选字段 + 读取档位(profile)”方式扩展。
- 读取能力必须可控（性能/内存）：默认仍为 skeleton；语义读取需显式开启或按范围读取。

## 2. S7 分层读取能力（Read Levels）
- L0（已具备）：ZIP 部件识别、关键标签扫描、`raw_parts.passthrough`、`feature_flags`。
- L1（单元格语义）：单元格值/类型/公式/样式索引；共享字符串与样式表映射；合并区域明细。
- L2（规则语义）：数据验证（DataValidation）明细、条件格式（ConditionalFormatting）规则明细、超链接明细。
- L3（表格对象）：结构化表（Table）对象（范围、列、样式、筛选、Totals 等）与其关系文件解析。
- L4（绘图与媒体）：图片/形状/图标等 drawing 元素的锚点、引用资源与关系解析（不做渲染，仅结构化读取）。
- L5（图表/外链语义）：图表对象的引用范围、系列/轴基础信息；外部链接的目标与引用点（保持保真，先读语义）。

## 3. S7 阶段（Stage Gates）与文档产出（Deliverables）
1. S7-0 需求与范围冻结
   - 输出：《需求规格说明书》《范围说明书》
2. S7-1 架构与接口冻结
   - 输出：《系统架构设计文档》
3. S7-2 详细设计冻结（按 L1-L5 分包）
   - 输出：《详细设计文档》《WBS与任务清单》《问题日志（持续）》
4. S7-3 实现与自测（分层交付：L1 -> L2 -> L3 -> L4 -> L5）
   - 输出：阶段性用例增量、回归记录
5. S7-4 测试与验收收敛
   - 输出：《测试计划》《验收报告》
6. S7-5 项目收尾与知识转移
   - 输出：《项目总结报告》《知识转移文档》

## 4. 文档清单（本目录）
- 需求规格说明书：[docs/excelS7/需求规格说明书.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/需求规格说明书.md)
- 范围说明书：[docs/excelS7/范围说明书.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/范围说明书.md)
- 系统架构设计文档：[docs/excelS7/系统架构设计文档.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/系统架构设计文档.md)
- 详细设计文档：[docs/excelS7/详细设计文档.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/详细设计文档.md)
- WBS 与任务清单：[docs/excelS7/WBS与任务清单.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/WBS与任务清单.md)
- 问题日志（持续更新）：[docs/excelS7/问题日志.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/问题日志.md)
- 测试计划：[docs/excelS7/测试计划.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/测试计划.md)
- 验收报告：[docs/excelS7/验收报告.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/验收报告.md)
- 项目总结报告：[docs/excelS7/项目总结报告.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/项目总结报告.md)
- 知识转移文档：[docs/excelS7/知识转移文档.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/知识转移文档.md)
- L1 阶段交付总结：[docs/excelS7/L1阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L1阶段交付总结.md)
- L2 阶段交付总结：[docs/excelS7/L2阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L2阶段交付总结.md)
- L3 阶段交付总结：[docs/excelS7/L3阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L3阶段交付总结.md)
- L4 阶段交付总结：[docs/excelS7/L4阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L4阶段交付总结.md)
- L5 阶段交付总结：[docs/excelS7/L5阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L5阶段交付总结.md)
- L6 阶段交付总结：[docs/excelS7/L6阶段交付总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excelS7/L6阶段交付总结.md)

## 5. 当前交付进度
- 已交付：
  - L1（单元格语义读取）：《L1阶段交付总结》
  - L2（规则语义读取 DV/CF/Hyperlink）：《L2阶段交付总结》
  - L3（表格对象 Table 读取）：《L3阶段交付总结》
  - L4（绘图与媒体 Drawing/Media 读取）：《L4阶段交付总结》
  - L5（图表/外链 Chart/ExternalLink 最小语义读取）：《L5阶段交付总结》
  - L6（测试/验收/收尾闭环）：《L6阶段交付总结》

## 6. 参考（不在本目录）
- 既有阶段总结（S1-S6）：[docs/excel/实施计划与阶段总结.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excel/实施计划与阶段总结.md)
- 既有用例（Excel 12）：[docs/excel/测试用例清单.md](D:/myProject_CPlusPlus/OfficeHelperCPlusPlus/docs/excel/测试用例清单.md)
- 既有资产：`docs/excel/测试资产清单.json`


