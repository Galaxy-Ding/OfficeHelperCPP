# 任务清单（OfficeHelperCPP 整改）

生成日期: 2026-03-17

本清单把 `docs/modify/10_task_list.md` 的任务落到本仓库 `OfficeHelperCpp` 的具体整改工作上，默认遵循 DR-001/DR-002/DR-003（见 `06_requirements.md`）。

## 阶段 1（低风险基础整改，优先）

1. 修复 Excel sharedStrings/richText 顺序问题
   - 代码位置：`OfficeHelperCpp/src/api/excel_reader.cpp`（`ParseSharedStrings`）
   - 交付：单测 + 对比样例复现不再出现表头字符序列异常

2. 固化 CLI 输出契约与可诊断性
   - 代码位置：`OfficeHelperCpp/src/demo_main.cpp`
   - 交付：错误时输出/落盘（参数、工作目录、stdout/stderr、耗时），JSON schema 版本字段明确

3. 建立/补齐回归基座与 golden artifacts 机制
   - 代码位置：`OfficeHelperCpp/tests/*` +（必要时）新增 `tests/integration` 用例与数据
   - 交付：可重复运行的回归命令，产物落盘路径与结构固定

## 阶段 2（阻断项能力补齐，必须）

4. Excel 公式计算能力落地
   - 交付：当公式单元格无 `<v>` 缓存值时仍能得到结果（不依赖 Office/COM）
   - 验收硬门槛：对齐 `docs/modify/05_excel_module_detail_dataflow_comparison.md` 的 diff=0 口径
   - 依赖：三方引擎选型与合规记录（`23_third_party_engine_evaluation.md`）

5. Word 模板填充引擎工程化（覆盖真实模板链路）
   - 代码位置：基于 `OfficeHelperCpp/src/api/word_template_filler.cpp` 升级为可配置组件
   - 交付：字段集替换、跨 run、覆盖 header/footer、图片插入、书签/定位信息输出
   - 验收：`docs/modify/16_word_template_fill_dataflow_comparison.md` GAP 清零（至少 header/footer 不残留占位符）

6. PPTX slide -> image 渲染去 COM
   - 代码位置：`OfficeHelperCpp/src/demo_main.cpp` 新增 CLI mode + `PptxRenderer` 封装
   - 交付：每页 PNG/JPG + render_report + logs；并固化回归口径（像素级/版式级）
   - 依赖：三方渲染引擎选型与合规记录（`23_third_party_engine_evaluation.md`）

## 阶段 3（优化与扩展，可选）

7. 性能与兼容性优化
   - Excel：大表过滤、并行解析、内存占用优化
   - Word：复杂结构（表格嵌套、字段、特殊控件）覆盖提升
   - PPTX：渲染一致性（字体包/渲染环境固化）与速度优化
