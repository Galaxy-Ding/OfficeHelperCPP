# 第三方引擎选型与合规评审记录（Excel 公式 / PPTX 渲染）

生成日期: 2026-03-17
目标: 在 DR-001/DR-002 约束下补齐 Excel 公式计算与 PPTX 渲染去 COM；在 DR-003 允许引入第三方的前提下，给出“可落地且无收费争议”的选型结论，并留下可追溯的评审记录。

约束:
- DR-001: 不允许混合方案（不得保留 ClosedXML/OpenXML/Office COM 旧链路作为交付形态）
- DR-002: 去 COM 是硬门槛
- DR-003: 允许引入新的非 COM 第三方引擎，但必须满足 NFR-006（许可证清晰、可分发、无商业授权争议）

## 1. 评审输出（建议已给出一版，落地前需复核）

- Excel 公式计算引擎:
  - 推荐结论: **首选 NPOI（纯 .NET，公式计算能力）+ 受限解释器兜底**
  - 版本/来源: 待在工程 PoC 时锁定版本（必须记录到依赖清单）
  - 许可证: 需以最终引入版本的 LICENSE 为准，要求满足 NFR-006（可分发、无收费争议）
  - 选择理由:
    - 工程集成简单（NuGet），不引入外部二进制部署负担
    - 适合“按配置读取 A1 + 公式重算”场景，便于做单元格级别的可复现回归
  - 主要风险:
    - 公式覆盖率与 Excel 真实语义可能存在差异（尤其是复杂函数、日期/区域设置、数组公式等）
    - 需要以 `05_excel_module_detail_dataflow_comparison.md` 的真实模板公式集合做 PoC 验证

- PPTX 渲染引擎（slide -> image）:
  - 推荐结论: **首选 LibreOffice headless（soffice）导出 PNG**
  - 版本/来源: 待在工程 PoC 时锁定版本与安装/打包方式（必须记录到依赖清单）
  - 许可证: 需以最终引入版本的 LICENSE 为准，要求满足 NFR-006（可分发、无收费争议）
  - 选择理由:
    - 非 COM，满足 DR-002
    - 在复杂 PPTX 版式渲染上通常比“纯库渲染”更可落地
  - 主要风险:
    - 体积大，部署/运行环境一致性（字体、渲染差异）需要工程化约束
    - 对像素级对比需要引入稳定的字体与渲染环境策略

## 2. 评审标准（统一口径）

功能正确性:
- Excel: 以 `05_excel_module_detail_dataflow_comparison.md` diff=0 为硬门槛
- Word: 以 `16_word_template_fill_dataflow_comparison.md` GAP 清零为硬门槛（Word 不在本评审主范围，但不得引入 OpenXML 旧链路）
- PPTX: 必须输出每页 slide 图片，且不依赖 Office/COM；验收需定义像素级或版式级标准并固化 artifacts

工程化:
- 可在 Windows 环境稳定运行（含中文路径）
- 可观测（stderr/stdout/耗时/失败原因落盘）
- 可发布/可部署（若需额外二进制，需明确打包策略与运行时探测）

合规:
- 许可证清晰、可分发、无“非商业/商业购买”争议
- 需要时提供 NOTICE/归因文件
- 版本锁定，可复现构建

## 3. 候选方案清单（初始）

说明: 此处仅列候选方向，最终以 LICENSE 文件与内部合规确认结果为准。

### 3.1 Excel 公式计算候选

- 方案 E1: NPOI（.NET，公式计算引擎）
  - 形态: NuGet 依赖（纯库）
  - 适配方式: 打开 xlsx -> 触发公式计算 -> 读取指定 cell 的 computed value
  - 优点: 集成成本低、无外部二进制
  - 风险: 公式覆盖/语义差异；需要以真实模板公式集合验证
  - 合规: 必须核对 LICENSE/NOTICE（满足 NFR-006）

- 方案 E2: LibreOffice headless Calc（非 COM，外部进程）重算后读取值
  - 形态: 外部进程（`soffice --headless ...`），可能需要通过导出/中间格式拿到计算后的值
  - 优点: 语义更接近真实办公套件的计算行为
  - 风险: 部署重、性能与稳定性、输出提取链路复杂
  - 合规: 必须核对 LICENSE/NOTICE（满足 NFR-006）

- 方案 E3: 受限公式解释器（仅覆盖当前模板公式集合）
  - 优点: 纯库集成，部署简单
  - 优点: 可控、可按模板迭代、可精确对齐当前模板需要
  - 风险: 模板变化会持续产生维护成本；需要建立“公式集合清单”与回归

### 3.2 PPTX 渲染候选

- 方案 P1: LibreOffice headless（PPTX -> PNG）
  - 形态: 外部进程（`soffice`），导出每页 slide 图片
  - 优点: 非 COM，兼容复杂版式更可落地
  - 风险: 部署重、字体一致性控制、渲染一致性与性能
  - 合规: 必须核对 LICENSE/NOTICE（满足 NFR-006）

- 方案 P2: LibreOffice headless（PPTX -> PDF）+ PDF -> PNG（非 COM）
  - 优点: 成熟度相对更高，快速落地
  - 风险: 需要额外 PDF 栅格化工具链；PDF 工具的许可证可能更敏感（必须严格合规）

- 方案 P3: 纯库 PPTX 渲染引擎（非 COM）
  - 优点: 部署轻、可控
  - 风险: 开源实现成熟度通常不足，兼容复杂版式成本高
  - 备注: 仅作为长期路线候选，短期不建议押注

## 3.3 推荐路线（可落地优先）

### Excel 公式（推荐）

路线:
- 优先落地 E1（NPOI）:
  - 目标: 以最小工程成本实现公式计算对齐，并能在 probe 中固化对比
- 同时准备 E3（受限公式解释器）作为兜底:
  - 用途: 当 NPOI 对个别公式/行为不兼容时，以“只覆盖当前模板公式集合”的方式补齐差异

验收硬门槛:
- `05_excel_module_detail_dataflow_comparison.md` diff=0

### PPTX 渲染（推荐）

路线:
- 优先落地 P1（LibreOffice headless -> PNG）
  - 目标: 快速实现 “slide -> image” 去 COM，并固化渲染 artifacts
- 若 P1 无法满足某些版式/字体一致性，可评估 P2（中间 PDF）但必须更严格做许可证合规

验收硬门槛:
- 新增渲染对比报告（见 4.2）通过，并在 `14_acceptance_checklist.md` 勾选通过

## 4. PoC 计划（必须执行）

### 4.1 PoC-EXCEL-FORMULA-001（公式计算）

输入:
- `docs/modify/artifacts/excel_module_detail/input.xlsx`
- `docs/modify/artifacts/excel_module_detail/input.xlsx.canonical.json`（可用作对照）

目标:
- 让公式单元格（例如 `E26/E27/E38/E40` 抽样，见 `05_excel_module_detail_dataflow_comparison.md`）产生可用数值
- 最终使“模组明细 69 字段” new 侧输出与旧实现一致（diff=0）

新增验收报告（需由 probe 生成）:
- `24_excel_formula_calc_dataflow_comparison.md`

PoC 产物规划（落到 artifacts，必须可复现）:
- `docs/modify/artifacts/excel_formula_calc/`
  - `input.xlsx`（复制一份，便于单目录复现）
  - `engine_name_version.txt`（记录引擎/版本/许可证核对结果的摘要）
  - `computed_cells.json`（本次计算用到的关键单元格 computed value 列表，便于定位差异）
  - `module_detail_old.json`（旧实现 69 字段输出）
  - `module_detail_new.json`（新实现 69 字段输出）
  - `module_detail_diff.json`（结构化 diff）
  - `stdout.txt` / `stderr.txt`（若为外部进程方案则必须有；纯库方案也建议写入日志摘要）

验收:
- `05_excel_module_detail_dataflow_comparison.md` diff=0（最终硬门槛）
- `24_excel_formula_calc_dataflow_comparison.md` 中明确记录引擎与版本、关键公式覆盖与差异排查指引

### 4.2 PoC-PPTX-RENDER-001（渲染去 COM）

输入:
- `docs/modify/artifacts/pptx_replacement` 中样例 pptx（见 `17_pptx_replacement_research.md`）

目标:
- 输出每页 slide 的 PNG/JPG 与元信息（尺寸/DPI/耗时/失败原因）
- 不依赖 Office/COM（DR-002）

新增验收报告（需由 probe 生成）:
- `25_pptx_render_dataflow_comparison.md`

PoC 产物规划（落到 artifacts，必须可复现）:
- `docs/modify/artifacts/pptx_render/`
  - `input.pptx`（复制一份，便于单目录复现）
  - `engine_name_version.txt`（记录引擎/版本/许可证核对结果摘要）
  - `render_report.json`（每页 slide 的尺寸、dpi、耗时、失败原因）
  - `rendered/slide-001.png` ...（渲染输出）
  - `baseline/slide-001.png` ...（一次性生成并固化的 golden baseline；可以来源于旧 COM 链路，但只允许作为 baseline 产物存在）
  - `pixel_diff_report.json`（像素级对比结果；需定义阈值策略）
  - `stdout.txt` / `stderr.txt`（外部进程必须有）

验收:
- `25_pptx_render_dataflow_comparison.md` 对比结论通过
- `14_acceptance_checklist.md` 的 PPTX 渲染项勾选通过

## 5. 决策记录（留档）

记录项:
- 评审时间:
- 评审人员:
- 结论:
- 备注:
