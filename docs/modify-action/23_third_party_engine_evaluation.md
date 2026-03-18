# 第三方引擎选型与合规评审记录（公式计算 / PPTX 渲染）

生成日期: 2026-03-17

本文件用于满足 NFR-006：当整改需要引入非 COM 第三方引擎（公式计算、PPTX 渲染）时，必须留下可追溯的选型与合规记录，并在落地前锁定版本与分发策略。

上游参考：

- `docs/modify/23_third_party_engine_evaluation.md`（调研阶段结论）

## 1. 约束（必须满足）

- 不依赖 Office/COM（DR-002）。
- 许可清晰、可分发、无商业授权争议（NFR-006）。
- 版本可锁定、构建/部署可复现。
- 失败可诊断（stdout/stderr/耗时/错误原因落盘）。

## 2. Excel 公式计算引擎候选

目标：覆盖当前模板集合所需的公式子集，使“无缓存值”场景也能得到结果，并以回归 diff=0 为验收硬门槛。

候选方向（需 PoC 后锁定）：

- 方案 A（优先）：引入 C++ 可分发公式引擎库
  - 优点：部署轻、调用开销低、可嵌入单测
  - 风险：公式覆盖与 Excel 语义差异，需要用真实模板公式集验证

- 方案 B：外部引擎进程（sidecar）
  - 说明：可以是 .NET/Java/Python 等实现的引擎，通过标准输入输出/JSON 协议与本仓库交互
  - 优点：引擎生态更丰富
  - 风险：部署复杂度提升，进程调用与环境一致性需要工程化

- 方案 C：受限解释器（仅支持模板使用的函数集）
  - 优点：可控、可最小化覆盖
  - 风险：维护成本与边界定义成本较高

PoC 要求：

- 用 `docs/modify/05_excel_module_detail_dataflow_comparison.md` 对应的真实公式单元格集合验证（例如报告中提到的 E26/E27/E38/E40 等）。
- 输出 artifacts：引擎版本、求值报告、diff 报告、stdout/stderr。

## 3. PPTX 渲染引擎候选（slide -> image）

目标：输出每页 slide 的图片与元信息，且不依赖 Office/COM。

候选方向（需 PoC 后锁定）：

- 方案 A：LibreOffice headless 渲染
  - 优点：对复杂 PPTX 版式相对更可落地
  - 风险：体积大、字体与渲染环境一致性要工程化、输出差异需要阈值策略

- 方案 B：纯库渲染（C++/跨平台库）
  - 优点：部署轻、集成度高
  - 风险：PPTX 版式支持不完整时落地风险高

PoC 要求：

- 固化输入 `pptx` 样例（可复现路径）。
- 输出 artifacts 结构（建议）：
  - `engine_name_version.txt`
  - `render_report.json`
  - `rendered/slide-001.png ...`
  - `baseline/slide-001.png ...`（一次性生成并固化的基线）
  - `pixel_diff_report.json`（含阈值策略）
  - `stdout.txt` / `stderr.txt`

## 4. 合规记录模板（落地前必须填写）

- 引擎名称：
- 版本号与来源（URL/commit/tag）：
- 许可证类型与许可文本路径：
- 是否允许分发（结论与依据）：
- NOTICE/归因要求：
- 打包/部署方式（安装包/便携包/随程序分发）：
- 安全与更新策略：
- PoC 结论（通过/不通过，原因）：
