# 问题日志（Issue Log）

> 目的：记录研发过程中遇到的关键技术问题、解决思路、结论与参考资料链接。本文为初版，后续随阶段迭代更新。

## I-0001：仅依赖高层 Excel 库难以保证无损 Round-trip

- 日期：2026-03-13
- 问题：使用 openpyxl/xlsxwriter 等库读取后再保存，可能会丢失或重写未支持的对象（如图片、图表等），与“无损”目标冲突。
- 影响：无法通过 L1（part 级一致）或更严格验收；回写会引入不可控漂移。
- 处理策略：
  - 采用 OOXML 包级 Round-trip：复制未改 parts，定点补丁写回。
  - 对未建模对象保留 raw parts（内联或 sidecar）。
- 参考：
  - openpyxl 文档（2.4 PDF）中关于“并非读取所有项目，图片与图表可能丢失”的说明：[openpyxl 2.4 documentation (PDF)](https://openpyxl.readthedocs.io/_/downloads/en/2.4/pdf/)
  - XlsxWriter 官方文档（写入工作簿类，定位其为生成器而非编辑器）：[XlsxWriter Workbook Class](https://xlsxwriter.readthedocs.io/workbook.html)

## I-0002：OOXML 规范与 Office 实际实现差异

- 日期：2026-03-13
- 问题：即使遵循 ECMA-376/ISO 29500，Microsoft Office 的实现存在扩展与差异点，影响互操作与渲染一致。
- 影响：部分对象在 Office 中的行为需要参考 Office 实现说明，否则可能“语义正确但 Office 打开不一致”。
- 处理策略：
  - 以 ECMA-376/ISO 29500 作为基础规范。
  - 针对 Office 特性与兼容性，参考 MS Open Specifications（MS-OE376 等）。
- 参考：
  - ECMA-376 标准入口：[ECMA-376 - Ecma International](https://ecma-international.org/publications-and-standards/standards/ecma-376/)
  - Microsoft Learn：Office 对 ECMA-376 的实现信息：[MS-OE376](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/db9b9b72-b10b-4e7e-844c-09f88c972219)

## I-0003：图片位置与锚点（oneCell/twoCell/absolute）建模复杂

- 日期：2026-03-13
- 问题：图片在 OOXML drawing 中通过不同 anchor 类型与偏移定义；同时涉及多级关系文件定位到 media 资源。
- 影响：若 JSON 建模不完整，回写易导致图片偏移、尺寸变化或丢失。
- 处理策略：
  - JSON 中明确记录 anchor 类型、起止单元格与 offsets、extents。
  - 原样保留 drawing 相关 raw parts，首期以“替换二进制不动 anchor”为主。
- 参考：
  - openpyxl 关于 anchors 的说明（虽为图表示例，但 anchor 模型一致）：[Positioning Charts with Anchors — openpyxl](https://openpyxl.readthedocs.io/en/3.1/charts/anchors.html)

## I-0004：页眉页脚图片（VML/drawingHF）高风险

- 日期：2026-03-13
- 问题：页眉页脚文本在 worksheet XML 中可表达，但图片常涉及 VML 与额外关系链，跨版本/工具差异大。
- 影响：首期若承诺“可编辑并无损回写”风险极高；容易引入不可控漂移。
- 处理策略：
  - 首期：页眉页脚图片以“保留 raw parts，确保不丢失”为目标；文本字段可编辑。
  - 后续：单独立项并补充规范/样例驱动开发。
- 参考：
  - ECMA-376 与 MS-OE376（见 I-0002）

## I-0005：`.xls`（BIFF）无损可编辑可行性存疑

- 日期：2026-03-13
- 问题：`.xls` 是二进制格式，元素表达与 OOXML 完全不同；开源生态对“保真编辑 + 无损回写”支持有限。
- 影响：若强行纳入首期，可能拖垮交付节奏且无法验收。
- 处理策略：
  - 分阶段：首期聚焦 `.xlsx/.xlsm`；`.xls` 作为二阶段评估项（仅封存/转换/有限支持）。

## I-0006：inline Base64 导致 JSON 体积膨胀

- 日期：2026-03-13
- 问题：ExcelJsonV0 在 `package.storage.mode=inline` 下会把所有 parts（含图片等二进制）Base64 内联，JSON 文件可能非常大。
- 影响：影响传输、存储、diff 体验与处理性能；对大文件不友好。
- 处理策略：
  - 实现 `sidecar` 模式：`package.parts[].storage.sidecarPath` 指向外部目录；JSON 仅保留索引与 hash。
  - 在 CLI 中提供 `--storage sidecar --sidecar-dir ...`（已实现）。
- 状态：已实现（截至 2026-03-13，CLI 与 API 均支持 sidecar 导出与回放）。

## I-0007：json2excel（有 operations）临时文件名冲突

- 日期：2026-03-13
- 问题：当从 `package.parts` 重建临时 xlsx 后再应用 `operations[]` 时，若使用固定临时文件名，可能在并发运行时互相覆盖，导致输出不稳定。
- 影响：端到端测试/CI 并发场景下存在隐患。
- 处理策略：
  - 使用唯一临时路径（时间戳/随机因子），并在失败路径中清理临时文件。
- 状态：已修复（实现层已改为唯一临时文件名）。

## I-0008：行/列属性回写的范围拆分复杂

- 日期：2026-03-13
- 问题：OOXML 的 `<cols><col .../></cols>` 允许用 `min/max` 表达范围，并可能出现重叠/拆分；精确修改某一列属性可能需要拆分既有范围节点。
- 影响：若实现不谨慎，可能引入重复/重叠定义，导致 Excel 打开时表现不确定。
- 处理策略（当前实现最小集）：
  - `set_col` 优先按精确 `min=max` 写入/更新；不主动拆分重叠范围节点。
  - 后续若遇到真实样例冲突，再引入“范围拆分/合并”的受控算法与回归用例。

## I-0009：修改回写场景的 L1 差异需要 allowlist/归因规则支撑

- 日期：2026-03-13
- 问题：一旦允许“可编辑回写”，严格 L1（全 part 一致）在编辑场景必然失败；需要“允许变化白名单”与差异归因规则来判断是否为预期变化。
- 影响：若缺少规则，CI 验收不可落地，或者误报/漏报会降低可信度。
- 处理策略（当前实现最小集）：
  - `verify-excel` 支持 `--allow-part-prefix` allowlist 前缀过滤差异，并输出 `ignored_*` 字段用于审阅。
  - 后续增强：从“编辑意图/operations[]”自动推导允许变化 parts（归因规则），并提供可配置规则集文件。
