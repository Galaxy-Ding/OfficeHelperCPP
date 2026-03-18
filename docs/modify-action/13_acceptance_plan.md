# 验收计划（OfficeHelperCPP 整改）

生成日期: 2026-03-17

## 1. 验收目标

- 本仓库补齐能力后，下游工程可实现“全量替换 + 去 COM”的目标能力，不再依赖旧链路补缺口（DR-001）。
- PPTX 渲染导图链路不依赖 Office/COM（DR-002）。
- 若引入三方引擎，许可与可分发性通过合规检查（NFR-006）。

## 2. 验收输入

- 需求与范围：`docs/modify-action/06_requirements.md`、`docs/modify-action/07_project_scope.md`
- 设计与任务：`docs/modify-action/09_detailed_design.md`、`docs/modify-action/10_task_list.md`
- 测试与回归证据：`docs/modify-action/12_test_plan.md` + 对应 artifacts/logs
- 上游调研证据（参考）：`docs/modify/*` 与 `docs/modify/artifacts/*`

## 3. 验收方式

- 以“固定输入样例 + 可重复运行 + diff/校验”为硬门槛。
- 对外部引擎调用进行失败注入验证（输入损坏、输出目录不可写、超时等），确保错误可诊断、日志可定位。

## 4. 验收角色

- 需求方/业务负责人：确认验收口径与输出可用性。
- 开发负责人：提供实现与回归脚本/说明。
- 测试/QA：执行验收清单并签字确认。
