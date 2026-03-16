# C++ 重构文档索引

本文档集提供了将 OfficeHelperCpp 项目从 C# 重构为 C++ 的完整指南。

## 文档列表

### 1. [总体架构与重构方案](./01_总体架构与重构方案.md)
- 项目概述
- 架构设计
- 技术栈对比
- 实现阶段规划
- 关键技术点

### 2. [API 层重构文档](./02_API层重构文档.md)
- OfficeHelperWrapper（静态包装器）
- PowerPointReader（读取器接口）
- PowerPointWriter（写入器接口）
- 每个函数的详细实现逻辑

### 3. [Core 层重构文档](./03_Core层重构文档.md)
- Readers 模块（PresentationReader, SlideReader, StyleReader）
- Writers 模块（VstoSlideWriter, VstoShapeWriter）
- Converters 模块（JsonConverter, JsonToVstoConverter）
- 每个类的详细实现逻辑

### 4. [Elements 和 Components 重构文档](./04_Elements和Components重构文档.md)
- BaseElement（基类）
- 各种元素类型（TextBox, Picture, Table 等）
- 各种组件类型（Text, Fill, Line, Shadow 等）
- ElementFactory（元素工厂）
- 每个类的详细实现逻辑

### 5. [Utils 工具类重构文档](./05_Utils工具类重构文档.md)
- Logger（日志记录）
- UnitConverter（单位转换）
- ColorHelper（颜色处理）
- VstoHelper（VSTO 辅助函数）
- GradientHelper（渐变处理）
- FileLockChecker（文件锁定检查）
- 每个工具类的详细实现逻辑

### 6. [Models 数据模型重构文档](./06_Models数据模型重构文档.md)
- Info Models（信息模型）
- Json Models（JSON 模型）
- 基础模型（ColorInfo, FillInfo, ShadowInfo 等）
- JSON 序列化支持

### 7. [COM Interop 实现文档](./07_COM_Interop实现文档.md)
- COM 基础
- PowerPoint COM 接口使用
- 应用程序、演示文稿、幻灯片、形状对象操作
- 错误处理
- 文件保存策略
- 性能优化

### 8. [构建和部署文档](./08_构建和部署文档.md)
- CMake 配置
- 构建步骤
- 依赖管理
- 部署方案
- 测试配置
- 持续集成

### 9. [日志系统设计文档](./09_日志系统设计文档.md)
- 日志等级（Trace, Debug, Info, Warning, Error, Fatal）
- 日志层级（API, Core, Elements, Components, Utils, COM, System）
- 流程节点（Start, End, Step, Checkpoint, Branch, Loop, Error）
- 函数追踪（自动记录函数进入/退出）
- 日志格式和使用示例

### 10. [总体实施方案与阶段复盘流程](./10_总体实施方案与阶段复盘流程.md)
- 总体实施步骤（S0-S5）
- 阶段门禁（Stage Gate）：未总结不进入下一阶段
- 阶段总结模板：预计 vs 实际偏差、根因、修正动作、对下一阶段影响
- 进入下一阶段必读清单：先读上一阶段总结再推进

## 使用指南

### 快速开始

1. **阅读总体架构文档**：了解整体设计思路
2. **选择模块开始实现**：建议按以下顺序：
   - Utils 工具类（基础工具）
   - Models 数据模型（数据结构）
   - Core 层（核心业务逻辑）
   - Elements 和 Components（元素和组件）
   - API 层（对外接口）
3. **参考对应文档**：每个模块都有详细的实现文档

### 实现顺序建议

#### 阶段 1：基础架构（2-3 周）
1. 搭建项目结构
2. 集成第三方库（pugixml, nlohmann/json, minizip）
3. 实现基础工具类（Logger, UnitConverter）
4. 实现基础数据模型

#### 阶段 2：OpenXML 读取（4-6 周）
1. 实现 ZIP 解压和 XML 解析
2. 实现 PresentationReader
3. 实现 SlideReader
4. 实现各种 Element 和 Component 的读取

#### 阶段 3：JSON 转换（2-3 周）
1. 实现 JsonConverter（Info → JSON）
2. 实现 JsonToVstoConverter（JSON → Info）
3. 完善数据模型序列化

#### 阶段 4：COM Interop 写入（4-6 周）
1. 实现 COM 接口封装
2. 实现 PowerPointWriter
3. 实现 VstoSlideWriter
4. 实现 VstoShapeWriter

#### 阶段 5：测试和优化（2-3 周）
1. 单元测试
2. 集成测试
3. 性能优化
4. 错误处理完善

## 关键技术点

### OpenXML 文件处理
- PPTX 文件本质是 ZIP 压缩包
- 需要解析 XML 文件和关系文件
- 使用 pugixml 解析 XML
- 使用 minizip 解压 ZIP

### COM Interop
- 使用 `#import` 导入类型库
- 使用 `_com_ptr_t` 智能指针管理 COM 对象
- 必须在 STA 线程中运行
- 正确处理 COM 对象生命周期

### JSON 处理
- 使用 nlohmann/json 进行序列化/反序列化
- 所有模型类需要支持 JSON 转换

### 单位转换
- OpenXML 使用 EMU（English Metric Units）
- VSTO 使用 Points
- 需要精确的单位转换函数

### 日志系统
- 分层日志：每一层都有标志性的日志开头
- 分级日志：不同等级可以看到不同底层的代码日志
- 流程节点：适用于所有操作的流程节点标识
- 函数追踪：每个函数都有自己的名字标识，方便追踪调用链
- 详细设计请参考：[日志系统设计文档](./09_日志系统设计文档.md)

## 注意事项

1. **内存管理**：使用智能指针，遵循 RAII 原则
2. **错误处理**：所有方法都要有完善的错误处理
3. **线程安全**：COM 对象不是线程安全的
4. **编码问题**：正确处理 UTF-8 和 UTF-16 编码
5. **性能优化**：减少不必要的 COM 调用，使用批量操作

## 参考资源

- [OpenXML 规范](https://www.ecma-international.org/publications-and-standards/standards/ecma-376/)
- [COM 编程指南](https://docs.microsoft.com/en-us/cpp/atl/introduction-to-com)
- [nlohmann/json](https://github.com/nlohmann/json)
- [pugixml](https://pugixml.org/)
- [minizip](https://github.com/nmoinvaz/minizip)

## 问题反馈

如果在实现过程中遇到问题，请：
1. 查阅对应的详细文档
2. 检查代码示例
3. 参考 C# 原实现
4. 查看注意事项部分

## 更新日志

- 2024-01-XX：初始版本，包含所有模块的详细重构文档
- 2024-01-XX：新增日志系统设计文档，实现分层、分级、带函数名和流程节点的日志系统


## Office (Excel/Word) Docs
- ./excel/实施计划与阶段总结.md
- ./excel/测试资产清单.json
- ./excel/测试用例清单.md
- ./excel/开发总结清单.md
- ./word/实施计划与阶段总结.md
- ./word/测试资产清单.json
- ./word/测试用例清单.md
- ./word/开发总结清单.md
