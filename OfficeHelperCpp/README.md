# OfficeHelperCpp

Office Helper C++ Library for PowerPoint processing

## 项目结构

```
OfficeHelperCpp/
├── include/          # 头文件
│   ├── api/         # API 接口层
│   ├── core/        # 核心层
│   ├── elements/    # 元素层
│   ├── components/  # 组件层
│   ├── models/      # 数据模型
│   └── utils/        # 工具类
├── src/             # 源文件
├── third_party/     # 第三方库
├── tests/           # 测试文件
└── CMakeLists.txt   # CMake 配置
```

## 构建要求

- CMake 3.15+
- C++17 编译器
- vcpkg (可选,用于依赖管理)

## 依赖库

- pugixml: XML 解析
- nlohmann-json: JSON 处理
- minizip: ZIP 文件处理

## 构建步骤

### 使用 vcpkg (推荐，manifest 模式)

```bash
# 依赖在 vcpkg.json 里声明（manifest 模式）；无需手动逐个 install
# 配置 CMake（Windows 示例）
cmake -S . -B build -DCMAKE_TOOLCHAIN_FILE=%VCPKG_ROOT%/scripts/buildsystems/vcpkg.cmake

# 构建
cmake --build build --config Release

# 运行测试（可选）
ctest --test-dir build -C Release
```

### 不使用 vcpkg

目前 CMake 默认按 `find_package` 的 imported targets 查找依赖；如果不使用 vcpkg，请自行提供这些包的 CMake config（或改造 CMakeLists）。

## 运行测试

```bash
cd build
./bin/OfficeHelperCppTests
```

## 当前状态

**阶段 1: 基础架构** (进行中)

- ✅ 项目结构已搭建
- ✅ CMake 配置完成
- ✅ Logger 工具类已实现
- ✅ UnitConverter 工具类已实现
- ✅ 基础 Models 已实现
- ⏳ 编译验证中

## 开发计划

详见 `docs/10_总体实施方案与阶段复盘流程.md`

