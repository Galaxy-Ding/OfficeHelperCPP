# OfficeHelperCpp API 使用文档（给第三方集成）

适用版本：`OfficeHelperCpp 2.0.0`（`OfficeHelper::OfficeHelperWrapper::VERSION = "2.0.0-CPP"`）

本文档面向“把本工程能力集成到第三方软件”的场景，提供两种使用方式：

1. **链接静态库（推荐）**：第三方项目以 CMake `add_subdirectory` 方式引入本库，直接调用 C++ API。
2. **命令行调用（可选）**：第三方以进程方式调用 `OfficeHelperCppDemo.exe`/`OfficeHelperWordRunner.exe`，通过文件/JSON 交互。

---

## 1. 能力概述

本库提供对 Office OpenXML 文件的处理能力（不依赖安装 Office）：

- PowerPoint：读取 `.pptx` -> JSON；根据 JSON + 模板 `.pptx` 生成输出 `.pptx`
- Excel：读取 `.xlsx` -> JSON（多档“语义”抽取 profile）；导出 ExcelJsonV0（可 inline/sidecar 存储）；支持 L1（part-level）round-trip 校验
- Word：读取 `.docx` -> JSON；根据 JSON 生成 `.docx`（MVP）；提供 Word 模板填充/插图的演示性接口

---

## 2. 集成方式 A：作为静态库链接（推荐）

### 2.1 环境要求

- Windows / MSVC（当前工程默认以 MSVC 为主；CMake 也支持非 MSVC 编译器，但第三方需自行验证）
- CMake 3.15+
- C++17
- 依赖库（vcpkg manifest 模式推荐）：
  - `pugixml`
  - `nlohmann-json`
  - `minizip`
  - `zlib`（由 `minizip`/CMake 查找引入）

本库 CMake 目标：

- `OfficeHelperCpp`：静态库目标（`add_library(OfficeHelperCpp STATIC ...)`）

### 2.2 使用 vcpkg（推荐）

本库目录 `OfficeHelperCpp/vcpkg.json` 已声明依赖。第三方项目建议使用 vcpkg toolchain：

```cmake
# CMakeLists.txt (third-party app)
cmake_minimum_required(VERSION 3.15)
project(ThirdPartyApp LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

# 通过 -DCMAKE_TOOLCHAIN_FILE=%VCPKG_ROOT%/scripts/buildsystems/vcpkg.cmake 配置
# 或在这里 cache 住（如果你们工程策略允许）
# set(CMAKE_TOOLCHAIN_FILE "$ENV{VCPKG_ROOT}/scripts/buildsystems/vcpkg.cmake" CACHE STRING "")

add_subdirectory(path/to/OfficeHelperCpp OfficeHelperCpp-build)

add_executable(third_party_app main.cpp)
target_link_libraries(third_party_app PRIVATE OfficeHelperCpp)
```

构建示例（Windows PowerShell）：

```powershell
cmake -S . -B build -DCMAKE_TOOLCHAIN_FILE=$env:VCPKG_ROOT/scripts/buildsystems/vcpkg.cmake
cmake --build build --config Release
```

说明：

- 如果 vcpkg 使用的是动态库 triplet（常见 `x64-windows`），运行时可能需要把依赖 DLL 放到 `.exe` 同目录。`OfficeHelperCpp` 工程里对自家 demo/test 通过 `$<TARGET_RUNTIME_DLLS:...>` 做了自动拷贝，第三方工程可复用同样方式。

---

## 3. 集成方式 B：命令行调用（可选）

工程会生成可执行程序（名称以实际构建产物为准）：

- `OfficeHelperCppDemo`：支持 pptx/excel/word 的抽取、对比、excel round-trip 校验、excel2json/json2excel 等
- `OfficeHelperWordRunner`：读取同目录 `word_runner_config.json` 一键执行 Word 任务
- `OfficeHelperWordDemo`：Word MVP 演示（patch/文本生成 docx）

第三方如果不方便链接 C++ 静态库，可以直接调用 `OfficeHelperCppDemo`，通过输入/输出文件交互。`OfficeHelperCppDemo --help` 会输出参数说明（工程 `src/demo_main.cpp` 内也有完整帮助文本）。

常用命令示例（以构建输出目录为当前目录）：

```powershell
# PPTX -> canonical JSON
.\OfficeHelperCppDemo.exe --mode extract --input D:\data\demo.pptx --output D:\out\demo.json

# PPTX -> legacy JSON（带 title 配置）
.\OfficeHelperCppDemo.exe --mode extract-legacy --input D:\data\demo.pptx --output D:\out\demo_legacy.json --title-yaml D:\cfg\title.yml --title-version v1

# Excel -> canonical JSON（默认 profile）
.\OfficeHelperCppDemo.exe --mode extract-excel --input D:\data\demo.xlsx --output D:\out\demo.xlsx.json

# Excel -> ExcelJsonV0（sidecar）
.\OfficeHelperCppDemo.exe --mode excel2json --input D:\data\demo.xlsx --output D:\out\demo.v0.json --storage sidecar

# Excel round-trip 校验
.\OfficeHelperCppDemo.exe --mode verify-excel --original D:\data\a.xlsx --roundtrip D:\data\b.xlsx --output D:\out\verify_report.json

# Word -> JSON
.\OfficeHelperCppDemo.exe --mode extract-word --input D:\data\demo.docx --output D:\out\demo.docx.json
```

注意（Windows PowerShell 5.1）：

- 将程序输出重定向到文件（`> out.json`）有时会导致 UTF-16/乱码；更稳妥方式是使用 `--output out.json` 或改用 `cmd.exe` 重定向。

---

## 4. API 基础约定

### 4.1 命名空间与头文件

所有公共 API 位于命名空间：

- `namespace OfficeHelper`

建议第三方只直接包含 `include/api/` 下的头文件（稳定层）。最常用入口：

- `#include "api/office_helper_wrapper.hpp"`

### 4.2 字符串与路径编码

API 参数类型多为 `std::string`，注释约定文件路径为 **UTF-8**。

在 Windows 上工程内部会做“UTF-8 或 ACP”的兼容处理（见 `PathCompat`），但第三方依然建议统一传入 UTF-8：

- 例：`u8"D:\\data\\测试.pptx"`

### 4.3 错误处理

本库对外接口主要有两类返回形式：

1. 返回 `std::string`（JSON 文本）
   - 成功：返回业务 JSON
   - 失败：返回包含 `error` 字段的 JSON，例如：
     - `{"error":"文件不存在: D:/.../a.pptx"}`
2. 返回 `bool`
   - 成功：`true`
   - 失败：`false`（部分场景会通过 `OfficeHelper::Logger` 记录错误日志）

第三方推荐做法：

- 对 `std::string` 返回值先 `parse` 成 JSON，检查是否存在 `error` 字段。
- 对 `bool` 返回值为 `false` 时，结合日志/输入输出文件定位问题。

### 4.4 日志

日志工具类：`OfficeHelper::Logger`（`#include "utils/logger.hpp"`）

第三方可在程序启动处配置：

- `Logger::SetLogLevel(...)`
- `Logger::SetLogFile(...)`
- `Logger::SetConsoleOutput(true/false)`
- `Logger::SetFileOutput(true/false)`

---

## 5. 推荐入口：OfficeHelperWrapper（最简集成）

头文件：`api/office_helper_wrapper.hpp`

该类是“静态包装器”，把 Reader/Writer 组合成一组简单静态函数，适合第三方直接调用。

### 5.1 版本与能力查询

```cpp
std::string version = OfficeHelper::OfficeHelperWrapper::GetVersion();
std::string infoJson = OfficeHelper::OfficeHelperWrapper::GetLibraryInfo();
```

`GetLibraryInfo()` 返回一个 JSON 字符串，包含 name/version/capabilities 等字段。

### 5.2 PowerPoint（PPTX）

1) PPTX -> canonical JSON（字符串）

```cpp
std::string json = OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(pptxPathUtf8);
```

2) PPTX -> canonical JSON（带兼容视图）

```cpp
OfficeHelper::CompatibilityOptions opt;
opt.compatMode = "legacy_debug_v1";
opt.titleYamlPath = titleYamlPathUtf8;      // 可空
opt.titleConfigVersion = "v1";              // 可空
opt.enableTitleFallback = false;
opt.enableTitleDiagnostics = false;
opt.strictSchema = false;
opt.strictValues = false;

std::string json = OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToCanonicalCompatJson(pptxPathUtf8, opt);
```

3) 输出到 JSON 文件

```cpp
bool ok = OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToFile(pptxPathUtf8, outJsonPathUtf8);
```

4) JSON + 模板 PPTX -> 新 PPTX

```cpp
bool ok = OfficeHelper::OfficeHelperWrapper::WritePowerPointFromJson(
    templatePptxPathUtf8,
    jsonText,
    outPptxPathUtf8
);
```

5) 生成 JSON 与基线 JSON 对比（用于回归验证）

```cpp
OfficeHelper::CompareOptions opt;
opt.strictSchema = true;
opt.strictValues = true;

std::string diffReport = OfficeHelper::OfficeHelperWrapper::CompareWithLegacyJson(
    generatedJsonText,
    baselineJsonText,
    opt
);
```

对比文件版本：

```cpp
std::string diffReport = OfficeHelper::OfficeHelperWrapper::CompareWithLegacyJsonFiles(
    generatedJsonPathUtf8,
    baselineJsonPathUtf8,
    opt
);
```

### 5.3 Excel（XLSX）

1) XLSX -> canonical JSON（默认选项）

```cpp
std::string json = OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(xlsxPathUtf8);
```

2) XLSX -> canonical JSON（带 ExcelReadOptions）

```cpp
OfficeHelper::ExcelReadOptions opt;
opt.profile = "semantic_l3"; // skeleton | semantic_l1..l5
opt.include_sheets = {"Sheet1"};
opt.include_ranges = {"Sheet1!A1:C30"};
opt.resolve_shared_strings = true;
opt.max_cells_per_sheet = 200000;
opt.include_style_table = false;

std::string json = OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(xlsxPathUtf8, opt);
```

3) Excel JSON v0（“解包级”导出，可用于 round-trip）

```cpp
std::string jsonV0 = OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(xlsxPathUtf8, opt);
```

4) ExcelJsonV0 输出到文件（支持 inline/sidecar）

```cpp
// storageMode: "inline" | "sidecar"
// sidecarDir: 为空时默认 "<output_json_filename>.sidecar"（与 json 同目录）
bool ok = OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0ToFile(
    xlsxPathUtf8,
    outJsonPathUtf8,
    opt,
    "sidecar",
    ""   // 或 "my.sidecar"
);
```

sidecar 模式行为要点：

- 输出 JSON 中 `package.parts[*].storage.inlineBase64` 会被替换为 `storage.sidecarPath`
- 二进制内容会写入 `<sidecarDir>/<partPath>`，例如 `.../out.json.sidecar/xl/workbook.xml`

5) 写回 Excel（从 JSON）

```cpp
bool ok1 = OfficeHelper::OfficeHelperWrapper::WriteExcelFromJson(jsonText, outXlsxPathUtf8);
bool ok2 = OfficeHelper::OfficeHelperWrapper::WriteExcelFromJsonFile(inJsonPathUtf8, outXlsxPathUtf8);
```

6) Excel round-trip 校验（L1：part-level sha256）

```cpp
std::string report = OfficeHelper::OfficeHelperWrapper::VerifyExcelRoundtripL1(
    originalXlsxPathUtf8,
    roundtripXlsxPathUtf8
);
```

带 allowlist：

```cpp
// rulesJson 支持两种形式：
// 1) JSON 数组：["xl/calcChain.xml","docProps/"]
// 2) JSON 对象：{"allowPartPrefixes":["xl/calcChain.xml","docProps/"]}
std::string rulesJson = R"({"allowPartPrefixes":["xl/calcChain.xml","docProps/"]})";

std::string report = OfficeHelper::OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(
    originalXlsxPathUtf8,
    roundtripXlsxPathUtf8,
    rulesJson
);
```

报告 JSON 关键字段（示例）：

- `passed`：忽略 allowlist 后是否通过
- `passed_strict`：包含被忽略项在内是否“严格通过”
- `missing_parts` / `extra_parts` / `mismatched_parts`
- `ignored_missing_parts` / `ignored_extra_parts` / `ignored_mismatched_parts`

### 5.4 Word（DOCX）

1) DOCX -> canonical JSON

```cpp
std::string json = OfficeHelper::OfficeHelperWrapper::AnalyzeWordToCanonicalJson(docxPathUtf8);
```

2) 输出到 JSON 文件

```cpp
bool ok = OfficeHelper::OfficeHelperWrapper::AnalyzeWordToFile(docxPathUtf8, outJsonPathUtf8);
```

3) JSON -> DOCX

```cpp
bool ok = OfficeHelper::OfficeHelperWrapper::WriteWordFromJson(jsonText, outDocxPathUtf8);
```

### 5.5 文件存在性（工具函数）

```cpp
bool exists = OfficeHelper::OfficeHelperWrapper::FileExists(pathUtf8);
```

---

## 6. 进阶：Reader/Writer 直接使用（需要更细粒度控制时）

如果第三方希望“加载一次、多次访问/保存”，可以直接使用 Reader/Writer 类（头文件均在 `include/api/`）：

- `PowerPointReader`：`Load()` 后可 `ToJson()` / `GetPageElements()` / `GetPresentationInfo()`
- `PowerPointWriter`：`OpenFromTemplate()` -> `ClearAllContentSlides()`(可选) -> `WriteFromJson()` -> `SaveAs()`
- `ExcelReader` / `ExcelWriter`
- `WordReader` / `WordWriter`
- `WordTemplateFiller`：模板填充演示（返回 `WordTemplateFillReport`，含 verify 结果）

---

## 7. 最小可运行示例（第三方 main.cpp）

```cpp
#include "api/office_helper_wrapper.hpp"
#include <nlohmann/json.hpp>
#include <iostream>

int main() {
    const std::string pptx = u8"D:\\data\\demo.pptx";

    const std::string jsonText =
        OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(pptx);

    const auto j = nlohmann::json::parse(jsonText, nullptr, false);
    if (j.is_discarded()) {
        std::cerr << "JSON parse failed\n";
        return 2;
    }
    if (j.contains("error")) {
        std::cerr << "OfficeHelper error: " << j.value("error", "") << "\n";
        return 1;
    }

    std::cout << "OK, top-level keys: ";
    for (auto it = j.begin(); it != j.end(); ++it) {
        std::cout << it.key() << " ";
    }
    std::cout << "\n";
    return 0;
}
```

---

## 8. 兼容性与约束（务必阅读）

- 本库当前对外 API 是 **C++ 头文件 + 静态库** 形式；若第三方语言不是 C++（例如 C# / Java / Python），建议优先走“命令行调用”，或由我方另行提供 DLL/C API 包装层。
- JSON schema（canonical/legacy/ExcelJsonV0）的字段会随能力演进；第三方如果要做强依赖解析，建议：
  - 将 schema 版本号/formatVersion 纳入协商
  - 以“容错解析”为主，避免对非关键字段做强校验
