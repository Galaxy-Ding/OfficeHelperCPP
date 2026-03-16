# 接口设计文档（C ABI DLL + C# P/Invoke）

## 1. 总体策略（推荐）

目标：新增一个“很薄”的原生 DLL（例如 `OfficeHelperCppCApi.dll`），只暴露 C 风格函数，内部调用现有 `OfficeHelper::OfficeHelperWrapper::*` 以及后续新增的 Editor/Patch API。

重点约束：

- 不把 `std::string`、C++ 异常、STL 容器跨 DLL 边界暴露
- 优先“输入路径 + 输出到文件 + 返回错误码”模式（最稳、最省心）
- 所有导出函数必须 `catch(...)`，并把错误转成 `lastError`

## 2. 字符编码策略

Windows + C# 环境下，优先导出 UTF-16（`wchar_t*`）版本，C# 侧最省心。

可选：再补 UTF-8 版本（`char*`），用于非 .NET 或跨平台调用者。

文档内以 UTF-16 版本为主，UTF-8 作为补充。

## 3. 错误码与 lastError

建议统一：

```c
typedef int32_t OH_Result;

enum {
  OH_OK = 0,
  OH_E_INVALID_ARGUMENT = 1,
  OH_E_IO = 2,
  OH_E_PARSE = 3,
  OH_E_SCHEMA = 4,
  OH_E_INTERNAL = 100
};
```

同时提供线程安全（至少线程隔离）的 lastError：

- `const wchar_t* OH_GetLastErrorW(void);`
- 方案 A：返回内部 thread_local 缓冲区指针（只读，下一次调用会覆盖）
- 方案 B：返回堆分配字符串 + `OH_Free(void*)`（跨语言更稳）

推荐方案 B（更通用），但实现稍麻烦。MVP 可先做 A。

## 4. 导出函数集合（MVP）

### 4.1 整文档读写（对齐现有 Wrapper）

```c
OH_Result OH_AnalyzeWordToJsonFileW(const wchar_t* docxPath, const wchar_t* outJsonPath);
OH_Result OH_WriteWordFromJsonFileW(const wchar_t* jsonPath, const wchar_t* outDocxPath);

OH_Result OH_AnalyzeExcelToJsonFileW(const wchar_t* xlsxPath, const wchar_t* outJsonPath);
OH_Result OH_WriteExcelFromJsonFileW(const wchar_t* jsonPath, const wchar_t* outXlsxPath);

OH_Result OH_AnalyzePowerPointToJsonFileW(const wchar_t* pptxPath, const wchar_t* outJsonPath);
OH_Result OH_WritePowerPointFromJsonFileW(
  const wchar_t* templatePptxPath,
  const wchar_t* jsonPath,
  const wchar_t* outPptxPath
);
```

说明：

- Word/Excel 写回当前 C++ API 是 `Write*FromJson(jsonString, outPath)`，C ABI 层建议走“从文件读 JSON 再传入”。
- PPT 写回需要模板路径（对齐 `WritePowerPointFromJson`）。

### 4.2 增量编辑（Patch）

```c
OH_Result OH_ApplyWordPatchJsonFileW(
  const wchar_t* inJsonPath,
  const wchar_t* patchJsonPath,
  const wchar_t* outJsonPath
);
```

类似的 Excel/PPT 也可加：

- `OH_ApplyExcelPatchJsonFileW(...)`
- `OH_ApplyPowerPointPatchJsonFileW(...)`

Patch JSON 格式建议（示例）：

```json
{
  "schemaVersion": "1.0.0",
  "commands": [
    { "op": "replaceText", "target": { "byTag": "Title" }, "text": "新标题" },
    { "op": "setCell", "target": { "sheetName": "Sheet1", "a1": "B2" }, "value": "123" }
  ]
}
```

## 5. C# P/Invoke 示例（UTF-16）

```csharp
using System;
using System.Runtime.InteropServices;

internal static class OH {
  private const string Dll = "OfficeHelperCppCApi.dll";

  [DllImport(Dll, CharSet = CharSet.Unicode, ExactSpelling = true)]
  public static extern int OH_AnalyzeWordToJsonFileW(string docxPath, string outJsonPath);

  [DllImport(Dll, CharSet = CharSet.Unicode, ExactSpelling = true)]
  public static extern IntPtr OH_GetLastErrorW();

  // 如果采用“返回堆分配字符串”的方案，则需要：
  // [DllImport(Dll, ExactSpelling = true)]
  // public static extern void OH_Free(IntPtr p);
}
```

部署建议：

- 将 `OfficeHelperCppCApi.dll` 及其依赖（如 `zlib`/`minizip`/`pugixml` 等）放到 `.exe` 同目录或可搜索路径。

## 6. 线程安全与重入

建议约束：

- `lastError` 使用 `thread_local`，保证不同线程互不覆盖
- 所有导出函数可重入（无全局可变状态），或在文档明确“不支持并发”

