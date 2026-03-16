# 接口设计文档（C++：CRUD + Patch）

## 1. 设计原则

1. 调用者只面向“结构化语义”，不接触 OpenXML/zip/xml 细节
2. API 稳定：尽量不把内部类型/容器暴露出去
3. 可测试：编辑操作可序列化与重放
4. 扩展点清晰：新增操作只新增 handler，不改动 reader/writer 的公共签名

## 2. 现有对外 API（对齐仓库）

`OfficeHelperCpp/include/api/office_helper_wrapper.hpp`：

- `AnalyzeWordToCanonicalJson(filePathUtf8)` / `AnalyzeWordToFile(...)`
- `AnalyzeExcelToCanonicalJson(filePathUtf8[, options])` / `AnalyzeExcelToFile(...)`
- `AnalyzePowerPoint*`（含 canonical/compat/legacy）
- `WriteWordFromJson(jsonData, outPath)`
- `WriteExcelFromJson(jsonData, outPath)`
- `WritePowerPointFromJson(templatePath, jsonData, outPath)`

这些接口适合“整文档读写”。CRUD 需要在其上补一层“编辑 API”。

## 3. 新增：通用编辑模型与操作

### 3.1 选择器（Selector）

```cpp
namespace OfficeHelper::Edit {

enum class NodeType {
    Paragraph,
    TextRun,
    Image,
    Table,
    TableCell,
    Slide,
    Shape,
    Cell,      // Excel cell
    Sheet
};

struct Selector {
    // 仅示意：实际可用 variant 表达
    std::string byId;            // 稳定 id（推荐）
    std::string byTag;           // 用户标注
    std::string textContains;    // 文本搜索（Word/PPT）

    // Excel 定位
    std::string sheetName;
    std::string a1;              // 例如 "B2"
};

} // namespace OfficeHelper::Edit
```

### 3.2 Patch/Command

推荐两种方式二选一（或并存）：

1) Command：强类型、C++ 友好
2) JSON Patch：跨语言友好、易序列化（建议用于 C ABI）

#### Command 形式（示意）

```cpp
namespace OfficeHelper::Edit {

struct Command {
    virtual ~Command() = default;
};

struct ReplaceText : Command {
    Selector target;
    std::string newTextUtf8;
};

struct InsertImage : Command {
    Selector anchor;             // 插入位置（段落/shape/单元格）
    std::string imagePathUtf8;   // 也可支持 base64
    int widthEmu = 0;
    int heightEmu = 0;
};

struct UpdateTableCell : Command {
    Selector cell;
    std::string newTextUtf8;
};

} // namespace OfficeHelper::Edit
```

### 3.3 编辑入口（建议）

对外提供“加载结构化数据 -> 应用编辑 -> 写回”的闭环。

```cpp
namespace OfficeHelper {

struct EditReport {
    bool ok = false;
    std::string error;
    int applied = 0;
    int skipped = 0;
};

class OfficeEditor {
public:
    // Word
    static EditReport EditWordJsonInFile(
        const std::string& inJsonPath,
        const std::string& patchJsonPath,
        const std::string& outJsonPath
    );

    // Excel
    static EditReport EditExcelJsonInFile(
        const std::string& inJsonPath,
        const std::string& patchJsonPath,
        const std::string& outJsonPath
    );

    // PPT
    static EditReport EditPowerPointJsonInFile(
        const std::string& inJsonPath,
        const std::string& patchJsonPath,
        const std::string& outJsonPath
    );
};

} // namespace OfficeHelper
```

说明：

- 先以“文件路径”为主，避免在 C++ API 上暴露大量对象生命周期，且更贴合后续 C ABI。
- 进阶版本可补 `LoadFromOffice(file)->model->apply->writeOffice(...)` 的对象化 API。

## 4. CRUD 具体接口建议（分格式）

### 4.1 Word Editor（建议 API 草案）

- `ReplaceText(selector, newText)`
- `InsertParagraph(afterSelector, paragraphJson|text)`
- `SetParagraphStyle(selector, ParagraphStyleDelta)`
- `InsertImage(anchorSelector, imagePath, size)`
- `DeleteNode(selector)`
- `UpdateTableCell(tableSelector, row, col, text/style)`

### 4.2 Excel Editor

- `SetCell(sheet, a1, value|formula)`
- `SetCellFormat(sheet, range, formatDelta)`
- `InsertRow/InsertColumn/DeleteRow/DeleteColumn`
- `AddSheet/DeleteSheet/RenameSheet`

### 4.3 PowerPoint Editor

- `AddSlide(layoutSelector)`
- `DeleteSlide(pageNumber|selector)`
- `InsertShape/InsertTextBox/InsertImage/InsertTable`
- `UpdateShapeStyle/UpdateTextStyle`

## 5. 与现有 Wrapper 的关系

建议保留 `OfficeHelperWrapper` 作为“稳定、简单”的门面：

- Analyze/Write 继续保持
- 新增 `ApplyPatch*` 或 `Edit*` 入口，内部调用 Edit Engine

例如：

```cpp
// 仅示意：名字与路径最终以实现为准
static bool ApplyWordPatchFile(
    const std::string& inJsonPath,
    const std::string& patchJsonPath,
    const std::string& outJsonPath
);
```

