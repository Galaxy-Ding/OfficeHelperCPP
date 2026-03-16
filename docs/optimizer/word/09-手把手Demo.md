# Word 增删改 API Demo (手把手)

本文对应仓库：`D:\myProject_CPlusPlus\OfficeHelperCPlusPlus`

你现在的 Word Writer 是“基于模板/原始 docx 包回写”的策略：先把 docx 解析成 canonical JSON（里面带 `package.docx_bytes_base64`），再在 JSON 里加 `operations`，最后用 Writer 回写生成新的 docx。

下面给你两种最顺手的跑法：

1. 直接跑本仓库新增的 `OfficeHelperWordDemo.exe`（最省事，自动生成 patch）
2. 走“extract-word -> 改 JSON -> create-word”的通用流程（最贴近 API 使用）

---

## 0. 编译 (Visual Studio 2022 / Debug)

打开 PowerShell，执行：

```powershell
Set-Location D:\myProject_CPlusPlus\OfficeHelperCPlusPlus

# 1) 配置（你已经有 build_officehelpercpp 的话可以跳过）
cmake -S OfficeHelperCpp -B build_officehelpercpp -G "Visual Studio 17 2022" -A x64

# 2) 编译（Debug）
cmake --build build_officehelpercpp --config Debug --target OfficeHelperWordDemo
```

编译产物默认在：

- `D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\build_officehelpercpp\bin\Debug\OfficeHelperWordDemo.exe`

---

## 1. Demo 方式 A：一键跑 “增删改” (推荐)

这个 demo 会做 4 个操作（按顺序执行）：

- `set_paragraph_text`：把第 1 段设置为 `IMG: {{IMG_1}}`（让图片更容易在页面上看见）
- `replace_text`：在第 2 段把 `world` 替换成 `OfficeHelperCpp`（保留段落结构，不重建段落）
- `insert_image`：用一张“可见的 PNG（带红框和 DEMO 字样）”替换占位符 `{{IMG_1}}` 并删除占位符文本（增 + 删）
- `set_table_cell_text`：如果输入文档存在 `semantic.tables`，就把第 1 个表格的 (1,1) 单元格改成 `X_TABLE`

### 1.1 用指定输入 docx 跑

```powershell
Set-Location D:\myProject_CPlusPlus\OfficeHelperCPlusPlus

.\build_officehelpercpp\bin\Debug\OfficeHelperWordDemo.exe `
  --demo-patch `
  --in D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii.docx `
  --out D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii_demo_out.docx
```

生成的结果就是你要的 Word 文件：

- `D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii_demo_out.docx`

### 1.2 不传 --in（自动选输入）

如果你不传 `--in`，demo 会按这个优先级找输入：

1. `repo_root\tmp_ascii.docx`
2. `repo_root\test_word\` 下找到的第一个 `.docx`

```powershell
.\build_officehelpercpp\bin\Debug\OfficeHelperWordDemo.exe --demo-patch
```

---

## 2. Demo 方式 B：直接输入一段文字，输出一份 Word

这对应你的问题 3：可以的。

当前库的核心 Writer 仍然是“基于 docx 包回写”的，但 demo 里已经给你做了一个“最小 docx 包”作为 base，然后用 `set_paragraph_text` 把文字写进去，最终输出 docx。

```powershell
Set-Location D:\myProject_CPlusPlus\OfficeHelperCPlusPlus

.\build_officehelpercpp\bin\Debug\OfficeHelperWordDemo.exe `
  --text "你好，这是一段直接生成到 Word 的文本" `
  --out D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\text_only_out.docx
```

输出文件：

- `D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\text_only_out.docx`

---

## 3. 通用流程：extract-word -> 改 JSON -> create-word

如果你更想“看清楚 JSON 怎么改”，可以用现成的命令行 `OfficeHelperCppDemo.exe`：

### 3.1 从 docx 导出 canonical JSON

```powershell
Set-Location D:\myProject_CPlusPlus\OfficeHelperCPlusPlus

cmake --build build_officehelpercpp --config Debug --target OfficeHelperCppDemo

.\build_officehelpercpp\bin\Debug\OfficeHelperCppDemo.exe `
  --mode extract-word `
  --input D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii.docx `
  --output D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii.json
```

这份 JSON 里包含：

- `package.docx_bytes_base64`（保证可精确回写）
- `semantic.tables / semantic.images`（语义视图）
- `writer_support.supported_operations`（当前支持的 operations 列表）

### 3.2 在 JSON 里加 operations

用编辑器打开 `tmp_ascii.json`，在顶层加一个 `operations` 数组，例如：

```json
{
  "operations": [
    {
      "type": "replace_text",
      "paragraph_index": 1,
      "find": "AAA",
      "replace": "BBB",
      "replace_all": true
    }
  ]
}
```

注意：

- `paragraph_index / table_index / row_index / col_index` 都是 1-based
- `insert_image` 推荐用 `placeholder_text`，更稳定

### 3.3 用 JSON 生成新的 docx

```powershell
.\build_officehelpercpp\bin\Debug\OfficeHelperCppDemo.exe `
  --mode create-word `
  --input D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii.json `
  --output D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\tmp_ascii_from_json.docx
```

---

## 4. 你要“怎么改哪里”

你如果想把 demo 的操作内容改成你自己的，直接改源码即可：

- `D:\myProject_CPlusPlus\OfficeHelperCPlusPlus\OfficeHelperCpp\src\word_demo_main.cpp`

主要改这两块：

1. `ops.push_back(...)` 里各个 operation 的参数（比如 paragraph/table 索引、find/replace、图片路径/尺寸）
2. `--text` 模式下 `set_paragraph_text` 的文本内容
