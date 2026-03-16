#include "api/office_helper_wrapper.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <algorithm>
#include <cassert>
#include <cstdlib>
#include <filesystem>
#include <functional>
#include <iostream>
#include <nlohmann/json.hpp>
#include <string>
#include <unordered_map>
#include <vector>

#if defined(_WIN32)
#include <windows.h>
#endif

#if defined(_MSC_VER) && defined(_DEBUG)
#include <crtdbg.h>
#endif

using namespace OfficeHelper;

namespace {

// Debug builds on Windows can pop modal assert dialogs (hanging headless runs).
// Route CRT assert reports to stderr and avoid OS error dialogs so CI/automation
// can observe a non-zero exit code instead of timing out.
static void ConfigureHeadlessAssertBehavior() {
#ifdef _WIN32
    ::SetErrorMode(SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX | SEM_NOOPENFILEERRORBOX);
#endif
#if defined(_MSC_VER) && defined(_DEBUG)
    _CrtSetReportMode(_CRT_ASSERT, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ASSERT, _CRTDBG_FILE_STDERR);
    _CrtSetReportMode(_CRT_ERROR, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ERROR, _CRTDBG_FILE_STDERR);
    _CrtSetReportMode(_CRT_WARN, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_WARN, _CRTDBG_FILE_STDERR);
#endif
}

static std::filesystem::path& ExeDirRef() {
    static std::filesystem::path dir;
    return dir;
}

static void SetExeDirFromArg0(const char* arg0) {
    if (arg0 == nullptr || *arg0 == '\0') {
        return;
    }
    try {
        ExeDirRef() = std::filesystem::absolute(std::filesystem::path(arg0)).parent_path();
    } catch (...) {
        // Best effort only; leave empty.
    }
}

static std::filesystem::path FindProjectRootFrom(std::filesystem::path current) {
    for (int i = 0; i < 16; ++i) {
        std::error_code ec;
        const bool hasExcel = std::filesystem::exists(current / "test_excel", ec);
        const bool hasWord = std::filesystem::exists(current / "test_word", ec);
        if (!ec && hasExcel && hasWord) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return std::filesystem::path();
}

} // namespace

static bool ContainsText(const std::string& text, const std::string& token) {
    return text.find(token) != std::string::npos;
}

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_OfficeDocumentApiTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static std::filesystem::path FindProjectRoot() {
    // Prefer the process current directory, but fall back to the executable directory
    // in case the launcher sets an unexpected cwd.
    try {
        const auto root = FindProjectRootFrom(std::filesystem::current_path());
        if (!root.empty()) {
            return root;
        }
    } catch (...) {
        // continue
    }

    const auto exeDir = ExeDirRef();
    if (!exeDir.empty()) {
        return FindProjectRootFrom(exeDir);
    }

    return {};
}

static std::vector<std::filesystem::path> CollectAssets(
    const std::filesystem::path& dir,
    const std::string& extension
) {
    std::vector<std::filesystem::path> files;
    if (!std::filesystem::exists(dir)) {
        return files;
    }

    for (const auto& entry : std::filesystem::directory_iterator(dir)) {
        if (!entry.is_regular_file()) {
            continue;
        }
        if (entry.path().extension() == extension) {
            files.push_back(entry.path());
        }
    }

    std::sort(files.begin(), files.end(), [](const std::filesystem::path& lhs, const std::filesystem::path& rhs) {
        return lhs.filename().string() < rhs.filename().string();
    });
    return files;
}

static nlohmann::json ParseJsonOrFail(const std::string& text) {
    assert(!text.empty());
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    assert(!root.is_discarded());
    if (root.contains("error")) {
        std::cerr << "API error payload: " << root.dump(2) << std::endl;
    }
    assert(!root.contains("error"));
    return root;
}

static nlohmann::json AnalyzeExcel(const std::filesystem::path& excelFile) {
    const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(excelFile.string());
    return ParseJsonOrFail(result);
}

static nlohmann::json AnalyzeExcelWithOptions(
    const std::filesystem::path& excelFile,
    const ExcelReadOptions& options
) {
    const std::string result =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(excelFile.string(), options);
    return ParseJsonOrFail(result);
}

static nlohmann::json AnalyzeWord(const std::filesystem::path& wordFile) {
    static std::unordered_map<std::string, nlohmann::json> cache;

    const std::string key = wordFile.string();
    const auto it = cache.find(key);
    if (it != cache.end()) {
        return it->second;
    }

    const std::string result = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(key);
    nlohmann::json parsed = ParseJsonOrFail(result);
    cache.emplace(key, parsed);
    return parsed;
}

static bool JsonArrayContainsPrefix(const nlohmann::json& arr, const std::string& prefix) {
    if (!arr.is_array()) {
        return false;
    }
    for (const auto& item : arr) {
        if (!item.is_string()) {
            continue;
        }
        const std::string value = item.get<std::string>();
        if (value.rfind(prefix, 0) == 0) {
            return true;
        }
    }
    return false;
}

static const std::vector<std::filesystem::path>& GetExcelAssetsForApiTests() {
    static std::vector<std::filesystem::path> cached;
    if (!cached.empty()) {
        return cached;
    }

    const std::filesystem::path root = FindProjectRoot();
    assert(!root.empty());
    auto sourceFiles = CollectAssets(root / "test_excel", ".xlsx");
    assert(!sourceFiles.empty());

    // Keep this unit test fast and deterministic: pick the smallest assets only.
    std::sort(sourceFiles.begin(), sourceFiles.end(), [](const std::filesystem::path& lhs, const std::filesystem::path& rhs) {
        std::error_code ec1;
        std::error_code ec2;
        const auto s1 = std::filesystem::file_size(lhs, ec1);
        const auto s2 = std::filesystem::file_size(rhs, ec2);
        if (ec1 || ec2) {
            return lhs.filename().string() < rhs.filename().string();
        }
        if (s1 != s2) {
            return s1 < s2;
        }
        return lhs.filename().string() < rhs.filename().string();
    });

    const std::filesystem::path outputDir = GetTempTestDir() / "excel_assets_ascii";
    if (std::filesystem::exists(outputDir)) {
        std::filesystem::remove_all(outputDir);
    }
    std::filesystem::create_directories(outputDir);

    int index = 1;
    for (const auto& source : sourceFiles) {
        if (cached.size() >= 3) {
            break;
        }
        const std::filesystem::path target =
            outputDir / ("excel_asset_" + std::to_string(index++) + ".xlsx");
        std::filesystem::copy_file(source, target, std::filesystem::copy_options::overwrite_existing);
        cached.push_back(target);
    }
    return cached;
}

static std::filesystem::path GetFirstExcelAsset() {
    const auto& files = GetExcelAssetsForApiTests();
    assert(!files.empty());
    return files.front();
}

static const std::vector<std::filesystem::path>& GetWordAssetsForApiTests() {
    static std::vector<std::filesystem::path> cached;
    if (!cached.empty()) {
        return cached;
    }

    const std::filesystem::path root = FindProjectRoot();
    assert(!root.empty());
    const auto sourceFiles = CollectAssets(root / "test_word", ".docx");
    assert(!sourceFiles.empty());

    const std::filesystem::path outputDir = GetTempTestDir() / "word_assets_ascii";
    if (std::filesystem::exists(outputDir)) {
        std::filesystem::remove_all(outputDir);
    }
    std::filesystem::create_directories(outputDir);

    int index = 1;
    for (const auto& source : sourceFiles) {
        const std::filesystem::path target =
            outputDir / ("word_asset_" + std::to_string(index++) + ".docx");
        std::filesystem::copy_file(source, target, std::filesystem::copy_options::overwrite_existing);
        cached.push_back(target);
    }
    return cached;
}

static std::filesystem::path GetFirstWordAsset() {
    const auto& files = GetWordAssetsForApiTests();
    assert(!files.empty());
    return files.front();
}

static bool CreateMinimalXlsx(const std::filesystem::path& outputPath) {
    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr">
        <is><t>old-value</t></is>
      </c>
    </row>
  </sheetData>
</worksheet>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateSemanticL1Xlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>)";

    const char* sharedStringsXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><t>Hello</t></si>
</sst>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s" s="1"><v>0</v></c>
      <c r="B1" t="n" s="2"><v>42</v></c>
      <c r="C1" s="0"><f>SUM(1,2)</f><v>3</v></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A2:B2"/>
  </mergeCells>
</worksheet>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="3"><xf/><xf/><xf/></cellXfs>
</styleSheet>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/sharedStrings.xml", sharedStringsXml) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateSemanticL3TableXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>1</v></c>
      <c r="B1" t="n"><v>2</v></c>
    </row>
  </sheetData>
  <tableParts count="1">
    <tablePart r:id="rId1"/>
  </tableParts>
</worksheet>)";

    const char* sheet1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>)";

    const char* table1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
       id="1" name="Table1" displayName="Table1" ref="A1:B2" totalsRowCount="0">
  <autoFilter ref="A1:B2"/>
  <tableColumns count="2">
    <tableColumn id="1" name="Col1"/>
    <tableColumn id="2" name="Col2"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>
</table>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/tables/table1.xml", table1Xml) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateSemanticL4DrawingXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>1</v></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>)";

    const char* sheet1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>)";

    const char* drawing1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from>
      <xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="0" name="Picture 1"/>
        <xdr:cNvPicPr/>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId1"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>)";

    const char* drawing1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    const std::vector<uint8_t> imagePng = {0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A};

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/drawings/drawing1.xml", drawing1Xml) &&
        writer.WriteFile("xl/drawings/_rels/drawing1.xml.rels", drawing1Rels) &&
        writer.WriteBinaryFile("xl/media/image1.png", imagePng) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateSemanticL5ChartExternalLinkXlsxInternal(
    const std::filesystem::path& outputPath,
    bool omitChartPart,
    bool omitExternalLinkPart
) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>1</v></c>
      <c r="B1" t="n"><v>2</v></c>
      <c r="A2" t="n"><v>3</v></c>
      <c r="B2" t="n"><v>4</v></c>
      <c r="A3" t="n"><v>5</v></c>
      <c r="B3" t="n"><v>6</v></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>)";

    const char* sheet1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>)";

    const char* drawing1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from>
      <xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:graphicFrame>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>)";

    const char* drawing1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>)";

    const char* chart1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart>
    <c:plotArea>
      <c:barChart>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx>
            <c:strRef><c:f>Sheet1!$A$1</c:f></c:strRef>
          </c:tx>
          <c:cat>
            <c:strRef><c:f>Sheet1!$A$1:$A$3</c:f></c:strRef>
          </c:cat>
          <c:val>
            <c:numRef><c:f>Sheet1!$B$1:$B$3</c:f></c:numRef>
          </c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>)";

    const char* externalLinkXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"/>
</externalLink>)";

    const char* externalLinkRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/external.xlsx" TargetMode="External"/>
</Relationships>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    // Intentionally allow emitting an inconsistent package for downgrade-path testing (EX-TC-025).
    bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/drawings/drawing1.xml", drawing1Xml) &&
        writer.WriteFile("xl/drawings/_rels/drawing1.xml.rels", drawing1Rels);

    if (!omitChartPart) {
        ok = ok && writer.WriteFile("xl/charts/chart1.xml", chart1Xml);
    }

    if (!omitExternalLinkPart) {
        ok = ok && writer.WriteFile("xl/externalLinks/externalLink1.xml", externalLinkXml);
    }

    ok = ok &&
         writer.WriteFile("xl/externalLinks/_rels/externalLink1.xml.rels", externalLinkRels) &&
         writer.WriteFile("xl/styles.xml", stylesXml) &&
         writer.Close();

    return ok;
}

static bool CreateSemanticL5ChartExternalLinkXlsx(const std::filesystem::path& outputPath) {
    return CreateSemanticL5ChartExternalLinkXlsxInternal(
        outputPath,
        /*omitChartPart*/ false,
        /*omitExternalLinkPart*/ false
    );
}

static bool CreateSemanticL5BrokenExternalLinkXlsx(const std::filesystem::path& outputPath) {
    return CreateSemanticL5ChartExternalLinkXlsxInternal(
        outputPath,
        /*omitChartPart*/ false,
        /*omitExternalLinkPart*/ true
    );
}

static bool CreateSemanticL2RulesXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>1</v></c>
      <c r="B2" t="n"><v>11</v></c>
      <c r="C3" t="inlineStr"><is><t>link</t></is></c>
    </row>
  </sheetData>
  <dataValidations count="1">
    <dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="A1:A10">
      <formula1>"A,B,C"</formula1>
    </dataValidation>
  </dataValidations>
  <conditionalFormatting sqref="B2:B20">
    <cfRule type="cellIs" operator="greaterThan" dxfId="3" priority="1">
      <formula>10</formula>
    </cfRule>
  </conditionalFormatting>
  <hyperlinks>
    <hyperlink ref="C3" r:id="rId1" tooltip="tip"/>
  </hyperlinks>
</worksheet>)";

    const char* sheet1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
</Relationships>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateMinimalDocx(const std::filesystem::path& outputPath) {
    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>)";

    const char* documentXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Old Paragraph 1</w:t></w:r></w:p>
    <w:p><w:r><w:t>Old Paragraph 2</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>)";

    const char* documentRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("word/document.xml", documentXml) &&
        writer.WriteFile("word/_rels/document.xml.rels", documentRels) &&
        writer.Close();

    return ok;
}

static bool CreateComplexXlsx(const std::filesystem::path& outputPath, bool withBrokenRelationship) {
    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)";

    const char* workbookXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)";

    const char* workbookRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>)";

    const char* sheet1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>complex-old</t></is></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>)";

    const char* sheet1Rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>)";

    const char* drawing1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:graphicFrame>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>)";

    const char* drawing1RelsValid = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>)";

    const char* drawing1RelsBroken = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart_missing.xml"/>
</Relationships>)";

    const char* chart1Xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart/>
</c:chartSpace>)";

    const char* externalLinkXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook/>
</externalLink>)";

    const char* stylesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/drawings/drawing1.xml", drawing1Xml) &&
        writer.WriteFile(
            "xl/drawings/_rels/drawing1.xml.rels",
            withBrokenRelationship ? drawing1RelsBroken : drawing1RelsValid
        ) &&
        writer.WriteFile("xl/charts/chart1.xml", chart1Xml) &&
        writer.WriteFile("xl/externalLinks/externalLink1.xml", externalLinkXml) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

static bool CreateComplexDocx(const std::filesystem::path& outputPath, bool withBrokenRelationship) {
    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>)";

    const char* documentXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Complex Paragraph 1</w:t></w:r></w:p>
    <w:p><w:r><w:t>Complex Paragraph 2</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference r:id="rId2"/>
      <w:footerReference r:id="rId3"/>
    </w:sectPr>
  </w:body>
</w:document>)";

    const char* documentRelsValid = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>)";

    const char* documentRelsBroken = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header_missing.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>)";

    const char* headerXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Header Content</w:t></w:r></w:p>
</w:hdr>)";

    const char* footerXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Footer Content</w:t></w:r></w:p>
</w:ftr>)";

    const char* footnotesXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Footnote</w:t></w:r></w:p></w:footnote>
</w:footnotes>)";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("word/document.xml", documentXml) &&
        writer.WriteFile(
            "word/_rels/document.xml.rels",
            withBrokenRelationship ? documentRelsBroken : documentRelsValid
        ) &&
        writer.WriteFile("word/header1.xml", headerXml) &&
        writer.WriteFile("word/footer1.xml", footerXml) &&
        writer.WriteFile("word/footnotes.xml", footnotesXml) &&
        writer.Close();

    return ok;
}

static void TestAnalyzeExcelNegative() {
    std::cout << "Testing AnalyzeExcelToCanonicalJson negative path..." << std::endl;
    const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson("");
    assert(ContainsText(result, "error"));
}

static void TestAnalyzeWordNegative() {
    std::cout << "Testing AnalyzeWordToCanonicalJson negative path..." << std::endl;
    const std::string result = OfficeHelperWrapper::AnalyzeWordToCanonicalJson("");
    assert(ContainsText(result, "error"));
}

static void TestWriteExcelNegative() {
    std::cout << "Testing WriteExcelFromJson negative path..." << std::endl;
    assert(!OfficeHelperWrapper::WriteExcelFromJson("", ""));
}

static void TestWriteWordNegative() {
    std::cout << "Testing WriteWordFromJson negative path..." << std::endl;
    assert(!OfficeHelperWrapper::WriteWordFromJson("", ""));
}

static void TestExcelTc001BasicRead() {
    std::cout << "[EX-TC-001] Testing Excel basic read..." << std::endl;
    const nlohmann::json root = AnalyzeExcel(GetFirstExcelAsset());
    assert(root.value("format_version", "") == "excel_canonical_v1");
}

static void TestExcelTc002MultiSheetStructure() {
    std::cout << "[EX-TC-002] Testing Excel sheet structure..." << std::endl;
    const nlohmann::json root = AnalyzeExcel(GetFirstExcelAsset());
    assert(root.contains("workbook") && root["workbook"].is_object());
    assert(root.contains("sheets") && root["sheets"].is_array());
    const int sheetCount = root["workbook"].value("sheet_count", 0);
    assert(sheetCount > 0);
    assert(static_cast<int>(root["sheets"].size()) == sheetCount);
}

static void TestExcelTc003FormulaDetection() {
    std::cout << "[EX-TC-003] Testing Excel formula detection..." << std::endl;
    const auto& excelFiles = GetExcelAssetsForApiTests();
    assert(!excelFiles.empty());

    bool found = false;
    for (const auto& file : excelFiles) {
        const nlohmann::json root = AnalyzeExcel(file);
        if (!root.contains("workbook")) {
            continue;
        }
        const bool hasFormula = root["workbook"]["feature_flags"].value("has_formulas", false);
        if (hasFormula) {
            found = true;
            break;
        }
    }
    assert(found);
}

static void TestExcelTc004ValidationAndConditionalFormatting() {
    std::cout << "[EX-TC-004] Testing Excel data validations/conditional formatting..." << std::endl;
    const auto& excelFiles = GetExcelAssetsForApiTests();
    assert(!excelFiles.empty());

    bool found = false;
    for (const auto& file : excelFiles) {
        const nlohmann::json root = AnalyzeExcel(file);
        if (!root.contains("workbook")) {
            continue;
        }
        const auto& flags = root["workbook"]["feature_flags"];
        const bool hasValidations = flags.value("has_data_validations", false);
        const bool hasConditionalFormatting = flags.value("has_conditional_formatting", false);
        if (hasValidations && hasConditionalFormatting) {
            found = true;
            break;
        }
    }
    assert(found);
}

static void TestExcelTc005ChartsAndDrawings() {
    std::cout << "[EX-TC-005] Testing Excel charts/drawings detection..." << std::endl;
    const auto& excelFiles = GetExcelAssetsForApiTests();
    assert(!excelFiles.empty());

    bool found = false;
    for (const auto& file : excelFiles) {
        const nlohmann::json root = AnalyzeExcel(file);
        if (!root.contains("workbook")) {
            continue;
        }
        const auto& flags = root["workbook"]["feature_flags"];
        const bool hasCharts = flags.value("has_charts", false);
        const bool hasDrawings = flags.value("has_drawings", false);
        if (hasCharts && hasDrawings) {
            found = true;
            break;
        }
    }
    assert(found);
}

static void TestExcelTc006ExternalLinkDetection() {
    std::cout << "[EX-TC-006] Testing Excel external link detection..." << std::endl;
    const auto& excelFiles = GetExcelAssetsForApiTests();
    assert(!excelFiles.empty());

    bool found = false;
    for (const auto& file : excelFiles) {
        const nlohmann::json root = AnalyzeExcel(file);
        if (!root.contains("workbook") || !root.contains("raw_parts")) {
            continue;
        }
        const bool hasExternalLinks = root["workbook"]["feature_flags"].value("has_external_links", false);
        const bool passthroughHasExternalLinks =
            JsonArrayContainsPrefix(root["raw_parts"]["passthrough"], "xl/externalLinks/");
        if (hasExternalLinks && passthroughHasExternalLinks) {
            found = true;
            break;
        }
    }
    assert(found);
}

static void TestExcelTc007NoOpWrite() {
    std::cout << "[EX-TC-007] Testing Excel no-op write..." << std::endl;
    const std::filesystem::path sourceFile = GetFirstExcelAsset();
    const std::filesystem::path outputFile = GetTempTestDir() / "excel_noop_out.xlsx";

    nlohmann::json root;
    root["source_file"] = sourceFile.string();

    assert(OfficeHelperWrapper::WriteExcelFromJson(root.dump(), outputFile.string()));
    assert(std::filesystem::exists(outputFile));
    assert(std::filesystem::file_size(outputFile) > 0);
}

static void TestExcelTc013DefaultProfileBehavior() {
    std::cout << "[EX-TC-013] Testing Excel default profile behavior..." << std::endl;
    const nlohmann::json root = AnalyzeExcel(GetFirstExcelAsset());
    assert(root.contains("workbook"));
    assert(!root["workbook"].contains("semantic_profile"));
    if (root.contains("sheets") && root["sheets"].is_array() && !root["sheets"].empty()) {
        assert(!root["sheets"][0].contains("cells"));
        assert(!root["sheets"][0].contains("merge_cells"));
    }
}

static void TestExcelTc014SemanticL1CellsWithRange() {
    std::cout << "[EX-TC-014/015/016/017] Testing Excel semantic L1 read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l1_src.xlsx";
    assert(CreateSemanticL1Xlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:C2"};
    options.resolve_shared_strings = true;

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l1");
    assert(root.contains("sheets") && root["sheets"].is_array());
    assert(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    assert(sheet.value("sheet_name", "") == "Sheet1");
    assert(sheet.contains("cells") && sheet["cells"].is_object());

    const auto& cells = sheet["cells"];
    assert(cells.contains("A1"));
    assert(cells["A1"].value("t", "") == "s");
    assert(cells["A1"].value("v", "") == "0");
    assert(cells["A1"].value("value", "") == "Hello");
    assert(cells["A1"].value("s", -1) == 1);

    assert(cells.contains("C1"));
    assert(cells["C1"].value("f", "") == "SUM(1,2)");
    assert(cells["C1"].value("v", "") == "3");

    assert(sheet.contains("merge_cells") && sheet["merge_cells"].is_array());
    bool foundMerge = false;
    for (const auto& item : sheet["merge_cells"]) {
        if (item.is_string() && item.get<std::string>() == "A2:B2") {
            foundMerge = true;
            break;
        }
    }
    assert(foundMerge);
}

static void TestExcelTc026MaxCellsPerSheetTruncation() {
    std::cout << "[EX-TC-026] Testing Excel semantic L1 max_cells_per_sheet truncation..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l1_truncate_src.xlsx";
    assert(CreateSemanticL1Xlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:C2"};
    options.resolve_shared_strings = true;
    options.max_cells_per_sheet = 2;

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l1");
    assert(root.contains("sheets") && root["sheets"].is_array());
    assert(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    assert(sheet.contains("cells") && sheet["cells"].is_object());
    const auto& cells = sheet["cells"];
    assert(static_cast<int>(cells.size()) == 2);
    assert(cells.contains("A1"));
    assert(cells.contains("B1"));
    assert(!cells.contains("C1"));
}

static void TestExcelTc018_019_020SemanticL2Rules() {
    std::cout << "[EX-TC-018/019/020] Testing Excel semantic L2 rules read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l2_rules_src.xlsx";
    assert(CreateSemanticL2RulesXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:C30"};

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l2");
    assert(root.contains("sheets") && root["sheets"].is_array());
    assert(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    assert(sheet.value("sheet_name", "") == "Sheet1");

    // EX-TC-018: data validations
    assert(sheet.contains("data_validations") && sheet["data_validations"].is_array());
    assert(!sheet["data_validations"].empty());
    {
        const auto& dv = sheet["data_validations"][0];
        assert(dv.value("sqref", "") == "A1:A10");
        assert(dv.value("type", "") == "list");
        assert(dv.value("allow_blank", false));
        assert(dv.value("formula1", "") == "\"A,B,C\"");
    }

    // EX-TC-019: conditional formatting
    assert(sheet.contains("conditional_formats") && sheet["conditional_formats"].is_array());
    assert(!sheet["conditional_formats"].empty());
    {
        const auto& cf = sheet["conditional_formats"][0];
        assert(cf.value("sqref", "") == "B2:B20");
        assert(cf.contains("rules") && cf["rules"].is_array());
        assert(!cf["rules"].empty());
        const auto& rule = cf["rules"][0];
        assert(rule.value("type", "") == "cellIs");
        assert(rule.value("operator", "") == "greaterThan");
        assert(rule.value("dxf_id", -1) == 3);
        assert(rule.value("priority", 0) == 1);
        assert(rule.contains("formula") && rule["formula"].is_array());
        assert(rule["formula"][0].get<std::string>() == "10");
    }

    // EX-TC-020: hyperlink target resolution
    assert(sheet.contains("hyperlinks") && sheet["hyperlinks"].is_array());
    assert(!sheet["hyperlinks"].empty());
    {
        const auto& hl = sheet["hyperlinks"][0];
        assert(hl.value("ref", "") == "C3");
        assert(hl.value("target", "") == "https://example.com");
        assert(hl.value("target_mode", "") == "External");
    }
}

static void TestExcelTc021SemanticL3Tables() {
    std::cout << "[EX-TC-021] Testing Excel semantic L3 table read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l3_table_src.xlsx";
    assert(CreateSemanticL3TableXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l3";
    options.include_ranges = {"Sheet1!A1:A1"};

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l3");
    assert(root.contains("sheets") && root["sheets"].is_array());
    assert(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    assert(sheet.value("sheet_name", "") == "Sheet1");
    assert(sheet.contains("tables") && sheet["tables"].is_array());
    assert(!sheet["tables"].empty());

    const auto& tbl = sheet["tables"][0];
    assert(tbl.value("ref", "") == "A1:B2");
    assert(tbl.value("name", "") == "Table1");
    assert(tbl.value("display_name", "") == "Table1");
    assert(tbl.contains("columns") && tbl["columns"].is_array());
    assert(tbl["columns"].size() == 2);
    assert(tbl["columns"][0].value("name", "") == "Col1");
    assert(tbl.contains("style_info") && tbl["style_info"].is_object());
    assert(tbl["style_info"].value("name", "") == "TableStyleMedium2");
    assert(tbl["style_info"].value("show_row_stripes", false));
}

static void TestExcelTc022SemanticL4Drawings() {
    std::cout << "[EX-TC-022] Testing Excel semantic L4 drawings/media read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l4_drawing_src.xlsx";
    assert(CreateSemanticL4DrawingXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l4";
    options.include_ranges = {"Sheet1!A1:A1"};

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l4");
    assert(root.contains("sheets") && root["sheets"].is_array());
    assert(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    assert(sheet.value("sheet_name", "") == "Sheet1");
    assert(sheet.contains("drawings") && sheet["drawings"].is_array());
    assert(!sheet["drawings"].empty());

    bool found = false;
    for (const auto& item : sheet["drawings"]) {
        if (!item.is_object()) {
            continue;
        }
        if (item.value("type", "") != "image") {
            continue;
        }
        if (item.value("resource", "") != "xl/media/image1.png") {
            continue;
        }
        assert(item.value("xml_path", "") == "xl/drawings/drawing1.xml");
        assert(item.contains("anchor") && item["anchor"].is_object());
        const auto& anchor = item["anchor"];
        assert(anchor.contains("from") && anchor["from"].is_object());
        assert(anchor["from"].value("row", 0) == 1);
        assert(anchor["from"].value("col", 0) == 1);
        found = true;
        break;
    }
    assert(found);
}

static void TestExcelTc023SemanticL5Charts() {
    std::cout << "[EX-TC-023] Testing Excel semantic L5 chart read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l5_chart_src.xlsx";
    assert(CreateSemanticL5ChartExternalLinkXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l5";
    options.include_ranges = {"Sheet1!A1:A1"};

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l5");

    assert(root["workbook"].contains("charts") && root["workbook"]["charts"].is_array());
    assert(!root["workbook"]["charts"].empty());

    const auto& chart = root["workbook"]["charts"][0];
    assert(chart.value("xml_path", "") == "xl/charts/chart1.xml");
    assert(chart.value("series_count", 0) >= 1);
    assert(chart.contains("range_refs") && chart["range_refs"].is_array());

    bool foundRef = false;
    for (const auto& ref : chart["range_refs"]) {
        if (ref.is_string() && ref.get<std::string>() == "Sheet1!$B$1:$B$3") {
            foundRef = true;
            break;
        }
    }
    assert(foundRef);

    // Optional: verify sheet-level drawings recognize chart type in L5.
    assert(root.contains("sheets") && root["sheets"].is_array() && !root["sheets"].empty());
    const auto& sheet = root["sheets"][0];
    assert(sheet.contains("drawings") && sheet["drawings"].is_array());
    bool foundChart = false;
    for (const auto& item : sheet["drawings"]) {
        if (!item.is_object()) {
            continue;
        }
        if (item.value("type", "") == "chart" && item.value("resource", "") == "xl/charts/chart1.xml") {
            foundChart = true;
            break;
        }
    }
    assert(foundChart);
}

static void TestExcelTc024SemanticL5ExternalLinks() {
    std::cout << "[EX-TC-024] Testing Excel semantic L5 external link read..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l5_external_link_src.xlsx";
    assert(CreateSemanticL5ChartExternalLinkXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l5";

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l5");
    assert(root["workbook"].contains("external_links") && root["workbook"]["external_links"].is_array());
    assert(!root["workbook"]["external_links"].empty());

    const auto& link = root["workbook"]["external_links"][0];
    assert(link.value("xml_path", "") == "xl/externalLinks/externalLink1.xml");
    assert(link.value("target", "") == "file:///C:/external.xlsx");
    assert(link.value("target_mode", "") == "External");
}

static void TestExcelTc025SemanticDegradeStrategy() {
    std::cout << "[EX-TC-025] Testing Excel semantic downgrade path (missing semantic part)..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "semantic_l5_broken_external_link_src.xlsx";
    assert(CreateSemanticL5BrokenExternalLinkXlsx(sourceFile));

    ExcelReadOptions options;
    options.profile = "semantic_l5";

    const nlohmann::json root = AnalyzeExcelWithOptions(sourceFile, options);
    assert(root.contains("workbook"));
    assert(root["workbook"].value("semantic_profile", "") == "semantic_l5");

    assert(root.contains("raw_parts") && root["raw_parts"].is_object());
    assert(root["raw_parts"].contains("passthrough"));
    assert(JsonArrayContainsPrefix(root["raw_parts"]["passthrough"], "xl/externalLinks/"));

    assert(root.contains("errors") && root["errors"].is_array());
    bool found = false;
    for (const auto& e : root["errors"]) {
        if (!e.is_object()) {
            continue;
        }
        if (e.value("code", "") == "external_link_missing" &&
            e.value("part", "") == "xl/externalLinks/externalLink1.xml") {
            found = true;
            break;
        }
    }
    assert(found);

    assert(root["workbook"].contains("external_links") && root["workbook"]["external_links"].is_array());
    assert(!root["workbook"]["external_links"].empty());
    assert(root["workbook"]["external_links"][0].value("xml_path", "") == "xl/externalLinks/externalLink1.xml");
}

static void TestWordTc001BasicRead() {
    std::cout << "[WD-TC-001] Testing Word basic read..." << std::endl;
    const nlohmann::json root = AnalyzeWord(GetFirstWordAsset());
    assert(root.value("format_version", "") == "docx_roundtrip_v1");
}

static void TestWordTc002StructureSummary() {
    std::cout << "[WD-TC-002] Testing Word structure summary..." << std::endl;
    const nlohmann::json root = AnalyzeWord(GetFirstWordAsset());
    assert(root.contains("document") && root["document"].is_object());
    assert(root["document"].contains("blocks_summary"));
    const auto& summary = root["document"]["blocks_summary"];
    assert(summary.value("paragraph_count", 0) > 0);
    assert(summary.value("table_count", 0) > 0);
}

static void TestWordTc003HyperlinkDetection() {
    std::cout << "[WD-TC-003] Testing Word hyperlink detection..." << std::endl;
    const nlohmann::json root = AnalyzeWord(GetFirstWordAsset());
    assert(root.contains("document"));
    const auto& summary = root["document"]["blocks_summary"];
    assert(summary.value("hyperlink_count", 0) > 0);
}

static void TestWordTc004ComplexFeatureFlags() {
    std::cout << "[WD-TC-004] Testing Word media/header/footer/footnote detection..." << std::endl;
    const nlohmann::json root = AnalyzeWord(GetFirstWordAsset());
    assert(root.contains("document"));
    const auto& flags = root["document"]["feature_flags"];
    assert(flags.value("has_images", false));
    assert(flags.value("has_headers", false));
    assert(flags.value("has_footers", false));
    assert(flags.value("has_footnotes", false));
}

static void TestWordTc005NoOpWrite() {
    std::cout << "[WD-TC-005] Testing Word no-op write..." << std::endl;
    const std::filesystem::path sourceFile = GetFirstWordAsset();
    const std::filesystem::path outputFile = GetTempTestDir() / "word_noop_out.docx";

    nlohmann::json root;
    root["source_file"] = sourceFile.string();

    assert(OfficeHelperWrapper::WriteWordFromJson(root.dump(), outputFile.string()));
    assert(std::filesystem::exists(outputFile));
    assert(std::filesystem::file_size(outputFile) > 0);
}

static void TestWriteExcelOperations() {
    std::cout << "[EX-TC-008/009/010] Testing Excel operations path..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "minimal_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "minimal_out.xlsx";

    assert(CreateMinimalXlsx(sourceFile));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_cell_value"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"value", "new-value"}
        },
        {
            {"type", "set_cell_formula"},
            {"sheet_index", 1},
            {"cell", "B1"},
            {"formula", "SUM(1,2)"},
            {"cached_value", 3}
        },
        {
            {"type", "set_cell_style"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"style_id", 5}
        },
        {
            {"type", "set_merge"},
            {"sheet_index", 1},
            {"range", "A1:B1"},
            {"mode", "add"}
        }
    });

    assert(OfficeHelperWrapper::WriteExcelFromJson(root.dump(), outputFile.string()));

    ZipArchive outputArchive;
    assert(outputArchive.Open(outputFile.string()));

    const std::string sheetXml = outputArchive.ReadFile("xl/worksheets/sheet1.xml");
    assert(!sheetXml.empty());
    assert(ContainsText(sheetXml, "<t>new-value</t>"));
    assert(ContainsText(sheetXml, "<f>SUM(1,2)</f>"));
    assert(ContainsText(sheetXml, "<v>3</v>"));
    assert(ContainsText(sheetXml, "s=\"5\""));
    assert(ContainsText(sheetXml, "<mergeCell ref=\"A1:B1\""));
}

static void TestWriteWordOperations() {
    std::cout << "[WD-TC-006] Testing Word operations path..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "minimal_src.docx";
    const std::filesystem::path outputFile = tempDir / "minimal_out.docx";

    assert(CreateMinimalDocx(sourceFile));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_paragraph_text"},
            {"paragraph_index", 2},
            {"text", "Updated Paragraph 2"}
        }
    });

    assert(OfficeHelperWrapper::WriteWordFromJson(root.dump(), outputFile.string()));

    ZipArchive outputArchive;
    assert(outputArchive.Open(outputFile.string()));

    const std::string docXml = outputArchive.ReadFile("word/document.xml");
    assert(!docXml.empty());
    assert(ContainsText(docXml, "Old Paragraph 1"));
    assert(ContainsText(docXml, "Updated Paragraph 2"));
    assert(!ContainsText(docXml, "Old Paragraph 2"));
}

static void TestWriteExcelComplexPartPreserve() {
    std::cout << "[EX-TC-011] Testing Excel complex parts preserve..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "complex_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "complex_out.xlsx";

    assert(CreateComplexXlsx(sourceFile, false));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_cell_value"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"value", "complex-new"}
        }
    });

    assert(OfficeHelperWrapper::WriteExcelFromJson(root.dump(), outputFile.string()));

    ZipArchive archive;
    assert(archive.Open(outputFile.string()));
    assert(archive.FileExists("xl/drawings/drawing1.xml"));
    assert(archive.FileExists("xl/charts/chart1.xml"));
    assert(archive.FileExists("xl/externalLinks/externalLink1.xml"));

    const std::string sheetRels = archive.ReadFile("xl/worksheets/_rels/sheet1.xml.rels");
    const std::string drawingRels = archive.ReadFile("xl/drawings/_rels/drawing1.xml.rels");
    assert(ContainsText(sheetRels, "../drawings/drawing1.xml"));
    assert(ContainsText(drawingRels, "../charts/chart1.xml"));
}

static void TestWriteWordComplexPartPreserve() {
    std::cout << "[WD-TC-007] Testing Word complex parts preserve..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "complex_src.docx";
    const std::filesystem::path outputFile = tempDir / "complex_out.docx";

    assert(CreateComplexDocx(sourceFile, false));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_paragraph_text"},
            {"paragraph_index", 2},
            {"text", "Complex Paragraph 2 Updated"}
        }
    });

    assert(OfficeHelperWrapper::WriteWordFromJson(root.dump(), outputFile.string()));

    ZipArchive archive;
    assert(archive.Open(outputFile.string()));
    assert(archive.FileExists("word/header1.xml"));
    assert(archive.FileExists("word/footer1.xml"));
    assert(archive.FileExists("word/footnotes.xml"));

    const std::string relsXml = archive.ReadFile("word/_rels/document.xml.rels");
    assert(ContainsText(relsXml, "header1.xml"));
    assert(ContainsText(relsXml, "footer1.xml"));
    assert(ContainsText(relsXml, "footnotes.xml"));
}

static void TestWriteExcelRejectBrokenRelationships() {
    std::cout << "[EX-TC-012] Testing Excel broken relationship rejection..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "broken_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "broken_out.xlsx";

    assert(CreateComplexXlsx(sourceFile, true));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_cell_value"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"value", "x"}
        }
    });

    assert(!OfficeHelperWrapper::WriteExcelFromJson(root.dump(), outputFile.string()));
}

static void TestWriteWordRejectBrokenRelationships() {
    std::cout << "[WD-TC-008] Testing Word broken relationship rejection..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "broken_src.docx";
    const std::filesystem::path outputFile = tempDir / "broken_out.docx";

    assert(CreateComplexDocx(sourceFile, true));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_paragraph_text"},
            {"paragraph_index", 1},
            {"text", "x"}
        }
    });

    assert(!OfficeHelperWrapper::WriteWordFromJson(root.dump(), outputFile.string()));
}

static void TestUnicodeUtf8Paths() {
    std::cout << "[IO-TC-UNICODE] Testing UTF-8 Chinese paths (read/write)..." << std::endl;

    const std::filesystem::path root = FindProjectRoot();
    assert(!root.empty());

    const std::filesystem::path tempDir = GetTempTestDir() / std::filesystem::u8path(u8"中文路径_测试");
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    // Word: analyze from Chinese path, then write to Chinese path (no-op restore via package bytes).
    {
        const std::filesystem::path srcWord = GetFirstWordAsset();
        const std::filesystem::path inWord = tempDir / std::filesystem::u8path(u8"中文_输入.docx");
        const std::filesystem::path outWord = tempDir / std::filesystem::u8path(u8"中文_输出.docx");
        std::filesystem::copy_file(srcWord, inWord, std::filesystem::copy_options::overwrite_existing);

        const nlohmann::json analyzed =
            ParseJsonOrFail(OfficeHelperWrapper::AnalyzeWordToCanonicalJson(inWord.u8string()));

        nlohmann::json noOp;
        noOp["package"] = analyzed["package"];
        assert(OfficeHelperWrapper::WriteWordFromJson(noOp.dump(), outWord.u8string()));
        assert(std::filesystem::exists(outWord));
        assert(std::filesystem::file_size(outWord) > 0);
    }

    // Excel: analyze from Chinese path.
    {
        const std::filesystem::path srcXlsx = GetFirstExcelAsset();
        const std::filesystem::path inXlsx = tempDir / std::filesystem::u8path(u8"中文_表格.xlsx");
        std::filesystem::copy_file(srcXlsx, inXlsx, std::filesystem::copy_options::overwrite_existing);

        (void)ParseJsonOrFail(OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(inXlsx.u8string()));
    }

    // PowerPoint: analyze from Chinese path (use repo sample asset).
    {
        const std::filesystem::path srcPpt = root / "26xdemo2.pptx";
        assert(std::filesystem::exists(srcPpt));

        const std::filesystem::path inPpt = tempDir / std::filesystem::u8path(u8"中文_演示文稿.pptx");
        std::filesystem::copy_file(srcPpt, inPpt, std::filesystem::copy_options::overwrite_existing);

        (void)ParseJsonOrFail(OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(inPpt.u8string()));
    }
}

int main(int argc, char** argv) {
    (void)argc;
    ConfigureHeadlessAssertBehavior();
    if (argv != nullptr && argv[0] != nullptr) {
        SetExeDirFromArg0(argv[0]);
    }

    std::cout << "=== Office Document API Unit Tests ===" << std::endl;
    try {
        std::cout << "cwd=" << std::filesystem::current_path().string() << std::endl;
    } catch (...) {
        std::cout << "cwd=<unavailable>" << std::endl;
    }
    if (!ExeDirRef().empty()) {
        std::cout << "exe_dir=" << ExeDirRef().string() << std::endl;
    }

    try {
        const bool runSlow = std::getenv("OFFICEHELPER_RUN_SLOW_TESTS") != nullptr;
        if (runSlow) {
            TestExcelTc001BasicRead();
            TestExcelTc002MultiSheetStructure();
            TestExcelTc003FormulaDetection();
            TestExcelTc004ValidationAndConditionalFormatting();
            TestExcelTc005ChartsAndDrawings();
            TestExcelTc006ExternalLinkDetection();
            TestExcelTc007NoOpWrite();
            TestExcelTc013DefaultProfileBehavior();
            TestExcelTc014SemanticL1CellsWithRange();
            TestExcelTc026MaxCellsPerSheetTruncation();
            TestExcelTc018_019_020SemanticL2Rules();
            TestExcelTc021SemanticL3Tables();
            TestExcelTc022SemanticL4Drawings();
            TestExcelTc023SemanticL5Charts();
            TestExcelTc024SemanticL5ExternalLinks();
            TestExcelTc025SemanticDegradeStrategy();
            TestWriteExcelOperations();
            TestWriteExcelComplexPartPreserve();
            TestWriteExcelRejectBrokenRelationships();
        } else {
            std::cout << "  Skipping Excel slow tests (set OFFICEHELPER_RUN_SLOW_TESTS=1 to enable)." << std::endl;
        }

        TestWordTc001BasicRead();
        TestWordTc002StructureSummary();
        TestWordTc003HyperlinkDetection();
        TestWordTc004ComplexFeatureFlags();
        TestWordTc005NoOpWrite();
        TestWriteWordOperations();
        TestWriteWordComplexPartPreserve();
        TestWriteWordRejectBrokenRelationships();
        TestUnicodeUtf8Paths();

        // Keep original negative API guard tests.
        TestAnalyzeExcelNegative();
        TestAnalyzeWordNegative();
        TestWriteExcelNegative();
        TestWriteWordNegative();

        std::cout << "=== All Office Document API tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
