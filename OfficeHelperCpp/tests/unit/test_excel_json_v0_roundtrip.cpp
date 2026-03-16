#include "api/office_helper_wrapper.hpp"
#include "api/excel_read_options.hpp"
#include "utils/zip_archive_writer.hpp"

#include <cassert>
#include <filesystem>
#include <iostream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <stdexcept>
#include <string>

using namespace OfficeHelper;

// NOTE: Do not rely on assert() in tests: Release builds define NDEBUG and will compile assertions out.
static void OH_Require(bool cond, const char* expr, const char* file, int line) {
    if (cond) return;
    std::ostringstream oss;
    oss << "REQUIRE failed: " << expr << " (" << file << ":" << line << ")";
    throw std::runtime_error(oss.str());
}
#define OH_REQUIRE(x) OH_Require((x), #x, __FILE__, __LINE__)

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelJsonV0RoundtripTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static nlohmann::json ParseJsonOrFail(const std::string& text) {
    OH_REQUIRE(!text.empty());
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    if (root.contains("error")) {
        std::cerr << "API error payload: " << root.dump(2) << std::endl;
    }
    OH_REQUIRE(!root.contains("error"));
    return root;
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

static void TestExcelJsonV0NoOpRoundtrip() {
    std::cout << "[EX-V0-001] ExcelJsonV0 export -> write -> L1 verify (no-op)..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "v0_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "v0_out.xlsx";
    OH_REQUIRE(CreateSemanticL1Xlsx(sourceFile));
    OH_REQUIRE(std::filesystem::exists(sourceFile));
    OH_REQUIRE(std::filesystem::file_size(sourceFile) > 0);

    ExcelReadOptions opt;
    opt.profile = "semantic_l1";
    opt.resolve_shared_strings = true;

    const std::string jsonText =
        OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(sourceFile.string(), opt);
    const nlohmann::json exported = ParseJsonOrFail(jsonText);

    OH_REQUIRE(exported.value("formatVersion", "") == "0.1.0");
    OH_REQUIRE(exported.contains("package"));
    OH_REQUIRE(exported["package"].contains("parts"));
    OH_REQUIRE(exported["package"]["parts"].is_array());
    OH_REQUIRE(!exported["package"]["parts"].empty());

    OH_REQUIRE(OfficeHelperWrapper::WriteExcelFromJson(jsonText, outputFile.string()));
    OH_REQUIRE(std::filesystem::exists(outputFile));
    OH_REQUIRE(std::filesystem::file_size(outputFile) > 0);

    const std::string reportText =
        OfficeHelperWrapper::VerifyExcelRoundtripL1(sourceFile.string(), outputFile.string());
    const nlohmann::json report = ParseJsonOrFail(reportText);
    OH_REQUIRE(report.value("passed", false));

    std::cout << "  pass" << std::endl;
}

int main() {
    std::cout << "=== ExcelJsonV0 Roundtrip Unit Tests ===" << std::endl;
    try {
        TestExcelJsonV0NoOpRoundtrip();
        std::cout << "=== All ExcelJsonV0 tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
