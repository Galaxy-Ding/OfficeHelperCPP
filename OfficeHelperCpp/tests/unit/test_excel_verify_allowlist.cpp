#include "api/office_helper_wrapper.hpp"
#include "utils/zip_archive_writer.hpp"

#include <filesystem>
#include <iostream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <stdexcept>
#include <string>

using namespace OfficeHelper;

static void OH_Require(bool cond, const char* expr, const char* file, int line) {
    if (cond) return;
    std::ostringstream oss;
    oss << "REQUIRE failed: " << expr << " (" << file << ":" << line << ")";
    throw std::runtime_error(oss.str());
}
#define OH_REQUIRE(x) OH_Require((x), #x, __FILE__, __LINE__)

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelL1AllowlistTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static bool CreateMinimalXlsx(const std::filesystem::path& outputPath) {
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
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>old</t></is></c>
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

    return
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();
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

static void TestL1AllowlistFiltersExpectedDiffs() {
    std::cout << "[EX-L1-ALLOW-001] allowlist filters expected diffs..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "allow_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "allow_out.xlsx";

    OH_REQUIRE(CreateMinimalXlsx(sourceFile));

    // Modify sheet1.xml by writing a new value.
    nlohmann::json edit;
    edit["source_file"] = sourceFile.string();
    edit["operations"] = nlohmann::json::array({
        {
            {"type", "set_cell_value"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"value", "new"}
        }
    });
    OH_REQUIRE(OfficeHelperWrapper::WriteExcelFromJson(edit.dump(), outputFile.string()));

    const nlohmann::json strict =
        ParseJsonOrFail(OfficeHelperWrapper::VerifyExcelRoundtripL1(sourceFile.string(), outputFile.string()));
    OH_REQUIRE(!strict.value("passed", true));
    OH_REQUIRE(strict.contains("mismatched_parts") && strict["mismatched_parts"].is_array());
    OH_REQUIRE(!strict["mismatched_parts"].empty());

    nlohmann::json rules;
    rules["allowPartPrefixes"] = nlohmann::json::array({"xl/worksheets/"});
    const nlohmann::json filtered =
        ParseJsonOrFail(
            OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(
                sourceFile.string(),
                outputFile.string(),
                rules.dump()
            )
        );

    OH_REQUIRE(filtered.value("passed", false));
    OH_REQUIRE(!filtered.value("passed_strict", true));
    OH_REQUIRE(filtered.contains("ignored_mismatched_parts"));
    OH_REQUIRE(filtered["ignored_mismatched_parts"].is_array());
    OH_REQUIRE(!filtered["ignored_mismatched_parts"].empty());

    std::cout << "  pass" << std::endl;
}

int main() {
    std::cout << "=== Excel L1 Allowlist Unit Tests ===" << std::endl;
    try {
        TestL1AllowlistFiltersExpectedDiffs();
        std::cout << "=== All Excel L1 allowlist tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}

