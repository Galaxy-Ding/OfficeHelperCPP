#include "api/office_helper_wrapper.hpp"
#include "api/excel_read_options.hpp"
#include "utils/zip_archive_writer.hpp"

#include <filesystem>
#include <fstream>
#include <iostream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <stdexcept>
#include <string>
#include <vector>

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
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelJsonV0SidecarTests";
    std::filesystem::create_directories(dir);
    return dir;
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
      <c r="A1" t="inlineStr"><is><t>Hello</t></is></c>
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

static std::string ReadAllText(const std::filesystem::path& path) {
    std::ifstream ifs(path, std::ios::in | std::ios::binary);
    std::string text((std::istreambuf_iterator<char>(ifs)), std::istreambuf_iterator<char>());
    return text;
}

static void TestExcelJsonV0SidecarRoundtrip() {
    std::cout << "[EX-V0-SIDECAR-001] ExcelJsonV0 sidecar export -> restore -> L1 verify..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "sidecar_src.xlsx";
    const std::filesystem::path jsonPath = tempDir / "sidecar.exceljsonv0.json";
    const std::filesystem::path outputFile = tempDir / "sidecar_out.xlsx";

    OH_REQUIRE(CreateSemanticL1Xlsx(sourceFile));

    ExcelReadOptions opt;
    opt.profile = "semantic_l1";

    OH_REQUIRE(OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0ToFile(
        sourceFile.string(),
        jsonPath.string(),
        opt,
        "sidecar",
        "" // default
    ));

    OH_REQUIRE(std::filesystem::exists(jsonPath));
    OH_REQUIRE(std::filesystem::file_size(jsonPath) > 0);

    const std::string jsonText = ReadAllText(jsonPath);
    OH_REQUIRE(!jsonText.empty());
    OH_REQUIRE(jsonText.find("\"mode\": \"sidecar\"") != std::string::npos);
    OH_REQUIRE(jsonText.find("inlineBase64") == std::string::npos);

    const std::filesystem::path expectedSidecarDir =
        tempDir / (jsonPath.filename().string() + ".sidecar");
    OH_REQUIRE(std::filesystem::exists(expectedSidecarDir));
    OH_REQUIRE(std::filesystem::exists(expectedSidecarDir / "xl" / "workbook.xml"));
    OH_REQUIRE(std::filesystem::exists(expectedSidecarDir / "[Content_Types].xml"));

    OH_REQUIRE(OfficeHelperWrapper::WriteExcelFromJsonFile(jsonPath.string(), outputFile.string()));
    OH_REQUIRE(std::filesystem::exists(outputFile));
    OH_REQUIRE(std::filesystem::file_size(outputFile) > 0);

    const nlohmann::json report =
        nlohmann::json::parse(
            OfficeHelperWrapper::VerifyExcelRoundtripL1(sourceFile.string(), outputFile.string()),
            nullptr,
            false
        );
    OH_REQUIRE(report.is_object());
    OH_REQUIRE(report.value("passed", false));

    std::cout << "  pass" << std::endl;
}

int main() {
    std::cout << "=== ExcelJsonV0 Sidecar Unit Tests ===" << std::endl;
    try {
        TestExcelJsonV0SidecarRoundtrip();
        std::cout << "=== All ExcelJsonV0 sidecar tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
