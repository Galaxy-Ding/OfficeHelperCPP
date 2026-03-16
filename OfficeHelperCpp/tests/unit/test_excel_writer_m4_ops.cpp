#include "api/office_helper_wrapper.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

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

static bool Contains(const std::string& s, const std::string& token) {
    return s.find(token) != std::string::npos;
}

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelWriterM4OpsTests";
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

static void TestExcelWriterM4RowColOps() {
    std::cout << "[EX-M4-001] set_row + set_col operations..." << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir();
    const std::filesystem::path sourceFile = tempDir / "m4_src.xlsx";
    const std::filesystem::path outputFile = tempDir / "m4_out.xlsx";

    OH_REQUIRE(CreateMinimalXlsx(sourceFile));
    OH_REQUIRE(std::filesystem::exists(sourceFile));

    nlohmann::json root;
    root["source_file"] = sourceFile.string();
    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_row"},
            {"sheet_index", 1},
            {"row", 1},
            {"height", 22.5},
            {"hidden", false}
        },
        {
            {"type", "set_row"},
            {"sheet_index", 1},
            {"row", 2},
            {"height", 18.0},
            {"hidden", true}
        },
        {
            {"type", "set_col"},
            {"sheet_index", 1},
            {"col", 2},
            {"width", 12.0},
            {"hidden", true}
        },
        {
            {"type", "set_cell_value"},
            {"sheet_index", 1},
            {"cell", "A1"},
            {"value", "new"}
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

    OH_REQUIRE(OfficeHelperWrapper::WriteExcelFromJson(root.dump(), outputFile.string()));
    OH_REQUIRE(std::filesystem::exists(outputFile));
    OH_REQUIRE(std::filesystem::file_size(outputFile) > 0);

    ZipArchive archive;
    OH_REQUIRE(archive.Open(outputFile.string()));
    const std::string sheetXml = archive.ReadFile("xl/worksheets/sheet1.xml");
    OH_REQUIRE(!sheetXml.empty());

    // Row 1 custom height
    OH_REQUIRE(Contains(sheetXml, "<row r=\"1\""));
    OH_REQUIRE(Contains(sheetXml, "ht=\"22.5\"") || Contains(sheetXml, "ht=\"22.5"));
    OH_REQUIRE(Contains(sheetXml, "customHeight=\"1\""));

    // Row 2 created + hidden
    OH_REQUIRE(Contains(sheetXml, "<row r=\"2\""));
    OH_REQUIRE(Contains(sheetXml, "ht=\"18\""));
    OH_REQUIRE(Contains(sheetXml, "hidden=\"1\""));

    // Col 2 definition
    OH_REQUIRE(Contains(sheetXml, "<cols"));
    OH_REQUIRE(Contains(sheetXml, "<col"));
    OH_REQUIRE(Contains(sheetXml, "min=\"2\""));
    OH_REQUIRE(Contains(sheetXml, "max=\"2\""));
    OH_REQUIRE(Contains(sheetXml, "width=\"12\""));
    OH_REQUIRE(Contains(sheetXml, "customWidth=\"1\""));
    OH_REQUIRE(Contains(sheetXml, "hidden=\"1\""));

    // Value patch still works
    OH_REQUIRE(Contains(sheetXml, "<t>new</t>"));
    OH_REQUIRE(Contains(sheetXml, "<f>SUM(1,2)</f>"));
    OH_REQUIRE(Contains(sheetXml, "<v>3</v>"));
    OH_REQUIRE(Contains(sheetXml, "s=\"5\""));
    OH_REQUIRE(Contains(sheetXml, "<mergeCell ref=\"A1:B1\""));

    std::cout << "  pass" << std::endl;
}

int main() {
    std::cout << "=== ExcelWriter M4 Ops Unit Tests ===" << std::endl;
    try {
        TestExcelWriterM4RowColOps();
        std::cout << "=== All ExcelWriter M4 ops tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
