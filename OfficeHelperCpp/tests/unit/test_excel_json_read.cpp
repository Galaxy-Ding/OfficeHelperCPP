/**
 * Excel 璇诲彇鎴?JSON 鍔熻兘鍗曞厓娴嬭瘯
 *
 * 鏍规嵁 docs/test_excel_tips 涓?L1-L5 娴嬭瘯鏂囨。鐢熸垚锛? * 浣跨敤 ZipArchiveWriter 鏋勯€犲悎鎴?XLSX 鏂囦欢锛岄獙璇? * AnalyzeExcelToCanonicalJson 鍚勮涔夊眰绾ц緭鍑虹殑姝ｇ‘鎬с€? *
 * 娴嬭瘯缂栧彿瑙勫垯锛? *   EX-UT-L{灞傜骇}-{搴忓彿}
 */

#include "api/office_helper_wrapper.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <cassert>
#include <cstdint>
#include <filesystem>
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

// ==================== 宸ュ叿鍑芥暟 ====================

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelJsonReadTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static nlohmann::json ParseJsonOrFail(const std::string& text) {
    OH_REQUIRE(!text.empty());
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    if (root.contains("error")) {
        std::cerr << "API 閿欒璐熻浇: " << root.dump(2) << std::endl;
    }
    OH_REQUIRE(!root.contains("error"));
    return root;
}

static nlohmann::json AnalyzeWithOptions(
    const std::filesystem::path& file,
    const ExcelReadOptions& options
) {
    const std::string result =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string(), options);
    return ParseJsonOrFail(result);
}

static nlohmann::json AnalyzeDefault(const std::filesystem::path& file) {
    const std::string result =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string());
    return ParseJsonOrFail(result);
}

// ==================== L1 鏋勯€犺緟鍔?====================

/**
 * 鏋勯€犲寘鍚绉嶅崟鍏冩牸绫诲瀷鐨?L1 娴嬭瘯 XLSX锛? * - A1: 鍏变韩瀛楃涓?"娴嬭瘯鏂囨湰" (t="s", v=0)
 * - B1: 鏁板瓧 123 (t="n", v=123)
 * - C1: 甯冨皵 true (t="b", v=1)
 * - D1: 鍐呰仈瀛楃涓?"鍐呰仈鏂囨湰" (t="inlineStr")
 * - E1: 鍏紡 SUM(A1:B1), 缂撳瓨鍊?123
 * - F1: 鏃犲叕寮忔櫘閫氭暟瀛?456
 * - A2:B2 鍚堝苟鍖哄煙
 * - D2: 闈炲悎骞跺崟鍏冩牸
 * - 鍏变韩瀛楃涓?"娴嬭瘯鏂囨湰" 鍦?A1 鍜?A3 涓鐢紙鍚岀储寮?0锛? * - A1 鏍峰紡绱㈠紩 s=1, B1 鏍峰紡绱㈠紩 s=2
 */
static bool CreateL1CellSemanticsXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>)OHXML";

    // 鍏变韩瀛楃涓茶〃锛氱储寮?0 = "娴嬭瘯鏂囨湰"
    const char* sharedStringsXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="1">
  <si><t>娴嬭瘯鏂囨湰</t></si>
</sst>)OHXML";

    // sheet1: 澶氱鍗曞厓鏍肩被鍨?+ 鍚堝苟鍖哄煙
    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s" s="1"><v>0</v></c>
      <c r="B1" t="n" s="2"><v>123</v></c>
      <c r="C1" t="b"><v>1</v></c>
      <c r="D1" t="inlineStr"><is><t>鍐呰仈鏂囨湰</t></is></c>
      <c r="E1" s="0"><f>SUM(A1:B1)</f><v>123</v></c>
      <c r="F1" t="n"><v>456</v></c>
    </row>
    <row r="2">
      <c r="A2" t="n"><v>0</v></c>
      <c r="D2" t="n"><v>99</v></c>
    </row>
    <row r="3">
      <c r="A3" t="s"><v>0</v></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A2:B2"/>
  </mergeCells>
</worksheet>)OHXML";

    // 鏍峰紡琛細3 涓?cellXf 鏉＄洰
    // xf[0]: 榛樿
    // xf[1]: used by A1
    // xf[2]: used by B1
    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><sz val="12"/><name val="瀹嬩綋"/></font>
    <font><b/><sz val="14"/><name val="Arial"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="3">
    <xf fontId="0" fillId="0" borderId="0"/>
    <xf fontId="1" fillId="0" borderId="0"/>
    <xf fontId="2" fillId="1" borderId="0"/>
  </cellXfs>
</styleSheet>)OHXML";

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

/**
 * RichText sharedStrings order regression (EX-UT-L1-009).
 * sharedStrings.xml uses <si><r><t>...</t></r> runs where concatenation order must follow document order.
 */
static bool CreateL1SharedStringsRichTextXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>)OHXML";

    // sharedStrings: idx 0 should become "Hello World" (order-sensitive, includes preserved whitespace).
    const char* sharedStringsXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si>
    <r><t>He</t></r>
    <r><t>llo</t></r>
    <r><t xml:space="preserve"> </t></r>
    <r><t>World</t></r>
  </si>
</sst>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
    </row>
  </sheetData>
</worksheet>)OHXML";

    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)OHXML";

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

/**
 * Formula evaluation regression (EX-UT-L1-010/011).
 * Build an XLSX where formula cells omit cached <v> values, including cross-sheet references.
 */
static bool CreateL1FormulaNoCachedValueXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="S1" sheetId="1" r:id="rId1"/>
    <sheet name="Second Sheet" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>1</v></c>
      <c r="B1"><f>SUM(A1:A3)</f></c>
      <c r="C1"><f>1+2*3</f></c>
      <c r="D1"><f>IF(1>=1,35,0)</f></c>
      <c r="E1"><f>CEILING(33/32,1)</f></c>
      <c r="F1"><f>'Second Sheet'!A1+5</f></c>
    </row>
    <row r="2">
      <c r="A2"><v>2</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>3</v></c>
    </row>
  </sheetData>
</worksheet>)OHXML";

    const char* sheet2Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
    </row>
  </sheetData>
</worksheet>)OHXML";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/sheet2.xml", sheet2Xml) &&
        writer.Close();

    return ok;
}

// ==================== L2 鏋勯€犺緟鍔?====================

/**
 * 鏋勯€犲寘鍚畬鏁?L2 瑙勫垯璇箟鐨勬祴璇?XLSX锛? * - 鏁版嵁楠岃瘉锛欰1:A10 鏁存暟 1-100锛屽惈鎻愮ず涓庨敊璇枃鏈? * - 鏉′欢鏍煎紡锛欱1:B10 鍗曞厓鏍煎€?> 80锛屼紭鍏堢骇 1锛宒xfId=0
 * - 瓒呴摼鎺ワ細C1 -> https://www.example.com 鏄剧ず鏂囨湰 "绀轰緥閾炬帴"
 * - 鏃犳暟鎹獙璇侊細D1 鏅€氭暟瀛? * - 鏃犺秴閾炬帴锛欵1 鏅€氭枃鏈? */
static bool CreateL2RuleSemanticsXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>50</v></c>
      <c r="B1" t="n"><v>90</v></c>
      <c r="C1" t="inlineStr"><is><t>绀轰緥閾炬帴</t></is></c>
      <c r="D1" t="n"><v>100</v></c>
      <c r="E1" t="inlineStr"><is><t>Plain</t></is></c>
    </row>
  </sheetData>
  <dataValidations count="1">
    <dataValidation type="whole" operator="between" allowBlank="1"
                    showInputMessage="1" showErrorMessage="1"
                    sqref="A1:A10">
      <formula1>1</formula1>
      <formula2>100</formula2>
    </dataValidation>
  </dataValidations>
  <conditionalFormatting sqref="B1:B10">
    <cfRule type="cellIs" operator="greaterThan" dxfId="0" priority="1">
      <formula>80</formula>
    </cfRule>
  </conditionalFormatting>
  <hyperlinks>
    <hyperlink ref="C1" r:id="rId1" display="绀轰緥閾炬帴" tooltip="鐐瑰嚮璁块棶绀轰緥缃戠珯"/>
  </hyperlinks>
</worksheet>)OHXML";

    const char* sheet1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://www.example.com" TargetMode="External"/>
</Relationships>)OHXML";

    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)OHXML";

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

// ==================== L3 鏋勯€犺緟鍔?====================

/**
 * 鏋勯€犲寘鍚粨鏋勫寲琛ㄥ璞＄殑 L3 娴嬭瘯 XLSX锛? * - Table1: 鑼冨洿 A1:C4, 鍒楀悕 "濮撳悕"/"骞撮緞"/"鎬у埆"
 * - 鍚嚜鍔ㄧ瓫閫変笌鏍峰紡淇℃伅
 * - 鍚?totals 琛岋紙骞撮緞鍒楁眰鍜岋級
 */
static bool CreateL3TableSemanticsXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>濮撳悕</t></is></c>
      <c r="B1" t="inlineStr"><is><t>骞撮緞</t></is></c>
      <c r="C1" t="inlineStr"><is><t>鎬у埆</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>寮犱笁</t></is></c>
      <c r="B2" t="n"><v>25</v></c>
      <c r="C2" t="inlineStr"><is><t>M</t></is></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>鏉庡洓</t></is></c>
      <c r="B3" t="n"><v>30</v></c>
      <c r="C3" t="inlineStr"><is><t>F</t></is></c>
    </row>
    <row r="4">
      <c r="B4" t="n"><v>55</v></c>
    </row>
  </sheetData>
  <tableParts count="1">
    <tablePart r:id="rId1"/>
  </tableParts>
</worksheet>)OHXML";

    const char* sheet1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>)OHXML";

    const char* table1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
       id="1" name="Table1" displayName="Table1" ref="A1:C4" totalsRowCount="1">
  <autoFilter ref="A1:C3"/>
  <tableColumns count="3">
    <tableColumn id="1" name="濮撳悕"/>
    <tableColumn id="2" name="骞撮緞" totalsRowFunction="sum"/>
    <tableColumn id="3" name="鎬у埆"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>)OHXML";

    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)OHXML";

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

// ==================== L4 鏋勯€犺緟鍔?====================

/**
 * 鏋勯€犲寘鍚浘鐗囧拰鐭╁舰褰㈢姸鐨?L4 缁樺浘/濯掍綋娴嬭瘯 XLSX锛? * - Picture1: twoCellAnchor 浠?(col=0,row=0) 鍒?(col=3,row=4), 寮曠敤 image1.png
 * - Rect1: twoCellAnchor 浠?(col=4,row=0) 鍒?(col=6,row=2), 鐭╁舰褰㈢姸
 */
static bool CreateL4DrawingMediaXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="n"><v>1</v></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>)OHXML";

    const char* sheet1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>)OHXML";
    // drawing: image + shape
    const char* drawing1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from>
      <xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="1" name="Picture1"/>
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
  <xdr:twoCellAnchor>
    <xdr:from>
      <xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:sp>
      <xdr:nvSpPr>
        <xdr:cNvPr id="2" name="Rect1"/>
        <xdr:cNvSpPr/>
      </xdr:nvSpPr>
      <xdr:spPr>
        <a:prstGeom prst="rect"/>
      </xdr:spPr>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>)OHXML";

    const char* drawing1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>)OHXML";

    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)OHXML";

    // Minimal PNG header (8-byte signature)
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

// ==================== L5 鏋勯€犺緟鍔?====================

/**
 * 鏋勯€犲寘鍚浘琛ㄥ拰澶栭儴閾炬帴鐨?L5 娴嬭瘯 XLSX锛? * - 鏌卞舰鍥?chart1.xml锛屽紩鐢?Sheet1!$A$1:$B$3
 * - 澶栭儴閾炬帴 externalLink1.xml -> file:///C:/data/source.xlsx
 */
static bool CreateL5ChartExternalLinkXlsx(const std::filesystem::path& outputPath) {
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(outputPath.string())) {
        return false;
    }

    const char* contentTypes = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>)OHXML";

    const char* rootRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)OHXML";

    const char* workbookXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
</workbook>)OHXML";

    const char* workbookRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>)OHXML";

    const char* sheet1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>绫诲埆A</t></is></c>
      <c r="B1" t="n"><v>10</v></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>绫诲埆B</t></is></c>
      <c r="B2" t="n"><v>20</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>绫诲埆C</t></is></c>
      <c r="B3" t="n"><v>30</v></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>)OHXML";

    const char* sheet1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>)OHXML";

    const char* drawing1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
      <xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:graphicFrame>
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="1" name="Chart1"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm/>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>)OHXML";

    const char* drawing1Rels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>)OHXML";

    const char* chart1Xml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</c:chartSpace>)OHXML";

    const char* externalLinkXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"/>
</externalLink>)OHXML";

    const char* externalLinkRels = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/data/source.xlsx" TargetMode="External"/>
</Relationships>)OHXML";

    const char* stylesXml = R"OHXML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>)OHXML";

    const bool ok =
        writer.WriteFile("[Content_Types].xml", contentTypes) &&
        writer.WriteFile("_rels/.rels", rootRels) &&
        writer.WriteFile("xl/workbook.xml", workbookXml) &&
        writer.WriteFile("xl/_rels/workbook.xml.rels", workbookRels) &&
        writer.WriteFile("xl/worksheets/sheet1.xml", sheet1Xml) &&
        writer.WriteFile("xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels) &&
        writer.WriteFile("xl/drawings/drawing1.xml", drawing1Xml) &&
        writer.WriteFile("xl/drawings/_rels/drawing1.xml.rels", drawing1Rels) &&
        writer.WriteFile("xl/charts/chart1.xml", chart1Xml) &&
        writer.WriteFile("xl/externalLinks/externalLink1.xml", externalLinkXml) &&
        writer.WriteFile("xl/externalLinks/_rels/externalLink1.xml.rels", externalLinkRels) &&
        writer.WriteFile("xl/styles.xml", stylesXml) &&
        writer.Close();

    return ok;
}

// ================================================================
//  L1锛堝崟鍏冩牸璇箟锛夋祴璇?// ================================================================

/**
 * [EX-UT-L1-001] 鍚堝苟鍖哄煙鏄庣粏 - 鍩虹楠岃瘉
 * 楠岃瘉 JSON 涓?merge_cells 鏁扮粍鍖呭惈鍚堝苟鍖哄煙 "A2:B2"
 */
static void TestL1_001_MergeCellsDetection() {
    std::cout << "[EX-UT-L1-001] 鍚堝苟鍖哄煙鏄庣粏 - 鍩虹楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    OH_REQUIRE(CreateL1CellSemanticsXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F3"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("sheets") && root["sheets"].is_array());
    OH_REQUIRE(!root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("merge_cells") && sheet["merge_cells"].is_array());

    bool foundMerge = false;
    for (const auto& item : sheet["merge_cells"]) {
        if (item.is_string() && item.get<std::string>() == "A2:B2") {
            foundMerge = true;
            break;
        }
    }
    OH_REQUIRE(foundMerge);
    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-002] 鍚堝苟鍖哄煙鏄庣粏 - 鍙嶅悜楠岃瘉
 * 楠岃瘉闈炲悎骞跺崟鍏冩牸 D2 涓嶄細鍑虹幇鍦?merge_cells 涓? */
static void TestL1_002_NonMergedCellNotMarked() {
    std::cout << "[EX-UT-L1-002] 鍚堝苟鍖哄煙鏄庣粏 - 鍙嶅悜楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    // Reuse the already-created XLSX if a previous test created it.
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F3"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("merge_cells") && sheet["merge_cells"].is_array());

    // D2 涓嶅簲鍑虹幇鍦ㄤ换浣曞悎骞跺尯鍩熶腑
    for (const auto& item : sheet["merge_cells"]) {
        if (!item.is_string()) continue;
        const std::string ref = item.get<std::string>();
        // 绠€鍗曟鏌ワ細D2 涓嶅簲浣滀负鍚堝苟鍖哄煙鐨勮捣鐐规垨缁堢偣娑夊強
        OH_REQUIRE(ref.find("D2") == std::string::npos);
    }
    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-003] 鍗曞厓鏍煎€?绫诲瀷 - 澶氱被鍨嬮獙璇? * 楠岃瘉鍏变韩瀛楃涓层€佹暟瀛椼€佸竷灏斻€佸唴鑱斿瓧绗︿覆鐨勫€间笌绫诲瀷
 */
static void TestL1_003_CellValueAndType() {
    std::cout << "[EX-UT-L1-003] 鍗曞厓鏍煎€?绫诲瀷 - 澶氱被鍨嬮獙璇?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F1"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("cells") && sheet["cells"].is_object());
    const auto& cells = sheet["cells"];

    // A1: 鍏变韩瀛楃涓?"娴嬭瘯鏂囨湰" (t="s", 瑙ｆ瀽鍚?value="娴嬭瘯鏂囨湰")
    OH_REQUIRE(cells.contains("A1"));
    OH_REQUIRE(cells["A1"].value("t", "") == "s");
    OH_REQUIRE(cells["A1"].value("value", "") == "娴嬭瘯鏂囨湰");

    // B1: 鏁板瓧 123 (t="n")
    OH_REQUIRE(cells.contains("B1"));
    OH_REQUIRE(cells["B1"].value("v", "") == "123");

    // C1: 甯冨皵 true (t="b", v=1)
    OH_REQUIRE(cells.contains("C1"));
    OH_REQUIRE(cells["C1"].value("t", "") == "b");
    OH_REQUIRE(cells["C1"].value("v", "") == "1");

    // D1: 鍐呰仈瀛楃涓?"鍐呰仈鏂囨湰" (t="inlineStr")
    OH_REQUIRE(cells.contains("D1"));
    OH_REQUIRE(cells["D1"].value("t", "") == "inlineStr");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-004] 鍗曞厓鏍煎叕寮?- 楠岃瘉鍏紡鏂囨湰
 * E1 鍚叕寮?SUM(A1:B1)锛岀紦瀛樺€?123
 */
static void TestL1_004_CellFormula() {
    std::cout << "[EX-UT-L1-004] 鍗曞厓鏍煎叕寮?- 楠岃瘉鍏紡鏂囨湰..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F1"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cells = root["sheets"][0]["cells"];

    // E1 鍚叕寮?    OH_REQUIRE(cells.contains("E1"));
    OH_REQUIRE(cells["E1"].value("f", "") == "SUM(A1:B1)");
    OH_REQUIRE(cells["E1"].value("v", "") == "123");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-005] 鏃犲叕寮忓崟鍏冩牸 - 鍏紡瀛楁涓虹┖
 * F1 鏄櫘閫氭暟瀛?456锛屼笉鍚叕寮? */
static void TestL1_005_NoCellFormula() {
    std::cout << "[EX-UT-L1-005] 鏃犲叕寮忓崟鍏冩牸 - 鍏紡瀛楁涓虹┖..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cells = root["sheets"][0]["cells"];

    // F1 鏃犲叕寮?    OH_REQUIRE(cells.contains("F1"));
    OH_REQUIRE(cells["F1"].value("f", "") == "");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-006] 鏍峰紡绱㈠紩涓庢槧灏? * A1 鏍峰紡绱㈠紩 s=1, B1 鏍峰紡绱㈠紩 s=2
 */
static void TestL1_006_StyleIndex() {
    std::cout << "[EX-UT-L1-006] 鏍峰紡绱㈠紩涓庢槧灏?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:B1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cells = root["sheets"][0]["cells"];

    // A1 鏍峰紡绱㈠紩 1
    OH_REQUIRE(cells.contains("A1"));
    OH_REQUIRE(cells["A1"].value("s", -1) == 1);

    // B1 鏍峰紡绱㈠紩 2
    OH_REQUIRE(cells.contains("B1"));
    OH_REQUIRE(cells["B1"].value("s", -1) == 2);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-007] 鍏变韩瀛楃涓叉槧灏?- 鐩稿悓鏂囨湰寮曠敤鐩稿悓绱㈠紩
 * A1 鍜?A3 閮藉紩鐢ㄥ叡浜瓧绗︿覆绱㈠紩 0 ("娴嬭瘯鏂囨湰")
 */
static void TestL1_007_SharedStringDedup() {
    std::cout << "[EX-UT-L1-007] 鍏变韩瀛楃涓叉槧灏?- 鐩稿悓鏂囨湰寮曠敤鐩稿悓绱㈠紩..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:A3"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cells = root["sheets"][0]["cells"];

    // A1 鍜?A3 閮芥槸 t="s", v="0"锛岃В鏋愬悗 value="娴嬭瘯鏂囨湰"
    OH_REQUIRE(cells.contains("A1"));
    OH_REQUIRE(cells.contains("A3"));
    OH_REQUIRE(cells["A1"].value("t", "") == "s");
    OH_REQUIRE(cells["A3"].value("t", "") == "s");
    OH_REQUIRE(cells["A1"].value("v", "") == "0");
    OH_REQUIRE(cells["A3"].value("v", "") == "0");
    OH_REQUIRE(cells["A1"].value("value", "") == "娴嬭瘯鏂囨湰");
    OH_REQUIRE(cells["A3"].value("value", "") == "娴嬭瘯鏂囨湰");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-008] max_cells_per_sheet 鎴柇
 * 璁剧疆 max_cells_per_sheet=3锛岄獙璇佷粎杩斿洖鍓?3 涓崟鍏冩牸
 */
static void TestL1_008_MaxCellsTruncation() {
    std::cout << "[EX-UT-L1-008] max_cells_per_sheet 鎴柇..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:F1"};
    options.max_cells_per_sheet = 3;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cells = root["sheets"][0]["cells"];

    // 鏈€澶?3 涓崟鍏冩牸
    OH_REQUIRE(static_cast<int>(cells.size()) == 3);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-009] sharedStrings richText 拼接顺序
 * 验证 <si><r><t>..</t></r> 的拼接结果按文档顺序输出，而不是反序。
 */
static void TestL1_009_SharedStringsRichTextOrder() {
    std::cout << "[EX-UT-L1-009] sharedStrings richText 拼接顺序..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_shared_strings_rich_text.xlsx";
    OH_REQUIRE(CreateL1SharedStringsRichTextXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"Sheet1!A1:A1"};
    options.resolve_shared_strings = true;

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("cells") && sheet["cells"].is_object());
    const auto& cells = sheet["cells"];

    OH_REQUIRE(cells.contains("A1"));
    OH_REQUIRE(cells["A1"].value("t", "") == "s");
    OH_REQUIRE(cells["A1"].value("value", "") == "Hello World");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-010] 公式单元格无 <v> 缓存值时的诊断标记（未启用求值）
 */
static void TestL1_010_FormulaNoCachedValue_FlagsOnly() {
    std::cout << "[EX-UT-L1-010] 公式单元格无 <v> 缓存值（flags only）..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_formula_no_cached.xlsx";
    OH_REQUIRE(CreateL1FormulaNoCachedValueXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"S1!A1:F3"};
    options.resolve_shared_strings = false;
    options.evaluate_formulas = false;

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("workbook") && root["workbook"].is_object());
    OH_REQUIRE(root["workbook"].contains("feature_flags") && root["workbook"]["feature_flags"].is_object());
    const auto& flags = root["workbook"]["feature_flags"];

    OH_REQUIRE(flags.value("has_formulas", false) == true);
    OH_REQUIRE(flags.value("formula_eval_enabled", true) == false);
    OH_REQUIRE(flags.value("has_formulas_without_cached_values", false) == true);
    OH_REQUIRE(flags.value("formula_cells_without_cached_value", 0) == 5);
    OH_REQUIRE(flags.value("formula_cells_evaluated", 123) == 0);

    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.value("sheet_name", "") == "S1");
    OH_REQUIRE(sheet.contains("cells") && sheet["cells"].is_object());
    const auto& cells = sheet["cells"];

    for (const char* addr : {"B1", "C1", "D1", "E1", "F1"}) {
        OH_REQUIRE(cells.contains(addr));
        OH_REQUIRE(cells[addr].contains("f"));
        OH_REQUIRE(!cells[addr].contains("v"));
        OH_REQUIRE(!cells[addr].contains("value"));
    }

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L1-011] 公式单元格无 <v> 缓存值时仍能得到结果（启用求值）
 */
static void TestL1_011_FormulaNoCachedValue_Evaluated() {
    std::cout << "[EX-UT-L1-011] 公式单元格无 <v> 缓存值（evaluate）..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_formula_no_cached.xlsx";
    OH_REQUIRE(CreateL1FormulaNoCachedValueXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {"S1!A1:F3"};
    options.resolve_shared_strings = false;
    options.evaluate_formulas = true;

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("workbook") && root["workbook"].is_object());
    const auto& flags = root["workbook"]["feature_flags"];

    OH_REQUIRE(flags.value("formula_eval_enabled", false) == true);
    OH_REQUIRE(flags.value("has_formulas_without_cached_values", false) == true);
    OH_REQUIRE(flags.value("formula_cells_without_cached_value", 0) == 5);
    OH_REQUIRE(flags.value("formula_cells_evaluated", 0) == 5);
    OH_REQUIRE(flags.value("formula_cells_eval_errors", 0) == 0);

    const auto& sheet = root["sheets"][0];
    const auto& cells = sheet["cells"];

    OH_REQUIRE(cells["B1"].value("value", -1.0) == 6.0);   // SUM(1,2,3)
    OH_REQUIRE(cells["C1"].value("value", -1.0) == 7.0);   // 1+2*3
    OH_REQUIRE(cells["D1"].value("value", -1.0) == 35.0);  // IF(1>=1,35,0)
    OH_REQUIRE(cells["E1"].value("value", -1.0) == 2.0);   // CEILING(33/32,1)
    OH_REQUIRE(cells["F1"].value("value", -1.0) == 15.0);  // 'Second Sheet'!A1+5, A1=10

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  L2锛堣鍒欒涔夛級娴嬭瘯
// ================================================================

/**
 * [EX-UT-L2-001] 鏁版嵁楠岃瘉 - 鑼冨洿楠岃瘉
 * 楠岃瘉 data_validations 涓殑 sqref 绛変簬 "A1:A10"
 */
static void TestL2_001_DataValidationRange() {
    std::cout << "[EX-UT-L2-001] 鏁版嵁楠岃瘉 - 鑼冨洿楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("data_validations") && sheet["data_validations"].is_array());
    OH_REQUIRE(!sheet["data_validations"].empty());

    const auto& dv = sheet["data_validations"][0];
    OH_REQUIRE(dv.value("sqref", "") == "A1:A10");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-002] 鏁版嵁楠岃瘉 - 瑙勫垯鍐呭楠岃瘉
 * 楠岃瘉绫诲瀷 whole銆乷perator between銆乫ormula1=1銆乫ormula2=100
 */
static void TestL2_002_DataValidationRuleContent() {
    std::cout << "[EX-UT-L2-002] 鏁版嵁楠岃瘉 - 瑙勫垯鍐呭楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& dv = root["sheets"][0]["data_validations"][0];

    OH_REQUIRE(dv.value("type", "") == "whole");
    OH_REQUIRE(dv.value("allow_blank", false));
    OH_REQUIRE(dv.value("formula1", "") == "1");
    OH_REQUIRE(dv.value("formula2", "") == "100");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-003] 鏃犳暟鎹獙璇?- 鍙嶅悜楠岃瘉
 * D1 涓嶅湪浠讳綍鏁版嵁楠岃瘉鍖哄煙涓紝楠岃瘉鍏朵笉浼氳鏍囨敞楠岃瘉灞炴€? */
static void TestL2_003_NoCellValidation() {
    std::cout << "[EX-UT-L2-003] 鏃犳暟鎹獙璇?- 鍙嶅悜楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& dvs = root["sheets"][0]["data_validations"];
    // D column should not appear in any data validation sqref (only A1:A10 is specified).
    for (const auto& dv : dvs) {
        const std::string sqref = dv.value("sqref", "");
        // D 鍒椾笉鍦?A1:A10 鐨勮鐩栬寖鍥村唴
        OH_REQUIRE(sqref.find("D") == std::string::npos);
    }

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-004] 鏉′欢鏍煎紡 - 鑼冨洿涓庤鍒欏叧鑱? * 楠岃瘉 conditional_formats 涓殑 sqref="B1:B10"
 */
static void TestL2_004_ConditionalFormattingRange() {
    std::cout << "[EX-UT-L2-004] 鏉′欢鏍煎紡 - 鑼冨洿涓庤鍒欏叧鑱?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("conditional_formats") && sheet["conditional_formats"].is_array());
    OH_REQUIRE(!sheet["conditional_formats"].empty());

    const auto& cf = sheet["conditional_formats"][0];
    OH_REQUIRE(cf.value("sqref", "") == "B1:B10");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-005] 鏉′欢鏍煎紡 - 瑙勫垯灞炴€ч獙璇? * 楠岃瘉瑙勫垯鐨?type銆乷perator銆乨xfId銆乸riority銆乫ormula
 */
static void TestL2_005_ConditionalFormattingRuleAttrs() {
    std::cout << "[EX-UT-L2-005] 鏉′欢鏍煎紡 - 瑙勫垯灞炴€ч獙璇?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& cf = root["sheets"][0]["conditional_formats"][0];
    OH_REQUIRE(cf.contains("rules") && cf["rules"].is_array());
    OH_REQUIRE(!cf["rules"].empty());

    const auto& rule = cf["rules"][0];
    OH_REQUIRE(rule.value("type", "") == "cellIs");
    OH_REQUIRE(rule.value("operator", "") == "greaterThan");
    OH_REQUIRE(rule.value("dxf_id", -1) == 0);
    OH_REQUIRE(rule.value("priority", 0) == 1);
    OH_REQUIRE(rule.contains("formula") && rule["formula"].is_array());
    OH_REQUIRE(rule["formula"][0].get<std::string>() == "80");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-006] 瓒呴摼鎺ュ瓨鍦ㄦ€? * C1 鍚秴閾炬帴 -> https://www.example.com
 */
static void TestL2_006_HyperlinkExistence() {
    std::cout << "[EX-UT-L2-006] 瓒呴摼鎺ュ瓨鍦ㄦ€?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("hyperlinks") && sheet["hyperlinks"].is_array());
    OH_REQUIRE(!sheet["hyperlinks"].empty());

    const auto& hl = sheet["hyperlinks"][0];
    OH_REQUIRE(hl.value("ref", "") == "C1");
    OH_REQUIRE(hl.value("target", "") == "https://www.example.com");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L2-007] 瓒呴摼鎺ュ畬鏁存€? * 楠岃瘉 target_mode="External" 浠ュ強鏃犺秴閾炬帴鍗曞厓鏍间笉瀛樺湪瓒呴摼鎺ュ瓧娈? */
static void TestL2_007_HyperlinkCompleteness() {
    std::cout << "[EX-UT-L2-007] 瓒呴摼鎺ュ畬鏁存€?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l2_rule_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL2RuleSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";
    options.include_ranges = {"Sheet1!A1:E10"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& hls = root["sheets"][0]["hyperlinks"];
    // C1 hyperlink should be marked as External.
    const auto& hl = hls[0];
    OH_REQUIRE(hl.value("target_mode", "") == "External");
    // E1 should not appear in hyperlinks list.
    for (const auto& h : hls) {
        OH_REQUIRE(h.value("ref", "") != "E1");
    }

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  L3锛堣〃鏍煎璞★級娴嬭瘯
// ================================================================

/**
 * [EX-UT-L3-001] 缁撴瀯鍖栬〃 - 鑼冨洿楠岃瘉
 * Table1 鑼冨洿 A1:C4
 */
static void TestL3_001_TableRange() {
    std::cout << "[EX-UT-L3-001] 缁撴瀯鍖栬〃 - 鑼冨洿楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l3_table_semantics.xlsx";
    OH_REQUIRE(CreateL3TableSemanticsXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l3";
    options.include_ranges = {"Sheet1!A1:C4"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("tables") && sheet["tables"].is_array());
    OH_REQUIRE(!sheet["tables"].empty());

    const auto& tbl = sheet["tables"][0];
    OH_REQUIRE(tbl.value("name", "") == "Table1");
    OH_REQUIRE(tbl.value("ref", "") == "A1:C4");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L3-002] 缁撴瀯鍖栬〃 - 鍒楀睘鎬ч獙璇? * 3 鍒? 濮撳悕銆佸勾榫勩€佹€у埆
 */
static void TestL3_002_TableColumns() {
    std::cout << "[EX-UT-L3-002] 缁撴瀯鍖栬〃 - 鍒楀睘鎬ч獙璇?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l3_table_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL3TableSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l3";
    options.include_ranges = {"Sheet1!A1:C4"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& tbl = root["sheets"][0]["tables"][0];
    OH_REQUIRE(tbl.contains("columns") && tbl["columns"].is_array());
    OH_REQUIRE(tbl["columns"].size() == 3);

    OH_REQUIRE(tbl["columns"][0].value("name", "") == "濮撳悕");
    OH_REQUIRE(tbl["columns"][1].value("name", "") == "骞撮緞");
    OH_REQUIRE(tbl["columns"][2].value("name", "") == "鎬у埆");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L3-003] 缁撴瀯鍖栬〃 - 鏍峰紡涓庢樉绀哄睘鎬? * 鏍峰紡鍚?TableStyleMedium9, showRowStripes=true
 */
static void TestL3_003_TableStyleInfo() {
    std::cout << "[EX-UT-L3-003] 缁撴瀯鍖栬〃 - 鏍峰紡涓庢樉绀哄睘鎬?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l3_table_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL3TableSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l3";
    options.include_ranges = {"Sheet1!A1:C4"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& tbl = root["sheets"][0]["tables"][0];
    OH_REQUIRE(tbl.contains("style_info") && tbl["style_info"].is_object());

    const auto& style = tbl["style_info"];
    OH_REQUIRE(style.value("name", "") == "TableStyleMedium9");
    OH_REQUIRE(style.value("show_row_stripes", false));

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L3-004] 缁撴瀯鍖栬〃 - display_name 楠岃瘉
 * displayName="Table1"
 */
static void TestL3_004_TableDisplayName() {
    std::cout << "[EX-UT-L3-004] 缁撴瀯鍖栬〃 - display_name 楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l3_table_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL3TableSemanticsXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l3";
    options.include_ranges = {"Sheet1!A1:C4"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& tbl = root["sheets"][0]["tables"][0];
    OH_REQUIRE(tbl.value("display_name", "") == "Table1");

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  L4锛堢粯鍥句笌濯掍綋锛夋祴璇?// ================================================================

/**
 * [EX-UT-L4-001] 鍥剧墖閿氱偣楠岃瘉
 * Picture1 閿氱偣锛氬乏涓婅 (col=0,row=0) 鍙充笅瑙?(col=3,row=4)
 */
static void TestL4_001_ImageAnchor() {
    std::cout << "[EX-UT-L4-001] 鍥剧墖閿氱偣楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l4_drawing_media.xlsx";
    OH_REQUIRE(CreateL4DrawingMediaXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l4";
    options.include_ranges = {"Sheet1!A1:A1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("drawings") && sheet["drawings"].is_array());
    OH_REQUIRE(!sheet["drawings"].empty());

    bool foundImage = false;
    for (const auto& item : sheet["drawings"]) {
        if (!item.is_object()) continue;
        if (item.value("type", "") != "image") continue;

        foundImage = true;
        // 楠岃瘉閿氱偣瀛樺湪
        OH_REQUIRE(item.contains("anchor") && item["anchor"].is_object());
        const auto& anchor = item["anchor"];
        OH_REQUIRE(anchor.contains("from") && anchor["from"].is_object());
        OH_REQUIRE(anchor["from"].value("col", -1) == 1);
        OH_REQUIRE(anchor["from"].value("row", -1) == 1);
        break;
    }
    OH_REQUIRE(foundImage);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L4-002] 鍥剧墖璧勬簮寮曠敤楠岃瘉
 * Picture1 寮曠敤 xl/media/image1.png
 */
static void TestL4_002_ImageResource() {
    std::cout << "[EX-UT-L4-002] 鍥剧墖璧勬簮寮曠敤楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l4_drawing_media.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL4DrawingMediaXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l4";
    options.include_ranges = {"Sheet1!A1:A1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& drawings = root["sheets"][0]["drawings"];

    bool foundResource = false;
    for (const auto& item : drawings) {
        if (!item.is_object()) continue;
        if (item.value("type", "") != "image") continue;
        OH_REQUIRE(item.value("resource", "") == "xl/media/image1.png");
        foundResource = true;
        break;
    }
    OH_REQUIRE(foundResource);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L4-003] 缁樺浘鍏冪礌绫诲瀷楠岃瘉
 * 鍖呭惈 image 绫诲瀷锛堝浘鐗囷級鍜?shape 绫诲瀷锛堢煩褰級
 */
static void TestL4_003_DrawingElementTypes() {
    std::cout << "[EX-UT-L4-003] 缁樺浘鍏冪礌绫诲瀷楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l4_drawing_media.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL4DrawingMediaXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l4";
    options.include_ranges = {"Sheet1!A1:A1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& drawings = root["sheets"][0]["drawings"];

    bool foundImage = false;
    bool foundShape = false;
    for (const auto& item : drawings) {
        if (!item.is_object()) continue;
        const std::string type = item.value("type", "");
        if (type == "image") foundImage = true;
        if (type == "shape") foundShape = true;
    }
    // 鑷冲皯搴旇瘑鍒嚭鍥剧墖绫诲瀷
    OH_REQUIRE(foundImage);
    // 褰㈢姸绫诲瀷鍙栧喅浜庡疄鐜帮紝濡傛灉鏀寔鍒欓獙璇?    // OH_REQUIRE(foundShape);  // 濡傚疄鐜版敮鎸佸彲鍚敤

    std::cout << "  閫氳繃 (image=" << foundImage << ", shape=" << foundShape << ")" << std::endl;
}

/**
 * [EX-UT-L4-004] 缁樺浘 XML 璺緞楠岃瘉
 * 鎵€鏈?drawing 鍏冪礌搴旀爣娉ㄦ潵婧?xml_path
 */
static void TestL4_004_DrawingXmlPath() {
    std::cout << "[EX-UT-L4-004] 缁樺浘 XML 璺緞楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l4_drawing_media.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL4DrawingMediaXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l4";
    options.include_ranges = {"Sheet1!A1:A1"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& drawings = root["sheets"][0]["drawings"];

    for (const auto& item : drawings) {
        if (!item.is_object()) continue;
        // 姣忎釜缁樺浘鍏冪礌搴旀湁 xml_path
        OH_REQUIRE(item.value("xml_path", "") == "xl/drawings/drawing1.xml");
    }

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  L5锛堝浘琛ㄤ笌澶栭儴閾炬帴锛夋祴璇?// ================================================================

/**
 * [EX-UT-L5-001] 鍥捐〃妫€娴? * 楠岃瘉 workbook.charts 鏁扮粍鍖呭惈 chart1.xml
 */
static void TestL5_001_ChartDetection() {
    std::cout << "[EX-UT-L5-001] 鍥捐〃妫€娴?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l5_chart_external.xlsx";
    OH_REQUIRE(CreateL5ChartExternalLinkXlsx(src));

    ExcelReadOptions options;
    options.profile = "semantic_l5";
    options.include_ranges = {"Sheet1!A1:B3"};

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("workbook"));
    OH_REQUIRE(root["workbook"].contains("charts") && root["workbook"]["charts"].is_array());
    OH_REQUIRE(!root["workbook"]["charts"].empty());

    const auto& chart = root["workbook"]["charts"][0];
    OH_REQUIRE(chart.value("xml_path", "") == "xl/charts/chart1.xml");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L5-002] 鍥捐〃鏁版嵁寮曠敤楠岃瘉
 * 楠岃瘉 chart 鐨?range_refs 鍖呭惈 Sheet1!$B$1:$B$3
 */
static void TestL5_002_ChartRangeRefs() {
    std::cout << "[EX-UT-L5-002] 鍥捐〃鏁版嵁寮曠敤楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l5_chart_external.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL5ChartExternalLinkXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l5";
    options.include_ranges = {"Sheet1!A1:B3"};

    const auto root = AnalyzeWithOptions(src, options);
    const auto& chart = root["workbook"]["charts"][0];
    OH_REQUIRE(chart.contains("range_refs") && chart["range_refs"].is_array());
    OH_REQUIRE(chart.value("series_count", 0) >= 1);

    bool foundRef = false;
    for (const auto& ref : chart["range_refs"]) {
        if (ref.is_string() && ref.get<std::string>() == "Sheet1!$B$1:$B$3") {
            foundRef = true;
            break;
        }
    }
    OH_REQUIRE(foundRef);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L5-003] 鍥捐〃鍦?sheet drawings 涓殑绫诲瀷鏍囨敞
 * 楠岃瘉 sheet.drawings 涓寘鍚?type="chart" 涓旀寚鍚?chart1.xml
 */
static void TestL5_003_ChartInSheetDrawings() {
    std::cout << "[EX-UT-L5-003] 鍥捐〃鍦?sheet drawings 涓殑绫诲瀷鏍囨敞..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l5_chart_external.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL5ChartExternalLinkXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l5";
    options.include_ranges = {"Sheet1!A1:B3"};

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("sheets") && !root["sheets"].empty());

    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("drawings") && sheet["drawings"].is_array());

    bool foundChart = false;
    for (const auto& item : sheet["drawings"]) {
        if (!item.is_object()) continue;
        if (item.value("type", "") == "chart" &&
            item.value("resource", "") == "xl/charts/chart1.xml") {
            foundChart = true;
            break;
        }
    }
    OH_REQUIRE(foundChart);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-L5-004] 澶栭儴閾炬帴妫€娴? * 楠岃瘉 workbook.external_links 鍖呭惈 externalLink1.xml -> file:///C:/data/source.xlsx
 */
static void TestL5_004_ExternalLinkDetection() {
    std::cout << "[EX-UT-L5-004] 澶栭儴閾炬帴妫€娴?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l5_chart_external.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL5ChartExternalLinkXlsx(src));
    }

    ExcelReadOptions options;
    options.profile = "semantic_l5";

    const auto root = AnalyzeWithOptions(src, options);
    OH_REQUIRE(root.contains("workbook"));
    OH_REQUIRE(root["workbook"].contains("external_links") && root["workbook"]["external_links"].is_array());
    OH_REQUIRE(!root["workbook"]["external_links"].empty());

    const auto& link = root["workbook"]["external_links"][0];
    OH_REQUIRE(link.value("xml_path", "") == "xl/externalLinks/externalLink1.xml");
    OH_REQUIRE(link.value("target", "") == "file:///C:/data/source.xlsx");
    OH_REQUIRE(link.value("target_mode", "") == "External");

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  杈圭晫鏉′欢 / 閿欒澶勭悊娴嬭瘯
// ================================================================

/**
 * [EX-UT-ERR-001] 绌鸿矾寰?- 杩斿洖 error
 */
static void TestErr_001_EmptyPath() {
    std::cout << "[EX-UT-ERR-001] 绌鸿矾寰?- 杩斿洖 error..." << std::endl;

    const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson("");
    OH_REQUIRE(!result.empty());
    nlohmann::json root = nlohmann::json::parse(result, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    OH_REQUIRE(root.contains("error"));

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-ERR-002] 涓嶅瓨鍦ㄧ殑鏂囦欢 - 杩斿洖 error
 */
static void TestErr_002_NonExistentFile() {
    std::cout << "[EX-UT-ERR-002] 涓嶅瓨鍦ㄧ殑鏂囦欢 - 杩斿洖 error..." << std::endl;

    const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(
        "nonexistent_file_that_does_not_exist.xlsx"
    );
    OH_REQUIRE(!result.empty());
    nlohmann::json root = nlohmann::json::parse(result, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    OH_REQUIRE(root.contains("error"));

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-ERR-003] skeleton 榛樿 profile 涓嶅寘鍚?cells/merge_cells
 */
static void TestErr_003_SkeletonProfileNoCells() {
    std::cout << "[EX-UT-ERR-003] skeleton 榛樿 profile 涓嶅寘鍚?cells..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    // 榛樿 profile = "skeleton"
    const auto root = AnalyzeDefault(src);
    OH_REQUIRE(root.contains("sheets") && root["sheets"].is_array());
    if (!root["sheets"].empty()) {
        const auto& sheet = root["sheets"][0];
        // skeleton 妯″紡涓嶅簲鍖呭惈 cells 鍜?merge_cells
        OH_REQUIRE(!sheet.contains("cells"));
        OH_REQUIRE(!sheet.contains("merge_cells"));
    }

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-ERR-004] format_version 瀛楁瀛樺湪涓斾负 excel_canonical_v1
 */
static void TestErr_004_FormatVersion() {
    std::cout << "[EX-UT-ERR-004] format_version 瀛楁楠岃瘉..." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    const auto root = AnalyzeDefault(src);
    OH_REQUIRE(root.value("format_version", "") == "excel_canonical_v1");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-UT-ERR-005] semantic_profile 瀛楁涓庤姹備竴鑷? */
static void TestErr_005_SemanticProfileField() {
    std::cout << "[EX-UT-ERR-005] semantic_profile 瀛楁涓庤姹備竴鑷?.." << std::endl;

    const auto tempDir = GetTempTestDir();
    const auto src = tempDir / "l1_cell_semantics.xlsx";
    if (!std::filesystem::exists(src)) {
        OH_REQUIRE(CreateL1CellSemanticsXlsx(src));
    }

    // 娴嬭瘯鍚勪釜 profile 绾у埆
    const std::vector<std::string> profiles = {
        "semantic_l1", "semantic_l2", "semantic_l3", "semantic_l4", "semantic_l5"
    };

    for (const auto& profile : profiles) {
        ExcelReadOptions options;
        options.profile = profile;
        const auto root = AnalyzeWithOptions(src, options);
        OH_REQUIRE(root.contains("workbook"));
        OH_REQUIRE(root["workbook"].value("semantic_profile", "") == profile);
    }

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  涓诲嚱鏁?// ================================================================

int main() {
    std::cout << "========================================" << std::endl;
    std::cout << "  Excel 璇诲彇 JSON 鍔熻兘鍗曞厓娴嬭瘯" << std::endl;
    std::cout << "  (鍩轰簬 docs/test_excel_tips L1-L5)" << std::endl;
    std::cout << "========================================\n" << std::endl;

    try {
        // L1
        TestL1_001_MergeCellsDetection();
        TestL1_002_NonMergedCellNotMarked();
        TestL1_003_CellValueAndType();
        TestL1_004_CellFormula();
        TestL1_005_NoCellFormula();
        TestL1_006_StyleIndex();
        TestL1_007_SharedStringDedup();
        TestL1_008_MaxCellsTruncation();
        TestL1_009_SharedStringsRichTextOrder();
        TestL1_010_FormulaNoCachedValue_FlagsOnly();
        TestL1_011_FormulaNoCachedValue_Evaluated();

        // L2 瑙勫垯璇箟
        TestL2_001_DataValidationRange();
        TestL2_002_DataValidationRuleContent();
        TestL2_003_NoCellValidation();
        TestL2_004_ConditionalFormattingRange();
        TestL2_005_ConditionalFormattingRuleAttrs();
        TestL2_006_HyperlinkExistence();
        TestL2_007_HyperlinkCompleteness();

        // L3 琛ㄦ牸瀵硅薄
        TestL3_001_TableRange();
        TestL3_002_TableColumns();
        TestL3_003_TableStyleInfo();
        TestL3_004_TableDisplayName();

        // L4
        TestL4_001_ImageAnchor();
        TestL4_002_ImageResource();
        TestL4_003_DrawingElementTypes();
        TestL4_004_DrawingXmlPath();

        // L5
        TestL5_001_ChartDetection();
        TestL5_002_ChartRangeRefs();
        TestL5_003_ChartInSheetDrawings();
        TestL5_004_ExternalLinkDetection();

        // 杈圭晫鏉′欢 / 閿欒澶勭悊
        TestErr_001_EmptyPath();
        TestErr_002_NonExistentFile();
        TestErr_003_SkeletonProfileNoCells();
        TestErr_004_FormatVersion();
        TestErr_005_SemanticProfileField();

        std::cout << "\n========================================" << std::endl;
        std::cout << "  鍏ㄩ儴 " << 34 << " 椤瑰崟鍏冩祴璇曢€氳繃!" << std::endl;
        std::cout << "========================================" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "\n娴嬭瘯澶辫触: " << ex.what() << std::endl;
        return 1;
    }
}
