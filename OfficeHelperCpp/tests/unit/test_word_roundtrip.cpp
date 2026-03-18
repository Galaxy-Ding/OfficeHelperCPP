#include "api/office_helper_wrapper.hpp"
#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"
#include "test_support/headless_assert.hpp"

#include <algorithm>
#include <cassert>
#include <filesystem>
#include <iostream>
#include <nlohmann/json.hpp>
#include <string>
#include <vector>

using namespace OfficeHelper;

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_WordRoundTripTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 10; ++i) {
        if (std::filesystem::exists(current / "test_word") &&
            std::filesystem::exists(current / "OfficeHelperCpp")) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return std::filesystem::path();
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

static std::filesystem::path GetFirstWordAssetAsciiCopy() {
    const std::filesystem::path root = FindProjectRoot();
    assert(!root.empty());

    const auto assets = CollectAssets(root / "test_word", ".docx");
    assert(!assets.empty());

    const std::filesystem::path outDir = GetTempTestDir() / "assets_ascii";
    if (std::filesystem::exists(outDir)) {
        std::filesystem::remove_all(outDir);
    }
    std::filesystem::create_directories(outDir);

    const std::filesystem::path target = outDir / "word_asset_1.docx";
    std::filesystem::copy_file(assets.front(), target, std::filesystem::copy_options::overwrite_existing);
    return target;
}

static std::filesystem::path GetFirstWordAssetOriginalPath() {
    const std::filesystem::path root = FindProjectRoot();
    assert(!root.empty());

    const auto assets = CollectAssets(root / "test_word", ".docx");
    assert(!assets.empty());
    return assets.front();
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

static bool CreateTemplateDocxForFill(const std::filesystem::path& outputPath) {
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
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>)";

    const char* documentXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:b/></w:rPr><w:t>{{DOC</w:t></w:r>
      <w:r><w:rPr><w:i/></w:rPr><w:t>_NAME}}</w:t></w:r>
    </w:p>
    <w:p><w:r><w:t>{{IMG_PLACEHOLDER}}</w:t></w:r></w:p>
    <w:p><w:r><w:t>BookmarkAnchor</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference r:id="rId2"/>
      <w:footerReference r:id="rId3"/>
    </w:sectPr>
  </w:body>
</w:document>)";

    const char* documentRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>)";

    const char* headerXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>{{HDR_TITLE}}</w:t></w:r></w:p>
</w:hdr>)";

    const char* footerXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>{{FTR_NOTE}}</w:t></w:r></w:p>
</w:ftr>)";

    return writer.WriteFile("[Content_Types].xml", contentTypes) &&
           writer.WriteFile("_rels/.rels", rootRels) &&
           writer.WriteFile("word/document.xml", documentXml) &&
           writer.WriteFile("word/_rels/document.xml.rels", documentRels) &&
           writer.WriteFile("word/header1.xml", headerXml) &&
           writer.WriteFile("word/footer1.xml", footerXml) &&
           writer.Close();
}

static std::filesystem::path WriteTinyPng(const std::filesystem::path& outputPath) {
    const std::string pngB64 =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO5p7uUAAAAASUVORK5CYII=";
    const std::vector<uint8_t> pngBytes = Base64::Decode(pngB64);
    assert(!pngBytes.empty());
    assert(FileIO::WriteAllBytes(outputPath.string(), pngBytes));
    return outputPath;
}

static void TestDocxRoundTripExactBytes() {
    std::cout << "=== Word Round-Trip (Exact Bytes) ===" << std::endl;

    const std::filesystem::path inputDocx = GetFirstWordAssetAsciiCopy();
    assert(std::filesystem::exists(inputDocx));

    const std::string jsonText = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(inputDocx.string());
    const nlohmann::json root = ParseJsonOrFail(jsonText);

    assert(root.value("format_version", "") == "docx_roundtrip_v1");
    assert(root.contains("package"));
    assert(root["package"].contains("docx_bytes_base64"));
    assert(root["package"]["docx_bytes_base64"].is_string());

    const std::filesystem::path outDocx = GetTempTestDir() / "roundtrip_exact.docx";
    if (std::filesystem::exists(outDocx)) {
        std::filesystem::remove(outDocx);
    }

    const bool ok = OfficeHelperWrapper::WriteWordFromJson(jsonText, outDocx.string());
    assert(ok);
    assert(std::filesystem::exists(outDocx));

    std::vector<uint8_t> inBytes;
    std::vector<uint8_t> outBytes;
    assert(FileIO::ReadAllBytes(inputDocx.string(), inBytes));
    assert(FileIO::ReadAllBytes(outDocx.string(), outBytes));
    assert(!inBytes.empty());
    assert(inBytes == outBytes);

    std::cout << "  OK: byte-identical restore\n";
}

static void TestDocxUnicodePathRead() {
    std::cout << "=== Word Read (Unicode Path) ===" << std::endl;

    const std::filesystem::path inputDocx = GetFirstWordAssetOriginalPath();
    assert(std::filesystem::exists(inputDocx));

    const std::string jsonText = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(inputDocx.string());
    const nlohmann::json root = ParseJsonOrFail(jsonText);

    assert(root.value("format_version", "") == "docx_roundtrip_v1");
    std::cout << "  OK: read succeeded\n";
}

static void TestDocxRoundTripWithOperationPatch() {
    std::cout << "=== Word Round-Trip (Apply Operation) ===" << std::endl;

    const std::filesystem::path inputDocx = GetFirstWordAssetAsciiCopy();
    assert(std::filesystem::exists(inputDocx));

    const std::string jsonText = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(inputDocx.string());
    nlohmann::json root = ParseJsonOrFail(jsonText);

    const int beforeImages = root.contains("semantic") && root["semantic"].contains("images") && root["semantic"]["images"].is_array()
                                 ? static_cast<int>(root["semantic"]["images"].size())
                                 : 0;

    const std::filesystem::path tmpImg = GetTempTestDir() / "tiny.png";
    {
        // 1x1 PNG
        const std::string pngB64 =
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO5p7uUAAAAASUVORK5CYII=";
        const std::vector<uint8_t> pngBytes = Base64::Decode(pngB64);
        assert(!pngBytes.empty());
        assert(FileIO::WriteAllBytes(tmpImg.string(), pngBytes));
        assert(std::filesystem::exists(tmpImg));
    }

    root["operations"] = nlohmann::json::array({
        {
            {"type", "set_paragraph_text"},
            {"paragraph_index", 1},
            {"text", "Hello {{IMG_1}} world"}
        },
        {
            {"type", "replace_text"},
            {"paragraph_index", 1},
            {"find", "world"},
            {"replace", "codex"},
            {"replace_all", false}
        },
        {
            {"type", "insert_image"},
            {"placeholder_text", "{{IMG_1}}"},
            {"remove_placeholder", true},
            {"image_path", tmpImg.string()},
            {"width_emu", 1905000},
            {"height_emu", 1143000}
        },
        {
            {"type", "set_table_cell_text"},
            {"table_index", 1},
            {"row_index", 1},
            {"col_index", 1},
            {"text", "X_TABLE"}
        }
    });

    const std::filesystem::path outDocx = GetTempTestDir() / "roundtrip_patched.docx";
    if (std::filesystem::exists(outDocx)) {
        std::filesystem::remove(outDocx);
    }

    const bool ok = OfficeHelperWrapper::WriteWordFromJson(root.dump(2), outDocx.string());
    assert(ok);
    assert(std::filesystem::exists(outDocx));

    ZipArchive archive;
    assert(archive.Open(outDocx.string()));
    const std::string documentXml = archive.ReadFile("word/document.xml");
    assert(!documentXml.empty());
    assert(documentXml.find("Hello ") != std::string::npos);
    assert(documentXml.find("codex") != std::string::npos);
    assert(documentXml.find("{{IMG_1}}") == std::string::npos);
    assert(documentXml.find("wp:inline") != std::string::npos);

    const std::string relsXml = archive.ReadFile("word/_rels/document.xml.rels");
    assert(!relsXml.empty());
    assert(relsXml.find("relationships/image") != std::string::npos);

    // Re-analyze to verify semantic projections.
    const std::string jsonAfter = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(outDocx.string());
    const nlohmann::json after = ParseJsonOrFail(jsonAfter);
    assert(after.contains("semantic"));
    assert(after["semantic"].contains("images") && after["semantic"]["images"].is_array());
    assert(static_cast<int>(after["semantic"]["images"].size()) == beforeImages + 1);

    assert(after["semantic"].contains("tables") && after["semantic"]["tables"].is_array());
    assert(!after["semantic"]["tables"].empty());
    const nlohmann::json cells = after["semantic"]["tables"][0].value("cells", nlohmann::json::array());
    bool foundCell = false;
    for (const auto& cell : cells) {
        if (!cell.is_object()) {
            continue;
        }
        if (cell.value("row_index", 0) == 1 && cell.value("col_index", 0) == 1) {
            const std::string text = cell.value("text", "");
            assert(text.find("X_TABLE") != std::string::npos);
            foundCell = true;
            break;
        }
    }
    assert(foundCell);

    std::cout << "  OK: patch op applied\n";
}

static void TestFillWordTemplateCoversHeaderFooterImageAndBookmarkReport() {
    std::cout << "=== Word Template Fill (Task 5) ===" << std::endl;

    const std::filesystem::path tempDir = GetTempTestDir() / "template_fill";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    const std::filesystem::path inputDocx = tempDir / "template.docx";
    const std::filesystem::path outputDocx = tempDir / "filled.docx";
    const std::filesystem::path imagePath = WriteTinyPng(tempDir / "tiny.png");
    assert(CreateTemplateDocxForFill(inputDocx));

    nlohmann::json request = {
        {"options", {
            {"include_headers", true},
            {"include_footers", true}
        }},
        {"replacements", nlohmann::json::array({
            {
                {"key", "{{DOC_NAME}}"},
                {"value", "ACME"},
                {"scope", "document"}
            },
            {
                {"key", "{{HDR_TITLE}}"},
                {"value", "Header Ready"},
                {"scope", "header"}
            },
            {
                {"key", "{{FTR_NOTE}}"},
                {"value", "Footer Ready"},
                {"scope", "footer"}
            }
        })},
        {"images", nlohmann::json::array({
            {
                {"placeholder", "{{IMG_PLACEHOLDER}}"},
                {"image_path", imagePath.string()},
                {"scope", "document"},
                {"width_emu", 1905000},
                {"height_emu", 1143000}
            }
        })},
        {"bookmarks", nlohmann::json::array({
            {
                {"name", "BM_REPORT"},
                {"anchor_text", "BookmarkAnchor"},
                {"scope", "document"},
                {"placement", "around"}
            }
        })}
    };

    std::string reportJson;
    const bool ok = OfficeHelperWrapper::FillWordTemplate(
        inputDocx.string(),
        outputDocx.string(),
        request.dump(2),
        &reportJson
    );
    assert(ok);
    assert(std::filesystem::exists(outputDocx));

    const nlohmann::json report = nlohmann::json::parse(reportJson, nullptr, false);
    assert(!report.is_discarded());
    assert(report.is_object());
    assert(!report.contains("error") || report["error"].is_null() || report.value("error", std::string{}).empty());
    assert(report.value("ok", false));
    assert(report.value("processed_headers", false));
    assert(report.value("processed_footers", false));
    assert(report.value("processed_part_count", 0) == 3);
    assert(report.value("text_replacement_count", 0) == 3);
    assert(report.value("image_insert_count", 0) == 1);
    assert(report.value("bookmark_insert_count", 0) == 1);
    assert(report.contains("unresolved_placeholders"));
    assert(report["unresolved_placeholders"].is_array());
    assert(report["unresolved_placeholders"].empty());
    assert(report.contains("bookmark_reports"));
    assert(report["bookmark_reports"].is_array());
    assert(report["bookmark_reports"].size() == 1);
    assert(report["bookmark_reports"][0].value("name", "") == "BM_REPORT");
    assert(report["bookmark_reports"][0].value("part_path", "") == "word/document.xml");

    ZipArchive archive;
    assert(archive.Open(outputDocx.string()));

    const std::string documentXml = archive.ReadFile("word/document.xml");
    const std::string headerXml = archive.ReadFile("word/header1.xml");
    const std::string footerXml = archive.ReadFile("word/footer1.xml");
    const std::string relsXml = archive.ReadFile("word/_rels/document.xml.rels");
    const std::string contentTypesXml = archive.ReadFile("[Content_Types].xml");

    assert(!documentXml.empty());
    assert(!headerXml.empty());
    assert(!footerXml.empty());
    assert(!relsXml.empty());
    assert(!contentTypesXml.empty());

    assert(documentXml.find("ACME") != std::string::npos);
    assert(documentXml.find("{{DOC_NAME}}") == std::string::npos);
    assert(documentXml.find("{{IMG_PLACEHOLDER}}") == std::string::npos);
    assert(documentXml.find("BookmarkAnchor") != std::string::npos);
    assert(documentXml.find("bookmarkStart") != std::string::npos);
    assert(documentXml.find("bookmarkEnd") != std::string::npos);
    assert(documentXml.find("BM_REPORT") != std::string::npos);
    assert(documentXml.find("wp:inline") != std::string::npos);
    assert(documentXml.find("<w:b/>") != std::string::npos);

    assert(headerXml.find("Header Ready") != std::string::npos);
    assert(headerXml.find("{{HDR_TITLE}}") == std::string::npos);
    assert(footerXml.find("Footer Ready") != std::string::npos);
    assert(footerXml.find("{{FTR_NOTE}}") == std::string::npos);

    assert(relsXml.find("relationships/image") != std::string::npos);
    assert(contentTypesXml.find("Extension=\"png\"") != std::string::npos);
    assert(archive.FileExists("word/media/image1.png"));

    std::cout << "  OK: configurable template fill covered document/header/footer/image/bookmark\n";
}

#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    try {
        TestDocxUnicodePathRead();
        TestDocxRoundTripExactBytes();
        TestDocxRoundTripWithOperationPatch();
        TestFillWordTemplateCoversHeaderFooterImageAndBookmarkReport();
        std::cout << "\nAll Word round-trip tests passed.\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif
