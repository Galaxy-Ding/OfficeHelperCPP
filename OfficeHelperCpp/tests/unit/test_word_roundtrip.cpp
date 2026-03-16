#include "api/office_helper_wrapper.hpp"
#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/zip_archive.hpp"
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

#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    try {
        TestDocxUnicodePathRead();
        TestDocxRoundTripExactBytes();
        TestDocxRoundTripWithOperationPatch();
        std::cout << "\nAll Word round-trip tests passed.\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif
