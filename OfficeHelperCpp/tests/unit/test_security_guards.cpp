#include "api/office_helper_wrapper.hpp"
#include "api/pptx_renderer.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive_writer.hpp"
#include "test_support/headless_assert.hpp"

#include <algorithm>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <stdexcept>
#include <string>
#include <vector>

namespace {

void Require(bool cond, const char* expr, const char* file, int line) {
    if (cond) {
        return;
    }
    std::ostringstream oss;
    oss << "REQUIRE failed: " << expr << " (" << file << ":" << line << ")";
    throw std::runtime_error(oss.str());
}

#define OH_REQUIRE(x) Require((x), #x, __FILE__, __LINE__)

std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 16; ++i) {
        std::error_code ec;
        const bool hasCore = std::filesystem::exists(current / "OfficeHelperCpp", ec);
        const bool hasPpt = std::filesystem::exists(current / "test_ppt", ec);
        if (!ec && hasCore && hasPpt) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return {};
}

std::filesystem::path GetTempTestDir() {
    const auto dir = std::filesystem::temp_directory_path() / "OfficeHelperCpp_SecurityTests";
    std::filesystem::create_directories(dir);
    return dir;
}

bool WriteTextFile(const std::filesystem::path& path, const std::string& text) {
    std::filesystem::create_directories(path.parent_path());
    std::ofstream ofs(path, std::ios::out | std::ios::trunc | std::ios::binary);
    if (!ofs.is_open()) {
        return false;
    }
    ofs.write(text.data(), static_cast<std::streamsize>(text.size()));
    return ofs.good();
}

std::string ToUtf8(const std::filesystem::path& path) {
    return OfficeHelper::PathCompat::ToUtf8String(path);
}

std::vector<std::filesystem::path> CollectAssetsRecursive(
    const std::filesystem::path& dir,
    const std::string& extension
) {
    std::vector<std::filesystem::path> files;
    if (!std::filesystem::exists(dir)) {
        return files;
    }
    for (const auto& entry : std::filesystem::recursive_directory_iterator(dir)) {
        if (entry.is_regular_file() && entry.path().extension() == extension) {
            files.push_back(entry.path());
        }
    }
    std::sort(files.begin(), files.end(), [](const std::filesystem::path& lhs, const std::filesystem::path& rhs) {
        return lhs.wstring() < rhs.wstring();
    });
    return files;
}

bool CreateTemplateDocxForFill(const std::filesystem::path& outputPath) {
    OfficeHelper::ZipArchiveWriter writer;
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
    <w:p><w:r><w:t>Anchor</w:t></w:r></w:p>
  </w:body>
</w:document>)";

    return writer.WriteFile("[Content_Types].xml", contentTypes) &&
           writer.WriteFile("_rels/.rels", rootRels) &&
           writer.WriteFile("word/document.xml", documentXml) &&
           writer.Close();
}

void TestExcelJsonSidecarRejectsAbsolutePath() {
    std::cout << "[SEC-001] Excel sidecar absolute path rejection..." << std::endl;

    const auto tempDir = GetTempTestDir() / "excel_sidecar_absolute";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir / "sidecar");

    const nlohmann::json root = {
        {"formatVersion", "0.1.0"},
        {"package", {
            {"storage", {{"mode", "sidecar"}, {"sidecarDir", "sidecar"}}},
            {"parts", nlohmann::json::array({
                {
                    {"path", "[Content_Types].xml"},
                    {"storage", {{"sidecarPath", "C:/Windows/win.ini"}}}
                }
            })}
        }}
    };

    const auto jsonPath = tempDir / "payload.json";
    const auto outPath = tempDir / "out.xlsx";
    OH_REQUIRE(WriteTextFile(jsonPath, root.dump(2)));
    OH_REQUIRE(!OfficeHelper::OfficeHelperWrapper::WriteExcelFromJsonFile(ToUtf8(jsonPath), ToUtf8(outPath)));
}

void TestExcelJsonSidecarNeutralizesTraversal() {
    std::cout << "[SEC-002] Excel sidecar traversal neutralization..." << std::endl;

    const auto tempDir = GetTempTestDir() / "excel_sidecar_traversal";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir / "sidecar");

    std::ofstream outside(tempDir / "escape.bin", std::ios::out | std::ios::trunc | std::ios::binary);
    outside << "outside";
    outside.close();

    const nlohmann::json root = {
        {"formatVersion", "0.1.0"},
        {"package", {
            {"storage", {{"mode", "sidecar"}, {"sidecarDir", "sidecar"}}},
            {"parts", nlohmann::json::array({
                {
                    {"path", "[Content_Types].xml"},
                    {"storage", {{"sidecarPath", "../escape.bin"}}}
                }
            })}
        }}
    };

    const auto jsonPath = tempDir / "payload.json";
    const auto outPath = tempDir / "out.xlsx";
    OH_REQUIRE(WriteTextFile(jsonPath, root.dump(2)));
    OH_REQUIRE(!OfficeHelper::OfficeHelperWrapper::WriteExcelFromJsonFile(ToUtf8(jsonPath), ToUtf8(outPath)));
}

void TestPptxRendererUnsupportedEngineProducesReport() {
    std::cout << "[SEC-003] PPTX renderer unsupported engine report..." << std::endl;

    const auto repoRoot = FindProjectRoot();
    OH_REQUIRE(!repoRoot.empty());
    const auto pptxFiles = CollectAssetsRecursive(repoRoot / "test_ppt", ".pptx");
    OH_REQUIRE(!pptxFiles.empty());

    const auto outDir = GetTempTestDir() / "pptx_unsupported_engine";
    if (std::filesystem::exists(outDir)) {
        std::filesystem::remove_all(outDir);
    }

    OfficeHelper::PptxRenderOptions opt;
    opt.engine = "unsupported-engine";

    std::string reportText;
    OH_REQUIRE(!OfficeHelper::PptxRenderer::RenderToDirectory(
        ToUtf8(pptxFiles.front()),
        ToUtf8(outDir),
        opt,
        &reportText
    ));

    const nlohmann::json report = nlohmann::json::parse(reportText, nullptr, false);
    OH_REQUIRE(!report.is_discarded());
    OH_REQUIRE(report.value("status", "") == "error");
    OH_REQUIRE(report.value("error_code", "") == "unsupported_engine");
    OH_REQUIRE(std::filesystem::exists(outDir / "render_report.json"));
}

void TestPptxRendererMissingInputRejected() {
    std::cout << "[SEC-004] PPTX renderer missing input rejection..." << std::endl;

    std::string reportText;
    OH_REQUIRE(!OfficeHelper::PptxRenderer::RenderToDirectory(
        "X:/__officehelper__/missing_input.pptx",
        ToUtf8(GetTempTestDir() / "pptx_missing_input"),
        OfficeHelper::PptxRenderOptions(),
        &reportText
    ));

    const nlohmann::json report = nlohmann::json::parse(reportText, nullptr, false);
    OH_REQUIRE(!report.is_discarded());
    OH_REQUIRE(report.value("error_code", "") == "input_not_found");
}

void TestWordTemplateRejectsEmptyRequest() {
    std::cout << "[SEC-005] Word template empty request rejection..." << std::endl;

    const auto tempDir = GetTempTestDir() / "word_empty_request";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    const auto inputDocx = tempDir / "template.docx";
    const auto outputDocx = tempDir / "filled.docx";
    OH_REQUIRE(CreateTemplateDocxForFill(inputDocx));

    std::string reportText;
    OH_REQUIRE(!OfficeHelper::OfficeHelperWrapper::FillWordTemplate(
        ToUtf8(inputDocx),
        ToUtf8(outputDocx),
        "{}",
        &reportText
    ));

    const nlohmann::json report = nlohmann::json::parse(reportText, nullptr, false);
    OH_REQUIRE(!report.is_discarded());
    OH_REQUIRE(report.value("ok", true) == false);
    OH_REQUIRE(report.value("error", std::string{}) == "request JSON does not contain any replacements, images, or bookmarks");
}

} // namespace

int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    try {
        TestExcelJsonSidecarRejectsAbsolutePath();
        TestExcelJsonSidecarNeutralizesTraversal();
        TestPptxRendererUnsupportedEngineProducesReport();
        TestPptxRendererMissingInputRejected();
        TestWordTemplateRejectsEmptyRequest();
        std::cout << "All security guard tests passed.\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
