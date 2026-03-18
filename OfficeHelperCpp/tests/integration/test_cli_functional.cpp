#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"
#include "utils/process_runner.hpp"
#include "utils/zip_archive.hpp"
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

std::filesystem::path& ExeDirRef() {
    static std::filesystem::path dir;
    return dir;
}

void SetExeDirFromArg0(const char* arg0) {
    if (arg0 == nullptr || *arg0 == '\0') {
        return;
    }
    try {
        ExeDirRef() = std::filesystem::absolute(std::filesystem::path(arg0)).parent_path();
    } catch (...) {
    }
}

std::filesystem::path FindProjectRootFrom(std::filesystem::path current) {
    for (int i = 0; i < 16; ++i) {
        std::error_code ec;
        const bool hasCore = std::filesystem::exists(current / "OfficeHelperCpp", ec);
        const bool hasWord = std::filesystem::exists(current / "test_word", ec);
        const bool hasPpt = std::filesystem::exists(current / "test_ppt", ec);
        if (!ec && hasCore && hasWord && hasPpt) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return {};
}

std::filesystem::path FindProjectRoot() {
    try {
        const auto cwdRoot = FindProjectRootFrom(std::filesystem::current_path());
        if (!cwdRoot.empty()) {
            return cwdRoot;
        }
    } catch (...) {
    }
    if (!ExeDirRef().empty()) {
        return FindProjectRootFrom(ExeDirRef());
    }
    return {};
}

std::filesystem::path GetTempTestDir() {
    const auto dir = std::filesystem::temp_directory_path() / "OfficeHelperCpp_CliFunctionalTests";
    std::filesystem::create_directories(dir);
    return dir;
}

std::filesystem::path GetDemoExePath() {
    const auto path = ExeDirRef() / "OfficeHelperCppDemo.exe";
    OH_REQUIRE(std::filesystem::exists(path));
    return path;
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
        if (!entry.is_regular_file()) {
            continue;
        }
        if (entry.path().extension() == extension) {
            files.push_back(entry.path());
        }
    }
    std::sort(files.begin(), files.end(), [](const std::filesystem::path& lhs, const std::filesystem::path& rhs) {
        std::error_code ec1;
        std::error_code ec2;
        const auto s1 = std::filesystem::file_size(lhs, ec1);
        const auto s2 = std::filesystem::file_size(rhs, ec2);
        if (ec1 || ec2 || s1 == s2) {
            return lhs.wstring() < rhs.wstring();
        }
        return s1 < s2;
    });
    return files;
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

nlohmann::json ReadJsonFile(const std::filesystem::path& path) {
    std::ifstream ifs(path, std::ios::in | std::ios::binary);
    OH_REQUIRE(ifs.is_open());
    const std::string text((std::istreambuf_iterator<char>(ifs)), std::istreambuf_iterator<char>());
    OH_REQUIRE(!text.empty());
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    return root;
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
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>)";

    const char* documentXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>{{DOC_NAME}}</w:t></w:r></w:p>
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

std::filesystem::path WriteTinyPng(const std::filesystem::path& outputPath) {
    const std::string pngB64 =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO5p7uUAAAAASUVORK5CYII=";
    const std::vector<uint8_t> pngBytes = OfficeHelper::Base64::Decode(pngB64);
    OH_REQUIRE(!pngBytes.empty());
    OH_REQUIRE(OfficeHelper::FileIO::WriteAllBytes(outputPath.string(), pngBytes));
    return outputPath;
}

OfficeHelper::ProcessRunResult RunDemo(
    const std::vector<std::string>& args,
    const std::filesystem::path& workDir,
    const std::filesystem::path& logDir
) {
    std::filesystem::create_directories(logDir);
    OfficeHelper::ProcessRunResult result;
    std::string error;
    const bool started = OfficeHelper::RunProcessToFiles(
        GetDemoExePath(),
        args,
        workDir,
        logDir / "stdout.txt",
        logDir / "stderr.txt",
        120000,
        result,
        &error
    );
    OH_REQUIRE(started);
    OH_REQUIRE(error.empty());
    return result;
}

void TestCliFillWordTemplateSuccess() {
    std::cout << "[CLI-FUNC-001] fill-word-template success path..." << std::endl;

    const auto repoRoot = FindProjectRoot();
    OH_REQUIRE(!repoRoot.empty());

    const auto tempDir = GetTempTestDir() / "fill_word_template";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    const auto inputDocx = tempDir / "template.docx";
    const auto outputDocx = tempDir / "filled.docx";
    const auto requestJsonPath = tempDir / "request.json";
    const auto reportJsonPath = tempDir / "report.json";
    const auto imagePath = WriteTinyPng(tempDir / "tiny.png");

    OH_REQUIRE(CreateTemplateDocxForFill(inputDocx));

    const nlohmann::json request = {
        {"options", {{"include_headers", true}, {"include_footers", true}}},
        {"replacements", nlohmann::json::array({
            {{"key", "{{DOC_NAME}}"}, {"value", "CLI Ready"}, {"scope", "document"}},
            {{"key", "{{HDR_TITLE}}"}, {"value", "Header Ready"}, {"scope", "header"}},
            {{"key", "{{FTR_NOTE}}"}, {"value", "Footer Ready"}, {"scope", "footer"}}
        })},
        {"images", nlohmann::json::array({
            {{"placeholder", "{{IMG_PLACEHOLDER}}"}, {"image_path", imagePath.string()}, {"scope", "document"}}
        })},
        {"bookmarks", nlohmann::json::array({
            {{"name", "BM_CLI"}, {"anchor_text", "BookmarkAnchor"}, {"scope", "document"}, {"placement", "around"}}
        })}
    };
    OH_REQUIRE(WriteTextFile(requestJsonPath, request.dump(2)));

    const auto result = RunDemo(
        {
            "--mode", "fill-word-template",
            "--input", ToUtf8(inputDocx),
            "--output", ToUtf8(outputDocx),
            "--config", ToUtf8(requestJsonPath),
            "--report", ToUtf8(reportJsonPath)
        },
        repoRoot,
        tempDir / "logs"
    );

    OH_REQUIRE(result.exit_code == 0);
    OH_REQUIRE(std::filesystem::exists(outputDocx));
    OH_REQUIRE(std::filesystem::exists(reportJsonPath));

    const nlohmann::json report = ReadJsonFile(reportJsonPath);
    OH_REQUIRE(report.value("ok", false));
    OH_REQUIRE(report.value("image_insert_count", 0) == 1);
    OH_REQUIRE(report.value("bookmark_insert_count", 0) == 1);
    OH_REQUIRE(report.value("processed_headers", false));
    OH_REQUIRE(report.value("processed_footers", false));

    OfficeHelper::ZipArchive archive;
    OH_REQUIRE(archive.Open(ToUtf8(outputDocx)));
    const std::string documentXml = archive.ReadFile("word/document.xml");
    const std::string headerXml = archive.ReadFile("word/header1.xml");
    const std::string footerXml = archive.ReadFile("word/footer1.xml");
    OH_REQUIRE(documentXml.find("CLI Ready") != std::string::npos);
    OH_REQUIRE(documentXml.find("BM_CLI") != std::string::npos);
    OH_REQUIRE(documentXml.find("{{IMG_PLACEHOLDER}}") == std::string::npos);
    OH_REQUIRE(headerXml.find("Header Ready") != std::string::npos);
    OH_REQUIRE(footerXml.find("Footer Ready") != std::string::npos);
}

void TestCliRenderPptxFailurePreservesArtifacts() {
    std::cout << "[CLI-FUNC-002] render-pptx failure diagnostics..." << std::endl;

    const auto repoRoot = FindProjectRoot();
    OH_REQUIRE(!repoRoot.empty());

    const auto pptxFiles = CollectAssetsRecursive(repoRoot / "test_ppt", ".pptx");
    OH_REQUIRE(!pptxFiles.empty());

    const auto tempDir = GetTempTestDir() / "render_pptx_failure";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    const auto outputDir = tempDir / "render_output";
    const auto artifactsDir = tempDir / "artifacts";
    const auto logDir = tempDir / "logs";

    const auto result = RunDemo(
        {
            "--mode", "render-pptx",
            "--input", ToUtf8(pptxFiles.front()),
            "--output", ToUtf8(outputDir),
            "--soffice", "X:\\__officehelper__\\missing\\soffice.com",
            "--artifacts-dir", ToUtf8(artifactsDir)
        },
        repoRoot,
        logDir
    );

    OH_REQUIRE(result.exit_code != 0);
    OH_REQUIRE(std::filesystem::exists(artifactsDir / "run_meta.json"));
    OH_REQUIRE(std::filesystem::exists(artifactsDir / "stdout.txt"));
    OH_REQUIRE(std::filesystem::exists(artifactsDir / "stderr.txt"));
    OH_REQUIRE(std::filesystem::exists(outputDir / "render_report.json"));

    const nlohmann::json runMeta = ReadJsonFile(artifactsDir / "run_meta.json");
    OH_REQUIRE(runMeta.value("exit_code", 0) != 0);
    OH_REQUIRE(runMeta.contains("options"));
    OH_REQUIRE(runMeta["options"].value("mode", "") == "render-pptx");

    const nlohmann::json renderReport = ReadJsonFile(outputDir / "render_report.json");
    OH_REQUIRE(renderReport.value("status", "") == "error");
    const std::string errorCode = renderReport.value("error_code", "");
    OH_REQUIRE(errorCode == "soffice_not_found" || errorCode == "process_start_failed");
}

} // namespace

int main(int argc, char** argv) {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    if (argc > 0) {
        SetExeDirFromArg0(argv[0]);
    }

    try {
        TestCliFillWordTemplateSuccess();
        TestCliRenderPptxFailurePreservesArtifacts();
        std::cout << "All CLI functional tests passed.\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
