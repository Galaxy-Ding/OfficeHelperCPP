#include "api/excel_read_options.hpp"
#include "api/office_helper_wrapper.hpp"
#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive_writer.hpp"
#include "test_support/headless_assert.hpp"

#include <algorithm>
#include <chrono>
#include <filesystem>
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

struct PerfMetric {
    std::string name;
    int iterations = 0;
    double avg_ms = 0.0;
    double max_ms = 0.0;
    double threshold_avg_ms = 0.0;
};

std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 16; ++i) {
        std::error_code ec;
        const bool hasCore = std::filesystem::exists(current / "OfficeHelperCpp", ec);
        const bool hasExcel = std::filesystem::exists(current / "test_excel", ec);
        const bool hasWord = std::filesystem::exists(current / "test_word", ec);
        const bool hasPpt = std::filesystem::exists(current / "test_ppt", ec);
        if (!ec && hasCore && hasExcel && hasWord && hasPpt) {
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
    const auto dir = std::filesystem::temp_directory_path() / "OfficeHelperCpp_PerformanceTests";
    std::filesystem::create_directories(dir);
    return dir;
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

std::string ToUtf8(const std::filesystem::path& path) {
    return OfficeHelper::PathCompat::ToUtf8String(path);
}

nlohmann::json ParseJsonOrFail(const std::string& text) {
    OH_REQUIRE(!text.empty());
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    OH_REQUIRE(!root.is_discarded());
    if (root.contains("error") && !root["error"].is_null() &&
        !(root["error"].is_string() && root["error"].get<std::string>().empty())) {
        std::cerr << "JSON error payload: " << root.dump(2) << std::endl;
    }
    OH_REQUIRE(!root.contains("error") || root["error"].is_null() ||
               (root["error"].is_string() && root["error"].get<std::string>().empty()));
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
</Types>)";

    const char* rootRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>)";

    const char* documentRels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>)";

    const char* documentXml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>{{NAME}}</w:t></w:r></w:p>
  </w:body>
</w:document>)";

    return writer.WriteFile("[Content_Types].xml", contentTypes) &&
           writer.WriteFile("_rels/.rels", rootRels) &&
           writer.WriteFile("word/_rels/document.xml.rels", documentRels) &&
           writer.WriteFile("word/document.xml", documentXml) &&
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

template <typename Func>
PerfMetric Benchmark(const std::string& name, int iterations, double thresholdAvgMs, Func&& fn) {
    OH_REQUIRE(iterations > 0);

    double total = 0.0;
    double maxMs = 0.0;
    for (int i = 0; i < iterations; ++i) {
        const auto start = std::chrono::steady_clock::now();
        fn(i);
        const auto end = std::chrono::steady_clock::now();
        const double ms =
            static_cast<double>(std::chrono::duration_cast<std::chrono::milliseconds>(end - start).count());
        total += ms;
        maxMs = (std::max)(maxMs, ms);
    }

    PerfMetric metric;
    metric.name = name;
    metric.iterations = iterations;
    metric.avg_ms = total / static_cast<double>(iterations);
    metric.max_ms = maxMs;
    metric.threshold_avg_ms = thresholdAvgMs;
    OH_REQUIRE(metric.avg_ms <= thresholdAvgMs);
    return metric;
}

PerfMetric BenchmarkExcelRead(const std::filesystem::path& excelPath) {
    OfficeHelper::ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.evaluate_formulas = true;

    return Benchmark("excel_semantic_l1_read", 3, 4000.0, [&](int) {
        const auto root = ParseJsonOrFail(
            OfficeHelper::OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(ToUtf8(excelPath), options)
        );
        OH_REQUIRE(root.contains("workbook"));
    });
}

PerfMetric BenchmarkWordTemplateFill() {
    const auto tempDir = GetTempTestDir() / "word_fill_benchmark";
    if (std::filesystem::exists(tempDir)) {
        std::filesystem::remove_all(tempDir);
    }
    std::filesystem::create_directories(tempDir);

    const auto inputDocx = tempDir / "template.docx";
    const auto imagePath = WriteTinyPng(tempDir / "tiny.png");
    OH_REQUIRE(CreateTemplateDocxForFill(inputDocx));

    const nlohmann::json request = {
        {"replacements", nlohmann::json::array({{{"key", "{{NAME}}"}, {"value", "Benchmark"}, {"scope", "document"}}})}
    };

    return Benchmark("word_template_fill", 5, 2000.0, [&](int i) {
        const auto outputDocx = tempDir / ("filled_" + std::to_string(i) + ".docx");
        std::string reportText;
        OH_REQUIRE(OfficeHelper::OfficeHelperWrapper::FillWordTemplate(
            ToUtf8(inputDocx),
            ToUtf8(outputDocx),
            request.dump(2),
            &reportText
        ));
        const auto report = ParseJsonOrFail(reportText);
        OH_REQUIRE(report.value("ok", false));
    });
}

PerfMetric BenchmarkPptxRead(const std::filesystem::path& pptxPath) {
    return Benchmark("pptx_canonical_read", 3, 6000.0, [&](int) {
        const auto root = ParseJsonOrFail(
            OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(ToUtf8(pptxPath))
        );
        OH_REQUIRE(root.contains("content_slides"));
    });
}

} // namespace

int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    try {
        const auto repoRoot = FindProjectRoot();
        OH_REQUIRE(!repoRoot.empty());

        const auto excelFiles = CollectAssetsRecursive(repoRoot / "test_excel", ".xlsx");
        const auto pptxFiles = CollectAssetsRecursive(repoRoot / "test_ppt", ".pptx");
        OH_REQUIRE(!excelFiles.empty());
        OH_REQUIRE(!pptxFiles.empty());

        std::vector<PerfMetric> metrics;
        metrics.push_back(BenchmarkExcelRead(excelFiles.front()));
        metrics.push_back(BenchmarkWordTemplateFill());
        metrics.push_back(BenchmarkPptxRead(pptxFiles.front()));

        nlohmann::json root = nlohmann::json::object();
        root["suite"] = "performance_smoke";
        root["metrics"] = nlohmann::json::array();
        for (const auto& metric : metrics) {
            root["metrics"].push_back({
                {"name", metric.name},
                {"iterations", metric.iterations},
                {"avg_ms", metric.avg_ms},
                {"max_ms", metric.max_ms},
                {"threshold_avg_ms", metric.threshold_avg_ms}
            });
        }

        std::cout << root.dump(2) << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
