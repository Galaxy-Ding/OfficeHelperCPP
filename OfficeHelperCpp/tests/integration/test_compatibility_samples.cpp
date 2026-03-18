#include "api/office_helper_wrapper.hpp"
#include "utils/path_compat.hpp"
#include "test_support/headless_assert.hpp"

#include <algorithm>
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

std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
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

std::vector<std::filesystem::path> CollectAssets(
    const std::filesystem::path& dir,
    const std::string& extension,
    bool recursive
) {
    std::vector<std::filesystem::path> files;
    if (!std::filesystem::exists(dir)) {
        return files;
    }
    if (recursive) {
        for (const auto& entry : std::filesystem::recursive_directory_iterator(dir)) {
            if (entry.is_regular_file() && entry.path().extension() == extension) {
                files.push_back(entry.path());
            }
        }
    } else {
        for (const auto& entry : std::filesystem::directory_iterator(dir)) {
            if (entry.is_regular_file() && entry.path().extension() == extension) {
                files.push_back(entry.path());
            }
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
    OH_REQUIRE(!root.contains("error"));
    return root;
}

void TestWordAssetCompatibilityBatch() {
    std::cout << "[COMPAT-001] Word asset batch compatibility..." << std::endl;

    const auto repoRoot = FindProjectRoot();
    OH_REQUIRE(!repoRoot.empty());

    const auto files = CollectAssets(repoRoot / "test_word", ".docx", false);
    OH_REQUIRE(files.size() >= 2);

    int checked = 0;
    for (const auto& file : files) {
        const nlohmann::json root = ParseJsonOrFail(
            OfficeHelper::OfficeHelperWrapper::AnalyzeWordToCanonicalJson(ToUtf8(file))
        );
        OH_REQUIRE(root.value("format_version", "") == "docx_roundtrip_v1");
        OH_REQUIRE(root.contains("document"));
        ++checked;
    }

    std::cout << "  checked Word files: " << checked << std::endl;
}

void TestPptxAssetCompatibilityBatch() {
    std::cout << "[COMPAT-002] PPTX asset batch compatibility..." << std::endl;

    const auto repoRoot = FindProjectRoot();
    OH_REQUIRE(!repoRoot.empty());

    auto files = CollectAssets(repoRoot / "test_ppt", ".pptx", true);
    OH_REQUIRE(files.size() >= 5);
    if (files.size() > 8) {
        files.resize(8);
    }

    int checked = 0;
    for (const auto& file : files) {
        const nlohmann::json root = ParseJsonOrFail(
            OfficeHelper::OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(ToUtf8(file))
        );
        OH_REQUIRE(root.contains("content_slides"));
        OH_REQUIRE(root["content_slides"].is_array());
        ++checked;
    }

    std::cout << "  checked PPTX files: " << checked << std::endl;
}

} // namespace

int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    try {
        TestWordAssetCompatibilityBatch();
        TestPptxAssetCompatibilityBatch();
        std::cout << "All compatibility sample tests passed.\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
