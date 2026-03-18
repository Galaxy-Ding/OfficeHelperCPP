#include "api/office_helper_wrapper.hpp"
#include "api/pptx_renderer.hpp"
#include "utils/file_io.hpp"

#include <algorithm>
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

static std::filesystem::path GetTempTestDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_PptxRoundtripTests";
    std::filesystem::create_directories(dir);
    return dir;
}

static std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 16; ++i) {
        std::error_code ec;
        const bool hasPpt = std::filesystem::exists(current / "test_ppt", ec);
        const bool hasCore = std::filesystem::exists(current / "OfficeHelperCpp", ec);
        if (!ec && hasPpt && hasCore) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return {};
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

    // Keep tests fast/deterministic: choose smallest file first.
    std::sort(files.begin(), files.end(), [](const std::filesystem::path& lhs, const std::filesystem::path& rhs) {
        std::error_code ec1;
        std::error_code ec2;
        const auto s1 = std::filesystem::file_size(lhs, ec1);
        const auto s2 = std::filesystem::file_size(rhs, ec2);
        if (ec1 || ec2) {
            return lhs.filename().string() < rhs.filename().string();
        }
        if (s1 != s2) {
            return s1 < s2;
        }
        return lhs.filename().string() < rhs.filename().string();
    });
    return files;
}

static std::filesystem::path GetFirstPptxAssetAsciiCopy() {
    const std::filesystem::path root = FindProjectRoot();
    OH_REQUIRE(!root.empty());

    const auto assets = CollectAssets(root / "test_ppt", ".pptx");
    OH_REQUIRE(!assets.empty());

    const std::filesystem::path outDir = GetTempTestDir() / "assets_ascii";
    if (std::filesystem::exists(outDir)) {
        std::filesystem::remove_all(outDir);
    }
    std::filesystem::create_directories(outDir);

    const std::filesystem::path target = outDir / "ppt_asset_1.pptx";
    std::filesystem::copy_file(assets.front(), target, std::filesystem::copy_options::overwrite_existing);
    return target;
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

static std::string TextRunSig(const nlohmann::json& run) {
    if (!run.is_object()) {
        return "";
    }
    // Roundtrip currently validates "content" first. Font and styling fields are known
    // to be implementation-dependent across OpenXML writeback, and are validated by
    // dedicated read tests rather than strict PPTX->JSON->PPTX equality here.
    return run.value("content", "");
}

static std::string ShapeSemanticSig(const nlohmann::json& shape) {
    if (!shape.is_object()) {
        return "";
    }
    const std::string typeRaw = shape.value("type", "");
    const std::string specialTypeRaw = shape.value("special_type", "");
    const int hasText = shape.value("hastext", 0);

    std::vector<std::string> textRuns;
    if (shape.contains("text") && shape["text"].is_array()) {
        for (const auto& run : shape["text"]) {
            const std::string sig = TextRunSig(run);
            if (!sig.empty()) {
                textRuns.push_back(sig);
            }
        }
    }

    const bool isTextContainer = (hasText != 0 && !textRuns.empty());

    // Table semantics: cell text content only (for now).
    std::vector<std::string> tableCells;
    if (shape.contains("table") && shape["table"].is_object()) {
        const auto& table = shape["table"];
        if (table.contains("cells") && table["cells"].is_array()) {
            for (const auto& cell : table["cells"]) {
                if (!cell.is_object()) continue;
                const int r = cell.value("row_index", -1);
                const int c = cell.value("col_index", -1);
                const std::string t = cell.value("text", "");
                std::ostringstream oss;
                oss << r << "," << c << ":" << t;
                tableCells.push_back(oss.str());
            }
        }
    }

    std::sort(textRuns.begin(), textRuns.end());
    std::sort(tableCells.begin(), tableCells.end());

    // Normalize known writer/reader differences:
    // - some text boxes may roundtrip as autoshapes (e.g. rectangle) while preserving the text.
    const std::string typeNorm = isTextContainer ? "text_container" : typeRaw;
    const std::string specialNorm = isTextContainer ? "" : specialTypeRaw;

    std::ostringstream oss;
    oss << "type=" << typeNorm << "|special=" << specialNorm << "|hastext=" << hasText;
    if (!textRuns.empty()) {
        oss << "|text=";
        for (size_t i = 0; i < textRuns.size(); ++i) {
            if (i) oss << "||";
            oss << textRuns[i];
        }
    }
    if (!tableCells.empty()) {
        oss << "|table=";
        for (size_t i = 0; i < tableCells.size(); ++i) {
            if (i) oss << "||";
            oss << tableCells[i];
        }
    }
    return oss.str();
}

static std::vector<std::vector<std::string>> ExtractPresentationSemantics(const nlohmann::json& root) {
    std::vector<std::vector<std::string>> slides;
    if (!root.contains("content_slides") || !root["content_slides"].is_array()) {
        return slides;
    }
    for (const auto& slide : root["content_slides"]) {
        if (!slide.is_object()) continue;
        std::vector<std::string> shapes;
        if (slide.contains("shapes") && slide["shapes"].is_array()) {
            for (const auto& shape : slide["shapes"]) {
                const std::string sig = ShapeSemanticSig(shape);
                if (!sig.empty()) {
                    shapes.push_back(sig);
                }
            }
        }
        std::sort(shapes.begin(), shapes.end());
        slides.push_back(std::move(shapes));
    }
    return slides;
}

static void TestPptxCanonicalJsonRoundtripSemantic() {
    std::cout << "[PP-RT-001] PPTX canonical JSON -> write -> re-analyze (semantic compare)..." << std::endl;

    const std::filesystem::path inputPptx = GetFirstPptxAssetAsciiCopy();
    OH_REQUIRE(std::filesystem::exists(inputPptx));
    OH_REQUIRE(std::filesystem::file_size(inputPptx) > 0);

    const std::string jsonText = OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(inputPptx.string());
    const nlohmann::json before = ParseJsonOrFail(jsonText);

    const auto beforeSlides = ExtractPresentationSemantics(before);
    OH_REQUIRE(!beforeSlides.empty());

    const std::filesystem::path outPptx = GetTempTestDir() / "pptx_roundtrip_out.pptx";
    if (std::filesystem::exists(outPptx)) {
        std::filesystem::remove(outPptx);
    }

    OH_REQUIRE(OfficeHelperWrapper::WritePowerPointFromJson(inputPptx.string(), jsonText, outPptx.string()));
    OH_REQUIRE(std::filesystem::exists(outPptx));
    OH_REQUIRE(std::filesystem::file_size(outPptx) > 0);

    const std::string jsonAfterText = OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(outPptx.string());
    const nlohmann::json after = ParseJsonOrFail(jsonAfterText);
    const auto afterSlides = ExtractPresentationSemantics(after);

    OH_REQUIRE(beforeSlides.size() == afterSlides.size());
    for (size_t i = 0; i < beforeSlides.size(); ++i) {
        if (beforeSlides[i] != afterSlides[i]) {
            std::cerr << "Slide " << (i + 1) << " semantic mismatch\n";
            std::cerr << "  before shapes: " << beforeSlides[i].size() << "\n";
            std::cerr << "  after shapes:  " << afterSlides[i].size() << "\n";
            const size_t n = std::min<size_t>(5, std::min(beforeSlides[i].size(), afterSlides[i].size()));
            for (size_t k = 0; k < n; ++k) {
                if (beforeSlides[i][k] != afterSlides[i][k]) {
                    std::cerr << "  diff[" << k << "]\n";
                    std::cerr << "    before: " << beforeSlides[i][k] << "\n";
                    std::cerr << "    after:  " << afterSlides[i][k] << "\n";
                    break;
                }
            }
            OH_REQUIRE(false);
        }
    }

    std::cout << "  pass" << std::endl;
}

static void TestPptxRenderPng_NoCom_BestEffort() {
    std::cout << "[PP-RENDER-001] PPTX render-pptx (LibreOffice, best-effort)..." << std::endl;

    const std::filesystem::path inputPptx = GetFirstPptxAssetAsciiCopy();
    OH_REQUIRE(std::filesystem::exists(inputPptx));

    const std::filesystem::path outDir = GetTempTestDir() / "render_out";
    if (std::filesystem::exists(outDir)) {
        std::filesystem::remove_all(outDir);
    }
    std::filesystem::create_directories(outDir);

    PptxRenderOptions opt;
    opt.engine = "libreoffice";
    opt.timeout_sec = 120; // keep unit tests bounded

    std::string reportText;
    const bool ok = PptxRenderer::RenderToDirectory(inputPptx.string(), outDir.string(), opt, &reportText);
    if (!ok) {
        nlohmann::json r = nlohmann::json::parse(reportText, nullptr, false);
        if (!r.is_discarded() && r.value("error_code", "") == "soffice_not_found") {
            std::cout << "  SKIP (LibreOffice not available)\n";
            return;
        }
        std::cerr << "  render failed; report:\n" << reportText << "\n";
        OH_REQUIRE(false);
    }

    OH_REQUIRE(std::filesystem::exists(outDir / "render_report.json"));
    OH_REQUIRE(std::filesystem::exists(outDir / "engine_name_version.txt"));
    OH_REQUIRE(std::filesystem::exists(outDir / "stdout.txt"));
    OH_REQUIRE(std::filesystem::exists(outDir / "stderr.txt"));

    const std::filesystem::path rendered = outDir / "rendered";
    OH_REQUIRE(std::filesystem::exists(rendered));
    OH_REQUIRE(std::filesystem::exists(rendered / "slide-001.png"));
    OH_REQUIRE(std::filesystem::file_size(rendered / "slide-001.png") > 0);

    std::cout << "  pass" << std::endl;
}

int main() {
    std::cout << "=== PPTX Roundtrip Unit Tests ===" << std::endl;
    try {
        TestPptxCanonicalJsonRoundtripSemantic();
        TestPptxRenderPng_NoCom_BestEffort();
        std::cout << "=== All PPTX roundtrip tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
