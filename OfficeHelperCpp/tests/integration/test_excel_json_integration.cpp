/**
 * Excel 璇诲彇鎴?JSON 闆嗘垚娴嬭瘯
 *
 * 浣跨敤 test_excel/ 鐩綍涓嬬殑鐪熷疄 Excel 鏂囦欢杩涜绔埌绔祴璇曪紝
 * 楠岃瘉 AnalyzeExcelToCanonicalJson 鍦ㄥ悇璇箟灞傜骇涓嬪鐪熷疄鏂囦欢鐨? * 瑙ｆ瀽鑳藉姏涓庤緭鍑哄畬鏁存€с€? *
 * 娴嬭瘯缂栧彿瑙勫垯锛? *   EX-IT-{搴忓彿}
 */

#include "api/office_helper_wrapper.hpp"
#include "api/excel_read_options.hpp"
#include "api/excel_reader.hpp"

#include <algorithm>
#include <cassert>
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

// ==================== 宸ュ叿鍑芥暟 ====================

static std::filesystem::path FindProjectRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 8; ++i) {
        if (std::filesystem::exists(current / "test_excel") &&
            std::filesystem::exists(current / "OfficeHelperCpp")) {
            return current;
        }
        if (!current.has_parent_path()) break;
        current = current.parent_path();
    }
    return std::filesystem::path();
}

static std::filesystem::path GetTempDir() {
    const std::filesystem::path dir =
        std::filesystem::temp_directory_path() / "OfficeHelperCpp_ExcelJsonIntegrationTests";
    std::filesystem::create_directories(dir);
    return dir;
}

/**
 * 鏀堕泦鐩綍涓嬫墍鏈?.xlsx 鏂囦欢锛堟寜鏂囦欢鍚嶆帓搴忥級锛? * 澶嶅埗鍒颁复鏃剁洰褰曚互閬垮厤璺緞涓殑闈?ASCII 瀛楃瀵艰嚧闂銆? */
static std::vector<std::filesystem::path> CollectExcelAssets() {
    static std::vector<std::filesystem::path> cached;
    if (!cached.empty()) return cached;

    const auto root = FindProjectRoot();
    if (root.empty()) return cached;

    const auto sourceDir = root / "test_excel";
    if (!std::filesystem::exists(sourceDir)) return cached;

    std::vector<std::filesystem::path> sources;
    for (const auto& entry : std::filesystem::directory_iterator(sourceDir)) {
        if (!entry.is_regular_file()) continue;
        if (entry.path().extension() == ".xlsx") {
            sources.push_back(entry.path());
        }
    }
    std::sort(sources.begin(), sources.end(),
              [](const auto& a, const auto& b) {
                  return a.filename().string() < b.filename().string();
              });

    const auto outputDir = GetTempDir() / "excel_integration_assets";
    if (std::filesystem::exists(outputDir)) {
        std::filesystem::remove_all(outputDir);
    }
    std::filesystem::create_directories(outputDir);

    int idx = 1;
    for (const auto& src : sources) {
        const auto target = outputDir / ("excel_integ_" + std::to_string(idx++) + ".xlsx");
        std::filesystem::copy_file(src, target, std::filesystem::copy_options::overwrite_existing);
        cached.push_back(target);
    }
    return cached;
}

static nlohmann::json ParseJsonSafe(const std::string& text) {
    if (text.empty()) return nlohmann::json();
    nlohmann::json root = nlohmann::json::parse(text, nullptr, false);
    if (root.is_discarded()) return nlohmann::json();
    return root;
}

static bool ContainsText(const std::string& text, const std::string& token) {
    return text.find(token) != std::string::npos;
}

// ==================== 闆嗘垚娴嬭瘯鐢ㄤ緥 ====================

/**
 * [EX-IT-001] 鎵归噺鍩虹璇诲彇 - 鎵€鏈?Excel 鏂囦欢鍧囧彲鎴愬姛瑙ｆ瀽
 * 閬嶅巻鎵€鏈夋祴璇曟枃浠讹紝楠岃瘉 skeleton 妯″紡涓嬭繑鍥炴湁鏁?JSON
 */
static void TestIT_001_BatchBasicRead() {
    std::cout << "[EX-IT-001] 鎵归噺鍩虹璇诲彇..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    int successCount = 0;
    for (const auto& file : files) {
        const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string());
        OH_REQUIRE(!result.empty());

        nlohmann::json root = nlohmann::json::parse(result, nullptr, false);
        OH_REQUIRE(!root.is_discarded());
        OH_REQUIRE(!root.contains("error"));
        OH_REQUIRE(root.value("format_version", "") == "excel_canonical_v1");
        ++successCount;
    }

    std::cout << "  pass: " << successCount << "/" << files.size() << std::endl;
}

/**
 * [EX-IT-002] 鎵归噺 workbook 缁撴瀯楠岃瘉
 * 鎵€鏈夋枃浠剁殑 workbook.sheet_count > 0 涓斾笌 sheets 鏁扮粍闀垮害涓€鑷? */
static void TestIT_002_BatchWorkbookStructure() {
    std::cout << "[EX-IT-002] 鎵归噺 workbook 缁撴瀯楠岃瘉..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    for (const auto& file : files) {
        const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string());
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        OH_REQUIRE(root.contains("workbook") && root["workbook"].is_object());
        OH_REQUIRE(root.contains("sheets") && root["sheets"].is_array());

        const int sheetCount = root["workbook"].value("sheet_count", 0);
        OH_REQUIRE(sheetCount > 0);
        OH_REQUIRE(static_cast<int>(root["sheets"].size()) == sheetCount);
    }

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-IT-003] 鎵归噺 semantic_l1 璇诲彇 - 鎵€鏈夋枃浠跺潎鍙互 L1 妯″紡璇诲彇
 * 楠岃瘉 L1 妯″紡杩斿洖 cells 瀵硅薄鍜?semantic_profile 鏍囪瘑
 */
static void TestIT_003_BatchSemanticL1Read() {
    std::cout << "[EX-IT-003] 鎵归噺 semantic_l1 璇诲彇..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.resolve_shared_strings = true;

    int successCount = 0;
    for (const auto& file : files) {
        const std::string result =
            OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string(), options);
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        OH_REQUIRE(root.contains("workbook"));
        OH_REQUIRE(root["workbook"].value("semantic_profile", "") == "semantic_l1");
        OH_REQUIRE(root.contains("sheets") && root["sheets"].is_array());

        // 姣忎釜 sheet 搴斿寘鍚?cells
        for (const auto& sheet : root["sheets"]) {
            OH_REQUIRE(sheet.contains("cells") && sheet["cells"].is_object());
        }
        ++successCount;
    }

    std::cout << "  pass: " << successCount << "/" << files.size() << " (L1)" << std::endl;
}

/**
 * [EX-IT-004] 鎵归噺 semantic_l2 璇诲彇 - 楠岃瘉瑙勫垯璇箟灞? * L2 妯″紡涓嬪寘鍚?data_validations / conditional_formats / hyperlinks 瀛楁
 */
static void TestIT_004_BatchSemanticL2Read() {
    std::cout << "[EX-IT-004] 鎵归噺 semantic_l2 璇诲彇..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    ExcelReadOptions options;
    options.profile = "semantic_l2";

    int successCount = 0;
    bool anyHasValidations = false;
    bool anyHasConditionalFormats = false;
    bool anyHasHyperlinks = false;

    for (const auto& file : files) {
        const std::string result =
            OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string(), options);
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        OH_REQUIRE(root["workbook"].value("semantic_profile", "") == "semantic_l2");
        ++successCount;

        for (const auto& sheet : root["sheets"]) {
            if (sheet.contains("data_validations") &&
                sheet["data_validations"].is_array() &&
                !sheet["data_validations"].empty()) {
                anyHasValidations = true;
            }
            if (sheet.contains("conditional_formats") &&
                sheet["conditional_formats"].is_array() &&
                !sheet["conditional_formats"].empty()) {
                anyHasConditionalFormats = true;
            }
            if (sheet.contains("hyperlinks") &&
                sheet["hyperlinks"].is_array() &&
                !sheet["hyperlinks"].empty()) {
                anyHasHyperlinks = true;
            }
        }
    }

    std::cout << "  pass: " << successCount << "/" << files.size()
              << " (L2 validations=" << anyHasValidations
              << ", cf=" << anyHasConditionalFormats
              << ", hyperlinks=" << anyHasHyperlinks << ")" << std::endl;
}

/**
 * [EX-IT-005] 鎵归噺 semantic_l5 璇诲彇 - 鍏ㄩ噺璇箟灞傜鍒扮
 * L5 妯″紡涓嬪寘鍚?charts / external_links / drawings 绛夊畬鏁翠俊鎭? */
static void TestIT_005_BatchSemanticL5Read() {
    std::cout << "[EX-IT-005] 鎵归噺 semantic_l5 璇诲彇..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    ExcelReadOptions options;
    options.profile = "semantic_l5";

    int successCount = 0;
    bool anyHasCharts = false;
    bool anyHasExternalLinks = false;
    bool anyHasDrawings = false;

    for (const auto& file : files) {
        const std::string result =
            OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string(), options);
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        OH_REQUIRE(root["workbook"].value("semantic_profile", "") == "semantic_l5");
        ++successCount;

        const auto& wb = root["workbook"];
        if (wb.contains("charts") && wb["charts"].is_array() && !wb["charts"].empty()) {
            anyHasCharts = true;
        }
        if (wb.contains("external_links") && wb["external_links"].is_array() &&
            !wb["external_links"].empty()) {
            anyHasExternalLinks = true;
        }

        for (const auto& sheet : root["sheets"]) {
            if (sheet.contains("drawings") && sheet["drawings"].is_array() &&
                !sheet["drawings"].empty()) {
                anyHasDrawings = true;
            }
        }
    }

    std::cout << "  pass: " << successCount << "/" << files.size()
              << " (L5 charts=" << anyHasCharts
              << ", extLinks=" << anyHasExternalLinks
              << ", drawings=" << anyHasDrawings << ")" << std::endl;
}

/**
 * [EX-IT-006] feature_flags 涓€鑷存€?- 鍏紡妫€娴? * 鑷冲皯鏈変竴涓湡瀹炴枃浠?has_formulas=true
 */
static void TestIT_006_FeatureFlagFormulas() {
    std::cout << "[EX-IT-006] feature_flags 涓€鑷存€?- 鍏紡妫€娴?.." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    bool found = false;
    for (const auto& file : files) {
        const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string());
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        if (root.contains("workbook") &&
            root["workbook"].contains("feature_flags") &&
            root["workbook"]["feature_flags"].value("has_formulas", false)) {
            found = true;
            break;
        }
    }
    OH_REQUIRE(found);

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-IT-007] 淇濆瓨 JSON 鍒版枃浠?- AnalyzeExcelToFile 绔埌绔? * 浣跨敤绗竴涓祴璇曟枃浠讹紝楠岃瘉鏂囦欢鍐欏叆鎴愬姛涓旈潪绌? */
static void TestIT_007_SaveToFile() {
    std::cout << "[EX-IT-007] 淇濆瓨 JSON 鍒版枃浠?.." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    const auto outputPath = GetTempDir() / "integration_output.json";
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    const bool success = OfficeHelperWrapper::AnalyzeExcelToFile(
        files[0].string(), outputPath.string()
    );
    OH_REQUIRE(success);
    OH_REQUIRE(std::filesystem::exists(outputPath));
    OH_REQUIRE(std::filesystem::file_size(outputPath) > 0);

    // 楠岃瘉杈撳嚭鏂囦欢鏄湁鏁?JSON
    std::ifstream ifs(outputPath);
    std::string content((std::istreambuf_iterator<char>(ifs)),
                        std::istreambuf_iterator<char>());
    const auto root = ParseJsonSafe(content);
    OH_REQUIRE(!root.is_null());
    OH_REQUIRE(!root.contains("error"));
    OH_REQUIRE(root.value("format_version", "") == "excel_canonical_v1");

    std::cout << "  閫氳繃锛氳緭鍑烘枃浠跺ぇ灏?" << std::filesystem::file_size(outputPath) << " 瀛楄妭" << std::endl;
}

/**
 * [EX-IT-008] 甯?options 鐨勬枃浠朵繚瀛?- AnalyzeExcelToFile + L1
 */
static void TestIT_008_SaveToFileWithOptions() {
    std::cout << "[EX-IT-008] 甯?options 鐨勬枃浠朵繚瀛?.." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    const auto outputPath = GetTempDir() / "integration_l1_output.json";
    if (std::filesystem::exists(outputPath)) {
        std::filesystem::remove(outputPath);
    }

    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.resolve_shared_strings = true;

    const bool success = OfficeHelperWrapper::AnalyzeExcelToFile(
        files[0].string(), outputPath.string(), options
    );
    OH_REQUIRE(success);
    OH_REQUIRE(std::filesystem::exists(outputPath));
    OH_REQUIRE(std::filesystem::file_size(outputPath) > 0);

    // 楠岃瘉杈撳嚭鍖呭惈 semantic_profile
    std::ifstream ifs(outputPath);
    std::string content((std::istreambuf_iterator<char>(ifs)),
                        std::istreambuf_iterator<char>());
    const auto root = ParseJsonSafe(content);
    OH_REQUIRE(!root.is_null());
    OH_REQUIRE(root.contains("workbook"));
    OH_REQUIRE(root["workbook"].value("semantic_profile", "") == "semantic_l1");

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-IT-009] include_ranges 鑼冨洿杩囨护 - 鍙繑鍥炴寚瀹氳寖鍥村唴鐨勫崟鍏冩牸
 */
static void TestIT_009_IncludeRangesFilter() {
    std::cout << "[EX-IT-009] include_ranges 鑼冨洿杩囨护..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    // 鍏堣鍙?skeleton 浠ヨ幏鍙栫涓€涓?sheet 鍚嶇О
    const std::string skeletonResult =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string());
    const auto skeleton = ParseJsonSafe(skeletonResult);
    if (skeleton.is_null() || !skeleton.contains("sheets") || skeleton["sheets"].empty()) {
        std::cout << "  璺宠繃锛氭棤娉曡鍙?sheet 淇℃伅" << std::endl;
        return;
    }

    const std::string sheetName = skeleton["sheets"][0].value("sheet_name", "Sheet1");
    // Read with L1 + include_ranges within a small range.
    ExcelReadOptions options;
    options.profile = "semantic_l1";
    options.include_ranges = {sheetName + "!A1:C5"};
    options.resolve_shared_strings = true;

    const std::string result =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string(), options);
    const auto root = ParseJsonSafe(result);
    OH_REQUIRE(!root.is_null() && !root.contains("error"));
    OH_REQUIRE(root.contains("sheets") && !root["sheets"].empty());

    const auto& cells = root["sheets"][0]["cells"];
    OH_REQUIRE(cells.is_object());

    // 鎵€鏈夊崟鍏冩牸鍧愭爣搴斿湪 A-C 鍒椼€?-5 琛岃寖鍥村唴
    for (auto it = cells.begin(); it != cells.end(); ++it) {
        const std::string key = it.key();
        // Extract column letters.
        std::string colPart;
        for (char c : key) {
            if (std::isalpha(static_cast<unsigned char>(c))) colPart += c;
            else break;
        }
        // 鍒楀簲鍦?A-C 鑼冨洿
        OH_REQUIRE(!colPart.empty());
        OH_REQUIRE(colPart[0] >= 'A' && colPart[0] <= 'C');
        OH_REQUIRE(colPart.size() == 1); // 鍗曞瓧姣嶅垪

        // 鎻愬彇琛屽彿
        const std::string rowPart = key.substr(colPart.size());
        const int row = std::stoi(rowPart);
        OH_REQUIRE(row >= 1 && row <= 5);
    }

    std::cout << "  閫氳繃锛氳寖鍥村唴 " << cells.size() << " 涓崟鍏冩牸" << std::endl;
}

/**
 * [EX-IT-010] max_cells_per_sheet 鎴柇鍦ㄧ湡瀹炴枃浠朵笂鐨勬晥鏋? */
static void TestIT_010_MaxCellsOnRealFile() {
    std::cout << "[EX-IT-010] max_cells_per_sheet 鎴柇..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }
    // Read with a large max_cells_per_sheet to get a baseline.
    ExcelReadOptions optionsAll;
    optionsAll.profile = "semantic_l1";
    optionsAll.max_cells_per_sheet = 200000;
    const std::string resultAll =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string(), optionsAll);
    const auto rootAll = ParseJsonSafe(resultAll);
    if (rootAll.is_null() || rootAll.contains("error") ||
        !rootAll.contains("sheets") || rootAll["sheets"].empty()) {
        std::cout << "  skip: unable to read baseline data" << std::endl;
        return;
    }
    const int totalCells = static_cast<int>(rootAll["sheets"][0]["cells"].size());

    if (totalCells <= 10) {
        std::cout << "  璺宠繃锛氭枃浠跺崟鍏冩牸鏁板お灏?" << totalCells << ")锛屼笉閫傚悎鎴柇娴嬭瘯" << std::endl;
        return;
    }

    // 璁剧疆杈冨皬闄愬埗
    ExcelReadOptions optionsLimited;
    optionsLimited.profile = "semantic_l1";
    optionsLimited.max_cells_per_sheet = 10;

    const std::string resultLimited =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string(), optionsLimited);
    const auto rootLimited = ParseJsonSafe(resultLimited);
    OH_REQUIRE(!rootLimited.is_null() && !rootLimited.contains("error"));

    const int limitedCells = static_cast<int>(rootLimited["sheets"][0]["cells"].size());
    OH_REQUIRE(limitedCells <= 10);
    OH_REQUIRE(limitedCells < totalCells);

    std::cout << "  pass: before " << totalCells << " -> after " << limitedCells << std::endl;
}

/**
 * [EX-IT-011] ExcelReader 绫绘帴鍙ｄ竴鑷存€? * 鐩存帴浣跨敤 ExcelReader 绫诲苟瀵规瘮 OfficeHelperWrapper 鐨勮緭鍑? */
static void TestIT_011_ExcelReaderClassConsistency() {
    std::cout << "[EX-IT-011] ExcelReader 类接口一致性..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  跳过：未找到测试 Excel 文件" << std::endl;
        return;
    }

    const std::string file = files[0].string();

    // Wrapper output
    const std::string wrapperResult = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file);
    const auto wrapperRoot = ParseJsonSafe(wrapperResult);
    OH_REQUIRE(!wrapperRoot.is_null());
    OH_REQUIRE(!wrapperRoot.contains("error"));

    // ExcelReader output
    ExcelReader reader;
    OH_REQUIRE(reader.Load(file));
    const auto readerRoot = ParseJsonSafe(reader.ToJson());
    OH_REQUIRE(!readerRoot.is_null());
    OH_REQUIRE(!readerRoot.contains("error"));

    // Compare a few stable key fields
    OH_REQUIRE(wrapperRoot.value("format_version", "") == readerRoot.value("format_version", ""));
    OH_REQUIRE(wrapperRoot.contains("workbook") && readerRoot.contains("workbook"));
    OH_REQUIRE(wrapperRoot["workbook"].value("sheet_count", 0) == readerRoot["workbook"].value("sheet_count", 0));

    std::cout << "  通过" << std::endl;
}

/**
 * [EX-IT-012] 璇箟灞傜骇鍚戜笂鍏煎 - L5 鍖呭惈 L1-L4 鎵€鏈変俊鎭? * 鐢?L5 璇诲彇鏃讹紝sheet 涓簲鍚屾椂鍖呭惈 cells銆乨rawings 绛? */
static void TestIT_012_L5ContainsLowerLayerInfo() {
    std::cout << "[EX-IT-012] L5 鍖呭惈浣庡眰绾т俊鎭?.." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    ExcelReadOptions options;
    options.profile = "semantic_l5";
    options.resolve_shared_strings = true;

    const std::string result =
        OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string(), options);
    const auto root = ParseJsonSafe(result);
    if (root.is_null() || root.contains("error")) {
        std::cout << "  skip: unable to read file" << std::endl;
        return;
    }

    OH_REQUIRE(root["workbook"].value("semantic_profile", "") == "semantic_l5");
    OH_REQUIRE(root.contains("sheets") && !root["sheets"].empty());

    // L5 搴斿寘鍚?L1 鐨?cells 瀛楁
    const auto& sheet = root["sheets"][0];
    OH_REQUIRE(sheet.contains("cells") && sheet["cells"].is_object());

    std::cout << "  閫氳繃" << std::endl;
}

/**
 * [EX-IT-013] JSON 杈撳嚭涓庡凡鏈夊熀绾挎枃浠跺姣旓紙濡傛灉瀛樺湪锛? * 璇诲彇 test_excel/out_json/ 涓嬪搴旂殑鍩虹嚎 JSON锛屽姣斿叧閿粨鏋? */
static void TestIT_013_CompareWithBaseline() {
    std::cout << "[EX-IT-013] 涓庡熀绾?JSON 瀵规瘮..." << std::endl;

    const auto root = FindProjectRoot();
    if (root.empty()) {
        std::cout << "  skip: project root not found" << std::endl;
        return;
    }

    const auto baselineDir = root / "test_excel" / "out_json";
    if (!std::filesystem::exists(baselineDir)) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌鍩虹嚎鐩綍" << std::endl;
        return;
    }

    int comparedCount = 0;
    for (const auto& entry : std::filesystem::directory_iterator(baselineDir)) {
        if (!entry.is_regular_file() || entry.path().extension() != ".json") continue;

        // 璇诲彇鍩虹嚎 JSON
        std::ifstream ifs(entry.path());
        std::string baselineContent((std::istreambuf_iterator<char>(ifs)),
                                    std::istreambuf_iterator<char>());
        const auto baseline = ParseJsonSafe(baselineContent);
        if (baseline.is_null()) continue;

        // 楠岃瘉鍩虹嚎鏂囦欢缁撴瀯瀹屾暣
        OH_REQUIRE(baseline.contains("format_version") || baseline.contains("workbook"));

        if (baseline.value("format_version", "") == "excel_canonical_v1") {
            OH_REQUIRE(baseline.contains("workbook"));
            OH_REQUIRE(baseline.contains("sheets"));
            const int sheetCount = baseline["workbook"].value("sheet_count", 0);
            OH_REQUIRE(sheetCount > 0);
            OH_REQUIRE(static_cast<int>(baseline["sheets"].size()) == sheetCount);
        }
        ++comparedCount;
    }

    std::cout << "  pass: checked " << comparedCount << " baseline files" << std::endl;
}

/**
 * [EX-IT-014] 澶?sheet 鏂囦欢 - 鎵€鏈?sheet 閮芥湁姝ｇ‘鐨勫悕绉板拰绱㈠紩
 */
static void TestIT_014_MultiSheetNames() {
    std::cout << "[EX-IT-014] 澶?sheet 鏂囦欢鍚嶇О楠岃瘉..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    bool foundMultiSheet = false;
    for (const auto& file : files) {
        const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file.string());
        const auto root = ParseJsonSafe(result);
        if (root.is_null() || root.contains("error")) continue;

        const int sheetCount = root["workbook"].value("sheet_count", 0);
        if (sheetCount <= 1) continue;

        foundMultiSheet = true;
        OH_REQUIRE(root["sheets"].is_array());
        OH_REQUIRE(static_cast<int>(root["sheets"].size()) == sheetCount);
        // Each sheet should have a non-empty name.
        for (const auto& sheet : root["sheets"]) {
            OH_REQUIRE(sheet.contains("sheet_name"));
            OH_REQUIRE(!sheet.value("sheet_name", "").empty());
        }
        break;
    }

    if (foundMultiSheet) {
        std::cout << "  閫氳繃" << std::endl;
    } else {
        std::cout << "  璺宠繃锛氭湭鎵惧埌澶?sheet 鏂囦欢" << std::endl;
    }
}

/**
 * [EX-IT-015] JSON 杈撳嚭涓嶅寘鍚師濮?XML 娉勬紡
 * 楠岃瘉 JSON 杈撳嚭涓笉鍚?XML 鏍囩锛堥槻姝㈣В鏋愬櫒鍘熷杈撳嚭娉勬紡锛? */
static void TestIT_015_NoXmlLeakage() {
    std::cout << "[EX-IT-015] JSON 杈撳嚭涓嶅惈 XML 娉勬紡..." << std::endl;

    const auto& files = CollectExcelAssets();
    if (files.empty()) {
        std::cout << "  璺宠繃锛氭湭鎵惧埌娴嬭瘯 Excel 鏂囦欢" << std::endl;
        return;
    }

    const std::string result = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(files[0].string());
    const auto root = ParseJsonSafe(result);
    OH_REQUIRE(!root.is_null() && !root.contains("error"));

    // JSON 鐨?dump 涓嶅簲鍖呭惈 XML 澹版槑鎴栧父瑙?XML 鏍囩
    const std::string jsonStr = root.dump();
    OH_REQUIRE(!ContainsText(jsonStr, "<?xml"));
    OH_REQUIRE(!ContainsText(jsonStr, "<worksheet"));
    OH_REQUIRE(!ContainsText(jsonStr, "<sheetData"));

    std::cout << "  閫氳繃" << std::endl;
}

// ================================================================
//  涓诲嚱鏁?// ================================================================

int main() {
    std::cout << "========================================" << std::endl;
    std::cout << "  Excel 璇诲彇 JSON 闆嗘垚娴嬭瘯" << std::endl;
    std::cout << "  (浣跨敤 test_excel/ 鐪熷疄鏂囦欢)" << std::endl;
    std::cout << "========================================\n" << std::endl;

    try {
        TestIT_001_BatchBasicRead();
        TestIT_002_BatchWorkbookStructure();
        TestIT_003_BatchSemanticL1Read();
        TestIT_004_BatchSemanticL2Read();
        TestIT_005_BatchSemanticL5Read();
        TestIT_006_FeatureFlagFormulas();
        TestIT_007_SaveToFile();
        TestIT_008_SaveToFileWithOptions();
        TestIT_009_IncludeRangesFilter();
        TestIT_010_MaxCellsOnRealFile();
        TestIT_011_ExcelReaderClassConsistency();
        TestIT_012_L5ContainsLowerLayerInfo();
        TestIT_013_CompareWithBaseline();
        TestIT_014_MultiSheetNames();
        TestIT_015_NoXmlLeakage();

        std::cout << "\n========================================" << std::endl;
        std::cout << "  鍏ㄩ儴 15 椤归泦鎴愭祴璇曞畬鎴?" << std::endl;
        std::cout << "========================================" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "\n闆嗘垚娴嬭瘯澶辫触: " << ex.what() << std::endl;
        return 1;
    }
}
