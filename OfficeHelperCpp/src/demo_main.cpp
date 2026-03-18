#include "api/office_helper_wrapper.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include "api/pptx_renderer.hpp"

#include <algorithm>
#include <chrono>
#include <ctime>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <iostream>
#include <limits>
#include <memory>
#include <nlohmann/json.hpp>
#include <sstream>
#include <string>
#include <vector>
#include <cstdlib>

using OfficeHelper::CompatibilityOptions;
using OfficeHelper::CompareOptions;
using OfficeHelper::ExcelReadOptions;
using OfficeHelper::OfficeHelperWrapper;
using OfficeHelper::Logger;

namespace {

struct CommandLineOptions {
    std::string mode;         // extract, extract-legacy, extract-canonical-compat, extract-excel, excel2json, json2excel, verify-excel, extract-word, create, create-word, fill-word-template, render-pptx, compare
    std::string inputPath;    // PPTX or JSON
    std::string outputPath;   // JSON/PPTX/diff report
    std::string templatePath; // template PPTX for create
    std::string baselinePath; // baseline JSON for compare
    std::string originalPath; // Excel original for verify-excel
    std::string roundtripPath; // Excel roundtrip for verify-excel
    std::string configPath;   // word-template JSON config
    std::string reportPath;   // optional report JSON output
    std::vector<std::string> verifyAllowPartPrefixes; // verify-excel allowlist prefixes

    bool compat = false;
    std::string titleYamlPath;
    std::string titleVersion;
    bool titleFallback = false;
    bool titleDiagnostics = false;
    bool strictSchema = true;
    bool strictValues = true;

    // Excel semantic read options (S7). Only applied in extract-excel mode.
    std::string excelProfile; // skeleton | semantic_l1..l5
    std::vector<std::string> excelIncludeSheets;
    std::vector<std::string> excelIncludeRanges;
    bool excelResolveSharedStrings = true;
    bool excelIncludeStyleTable = false;
    int excelMaxCellsPerSheet = 200000;
    bool excelStdout = false;
    bool excelEvaluateFormulas = false;

    // ExcelJsonV0 storage options (excel2json/json2excel).
    std::string excelJsonStorageMode = "inline"; // inline | sidecar
    std::string excelJsonSidecarDir;             // relative to output json (recommended) or absolute

    // PPTX render options (render-pptx).
    std::string sofficePath; // LibreOffice soffice.com/soffice.exe (optional; default resolver uses PATH/common installs)
    int renderTimeoutSec = 300;

    // Diagnostics/artifacts capture.
    std::string artifactsDir; // if empty, computed on failure (prefer outputPath + ".artifacts" when available)
    bool artifactsAlways = false;
};

std::string ToLowerAscii(std::string value) {
    for (auto& c : value) {
        c = static_cast<char>(::tolower(static_cast<unsigned char>(c)));
    }
    return value;
}

bool IsAsciiString(const std::string& value) {
    for (unsigned char c : value) {
        if (c >= 0x80) {
            return false;
        }
    }
    return true;
}

bool ParseBoolValue(const std::string& raw, bool defaultValue) {
    const std::string lowered = ToLowerAscii(raw);
    if (lowered == "1" || lowered == "true" || lowered == "yes" || lowered == "on") {
        return true;
    }
    if (lowered == "0" || lowered == "false" || lowered == "no" || lowered == "off") {
        return false;
    }
    return defaultValue;
}

bool ParseIntValue(const std::string& raw, int& out) {
    try {
        long long v = std::stoll(raw);
        if (v < std::numeric_limits<int>::min() || v > std::numeric_limits<int>::max()) {
            return false;
        }
        out = static_cast<int>(v);
        return true;
    } catch (...) {
        return false;
    }
}

CompatibilityOptions BuildCompatOptions(const CommandLineOptions& opt) {
    CompatibilityOptions options;
    options.compatMode = "legacy_debug_v1";
    options.titleYamlPath = opt.titleYamlPath;
    options.titleConfigVersion = opt.titleVersion;
    options.enableTitleFallback = opt.titleFallback;
    options.enableTitleDiagnostics = opt.titleDiagnostics;
    options.strictSchema = opt.strictSchema;
    options.strictValues = opt.strictValues;
    options.emitDiffReport = true;
    return options;
}

void ShowCommandLineHelp() {
    std::cout << "========================================\n";
    std::cout << "  OfficeHelperCpp - Command Line\n";
    std::cout << "========================================\n\n";
    std::cout << "Commands:\n";
    std::cout << "  extract         Extract PPTX to canonical JSON\n";
    std::cout << "  extract-legacy  Extract PPTX to legacy debug JSON\n";
    std::cout << "  extract-canonical-compat  Extract PPTX to canonical JSON with compat_view\n";
    std::cout << "  extract-excel   Extract XLSX to canonical JSON\n";
    std::cout << "  extract-excel-full  Extract XLSX to canonical JSON (default semantic_l5)\n";
    std::cout << "  excel2json      Export XLSX to ExcelJsonV0 (docs/excel-db/schema)\n";
    std::cout << "  json2excel      Restore/patch XLSX from ExcelJsonV0 (or legacy ops JSON)\n";
    std::cout << "  verify-excel    Verify XLSX round-trip with L1 (part-level sha256)\n";
    std::cout << "  extract-word    Extract DOCX to canonical JSON\n";
    std::cout << "  create          Create PPTX from JSON (requires template)\n";
    std::cout << "  create-word     Create DOCX from JSON\n";
    std::cout << "  render-pptx     Render PPTX slides to images (no Office/COM)\n";
    std::cout << "  compare         Compare generated JSON with baseline JSON\n\n";
    std::cout << "Usage:\n";
    std::cout << "  OfficeHelperCppDemo --mode extract --input <pptx> --output <json>\n";
    std::cout << "  OfficeHelperCppDemo --mode extract-legacy --input <pptx> --output <json> [--title-yaml <path>] [--title-version <v>]\n";
    std::cout << "  OfficeHelperCppDemo --mode extract-canonical-compat --input <pptx> --output <json> [--title-yaml <path>] [--title-version <v>] [--title-fallback <1|0>] [--title-diagnostics <1|0>]\n";
    std::cout << "  OfficeHelperCppDemo --mode extract-excel --input <xlsx> --output <json>\n";
    std::cout << "  OfficeHelperCppDemo --mode extract-excel-full --input <xlsx> --stdout > out.json\n";
    std::cout << "  OfficeHelperCppDemo --mode excel2json --input <xlsx> --output <json> [--profile semantic_l1]\n";
    std::cout << "  OfficeHelperCppDemo --mode json2excel --input <json> --output <xlsx>\n";
    std::cout << "  OfficeHelperCppDemo --mode verify-excel --original <xlsx> --roundtrip <xlsx> --output <report_json>\n";
    std::cout << "  OfficeHelperCppDemo --mode extract-word --input <docx> --output <json>\n";
    std::cout << "  OfficeHelperCppDemo --mode create --input <json> --output <pptx> --template <template_pptx>\n";
    std::cout << "  OfficeHelperCppDemo --mode create-word --input <json> --output <docx>\n";
    std::cout << "  OfficeHelperCppDemo --mode fill-word-template --input <docx> --output <docx> --config <json> [--report <json>]\n";
    std::cout << "  OfficeHelperCppDemo --mode render-pptx --input <pptx> --output <dir> [--soffice <path>] [--render-timeout-sec <n>]\n";
    std::cout << "  OfficeHelperCppDemo --mode compare --input <generated_json> --baseline <baseline_json> --output <diff_json>\n\n";
    std::cout << "Options:\n";
    std::cout << "  --mode, -m           Operation mode\n";
    std::cout << "  --input, -i          Input file path\n";
    std::cout << "  --output, -o         Output file path\n";
    std::cout << "  --template, -t       Template PPTX path (create mode only)\n";
    std::cout << "  --baseline, -b       Baseline JSON path (compare mode only)\n";
    std::cout << "  --config             Word template fill request JSON path (fill-word-template only)\n";
    std::cout << "  --report             Optional report JSON path (fill-word-template only)\n";
    std::cout << "  --original           Original XLSX path (verify-excel only)\n";
    std::cout << "  --roundtrip          Roundtrip XLSX path (verify-excel only)\n";
    std::cout << "  --allow-part-prefix  Verify: allowlist part prefix (repeatable), e.g. xl/worksheets/ or docProps/\n";
    std::cout << "  --compat             Enable legacy extraction for extract mode\n";
    std::cout << "  --title-yaml         Title config YAML path (legacy extraction)\n";
    std::cout << "  --title-version      Title config version (legacy extraction)\n";
    std::cout << "  --title-fallback     Enable title/subtitle text fallback: 1/0 (default 0)\n";
    std::cout << "  --title-diagnostics  Emit per-slide title source diagnostics: 1/0 (default 0)\n";
    std::cout << "  --strict-schema      Compare strict schema: 1/0 (default 1)\n";
    std::cout << "  --strict-values      Compare strict values: 1/0 (default 1)\n";
    std::cout << "  --profile            Excel read profile: skeleton|semantic_l1|semantic_l2|semantic_l3|semantic_l4|semantic_l5\n";
    std::cout << "  --include-sheet      Excel semantic filter: include sheet name (repeatable)\n";
    std::cout << "  --include-range      Excel semantic filter: include A1 range (repeatable), e.g. Sheet1!A1:C30\n";
    std::cout << "  --resolve-shared-strings  Excel: resolve sharedStrings for t=\"s\": 1/0 (default 1)\n";
    std::cout << "  --eval-formulas      Excel: evaluate formulas when <v> cached value missing: 1/0 (default 0)\n";
    std::cout << "  --include-style-table     Excel: include style summary: 1/0 (default 0)\n";
    std::cout << "  --max-cells-per-sheet     Excel: max cells parsed per sheet when semantic enabled (default 200000)\n";
    std::cout << "  --storage            ExcelJsonV0: package storage mode: inline|sidecar (default inline)\n";
    std::cout << "  --sidecar-dir        ExcelJsonV0: sidecar directory when --storage sidecar (default <output_json>.sidecar)\n";
    std::cout << "  --stdout             Excel: write JSON to stdout (extract-excel modes)\n";
    std::cout << "                      Note (Windows PowerShell 5.1): native stdout redirection '>' may produce UTF-16 / garbled text;\n";
    std::cout << "                      prefer --output <json> or use cmd.exe redirection.\n";
    std::cout << "  --artifacts-dir      Diagnostics: directory to write artifacts (run_meta.json, stdout.txt, stderr.txt) on failure\n";
    std::cout << "  --artifacts-always   Diagnostics: keep artifacts even on success\n";
    std::cout << "  --soffice            render-pptx: path to soffice.com/soffice.exe (or set env OFFICEHELPER_SOFFICE)\n";
    std::cout << "  --render-timeout-sec render-pptx: external renderer timeout seconds (default 300, 0 = no timeout)\n";
    std::cout << "  --help, -h           Show help\n\n";
}

enum class ParseStatus { Ok, Help, Error };

ParseStatus ParseCommandLineArguments(int argc, char** argv, CommandLineOptions& options) {
    if (argc == 2 &&
        (std::string(argv[1]) == "--help" ||
         std::string(argv[1]) == "-h" ||
         std::string(argv[1]) == "/?" ||
         std::string(argv[1]) == "help")) {
        ShowCommandLineHelp();
        return ParseStatus::Help;
    }

    std::vector<std::string> positional;
    for (int i = 1; i < argc; ++i) {
        std::string arg = argv[i];

        if ((arg == "--mode" || arg == "-m") && i + 1 < argc) {
            options.mode = ToLowerAscii(argv[++i]);
        } else if ((arg == "--input" || arg == "-i") && i + 1 < argc) {
            options.inputPath = argv[++i];
        } else if ((arg == "--output" || arg == "-o") && i + 1 < argc) {
            options.outputPath = argv[++i];
        } else if ((arg == "--template" || arg == "-t") && i + 1 < argc) {
            options.templatePath = argv[++i];
        } else if ((arg == "--baseline" || arg == "-b") && i + 1 < argc) {
            options.baselinePath = argv[++i];
        } else if (arg == "--config" && i + 1 < argc) {
            options.configPath = argv[++i];
        } else if (arg == "--report" && i + 1 < argc) {
            options.reportPath = argv[++i];
        } else if (arg == "--original" && i + 1 < argc) {
            options.originalPath = argv[++i];
        } else if (arg == "--roundtrip" && i + 1 < argc) {
            options.roundtripPath = argv[++i];
        } else if (arg == "--allow-part-prefix" && i + 1 < argc) {
            options.verifyAllowPartPrefixes.push_back(argv[++i]);
        } else if (arg == "--compat") {
            options.compat = true;
        } else if (arg == "--title-yaml" && i + 1 < argc) {
            options.titleYamlPath = argv[++i];
        } else if (arg == "--title-version" && i + 1 < argc) {
            options.titleVersion = argv[++i];
        } else if (arg == "--title-fallback" && i + 1 < argc) {
            options.titleFallback = ParseBoolValue(argv[++i], false);
        } else if (arg == "--title-diagnostics" && i + 1 < argc) {
            options.titleDiagnostics = ParseBoolValue(argv[++i], false);
        } else if (arg == "--strict-schema" && i + 1 < argc) {
            options.strictSchema = ParseBoolValue(argv[++i], true);
        } else if (arg == "--strict-values" && i + 1 < argc) {
            options.strictValues = ParseBoolValue(argv[++i], true);
        } else if (arg == "--profile" && i + 1 < argc) {
            options.excelProfile = ToLowerAscii(argv[++i]);
        } else if (arg == "--include-sheet" && i + 1 < argc) {
            options.excelIncludeSheets.push_back(argv[++i]);
        } else if (arg == "--include-range" && i + 1 < argc) {
            options.excelIncludeRanges.push_back(argv[++i]);
        } else if (arg == "--resolve-shared-strings" && i + 1 < argc) {
            options.excelResolveSharedStrings = ParseBoolValue(argv[++i], true);
        } else if (arg == "--eval-formulas" && i + 1 < argc) {
            options.excelEvaluateFormulas = ParseBoolValue(argv[++i], false);
        } else if (arg == "--include-style-table" && i + 1 < argc) {
            options.excelIncludeStyleTable = ParseBoolValue(argv[++i], false);
        } else if (arg == "--max-cells-per-sheet" && i + 1 < argc) {
            int v = 0;
            if (!ParseIntValue(argv[++i], v)) {
                std::cerr << "Error: --max-cells-per-sheet must be an integer.\n\n";
                ShowCommandLineHelp();
                return ParseStatus::Error;
            }
            options.excelMaxCellsPerSheet = v;
        } else if (arg == "--storage" && i + 1 < argc) {
            options.excelJsonStorageMode = ToLowerAscii(argv[++i]);
        } else if (arg == "--sidecar-dir" && i + 1 < argc) {
            options.excelJsonSidecarDir = argv[++i];
        } else if (arg == "--stdout") {
            options.excelStdout = true;
        } else if (arg == "--soffice" && i + 1 < argc) {
            options.sofficePath = argv[++i];
        } else if (arg == "--render-timeout-sec" && i + 1 < argc) {
            int v = 0;
            if (!ParseIntValue(argv[++i], v) || v < 0) {
                std::cerr << "Error: --render-timeout-sec must be a non-negative integer.\n\n";
                ShowCommandLineHelp();
                return ParseStatus::Error;
            }
            options.renderTimeoutSec = v;
        } else if ((arg == "--artifacts-dir" || arg == "--artifacts") && i + 1 < argc) {
            options.artifactsDir = argv[++i];
        } else if (arg == "--artifacts-always") {
            options.artifactsAlways = true;
        } else if (!arg.empty() && arg[0] != '-') {
            positional.push_back(arg);
        }
    }

    if (options.inputPath.empty() && !positional.empty()) {
        options.inputPath = positional[0];
    }
    if (options.outputPath.empty() && positional.size() > 1) {
        options.outputPath = positional[1];
    }
    if (options.templatePath.empty() && positional.size() > 2) {
        options.templatePath = positional[2];
    }

    if (options.mode.empty()) {
        std::filesystem::path in(options.inputPath);
        std::filesystem::path out(options.outputPath);
        const std::string inExt = ToLowerAscii(in.extension().string());
        const std::string outExt = ToLowerAscii(out.extension().string());

        if (options.compat) {
            options.mode = "extract-legacy";
        } else if (inExt == ".pptx" && outExt == ".json") {
            options.mode = "extract";
        } else if (inExt == ".xlsx" && options.excelStdout) {
            // If the user requests stdout for xlsx, prefer the "full" mode by default.
            options.mode = "extract-excel-full";
        } else if (inExt == ".xlsx" && outExt == ".json") {
            options.mode = "extract-excel";
        } else if (inExt == ".docx" && outExt == ".json") {
            options.mode = "extract-word";
        } else if (inExt == ".json" && outExt == ".pptx") {
            options.mode = "create";
        } else if (inExt == ".json" && outExt == ".docx") {
            options.mode = "create-word";
        }
    }

    if (options.compat && options.mode == "extract") {
        options.mode = "extract-legacy";
    }

    if (options.mode.empty()) {
        std::cerr << "Error: mode is required.\n\n";
        ShowCommandLineHelp();
        return ParseStatus::Error;
    }

    if (options.mode != "verify-excel" && options.inputPath.empty()) {
        std::cerr << "Error: --input is required.\n\n";
        ShowCommandLineHelp();
        return ParseStatus::Error;
    }

    if (options.mode != "compare" && options.mode != "verify-excel" && options.outputPath.empty()) {
        if (options.mode == "extract-excel" || options.mode == "extract-excel-full") {
            if (options.excelStdout) {
                return ParseStatus::Ok;
            }
        }
        std::cerr << "Error: --output is required.\n\n";
        ShowCommandLineHelp();
        return ParseStatus::Error;
    }

    if (options.mode == "create" && options.templatePath.empty()) {
        std::cerr << "Error: --template is required for create mode.\n\n";
        ShowCommandLineHelp();
        return ParseStatus::Error;
    }

    if (options.mode == "fill-word-template" && options.configPath.empty()) {
        std::cerr << "Error: --config is required for fill-word-template mode.\n\n";
        ShowCommandLineHelp();
        return ParseStatus::Error;
    }

    if (options.mode == "compare") {
        if (options.baselinePath.empty()) {
            std::cerr << "Error: --baseline is required for compare mode.\n\n";
            ShowCommandLineHelp();
            return ParseStatus::Error;
        }
        if (options.outputPath.empty()) {
            std::cerr << "Error: --output is required for compare mode.\n\n";
            ShowCommandLineHelp();
            return ParseStatus::Error;
        }
    }

    return ParseStatus::Ok;
}

std::string MakeTimestampTag() {
    const auto now = std::chrono::system_clock::now();
    const auto ms = std::chrono::duration_cast<std::chrono::milliseconds>(now.time_since_epoch()) % 1000;

    std::time_t tt = std::chrono::system_clock::to_time_t(now);
    std::tm localTm{};
#if defined(_WIN32)
    localtime_s(&localTm, &tt);
#else
    localTm = *std::localtime(&tt);
#endif

    std::ostringstream oss;
    oss << std::put_time(&localTm, "%Y%m%d-%H%M%S") << "-" << std::setw(3) << std::setfill('0') << ms.count();
    return oss.str();
}

class TeeStreamBuf final : public std::streambuf {
public:
    TeeStreamBuf(std::streambuf* a, std::streambuf* b) : a_(a), b_(b) {}

protected:
    int overflow(int ch) override {
        if (ch == traits_type::eof()) {
            return traits_type::not_eof(ch);
        }
        const char c = static_cast<char>(ch);
        const auto r1 = a_ ? a_->sputc(c) : traits_type::not_eof(ch);
        const auto r2 = b_ ? b_->sputc(c) : traits_type::not_eof(ch);
        return (r1 == traits_type::eof() || r2 == traits_type::eof()) ? traits_type::eof() : ch;
    }

    std::streamsize xsputn(const char* s, std::streamsize n) override {
        const auto n1 = a_ ? a_->sputn(s, n) : n;
        const auto n2 = b_ ? b_->sputn(s, n) : n;
        return std::min(n1, n2);
    }

    int sync() override {
        const int r1 = a_ ? a_->pubsync() : 0;
        const int r2 = b_ ? b_->pubsync() : 0;
        return (r1 == 0 && r2 == 0) ? 0 : -1;
    }

private:
    std::streambuf* a_;
    std::streambuf* b_;
};

struct ScopedStdCapture {
    std::filesystem::path captureDir;
    std::ofstream stdoutFile;
    std::ofstream stderrFile;
    std::streambuf* oldCout = nullptr;
    std::streambuf* oldCerr = nullptr;
    std::unique_ptr<TeeStreamBuf> coutTee;
    std::unique_ptr<TeeStreamBuf> cerrTee;
    bool enabled = false;

    explicit ScopedStdCapture(const std::filesystem::path& dir) : captureDir(dir) {
        try {
            std::filesystem::create_directories(captureDir);
        } catch (...) {
            return;
        }

        stdoutFile.open(captureDir / "stdout.txt", std::ios::out | std::ios::trunc | std::ios::binary);
        stderrFile.open(captureDir / "stderr.txt", std::ios::out | std::ios::trunc | std::ios::binary);
        if (!stdoutFile.is_open() || !stderrFile.is_open()) {
            return;
        }

        oldCout = std::cout.rdbuf();
        oldCerr = std::cerr.rdbuf();
        coutTee = std::make_unique<TeeStreamBuf>(oldCout, stdoutFile.rdbuf());
        cerrTee = std::make_unique<TeeStreamBuf>(oldCerr, stderrFile.rdbuf());
        std::cout.rdbuf(coutTee.get());
        std::cerr.rdbuf(cerrTee.get());
        enabled = true;
    }

    ~ScopedStdCapture() {
        if (enabled) {
            std::cout.flush();
            std::cerr.flush();
            if (oldCout) std::cout.rdbuf(oldCout);
            if (oldCerr) std::cerr.rdbuf(oldCerr);
        }
    }
};

bool CopyDirectoryRecursive(const std::filesystem::path& src, const std::filesystem::path& dst) {
    try {
        if (!std::filesystem::exists(src)) {
            return false;
        }
        std::filesystem::create_directories(dst);
        for (const auto& entry : std::filesystem::recursive_directory_iterator(src)) {
            const auto rel = std::filesystem::relative(entry.path(), src);
            const auto outPath = dst / rel;
            if (entry.is_directory()) {
                std::filesystem::create_directories(outPath);
                continue;
            }
            if (entry.is_regular_file()) {
                std::filesystem::create_directories(outPath.parent_path());
                std::filesystem::copy_file(entry.path(), outPath, std::filesystem::copy_options::overwrite_existing);
            }
        }
        return true;
    } catch (...) {
        return false;
    }
}

bool RemoveDirectoryBestEffort(const std::filesystem::path& dir) {
    try {
        if (std::filesystem::exists(dir)) {
            std::filesystem::remove_all(dir);
        }
        return true;
    } catch (...) {
        return false;
    }
}

std::filesystem::path ComputeFinalArtifactsDir(const CommandLineOptions* opt, const std::string& tag, const std::string& fallbackName) {
    if (opt && !opt->artifactsDir.empty()) {
        return std::filesystem::path(opt->artifactsDir);
    }
    if (opt && !opt->outputPath.empty()) {
        return std::filesystem::path(opt->outputPath + ".artifacts");
    }
    return std::filesystem::current_path() / "artifacts" / "OfficeHelperCppDemo" / (tag + "_" + fallbackName);
}

bool WriteJsonFile(const std::filesystem::path& path, const nlohmann::json& value) {
    try {
        std::filesystem::create_directories(path.parent_path());
        std::ofstream ofs(path, std::ios::out | std::ios::trunc | std::ios::binary);
        if (!ofs.is_open()) {
            return false;
        }
        ofs << value.dump(2);
        return true;
    } catch (...) {
        return false;
    }
}

int RunExcel2JsonV0(const CommandLineOptions& opt) {
    std::filesystem::path sourcePath(opt.inputPath);
    if (!std::filesystem::exists(sourcePath)) {
        std::cerr << "Error: input file not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (opt.outputPath.empty() && !opt.excelStdout) {
        std::cerr << "Error: --output is required for excel2json.\n";
        return 1;
    }

    // Same ASCII-path workaround as extract-excel (narrow argv).
    std::string openPath = opt.inputPath;
    std::filesystem::path tempCopyPath;
    if (!IsAsciiString(openPath)) {
        try {
            std::filesystem::path tmpDir = std::filesystem::temp_directory_path() / "OfficeHelperCppDemo";
            std::filesystem::create_directories(tmpDir);
            tempCopyPath = tmpDir / "excel_input.xlsx";
            std::filesystem::copy_file(
                sourcePath,
                tempCopyPath,
                std::filesystem::copy_options::overwrite_existing
            );
            openPath = tempCopyPath.string();
        } catch (...) {
            std::cerr << "Error: failed to prepare ASCII temp copy for input file.\n";
            return 1;
        }
    }

    ExcelReadOptions options;
    options.profile = opt.excelProfile.empty() ? "semantic_l1" : opt.excelProfile;
    options.include_sheets = opt.excelIncludeSheets;
    options.include_ranges = opt.excelIncludeRanges;
    options.resolve_shared_strings = opt.excelResolveSharedStrings;
    options.evaluate_formulas = opt.excelEvaluateFormulas;
    options.include_style_table = opt.excelIncludeStyleTable;
    options.max_cells_per_sheet = opt.excelMaxCellsPerSheet;

    if (opt.excelStdout) {
        if (!opt.excelJsonStorageMode.empty() && opt.excelJsonStorageMode != "inline") {
            std::cerr << "Error: --stdout is only supported for --storage inline.\n";
            return 1;
        }
        const std::string json = OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(openPath, options);
        std::cout << json << "\n";
        return 0;
    }

    const bool ok = OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0ToFile(
        openPath,
        opt.outputPath,
        options,
        opt.excelJsonStorageMode,
        opt.excelJsonSidecarDir
    );
    if (!ok) {
        std::cerr << "Error: failed to export ExcelJsonV0.\n";
        return 1;
    }

    std::cout << "Output JSON: " << opt.outputPath << "\n";
    return 0;
}

int RunJson2Excel(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: input JSON file not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (opt.outputPath.empty()) {
        std::cerr << "Error: --output is required for json2excel.\n";
        return 1;
    }

    const bool ok = OfficeHelperWrapper::WriteExcelFromJsonFile(opt.inputPath, opt.outputPath);
    if (!ok) {
        std::cerr << "Error: failed to write XLSX.\n";
        return 1;
    }
    std::cout << "Output XLSX: " << opt.outputPath << "\n";
    return 0;
}

int RunVerifyExcel(const CommandLineOptions& opt) {
    if (opt.originalPath.empty() || opt.roundtripPath.empty()) {
        std::cerr << "Error: --original and --roundtrip are required for verify-excel.\n";
        return 1;
    }
    if (opt.outputPath.empty()) {
        std::cerr << "Error: --output is required for verify-excel.\n";
        return 1;
    }
    if (!std::filesystem::exists(opt.originalPath)) {
        std::cerr << "Error: original XLSX not found - " << opt.originalPath << "\n";
        return 1;
    }
    if (!std::filesystem::exists(opt.roundtripPath)) {
        std::cerr << "Error: roundtrip XLSX not found - " << opt.roundtripPath << "\n";
        return 1;
    }

    std::string report;
    if (!opt.verifyAllowPartPrefixes.empty()) {
        nlohmann::json rules;
        rules["allowPartPrefixes"] = opt.verifyAllowPartPrefixes;
        report = OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(
            opt.originalPath,
            opt.roundtripPath,
            rules.dump()
        );
    } else {
        report = OfficeHelperWrapper::VerifyExcelRoundtripL1(opt.originalPath, opt.roundtripPath);
    }

    auto outDir = std::filesystem::path(opt.outputPath).parent_path();
    if (!outDir.empty() && !std::filesystem::exists(outDir)) {
        std::filesystem::create_directories(outDir);
    }

    std::ofstream ofs(std::filesystem::path(opt.outputPath), std::ios::out | std::ios::trunc | std::ios::binary);
    if (!ofs.is_open()) {
        std::cerr << "Error: cannot write report - " << opt.outputPath << "\n";
        return 1;
    }
    ofs << report;
    ofs.close();

    std::cout << "Verify report: " << opt.outputPath << "\n";
    return 0;
}

int RunExtract(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: input file not found - " << opt.inputPath << "\n";
        return 1;
    }

    bool ok = false;
    if (opt.mode == "extract-legacy") {
        const CompatibilityOptions compat = BuildCompatOptions(opt);
        ok = OfficeHelperWrapper::AnalyzePowerPointToLegacyJsonFile(
            opt.inputPath,
            opt.outputPath,
            compat
        );
    } else if (opt.mode == "extract-canonical-compat") {
        const CompatibilityOptions compat = BuildCompatOptions(opt);
        ok = OfficeHelperWrapper::AnalyzePowerPointToCanonicalCompatJsonFile(
            opt.inputPath,
            opt.outputPath,
            compat
        );
    } else {
        ok = OfficeHelperWrapper::AnalyzePowerPointToFile(opt.inputPath, opt.outputPath);
    }

    if (!ok) {
        std::cerr << "Error: failed to write JSON output.\n";
        return 1;
    }

    std::cout << "Output JSON: " << opt.outputPath << "\n";
    if (std::filesystem::exists(opt.outputPath)) {
        const auto size = std::filesystem::file_size(opt.outputPath);
        std::cout << "Size: " << static_cast<double>(size) / 1024.0 << " KB\n";
    }
    return 0;
}

int RunExtractExcel(const CommandLineOptions& opt) {
    std::filesystem::path sourcePath(opt.inputPath);
    if (!std::filesystem::exists(sourcePath)) {
        std::cerr << "Error: input file not found - " << opt.inputPath << "\n";
        return 1;
    }

    // OfficeHelper APIs take UTF-8 std::string paths; OfficeHelperCppDemo uses narrow argv (char**),
    // which can break for non-ASCII file paths on Windows. As a pragmatic workaround for CLI usage,
    // copy the input XLSX into an ASCII-only temp path before opening.
    std::string openPath = opt.inputPath;
    std::filesystem::path tempCopyPath;
    if (!IsAsciiString(openPath)) {
        try {
            std::filesystem::path tmpDir = std::filesystem::temp_directory_path() / "OfficeHelperCppDemo";
            std::filesystem::create_directories(tmpDir);
            tempCopyPath = tmpDir / "excel_input.xlsx";
            std::filesystem::copy_file(
                sourcePath,
                tempCopyPath,
                std::filesystem::copy_options::overwrite_existing
            );
            openPath = tempCopyPath.string();
        } catch (...) {
            std::cerr << "Error: failed to prepare ASCII temp copy for input file.\n";
            return 1;
        }
    }

    ExcelReadOptions options;
    if (!opt.excelProfile.empty()) {
        options.profile = opt.excelProfile;
    } else if (opt.mode == "extract-excel-full") {
        options.profile = "semantic_l5";
    } else {
        options.profile = "skeleton";
    }
    options.include_sheets = opt.excelIncludeSheets;
    options.include_ranges = opt.excelIncludeRanges;
    options.resolve_shared_strings = opt.excelResolveSharedStrings;
    options.evaluate_formulas = opt.excelEvaluateFormulas;
    options.include_style_table = opt.excelIncludeStyleTable;
    options.max_cells_per_sheet = opt.excelMaxCellsPerSheet;

    if (opt.excelStdout) {
        const std::string json = OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(openPath, options);
        std::cout << json << "\n";
        return 0;
    }

    const bool ok = OfficeHelperWrapper::AnalyzeExcelToFile(openPath, opt.outputPath, options);
    if (!ok) {
        std::cerr << "Error: failed to write Excel JSON output.\n";
        return 1;
    }

    std::cout << "Output JSON: " << opt.outputPath << "\n";
    if (std::filesystem::exists(opt.outputPath)) {
        const auto size = std::filesystem::file_size(opt.outputPath);
        std::cout << "Size: " << static_cast<double>(size) / 1024.0 << " KB\n";
    }
    return 0;
}

int RunExtractWord(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: input file not found - " << opt.inputPath << "\n";
        return 1;
    }

    const bool ok = OfficeHelperWrapper::AnalyzeWordToFile(opt.inputPath, opt.outputPath);
    if (!ok) {
        std::cerr << "Error: failed to write Word JSON output.\n";
        return 1;
    }

    std::cout << "Output JSON: " << opt.outputPath << "\n";
    if (std::filesystem::exists(opt.outputPath)) {
        const auto size = std::filesystem::file_size(opt.outputPath);
        std::cout << "Size: " << static_cast<double>(size) / 1024.0 << " KB\n";
    }
    return 0;
}

int RunCreate(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: JSON file not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (!std::filesystem::exists(opt.templatePath)) {
        std::cerr << "Error: template file not found - " << opt.templatePath << "\n";
        return 1;
    }

    std::ifstream ifs(opt.inputPath, std::ios::in | std::ios::binary);
    std::string jsonData((std::istreambuf_iterator<char>(ifs)), std::istreambuf_iterator<char>());
    if (jsonData.empty()) {
        std::cerr << "Error: JSON file is empty.\n";
        return 1;
    }

    const bool success = OfficeHelperWrapper::WritePowerPointFromJson(
        opt.templatePath,
        jsonData,
        opt.outputPath
    );

    if (!success) {
        std::cerr << "Error: failed to create PPTX.\n";
        return 1;
    }

    std::cout << "Output PPTX: " << opt.outputPath << "\n";
    return 0;
}

int RunCreateWord(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: JSON file not found - " << opt.inputPath << "\n";
        return 1;
    }

    std::ifstream ifs(opt.inputPath, std::ios::in | std::ios::binary);
    std::string jsonData((std::istreambuf_iterator<char>(ifs)), std::istreambuf_iterator<char>());
    if (jsonData.empty()) {
        std::cerr << "Error: JSON file is empty.\n";
        return 1;
    }

    const bool success = OfficeHelperWrapper::WriteWordFromJson(jsonData, opt.outputPath);
    if (!success) {
        std::cerr << "Error: failed to create DOCX.\n";
        return 1;
    }

    std::cout << "Output DOCX: " << opt.outputPath << "\n";
    return 0;
}

int RunFillWordTemplate(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: template DOCX not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (!std::filesystem::exists(opt.configPath)) {
        std::cerr << "Error: config JSON not found - " << opt.configPath << "\n";
        return 1;
    }

    std::ifstream ifs(opt.configPath, std::ios::in | std::ios::binary);
    std::string requestJson((std::istreambuf_iterator<char>(ifs)), std::istreambuf_iterator<char>());
    if (requestJson.empty()) {
        std::cerr << "Error: config JSON is empty.\n";
        return 1;
    }

    std::string reportJson;
    const bool success = OfficeHelperWrapper::FillWordTemplate(
        opt.inputPath,
        opt.outputPath,
        requestJson,
        &reportJson
    );

    if (!opt.reportPath.empty()) {
        std::filesystem::create_directories(std::filesystem::path(opt.reportPath).parent_path());
        std::ofstream reportOfs(opt.reportPath, std::ios::out | std::ios::trunc | std::ios::binary);
        reportOfs << reportJson;
    }

    if (!success) {
        std::cerr << "Error: failed to fill Word template.\n";
        if (!reportJson.empty()) {
            std::cerr << reportJson << "\n";
        }
        return 1;
    }

    std::cout << "Output DOCX: " << opt.outputPath << "\n";
    if (!opt.reportPath.empty()) {
        std::cout << "Report JSON: " << opt.reportPath << "\n";
    }
    return 0;
}

int RunRenderPptx(const CommandLineOptions& opt) {
    const std::filesystem::path input = OfficeHelper::PathCompat::ForRead(opt.inputPath);
    if (input.empty() || !std::filesystem::exists(input)) {
        std::cerr << "Error: input PPTX not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (opt.outputPath.empty()) {
        std::cerr << "Error: --output <dir> is required for render-pptx.\n";
        return 1;
    }

    OfficeHelper::PptxRenderOptions ro;
    ro.engine = "libreoffice";
    ro.soffice_path = opt.sofficePath;
    ro.timeout_sec = opt.renderTimeoutSec;

    std::string report;
    const bool ok = OfficeHelperWrapper::RenderPowerPointToImages(opt.inputPath, opt.outputPath, ro, &report);
    if (!ok) {
        std::cerr << "Error: failed to render PPTX (see render_report.json under output dir).\n";
        return 1;
    }

    std::cout << "Output dir: " << opt.outputPath << "\n";
    return 0;
}

int RunCompare(const CommandLineOptions& opt) {
    if (!std::filesystem::exists(opt.inputPath)) {
        std::cerr << "Error: generated JSON not found - " << opt.inputPath << "\n";
        return 1;
    }
    if (!std::filesystem::exists(opt.baselinePath)) {
        std::cerr << "Error: baseline JSON not found - " << opt.baselinePath << "\n";
        return 1;
    }

    CompareOptions options;
    options.strictSchema = opt.strictSchema;
    options.strictValues = opt.strictValues;

    const std::string report = OfficeHelperWrapper::CompareWithLegacyJsonFiles(
        opt.inputPath,
        opt.baselinePath,
        options
    );

    auto outDir = std::filesystem::path(opt.outputPath).parent_path();
    if (!outDir.empty() && !std::filesystem::exists(outDir)) {
        std::filesystem::create_directories(outDir);
    }

    std::ofstream ofs(std::filesystem::path(opt.outputPath), std::ios::out | std::ios::trunc | std::ios::binary);
    if (!ofs.is_open()) {
        std::cerr << "Error: cannot write diff report - " << opt.outputPath << "\n";
        return 1;
    }
    ofs << report;

    std::cout << "Diff report: " << opt.outputPath << "\n";

    try {
        const auto parsed = nlohmann::json::parse(report);
        const bool passed = parsed.value("passed", false);
        std::cout << "Passed: " << (passed ? "true" : "false") << "\n";
        std::cout << "missing_field=" << parsed.value("missing_field", 0)
                  << ", extra_field=" << parsed.value("extra_field", 0)
                  << ", type_mismatch=" << parsed.value("type_mismatch", 0)
                  << ", value_mismatch=" << parsed.value("value_mismatch", 0)
                  << ", count_mismatch=" << parsed.value("count_mismatch", 0)
                  << "\n";
        return passed ? 0 : 2;
    } catch (...) {
        std::cout << "Warning: diff report is not valid JSON.\n";
        return 1;
    }
}

int RunEnvDemoIfRequested() {
    const char* env = std::getenv("OFFICEHELPER_RUN_TESTS");
    if (!env || std::string(env) != "1") {
        return -1;
    }

    std::filesystem::path exeDir = std::filesystem::current_path();
    std::filesystem::path solutionRoot = exeDir;
    for (int i = 0; i < 3; ++i) {
        solutionRoot = solutionRoot.parent_path();
    }

    std::filesystem::path tablePpt = solutionRoot / "test_ppt" / "table" / "table.pptx";
    std::filesystem::path tableJson = solutionRoot / "test_ppt" / "table" / "table.json";

    if (std::filesystem::exists(tablePpt)) {
        CommandLineOptions opt;
        opt.mode = "extract";
        opt.inputPath = tablePpt.string();
        opt.outputPath = tableJson.string();
        return RunExtract(opt);
    }

    return -1;
}

} // namespace

int main(int argc, char** argv) {
    Logger::SetLogLevel(OfficeHelper::LogLevel::Info);
    Logger::SetConsoleOutput(true);

    try {
        if (argc > 1) {
            const std::string tag = MakeTimestampTag();
            const auto captureDir = std::filesystem::temp_directory_path() / "OfficeHelperCppDemo" / ("capture_" + tag);

            CommandLineOptions opt;
            bool parsedOk = false;
            ParseStatus parseStatus = ParseStatus::Error;
            int exitCode = 0;
            std::string exceptionMessage;

            const auto startWall = std::chrono::system_clock::now();
            const auto startSteady = std::chrono::steady_clock::now();

            {
                ScopedStdCapture capture(captureDir);
                try {
                    parseStatus = ParseCommandLineArguments(argc, argv, opt);
                    if (parseStatus == ParseStatus::Help) {
                        exitCode = 0;
                    } else if (parseStatus == ParseStatus::Error) {
                        exitCode = 1;
                    } else {
                        parsedOk = true;

                        // When emitting JSON to stdout, disable logger console output to keep stdout as pure JSON.
                        // (Users can still redirect stderr if needed.)
                        if (opt.excelStdout) {
                            Logger::SetConsoleOutput(false);
                        }

                        if (opt.mode == "extract" || opt.mode == "extract-legacy" || opt.mode == "extract-canonical-compat") {
                            exitCode = RunExtract(opt);
                        } else if (opt.mode == "extract-excel" || opt.mode == "extract-excel-full") {
                            exitCode = RunExtractExcel(opt);
                        } else if (opt.mode == "excel2json") {
                            exitCode = RunExcel2JsonV0(opt);
                        } else if (opt.mode == "json2excel") {
                            exitCode = RunJson2Excel(opt);
                        } else if (opt.mode == "verify-excel") {
                            exitCode = RunVerifyExcel(opt);
                        } else if (opt.mode == "extract-word") {
                            exitCode = RunExtractWord(opt);
                        } else if (opt.mode == "create") {
                            exitCode = RunCreate(opt);
                        } else if (opt.mode == "create-word") {
                            exitCode = RunCreateWord(opt);
                        } else if (opt.mode == "fill-word-template") {
                            exitCode = RunFillWordTemplate(opt);
                        } else if (opt.mode == "render-pptx") {
                            exitCode = RunRenderPptx(opt);
                        } else if (opt.mode == "compare") {
                            exitCode = RunCompare(opt);
                        } else {
                            std::cerr << "Error: invalid mode '" << opt.mode << "'.\n\n";
                            ShowCommandLineHelp();
                            exitCode = 1;
                        }
                    }
                } catch (const std::exception& ex) {
                    exceptionMessage = ex.what();
                    std::cerr << "Program error: " << exceptionMessage << "\n";
                    exitCode = 1;
                } catch (...) {
                    exceptionMessage = "unknown exception";
                    std::cerr << "Program error: " << exceptionMessage << "\n";
                    exitCode = 1;
                }
            }

            const auto endWall = std::chrono::system_clock::now();
            const auto endSteady = std::chrono::steady_clock::now();
            const auto durMs = std::chrono::duration_cast<std::chrono::milliseconds>(endSteady - startSteady).count();

            const bool keepArtifacts = (exitCode != 0) || (parsedOk && opt.artifactsAlways);
            if (!keepArtifacts) {
                RemoveDirectoryBestEffort(captureDir);
                return exitCode;
            }

            const std::string nameTag = parsedOk ? opt.mode : "parse_error";
            const auto finalDir = ComputeFinalArtifactsDir(parsedOk ? &opt : nullptr, tag, nameTag);
            CopyDirectoryRecursive(captureDir, finalDir);
            RemoveDirectoryBestEffort(captureDir);

            nlohmann::json meta = nlohmann::json::object();
            meta["tool"] = "OfficeHelperCppDemo";
            meta["tool_version"] = OfficeHelperWrapper::GetVersion();
            meta["timestamp_tag"] = tag;
            meta["cwd"] = std::filesystem::current_path().string();
            meta["exit_code"] = exitCode;
            meta["duration_ms"] = durMs;
            meta["parsed_ok"] = parsedOk;
            meta["parse_status"] =
                (parseStatus == ParseStatus::Ok ? "ok" :
                 (parseStatus == ParseStatus::Help ? "help" : "error"));
            meta["exception"] = exceptionMessage.empty() ? nullptr : nlohmann::json(exceptionMessage);
            meta["artifacts_dir"] = finalDir.string();
            meta["captured_files"] = nlohmann::json::object({
                {"stdout", (finalDir / "stdout.txt").string()},
                {"stderr", (finalDir / "stderr.txt").string()},
                {"run_meta", (finalDir / "run_meta.json").string()}
            });

            nlohmann::json argvJson = nlohmann::json::array();
            for (int i = 0; i < argc; ++i) {
                argvJson.push_back(std::string(argv[i] ? argv[i] : ""));
            }
            meta["argv"] = std::move(argvJson);

            if (parsedOk) {
                nlohmann::json opts = nlohmann::json::object();
                opts["mode"] = opt.mode;
                opts["input"] = opt.inputPath;
                opts["output"] = opt.outputPath;
                opts["template"] = opt.templatePath;
                opts["baseline"] = opt.baselinePath;
                opts["config"] = opt.configPath;
                opts["report"] = opt.reportPath;
                opts["original"] = opt.originalPath;
                opts["roundtrip"] = opt.roundtripPath;
                opts["excel_profile"] = opt.excelProfile;
                opts["excel_include_sheets"] = opt.excelIncludeSheets;
                opts["excel_include_ranges"] = opt.excelIncludeRanges;
                opts["excel_resolve_shared_strings"] = opt.excelResolveSharedStrings;
                opts["excel_eval_formulas"] = opt.excelEvaluateFormulas;
                opts["excel_include_style_table"] = opt.excelIncludeStyleTable;
                opts["excel_max_cells_per_sheet"] = opt.excelMaxCellsPerSheet;
                opts["excel_stdout"] = opt.excelStdout;
                opts["exceljson_storage"] = opt.excelJsonStorageMode;
                opts["exceljson_sidecar_dir"] = opt.excelJsonSidecarDir;
                opts["soffice"] = opt.sofficePath;
                opts["render_timeout_sec"] = opt.renderTimeoutSec;
                opts["artifacts_dir_arg"] = opt.artifactsDir;
                opts["artifacts_always"] = opt.artifactsAlways;
                meta["options"] = std::move(opts);
            }

            meta["time"] = nlohmann::json::object({
                {"start_epoch_ms", std::chrono::duration_cast<std::chrono::milliseconds>(startWall.time_since_epoch()).count()},
                {"end_epoch_ms", std::chrono::duration_cast<std::chrono::milliseconds>(endWall.time_since_epoch()).count()}
            });

            WriteJsonFile(finalDir / "run_meta.json", meta);
            std::cerr << "Artifacts: " << finalDir.string() << "\n";
            return exitCode;
        }

        std::cout << "OfficeHelperCpp Demo\n";
        std::cout << "Version: " << OfficeHelperWrapper::GetVersion() << "\n\n";

        int demoResult = RunEnvDemoIfRequested();
        if (demoResult >= 0) {
            return demoResult;
        }

        ShowCommandLineHelp();
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Program error: " << ex.what() << "\n";
        return 1;
    }
}
