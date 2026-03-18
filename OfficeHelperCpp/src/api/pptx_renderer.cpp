#include "api/pptx_renderer.hpp"

#include "utils/path_compat.hpp"
#include "utils/process_runner.hpp"

#include <algorithm>
#include <chrono>
#include <cctype>
#include <cstdlib>
#include <filesystem>
#include <fstream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <iomanip>
#include <string>
#include <system_error>
#include <vector>

#ifdef _WIN32
#include <windows.h>
#endif

namespace OfficeHelper {
namespace {

static std::string ToLowerAscii(std::string s) {
    for (auto& c : s) {
        c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    }
    return s;
}

static bool WriteTextFileUtf8(const std::filesystem::path& path, const std::string& text) {
    try {
        std::error_code ec;
        if (!path.parent_path().empty()) {
            std::filesystem::create_directories(path.parent_path(), ec);
        }
        std::ofstream ofs(path, std::ios::out | std::ios::trunc | std::ios::binary);
        if (!ofs.is_open()) {
            return false;
        }
        ofs.write(text.data(), static_cast<std::streamsize>(text.size()));
        return ofs.good();
    } catch (...) {
        return false;
    }
}

static std::string ReadTextFileBestEffort(const std::filesystem::path& path, size_t maxBytes) {
    try {
        std::ifstream ifs(path, std::ios::in | std::ios::binary);
        if (!ifs.is_open()) {
            return {};
        }
        std::string out;
        out.resize(maxBytes);
        ifs.read(&out[0], static_cast<std::streamsize>(maxBytes));
        out.resize(static_cast<size_t>(ifs.gcount()));
        return out;
    } catch (...) {
        return {};
    }
}

static std::filesystem::path ResolveSofficePath(const PptxRenderOptions& opt, std::string& resolvedFrom) {
    resolvedFrom.clear();

    auto acceptIfExists = [&](const std::filesystem::path& p, const std::string& from) -> std::filesystem::path {
        if (p.empty()) return {};
        std::error_code ec;
        if (std::filesystem::exists(p, ec) && !ec) {
            resolvedFrom = from;
            return p;
        }
        return {};
    };

    if (!opt.soffice_path.empty()) {
        const auto p = PathCompat::ForRead(opt.soffice_path);
        auto ok = acceptIfExists(p, "cli_option");
        if (!ok.empty()) return ok;
        // Also allow direct string if ForRead failed to find (e.g. PATH-resolvable name).
        resolvedFrom = "cli_option_unverified";
        return PathCompat::FromUtf8OrAcp(opt.soffice_path);
    }

    if (const char* env = std::getenv("OFFICEHELPER_SOFFICE")) {
        const std::string raw(env);
        if (!raw.empty()) {
            auto ok = acceptIfExists(PathCompat::ForRead(raw), "env_OFFICEHELPER_SOFFICE");
            if (!ok.empty()) return ok;
        }
    }

#ifdef _WIN32
    auto searchOnPath = [&](const wchar_t* name) -> std::filesystem::path {
        wchar_t buf[MAX_PATH + 1]{};
        DWORD n = SearchPathW(nullptr, name, nullptr, MAX_PATH, buf, nullptr);
        if (n > 0 && n < MAX_PATH) {
            return std::filesystem::path(buf);
        }
        return {};
    };

    // Prefer soffice.com (console wrapper) over soffice.exe.
    {
        auto p = searchOnPath(L"soffice.com");
        auto ok = acceptIfExists(p, "PATH_soffice.com");
        if (!ok.empty()) return ok;
    }
    {
        auto p = searchOnPath(L"soffice.exe");
        auto ok = acceptIfExists(p, "PATH_soffice.exe");
        if (!ok.empty()) return ok;
    }

    // Common install locations.
    {
        auto ok = acceptIfExists(
            std::filesystem::path(L"C:\\Program Files\\LibreOffice\\program\\soffice.com"),
            "default_install_path"
        );
        if (!ok.empty()) return ok;
    }
    {
        auto ok = acceptIfExists(
            std::filesystem::path(L"C:\\Program Files (x86)\\LibreOffice\\program\\soffice.com"),
            "default_install_path_x86"
        );
        if (!ok.empty()) return ok;
    }
#endif

    return {};
}

static int ExtractTrailingNumber(const std::string& stemLower) {
    // Try to parse a trailing "_<num>" or "-<num>" style suffix.
    int i = static_cast<int>(stemLower.size()) - 1;
    while (i >= 0 && std::isdigit(static_cast<unsigned char>(stemLower[static_cast<size_t>(i)]))) {
        --i;
    }
    const int end = i;
    const int start = end + 1;
    if (start >= static_cast<int>(stemLower.size())) {
        return -1;
    }
    if (end >= 0) {
        char sep = stemLower[static_cast<size_t>(end)];
        if (sep != '_' && sep != '-') {
            return -1;
        }
    } else {
        return -1;
    }
    try {
        return std::stoi(stemLower.substr(static_cast<size_t>(start)));
    } catch (...) {
        return -1;
    }
}

static std::string MakeSlideFileName(int idx1Based) {
    std::ostringstream oss;
    oss << "slide-" << std::setw(3) << std::setfill('0') << idx1Based << ".png";
    return oss.str();
}

} // namespace

bool PptxRenderer::RenderToDirectory(
    const std::string& pptx_path,
    const std::string& output_dir,
    const PptxRenderOptions& options,
    std::string* out_report_json_utf8
) {
    if (out_report_json_utf8) {
        out_report_json_utf8->clear();
    }

    const auto start = std::chrono::steady_clock::now();

    const std::filesystem::path input = PathCompat::ForRead(pptx_path);
    const std::filesystem::path outDir = PathCompat::FromUtf8OrAcp(output_dir);

    nlohmann::json report = nlohmann::json::object();
    report["tool"] = "PptxRenderer";
    report["engine"] = options.engine;
    report["input_pptx"] = PathCompat::ToUtf8String(input);
    report["output_dir"] = PathCompat::ToUtf8String(outDir);
    report["status"] = "error";

    if (pptx_path.empty() || input.empty()) {
        report["error_code"] = "invalid_input";
        report["error"] = "input pptx path is empty or invalid";
        if (out_report_json_utf8) *out_report_json_utf8 = report.dump(2);
        return false;
    }

    std::error_code ec;
    if (!std::filesystem::exists(input, ec) || ec) {
        report["error_code"] = "input_not_found";
        report["error"] = "input pptx not found";
        if (out_report_json_utf8) *out_report_json_utf8 = report.dump(2);
        return false;
    }

    if (output_dir.empty() || outDir.empty()) {
        report["error_code"] = "invalid_output_dir";
        report["error"] = "output dir is empty or invalid";
        if (out_report_json_utf8) *out_report_json_utf8 = report.dump(2);
        return false;
    }

    const std::filesystem::path renderedDir = outDir / "rendered";
    const std::filesystem::path reportPath = outDir / "render_report.json";
    const std::filesystem::path engineInfoPath = outDir / "engine_name_version.txt";
    const std::filesystem::path stdoutPath = outDir / "stdout.txt";
    const std::filesystem::path stderrPath = outDir / "stderr.txt";

    try {
        std::filesystem::create_directories(renderedDir, ec);
        ec.clear();
    } catch (...) {
        // continue; IO errors will be reflected later
    }

    report["artifacts"] = nlohmann::json::object({
        {"render_report", PathCompat::ToUtf8String(reportPath)},
        {"engine_name_version", PathCompat::ToUtf8String(engineInfoPath)},
        {"stdout", PathCompat::ToUtf8String(stdoutPath)},
        {"stderr", PathCompat::ToUtf8String(stderrPath)},
        {"rendered_dir", PathCompat::ToUtf8String(renderedDir)}
    });

    const std::string engineLower = ToLowerAscii(options.engine);
    if (engineLower != "libreoffice") {
        report["error_code"] = "unsupported_engine";
        report["error"] = "unsupported engine: " + options.engine;
        WriteTextFileUtf8(reportPath, report.dump(2));
        if (out_report_json_utf8) *out_report_json_utf8 = report.dump(2);
        return false;
    }

    std::string resolvedFrom;
    const std::filesystem::path soffice = ResolveSofficePath(options, resolvedFrom);
    if (soffice.empty()) {
        report["error_code"] = "soffice_not_found";
        report["error"] = "LibreOffice soffice not found (set --soffice or env OFFICEHELPER_SOFFICE)";
        WriteTextFileUtf8(reportPath, report.dump(2));
        if (out_report_json_utf8) *out_report_json_utf8 = report.dump(2);
        return false;
    }

    report["soffice_path"] = PathCompat::ToUtf8String(soffice);
    report["soffice_resolved_from"] = resolvedFrom;

    // Query engine version (best-effort).
    std::string engineVersion;
    {
        const std::filesystem::path tmpDir = std::filesystem::temp_directory_path() / "OfficeHelperCpp_PptxRenderer";
        const std::filesystem::path tmpOut = tmpDir / "soffice_version_stdout.txt";
        const std::filesystem::path tmpErr = tmpDir / "soffice_version_stderr.txt";
        ProcessRunResult verRes;
        std::string runErr;
        RunProcessToFiles(
            soffice,
            {"--version"},
            tmpDir,
            tmpOut,
            tmpErr,
            10000,
            verRes,
            &runErr
        );
        engineVersion = ReadTextFileBestEffort(tmpOut, 2048);
        if (!engineVersion.empty()) {
            // Trim trailing whitespace.
            while (!engineVersion.empty() &&
                   (engineVersion.back() == '\r' || engineVersion.back() == '\n' || engineVersion.back() == ' ' || engineVersion.back() == '\t')) {
                engineVersion.pop_back();
            }
        }
        report["soffice_version_exit_code"] = verRes.exit_code;
        report["soffice_version"] = engineVersion.empty() ? nullptr : nlohmann::json(engineVersion);
        report["soffice_version_query_error"] = runErr.empty() ? nullptr : nlohmann::json(runErr);
    }

    // Clean up prior rendered pngs best-effort.
    try {
        if (std::filesystem::exists(renderedDir, ec) && !ec) {
            for (const auto& entry : std::filesystem::directory_iterator(renderedDir)) {
                if (!entry.is_regular_file()) continue;
                const auto ext = ToLowerAscii(entry.path().extension().string());
                if (ext == ".png") {
                    std::filesystem::remove(entry.path(), ec);
                    ec.clear();
                }
            }
        }
    } catch (...) {
    }

    // Convert PPTX -> PNGs.
    // LibreOffice names output images based on the input basename; we normalize to slide-XXX.png afterwards.
    const std::string renderedDirArg = PathCompat::ToUtf8String(renderedDir);
    const std::string inputArg = PathCompat::ToUtf8String(input);
    std::vector<std::string> args = {
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        "--norestore",
        "--invisible",
        "--convert-to",
        "png",
        "--outdir",
        renderedDirArg,
        inputArg
    };

    ProcessRunResult runRes;
    std::string runErr;
    const uint32_t timeoutMs =
        options.timeout_sec <= 0 ? 0U : static_cast<uint32_t>(options.timeout_sec) * 1000U;

    const bool started = RunProcessToFiles(
        soffice,
        args,
        outDir,
        stdoutPath,
        stderrPath,
        timeoutMs,
        runRes,
        &runErr
    );

    report["process"] = nlohmann::json::object({
        {"started", started},
        {"exit_code", runRes.exit_code},
        {"timed_out", runRes.timed_out},
        {"duration_ms", runRes.duration_ms},
        {"run_error", runErr.empty() ? nullptr : nlohmann::json(runErr)}
    });

    // Collect output PNGs.
    std::vector<std::filesystem::path> pngs;
    try {
        if (std::filesystem::exists(renderedDir, ec) && !ec) {
            for (const auto& entry : std::filesystem::directory_iterator(renderedDir)) {
                if (!entry.is_regular_file()) continue;
                const auto ext = ToLowerAscii(entry.path().extension().string());
                if (ext == ".png") {
                    pngs.push_back(entry.path());
                }
            }
        }
    } catch (...) {
    }

    // Sort output: try numeric suffix first, then name.
    std::sort(pngs.begin(), pngs.end(), [](const std::filesystem::path& a, const std::filesystem::path& b) {
        const std::string sa = ToLowerAscii(a.stem().string());
        const std::string sb = ToLowerAscii(b.stem().string());
        const int na = ExtractTrailingNumber(sa);
        const int nb = ExtractTrailingNumber(sb);
        if (na >= 0 && nb >= 0 && na != nb) {
            return na < nb;
        }
        if (na >= 0 && nb < 0) return true;
        if (na < 0 && nb >= 0) return false;
        return a.filename().string() < b.filename().string();
    });

    // Normalize names to slide-XXX.png
    nlohmann::json slides = nlohmann::json::array();
    int renamedOk = 0;
    for (size_t i = 0; i < pngs.size(); ++i) {
        const int idx1 = static_cast<int>(i) + 1;
        const std::filesystem::path dst = renderedDir / MakeSlideFileName(idx1);
        const std::filesystem::path src = pngs[i];

        nlohmann::json one = nlohmann::json::object();
        one["index"] = idx1;
        one["src"] = PathCompat::ToUtf8String(src);
        one["dst"] = PathCompat::ToUtf8String(dst);
        one["ok"] = false;

        std::error_code rec;
        if (src == dst) {
            one["ok"] = true;
            ++renamedOk;
        } else {
            std::filesystem::remove(dst, rec);
            rec.clear();
            std::filesystem::rename(src, dst, rec);
            if (!rec) {
                one["ok"] = true;
                ++renamedOk;
            } else {
                one["rename_error"] = rec.message();
            }
        }
        slides.push_back(std::move(one));
    }

    report["slides"] = slides;
    report["slide_count"] = static_cast<int>(pngs.size());
    report["renamed_ok"] = renamedOk;

    const bool ok =
        started &&
        !runRes.timed_out &&
        runRes.exit_code == 0 &&
        !pngs.empty() &&
        renamedOk == static_cast<int>(pngs.size());

    report["status"] = ok ? "ok" : "error";
    if (!ok) {
        if (runRes.timed_out) {
            report["error_code"] = "render_timeout";
            report["error"] = "render timed out";
        } else if (!started) {
            report["error_code"] = "process_start_failed";
            report["error"] = "failed to start soffice process";
        } else if (runRes.exit_code != 0) {
            report["error_code"] = "render_failed";
            report["error"] = "soffice returned non-zero exit code";
        } else if (pngs.empty()) {
            report["error_code"] = "no_images";
            report["error"] = "no png images produced";
        } else {
            report["error_code"] = "rename_failed";
            report["error"] = "png rename failed";
        }
    }

    const auto end = std::chrono::steady_clock::now();
    report["duration_ms"] = static_cast<uint64_t>(
        std::chrono::duration_cast<std::chrono::milliseconds>(end - start).count()
    );

    // engine_name_version.txt (stable, human-readable)
    {
        std::ostringstream oss;
        oss << "engine=libreoffice\n";
        oss << "soffice_path=" << PathCompat::ToUtf8String(soffice) << "\n";
        oss << "soffice_resolved_from=" << resolvedFrom << "\n";
        if (!engineVersion.empty()) {
            oss << "soffice_version=" << engineVersion << "\n";
        }
        WriteTextFileUtf8(engineInfoPath, oss.str());
    }

    // Always write report to output dir (even on failure).
    WriteTextFileUtf8(reportPath, report.dump(2));

    if (out_report_json_utf8) {
        *out_report_json_utf8 = report.dump(2);
    }

    return ok;
}

} // namespace OfficeHelper
