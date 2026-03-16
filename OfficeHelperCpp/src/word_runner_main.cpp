#include "api/office_helper_wrapper.hpp"
#include "api/word_template_filler.hpp"
#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"

#include <filesystem>
#include <iostream>
#include <nlohmann/json.hpp>
#include <sstream>
#include <string>
#include <vector>

using OfficeHelper::OfficeHelperWrapper;
using OfficeHelper::WordTemplateFiller;
using OfficeHelper::WordTemplateFillReport;

namespace {

std::string ReadAllTextUtf8BestEffort(const std::string& path) {
    std::vector<uint8_t> bytes;
    if (!OfficeHelper::FileIO::ReadAllBytes(path, bytes)) {
        return {};
    }
    return std::string(reinterpret_cast<const char*>(bytes.data()), bytes.size());
}

bool WriteAllTextUtf8(const std::string& path, const std::string& text) {
    const std::vector<uint8_t> bytes(text.begin(), text.end());
    return OfficeHelper::FileIO::WriteAllBytes(path, bytes);
}

std::filesystem::path PathFromUtf8(const std::string& utf8) {
    return OfficeHelper::PathCompat::FromUtf8OrAcp(utf8);
}

std::string ToUtf8String(const std::filesystem::path& p) {
    return OfficeHelper::PathCompat::ToUtf8String(p);
}

std::string ComputeDefaultOutputPath(const std::string& task, const std::string& inputPath) {
    const std::filesystem::path in = PathFromUtf8(inputPath);

    if (task == "word_to_json") {
        std::filesystem::path out = in;
        out.replace_extension(".json");
        return ToUtf8String(out);
    }

    if (task == "json_to_word") {
        const std::filesystem::path stem = in.stem();
        std::filesystem::path out = in.parent_path() / stem;
        out += "_from_json";
        out += ".docx";
        return ToUtf8String(out);
    }

    if (task == "word_fill_test") {
        const std::filesystem::path stem = in.stem();
        std::filesystem::path out = in.parent_path() / stem;
        out += "_filled";
        out += ".docx";
        return ToUtf8String(out);
    }

    return {};
}

std::filesystem::path GetExeDir(const char* argv0) {
    try {
        const std::filesystem::path exe = std::filesystem::absolute(PathFromUtf8(argv0 ? argv0 : ""));
        if (exe.has_parent_path()) {
            return exe.parent_path();
        }
    } catch (...) {
    }
    return std::filesystem::current_path();
}

void PauseIfRequested(bool pause) {
    if (!pause) {
        return;
    }
    std::cout << "\nPress Enter to exit...\n";
    std::string line;
    std::getline(std::cin, line);
}

} // namespace

int main(int argc, char** argv) {
    (void)argc;

    const std::filesystem::path exeDir = GetExeDir((argc > 0 && argv) ? argv[0] : "");
    const std::filesystem::path configPath = exeDir / "word_runner_config.json";

    if (!std::filesystem::exists(configPath)) {
        // Create a usable template so this exe can be "one-click" after editing the config.
        nlohmann::json tmpl;
        tmpl["task"] = "word_to_json"; // word_to_json | json_to_word | word_fill_test
        tmpl["input_path"] = u8"D:\\myProject_CPlusPlus\\OfficeHelperCPlusPlus\\test_word\\發包規範_20251107.docx";
        tmpl["output_path"] = "";
        tmpl["pause_on_exit"] = true;

        // Use ASCII-only JSON so editing is reliable even in non-UTF8 editors.
        const std::string text = tmpl.dump(2, ' ', true);
        if (!WriteAllTextUtf8(ToUtf8String(configPath), text)) {
            std::cout << "ERROR: failed to write config template: " << ToUtf8String(configPath) << "\n";
            PauseIfRequested(true);
            return 2;
        }

        std::cout << "Config file created: " << ToUtf8String(configPath) << "\n";
        std::cout << "Edit it (task/input_path/output_path) then run this exe again.\n";
        PauseIfRequested(true);
        return 0;
    }

    const std::string cfgText = ReadAllTextUtf8BestEffort(ToUtf8String(configPath));
    if (cfgText.empty()) {
        std::cout << "ERROR: failed to read config: " << ToUtf8String(configPath) << "\n";
        PauseIfRequested(true);
        return 2;
    }

    nlohmann::json cfg;
    try {
        cfg = nlohmann::json::parse(cfgText);
    } catch (const std::exception& ex) {
        std::cout << "ERROR: config JSON parse failed: " << ex.what() << "\n";
        PauseIfRequested(true);
        return 2;
    }

    const std::string task = cfg.value("task", "");
    const std::string inputPath = cfg.value("input_path", "");
    std::string outputPath = cfg.value("output_path", "");
    const bool pause = cfg.value("pause_on_exit", true);

    if (task.empty() || inputPath.empty()) {
        std::cout << "ERROR: config requires task and input_path\n";
        PauseIfRequested(pause);
        return 2;
    }

    if (outputPath.empty()) {
        outputPath = ComputeDefaultOutputPath(task, inputPath);
    }
    if (outputPath.empty()) {
        std::cout << "ERROR: cannot compute output_path for task=" << task << "\n";
        PauseIfRequested(pause);
        return 2;
    }

    std::cout << "task=" << task << "\n";
    std::cout << "input=" << inputPath << "\n";
    std::cout << "output=" << outputPath << "\n";

    bool ok = false;
    if (task == "word_to_json") {
        ok = OfficeHelperWrapper::AnalyzeWordToFile(inputPath, outputPath);
        std::cout << (ok ? "OK\n" : "FAIL\n");
        PauseIfRequested(pause);
        return ok ? 0 : 1;
    }

    if (task == "json_to_word") {
        const std::string jsonText = ReadAllTextUtf8BestEffort(inputPath);
        if (jsonText.empty()) {
            std::cout << "ERROR: failed to read input json\n";
            PauseIfRequested(pause);
            return 2;
        }
        ok = OfficeHelperWrapper::WriteWordFromJson(jsonText, outputPath);
        std::cout << (ok ? "OK\n" : "FAIL\n");
        PauseIfRequested(pause);
        return ok ? 0 : 1;
    }

    if (task == "word_fill_test") {
        const WordTemplateFillReport rep = WordTemplateFiller::FillAndVerify(inputPath, outputPath);
        if (!rep.ok) {
            std::cout << "FAIL\n";
            if (!rep.error.empty()) {
                std::cout << "error=" << rep.error << "\n";
            }
        } else {
            std::cout << "OK\n";
        }
        std::cout << "textReplacementCount=" << rep.textReplacementCount << "\n";
        std::cout << "imageInserted=" << (rep.imageInserted ? "true" : "false") << "\n";
        std::cout << "imageRelationshipId=" << rep.imageRelationshipId << "\n";
        std::cout << "imageTargetZipPath=" << rep.imageTargetZipPath << "\n";
        std::cout << "verify.placeholderTextGone=" << (rep.placeholderTextGone ? "true" : "false") << "\n";
        std::cout << "verify.relationshipPresent=" << (rep.relationshipPresent ? "true" : "false") << "\n";
        std::cout << "verify.mediaPartPresent=" << (rep.mediaPartPresent ? "true" : "false") << "\n";
        PauseIfRequested(pause);
        return rep.ok ? 0 : 1;
    }

    std::cout << "ERROR: unknown task: " << task << "\n";
    std::cout << "supported: word_to_json | json_to_word | word_fill_test\n";
    PauseIfRequested(pause);
    return 2;
}
