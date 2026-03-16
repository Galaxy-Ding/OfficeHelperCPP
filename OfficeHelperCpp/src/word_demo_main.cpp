#include "api/office_helper_wrapper.hpp"

#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive_writer.hpp"

#include <filesystem>
#include <iostream>
#include <nlohmann/json.hpp>
#include <string>
#include <vector>

using OfficeHelper::Base64;
using OfficeHelper::FileIO;
using OfficeHelper::OfficeHelperWrapper;
using OfficeHelper::ZipArchiveWriter;

namespace {

std::filesystem::path PathFromUtf8(const std::string& utf8) {
    return OfficeHelper::PathCompat::FromUtf8OrAcp(utf8);
}

std::string ToUtf8String(const std::filesystem::path& p) {
    return OfficeHelper::PathCompat::ToUtf8String(p);
}

void PrintUsage() {
    std::cout << "OfficeHelperWordDemo\n\n";
    std::cout << "Modes:\n";
    std::cout << "  1) Patch demo (modify an existing .docx):\n";
    std::cout << "     OfficeHelperWordDemo --demo-patch --in <input.docx> --out <output.docx>\n";
    std::cout << "     (If --in omitted, it tries repo_root/tmp_ascii.docx, else first test_word/*.docx)\n\n";
    std::cout << "  2) Text -> new .docx (no template required):\n";
    std::cout << "     OfficeHelperWordDemo --text \"Hello\" --out <output.docx>\n\n";
}

std::filesystem::path FindRepoRoot() {
    std::filesystem::path current = std::filesystem::current_path();
    for (int i = 0; i < 12; ++i) {
        if (std::filesystem::exists(current / "OfficeHelperCpp") &&
            std::filesystem::exists(current / "test_word")) {
            return current;
        }
        if (!current.has_parent_path()) {
            break;
        }
        current = current.parent_path();
    }
    return {};
}

std::filesystem::path GetTempDir() {
    const std::filesystem::path dir = std::filesystem::temp_directory_path() / "OfficeHelperCpp_WordDemo";
    std::filesystem::create_directories(dir);
    return dir;
}

std::filesystem::path ChooseDefaultInputDocx() {
    const std::filesystem::path root = FindRepoRoot();
    if (root.empty()) {
        return {};
    }

    const std::filesystem::path tmpAscii = root / "tmp_ascii.docx";
    if (std::filesystem::exists(tmpAscii)) {
        return tmpAscii;
    }

    const std::filesystem::path testWord = root / "test_word";
    if (!std::filesystem::exists(testWord)) {
        return {};
    }

    for (const auto& entry : std::filesystem::directory_iterator(testWord)) {
        if (entry.is_regular_file() && entry.path().extension() == ".docx") {
            return entry.path();
        }
    }
    return {};
}

std::filesystem::path ComputeDefaultOutputForPatch(const std::filesystem::path& inputDocx) {
    if (inputDocx.empty()) {
        return GetTempDir() / "word_demo_patched.docx";
    }

    std::filesystem::path out = inputDocx;
    out.replace_filename(inputDocx.stem().u8string() + std::string("_demo_out.docx"));
    return out;
}

bool WriteDemoPng(const std::filesystem::path& outPath) {
    // Visible PNG (generated once via System.Drawing, embedded as base64).
    // Using a 1x1 pixel image makes it look like "no image" after insertion.
    const std::string pngB64 =
        "iVBORw0KGgoAAAANSUhEUgAAAPAAAABQCAYAAAAnSfh8AAAAAXNSR0IArs4c6QAAAARnQU1B"
        "AACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAW4SURBVHhe7ZoBcpw4FAVzPB/Ix/Fd"
        "cpW9SVadnXHNMi0QA4k/1uuqTlX8BgQqHoKxf/z68eNXjPGCNlLgGK9qChzjhU2BY7ywKXC"
        "MFzYFjvHCrhY4hFAD6ycSaYAhhBpYP5FIAwwh1MD6iUQaYAihBtZPJNIAQwg1sH4ikQYYQq"
        "iB9ROJNMAQQg2sn0ikAYYQamD9RCINMIRQA+snEmmAIYQaWD+RSAMMIdTA+olEGmAIoQbWT"
        "yTSAEMINbB+IpEGGEKogfUTiTTAEEINrJ9IpAGGEGpg/UQiDTCEUAPrJxJpgCGEGlg/kUgD"
        "DCHUwPqJRBpgCKEG1k8k0gBn4Kef+pDvt32McmQs8b3tb8k/H/7ZTwePeWs/by3fy882tu3"
        "rrp1PuGEThkQa4AycUaq3dsHfdrdKhQIPHutH+5xuf3O4wK+c8+h8zoROVJNIA5yBE0v1sX"
        "XVVShwc/M4W/4m2z06UuCtm8CWr6zy3xabICTSAGfg5FKtlqNIgTeLMXCcW/s4Wt5P976m"
        "fFd0cppEGuAM2MW69Qi3doGvbfvKWDsZKfBWKbbeVXGtwKvbd8ZeK3xW4oZNDBJpgDNwoFS"
        "9C7V7wVUpcLMdSpd3+fzSXed4c23M37SJ6D26bz72f3dsUpBIA5yBg6XqrRx6sR4ca4Regd"
        "8Wx9ktxLJEbTsrVa/AvfJvlvfOcvy7G08N356nCblJpAHOwNFS2fZN/ZXIFxb4Y/HzXgGft"
        "m/FsZuUbr9nLlbonsOZE3U1bEKQSAOcgRNKZavO8AX+lwr8czl2Z9xlWSnfaIH1leKV82sb"
        "7Fn1p2A5GXeJNMAZOKFUwxfuVxWYMaQU7XCeWN6MWPVGCzx8IxtAX01OnqtL8TQZN4k0wBn"
        "4UwVuPhXExnrR3mNpt8Ats9X1f8jx8ZGhAssNAvc+Pt8ZntNZsMlAIg1wBuSi3Vvg7mPrLf"
        "/ExnrRVwr8VIr2/0eetr3lQwXunNur7629OZ32PdgmA4k0wBn4gwV+uti+uMBP4y/Oc1nUe"
        "0m/osCn7+/q2GQgkQY4A3ahfNcCt3+Wj7mfx7iSpcAFsMlAIg1wBr66wDvH2mK1wI3eKmvH"
        "1n70XyTvoynwX8YmA4k0wBk4oVS9At8L8MkJY22xVeDee/Da+/FXFHj4pjgLNhlIpAHOwAw"
        "Ffiij5Rzn8ldAjwUdKnA7iXwL/QexyUAiDXAGTiiVXmy2jwIFtqK9t22efvbQlKECN/TPKB"
        "/H3oG9d589V5fiaTJuEmmAM3BCqYYv3AoFbujxLnzo73CBT1s15SaDNuY0LCfjLpEGOANHS"
        "9W52PTRsUiBe0X7dHFMowXW8+t9doXe8U37/gs2IUikAc7AwVLtWnWKFFg/8+CycMMFbvRW"
        "9+HydW4CZ8/T5dBJaRJpgDNwoFS9InRXnCIFZkB7ari7fHqwffbOce3msFniXnmbU6++YJO"
        "CRBrgDLxYqu575Nq2VQrcWHsPXvR3V4Fh9RG9c75rx7M21jTYxCCRBjgDK3f9V1xdKU4ey8"
        "owWjb9lhcP7POR7v73KjefKdHJaRJpgDNwYqmOPCK+5IGy6Uq947Mjq+LqSjzgyBjTYBOER"
        "BrgDJxRKimSUqjAvWOxb89fLfBv2gGuvW/3lMOYG5skJNIAZ+BAqXb/ldGBsdSDj7v23mlP"
        "EYcK/MDWipwVdwWbMCTSAEMINbB+IpEGGEKogfUTiTTAEEINrJ9IpAGGEGpg/UQiDTCEUAP"
        "rJxJpgCGEGlg/kUgDDCHUwPqJRBpgCKEG1k8k0gBDCDWwfiKRBhhCqIH1E4k0wBBCDayfSK"
        "QBhhBqYP1EIg0whFAD6ycSaYAhhBpYP5FIAwwh1MD6iUQaYAihBtZPJNIAQwg1sH4ikQYYQ"
        "qiB9ROJNMAQQg2sn0ikAYYQamD9RCINYoz1TYFjvLApcIwXNgWO8cKmwDFe2BQ4xgv7u8Ah"
        "hIvy69e/97f7/UpfczQAAAAASUVORK5CYII=";
    const std::vector<uint8_t> bytes = Base64::Decode(pngB64);
    if (bytes.empty()) {
        return false;
    }
    return FileIO::WriteAllBytes(ToUtf8String(outPath), bytes);
}

bool CreateMinimalDocxFile(const std::filesystem::path& docxPath) {
    // Minimal Word .docx (enough for MS Word/WPS to open and show one paragraph).
    // This is for the --text mode where the user wants "text -> word" directly.
    ZipArchiveWriter w;
    if (!w.Create(ToUtf8String(docxPath))) {
        return false;
    }

    const std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Override PartName=\"/word/document.xml\" "
        "ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
        "</Types>";

    const std::string rels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" "
        "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" "
        "Target=\"word/document.xml\"/>"
        "</Relationships>";

    const std::string documentXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
        "<w:body>"
        "<w:p><w:r><w:t>PLACEHOLDER</w:t></w:r></w:p>"
        "<w:sectPr>"
        "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>"
        "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" "
        "w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/>"
        "<w:cols w:space=\"708\"/>"
        "<w:docGrid w:linePitch=\"360\"/>"
        "</w:sectPr>"
        "</w:body>"
        "</w:document>";

    if (!w.WriteFile("[Content_Types].xml", contentTypes)) {
        (void)w.Close();
        return false;
    }
    if (!w.WriteFile("_rels/.rels", rels)) {
        (void)w.Close();
        return false;
    }
    if (!w.WriteFile("word/document.xml", documentXml)) {
        (void)w.Close();
        return false;
    }

    return w.Close();
}

int FindTableCellTargetOrZeroBased(const nlohmann::json& root) {
    // Demo heuristic: if semantic.tables exists and has cells, we patch table_index=1 row=1 col=1 (1-based).
    // Return 1 if we should apply the table op, else 0.
    if (!root.is_object()) {
        return 0;
    }
    if (!root.contains("semantic") || !root["semantic"].is_object()) {
        return 0;
    }
    const auto& sem = root["semantic"];
    if (!sem.contains("tables") || !sem["tables"].is_array()) {
        return 0;
    }
    if (sem["tables"].empty()) {
        return 0;
    }
    return 1;
}

} // namespace

int main(int argc, char** argv) {
    std::string inPath;
    std::string outPath;
    std::string text;
    bool demoPatch = false;
    bool showHelp = false;

    for (int i = 1; i < argc; ++i) {
        const std::string a = argv[i] ? argv[i] : "";
        if (a == "--help" || a == "-h") {
            showHelp = true;
        } else if (a == "--demo-patch") {
            demoPatch = true;
        } else if (a == "--in" && i + 1 < argc) {
            inPath = argv[++i];
        } else if (a == "--out" && i + 1 < argc) {
            outPath = argv[++i];
        } else if (a == "--text" && i + 1 < argc) {
            text = argv[++i];
        } else {
            std::cout << "Unknown arg: " << a << "\n";
            return 2;
        }
    }

    if (showHelp || (text.empty() && !demoPatch)) {
        PrintUsage();
        std::cout << "Tip: use --demo-patch to run the 4-ops MVP demo.\n";
        return 0;
    }

    try {
        // Mode: text -> docx
        if (!text.empty()) {
            if (outPath.empty()) {
                std::cout << "ERROR: --out is required for --text mode\n";
                return 2;
            }

            const std::filesystem::path tmpBase = GetTempDir() / "minimal_base.docx";
            if (std::filesystem::exists(tmpBase)) {
                std::filesystem::remove(tmpBase);
            }
            if (!CreateMinimalDocxFile(tmpBase)) {
                std::cout << "ERROR: failed to create minimal base docx: " << ToUtf8String(tmpBase) << "\n";
                return 1;
            }

            std::vector<uint8_t> baseBytes;
            if (!FileIO::ReadAllBytes(ToUtf8String(tmpBase), baseBytes) || baseBytes.empty()) {
                std::cout << "ERROR: failed to read minimal base docx bytes\n";
                return 1;
            }

            nlohmann::json root;
            root["package"] = nlohmann::json::object();
            root["package"]["docx_bytes_base64"] = Base64::Encode(baseBytes);
            root["operations"] = nlohmann::json::array({
                {
                    {"type", "set_paragraph_text"},
                    {"paragraph_index", 1},
                    {"text", text}
                }
            });

            const bool ok = OfficeHelperWrapper::WriteWordFromJson(root.dump(2), outPath);
            std::cout << (ok ? "OK\n" : "FAIL\n");
            if (ok) {
                std::cout << "output=" << outPath << "\n";
            }
            return ok ? 0 : 1;
        }

        // Mode: patch demo against an existing docx
        std::filesystem::path inDocx = inPath.empty() ? ChooseDefaultInputDocx() : PathFromUtf8(inPath);
        if (inDocx.empty() || !std::filesystem::exists(inDocx)) {
            std::cout << "ERROR: input docx not found. Provide --in <path.docx>\n";
            return 2;
        }

        std::filesystem::path outDocx =
            outPath.empty() ? ComputeDefaultOutputForPatch(inDocx) : PathFromUtf8(outPath);

        const std::string jsonText = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(ToUtf8String(inDocx));
        nlohmann::json root = nlohmann::json::parse(jsonText, nullptr, false);
        if (root.is_discarded() || (root.contains("error") && root["error"].is_string())) {
            std::cout << "ERROR: analyze failed\n";
            if (root.contains("error")) {
                std::cout << "error=" << root.value("error", "") << "\n";
            }
            return 1;
        }

        const int imagesBefore =
            root.contains("semantic") && root["semantic"].is_object() &&
                    root["semantic"].contains("images") && root["semantic"]["images"].is_array()
                ? static_cast<int>(root["semantic"]["images"].size())
                : 0;

        const std::filesystem::path tmpImg = GetTempDir() / "demo.png";
        if (std::filesystem::exists(tmpImg)) {
            std::filesystem::remove(tmpImg);
        }
        if (!WriteDemoPng(tmpImg) || !std::filesystem::exists(tmpImg)) {
            std::cout << "ERROR: failed to prepare demo image\n";
            return 1;
        }

        nlohmann::json ops = nlohmann::json::array();
        // Keep the image paragraph short so it's visually obvious in the output.
        ops.push_back({
            {"type", "set_paragraph_text"},
            {"paragraph_index", 1},
            {"text", "IMG: {{IMG_1}} "}
        });
        // Do replace_text in another paragraph to avoid "image appended at end of run" confusion.
        ops.push_back({
            {"type", "set_paragraph_text"},
            {"paragraph_index", 2},
            {"text", "Hello world"}
        });
        ops.push_back({
            {"type", "replace_text"},
            {"paragraph_index", 2},
            {"find", "world"},
            {"replace", "OfficeHelperCpp"},
            {"replace_all", false}
        });
        ops.push_back({
            {"type", "insert_image"},
            {"placeholder_text", "{{IMG_1}}"},
            {"remove_placeholder", true},
            {"image_path", ToUtf8String(tmpImg)},
            {"width_emu", 1905000},
            {"height_emu", 1143000}
        });

        if (FindTableCellTargetOrZeroBased(root) == 1) {
            ops.push_back({
                {"type", "set_table_cell_text"},
                {"table_index", 1},
                {"row_index", 1},
                {"col_index", 1},
                {"text", "X_TABLE"}
            });
        } else {
            std::cout << "NOTE: input has no semantic.tables; skip set_table_cell_text demo op.\n";
        }

        root["operations"] = ops;

        if (std::filesystem::exists(outDocx)) {
            std::filesystem::remove(outDocx);
        }

        const bool ok = OfficeHelperWrapper::WriteWordFromJson(root.dump(2), ToUtf8String(outDocx));
        std::cout << (ok ? "OK\n" : "FAIL\n");
        if (!ok) {
            return 1;
        }
        std::cout << "input=" << ToUtf8String(inDocx) << "\n";
        std::cout << "output=" << ToUtf8String(outDocx) << "\n";

        const std::string afterText = OfficeHelperWrapper::AnalyzeWordToCanonicalJson(ToUtf8String(outDocx));
        const nlohmann::json after = nlohmann::json::parse(afterText, nullptr, false);
        if (after.is_discarded() || (after.contains("error") && after["error"].is_string())) {
            std::cout << "NOTE: re-analyze failed (but docx write succeeded)\n";
            return 0;
        }

        const int imagesAfter =
            after.contains("semantic") && after["semantic"].is_object() &&
                    after["semantic"].contains("images") && after["semantic"]["images"].is_array()
                ? static_cast<int>(after["semantic"]["images"].size())
                : 0;
        std::cout << "semantic.images: " << imagesBefore << " -> " << imagesAfter << "\n";
        return 0;
    } catch (const std::exception& ex) {
        std::cout << "ERROR: exception: " << ex.what() << "\n";
        return 1;
    }
}
