#include "api/word_reader.hpp"

#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive.hpp"

#include <algorithm>
#include <filesystem>
#include <fstream>
#include <pugixml.hpp>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>
#ifdef _WIN32
#include <windows.h>
#endif

namespace OfficeHelper {

namespace {

nlohmann::json MakeErrorJson(const std::string& message) {
    return nlohmann::json{{"error", message}};
}

bool StartsWith(const std::string& value, const std::string& prefix) {
    return value.size() >= prefix.size() && value.compare(0, prefix.size(), prefix) == 0;
}

bool ContainsPath(const std::vector<std::string>& fileList, const std::string& path) {
    return std::find(fileList.begin(), fileList.end(), path) != fileList.end();
}

int CountOccurrences(const std::string& text, const std::string& token) {
    if (text.empty() || token.empty()) {
        return 0;
    }

    int count = 0;
    size_t pos = 0;
    while ((pos = text.find(token, pos)) != std::string::npos) {
        ++count;
        pos += token.size();
    }
    return count;
}

std::vector<std::string> FindByPrefix(
    const std::vector<std::string>& fileList,
    const std::string& prefix
) {
    std::vector<std::string> result;
    for (const auto& item : fileList) {
        if (StartsWith(item, prefix)) {
            result.push_back(item);
        }
    }
    return result;
}

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return qName;
    }
    return qName.substr(pos + 1);
}

std::string NormalizeZipPath(const std::string& rawPath) {
    if (rawPath.empty()) {
        return "";
    }

    std::string path = rawPath;
    std::replace(path.begin(), path.end(), '\\', '/');

    std::vector<std::string> parts;
    std::stringstream ss(path);
    std::string token;
    while (std::getline(ss, token, '/')) {
        if (token.empty() || token == ".") {
            continue;
        }
        if (token == "..") {
            if (!parts.empty()) {
                parts.pop_back();
            }
            continue;
        }
        parts.push_back(token);
    }

    std::ostringstream oss;
    for (size_t i = 0; i < parts.size(); ++i) {
        if (i > 0) {
            oss << "/";
        }
        oss << parts[i];
    }
    return oss.str();
}

std::string GetParentPath(const std::string& filePath) {
    const size_t pos = filePath.find_last_of('/');
    if (pos == std::string::npos) {
        return "";
    }
    return filePath.substr(0, pos);
}

std::string ResolveTargetPath(const std::string& sourcePartPath, const std::string& targetPath) {
    if (targetPath.empty()) {
        return "";
    }

    if (targetPath.front() == '/') {
        return NormalizeZipPath(targetPath.substr(1));
    }

    const std::string parent = GetParentPath(sourcePartPath);
    if (parent.empty()) {
        return NormalizeZipPath(targetPath);
    }
    return NormalizeZipPath(parent + "/" + targetPath);
}

std::unordered_map<std::string, std::string> ParseRelationships(const std::string& relsXml) {
    std::unordered_map<std::string, std::string> map;

    if (relsXml.empty()) {
        return map;
    }

    pugi::xml_document doc;
    if (!doc.load_string(relsXml.c_str())) {
        return map;
    }

    pugi::xml_node root = doc.document_element();
    for (pugi::xml_node child : root.children()) {
        if (GetLocalName(child.name()) != "Relationship") {
            continue;
        }
        const std::string id = child.attribute("Id").as_string("");
        const std::string target = child.attribute("Target").as_string("");
        const std::string mode = child.attribute("TargetMode").as_string("");
        if (id.empty() || target.empty()) {
            continue;
        }
        if (mode == "External") {
            continue;
        }
        map[id] = target;
    }

    return map;
}

std::string ExtractParagraphText(const pugi::xml_node& paragraph) {
    std::ostringstream oss;

    // WordprocessingML doesn't store layout-derived visual lines; we treat each paragraph as one "line".
    // Preserve explicit breaks/tabs inside the paragraph.
    const auto walk = [&](const auto& self, const pugi::xml_node& node) -> void {
        const std::string local = GetLocalName(node.name());
        if (local == "t") {
            oss << node.text().as_string();
        } else if (local == "tab") {
            oss << "\t";
        } else if (local == "br" || local == "cr") {
            oss << "\n";
        }

        for (pugi::xml_node child : node.children()) {
            self(self, child);
        }
    };

    for (pugi::xml_node child : paragraph.children()) {
        walk(walk, child);
    }

    return oss.str();
}

static nlohmann::json ExtractParagraphFormat(const pugi::xml_node& paragraph) {
    // Keep minimal for now; round-trip is guaranteed by package bytes.
    nlohmann::json fmt = nlohmann::json::object();
    bool hasPpr = false;
    for (pugi::xml_node child : paragraph.children()) {
        if (GetLocalName(child.name()) == "pPr") {
            hasPpr = true;
            break;
        }
    }
    fmt["has_pPr"] = hasPpr;
    return fmt;
}

static std::string NormalizePathStringToUtf8(const std::string& rawPath) {
    return PathCompat::NormalizeToUtf8(rawPath);
}

} // namespace

bool WordReader::Load(const std::string& filePath) {
    loaded_ = false;
    jsonCache_ = nlohmann::json::object();

    std::vector<uint8_t> docxBytes;

    if (filePath.empty()) {
        jsonCache_ = MakeErrorJson("文件路径不能为空");
        return false;
    }
    if (!FileIO::ReadAllBytes(filePath, docxBytes) || docxBytes.empty()) {
        jsonCache_ = MakeErrorJson("无法读取 Word 文件原始字节流: " + NormalizePathStringToUtf8(filePath));
        return false;
    }

    ZipArchive archive;
    if (!archive.Open(filePath)) {
        jsonCache_ = MakeErrorJson("无法打开 Word 文件(zip)");
        return false;
    }

    auto fileList = archive.ListFiles();
    if (fileList.empty()) {
        jsonCache_ = MakeErrorJson("Word 文件内容为空或无法枚举部件");
        return false;
    }
    std::sort(fileList.begin(), fileList.end());

    nlohmann::json root = nlohmann::json::object();
    root["format_version"] = "docx_roundtrip_v1";
    root["source_file"] = NormalizePathStringToUtf8(filePath);
    root["package_type"] = "docx";
    root["entry_count"] = static_cast<int>(fileList.size());

    nlohmann::json featureFlags = nlohmann::json::object();
    featureFlags["has_styles"] = ContainsPath(fileList, "word/styles.xml");
    featureFlags["has_numbering"] = ContainsPath(fileList, "word/numbering.xml");
    featureFlags["has_comments"] = ContainsPath(fileList, "word/comments.xml");
    featureFlags["has_footnotes"] = ContainsPath(fileList, "word/footnotes.xml");
    featureFlags["has_endnotes"] = ContainsPath(fileList, "word/endnotes.xml");
    featureFlags["has_headers"] = !FindByPrefix(fileList, "word/header").empty();
    featureFlags["has_footers"] = !FindByPrefix(fileList, "word/footer").empty();
    featureFlags["has_images"] = !FindByPrefix(fileList, "word/media/").empty();
    featureFlags["has_charts"] = !FindByPrefix(fileList, "word/charts/").empty();
    featureFlags["has_embeddings"] = !FindByPrefix(fileList, "word/embeddings/").empty();

    const std::string documentXml = archive.ReadFile("word/document.xml");
    nlohmann::json blocksSummary = nlohmann::json::object();
    blocksSummary["paragraph_count"] = CountOccurrences(documentXml, "<w:p");
    blocksSummary["run_count"] = CountOccurrences(documentXml, "<w:r");
    blocksSummary["text_count"] = CountOccurrences(documentXml, "<w:t");
    blocksSummary["table_count"] = CountOccurrences(documentXml, "<w:tbl");
    blocksSummary["hyperlink_count"] = CountOccurrences(documentXml, "<w:hyperlink");
    blocksSummary["drawing_count"] = CountOccurrences(documentXml, "<w:drawing");
    blocksSummary["bookmark_count"] = CountOccurrences(documentXml, "<w:bookmarkStart");
    blocksSummary["section_count"] = CountOccurrences(documentXml, "<w:sectPr");

    root["document"] = {
        {"feature_flags", featureFlags},
        {"blocks_summary", blocksSummary},
        {"implementation_phase", "stage_2_roundtrip_package_plus_semantic_v1"}
    };

    // Package-level bytes for exact round-trip (A.docx -> A.json -> A.docx byte-identical).
    nlohmann::json entriesManifest = nlohmann::json::array();
    for (const auto& f : fileList) {
        entriesManifest.push_back({{"path", f}});
    }

    root["package"] = {
        {"docx_size_bytes", static_cast<int>(docxBytes.size())},
        {"docx_bytes_base64", Base64::Encode(docxBytes)},
        {"entries_manifest", entriesManifest},
        {"can_restore_exact_bytes", true}
    };

    // Semantic view (editable projection): paragraphs-as-lines + image binaries referenced by document.xml.
    // Note: Word doesn't persist layout-driven "visual line breaks"; this view treats each top-level paragraph as one line.
    nlohmann::json semantic = nlohmann::json::object();
    semantic["lines"] = nlohmann::json::array();
    semantic["body_blocks"] = nlohmann::json::array();
    semantic["images"] = nlohmann::json::array();
    semantic["tables"] = nlohmann::json::array();

    pugi::xml_document doc;
    if (doc.load_string(documentXml.c_str())) {
        pugi::xml_node body;
        const pugi::xpath_node_set bodies =
            doc.select_nodes("/*[local-name()='document']/*[local-name()='body']");
        if (!bodies.empty()) {
            body = bodies.first().node();
        }

        int paragraphIndex = 0;
        int blockIndex = 0;

        for (pugi::xml_node child : body.children()) {
            const std::string local = GetLocalName(child.name());
            ++blockIndex;

            if (local == "p") {
                ++paragraphIndex;
                semantic["lines"].push_back({
                    {"line_num", paragraphIndex},
                    {"paragraph_index", paragraphIndex},
                    {"line_text", ExtractParagraphText(child)},
                    {"line_format", ExtractParagraphFormat(child)}
                });
                semantic["body_blocks"].push_back({
                    {"block_index", blockIndex},
                    {"type", "paragraph"},
                    {"paragraph_index", paragraphIndex}
                });
                continue;
            }

            if (local == "tbl") {
                semantic["body_blocks"].push_back({
                    {"block_index", blockIndex},
                    {"type", "table"}
                });
                continue;
            }

            if (local == "sectPr") {
                semantic["body_blocks"].push_back({
                    {"block_index", blockIndex},
                    {"type", "section_properties"}
                });
                continue;
            }
        }

        // Tables: addressable order is document.xml appearance order inside body.
        int tableIndex = 0;
        const pugi::xpath_node_set tableNodes =
            doc.select_nodes("/*[local-name()='document']/*[local-name()='body']//*[local-name()='tbl']");
        for (const auto& xpathNode : tableNodes) {
            const pugi::xml_node tbl = xpathNode.node();
            if (!tbl) {
                continue;
            }

            ++tableIndex;
            int rows = 0;
            int cols = 0;
            nlohmann::json cells = nlohmann::json::array();

            int rowIndex = 0;
            for (pugi::xml_node rowNode : tbl.children()) {
                if (GetLocalName(rowNode.name()) != "tr") {
                    continue;
                }
                ++rowIndex;
                ++rows;

                int colIndex = 0;
                for (pugi::xml_node cellNode : rowNode.children()) {
                    if (GetLocalName(cellNode.name()) != "tc") {
                        continue;
                    }
                    ++colIndex;
                    cols = (std::max)(cols, colIndex);

                    std::ostringstream textOss;
                    bool firstPara = true;
                    for (pugi::xml_node cellChild : cellNode.children()) {
                        if (GetLocalName(cellChild.name()) != "p") {
                            continue;
                        }
                        if (!firstPara) {
                            textOss << "\n";
                        }
                        firstPara = false;
                        textOss << ExtractParagraphText(cellChild);
                    }

                    cells.push_back({
                        {"row_index", rowIndex},
                        {"col_index", colIndex},
                        {"text", textOss.str()}
                    });
                }
            }

            semantic["tables"].push_back({
                {"table_index", tableIndex},
                {"rows", rows},
                {"cols", cols},
                {"cells", cells}
            });
        }

        const std::string relsPath = "word/_rels/document.xml.rels";
        if (archive.FileExists(relsPath)) {
            const auto rels = ParseRelationships(archive.ReadFile(relsPath));

            std::unordered_set<std::string> embedIds;
            const auto walk = [&](const auto& self, const pugi::xml_node& node) -> void {
                for (pugi::xml_attribute attr : node.attributes()) {
                    if (GetLocalName(attr.name()) != "embed") {
                        continue;
                    }
                    const std::string value = attr.as_string("");
                    if (!value.empty()) {
                        embedIds.insert(value);
                    }
                }

                for (pugi::xml_node child : node.children()) {
                    self(self, child);
                }
            };

            const pugi::xml_node rootNode = doc.document_element();
            if (rootNode) {
                walk(walk, rootNode);
            }

            for (const auto& rid : embedIds) {
                const auto it = rels.find(rid);
                if (it == rels.end()) {
                    continue;
                }
                const std::string target = ResolveTargetPath("word/document.xml", it->second);
                if (target.rfind("word/media/", 0) != 0) {
                    continue;
                }
                const std::vector<uint8_t> bytes = archive.ReadBinaryFile(target);
                if (bytes.empty()) {
                    continue;
                }
                semantic["images"].push_back({
                    {"relationship_id", rid},
                    {"part_path", target},
                    {"data_base64", Base64::Encode(bytes)}
                });
            }
        }
    }

    root["semantic"] = std::move(semantic);

    nlohmann::json passthrough = nlohmann::json::array();
    const std::vector<std::string> passthroughPrefixes = {
        "word/header",
        "word/footer",
        "word/footnotes.xml",
        "word/endnotes.xml",
        "word/comments",
        "word/charts/",
        "word/embeddings/",
        "customXml/"
    };

    for (const auto& file : fileList) {
        for (const auto& prefix : passthroughPrefixes) {
            if (StartsWith(file, prefix)) {
                passthrough.push_back(file);
                break;
            }
        }
    }

    root["raw_parts"] = {
        {"passthrough", passthrough},
        {"can_roundtrip_with_passthrough", true}
    };

    root["writer_support"] = {
        {"supported_operations", nlohmann::json::array({"set_paragraph_text", "replace_text", "set_table_cell_text", "insert_image"})},
        {"notes", "json2docx: 若存在 package.docx_bytes_base64 且无 operations，则直接写出原始字节流实现 100% 无损还原；若包含 operations，则在该包基础上最小修改并回写 ZIP。"}
    };

    filePath_ = filePath;
    jsonCache_ = std::move(root);
    loaded_ = true;
    return true;
}

std::string WordReader::ToJson() const {
    if (!loaded_) {
        return MakeErrorJson("未加载 Word 文件").dump();
    }
    return jsonCache_.dump(2);
}

bool WordReader::SaveToJson(const std::string& outputPath) const {
    if (!loaded_ || outputPath.empty()) {
        return false;
    }

    // Use FileIO so UTF-8 paths (e.g. Chinese filenames on Windows) work reliably.
    const std::string jsonText = jsonCache_.dump(2);
    const std::vector<uint8_t> bytes(jsonText.begin(), jsonText.end());
    return FileIO::WriteAllBytes(outputPath, bytes);
}

std::string WordReader::ReadToJson(const std::string& filePath) {
    WordReader reader;
    if (!reader.Load(filePath)) {
        return reader.jsonCache_.is_object()
                   ? reader.jsonCache_.dump()
                   : MakeErrorJson("读取 Word 失败").dump();
    }
    return reader.ToJson();
}

} // namespace OfficeHelper
