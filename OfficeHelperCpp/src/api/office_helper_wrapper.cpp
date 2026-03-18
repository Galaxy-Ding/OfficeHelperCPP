#include "api/office_helper_wrapper.hpp"

#include "api/excel_reader.hpp"
#include "api/excel_writer.hpp"
#include "api/powerpoint_reader.hpp"
#include "api/powerpoint_writer.hpp"
#include "api/word_reader.hpp"
#include "api/word_template_filler.hpp"
#include "api/word_writer.hpp"
#include "core/validators/json_diff_validator.hpp"
#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include "utils/sha256.hpp"
#include "utils/zip_archive.hpp"

#include <algorithm>
#include <chrono>
#include <filesystem>
#include <fstream>
#include <nlohmann/json.hpp>
#include <pugixml.hpp>
#include <sstream>
#include <unordered_map>
#include <unordered_set>

namespace OfficeHelper {

namespace {

std::string MakeErrorJson(const std::string& message) {
    try {
        nlohmann::json err = {
            {"error", message}
        };
        return err.dump();
    } catch (...) {
        return "{\"error\":\"encoding_error\"}";
    }
}

bool ReadFileUtf8(const std::string& filePath, std::string& content) {
    std::vector<uint8_t> bytes;
    if (!FileIO::ReadAllBytes(filePath, bytes)) {
        return false;
    }
    content.assign(reinterpret_cast<const char*>(bytes.data()), bytes.size());
    return true;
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

    if (sourcePartPath == "/" || sourcePartPath.empty()) {
        return NormalizeZipPath(targetPath);
    }

    const std::string parent = GetParentPath(sourcePartPath);
    if (parent.empty()) {
        return NormalizeZipPath(targetPath);
    }
    return NormalizeZipPath(parent + "/" + targetPath);
}

std::string GetAttributeByLocalName(pugi::xml_node node, const std::string& localName) {
    for (const pugi::xml_attribute attr : node.attributes()) {
        if (GetLocalName(attr.name()) == localName) {
            return attr.value();
        }
    }
    return "";
}

std::string NowIso8601Utc() {
    using namespace std::chrono;
    const auto now = system_clock::now();
    const std::time_t t = system_clock::to_time_t(now);
    std::tm tm{};
#ifdef _WIN32
    gmtime_s(&tm, &t);
#else
    gmtime_r(&t, &tm);
#endif
    char buf[32] = {};
    std::strftime(buf, sizeof(buf), "%Y-%m-%dT%H:%M:%SZ", &tm);
    return std::string(buf);
}

struct ParsedContentTypes {
    std::vector<std::pair<std::string, std::string>> defaults;  // (extension, contentType)
    std::vector<std::pair<std::string, std::string>> overrides; // (partNameWithSlash, contentType)
    std::unordered_map<std::string, std::string> defaultByExtLower;
    std::unordered_map<std::string, std::string> overrideByPart; // normalized part path (no leading slash) -> contentType
};

bool ParseContentTypesXml(const std::string& xml, ParsedContentTypes& out) {
    out = ParsedContentTypes();
    if (xml.empty()) {
        return false;
    }

    pugi::xml_document doc;
    if (!doc.load_string(xml.c_str())) {
        return false;
    }

    pugi::xml_node root = doc.document_element();
    if (!root) {
        return false;
    }

    for (pugi::xml_node child : root.children()) {
        const std::string ln = GetLocalName(child.name());
        if (ln == "Default") {
            std::string ext = child.attribute("Extension").as_string("");
            const std::string ct = child.attribute("ContentType").as_string("");
            if (ext.empty() || ct.empty()) {
                continue;
            }
            std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) {
                return static_cast<char>(std::tolower(c));
            });
            out.defaults.emplace_back(ext, ct);
            out.defaultByExtLower[ext] = ct;
            continue;
        }
        if (ln == "Override") {
            std::string partName = child.attribute("PartName").as_string("");
            const std::string ct = child.attribute("ContentType").as_string("");
            if (partName.empty() || ct.empty()) {
                continue;
            }
            out.overrides.emplace_back(partName, ct);
            if (!partName.empty() && partName.front() == '/') {
                partName = partName.substr(1);
            }
            const std::string normalized = NormalizeZipPath(partName);
            if (!normalized.empty()) {
                out.overrideByPart[normalized] = ct;
            }
            continue;
        }
    }

    return true;
}

std::string GuessContentTypeForPart(const std::string& partPath, const ParsedContentTypes& ct) {
    const std::string normalized = NormalizeZipPath(partPath);
    if (normalized.empty()) {
        return "application/octet-stream";
    }

    auto it = ct.overrideByPart.find(normalized);
    if (it != ct.overrideByPart.end()) {
        return it->second;
    }

    const size_t dot = normalized.find_last_of('.');
    if (dot == std::string::npos || dot + 1 >= normalized.size()) {
        return "application/octet-stream";
    }
    std::string ext = normalized.substr(dot + 1);
    std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) {
        return static_cast<char>(std::tolower(c));
    });
    auto dit = ct.defaultByExtLower.find(ext);
    if (dit != ct.defaultByExtLower.end()) {
        return dit->second;
    }
    return "application/octet-stream";
}

std::string OwnerPartFromRelsPath(const std::string& relsPath) {
    const std::string p = NormalizeZipPath(relsPath);
    if (p == "_rels/.rels") {
        return "/";
    }

    const std::string marker = "/_rels/";
    const size_t markerPos = p.find(marker);
    if (markerPos == std::string::npos) {
        return "";
    }
    const std::string prefix = p.substr(0, markerPos);
    const std::string relsFileName = p.substr(markerPos + marker.size());
    if (relsFileName.size() <= 5 || relsFileName.substr(relsFileName.size() - 5) != ".rels") {
        return "";
    }
    const std::string ownerFileName = relsFileName.substr(0, relsFileName.size() - 5);
    if (prefix.empty()) {
        return NormalizeZipPath(ownerFileName);
    }
    return NormalizeZipPath(prefix + "/" + ownerFileName);
}

bool ParseCellRef(const std::string& raw, int& outRow, int& outCol) {
    outRow = 0;
    outCol = 0;
    if (raw.empty()) {
        return false;
    }

    std::string ref;
    ref.reserve(raw.size());
    for (const char ch : raw) {
        if (ch == '$') {
            continue;
        }
        ref.push_back(static_cast<char>(std::toupper(static_cast<unsigned char>(ch))));
    }

    size_t i = 0;
    while (i < ref.size() && std::isalpha(static_cast<unsigned char>(ref[i])) != 0) {
        ++i;
    }
    if (i == 0 || i >= ref.size()) {
        return false;
    }

    int col = 0;
    for (size_t j = 0; j < i; ++j) {
        const char c = ref[j];
        if (c < 'A' || c > 'Z') {
            return false;
        }
        col = col * 26 + (c - 'A' + 1);
    }

    int row = 0;
    try {
        row = std::stoi(ref.substr(i));
    } catch (...) {
        return false;
    }
    if (row <= 0 || col <= 0) {
        return false;
    }
    outRow = row;
    outCol = col;
    return true;
}

double ParseNumberOrNaN(const std::string& raw, bool& ok) {
    ok = false;
    if (raw.empty()) {
        return 0.0;
    }
    try {
        size_t idx = 0;
        const double v = std::stod(raw, &idx);
        ok = (idx == raw.size());
        return v;
    } catch (...) {
        ok = false;
        return 0.0;
    }
}

} // namespace

std::string OfficeHelperWrapper::AnalyzePowerPoint(const std::string& filePath) {
    return AnalyzePowerPointToCanonicalJson(filePath);
}

std::string OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(const std::string& filePath) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath)) {
            return MakeErrorJson("加载文件失败");
        }
        return reader->ToJson();
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析文件时出错: ") + ex.what());
    }
}

std::string OfficeHelperWrapper::AnalyzePowerPointToCanonicalCompatJson(
    const std::string& filePath,
    const CompatibilityOptions& options
) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath, options)) {
            return MakeErrorJson("加载文件失败");
        }
        return reader->ToJsonWithCompatView(options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析文件时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::AnalyzePowerPointToFile(
    const std::string& filePath,
    const std::string& outputPath
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }
        if (!PathCompat::Exists(filePath)) {
            return false;
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath)) {
            return false;
        }
        return reader->SaveToJson(outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::AnalyzePowerPointToCanonicalCompatJsonFile(
    const std::string& filePath,
    const std::string& outputPath,
    const CompatibilityOptions& options
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }
        if (!PathCompat::Exists(filePath)) {
            return false;
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath, options)) {
            return false;
        }
        return reader->SaveToJsonWithCompatView(outputPath, options);
    } catch (...) {
        return false;
    }
}

std::string OfficeHelperWrapper::AnalyzePowerPointToLegacyJson(
    const std::string& filePath,
    const CompatibilityOptions& options
) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath, options)) {
            return MakeErrorJson("加载文件失败");
        }
        return reader->ToLegacyJson(options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析文件时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::AnalyzePowerPointToLegacyJsonFile(
    const std::string& filePath,
    const std::string& outputPath,
    const CompatibilityOptions& options
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }
        if (!PathCompat::Exists(filePath)) {
            return false;
        }

        auto reader = std::make_unique<PowerPointReader>();
        if (!reader->Load(filePath, options)) {
            return false;
        }
        return reader->SaveToLegacyJson(outputPath, options);
    } catch (...) {
        return false;
    }
}

std::string OfficeHelperWrapper::CompareWithLegacyJson(
    const std::string& generatedJson,
    const std::string& baselineJson,
    const CompareOptions& options
) {
    try {
        if (generatedJson.empty()) {
            return MakeErrorJson("generated_json 不能为空");
        }
        if (baselineJson.empty()) {
            return MakeErrorJson("baseline_json 不能为空");
        }
        return JsonDiffValidator::CompareJson(generatedJson, baselineJson, options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("比较JSON时出错: ") + ex.what());
    }
}

std::string OfficeHelperWrapper::CompareWithLegacyJsonFiles(
    const std::string& generatedJsonPath,
    const std::string& baselineJsonPath,
    const CompareOptions& options
) {
    try {
        if (generatedJsonPath.empty() || baselineJsonPath.empty()) {
            return MakeErrorJson("generated_json_path 和 baseline_json_path 不能为空");
        }
        if (!PathCompat::Exists(generatedJsonPath)) {
            return MakeErrorJson("生成JSON文件不存在: " + PathCompat::NormalizeToUtf8(generatedJsonPath));
        }
        if (!PathCompat::Exists(baselineJsonPath)) {
            return MakeErrorJson("基线JSON文件不存在: " + PathCompat::NormalizeToUtf8(baselineJsonPath));
        }

        std::string generatedJson;
        std::string baselineJson;
        if (!ReadFileUtf8(generatedJsonPath, generatedJson)) {
            return MakeErrorJson("读取生成JSON文件失败: " + PathCompat::NormalizeToUtf8(generatedJsonPath));
        }
        if (!ReadFileUtf8(baselineJsonPath, baselineJson)) {
            return MakeErrorJson("读取基线JSON文件失败: " + PathCompat::NormalizeToUtf8(baselineJsonPath));
        }
        return JsonDiffValidator::CompareJson(generatedJson, baselineJson, options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("比较JSON文件时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::WritePowerPointFromJson(
    const std::string& templatePath,
    const std::string& jsonData,
    const std::string& outputPath
) {
    try {
        if (templatePath.empty() || jsonData.empty() || outputPath.empty()) {
            Logger::Error("Parameters cannot be empty");
            return false;
        }

        if (!PathCompat::Exists(templatePath)) {
            Logger::Error("Template file does not exist: " + PathCompat::NormalizeToUtf8(templatePath));
            return false;
        }

        auto writer = std::make_unique<PowerPointWriter>();

        if (!writer->OpenFromTemplate(templatePath)) {
            Logger::Error("Failed to open template file");
            return false;
        }

        if (!writer->WriteFromJson(jsonData)) {
            Logger::Error("Failed to write content from JSON");
            return false;
        }

        return writer->SaveAs(outputPath);
    } catch (const std::exception& ex) {
        Logger::Error(std::string("WritePowerPointFromJson exception: ") + ex.what());
        return false;
    }
}

std::string OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(const std::string& filePath) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        ExcelReader reader;
        if (!reader.Load(filePath)) {
            return MakeErrorJson("加载 Excel 文件失败");
        }
        return reader.ToJson();
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析 Excel 时出错: ") + ex.what());
    }
}

std::string OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(
    const std::string& filePath,
    const ExcelReadOptions& options
) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        ExcelReader reader;
        if (!reader.Load(filePath, options)) {
            return MakeErrorJson("加载 Excel 文件失败");
        }
        return reader.ToJson();
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析 Excel 时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::AnalyzeExcelToFile(
    const std::string& filePath,
    const std::string& outputPath
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }
        if (!PathCompat::Exists(filePath)) {
            return false;
        }

        ExcelReader reader;
        if (!reader.Load(filePath)) {
            return false;
        }
        return reader.SaveToJson(outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::AnalyzeExcelToFile(
    const std::string& filePath,
    const std::string& outputPath,
    const ExcelReadOptions& options
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }
        if (!PathCompat::Exists(filePath)) {
            return false;
        }

        ExcelReader reader;
        if (!reader.Load(filePath, options)) {
            return false;
        }
        return reader.SaveToJson(outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::WriteExcelFromJson(
    const std::string& jsonData,
    const std::string& outputPath
) {
    try {
        if (jsonData.empty() || outputPath.empty()) {
            return false;
        }
        ExcelWriter writer;
        return writer.WriteFromJson(jsonData, outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::WriteExcelFromJsonFile(
    const std::string& jsonPath,
    const std::string& outputPath
) {
    try {
        if (jsonPath.empty() || outputPath.empty()) {
            return false;
        }
        return ExcelWriter::WriteFromJsonFile(jsonPath, outputPath);
    } catch (...) {
        return false;
    }
}

std::string OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(
    const std::string& filePath,
    const ExcelReadOptions& options
) {
    try {
        if (filePath.empty()) {
            return MakeErrorJson("文件路径不能为空");
        }
        if (!PathCompat::Exists(filePath)) {
            return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        }

        std::vector<uint8_t> fileBytes;
        if (!FileIO::ReadAllBytes(filePath, fileBytes) || fileBytes.empty()) {
            return MakeErrorJson("无法读取 Excel 文件原始字节流: " + PathCompat::NormalizeToUtf8(filePath));
        }

        ZipArchive archive;
        if (!archive.Open(filePath)) {
            return MakeErrorJson("无法打开 Excel 文件(zip)");
        }

        std::vector<std::string> fileList = archive.ListFiles();
        if (fileList.empty()) {
            return MakeErrorJson("Excel 文件内容为空或无法枚举部件");
        }
        for (auto& f : fileList) {
            f = NormalizeZipPath(f);
        }
        fileList.erase(std::remove_if(fileList.begin(), fileList.end(),
                                      [](const std::string& s) { return s.empty(); }),
                       fileList.end());
        std::sort(fileList.begin(), fileList.end());

        const std::string contentTypesXml = archive.ReadFile("[Content_Types].xml");
        ParsedContentTypes parsedCt;
        (void)ParseContentTypesXml(contentTypesXml, parsedCt);

        nlohmann::json relationships = nlohmann::json::array();
        for (const auto& f : fileList) {
            if (f.size() < 5 || f.substr(f.size() - 5) != ".rels") {
                continue;
            }

            const std::string owner = OwnerPartFromRelsPath(f);
            const std::string relsXml = archive.ReadFile(f);
            if (relsXml.empty()) {
                continue;
            }

            pugi::xml_document relsDoc;
            if (!relsDoc.load_string(relsXml.c_str())) {
                continue;
            }

            pugi::xml_node relsRoot = relsDoc.document_element();
            for (pugi::xml_node relNode : relsRoot.children()) {
                if (GetLocalName(relNode.name()) != "Relationship") {
                    continue;
                }

                const std::string id = relNode.attribute("Id").as_string("");
                const std::string type = relNode.attribute("Type").as_string("");
                const std::string target = relNode.attribute("Target").as_string("");
                const std::string targetMode = relNode.attribute("TargetMode").as_string("");
                if (id.empty() || type.empty() || target.empty()) {
                    continue;
                }

                nlohmann::json r = nlohmann::json::object();
                r["sourcePart"] = owner.empty() ? "/" : owner;
                r["id"] = id;
                r["type"] = type;

                if (targetMode == "External") {
                    r["target"] = target;
                    r["targetMode"] = "External";
                } else {
                    const std::string resolved = ResolveTargetPath(owner.empty() ? "/" : owner, target);
                    r["target"] = resolved.empty() ? target : resolved;
                }

                relationships.push_back(std::move(r));
            }
        }

        nlohmann::json ctDefaults = nlohmann::json::array();
        for (const auto& kv : parsedCt.defaults) {
            ctDefaults.push_back({{"extension", kv.first}, {"contentType", kv.second}});
        }
        nlohmann::json ctOverrides = nlohmann::json::array();
        for (const auto& kv : parsedCt.overrides) {
            ctOverrides.push_back({{"partName", kv.first}, {"contentType", kv.second}});
        }

        nlohmann::json parts = nlohmann::json::array();
        for (const auto& f : fileList) {
            const std::vector<uint8_t> bytes = archive.ReadBinaryFile(f);
            const std::string sha = Sha256::HashToHex(bytes);
            const std::string ct = GuessContentTypeForPart(f, parsedCt);

            nlohmann::json p = nlohmann::json::object();
            p["path"] = f;
            p["contentType"] = ct;
            p["sha256"] = sha;
            p["storage"] = {{"inlineBase64", Base64::Encode(bytes)}};
            parts.push_back(std::move(p));
        }

        const std::string workbookXml = archive.ReadFile("xl/workbook.xml");
        const std::string workbookRelsXml = archive.ReadFile("xl/_rels/workbook.xml.rels");
        if (workbookXml.empty() || workbookRelsXml.empty()) {
            return MakeErrorJson("缺少 xl/workbook.xml 或 xl/_rels/workbook.xml.rels");
        }

        std::unordered_map<std::string, std::string> sheetRidToPartPath;
        {
            pugi::xml_document relsDoc;
            if (!relsDoc.load_string(workbookRelsXml.c_str())) {
                return MakeErrorJson("解析 xl/_rels/workbook.xml.rels 失败");
            }
            pugi::xml_node relsRoot = relsDoc.document_element();
            for (pugi::xml_node relNode : relsRoot.children()) {
                if (GetLocalName(relNode.name()) != "Relationship") {
                    continue;
                }
                const std::string id = relNode.attribute("Id").as_string("");
                const std::string type = relNode.attribute("Type").as_string("");
                const std::string target = relNode.attribute("Target").as_string("");
                if (id.empty() || type.empty() || target.empty()) {
                    continue;
                }
                if (type.find("/worksheet") == std::string::npos) {
                    continue;
                }
                sheetRidToPartPath[id] = ResolveTargetPath("xl/workbook.xml", target);
            }
        }

        nlohmann::json workbookSheets = nlohmann::json::array();
        nlohmann::json v0Sheets = nlohmann::json::array();
        {
            pugi::xml_document wbDoc;
            if (!wbDoc.load_string(workbookXml.c_str())) {
                return MakeErrorJson("解析 xl/workbook.xml 失败");
            }
            pugi::xml_node wbRoot = wbDoc.document_element();
            pugi::xml_node sheetsNode;
            for (pugi::xml_node child : wbRoot.children()) {
                if (GetLocalName(child.name()) == "sheets") {
                    sheetsNode = child;
                    break;
                }
            }
            if (!sheetsNode) {
                return MakeErrorJson("xl/workbook.xml 缺少 sheets 节点");
            }

            int orderIndex = 0;
            for (pugi::xml_node sheetNode : sheetsNode.children()) {
                if (GetLocalName(sheetNode.name()) != "sheet") {
                    continue;
                }

                const std::string name = sheetNode.attribute("name").as_string("");
                const int sheetId = sheetNode.attribute("sheetId").as_int(0);
                std::string state = sheetNode.attribute("state").as_string("");
                if (state.empty()) {
                    state = "visible";
                }
                const std::string rid = GetAttributeByLocalName(sheetNode, "id"); // r:id
                std::string partPath;
                auto it = sheetRidToPartPath.find(rid);
                if (it != sheetRidToPartPath.end()) {
                    partPath = it->second;
                }

                nlohmann::json ws = nlohmann::json::object();
                ws["name"] = name;
                ws["sheetId"] = sheetId;
                ws["state"] = state;
                if (!partPath.empty()) {
                    ws["partPath"] = partPath;
                }
                workbookSheets.push_back(ws);

                nlohmann::json sh = nlohmann::json::object();
                sh["name"] = name;
                sh["index"] = orderIndex;
                sh["state"] = state;
                if (!partPath.empty()) {
                    sh["partPath"] = partPath;
                }
                sh["rows"] = nlohmann::json::array();
                v0Sheets.push_back(std::move(sh));
                ++orderIndex;
            }
        }

        // Load semantic (canonical) view and map to v0 rows/cells.
        nlohmann::json canonical;
        try {
            ExcelReader reader;
            if (reader.Load(filePath, options)) {
                canonical = nlohmann::json::parse(reader.ToJson(), nullptr, false);
            }
        } catch (...) {
            canonical = nlohmann::json();
        }

        if (canonical.is_object() && canonical.contains("sheets") && canonical["sheets"].is_array()) {
            std::vector<nlohmann::json*> v0ByIndex;
            v0ByIndex.reserve(v0Sheets.size());
            for (auto& s : v0Sheets) {
                v0ByIndex.push_back(&s);
            }

            for (const auto& s : canonical["sheets"]) {
                if (!s.is_object()) {
                    continue;
                }
                const int sheetIndex = s.value("sheet_index", 0);
                if (sheetIndex <= 0 || static_cast<size_t>(sheetIndex) > v0ByIndex.size()) {
                    continue;
                }
                nlohmann::json& targetSheet = *v0ByIndex[static_cast<size_t>(sheetIndex - 1)];

                if (s.contains("merge_cells") && s["merge_cells"].is_array()) {
                    nlohmann::json merged = nlohmann::json::array();
                    for (const auto& m : s["merge_cells"]) {
                        if (m.is_string()) {
                            merged.push_back(m.get<std::string>());
                        }
                    }
                    if (!merged.empty()) {
                        targetSheet["mergedCells"] = std::move(merged);
                    }
                }

                if (s.contains("cells") && s["cells"].is_object()) {
                    std::unordered_map<int, std::vector<std::pair<int, nlohmann::json>>> cellsByRow;
                    cellsByRow.reserve(static_cast<size_t>(s["cells"].size()));

                    for (auto it = s["cells"].begin(); it != s["cells"].end(); ++it) {
                        const std::string addr = it.key();
                        const nlohmann::json cellOld = it.value();
                        if (!cellOld.is_object()) {
                            continue;
                        }

                        int row = 0;
                        int col = 0;
                        if (!ParseCellRef(addr, row, col)) {
                            continue;
                        }

                        nlohmann::json cell = nlohmann::json::object();
                        cell["addr"] = addr;

                        if (cellOld.contains("s") && cellOld["s"].is_number_integer()) {
                            cell["styleRef"] = {{"xfId", cellOld["s"].get<int>()}};
                        }

                        const std::string t = cellOld.value("t", "");
                        const bool hasFormula = cellOld.contains("f") && cellOld["f"].is_string() &&
                                                !cellOld["f"].get<std::string>().empty();
                        if (hasFormula) {
                            cell["type"] = "formula";
                            cell["formula"] = cellOld["f"].get<std::string>();
                        } else if (t == "b") {
                            cell["type"] = "b";
                        } else if (t == "e") {
                            cell["type"] = "e";
                        } else if (t == "d") {
                            cell["type"] = "d";
                        } else if (t == "s" || t == "inlineStr" || t == "str") {
                            cell["type"] = "s";
                        } else if (!t.empty()) {
                            cell["type"] = "s";
                            cell["raw"] = {{"ooxmlType", t}};
                        } else {
                            cell["type"] = cellOld.contains("v") ? "n" : "blank";
                        }

                        if (cellOld.contains("value") && cellOld["value"].is_string()) {
                            cell["v"] = cellOld["value"].get<std::string>();
                            cell["text"] = cellOld["value"].get<std::string>();
                        } else if (cellOld.contains("v") && cellOld["v"].is_string()) {
                            const std::string rawV = cellOld["v"].get<std::string>();
                            if (cell["type"] == "b") {
                                cell["v"] = (rawV == "1" || rawV == "true");
                            } else if (cell["type"] == "n" || cell["type"] == "formula") {
                                bool okNum = false;
                                const double num = ParseNumberOrNaN(rawV, okNum);
                                cell["v"] = okNum ? nlohmann::json(num) : nlohmann::json(rawV);
                            } else {
                                if (cell["type"] == "s" && t == "s") {
                                    cell["raw"] = cell.value("raw", nlohmann::json::object());
                                    cell["raw"]["sharedStringIndex"] = rawV;
                                }
                                cell["v"] = rawV;
                            }
                        }

                        cellsByRow[row].push_back({col, std::move(cell)});
                    }

                    std::vector<int> rows;
                    rows.reserve(cellsByRow.size());
                    for (const auto& kv : cellsByRow) {
                        rows.push_back(kv.first);
                    }
                    std::sort(rows.begin(), rows.end());

                    nlohmann::json outRows = nlohmann::json::array();
                    for (const int r : rows) {
                        auto itRow = cellsByRow.find(r);
                        if (itRow == cellsByRow.end()) {
                            continue;
                        }

                        auto& vec = itRow->second;
                        std::sort(vec.begin(), vec.end(),
                                  [](const auto& a, const auto& b) { return a.first < b.first; });

                        nlohmann::json rowObj = nlohmann::json::object();
                        rowObj["r"] = r;
                        nlohmann::json cellArr = nlohmann::json::array();
                        for (auto& cc : vec) {
                            cellArr.push_back(std::move(cc.second));
                        }
                        rowObj["cells"] = std::move(cellArr);
                        outRows.push_back(std::move(rowObj));
                    }

                    targetSheet["rows"] = std::move(outRows);
                }
            }
        }

        const std::filesystem::path fsPath = PathCompat::ForRead(filePath);
        const std::string sourceFileName = PathCompat::ToUtf8String(fsPath.filename());
        const std::string sourceSha = Sha256::HashToHex(fileBytes);

        nlohmann::json root = nlohmann::json::object();
        root["formatVersion"] = "0.1.0";
        root["metadata"] = {
            {"generator", "OfficeHelperCpp"},
            {"generatedAt", NowIso8601Utc()},
            {"sourceFileName", sourceFileName},
            {"sourceSha256", sourceSha}
        };

        std::string ext = fsPath.extension().string();
        std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) {
            return static_cast<char>(std::tolower(c));
        });
        std::string fmt = "unknown";
        if (ext == ".xlsx") fmt = "xlsx";
        else if (ext == ".xlsm") fmt = "xlsm";
        else if (ext == ".xltx") fmt = "xltx";
        else if (ext == ".xltm") fmt = "xltm";

        root["package"] = {
            {"format", fmt},
            {"storage", {{"mode", "inline"}}},
            {"parts", std::move(parts)},
            {"relationships", std::move(relationships)},
            {"contentTypes", {{"defaults", std::move(ctDefaults)}, {"overrides", std::move(ctOverrides)}}}
        };

        root["workbook"] = {
            {"sheets", std::move(workbookSheets)}
        };
        root["sheets"] = std::move(v0Sheets);

        return root.dump(2);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("导出 ExcelJsonV0 时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0ToFile(
    const std::string& filePath,
    const std::string& outputJsonPath,
    const ExcelReadOptions& options,
    const std::string& storageMode,
    const std::string& sidecarDir
) {
    try {
        if (filePath.empty() || outputJsonPath.empty()) {
            return false;
        }

        const std::string mode = storageMode.empty() ? "inline" : storageMode;
        if (mode != "inline" && mode != "sidecar") {
            return false;
        }

        // Base export is inline; for sidecar, we post-process parts to externalize payloads.
        const std::string jsonText = AnalyzeExcelToExcelJsonV0(filePath, options);
        if (jsonText.empty()) {
            return false;
        }

        nlohmann::json root = nlohmann::json::parse(jsonText, nullptr, false);
        if (root.is_discarded() || (root.is_object() && root.contains("error"))) {
            // Still write the error payload to outputJsonPath for diagnosability.
            const std::vector<uint8_t> bytes(jsonText.begin(), jsonText.end());
            (void)FileIO::WriteAllBytes(outputJsonPath, bytes);
            return false;
        }

        if (mode == "sidecar") {
            if (!root.contains("package") || !root["package"].is_object()) {
                return false;
            }
            auto& pkg = root["package"];
            if (!pkg.contains("parts") || !pkg["parts"].is_array()) {
                return false;
            }

            // Determine sidecar directory: default to "<json_filename>.sidecar" next to JSON.
            const std::filesystem::path outJsonFs = PathCompat::FromUtf8OrAcp(outputJsonPath);
            const std::filesystem::path outDir = outJsonFs.parent_path();

            const std::string sidecarDirInJson =
                sidecarDir.empty()
                    ? (PathCompat::ToUtf8String(outJsonFs.filename()) + ".sidecar")
                    : sidecarDir;

            std::filesystem::path sidecarFs = PathCompat::FromUtf8OrAcp(sidecarDirInJson);
            if (sidecarFs.is_relative()) {
                sidecarFs = (outDir / sidecarFs).lexically_normal();
            } else {
                sidecarFs = sidecarFs.lexically_normal();
            }

            for (auto& part : pkg["parts"]) {
                if (!part.is_object()) {
                    return false;
                }
                if (!part.contains("path") || !part["path"].is_string()) {
                    return false;
                }
                const std::string partPathRaw = part["path"].get<std::string>();
                const std::string partPath = NormalizeZipPath(partPathRaw);
                if (partPath.empty()) {
                    return false;
                }

                if (!part.contains("storage") || !part["storage"].is_object()) {
                    return false;
                }
                auto& st = part["storage"];
                if (!st.contains("inlineBase64") || !st["inlineBase64"].is_string()) {
                    return false;
                }

                const std::string b64 = st["inlineBase64"].get<std::string>();
                const std::vector<uint8_t> bytes = Base64::Decode(b64);

                const std::filesystem::path relFs = PathCompat::FromUtf8OrAcp(partPath);
                if (relFs.is_absolute() || relFs.has_root_name() || relFs.has_root_directory()) {
                    return false;
                }
                const std::filesystem::path outPartPath = (sidecarFs / relFs).lexically_normal();
                if (!FileIO::WriteAllBytes(PathCompat::ToUtf8String(outPartPath), bytes)) {
                    return false;
                }

                // Replace inline payload with sidecar reference.
                st = nlohmann::json::object();
                st["sidecarPath"] = partPath;
            }

            pkg["storage"] = nlohmann::json::object();
            pkg["storage"]["mode"] = "sidecar";
            pkg["storage"]["sidecarDir"] = sidecarDirInJson;
        } else {
            if (root.contains("package") && root["package"].is_object()) {
                root["package"]["storage"] = nlohmann::json::object();
                root["package"]["storage"]["mode"] = "inline";
            }
        }

        const std::string outText = root.dump(2);
        const std::vector<uint8_t> outBytes(outText.begin(), outText.end());
        return FileIO::WriteAllBytes(outputJsonPath, outBytes);
    } catch (...) {
        return false;
    }
}

std::string OfficeHelperWrapper::VerifyExcelRoundtripL1(
    const std::string& originalFilePath,
    const std::string& roundtripFilePath
) {
    try {
        if (originalFilePath.empty() || roundtripFilePath.empty()) {
            return MakeErrorJson("originalFilePath 与 roundtripFilePath 不能为空");
        }
        if (!PathCompat::Exists(originalFilePath)) {
            return MakeErrorJson("original 文件不存在: " + PathCompat::NormalizeToUtf8(originalFilePath));
        }
        if (!PathCompat::Exists(roundtripFilePath)) {
            return MakeErrorJson("roundtrip 文件不存在: " + PathCompat::NormalizeToUtf8(roundtripFilePath));
        }

        auto hashParts = [](const std::string& path, std::unordered_map<std::string, std::string>& outHashes) -> bool {
            ZipArchive z;
            if (!z.Open(path)) {
                return false;
            }
            std::vector<std::string> files = z.ListFiles();
            for (auto& f : files) {
                f = NormalizeZipPath(f);
            }
            files.erase(std::remove_if(files.begin(), files.end(),
                                       [](const std::string& s) { return s.empty(); }),
                        files.end());

            outHashes.clear();
            outHashes.reserve(files.size());
            for (const auto& f : files) {
                const std::vector<uint8_t> bytes = z.ReadBinaryFile(f);
                outHashes[f] = Sha256::HashToHex(bytes);
            }
            return true;
        };

        std::unordered_map<std::string, std::string> a;
        std::unordered_map<std::string, std::string> b;
        if (!hashParts(originalFilePath, a)) {
            return MakeErrorJson("无法打开 original ZIP: " + PathCompat::NormalizeToUtf8(originalFilePath));
        }
        if (!hashParts(roundtripFilePath, b)) {
            return MakeErrorJson("无法打开 roundtrip ZIP: " + PathCompat::NormalizeToUtf8(roundtripFilePath));
        }

        nlohmann::json missing = nlohmann::json::array();
        nlohmann::json extra = nlohmann::json::array();
        nlohmann::json mismatched = nlohmann::json::array();

        for (const auto& kv : a) {
            auto it = b.find(kv.first);
            if (it == b.end()) {
                missing.push_back(kv.first);
                continue;
            }
            if (it->second != kv.second) {
                mismatched.push_back({
                    {"path", kv.first},
                    {"original_sha256", kv.second},
                    {"roundtrip_sha256", it->second}
                });
            }
        }

        for (const auto& kv : b) {
            if (a.find(kv.first) == a.end()) {
                extra.push_back(kv.first);
            }
        }

        const bool passed = missing.empty() && extra.empty() && mismatched.empty();
        nlohmann::json report = {
            {"passed", passed},
            {"original", {{"file", PathCompat::NormalizeToUtf8(originalFilePath)}, {"part_count", static_cast<int>(a.size())}}},
            {"roundtrip", {{"file", PathCompat::NormalizeToUtf8(roundtripFilePath)}, {"part_count", static_cast<int>(b.size())}}},
            {"missing_parts", std::move(missing)},
            {"extra_parts", std::move(extra)},
            {"mismatched_parts", std::move(mismatched)}
        };
        return report.dump(2);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("VerifyExcelRoundtripL1 出错: ") + ex.what());
    }
}

static bool StartsWith(const std::string& s, const std::string& prefix) {
    if (prefix.size() > s.size()) {
        return false;
    }
    return std::equal(prefix.begin(), prefix.end(), s.begin());
}

static std::vector<std::string> ParseAllowPartPrefixes(const std::string& rulesJson) {
    std::vector<std::string> out;
    if (rulesJson.empty()) {
        return out;
    }

    nlohmann::json j = nlohmann::json::parse(rulesJson, nullptr, false);
    if (j.is_discarded()) {
        return out;
    }

    auto loadArray = [&](const nlohmann::json& arr) {
        if (!arr.is_array()) {
            return;
        }
        for (const auto& item : arr) {
            if (!item.is_string()) {
                continue;
            }
            std::string p = item.get<std::string>();
            std::replace(p.begin(), p.end(), '\\', '/');
            if (!p.empty() && p.front() == '/') {
                p.erase(p.begin());
            }
            if (!p.empty()) {
                out.push_back(std::move(p));
            }
        }
    };

    if (j.is_array()) {
        loadArray(j);
        return out;
    }

    if (j.is_object()) {
        if (j.contains("allowPartPrefixes")) {
            loadArray(j["allowPartPrefixes"]);
        } else if (j.contains("allow") && j["allow"].is_object() && j["allow"].contains("partPrefixes")) {
            loadArray(j["allow"]["partPrefixes"]);
        }
    }

    return out;
}

static bool IsAllowedByPrefixes(const std::string& path, const std::vector<std::string>& prefixes) {
    for (const auto& p : prefixes) {
        if (StartsWith(path, p)) {
            return true;
        }
    }
    return false;
}

std::string OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(
    const std::string& originalFilePath,
    const std::string& roundtripFilePath,
    const std::string& rulesJson
) {
    try {
        if (originalFilePath.empty() || roundtripFilePath.empty()) {
            return MakeErrorJson("originalFilePath 与 roundtripFilePath 不能为空");
        }
        if (!PathCompat::Exists(originalFilePath)) {
            return MakeErrorJson("original 文件不存在: " + PathCompat::NormalizeToUtf8(originalFilePath));
        }
        if (!PathCompat::Exists(roundtripFilePath)) {
            return MakeErrorJson("roundtrip 文件不存在: " + PathCompat::NormalizeToUtf8(roundtripFilePath));
        }

        const std::vector<std::string> allowPrefixes = ParseAllowPartPrefixes(rulesJson);

        auto hashParts = [](const std::string& path, std::unordered_map<std::string, std::string>& outHashes) -> bool {
            ZipArchive z;
            if (!z.Open(path)) {
                return false;
            }
            std::vector<std::string> files = z.ListFiles();
            for (auto& f : files) {
                f = NormalizeZipPath(f);
            }
            files.erase(std::remove_if(files.begin(), files.end(),
                                       [](const std::string& s) { return s.empty(); }),
                        files.end());

            outHashes.clear();
            outHashes.reserve(files.size());
            for (const auto& f : files) {
                const std::vector<uint8_t> bytes = z.ReadBinaryFile(f);
                outHashes[f] = Sha256::HashToHex(bytes);
            }
            return true;
        };

        std::unordered_map<std::string, std::string> a;
        std::unordered_map<std::string, std::string> b;
        if (!hashParts(originalFilePath, a)) {
            return MakeErrorJson("无法打开 original ZIP: " + PathCompat::NormalizeToUtf8(originalFilePath));
        }
        if (!hashParts(roundtripFilePath, b)) {
            return MakeErrorJson("无法打开 roundtrip ZIP: " + PathCompat::NormalizeToUtf8(roundtripFilePath));
        }

        nlohmann::json missing = nlohmann::json::array();
        nlohmann::json extra = nlohmann::json::array();
        nlohmann::json mismatched = nlohmann::json::array();

        nlohmann::json ignoredMissing = nlohmann::json::array();
        nlohmann::json ignoredExtra = nlohmann::json::array();
        nlohmann::json ignoredMismatched = nlohmann::json::array();

        for (const auto& kv : a) {
            auto it = b.find(kv.first);
            if (it == b.end()) {
                if (!allowPrefixes.empty() && IsAllowedByPrefixes(kv.first, allowPrefixes)) {
                    ignoredMissing.push_back(kv.first);
                } else {
                    missing.push_back(kv.first);
                }
                continue;
            }
            if (it->second != kv.second) {
                nlohmann::json item = {
                    {"path", kv.first},
                    {"original_sha256", kv.second},
                    {"roundtrip_sha256", it->second}
                };
                if (!allowPrefixes.empty() && IsAllowedByPrefixes(kv.first, allowPrefixes)) {
                    ignoredMismatched.push_back(std::move(item));
                } else {
                    mismatched.push_back(std::move(item));
                }
            }
        }

        for (const auto& kv : b) {
            if (a.find(kv.first) == a.end()) {
                if (!allowPrefixes.empty() && IsAllowedByPrefixes(kv.first, allowPrefixes)) {
                    ignoredExtra.push_back(kv.first);
                } else {
                    extra.push_back(kv.first);
                }
            }
        }

        const bool passedStrict =
            ignoredMissing.empty() && ignoredExtra.empty() && ignoredMismatched.empty() &&
            missing.empty() && extra.empty() && mismatched.empty();
        const bool passed = missing.empty() && extra.empty() && mismatched.empty();

        nlohmann::json report = {
            {"passed", passed},
            {"passed_strict", passedStrict},
            {"allow", {{"part_prefixes", allowPrefixes}}},
            {"original", {{"file", PathCompat::NormalizeToUtf8(originalFilePath)}, {"part_count", static_cast<int>(a.size())}}},
            {"roundtrip", {{"file", PathCompat::NormalizeToUtf8(roundtripFilePath)}, {"part_count", static_cast<int>(b.size())}}},
            {"missing_parts", std::move(missing)},
            {"extra_parts", std::move(extra)},
            {"mismatched_parts", std::move(mismatched)},
            {"ignored_missing_parts", std::move(ignoredMissing)},
            {"ignored_extra_parts", std::move(ignoredExtra)},
            {"ignored_mismatched_parts", std::move(ignoredMismatched)}
        };
        return report.dump(2);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("VerifyExcelRoundtripL1WithAllowlist 出错: ") + ex.what());
    }
}

std::string OfficeHelperWrapper::AnalyzeWordToCanonicalJson(const std::string& filePath) {
    try {
        // Use WordReader's static helper so we can preserve detailed error JSON payloads.
        return WordReader::ReadToJson(filePath);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("分析 Word 时出错: ") + ex.what());
    }
}

bool OfficeHelperWrapper::AnalyzeWordToFile(
    const std::string& filePath,
    const std::string& outputPath
) {
    try {
        if (filePath.empty() || outputPath.empty()) {
            return false;
        }

        WordReader reader;
        if (!reader.Load(filePath)) {
            return false;
        }
        return reader.SaveToJson(outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::WriteWordFromJson(
    const std::string& jsonData,
    const std::string& outputPath
) {
    try {
        if (jsonData.empty() || outputPath.empty()) {
            return false;
        }
        WordWriter writer;
        return writer.WriteFromJson(jsonData, outputPath);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::FillWordTemplate(
    const std::string& inputDocx,
    const std::string& outputDocx,
    const std::string& requestJson,
    std::string* outReportJson
) {
    try {
        if (inputDocx.empty() || outputDocx.empty() || requestJson.empty()) {
            if (outReportJson) {
                *outReportJson = "";
            }
            return false;
        }

        const WordTemplateFillReport report =
            WordTemplateFiller::FillTemplateFromJson(inputDocx, outputDocx, requestJson);
        if (outReportJson) {
            *outReportJson = WordTemplateFiller::ReportToJson(report);
        }
        return report.ok;
    } catch (...) {
        if (outReportJson) {
            *outReportJson = "";
        }
        return false;
    }
}

bool OfficeHelperWrapper::RenderPowerPointToImages(
    const std::string& filePath,
    const std::string& outputDir,
    const PptxRenderOptions& options,
    std::string* outReportJson
) {
    try {
        if (filePath.empty() || outputDir.empty()) {
            return false;
        }
        return PptxRenderer::RenderToDirectory(filePath, outputDir, options, outReportJson);
    } catch (...) {
        return false;
    }
}

bool OfficeHelperWrapper::FileExists(const std::string& filePath) {
    return PathCompat::Exists(filePath);
}

std::string OfficeHelperWrapper::GetVersion() {
    return VERSION;
}

std::string OfficeHelperWrapper::GetLibraryInfo() {
    nlohmann::json info = {
        {"name", "OfficeHelperCpp"},
        {"version", VERSION},
        {"framework", "Native C++"},
        {"targetFramework", "C++17"},
                {"capabilities", {
            "pptx_read",
            "pptx_write",
            "pptx_render_no_com",
            "excel_read_stage1",
            "excel_write_stage2_ops_minimal",
            "word_read_stage2_docx_roundtrip_v1",
            "word_write_stage2_docx_roundtrip_v1_ops_minimal"
        }}
    };
    return info.dump();
}

} // namespace OfficeHelper




