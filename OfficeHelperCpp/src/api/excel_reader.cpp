#include "api/excel_reader.hpp"

#include "utils/zip_archive.hpp"
#include "utils/path_compat.hpp"

#include <algorithm>
#include <cmath>
#include <cctype>
#include <filesystem>
#include <fstream>
#include <memory>
#include <optional>
#include <pugixml.hpp>
#include <sstream>
#include <unordered_map>
#include <unordered_set>
#include <variant>
#include <vector>

namespace OfficeHelper {

namespace {

nlohmann::json MakeErrorJson(const std::string& message) {
    return nlohmann::json{{"error", message}};
}

bool StartsWith(const std::string& value, const std::string& prefix) {
    return value.size() >= prefix.size() && value.compare(0, prefix.size(), prefix) == 0;
}

bool EndsWith(const std::string& value, const std::string& suffix) {
    return value.size() >= suffix.size() &&
           value.compare(value.size() - suffix.size(), suffix.size(), suffix) == 0;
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

bool ContainsXmlTag(const std::string& xml, const std::string& tagName) {
    if (xml.empty() || tagName.empty()) {
        return false;
    }
    const std::string openTag = "<" + tagName;
    return xml.find(openTag) != std::string::npos;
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

bool ContainsPath(const std::vector<std::string>& fileList, const std::string& path) {
    return std::find(fileList.begin(), fileList.end(), path) != fileList.end();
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

std::string BuildRelsPathForSourcePart(const std::string& sourcePartPath) {
    if (sourcePartPath.empty()) {
        return "";
    }

    const size_t lastSlash = sourcePartPath.find_last_of('/');
    if (lastSlash == std::string::npos) {
        return NormalizeZipPath("_rels/" + sourcePartPath + ".rels");
    }

    const std::string dir = sourcePartPath.substr(0, lastSlash);
    const std::string fileName = sourcePartPath.substr(lastSlash + 1);
    return NormalizeZipPath(dir + "/_rels/" + fileName + ".rels");
}

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return qName;
    }
    return qName.substr(pos + 1);
}

pugi::xml_node FindChildByLocalName(pugi::xml_node parent, const std::string& localName) {
    for (pugi::xml_node child : parent.children()) {
        if (GetLocalName(child.name()) == localName) {
            return child;
        }
    }
    return pugi::xml_node();
}

pugi::xml_node FindDescendantByLocalName(pugi::xml_node parent, const std::string& localName) {
    for (pugi::xml_node child : parent.children()) {
        if (GetLocalName(child.name()) == localName) {
            return child;
        }
        pugi::xml_node found = FindDescendantByLocalName(child, localName);
        if (found) {
            return found;
        }
    }
    return pugi::xml_node();
}

std::string GetAttributeByLocalName(pugi::xml_node node, const std::string& localName) {
    for (const pugi::xml_attribute attr : node.attributes()) {
        if (GetLocalName(attr.name()) == localName) {
            return attr.value();
        }
    }
    return "";
}

struct RelationshipEntry {
    std::string target;      // raw Target attribute
    std::string type;
    std::string target_path; // resolved zip path for internal targets
    std::string target_mode; // e.g. "External"
};

std::unordered_map<std::string, RelationshipEntry> ParseRelationshipsForPart(
    const std::string& sourcePartPath,
    const std::string& relsXml
) {
    std::unordered_map<std::string, RelationshipEntry> out;
    if (sourcePartPath.empty() || relsXml.empty()) {
        return out;
    }

    pugi::xml_document doc;
    if (!doc.load_string(relsXml.c_str())) {
        return out;
    }

    pugi::xml_node root = doc.document_element();
    for (pugi::xml_node relNode : root.children()) {
        if (GetLocalName(relNode.name()) != "Relationship") {
            continue;
        }

        const std::string id = relNode.attribute("Id").as_string("");
        const std::string type = relNode.attribute("Type").as_string("");
        const std::string target = relNode.attribute("Target").as_string("");
        const std::string targetMode = relNode.attribute("TargetMode").as_string("");
        if (id.empty() || target.empty()) {
            continue;
        }

        RelationshipEntry entry;
        entry.target = target;
        entry.type = type;
        entry.target_mode = targetMode;
        entry.target_path = ResolveTargetPath(sourcePartPath, target);
        out[id] = std::move(entry);
    }

    return out;
}

std::vector<std::string> ParseWorkbookExternalReferenceRids(const std::string& workbookXml) {
    std::vector<std::string> out;
    if (workbookXml.empty()) {
        return out;
    }

    pugi::xml_document doc;
    if (!doc.load_string(workbookXml.c_str())) {
        return out;
    }

    pugi::xml_node root = doc.document_element();
    pugi::xml_node extRefs = FindChildByLocalName(root, "externalReferences");
    if (!extRefs) {
        return out;
    }

    for (pugi::xml_node node : extRefs.children()) {
        if (GetLocalName(node.name()) != "externalReference") {
            continue;
        }
        const std::string rid = GetAttributeByLocalName(node, "id"); // r:id
        if (!rid.empty()) {
            out.push_back(rid);
        }
    }

    return out;
}

bool IsLikelyChartTypeName(const std::string& localName) {
    if (localName.empty()) {
        return false;
    }
    if (localName == "chart" || localName == "chartSpace") {
        return false;
    }
    return EndsWith(localName, "Chart");
}

nlohmann::json BuildChartSemanticJson(const std::string& chartXmlPath, const std::string& chartXml) {
    nlohmann::json out = nlohmann::json::object();
    if (!chartXmlPath.empty()) {
        out["xml_path"] = chartXmlPath;
    }
    if (chartXml.empty()) {
        return out;
    }

    pugi::xml_document doc;
    if (!doc.load_string(chartXml.c_str())) {
        return out;
    }

    pugi::xml_node root = doc.document_element();
    if (!root || GetLocalName(root.name()) != "chartSpace") {
        return out;
    }

    pugi::xml_node chartNode = FindChildByLocalName(root, "chart");
    if (!chartNode) {
        chartNode = FindDescendantByLocalName(root, "chart");
    }

    pugi::xml_node plotArea = chartNode ? FindChildByLocalName(chartNode, "plotArea") : pugi::xml_node();
    if (!plotArea && chartNode) {
        plotArea = FindDescendantByLocalName(chartNode, "plotArea");
    }

    std::vector<std::string> chartTypes;
    int seriesCount = 0;
    if (plotArea) {
        for (pugi::xml_node child : plotArea.children()) {
            const std::string ln = GetLocalName(child.name());
            if (!IsLikelyChartTypeName(ln)) {
                continue;
            }

            if (std::find(chartTypes.begin(), chartTypes.end(), ln) == chartTypes.end()) {
                chartTypes.push_back(ln);
            }

            for (pugi::xml_node serNode : child.children()) {
                if (GetLocalName(serNode.name()) == "ser") {
                    ++seriesCount;
                }
            }
        }
    }

    std::vector<std::string> rangeRefs;
    std::unordered_set<std::string> seenRefs;
    if (chartNode) {
        std::vector<pugi::xml_node> stack;
        stack.push_back(chartNode);
        while (!stack.empty()) {
            pugi::xml_node node = stack.back();
            stack.pop_back();

            if (GetLocalName(node.name()) == "f") {
                const std::string f = node.text().as_string();
                if (!f.empty() && seenRefs.insert(f).second) {
                    rangeRefs.push_back(f);
                    if (rangeRefs.size() >= 200) {
                        break;
                    }
                }
            }

            for (pugi::xml_node c : node.children()) {
                stack.push_back(c);
            }
        }
    }

    if (!chartTypes.empty()) {
        out["chart_types"] = chartTypes;
    }
    if (seriesCount > 0) {
        out["series_count"] = seriesCount;
    }
    if (!rangeRefs.empty()) {
        out["range_refs"] = rangeRefs;
    }

    return out;
}

std::string NormalizeCellReference(const std::string& rawRef) {
    std::string result;
    result.reserve(rawRef.size());
    for (const char ch : rawRef) {
        if (ch == '$') {
            continue;
        }
        result.push_back(static_cast<char>(std::toupper(static_cast<unsigned char>(ch))));
    }
    return result;
}

bool ParseCellReference(const std::string& ref, int& rowIndex, int& colIndex) {
    const std::string normalized = NormalizeCellReference(ref);
    if (normalized.empty()) {
        return false;
    }

    size_t i = 0;
    while (i < normalized.size() && std::isalpha(static_cast<unsigned char>(normalized[i])) != 0) {
        ++i;
    }
    if (i == 0 || i >= normalized.size()) {
        return false;
    }

    int col = 0;
    for (size_t j = 0; j < i; ++j) {
        const char ch = normalized[j];
        if (ch < 'A' || ch > 'Z') {
            return false;
        }
        col = col * 26 + (ch - 'A' + 1);
    }

    int row = 0;
    try {
        row = std::stoi(normalized.substr(i));
    } catch (...) {
        return false;
    }

    if (row <= 0 || col <= 0) {
        return false;
    }

    rowIndex = row;
    colIndex = col;
    return true;
}

struct CellRange {
    int r1 = 0;
    int c1 = 0;
    int r2 = 0;
    int c2 = 0;
};

bool ParseA1Range(const std::string& rawRange, CellRange& outRange) {
    const std::string range = NormalizeCellReference(rawRange);
    const size_t sep = range.find(':');
    if (sep == std::string::npos) {
        return false;
    }

    const std::string lhs = range.substr(0, sep);
    const std::string rhs = range.substr(sep + 1);
    if (lhs.empty() || rhs.empty()) {
        return false;
    }

    int r1 = 0;
    int c1 = 0;
    int r2 = 0;
    int c2 = 0;
    if (!ParseCellReference(lhs, r1, c1) || !ParseCellReference(rhs, r2, c2)) {
        return false;
    }

    if (r1 > r2) {
        std::swap(r1, r2);
    }
    if (c1 > c2) {
        std::swap(c1, c2);
    }

    outRange.r1 = r1;
    outRange.c1 = c1;
    outRange.r2 = r2;
    outRange.c2 = c2;
    return true;
}

bool ParseA1RefOrRange(const std::string& raw, CellRange& outRange) {
    const std::string value = NormalizeCellReference(raw);
    if (value.empty()) {
        return false;
    }

    const size_t sep = value.find(':');
    if (sep == std::string::npos) {
        int r = 0;
        int c = 0;
        if (!ParseCellReference(value, r, c)) {
            return false;
        }
        outRange.r1 = r;
        outRange.c1 = c;
        outRange.r2 = r;
        outRange.c2 = c;
        return true;
    }

    return ParseA1Range(value, outRange);
}

std::vector<std::string> SplitBySpaces(const std::string& raw) {
    std::vector<std::string> out;
    if (raw.empty()) {
        return out;
    }

    std::string token;
    std::istringstream iss(raw);
    while (iss >> token) {
        if (!token.empty()) {
            out.push_back(token);
        }
    }
    return out;
}

bool CellInRange(int row, int col, const CellRange& r) {
    return row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;
}

bool RangesIntersect(const CellRange& a, const CellRange& b) {
    if (a.r2 < b.r1 || b.r2 < a.r1) {
        return false;
    }
    if (a.c2 < b.c1 || b.c2 < a.c1) {
        return false;
    }
    return true;
}

struct AnchorMarker {
    int row = 0;
    int col = 0;
    int row_off = 0;
    int col_off = 0;
};

struct DrawingAnchor {
    AnchorMarker from;
    AnchorMarker to;
};

bool ParseAnchorMarker(pugi::xml_node markerNode, AnchorMarker& out) {
    if (!markerNode) {
        return false;
    }

    const pugi::xml_node colNode = FindChildByLocalName(markerNode, "col");
    const pugi::xml_node rowNode = FindChildByLocalName(markerNode, "row");
    if (!colNode || !rowNode) {
        return false;
    }

    const int col0 = colNode.text().as_int(-1);
    const int row0 = rowNode.text().as_int(-1);
    if (col0 < 0 || row0 < 0) {
        return false;
    }

    // Convert to 1-based indices to align with A1 ranges.
    out.col = col0 + 1;
    out.row = row0 + 1;

    const pugi::xml_node colOffNode = FindChildByLocalName(markerNode, "colOff");
    const pugi::xml_node rowOffNode = FindChildByLocalName(markerNode, "rowOff");
    out.col_off = colOffNode ? colOffNode.text().as_int(0) : 0;
    out.row_off = rowOffNode ? rowOffNode.text().as_int(0) : 0;
    return true;
}

bool ParseDrawingAnchor(pugi::xml_node anchorNode, DrawingAnchor& out) {
    if (!anchorNode) {
        return false;
    }

    const pugi::xml_node fromNode = FindChildByLocalName(anchorNode, "from");
    if (!fromNode || !ParseAnchorMarker(fromNode, out.from)) {
        return false;
    }

    const pugi::xml_node toNode = FindChildByLocalName(anchorNode, "to");
    if (toNode) {
        if (!ParseAnchorMarker(toNode, out.to)) {
            out.to = out.from;
        }
    } else {
        out.to = out.from;
    }

    return true;
}

CellRange AnchorToCellRange(const DrawingAnchor& anchor) {
    CellRange r;
    r.r1 = anchor.from.row;
    r.c1 = anchor.from.col;
    r.r2 = anchor.to.row;
    r.c2 = anchor.to.col;
    if (r.r1 > r.r2) {
        std::swap(r.r1, r.r2);
    }
    if (r.c1 > r.c2) {
        std::swap(r.c1, r.c2);
    }
    return r;
}

bool AnchorIntersectsRanges(const DrawingAnchor& anchor, const std::vector<CellRange>& ranges) {
    if (ranges.empty()) {
        return true;
    }

    const CellRange a = AnchorToCellRange(anchor);
    for (const auto& rg : ranges) {
        if (RangesIntersect(a, rg)) {
            return true;
        }
    }
    return false;
}

nlohmann::json BuildAnchorJson(const DrawingAnchor& anchor) {
    auto mkMarker = [](const AnchorMarker& m) {
        nlohmann::json o = nlohmann::json::object();
        o["row"] = m.row;
        o["col"] = m.col;
        o["row_off"] = m.row_off;
        o["col_off"] = m.col_off;
        return o;
    };

    nlohmann::json out = nlohmann::json::object();
    out["from"] = mkMarker(anchor.from);
    out["to"] = mkMarker(anchor.to);
    return out;
}

std::string UnquoteSheetName(const std::string& rawName) {
    if (rawName.size() >= 2 && rawName.front() == '\'' && rawName.back() == '\'') {
        std::string name = rawName.substr(1, rawName.size() - 2);
        std::string out;
        out.reserve(name.size());
        for (size_t i = 0; i < name.size(); ++i) {
            if (name[i] == '\'' && i + 1 < name.size() && name[i + 1] == '\'') {
                out.push_back('\'');
                ++i;
                continue;
            }
            out.push_back(name[i]);
        }
        return out;
    }
    return rawName;
}

bool ParseSheetRangeSpec(const std::string& spec, std::string& outSheetName, CellRange& outRange) {
    const size_t excl = spec.rfind('!');
    if (excl == std::string::npos || excl == 0 || excl + 1 >= spec.size()) {
        return false;
    }

    const std::string sheetName = UnquoteSheetName(spec.substr(0, excl));
    const std::string range = spec.substr(excl + 1);

    CellRange parsed;
    if (!ParseA1Range(range, parsed)) {
        return false;
    }

    outSheetName = sheetName;
    outRange = parsed;
    return true;
}

struct SheetInfo {
    int index = 0;
    std::string name;
    std::string path;
};

bool BuildSheetInfos(ZipArchive& archive, std::vector<SheetInfo>& sheets) {
    const std::string workbookPath = "xl/workbook.xml";
    const std::string workbookRelsPath = "xl/_rels/workbook.xml.rels";

    const std::string workbookXml = archive.ReadFile(workbookPath);
    const std::string relsXml = archive.ReadFile(workbookRelsPath);
    if (workbookXml.empty() || relsXml.empty()) {
        return false;
    }

    pugi::xml_document workbookDoc;
    pugi::xml_document relsDoc;
    if (!workbookDoc.load_string(workbookXml.c_str()) || !relsDoc.load_string(relsXml.c_str())) {
        return false;
    }

    std::unordered_map<std::string, std::string> worksheetTargets;
    pugi::xml_node relsRoot = relsDoc.document_element();
    for (pugi::xml_node relNode : relsRoot.children()) {
        if (GetLocalName(relNode.name()) != "Relationship") {
            continue;
        }
        const std::string id = relNode.attribute("Id").as_string("");
        const std::string target = relNode.attribute("Target").as_string("");
        const std::string type = relNode.attribute("Type").as_string("");
        if (id.empty() || target.empty()) {
            continue;
        }
        if (type.find("/worksheet") == std::string::npos) {
            continue;
        }
        worksheetTargets[id] = ResolveTargetPath(workbookPath, target);
    }

    pugi::xml_node workbookRoot = workbookDoc.document_element();
    pugi::xml_node sheetsNode = FindChildByLocalName(workbookRoot, "sheets");
    if (!sheetsNode) {
        return false;
    }

    int sheetIndex = 1;
    for (pugi::xml_node sheetNode : sheetsNode.children()) {
        if (GetLocalName(sheetNode.name()) != "sheet") {
            continue;
        }

        const std::string rid = GetAttributeByLocalName(sheetNode, "id");
        auto it = worksheetTargets.find(rid);
        if (it == worksheetTargets.end()) {
            ++sheetIndex;
            continue;
        }

        SheetInfo info;
        info.index = sheetIndex;
        info.name = sheetNode.attribute("name").as_string("");
        info.path = it->second;
        sheets.push_back(std::move(info));
        ++sheetIndex;
    }

    return !sheets.empty();
}

std::vector<std::string> ParseSharedStrings(const std::string& xml) {
    std::vector<std::string> result;
    if (xml.empty()) {
        return result;
    }

    pugi::xml_document doc;
    // sharedStrings.xml may rely on xml:space="preserve" and whitespace-only <t> nodes.
    // Preserve whitespace-only PCData so " " is not lost.
    if (!doc.load_string(xml.c_str(), pugi::parse_default | pugi::parse_ws_pcdata)) {
        return result;
    }

    // Collect <t> text nodes in document order.
    // NOTE: sharedStrings richText uses <si><r><t>...</t></r>..., and order matters.
    // The previous stack-based traversal was LIFO and could reverse concatenation order.
    auto appendTextInOrder = [&](auto&& self, pugi::xml_node node, std::string& out) -> void {
        if (!node) {
            return;
        }
        if (GetLocalName(node.name()) == "t") {
            out += node.text().as_string();
            return;
        }
        for (pugi::xml_node child : node.children()) {
            self(self, child, out);
        }
    };

    pugi::xml_node root = doc.document_element();
    for (pugi::xml_node si : root.children()) {
        if (GetLocalName(si.name()) != "si") {
            continue;
        }

        std::string value;
        appendTextInOrder(appendTextInOrder, si, value);

        result.push_back(std::move(value));
    }

    return result;
}

// ==================== Excel Formula Evaluation (subset) ====================

enum class ExcelValueType {
    Blank,
    Number,
    String,
    Boolean,
    Error
};

struct ExcelValue {
    ExcelValueType type = ExcelValueType::Blank;
    double number = 0.0;
    bool boolean = false;
    std::string text;

    static ExcelValue Blank() { return ExcelValue{}; }
    static ExcelValue Number(double v) {
        ExcelValue out;
        out.type = ExcelValueType::Number;
        out.number = v;
        return out;
    }
    static ExcelValue Boolean(bool v) {
        ExcelValue out;
        out.type = ExcelValueType::Boolean;
        out.boolean = v;
        return out;
    }
    static ExcelValue String(std::string v) {
        ExcelValue out;
        out.type = ExcelValueType::String;
        out.text = std::move(v);
        return out;
    }
    static ExcelValue Error(std::string msg) {
        ExcelValue out;
        out.type = ExcelValueType::Error;
        out.text = std::move(msg);
        return out;
    }

    bool IsError() const { return type == ExcelValueType::Error; }
};

static std::optional<double> TryParseDouble(const std::string& s) {
    if (s.empty()) {
        return std::nullopt;
    }
    try {
        size_t idx = 0;
        double v = std::stod(s, &idx);
        if (idx != s.size()) {
            return std::nullopt;
        }
        if (!std::isfinite(v)) {
            return std::nullopt;
        }
        return v;
    } catch (...) {
        return std::nullopt;
    }
}

static double ToNumberOrZero(const ExcelValue& v) {
    switch (v.type) {
        case ExcelValueType::Number:
            return std::isfinite(v.number) ? v.number : 0.0;
        case ExcelValueType::Boolean:
            return v.boolean ? 1.0 : 0.0;
        case ExcelValueType::String: {
            auto parsed = TryParseDouble(v.text);
            return parsed ? *parsed : 0.0;
        }
        case ExcelValueType::Blank:
            return 0.0;
        case ExcelValueType::Error:
            return 0.0;
    }
    return 0.0;
}

static bool ToBool(const ExcelValue& v) {
    switch (v.type) {
        case ExcelValueType::Boolean:
            return v.boolean;
        case ExcelValueType::Number:
            return v.number != 0.0;
        case ExcelValueType::String:
            return !v.text.empty();
        case ExcelValueType::Blank:
            return false;
        case ExcelValueType::Error:
            return false;
    }
    return false;
}

static std::string ToText(const ExcelValue& v) {
    switch (v.type) {
        case ExcelValueType::String:
            return v.text;
        case ExcelValueType::Boolean:
            return v.boolean ? "TRUE" : "FALSE";
        case ExcelValueType::Number: {
            std::ostringstream oss;
            oss << v.number;
            return oss.str();
        }
        case ExcelValueType::Blank:
            return "";
        case ExcelValueType::Error:
            return v.text;
    }
    return "";
}

struct ExcelRawCell {
    std::string t;
    std::string v;
    std::string f;
    std::optional<std::string> resolvedText; // for t="s" or inlineStr
    bool hasStyle = false;
    int styleIndex = 0;
};

enum class FormulaTokenType {
    End,
    Number,
    DblQuotedString,
    Identifier,
    SheetName, // single-quoted: 'Sheet Name'
    CellRef,
    Plus,
    Minus,
    Mul,
    Div,
    LParen,
    RParen,
    Comma,
    Colon,
    Bang,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge
};

struct FormulaToken {
    FormulaTokenType type = FormulaTokenType::End;
    std::string text;
};

static bool IsIdentStart(unsigned char c) {
    return (std::isalpha(c) != 0) || c == '_' || c == '.';
}

static bool IsIdentChar(unsigned char c) {
    return (std::isalnum(c) != 0) || c == '_' || c == '.';
}

static bool LooksLikeCellRef(const std::string& s) {
    // Accept A1, $A$1, AA10
    size_t i = 0;
    while (i < s.size() && s[i] == '$') ++i;
    size_t letters = 0;
    while (i < s.size() && std::isalpha(static_cast<unsigned char>(s[i])) != 0) {
        ++i;
        ++letters;
    }
    if (letters == 0) return false;
    while (i < s.size() && s[i] == '$') ++i;
    size_t digits = 0;
    while (i < s.size() && std::isdigit(static_cast<unsigned char>(s[i])) != 0) {
        ++i;
        ++digits;
    }
    return digits > 0 && i == s.size();
}

class FormulaLexer {
public:
    explicit FormulaLexer(const std::string& input) : s_(input) {}

    FormulaToken Next() {
        SkipWs();
        if (pos_ >= s_.size()) {
            return {FormulaTokenType::End, ""};
        }

        const char ch = s_[pos_];
        // Sheet name: '...'
        if (ch == '\'') {
            return ReadSheetName();
        }
        // Double-quoted string: "..."
        if (ch == '"') {
            return ReadDblQuotedString();
        }

        // Operators / punctuation.
        if (ch == '+') { ++pos_; return {FormulaTokenType::Plus, "+"}; }
        if (ch == '-') { ++pos_; return {FormulaTokenType::Minus, "-"}; }
        if (ch == '*') { ++pos_; return {FormulaTokenType::Mul, "*"}; }
        if (ch == '/') { ++pos_; return {FormulaTokenType::Div, "/"}; }
        if (ch == '(') { ++pos_; return {FormulaTokenType::LParen, "("}; }
        if (ch == ')') { ++pos_; return {FormulaTokenType::RParen, ")"}; }
        if (ch == ',') { ++pos_; return {FormulaTokenType::Comma, ","}; }
        if (ch == ':') { ++pos_; return {FormulaTokenType::Colon, ":"}; }
        if (ch == '!') { ++pos_; return {FormulaTokenType::Bang, "!"}; }
        if (ch == '=') { ++pos_; return {FormulaTokenType::Eq, "="}; }
        if (ch == '<') {
            if (pos_ + 1 < s_.size() && s_[pos_ + 1] == '>') { pos_ += 2; return {FormulaTokenType::Ne, "<>"}; }
            if (pos_ + 1 < s_.size() && s_[pos_ + 1] == '=') { pos_ += 2; return {FormulaTokenType::Le, "<="}; }
            ++pos_; return {FormulaTokenType::Lt, "<"};
        }
        if (ch == '>') {
            if (pos_ + 1 < s_.size() && s_[pos_ + 1] == '=') { pos_ += 2; return {FormulaTokenType::Ge, ">="}; }
            ++pos_; return {FormulaTokenType::Gt, ">"};
        }

        // Number (simple)
        if (std::isdigit(static_cast<unsigned char>(ch)) != 0 || ch == '.') {
            return ReadNumber();
        }

        // Identifier or cell ref.
        if (IsIdentStart(static_cast<unsigned char>(ch)) || ch == '$') {
            return ReadIdentifierOrCellRef();
        }

        // Unknown character: skip and return End to avoid infinite loops.
        ++pos_;
        return {FormulaTokenType::End, ""};
    }

private:
    void SkipWs() {
        while (pos_ < s_.size() && (s_[pos_] == ' ' || s_[pos_] == '\t' || s_[pos_] == '\r' || s_[pos_] == '\n')) {
            ++pos_;
        }
    }

    FormulaToken ReadNumber() {
        const size_t start = pos_;
        bool dotSeen = false;
        if (s_[pos_] == '.') {
            dotSeen = true;
            ++pos_;
        }
        while (pos_ < s_.size()) {
            const char c = s_[pos_];
            if (std::isdigit(static_cast<unsigned char>(c)) != 0) {
                ++pos_;
                continue;
            }
            if (c == '.' && !dotSeen) {
                dotSeen = true;
                ++pos_;
                continue;
            }
            break;
        }
        return {FormulaTokenType::Number, s_.substr(start, pos_ - start)};
    }

    FormulaToken ReadIdentifierOrCellRef() {
        const size_t start = pos_;
        if (s_[pos_] == '$') {
            ++pos_;
        }
        while (pos_ < s_.size() && IsIdentChar(static_cast<unsigned char>(s_[pos_]))) {
            ++pos_;
        }
        // Allow $ in between for absolute refs.
        if (pos_ < s_.size() && s_[pos_] == '$') {
            ++pos_;
        }
        while (pos_ < s_.size() && std::isdigit(static_cast<unsigned char>(s_[pos_])) != 0) {
            ++pos_;
        }
        const std::string text = s_.substr(start, pos_ - start);
        if (LooksLikeCellRef(text)) {
            return {FormulaTokenType::CellRef, text};
        }
        return {FormulaTokenType::Identifier, text};
    }

    FormulaToken ReadSheetName() {
        // Excel sheet quoting: 'Sheet''Name'!A1
        ++pos_; // skip opening '
        std::string out;
        while (pos_ < s_.size()) {
            const char c = s_[pos_];
            if (c == '\'') {
                if (pos_ + 1 < s_.size() && s_[pos_ + 1] == '\'') {
                    out.push_back('\'');
                    pos_ += 2;
                    continue;
                }
                ++pos_; // closing '
                break;
            }
            out.push_back(c);
            ++pos_;
        }
        return {FormulaTokenType::SheetName, out};
    }

    FormulaToken ReadDblQuotedString() {
        ++pos_; // skip opening "
        std::string out;
        while (pos_ < s_.size()) {
            const char c = s_[pos_];
            if (c == '"') {
                if (pos_ + 1 < s_.size() && s_[pos_ + 1] == '"') {
                    out.push_back('"');
                    pos_ += 2;
                    continue;
                }
                ++pos_;
                break;
            }
            out.push_back(c);
            ++pos_;
        }
        return {FormulaTokenType::DblQuotedString, out};
    }

    const std::string& s_;
    size_t pos_ = 0;
};

struct FormulaRef {
    std::string sheet; // may be empty: current sheet
    std::string cell;  // A1
};

struct FormulaRange {
    std::string sheet;
    std::string a1;
    std::string a2;
};

struct FormulaNode;
using FormulaNodePtr = std::unique_ptr<FormulaNode>;

struct FormulaNode {
    enum class Kind { Number, String, Ref, Range, Unary, Binary, Func } kind = Kind::Number;

    // Number
    double number = 0.0;
    // String
    std::string text;
    // Ref/Range
    FormulaRef ref;
    FormulaRange range;
    // Unary/Binary
    FormulaTokenType op = FormulaTokenType::End;
    FormulaNodePtr left;
    FormulaNodePtr right;
    // Func
    std::string funcName;
    std::vector<FormulaNodePtr> args;
};

class FormulaParser {
public:
    explicit FormulaParser(const std::string& input) : lex_(input) {
        cur_ = lex_.Next();
    }

    FormulaNodePtr ParseExpression() { return ParseComparison(); }

private:
    FormulaNodePtr ParseComparison() {
        auto node = ParseAddSub();
        while (cur_.type == FormulaTokenType::Eq ||
               cur_.type == FormulaTokenType::Ne ||
               cur_.type == FormulaTokenType::Lt ||
               cur_.type == FormulaTokenType::Le ||
               cur_.type == FormulaTokenType::Gt ||
               cur_.type == FormulaTokenType::Ge) {
            FormulaTokenType op = cur_.type;
            Consume(cur_.type);
            auto rhs = ParseAddSub();
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Binary;
            out->op = op;
            out->left = std::move(node);
            out->right = std::move(rhs);
            node = std::move(out);
        }
        return node;
    }

    FormulaNodePtr ParseAddSub() {
        auto node = ParseMulDiv();
        while (cur_.type == FormulaTokenType::Plus || cur_.type == FormulaTokenType::Minus) {
            FormulaTokenType op = cur_.type;
            Consume(cur_.type);
            auto rhs = ParseMulDiv();
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Binary;
            out->op = op;
            out->left = std::move(node);
            out->right = std::move(rhs);
            node = std::move(out);
        }
        return node;
    }

    FormulaNodePtr ParseMulDiv() {
        auto node = ParseUnary();
        while (cur_.type == FormulaTokenType::Mul || cur_.type == FormulaTokenType::Div) {
            FormulaTokenType op = cur_.type;
            Consume(cur_.type);
            auto rhs = ParseUnary();
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Binary;
            out->op = op;
            out->left = std::move(node);
            out->right = std::move(rhs);
            node = std::move(out);
        }
        return node;
    }

    FormulaNodePtr ParseUnary() {
        if (cur_.type == FormulaTokenType::Plus || cur_.type == FormulaTokenType::Minus) {
            FormulaTokenType op = cur_.type;
            Consume(cur_.type);
            auto rhs = ParseUnary();
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Unary;
            out->op = op;
            out->right = std::move(rhs);
            return out;
        }
        return ParsePrimary();
    }

    FormulaNodePtr ParsePrimary() {
        if (cur_.type == FormulaTokenType::Number) {
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Number;
            out->number = TryParseDouble(cur_.text).value_or(0.0);
            Consume(FormulaTokenType::Number);
            return out;
        }
        if (cur_.type == FormulaTokenType::DblQuotedString) {
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::String;
            out->text = cur_.text;
            Consume(FormulaTokenType::DblQuotedString);
            return out;
        }
        if (cur_.type == FormulaTokenType::LParen) {
            Consume(FormulaTokenType::LParen);
            auto inner = ParseExpression();
            Consume(FormulaTokenType::RParen);
            return inner;
        }

        // SheetName!A1 or Identifier(...) or CellRef or Identifier!A1
        if (cur_.type == FormulaTokenType::SheetName) {
            std::string sheet = cur_.text;
            Consume(FormulaTokenType::SheetName);
            Consume(FormulaTokenType::Bang);
            return ParseRefOrRangeWithSheet(sheet);
        }

        if (cur_.type == FormulaTokenType::Identifier) {
            std::string name = cur_.text;
            Consume(FormulaTokenType::Identifier);

            if (cur_.type == FormulaTokenType::Bang) {
                Consume(FormulaTokenType::Bang);
                return ParseRefOrRangeWithSheet(name);
            }

            if (cur_.type == FormulaTokenType::LParen) {
                auto out = std::make_unique<FormulaNode>();
                out->kind = FormulaNode::Kind::Func;
                out->funcName = name;
                Consume(FormulaTokenType::LParen);
                if (cur_.type != FormulaTokenType::RParen) {
                    while (true) {
                        out->args.push_back(ParseExpression());
                        if (cur_.type == FormulaTokenType::Comma) {
                            Consume(FormulaTokenType::Comma);
                            continue;
                        }
                        break;
                    }
                }
                Consume(FormulaTokenType::RParen);
                return out;
            }

            // Treat as unrecognized identifier -> blank.
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::String;
            out->text = name;
            return out;
        }

        if (cur_.type == FormulaTokenType::CellRef) {
            return ParseRefOrRangeWithSheet("");
        }

        // Fallback: consume token and return blank.
        Consume(cur_.type);
        auto out = std::make_unique<FormulaNode>();
        out->kind = FormulaNode::Kind::Number;
        out->number = 0.0;
        return out;
    }

    FormulaNodePtr ParseRefOrRangeWithSheet(const std::string& sheet) {
        if (cur_.type != FormulaTokenType::CellRef) {
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Number;
            out->number = 0.0;
            return out;
        }
        std::string a1 = cur_.text;
        Consume(FormulaTokenType::CellRef);
        if (cur_.type == FormulaTokenType::Colon) {
            Consume(FormulaTokenType::Colon);
            if (cur_.type != FormulaTokenType::CellRef) {
                auto out = std::make_unique<FormulaNode>();
                out->kind = FormulaNode::Kind::Range;
                out->range.sheet = sheet;
                out->range.a1 = a1;
                out->range.a2 = a1;
                return out;
            }
            std::string a2 = cur_.text;
            Consume(FormulaTokenType::CellRef);
            auto out = std::make_unique<FormulaNode>();
            out->kind = FormulaNode::Kind::Range;
            out->range.sheet = sheet;
            out->range.a1 = a1;
            out->range.a2 = a2;
            return out;
        }
        auto out = std::make_unique<FormulaNode>();
        out->kind = FormulaNode::Kind::Ref;
        out->ref.sheet = sheet;
        out->ref.cell = a1;
        return out;
    }

    void Consume(FormulaTokenType t) {
        if (cur_.type == t) {
            cur_ = lex_.Next();
            return;
        }
        // Mismatch: still advance to avoid infinite loops.
        cur_ = lex_.Next();
    }

    FormulaLexer lex_;
    FormulaToken cur_;
};

static std::string ColumnLettersFromIndex(int colIndex) {
    if (colIndex <= 0) {
        return "";
    }
    std::string out;
    int col = colIndex;
    while (col > 0) {
        int rem = (col - 1) % 26;
        out.push_back(static_cast<char>('A' + rem));
        col = (col - 1) / 26;
    }
    std::reverse(out.begin(), out.end());
    return out;
}

static std::string CellRefFromRowCol(int row, int col) {
    return ColumnLettersFromIndex(col) + std::to_string(row);
}

class ExcelFormulaEvaluator {
public:
    ExcelFormulaEvaluator(
        const std::unordered_map<std::string, std::unordered_map<std::string, ExcelRawCell>>& cellsBySheet
    ) : cellsBySheet_(cellsBySheet) {}

    ExcelValue EvaluateCell(const std::string& sheet, const std::string& cellRef) {
        const std::string key = sheet + "!" + NormalizeCellReference(cellRef);
        auto memoIt = memo_.find(key);
        if (memoIt != memo_.end()) {
            return memoIt->second;
        }
        if (visiting_.find(key) != visiting_.end()) {
            return ExcelValue::Error("cycle");
        }
        visiting_.insert(key);

        ExcelValue out = EvaluateCellImpl(sheet, cellRef);
        memo_[key] = out;
        visiting_.erase(key);
        return out;
    }

private:
    ExcelValue EvaluateCellImpl(const std::string& sheet, const std::string& cellRef) {
        const auto sheetIt = cellsBySheet_.find(sheet);
        if (sheetIt == cellsBySheet_.end()) {
            return ExcelValue::Blank();
        }
        const std::string norm = NormalizeCellReference(cellRef);
        const auto cellIt = sheetIt->second.find(norm);
        if (cellIt == sheetIt->second.end()) {
            return ExcelValue::Blank();
        }
        const ExcelRawCell& cell = cellIt->second;

        if (!cell.f.empty()) {
            // Prefer cached value if present.
            if (!cell.v.empty()) {
                auto num = TryParseDouble(cell.v);
                if (num) {
                    return ExcelValue::Number(*num);
                }
                return ExcelValue::String(cell.v);
            }
            return EvaluateFormula(sheet, cell.f);
        }

        if (!cell.t.empty()) {
            if (cell.t == "s" || cell.t == "inlineStr") {
                if (cell.resolvedText) {
                    return ExcelValue::String(*cell.resolvedText);
                }
                return ExcelValue::Blank();
            }
            if (cell.t == "b") {
                return ExcelValue::Boolean(cell.v == "1");
            }
        }

        if (!cell.v.empty()) {
            auto num = TryParseDouble(cell.v);
            if (num) {
                return ExcelValue::Number(*num);
            }
            return ExcelValue::String(cell.v);
        }
        return ExcelValue::Blank();
    }

    ExcelValue EvaluateFormula(const std::string& currentSheet, const std::string& formulaText) {
        FormulaParser parser(formulaText);
        auto ast = parser.ParseExpression();
        return EvalNode(currentSheet, ast.get());
    }

    ExcelValue EvalNode(const std::string& currentSheet, const FormulaNode* node) {
        if (!node) {
            return ExcelValue::Blank();
        }
        switch (node->kind) {
            case FormulaNode::Kind::Number:
                return ExcelValue::Number(node->number);
            case FormulaNode::Kind::String:
                return ExcelValue::String(node->text);
            case FormulaNode::Kind::Ref: {
                const std::string sheet = node->ref.sheet.empty() ? currentSheet : node->ref.sheet;
                return EvaluateCell(sheet, node->ref.cell);
            }
            case FormulaNode::Kind::Range: {
                // A range is only meaningful in functions like SUM; evaluate as 0 for scalar contexts.
                return ExcelValue::Number(SumRange(node->range.sheet.empty() ? currentSheet : node->range.sheet,
                                                  node->range.a1, node->range.a2));
            }
            case FormulaNode::Kind::Unary: {
                ExcelValue rhs = EvalNode(currentSheet, node->right.get());
                const double v = ToNumberOrZero(rhs);
                if (node->op == FormulaTokenType::Minus) {
                    return ExcelValue::Number(-v);
                }
                return ExcelValue::Number(v);
            }
            case FormulaNode::Kind::Binary: {
                ExcelValue lhs = EvalNode(currentSheet, node->left.get());
                ExcelValue rhs = EvalNode(currentSheet, node->right.get());
                return EvalBinary(node->op, lhs, rhs);
            }
            case FormulaNode::Kind::Func:
                return EvalFunc(currentSheet, node->funcName, node->args);
        }
        return ExcelValue::Blank();
    }

    ExcelValue EvalBinary(FormulaTokenType op, const ExcelValue& lhs, const ExcelValue& rhs) {
        if (op == FormulaTokenType::Plus) {
            return ExcelValue::Number(ToNumberOrZero(lhs) + ToNumberOrZero(rhs));
        }
        if (op == FormulaTokenType::Minus) {
            return ExcelValue::Number(ToNumberOrZero(lhs) - ToNumberOrZero(rhs));
        }
        if (op == FormulaTokenType::Mul) {
            return ExcelValue::Number(ToNumberOrZero(lhs) * ToNumberOrZero(rhs));
        }
        if (op == FormulaTokenType::Div) {
            const double denom = ToNumberOrZero(rhs);
            if (denom == 0.0) {
                return ExcelValue::Error("div0");
            }
            return ExcelValue::Number(ToNumberOrZero(lhs) / denom);
        }

        // Comparisons.
        const auto ln = (lhs.type == ExcelValueType::Number) ? std::optional<double>(lhs.number) : std::nullopt;
        const auto rn = (rhs.type == ExcelValueType::Number) ? std::optional<double>(rhs.number) : std::nullopt;
        const bool bothNumeric = ln.has_value() && rn.has_value();
        if (bothNumeric) {
            const double a = *ln;
            const double b = *rn;
            switch (op) {
                case FormulaTokenType::Eq: return ExcelValue::Boolean(a == b);
                case FormulaTokenType::Ne: return ExcelValue::Boolean(a != b);
                case FormulaTokenType::Lt: return ExcelValue::Boolean(a < b);
                case FormulaTokenType::Le: return ExcelValue::Boolean(a <= b);
                case FormulaTokenType::Gt: return ExcelValue::Boolean(a > b);
                case FormulaTokenType::Ge: return ExcelValue::Boolean(a >= b);
                default: break;
            }
        }

        const std::string a = ToText(lhs);
        const std::string b = ToText(rhs);
        switch (op) {
            case FormulaTokenType::Eq: return ExcelValue::Boolean(a == b);
            case FormulaTokenType::Ne: return ExcelValue::Boolean(a != b);
            case FormulaTokenType::Lt: return ExcelValue::Boolean(a < b);
            case FormulaTokenType::Le: return ExcelValue::Boolean(a <= b);
            case FormulaTokenType::Gt: return ExcelValue::Boolean(a > b);
            case FormulaTokenType::Ge: return ExcelValue::Boolean(a >= b);
            default: break;
        }

        return ExcelValue::Blank();
    }

    ExcelValue EvalFunc(
        const std::string& currentSheet,
        const std::string& rawName,
        const std::vector<FormulaNodePtr>& args
    ) {
        std::string name = rawName;
        for (auto& c : name) {
            c = static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
        }

        if (name == "SUM") {
            double sum = 0.0;
            for (const auto& a : args) {
                if (!a) continue;
                if (a->kind == FormulaNode::Kind::Range) {
                    const std::string sheet = a->range.sheet.empty() ? currentSheet : a->range.sheet;
                    sum += SumRange(sheet, a->range.a1, a->range.a2);
                } else {
                    sum += ToNumberOrZero(EvalNode(currentSheet, a.get()));
                }
            }
            return ExcelValue::Number(sum);
        }

        if (name == "IF") {
            if (args.empty()) {
                return ExcelValue::Blank();
            }
            const bool cond = ToBool(EvalNode(currentSheet, args[0].get()));
            if (cond) {
                if (args.size() >= 2) {
                    return EvalNode(currentSheet, args[1].get());
                }
                return ExcelValue::Boolean(true);
            }
            if (args.size() >= 3) {
                return EvalNode(currentSheet, args[2].get());
            }
            return ExcelValue::Boolean(false);
        }

        if (name == "CEILING") {
            if (args.empty()) {
                return ExcelValue::Blank();
            }
            const double num = ToNumberOrZero(EvalNode(currentSheet, args[0].get()));
            const double sig = (args.size() >= 2) ? ToNumberOrZero(EvalNode(currentSheet, args[1].get())) : 1.0;
            if (sig == 0.0) {
                return ExcelValue::Number(0.0);
            }
            const double q = num / sig;
            return ExcelValue::Number(std::ceil(q) * sig);
        }

        return ExcelValue::Blank();
    }

    double SumRange(const std::string& sheet, const std::string& a1, const std::string& a2) {
        int r1 = 0, c1 = 0, r2 = 0, c2 = 0;
        if (!ParseCellReference(a1, r1, c1) || !ParseCellReference(a2, r2, c2)) {
            return 0.0;
        }
        const int rr1 = std::min(r1, r2);
        const int rr2 = std::max(r1, r2);
        const int cc1 = std::min(c1, c2);
        const int cc2 = std::max(c1, c2);
        double sum = 0.0;
        for (int r = rr1; r <= rr2; ++r) {
            for (int c = cc1; c <= cc2; ++c) {
                const std::string ref = CellRefFromRowCol(r, c);
                sum += ToNumberOrZero(EvaluateCell(sheet, ref));
            }
        }
        return sum;
    }

    const std::unordered_map<std::string, std::unordered_map<std::string, ExcelRawCell>>& cellsBySheet_;
    std::unordered_map<std::string, ExcelValue> memo_;
    std::unordered_set<std::string> visiting_;
};

nlohmann::json BuildStylesSummary(const std::string& xml) {
    nlohmann::json summary = nlohmann::json::object();
    if (xml.empty()) {
        return summary;
    }

    pugi::xml_document doc;
    if (!doc.load_string(xml.c_str())) {
        return summary;
    }

    pugi::xml_node root = doc.document_element();
    auto readCount = [&](const char* localName) -> int {
        pugi::xml_node node = FindChildByLocalName(root, localName);
        if (!node) {
            return 0;
        }
        const int count = node.attribute("count").as_int(0);
        if (count > 0) {
            return count;
        }
        int childCount = 0;
        for (pugi::xml_node child : node.children()) {
            if (!GetLocalName(child.name()).empty()) {
                ++childCount;
            }
        }
        return childCount;
    };

    summary["numFmts_count"] = readCount("numFmts");
    summary["fonts_count"] = readCount("fonts");
    summary["fills_count"] = readCount("fills");
    summary["borders_count"] = readCount("borders");
    summary["cellStyleXfs_count"] = readCount("cellStyleXfs");
    summary["cellXfs_count"] = readCount("cellXfs");
    return summary;
}

bool StringContains(const std::string& value, const std::string& token) {
    return !token.empty() && value.find(token) != std::string::npos;
}

bool AnySqrefIntersectsRanges(const std::string& sqref, const std::vector<CellRange>& ranges) {
    if (ranges.empty()) {
        return true;
    }

    if (sqref.empty()) {
        return false;
    }

    const auto parts = SplitBySpaces(sqref);
    if (parts.empty()) {
        return false;
    }

    bool anyParsed = false;
    for (const auto& part : parts) {
        CellRange r;
        if (!ParseA1RefOrRange(part, r)) {
            continue;
        }
        anyParsed = true;
        for (const auto& rg : ranges) {
            if (RangesIntersect(r, rg)) {
                return true;
            }
        }
    }

    // If we cannot parse any range token, keep it to avoid accidental drops on uncommon sqref formats.
    return !anyParsed;
}

int ParseSemanticLevel(const std::string& profile) {
    if (profile.empty() || profile == "skeleton") {
        return 0;
    }

    const std::string prefix = "semantic_l";
    if (profile.rfind(prefix, 0) != 0) {
        return 0;
    }

    const std::string levelText = profile.substr(prefix.size());
    if (levelText.empty()) {
        return 0;
    }

    int level = 0;
    try {
        level = std::stoi(levelText);
    } catch (...) {
        return 0;
    }

    if (level < 1) {
        return 0;
    }
    if (level > 5) {
        return 5;
    }
    return level;
}

} // namespace

bool ExcelReader::Load(const std::string& filePath) {
    ExcelReadOptions options;
    return Load(filePath, options);
}

bool ExcelReader::Load(const std::string& filePath, const ExcelReadOptions& options) {
    loaded_ = false;
    jsonCache_ = nlohmann::json::object();

    if (filePath.empty()) {
        jsonCache_ = MakeErrorJson("文件路径不能为空");
        return false;
    }
    if (!PathCompat::Exists(filePath)) {
        jsonCache_ = MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
        return false;
    }

    const std::filesystem::path inputFsPath = PathCompat::ForRead(filePath);
    const std::string inputPathUtf8 = PathCompat::ToUtf8String(inputFsPath);

    ZipArchive archive;
    if (!archive.Open(inputPathUtf8)) {
        jsonCache_ = MakeErrorJson("无法打开 Excel 文件(zip)");
        return false;
    }

    auto fileList = archive.ListFiles();
    if (fileList.empty()) {
        jsonCache_ = MakeErrorJson("Excel 文件内容为空或无法枚举部件");
        return false;
    }
    std::sort(fileList.begin(), fileList.end());

    nlohmann::json root = nlohmann::json::object();
    root["format_version"] = "excel_canonical_v1";
    root["source_file"] = inputPathUtf8;
    root["package_type"] = "xlsx";
    root["entry_count"] = static_cast<int>(fileList.size());

    nlohmann::json workbook = nlohmann::json::object();
    workbook["has_workbook_xml"] = ContainsPath(fileList, "xl/workbook.xml");
    workbook["has_shared_strings"] = ContainsPath(fileList, "xl/sharedStrings.xml");
    workbook["has_styles"] = ContainsPath(fileList, "xl/styles.xml");
    workbook["has_calc_chain"] = ContainsPath(fileList, "xl/calcChain.xml");
    workbook["has_vba_project"] = ContainsPath(fileList, "xl/vbaProject.bin");

    std::vector<SheetInfo> sheetInfos;
    if (!BuildSheetInfos(archive, sheetInfos)) {
        auto sheetPaths = FindByPrefix(fileList, "xl/worksheets/sheet");
        sheetPaths.erase(
            std::remove_if(sheetPaths.begin(), sheetPaths.end(), [](const std::string& p) {
                return !EndsWith(p, ".xml");
            }),
            sheetPaths.end()
        );
        std::sort(sheetPaths.begin(), sheetPaths.end());

        int sheetIndex = 1;
        for (const auto& p : sheetPaths) {
            SheetInfo info;
            info.index = sheetIndex++;
            info.path = p;
            sheetInfos.push_back(std::move(info));
        }
    }

    workbook["sheet_count"] = static_cast<int>(sheetInfos.size());

    nlohmann::json sheets = nlohmann::json::array();

    bool hasMergeCells = false;
    bool hasDataValidations = false;
    bool hasConditionalFormatting = false;
    bool hasHyperlinks = false;
    bool hasAutoFilter = false;
    bool hasDrawingsBySheetTag = false;
    bool hasFormulas = false;

    const int semanticLevel = ParseSemanticLevel(options.profile);
    const bool semanticEnabled = (semanticLevel >= 1);
    const bool formulaEvalEnabled = semanticEnabled && options.evaluate_formulas;
    if (semanticEnabled) {
        workbook["semantic_profile"] = options.profile;
    }

    nlohmann::json semanticErrors = nlohmann::json::array();
    auto recordSemanticError = [&](const std::string& part, const std::string& code, const std::string& message) {
        nlohmann::json e = nlohmann::json::object();
        if (!part.empty()) {
            e["part"] = part;
        }
        if (!code.empty()) {
            e["code"] = code;
        }
        if (!message.empty()) {
            e["message"] = message;
        }
        if (!e.empty()) {
            semanticErrors.push_back(std::move(e));
        }
    };

    std::unordered_map<std::string, nlohmann::json> chartsByXmlPath;

    std::vector<std::string> sharedStrings;
    if (semanticEnabled &&
        workbook.value("has_shared_strings", false) &&
        (options.resolve_shared_strings || formulaEvalEnabled)) {
        sharedStrings = ParseSharedStrings(archive.ReadFile("xl/sharedStrings.xml"));
    }

    // Formula evaluation requires a workbook-wide cell index (including cells outside include_ranges).
    std::unordered_map<std::string, std::unordered_map<std::string, ExcelRawCell>> evalCellsBySheet;
    int formulaCellsWithoutCachedValue = 0; // observed in output (included ranges + max-cells limit)
    int formulaCellsEvaluated = 0;
    int formulaCellsEvalErrors = 0;

    if (semanticEnabled && workbook.value("has_styles", false)) {
        const nlohmann::json stylesSummary = BuildStylesSummary(archive.ReadFile("xl/styles.xml"));
        if (!stylesSummary.empty()) {
            workbook["styles_summary"] = stylesSummary;
        }
    }

    std::unordered_map<std::string, std::vector<CellRange>> rangesBySheetName;
    if (semanticEnabled && !options.include_ranges.empty()) {
        for (const auto& spec : options.include_ranges) {
            std::string sheetName;
            CellRange range;
            if (!ParseSheetRangeSpec(spec, sheetName, range)) {
                continue;
            }
            rangesBySheetName[sheetName].push_back(range);
        }
    }

    auto sheetIsIncludedForSemantic = [&](const SheetInfo& info) -> bool {
        if (!semanticEnabled) {
            return false;
        }

        if (!options.include_sheets.empty()) {
            bool ok = false;
            for (const auto& name : options.include_sheets) {
                if (!name.empty() && name == info.name) {
                    ok = true;
                    break;
                }
            }
            if (!ok) {
                return false;
            }
        }

        if (!rangesBySheetName.empty()) {
            if (info.name.empty()) {
                return false;
            }
            return rangesBySheetName.find(info.name) != rangesBySheetName.end();
        }

        return true;
    };

    for (size_t i = 0; i < sheetInfos.size(); ++i) {
        const auto& info = sheetInfos[i];
        const std::string xml = archive.ReadFile(info.path);

        nlohmann::json sheet = nlohmann::json::object();
        sheet["sheet_index"] = info.index;
        if (!info.name.empty()) {
            sheet["sheet_name"] = info.name;
        }
        sheet["xml_path"] = info.path;
        sheet["xml_size"] = static_cast<int>(xml.size());

        nlohmann::json tags = nlohmann::json::object();
        tags["merge_cells"] = ContainsXmlTag(xml, "mergeCells");
        tags["data_validations"] = ContainsXmlTag(xml, "dataValidations");
        tags["conditional_formatting"] = ContainsXmlTag(xml, "conditionalFormatting");
        tags["hyperlinks"] = ContainsXmlTag(xml, "hyperlinks");
        tags["auto_filter"] = ContainsXmlTag(xml, "autoFilter");
        tags["drawing"] = ContainsXmlTag(xml, "drawing");
        tags["sheet_protection"] = ContainsXmlTag(xml, "sheetProtection");
        tags["formula"] = ContainsXmlTag(xml, "f");

        const int formulaCount = CountOccurrences(xml, "<f") + CountOccurrences(xml, "<x:f");
        sheet["formula_tag_count"] = formulaCount;
        sheet["tags"] = tags;

        hasMergeCells = hasMergeCells || tags["merge_cells"].get<bool>();
        hasDataValidations = hasDataValidations || tags["data_validations"].get<bool>();
        hasConditionalFormatting = hasConditionalFormatting || tags["conditional_formatting"].get<bool>();
        hasHyperlinks = hasHyperlinks || tags["hyperlinks"].get<bool>();
        hasAutoFilter = hasAutoFilter || tags["auto_filter"].get<bool>();
        hasDrawingsBySheetTag = hasDrawingsBySheetTag || tags["drawing"].get<bool>();
        hasFormulas = hasFormulas || (formulaCount > 0);

        const bool includeForOutput = sheetIsIncludedForSemantic(info);
        const bool includeForEval = formulaEvalEnabled;
        if ((includeForOutput || includeForEval) && !xml.empty()) {
            pugi::xml_document doc;
            if (doc.load_string(xml.c_str())) {
                const std::vector<CellRange>* ranges = nullptr;
                std::vector<CellRange> emptyRanges;
                if (includeForOutput && !rangesBySheetName.empty() && !info.name.empty()) {
                    auto it = rangesBySheetName.find(info.name);
                    if (it != rangesBySheetName.end()) {
                        ranges = &it->second;
                    }
                }
                if (ranges == nullptr) {
                    ranges = &emptyRanges;
                }

                auto cellAllowed = [&](int r, int c) -> bool {
                    if (ranges->empty()) {
                        return true;
                    }
                    for (const auto& rg : *ranges) {
                        if (CellInRange(r, c, rg)) {
                            return true;
                        }
                    }
                    return false;
                };

                pugi::xml_node worksheetNode = doc.document_element();
                if (worksheetNode && GetLocalName(worksheetNode.name()) == "worksheet") {
                    nlohmann::json cells = nlohmann::json::object(); // output-only

                    const std::string sheetKey = !info.name.empty() ? info.name : info.path;
                    std::unordered_map<std::string, ExcelRawCell>* evalSheetCells = nullptr;
                    if (includeForEval && !sheetKey.empty()) {
                        evalSheetCells = &evalCellsBySheet[sheetKey];
                    }

                    std::unordered_map<std::string, RelationshipEntry> sheetRels;
                    bool sheetRelsLoaded = false;
                    auto ensureSheetRels = [&]() -> const std::unordered_map<std::string, RelationshipEntry>& {
                        if (!sheetRelsLoaded) {
                            sheetRelsLoaded = true;
                            const std::string sheetRelsPath = BuildRelsPathForSourcePart(info.path);
                            const std::string sheetRelsXml = archive.ReadFile(sheetRelsPath);
                            sheetRels = ParseRelationshipsForPart(info.path, sheetRelsXml);
                        }
                        return sheetRels;
                    };

                    pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
                    if (sheetDataNode) {
                        int parsedOutputCellCount = 0;
                        const int kDefaultMaxCellsPerSheet = 200000;
                        const int kMaxCellsPerSheet = (options.max_cells_per_sheet > 0)
                                                          ? options.max_cells_per_sheet
                                                          : kDefaultMaxCellsPerSheet;

                        for (pugi::xml_node rowNode : sheetDataNode.children()) {
                            if (GetLocalName(rowNode.name()) != "row") {
                                continue;
                            }

                            for (pugi::xml_node cellNode : rowNode.children()) {
                                if (GetLocalName(cellNode.name()) != "c") {
                                    continue;
                                }

                                const std::string cellRef = NormalizeCellReference(cellNode.attribute("r").as_string(""));
                                if (cellRef.empty()) {
                                    continue;
                                }

                                ExcelRawCell raw;
                                raw.t = cellNode.attribute("t").as_string("");
                                if (cellNode.attribute("s")) {
                                    raw.hasStyle = true;
                                    raw.styleIndex = cellNode.attribute("s").as_int(0);
                                }

                                pugi::xml_node fNode = FindChildByLocalName(cellNode, "f");
                                if (fNode) {
                                    raw.f = fNode.text().as_string();
                                }

                                pugi::xml_node vNode = FindChildByLocalName(cellNode, "v");
                                if (vNode) {
                                    raw.v = vNode.text().as_string();
                                }

                                // Resolve basic string values for evaluator (and optionally output).
                                if (raw.t == "s" && !raw.v.empty()) {
                                    int idx = -1;
                                    try {
                                        idx = std::stoi(raw.v);
                                    } catch (...) {
                                        idx = -1;
                                    }
                                    if (idx >= 0 && idx < static_cast<int>(sharedStrings.size())) {
                                        raw.resolvedText = sharedStrings[static_cast<size_t>(idx)];
                                    }
                                } else if (raw.t == "inlineStr") {
                                    pugi::xml_node isNode = FindChildByLocalName(cellNode, "is");
                                    if (isNode) {
                                        pugi::xml_node tNode = FindChildByLocalName(isNode, "t");
                                        if (tNode) {
                                            raw.resolvedText = tNode.text().as_string();
                                        }
                                    }
                                }

                                if (evalSheetCells != nullptr) {
                                    (*evalSheetCells)[cellRef] = raw;
                                }

                                bool outputLimitReached = (parsedOutputCellCount >= kMaxCellsPerSheet);
                                if (includeForOutput && !outputLimitReached) {
                                    int r = 0;
                                    int c = 0;
                                    if (!ParseCellReference(cellRef, r, c)) {
                                        continue;
                                    }
                                    if (!cellAllowed(r, c)) {
                                        continue;
                                    }

                                    nlohmann::json cell = nlohmann::json::object();
                                    if (!raw.t.empty()) {
                                        cell["t"] = raw.t;
                                    }
                                    if (raw.hasStyle) {
                                        cell["s"] = raw.styleIndex;
                                    }
                                    if (!raw.f.empty()) {
                                        cell["f"] = raw.f;
                                    }
                                    if (!raw.v.empty()) {
                                        cell["v"] = raw.v;
                                    }
                                    if (!raw.f.empty() && raw.v.empty()) {
                                        ++formulaCellsWithoutCachedValue;
                                    }

                                    if (raw.t == "s" && options.resolve_shared_strings && raw.resolvedText) {
                                        cell["value"] = *raw.resolvedText;
                                    } else if (raw.t == "inlineStr" && raw.resolvedText) {
                                        cell["value"] = *raw.resolvedText;
                                    } else if (!raw.f.empty() && !raw.v.empty() && !cell.contains("value")) {
                                        // For formula cells with cached <v>, prefer exposing a parsed value directly.
                                        // (When <v> is missing, best-effort evaluation happens in a post-pass.)
                                        auto num = TryParseDouble(raw.v);
                                        if (num) {
                                            cell["value"] = *num;
                                        } else {
                                            cell["value"] = raw.v;
                                        }
                                    }

                                    cells[cellRef] = std::move(cell);
                                    ++parsedOutputCellCount;
                                }
                            }
                            if (!includeForEval && includeForOutput && parsedOutputCellCount >= kMaxCellsPerSheet) {
                                break;
                            }
                        }
                    }

                    if (includeForOutput && !cells.empty()) {
                        sheet["cells"] = std::move(cells);
                    }

                    pugi::xml_node mergeCellsNode = FindChildByLocalName(worksheetNode, "mergeCells");
                    if (mergeCellsNode) {
                        nlohmann::json merges = nlohmann::json::array();
                        for (pugi::xml_node mergeCellNode : mergeCellsNode.children()) {
                            if (GetLocalName(mergeCellNode.name()) != "mergeCell") {
                                continue;
                            }
                            const std::string ref = NormalizeCellReference(mergeCellNode.attribute("ref").as_string(""));
                            if (ref.empty()) {
                                continue;
                            }

                            bool keep = true;
                            if (!ranges->empty()) {
                                CellRange mrg;
                                keep = false;
                                if (ParseA1Range(ref, mrg)) {
                                    for (const auto& rg : *ranges) {
                                        if (RangesIntersect(mrg, rg)) {
                                            keep = true;
                                            break;
                                        }
                                    }
                                }
                            }

                            if (keep) {
                                merges.push_back(ref);
                            }
                        }

                        if (!merges.empty()) {
                            sheet["merge_cells"] = std::move(merges);
                        }
                    }

                    if (semanticLevel >= 2) {
                        // Data Validations
                        pugi::xml_node dataValidationsNode = FindChildByLocalName(worksheetNode, "dataValidations");
                        if (dataValidationsNode) {
                            nlohmann::json dvs = nlohmann::json::array();
                            for (pugi::xml_node dvNode : dataValidationsNode.children()) {
                                if (GetLocalName(dvNode.name()) != "dataValidation") {
                                    continue;
                                }

                                const std::string sqref = NormalizeCellReference(dvNode.attribute("sqref").as_string(""));
                                if (!AnySqrefIntersectsRanges(sqref, *ranges)) {
                                    continue;
                                }

                                nlohmann::json dv = nlohmann::json::object();
                                if (!sqref.empty()) {
                                    dv["sqref"] = sqref;
                                }

                                const std::string type = dvNode.attribute("type").as_string("");
                                if (!type.empty()) {
                                    dv["type"] = type;
                                }

                                const std::string op = dvNode.attribute("operator").as_string("");
                                if (!op.empty()) {
                                    dv["operator"] = op;
                                }

                                auto readBoolAttr = [&](const char* xmlAttrName, const char* jsonName) {
                                    if (dvNode.attribute(xmlAttrName)) {
                                        dv[jsonName] = dvNode.attribute(xmlAttrName).as_int(0) != 0;
                                    }
                                };
                                readBoolAttr("allowBlank", "allow_blank");
                                readBoolAttr("showErrorMessage", "show_error_message");
                                readBoolAttr("showInputMessage", "show_input_message");

                                const std::string errorTitle = dvNode.attribute("errorTitle").as_string("");
                                if (!errorTitle.empty()) {
                                    dv["error_title"] = errorTitle;
                                }
                                const std::string error = dvNode.attribute("error").as_string("");
                                if (!error.empty()) {
                                    dv["error"] = error;
                                }
                                const std::string promptTitle = dvNode.attribute("promptTitle").as_string("");
                                if (!promptTitle.empty()) {
                                    dv["prompt_title"] = promptTitle;
                                }
                                const std::string prompt = dvNode.attribute("prompt").as_string("");
                                if (!prompt.empty()) {
                                    dv["prompt"] = prompt;
                                }

                                pugi::xml_node formula1Node = FindChildByLocalName(dvNode, "formula1");
                                if (formula1Node) {
                                    dv["formula1"] = formula1Node.text().as_string();
                                }
                                pugi::xml_node formula2Node = FindChildByLocalName(dvNode, "formula2");
                                if (formula2Node) {
                                    dv["formula2"] = formula2Node.text().as_string();
                                }

                                if (!dv.empty()) {
                                    dvs.push_back(std::move(dv));
                                }
                            }

                            if (!dvs.empty()) {
                                sheet["data_validations"] = std::move(dvs);
                            }
                        }

                        // Conditional Formatting
                        nlohmann::json cfs = nlohmann::json::array();
                        for (pugi::xml_node cfNode : worksheetNode.children()) {
                            if (GetLocalName(cfNode.name()) != "conditionalFormatting") {
                                continue;
                            }

                            const std::string sqref = NormalizeCellReference(cfNode.attribute("sqref").as_string(""));
                            if (!AnySqrefIntersectsRanges(sqref, *ranges)) {
                                continue;
                            }

                            nlohmann::json cf = nlohmann::json::object();
                            if (!sqref.empty()) {
                                cf["sqref"] = sqref;
                            }

                            nlohmann::json rules = nlohmann::json::array();
                            for (pugi::xml_node ruleNode : cfNode.children()) {
                                if (GetLocalName(ruleNode.name()) != "cfRule") {
                                    continue;
                                }

                                nlohmann::json rule = nlohmann::json::object();
                                const std::string type = ruleNode.attribute("type").as_string("");
                                if (!type.empty()) {
                                    rule["type"] = type;
                                }
                                const std::string op = ruleNode.attribute("operator").as_string("");
                                if (!op.empty()) {
                                    rule["operator"] = op;
                                }
                                if (ruleNode.attribute("priority")) {
                                    rule["priority"] = ruleNode.attribute("priority").as_int(0);
                                }
                                if (ruleNode.attribute("dxfId")) {
                                    rule["dxf_id"] = ruleNode.attribute("dxfId").as_int(0);
                                }
                                if (ruleNode.attribute("stopIfTrue")) {
                                    rule["stop_if_true"] = ruleNode.attribute("stopIfTrue").as_int(0) != 0;
                                }

                                nlohmann::json formulas = nlohmann::json::array();
                                for (pugi::xml_node fNode : ruleNode.children()) {
                                    if (GetLocalName(fNode.name()) != "formula") {
                                        continue;
                                    }
                                    const std::string f = fNode.text().as_string();
                                    if (!f.empty()) {
                                        formulas.push_back(f);
                                    }
                                }
                                if (!formulas.empty()) {
                                    rule["formula"] = std::move(formulas);
                                }

                                if (!rule.empty()) {
                                    rules.push_back(std::move(rule));
                                }
                            }

                            if (!rules.empty()) {
                                cf["rules"] = std::move(rules);
                            }

                            if (!cf.empty()) {
                                cfs.push_back(std::move(cf));
                            }
                        }

                        if (!cfs.empty()) {
                            sheet["conditional_formats"] = std::move(cfs);
                        }

                        // Hyperlinks
                        pugi::xml_node hyperlinksNode = FindChildByLocalName(worksheetNode, "hyperlinks");
                        if (hyperlinksNode) {
                            const auto& rels = ensureSheetRels();
                            nlohmann::json links = nlohmann::json::array();
                            for (pugi::xml_node hlNode : hyperlinksNode.children()) {
                                if (GetLocalName(hlNode.name()) != "hyperlink") {
                                    continue;
                                }

                                const std::string ref = NormalizeCellReference(hlNode.attribute("ref").as_string(""));
                                if (!AnySqrefIntersectsRanges(ref, *ranges)) {
                                    continue;
                                }

                                nlohmann::json hl = nlohmann::json::object();
                                if (!ref.empty()) {
                                    hl["ref"] = ref;
                                }

                                const std::string rId = GetAttributeByLocalName(hlNode, "id"); // r:id
                                if (!rId.empty()) {
                                    hl["rId"] = rId;
                                }

                                const std::string location = hlNode.attribute("location").as_string("");
                                if (!location.empty()) {
                                    hl["location"] = location;
                                }
                                const std::string display = hlNode.attribute("display").as_string("");
                                if (!display.empty()) {
                                    hl["display"] = display;
                                }
                                const std::string tooltip = hlNode.attribute("tooltip").as_string("");
                                if (!tooltip.empty()) {
                                    hl["tooltip"] = tooltip;
                                }

                                if (!rId.empty()) {
                                    auto it = rels.find(rId);
                                    if (it != rels.end() && StringContains(it->second.type, "/hyperlink")) {
                                        if (it->second.target_mode == "External") {
                                            hl["target"] = it->second.target;
                                            hl["target_mode"] = "External";
                                        } else {
                                            hl["target"] = it->second.target_path;
                                        }
                                    }
                                }

                                if (!hl.empty()) {
                                    links.push_back(std::move(hl));
                                }
                            }

                            if (!links.empty()) {
                                sheet["hyperlinks"] = std::move(links);
                            }
                        }
                    }

                    if (semanticLevel >= 3) {
                        const auto& rels = ensureSheetRels();

                        pugi::xml_node tablePartsNode = FindChildByLocalName(worksheetNode, "tableParts");
                        if (tablePartsNode && !rels.empty()) {
                            nlohmann::json tables = nlohmann::json::array();

                            for (pugi::xml_node tablePartNode : tablePartsNode.children()) {
                                if (GetLocalName(tablePartNode.name()) != "tablePart") {
                                    continue;
                                }

                                const std::string rId = GetAttributeByLocalName(tablePartNode, "id"); // r:id
                                if (rId.empty()) {
                                    continue;
                                }

                                auto it = rels.find(rId);
                                if (it == rels.end()) {
                                    continue;
                                }

                                if (!StringContains(it->second.type, "/table")) {
                                    continue;
                                }

                                const std::string tableXmlPath = it->second.target_path;
                                if (tableXmlPath.empty()) {
                                    continue;
                                }

                                const std::string tableXml = archive.ReadFile(tableXmlPath);
                                if (tableXml.empty()) {
                                    continue;
                                }

                                pugi::xml_document tableDoc;
                                if (!tableDoc.load_string(tableXml.c_str())) {
                                    continue;
                                }

                                pugi::xml_node tableRoot = tableDoc.document_element();
                                if (!tableRoot || GetLocalName(tableRoot.name()) != "table") {
                                    continue;
                                }

                                nlohmann::json tbl = nlohmann::json::object();
                                tbl["rId"] = rId;
                                tbl["xml_path"] = tableXmlPath;

                                const std::string ref = NormalizeCellReference(tableRoot.attribute("ref").as_string(""));
                                if (!ref.empty()) {
                                    tbl["ref"] = ref;
                                }

                                const std::string name = tableRoot.attribute("name").as_string("");
                                if (!name.empty()) {
                                    tbl["name"] = name;
                                }

                                const std::string displayName = tableRoot.attribute("displayName").as_string("");
                                if (!displayName.empty()) {
                                    tbl["display_name"] = displayName;
                                }

                                if (tableRoot.attribute("id")) {
                                    tbl["id"] = tableRoot.attribute("id").as_int(0);
                                }
                                if (tableRoot.attribute("totalsRowCount")) {
                                    tbl["totals_row_count"] = tableRoot.attribute("totalsRowCount").as_int(0);
                                }

                                bool keep = true;
                                if (!ranges->empty() && !ref.empty()) {
                                    keep = false;
                                    CellRange tableRange;
                                    if (ParseA1Range(ref, tableRange)) {
                                        for (const auto& rg : *ranges) {
                                            if (RangesIntersect(tableRange, rg)) {
                                                keep = true;
                                                break;
                                            }
                                        }
                                    }
                                }
                                if (!keep) {
                                    continue;
                                }

                                pugi::xml_node tableColumnsNode = FindChildByLocalName(tableRoot, "tableColumns");
                                if (tableColumnsNode) {
                                    nlohmann::json cols = nlohmann::json::array();
                                    for (pugi::xml_node colNode : tableColumnsNode.children()) {
                                        if (GetLocalName(colNode.name()) != "tableColumn") {
                                            continue;
                                        }

                                        nlohmann::json col = nlohmann::json::object();
                                        if (colNode.attribute("id")) {
                                            col["id"] = colNode.attribute("id").as_int(0);
                                        }
                                        const std::string colName = colNode.attribute("name").as_string("");
                                        if (!colName.empty()) {
                                            col["name"] = colName;
                                        }
                                        const std::string totalsRowLabel = colNode.attribute("totalsRowLabel").as_string("");
                                        if (!totalsRowLabel.empty()) {
                                            col["totals_row_label"] = totalsRowLabel;
                                        }
                                        const std::string totalsRowFunction = colNode.attribute("totalsRowFunction").as_string("");
                                        if (!totalsRowFunction.empty()) {
                                            col["totals_row_function"] = totalsRowFunction;
                                        }

                                        if (!col.empty()) {
                                            cols.push_back(std::move(col));
                                        }
                                    }
                                    if (!cols.empty()) {
                                        tbl["columns"] = std::move(cols);
                                    }
                                }

                                pugi::xml_node autoFilterNode = FindChildByLocalName(tableRoot, "autoFilter");
                                if (autoFilterNode) {
                                    nlohmann::json af = nlohmann::json::object();
                                    const std::string afRef = NormalizeCellReference(autoFilterNode.attribute("ref").as_string(""));
                                    if (!afRef.empty()) {
                                        af["ref"] = afRef;
                                    }

                                    nlohmann::json filterColumns = nlohmann::json::array();
                                    for (pugi::xml_node fcNode : autoFilterNode.children()) {
                                        if (GetLocalName(fcNode.name()) != "filterColumn") {
                                            continue;
                                        }
                                        nlohmann::json fc = nlohmann::json::object();
                                        if (fcNode.attribute("colId")) {
                                            fc["col_id"] = fcNode.attribute("colId").as_int(0);
                                        }
                                        if (!fc.empty()) {
                                            filterColumns.push_back(std::move(fc));
                                        }
                                    }
                                    if (!filterColumns.empty()) {
                                        af["filter_columns"] = std::move(filterColumns);
                                    }

                                    if (!af.empty()) {
                                        tbl["auto_filter"] = std::move(af);
                                    }
                                }

                                pugi::xml_node styleInfoNode = FindChildByLocalName(tableRoot, "tableStyleInfo");
                                if (styleInfoNode) {
                                    nlohmann::json st = nlohmann::json::object();
                                    const std::string styleName = styleInfoNode.attribute("name").as_string("");
                                    if (!styleName.empty()) {
                                        st["name"] = styleName;
                                    }

                                    auto readBoolAttr = [&](const char* xmlAttrName, const char* jsonName) {
                                        if (styleInfoNode.attribute(xmlAttrName)) {
                                            st[jsonName] = styleInfoNode.attribute(xmlAttrName).as_int(0) != 0;
                                        }
                                    };
                                    readBoolAttr("showFirstColumn", "show_first_column");
                                    readBoolAttr("showLastColumn", "show_last_column");
                                    readBoolAttr("showRowStripes", "show_row_stripes");
                                    readBoolAttr("showColumnStripes", "show_column_stripes");

                                    if (!st.empty()) {
                                        tbl["style_info"] = std::move(st);
                                    }
                                }

                                if (!tbl.empty()) {
                                    tables.push_back(std::move(tbl));
                                }
                            }

                            if (!tables.empty()) {
                                sheet["tables"] = std::move(tables);
                            }
                        }
                    }

                    if (semanticLevel >= 4) {
                        const auto& rels = ensureSheetRels();
                        if (!rels.empty()) {
                            nlohmann::json drawings = nlohmann::json::array();

                            for (pugi::xml_node drawingNode : worksheetNode.children()) {
                                if (GetLocalName(drawingNode.name()) != "drawing") {
                                    continue;
                                }

                                const std::string drawingRid = GetAttributeByLocalName(drawingNode, "id"); // r:id
                                if (drawingRid.empty()) {
                                    continue;
                                }

                                auto it = rels.find(drawingRid);
                                if (it == rels.end()) {
                                    continue;
                                }
                                if (!StringContains(it->second.type, "/drawing")) {
                                    continue;
                                }

                                const std::string drawingXmlPath = it->second.target_path;
                                if (drawingXmlPath.empty()) {
                                    continue;
                                }

                                const std::string drawingXml = archive.ReadFile(drawingXmlPath);
                                if (drawingXml.empty()) {
                                    continue;
                                }

                                const std::string drawingRelsPath = BuildRelsPathForSourcePart(drawingXmlPath);
                                std::unordered_map<std::string, RelationshipEntry> drawingRels;
                                if (!drawingRelsPath.empty()) {
                                    const std::string drawingRelsXml = archive.ReadFile(drawingRelsPath);
                                    if (!drawingRelsXml.empty()) {
                                        drawingRels = ParseRelationshipsForPart(drawingXmlPath, drawingRelsXml);
                                    }
                                }

                                pugi::xml_document drawingDoc;
                                if (!drawingDoc.load_string(drawingXml.c_str())) {
                                    continue;
                                }

                                pugi::xml_node drawingRoot = drawingDoc.document_element();
                                if (!drawingRoot || GetLocalName(drawingRoot.name()) != "wsDr") {
                                    continue;
                                }

                                for (pugi::xml_node anchorNode : drawingRoot.children()) {
                                    const std::string anchorName = GetLocalName(anchorNode.name());
                                    if (anchorName != "twoCellAnchor" && anchorName != "oneCellAnchor") {
                                        continue;
                                    }

                                    DrawingAnchor anchor;
                                    if (!ParseDrawingAnchor(anchorNode, anchor)) {
                                        continue;
                                    }

                                    if (!AnchorIntersectsRanges(anchor, *ranges)) {
                                        continue;
                                    }

                                    nlohmann::json item = nlohmann::json::object();
                                    item["xml_path"] = drawingXmlPath;
                                    item["anchor"] = BuildAnchorJson(anchor);

                                    std::string objectRid;
                                    std::string objectType = "unknown";

                                    pugi::xml_node picNode = FindChildByLocalName(anchorNode, "pic");
                                    if (picNode) {
                                        objectType = "image";
                                        const pugi::xml_node blipNode = FindDescendantByLocalName(picNode, "blip");
                                        if (blipNode) {
                                            objectRid = GetAttributeByLocalName(blipNode, "embed"); // r:embed
                                            if (objectRid.empty()) {
                                                objectRid = GetAttributeByLocalName(blipNode, "link"); // r:link
                                            }
                                        }
                                    } else {
                                        pugi::xml_node spNode = FindChildByLocalName(anchorNode, "sp");
                                        if (spNode) {
                                            objectType = FindDescendantByLocalName(spNode, "txBody") ? "textbox" : "shape";
                                        } else {
                                            // Keep charts traceable (semantic is handled in L5).
                                            const pugi::xml_node chartNode = FindDescendantByLocalName(anchorNode, "chart");
                                            if (chartNode) {
                                                objectRid = GetAttributeByLocalName(chartNode, "id"); // r:id
                                                if (semanticLevel >= 5) {
                                                    objectType = "chart";
                                                }
                                            }
                                        }
                                    }

                                    item["type"] = objectType;

                                    std::string resolvedResource;
                                    if (!objectRid.empty()) {
                                        item["rId"] = objectRid;
                                        auto rit = drawingRels.find(objectRid);
                                        if (rit != drawingRels.end()) {
                                            if (rit->second.target_mode == "External") {
                                                resolvedResource = rit->second.target;
                                                item["target_mode"] = "External";
                                            } else if (!rit->second.target_path.empty()) {
                                                resolvedResource = rit->second.target_path;
                                            } else if (!rit->second.target.empty()) {
                                                resolvedResource = rit->second.target;
                                            }
                                        }
                                    }

                                    if (!resolvedResource.empty()) {
                                        item["resource"] = resolvedResource;
                                    }

                                    if (semanticLevel >= 5 && objectType == "chart" && !resolvedResource.empty()) {
                                        auto itChart = chartsByXmlPath.find(resolvedResource);
                                        if (itChart == chartsByXmlPath.end()) {
                                            const std::string chartXml = archive.ReadFile(resolvedResource);
                                            if (chartXml.empty()) {
                                                recordSemanticError(
                                                    resolvedResource,
                                                    "chart_missing",
                                                    "Chart part not found or empty"
                                                );
                                                chartsByXmlPath[resolvedResource] = nlohmann::json{{"xml_path", resolvedResource}};
                                            } else {
                                                const nlohmann::json chartJson =
                                                    BuildChartSemanticJson(resolvedResource, chartXml);
                                                chartsByXmlPath[resolvedResource] = chartJson;
                                            }
                                            itChart = chartsByXmlPath.find(resolvedResource);
                                        }

                                        if (itChart != chartsByXmlPath.end() && itChart->second.is_object() &&
                                            !itChart->second.empty()) {
                                            item["chart"] = itChart->second;
                                        }
                                    }

                                    drawings.push_back(std::move(item));
                                }
                            }

                            if (!drawings.empty()) {
                                sheet["drawings"] = std::move(drawings);
                            }
                        }
                    }
                }
            }
        }

        sheets.push_back(std::move(sheet));
    }

    // Best-effort formula evaluation for cells without cached <v> values.
    // NOTE: This only fills the output JSON; it does not modify the underlying XLSX.
    if (formulaEvalEnabled && formulaCellsWithoutCachedValue > 0 && !evalCellsBySheet.empty()) {
        ExcelFormulaEvaluator evaluator(evalCellsBySheet);

        for (auto& sheet : sheets) {
            if (!sheet.is_object()) {
                continue;
            }
            if (!sheet.contains("cells") || !sheet["cells"].is_object()) {
                continue;
            }

            const std::string sheetKey =
                sheet.value("sheet_name", std::string{}) != ""
                    ? sheet.value("sheet_name", std::string{})
                    : sheet.value("xml_path", std::string{});
            if (sheetKey.empty()) {
                continue;
            }

            auto& cells = sheet["cells"];
            for (auto it = cells.begin(); it != cells.end(); ++it) {
                auto& cell = it.value();
                if (!cell.is_object()) {
                    continue;
                }
                if (!cell.contains("f")) {
                    continue;
                }
                if (cell.contains("value")) {
                    continue;
                }

                const std::string cellRef = it.key();
                const ExcelValue v = evaluator.EvaluateCell(sheetKey, cellRef);
                if (v.type == ExcelValueType::Error) {
                    ++formulaCellsEvalErrors;
                    continue;
                }

                switch (v.type) {
                    case ExcelValueType::Number:
                        cell["value"] = v.number;
                        ++formulaCellsEvaluated;
                        break;
                    case ExcelValueType::Boolean:
                        cell["value"] = v.boolean;
                        ++formulaCellsEvaluated;
                        break;
                    case ExcelValueType::String:
                        cell["value"] = v.text;
                        ++formulaCellsEvaluated;
                        break;
                    case ExcelValueType::Blank:
                        break;
                    case ExcelValueType::Error:
                        // handled above
                        break;
                }
            }
        }
    }

    if (semanticLevel >= 5) {
        // Charts summary (dedup by part path; stable ordering by xml_path).
        if (!chartsByXmlPath.empty()) {
            std::vector<std::string> chartPaths;
            chartPaths.reserve(chartsByXmlPath.size());
            for (const auto& kv : chartsByXmlPath) {
                chartPaths.push_back(kv.first);
            }
            std::sort(chartPaths.begin(), chartPaths.end());

            nlohmann::json charts = nlohmann::json::array();
            for (const auto& p : chartPaths) {
                auto it = chartsByXmlPath.find(p);
                if (it != chartsByXmlPath.end() && it->second.is_object() && !it->second.empty()) {
                    charts.push_back(it->second);
                }
            }
            if (!charts.empty()) {
                workbook["charts"] = std::move(charts);
            }
        }

        // External links (workbook-level).
        const std::string workbookXml = archive.ReadFile("xl/workbook.xml");
        const std::string workbookRelsXml = archive.ReadFile("xl/_rels/workbook.xml.rels");
        if (!workbookXml.empty() && !workbookRelsXml.empty()) {
            const auto workbookRels = ParseRelationshipsForPart("xl/workbook.xml", workbookRelsXml);
            std::vector<std::string> extRidOrder = ParseWorkbookExternalReferenceRids(workbookXml);

            if (extRidOrder.empty()) {
                for (const auto& kv : workbookRels) {
                    if (StringContains(kv.second.type, "/externalLink")) {
                        extRidOrder.push_back(kv.first);
                    }
                }
                std::sort(extRidOrder.begin(), extRidOrder.end());
            }

            nlohmann::json externalLinks = nlohmann::json::array();
            std::unordered_set<std::string> seenRids;
            for (const auto& rid : extRidOrder) {
                if (rid.empty() || !seenRids.insert(rid).second) {
                    continue;
                }

                auto it = workbookRels.find(rid);
                if (it == workbookRels.end()) {
                    continue;
                }
                if (!StringContains(it->second.type, "/externalLink")) {
                    continue;
                }

                const std::string linkXmlPath = it->second.target_path;
                if (linkXmlPath.empty()) {
                    continue;
                }

                nlohmann::json link = nlohmann::json::object();
                link["rId"] = rid;
                link["xml_path"] = linkXmlPath;

                const std::string linkXml = archive.ReadFile(linkXmlPath);
                if (linkXml.empty()) {
                    recordSemanticError(linkXmlPath, "external_link_missing", "ExternalLink part not found or empty");
                    externalLinks.push_back(std::move(link));
                    continue;
                }

                pugi::xml_document linkDoc;
                if (!linkDoc.load_string(linkXml.c_str())) {
                    recordSemanticError(linkXmlPath, "external_link_parse_error", "ExternalLink XML parse failed");
                    externalLinks.push_back(std::move(link));
                    continue;
                }

                pugi::xml_node linkRoot = linkDoc.document_element();
                if (!linkRoot || GetLocalName(linkRoot.name()) != "externalLink") {
                    recordSemanticError(linkXmlPath, "external_link_invalid_root", "ExternalLink root is invalid");
                    externalLinks.push_back(std::move(link));
                    continue;
                }

                const std::string linkRelsPath = BuildRelsPathForSourcePart(linkXmlPath);
                std::unordered_map<std::string, RelationshipEntry> linkRels;
                if (!linkRelsPath.empty()) {
                    const std::string linkRelsXml = archive.ReadFile(linkRelsPath);
                    if (!linkRelsXml.empty()) {
                        linkRels = ParseRelationshipsForPart(linkXmlPath, linkRelsXml);
                    }
                }

                std::string bookRid;
                pugi::xml_node externalBookNode = FindChildByLocalName(linkRoot, "externalBook");
                if (externalBookNode) {
                    bookRid = GetAttributeByLocalName(externalBookNode, "id"); // r:id
                }
                if (!bookRid.empty()) {
                    link["book_rId"] = bookRid;
                }

                const RelationshipEntry* targetEntry = nullptr;
                if (!bookRid.empty()) {
                    auto tr = linkRels.find(bookRid);
                    if (tr != linkRels.end()) {
                        targetEntry = &tr->second;
                    }
                }

                if (!targetEntry) {
                    for (const auto& kv : linkRels) {
                        if (StringContains(kv.second.type, "/externalLinkPath")) {
                            targetEntry = &kv.second;
                            break;
                        }
                    }
                }

                if (!targetEntry && linkRels.size() == 1) {
                    targetEntry = &linkRels.begin()->second;
                }

                if (targetEntry) {
                    if (targetEntry->target_mode == "External") {
                        link["target"] = targetEntry->target;
                        link["target_mode"] = "External";
                    } else if (!targetEntry->target_path.empty()) {
                        link["target"] = targetEntry->target_path;
                    } else if (!targetEntry->target.empty()) {
                        link["target"] = targetEntry->target;
                    }
                }

                externalLinks.push_back(std::move(link));
            }

            if (!externalLinks.empty()) {
                workbook["external_links"] = std::move(externalLinks);
            }
        }
    }

    nlohmann::json featureFlags = nlohmann::json::object();
    featureFlags["has_merge_cells"] = hasMergeCells;
    featureFlags["has_data_validations"] = hasDataValidations;
    featureFlags["has_conditional_formatting"] = hasConditionalFormatting;
    featureFlags["has_hyperlinks"] = hasHyperlinks;
    featureFlags["has_auto_filter"] = hasAutoFilter;
    featureFlags["has_formulas"] = hasFormulas;
    featureFlags["formula_eval_enabled"] = formulaEvalEnabled;
    featureFlags["has_formulas_without_cached_values"] = (formulaCellsWithoutCachedValue > 0);
    featureFlags["formula_cells_without_cached_value"] = formulaCellsWithoutCachedValue;
    featureFlags["formula_cells_evaluated"] = formulaCellsEvaluated;
    featureFlags["formula_cells_eval_errors"] = formulaCellsEvalErrors;
    featureFlags["has_comments"] = !FindByPrefix(fileList, "xl/comments").empty();
    featureFlags["has_threaded_comments"] = !FindByPrefix(fileList, "xl/threadedComments").empty();
    featureFlags["has_drawings"] = hasDrawingsBySheetTag || !FindByPrefix(fileList, "xl/drawings/").empty();
    featureFlags["has_charts"] = !FindByPrefix(fileList, "xl/charts/").empty();
    featureFlags["has_external_links"] = !FindByPrefix(fileList, "xl/externalLinks/").empty();
    featureFlags["has_pivot_tables"] = !FindByPrefix(fileList, "xl/pivotTables/").empty();
    featureFlags["has_slicers"] = !FindByPrefix(fileList, "xl/slicers/").empty() ||
                                   !FindByPrefix(fileList, "xl/slicerCaches/").empty();

    workbook["feature_flags"] = featureFlags;
    root["workbook"] = workbook;
    root["sheets"] = sheets;

    if (semanticLevel >= 5 && semanticErrors.is_array() && !semanticErrors.empty()) {
        root["errors"] = std::move(semanticErrors);
    }

    nlohmann::json passthrough = nlohmann::json::array();
    const std::vector<std::string> passthroughPrefixes = {
        "xl/externalLinks/",
        "xl/drawings/",
        "xl/charts/",
        "xl/comments",
        "xl/threadedComments",
        "xl/pivotTables/",
        "xl/pivotCache/",
        "xl/slicers/",
        "xl/slicerCaches/",
        "customXml/",
        "docProps/custom.xml"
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

    filePath_ = filePath;
    jsonCache_ = std::move(root);
    loaded_ = true;
    return true;
}

std::string ExcelReader::ToJson() const {
    if (!loaded_) {
        return MakeErrorJson("未加载 Excel 文件").dump();
    }
    return jsonCache_.dump(2);
}

bool ExcelReader::SaveToJson(const std::string& outputPath) const {
    if (!loaded_ || outputPath.empty()) {
        return false;
    }

    try {
        const std::filesystem::path outPath = PathCompat::FromUtf8OrAcp(outputPath);
        const auto dir = outPath.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }

        std::ofstream file(outPath, std::ios::out | std::ios::trunc);
        if (!file.is_open()) {
            return false;
        }

        file << jsonCache_.dump(2);
        return true;
    } catch (...) {
        return false;
    }
}

std::string ExcelReader::ReadToJson(const std::string& filePath) {
    ExcelReader reader;
    if (!reader.Load(filePath)) {
        return reader.jsonCache_.is_object()
                   ? reader.jsonCache_.dump()
                   : MakeErrorJson("读取 Excel 失败").dump();
    }
    return reader.ToJson();
}

std::string ExcelReader::ReadToJson(const std::string& filePath, const ExcelReadOptions& options) {
    ExcelReader reader;
    if (!reader.Load(filePath, options)) {
        return reader.jsonCache_.is_object()
                   ? reader.jsonCache_.dump()
                   : MakeErrorJson("读取 Excel 失败").dump();
    }
    return reader.ToJson();
}

} // namespace OfficeHelper
