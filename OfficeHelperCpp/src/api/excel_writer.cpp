#include "api/excel_writer.hpp"

#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <algorithm>
#include <atomic>
#include <cctype>
#include <chrono>
#include <filesystem>
#include <iomanip>
#include <nlohmann/json.hpp>
#include <optional>
#include <pugixml.hpp>
#include <sstream>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace OfficeHelper {

namespace {

struct SheetInfo {
    int index = 0;
    std::string name;
    std::string path;
};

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

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return qName;
    }
    return qName.substr(pos + 1);
}

std::string GetAttributeByLocalName(pugi::xml_node node, const std::string& localName) {
    for (const pugi::xml_attribute attr : node.attributes()) {
        if (GetLocalName(attr.name()) == localName) {
            return attr.value();
        }
    }
    return "";
}

pugi::xml_node FindChildByLocalName(pugi::xml_node parent, const std::string& localName) {
    for (pugi::xml_node child : parent.children()) {
        if (GetLocalName(child.name()) == localName) {
            return child;
        }
    }
    return pugi::xml_node();
}

pugi::xml_node FindOrAppendChild(pugi::xml_node parent, const std::string& childName) {
    pugi::xml_node child = parent.child(childName.c_str());
    if (!child) {
        child = parent.append_child(childName.c_str());
    }
    return child;
}

void RemoveChildrenByLocalName(pugi::xml_node parent, const std::string& localName) {
    std::vector<pugi::xml_node> toRemove;
    for (pugi::xml_node child : parent.children()) {
        if (GetLocalName(child.name()) == localName) {
            toRemove.push_back(child);
        }
    }

    for (pugi::xml_node child : toRemove) {
        parent.remove_child(child);
    }
}

bool NeedsXmlSpacePreserve(const std::string& text) {
    if (text.empty()) {
        return false;
    }

    const char first = text.front();
    const char last = text.back();
    const bool leadingSpace = std::isspace(static_cast<unsigned char>(first)) != 0;
    const bool trailingSpace = std::isspace(static_cast<unsigned char>(last)) != 0;
    return leadingSpace || trailingSpace;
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

std::string BuildCellReference(int rowIndex, int colIndex) {
    if (rowIndex <= 0 || colIndex <= 0) {
        return "";
    }

    std::string colName;
    int col = colIndex;
    while (col > 0) {
        const int rem = (col - 1) % 26;
        colName.insert(colName.begin(), static_cast<char>('A' + rem));
        col = (col - 1) / 26;
    }

    return colName + std::to_string(rowIndex);
}

std::string JsonScalarToString(const nlohmann::json& value) {
    if (value.is_string()) {
        return value.get<std::string>();
    }
    if (value.is_boolean()) {
        return value.get<bool>() ? "1" : "0";
    }
    if (value.is_number_integer()) {
        return std::to_string(value.get<long long>());
    }
    if (value.is_number_unsigned()) {
        return std::to_string(value.get<unsigned long long>());
    }
    if (value.is_number_float()) {
        return value.dump();
    }
    return value.dump();
}

bool ParseMergeRange(
    const std::string& rawRange,
    int& row1,
    int& col1,
    int& row2,
    int& col2,
    std::string& normalizedRange
) {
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

    if (!ParseCellReference(lhs, row1, col1) || !ParseCellReference(rhs, row2, col2)) {
        return false;
    }

    if (row1 > row2) {
        std::swap(row1, row2);
    }
    if (col1 > col2) {
        std::swap(col1, col2);
    }

    normalizedRange = BuildCellReference(row1, col1) + ":" + BuildCellReference(row2, col2);
    return true;
}

pugi::xml_node EnsureRowNode(pugi::xml_node sheetDataNode, int rowIndex) {
    pugi::xml_node insertBefore;

    for (pugi::xml_node rowNode : sheetDataNode.children()) {
        if (GetLocalName(rowNode.name()) != "row") {
            continue;
        }

        const int currentRow = rowNode.attribute("r").as_int(0);
        if (currentRow == rowIndex) {
            return rowNode;
        }
        if (currentRow > rowIndex && !insertBefore) {
            insertBefore = rowNode;
        }
    }

    pugi::xml_node newRow;
    if (insertBefore) {
        newRow = sheetDataNode.insert_child_before("row", insertBefore);
    } else {
        newRow = sheetDataNode.append_child("row");
    }
    newRow.append_attribute("r").set_value(rowIndex);
    return newRow;
}

pugi::xml_node EnsureCellNode(pugi::xml_node rowNode, int rowIndex, int colIndex) {
    const std::string targetRef = BuildCellReference(rowIndex, colIndex);
    pugi::xml_node insertBefore;

    for (pugi::xml_node cellNode : rowNode.children()) {
        if (GetLocalName(cellNode.name()) != "c") {
            continue;
        }

        const std::string cellRef = NormalizeCellReference(cellNode.attribute("r").as_string(""));
        int parsedRow = 0;
        int parsedCol = 0;
        if (!ParseCellReference(cellRef, parsedRow, parsedCol)) {
            continue;
        }

        if (parsedRow == rowIndex && parsedCol == colIndex) {
            return cellNode;
        }
        if (parsedCol > colIndex && !insertBefore) {
            insertBefore = cellNode;
        }
    }

    pugi::xml_node newCell;
    if (insertBefore) {
        newCell = rowNode.insert_child_before("c", insertBefore);
    } else {
        newCell = rowNode.append_child("c");
    }
    newCell.append_attribute("r").set_value(targetRef.c_str());
    return newCell;
}

pugi::xml_node FindRowNode(pugi::xml_node sheetDataNode, int rowIndex) {
    if (!sheetDataNode || rowIndex <= 0) {
        return pugi::xml_node();
    }

    for (pugi::xml_node rowNode : sheetDataNode.children()) {
        if (GetLocalName(rowNode.name()) != "row") {
            continue;
        }
        const int currentRow = rowNode.attribute("r").as_int(0);
        if (currentRow == rowIndex) {
            return rowNode;
        }
    }
    return pugi::xml_node();
}

pugi::xml_node FindCellNode(pugi::xml_node rowNode, int rowIndex, int colIndex) {
    if (!rowNode || rowIndex <= 0 || colIndex <= 0) {
        return pugi::xml_node();
    }

    for (pugi::xml_node cellNode : rowNode.children()) {
        if (GetLocalName(cellNode.name()) != "c") {
            continue;
        }

        const std::string cellRef = NormalizeCellReference(cellNode.attribute("r").as_string(""));
        int parsedRow = 0;
        int parsedCol = 0;
        if (!ParseCellReference(cellRef, parsedRow, parsedCol)) {
            continue;
        }
        if (parsedRow == rowIndex && parsedCol == colIndex) {
            return cellNode;
        }
    }

    return pugi::xml_node();
}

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

bool ResolveSheetPath(
    const nlohmann::json& op,
    const std::vector<SheetInfo>& sheets,
    std::string& outSheetPath
) {
    if (op.contains("sheet_path") && op["sheet_path"].is_string()) {
        outSheetPath = NormalizeZipPath(op["sheet_path"].get<std::string>());
        return !outSheetPath.empty();
    }

    if (op.contains("sheet_index") && op["sheet_index"].is_number_integer()) {
        const int idx = op["sheet_index"].get<int>();
        for (const auto& sheet : sheets) {
            if (sheet.index == idx) {
                outSheetPath = sheet.path;
                return true;
            }
        }
    }

    if (op.contains("sheet_name") && op["sheet_name"].is_string()) {
        const std::string name = op["sheet_name"].get<std::string>();
        for (const auto& sheet : sheets) {
            if (sheet.name == name) {
                outSheetPath = sheet.path;
                return true;
            }
        }
    }

    if (op.contains("sheet")) {
        if (op["sheet"].is_number_integer()) {
            const int idx = op["sheet"].get<int>();
            for (const auto& sheet : sheets) {
                if (sheet.index == idx) {
                    outSheetPath = sheet.path;
                    return true;
                }
            }
        } else if (op["sheet"].is_string()) {
            const std::string name = op["sheet"].get<std::string>();
            for (const auto& sheet : sheets) {
                if (sheet.name == name) {
                    outSheetPath = sheet.path;
                    return true;
                }
            }
        }
    }

    return false;
}

pugi::xml_document* GetOrLoadSheetDoc(
    ZipArchive& archive,
    const std::string& sheetPath,
    std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>>& sheetDocs
) {
    auto it = sheetDocs.find(sheetPath);
    if (it != sheetDocs.end()) {
        return it->second.get();
    }

    const std::string xml = archive.ReadFile(sheetPath);
    if (xml.empty()) {
        return nullptr;
    }

    auto doc = std::make_unique<pugi::xml_document>();
    if (!doc->load_string(xml.c_str())) {
        return nullptr;
    }

    pugi::xml_document* rawPtr = doc.get();
    sheetDocs.emplace(sheetPath, std::move(doc));
    return rawPtr;
}

bool EnsureSheetDataAndCell(
    pugi::xml_document& doc,
    const std::string& cellRef,
    pugi::xml_node& outCellNode
) {
    int rowIndex = 0;
    int colIndex = 0;
    if (!ParseCellReference(cellRef, rowIndex, colIndex)) {
        return false;
    }

    pugi::xml_node worksheetNode = doc.document_element();
    if (!worksheetNode || GetLocalName(worksheetNode.name()) != "worksheet") {
        return false;
    }

    pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
    if (!sheetDataNode) {
        pugi::xml_node dimensionNode = FindChildByLocalName(worksheetNode, "dimension");
        if (dimensionNode) {
            sheetDataNode = worksheetNode.insert_child_after("sheetData", dimensionNode);
        } else {
            sheetDataNode = worksheetNode.prepend_child("sheetData");
        }
    }

    pugi::xml_node rowNode = EnsureRowNode(sheetDataNode, rowIndex);
    outCellNode = EnsureCellNode(rowNode, rowIndex, colIndex);
    return static_cast<bool>(outCellNode);
}

std::string DoubleToOoxmlString(double v) {
    // Avoid locale-dependent formatting and keep stable output.
    std::ostringstream oss;
    oss.imbue(std::locale::classic());
    oss << std::setprecision(15) << v;
    return oss.str();
}

pugi::xml_node EnsureSheetDataNode(pugi::xml_document& doc) {
    pugi::xml_node worksheetNode = doc.document_element();
    if (!worksheetNode || GetLocalName(worksheetNode.name()) != "worksheet") {
        return pugi::xml_node();
    }

    pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
    if (!sheetDataNode) {
        pugi::xml_node dimensionNode = FindChildByLocalName(worksheetNode, "dimension");
        if (dimensionNode) {
            sheetDataNode = worksheetNode.insert_child_after("sheetData", dimensionNode);
        } else {
            sheetDataNode = worksheetNode.prepend_child("sheetData");
        }
    }
    return sheetDataNode;
}

pugi::xml_node EnsureColsNode(pugi::xml_document& doc) {
    pugi::xml_node worksheetNode = doc.document_element();
    if (!worksheetNode || GetLocalName(worksheetNode.name()) != "worksheet") {
        return pugi::xml_node();
    }

    pugi::xml_node colsNode = FindChildByLocalName(worksheetNode, "cols");
    if (colsNode) {
        return colsNode;
    }

    // In OOXML, <cols> is typically placed before <sheetData>.
    pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
    if (sheetDataNode) {
        colsNode = worksheetNode.insert_child_before("cols", sheetDataNode);
    } else {
        colsNode = worksheetNode.prepend_child("cols");
    }
    return colsNode;
}

bool ApplySetRowProps(pugi::xml_document& doc, const nlohmann::json& op) {
    const int rowIndex =
        op.value("row", 0) != 0 ? op.value("row", 0)
        : op.value("r", 0);
    if (rowIndex <= 0) {
        return false;
    }

    const bool hasHeight = op.contains("height") && op["height"].is_number();
    const bool hasHidden = op.contains("hidden") && op["hidden"].is_boolean();
    if (!hasHeight && !hasHidden) {
        return false;
    }

    pugi::xml_node sheetDataNode = EnsureSheetDataNode(doc);
    if (!sheetDataNode) {
        return false;
    }

    pugi::xml_node rowNode = EnsureRowNode(sheetDataNode, rowIndex);
    if (!rowNode) {
        return false;
    }

    if (hasHeight) {
        const double height = op["height"].get<double>();
        if (!(height > 0.0)) {
            return false;
        }
        rowNode.remove_attribute("ht");
        rowNode.append_attribute("ht").set_value(DoubleToOoxmlString(height).c_str());
        rowNode.remove_attribute("customHeight");
        rowNode.append_attribute("customHeight").set_value(1);
    }

    if (hasHidden) {
        const bool hidden = op["hidden"].get<bool>();
        if (hidden) {
            rowNode.remove_attribute("hidden");
            rowNode.append_attribute("hidden").set_value(1);
        } else {
            rowNode.remove_attribute("hidden");
        }
    }

    return true;
}

bool ApplySetColProps(pugi::xml_document& doc, const nlohmann::json& op) {
    int minCol = 0;
    int maxCol = 0;

    if (op.contains("col") && op["col"].is_number_integer()) {
        minCol = op["col"].get<int>();
        maxCol = minCol;
    } else if (op.contains("min") && op["min"].is_number_integer() &&
               op.contains("max") && op["max"].is_number_integer()) {
        minCol = op["min"].get<int>();
        maxCol = op["max"].get<int>();
    } else if (op.contains("col_min") && op["col_min"].is_number_integer() &&
               op.contains("col_max") && op["col_max"].is_number_integer()) {
        minCol = op["col_min"].get<int>();
        maxCol = op["col_max"].get<int>();
    }

    if (minCol <= 0 || maxCol <= 0) {
        return false;
    }
    if (minCol > maxCol) {
        std::swap(minCol, maxCol);
    }

    const bool hasWidth = op.contains("width") && op["width"].is_number();
    const bool hasHidden = op.contains("hidden") && op["hidden"].is_boolean();
    if (!hasWidth && !hasHidden) {
        return false;
    }

    pugi::xml_node colsNode = EnsureColsNode(doc);
    if (!colsNode) {
        return false;
    }

    pugi::xml_node target;
    for (pugi::xml_node colNode : colsNode.children()) {
        if (GetLocalName(colNode.name()) != "col") {
            continue;
        }
        const int minV = colNode.attribute("min").as_int(0);
        const int maxV = colNode.attribute("max").as_int(0);
        if (minV == minCol && maxV == maxCol) {
            target = colNode;
            break;
        }
    }
    if (!target) {
        target = colsNode.append_child("col");
        target.append_attribute("min").set_value(minCol);
        target.append_attribute("max").set_value(maxCol);
    }

    if (hasWidth) {
        const double width = op["width"].get<double>();
        if (!(width > 0.0)) {
            return false;
        }
        target.remove_attribute("width");
        target.append_attribute("width").set_value(DoubleToOoxmlString(width).c_str());
        target.remove_attribute("customWidth");
        target.append_attribute("customWidth").set_value(1);
    }

    if (hasHidden) {
        const bool hidden = op["hidden"].get<bool>();
        if (hidden) {
            target.remove_attribute("hidden");
            target.append_attribute("hidden").set_value(1);
        } else {
            target.remove_attribute("hidden");
        }
    }

    return true;
}

bool FindSheetDataAndCell(
    pugi::xml_document& doc,
    const std::string& cellRef,
    pugi::xml_node& outCellNode
) {
    outCellNode = pugi::xml_node();
    int rowIndex = 0;
    int colIndex = 0;
    if (!ParseCellReference(cellRef, rowIndex, colIndex)) {
        return false;
    }

    pugi::xml_node worksheetNode = doc.document_element();
    if (!worksheetNode || GetLocalName(worksheetNode.name()) != "worksheet") {
        return false;
    }

    pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
    if (!sheetDataNode) {
        return true; // no sheet data => cell missing (idempotent)
    }

    pugi::xml_node rowNode = FindRowNode(sheetDataNode, rowIndex);
    if (!rowNode) {
        return true;
    }

    outCellNode = FindCellNode(rowNode, rowIndex, colIndex);
    return true;
}

bool ApplySetCellValue(pugi::xml_document& doc, const nlohmann::json& op) {
    const std::string cellRef = NormalizeCellReference(op.value("cell", ""));
    if (cellRef.empty()) {
        return false;
    }

    pugi::xml_node cellNode;
    if (!EnsureSheetDataAndCell(doc, cellRef, cellNode)) {
        return false;
    }

    RemoveChildrenByLocalName(cellNode, "f");
    RemoveChildrenByLocalName(cellNode, "v");
    RemoveChildrenByLocalName(cellNode, "is");

    if (!op.contains("value") || op["value"].is_null()) {
        cellNode.remove_attribute("t");
        return true;
    }

    const nlohmann::json value = op["value"];
    if (value.is_string()) {
        cellNode.remove_attribute("t");
        cellNode.append_attribute("t").set_value("inlineStr");

        pugi::xml_node isNode = cellNode.append_child("is");
        pugi::xml_node tNode = isNode.append_child("t");
        const std::string text = value.get<std::string>();
        tNode.text().set(text.c_str());
        if (NeedsXmlSpacePreserve(text)) {
            tNode.append_attribute("xml:space").set_value("preserve");
        }
        return true;
    }

    if (value.is_boolean()) {
        cellNode.remove_attribute("t");
        cellNode.append_attribute("t").set_value("b");
        pugi::xml_node vNode = cellNode.append_child("v");
        vNode.text().set(value.get<bool>() ? "1" : "0");
        return true;
    }

    if (value.is_number()) {
        cellNode.remove_attribute("t");
        pugi::xml_node vNode = cellNode.append_child("v");
        vNode.text().set(JsonScalarToString(value).c_str());
        return true;
    }

    return false;
}

bool ApplyClearCell(pugi::xml_document& doc, const nlohmann::json& op) {
    const std::string cellRef = NormalizeCellReference(op.value("cell", ""));
    if (cellRef.empty()) {
        return false;
    }

    pugi::xml_node cellNode;
    if (!FindSheetDataAndCell(doc, cellRef, cellNode)) {
        return false;
    }
    if (!cellNode) {
        return true; // missing cell is a no-op
    }

    RemoveChildrenByLocalName(cellNode, "f");
    RemoveChildrenByLocalName(cellNode, "v");
    RemoveChildrenByLocalName(cellNode, "is");
    cellNode.remove_attribute("t");

    const bool clearStyle = op.value("clear_style", false);
    if (clearStyle) {
        cellNode.remove_attribute("s");
    }

    return true;
}

bool ApplySetCellFormula(pugi::xml_document& doc, const nlohmann::json& op) {
    const std::string cellRef = NormalizeCellReference(op.value("cell", ""));
    const std::string formula = op.value("formula", "");
    if (cellRef.empty() || formula.empty()) {
        return false;
    }

    pugi::xml_node cellNode;
    if (!EnsureSheetDataAndCell(doc, cellRef, cellNode)) {
        return false;
    }

    RemoveChildrenByLocalName(cellNode, "is");

    pugi::xml_node fNode = FindOrAppendChild(cellNode, "f");
    fNode.text().set(formula.c_str());

    if (op.contains("cached_value")) {
        RemoveChildrenByLocalName(cellNode, "v");
        if (!op["cached_value"].is_null()) {
            pugi::xml_node vNode = cellNode.append_child("v");
            vNode.text().set(JsonScalarToString(op["cached_value"]).c_str());
        }
    }

    const std::string resultType = op.value("result_type", "");
    if (!resultType.empty()) {
        cellNode.remove_attribute("t");
        cellNode.append_attribute("t").set_value(resultType.c_str());
    } else if (std::string(cellNode.attribute("t").as_string("")) == "inlineStr") {
        cellNode.remove_attribute("t");
    }

    return true;
}

struct ParsedFontInfo {
    std::string name;
    double size = 0.0;
    std::string argb; // 8-hex, e.g. FF112233
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strike = false;
};

bool IsHexChar(char c) {
    return std::isxdigit(static_cast<unsigned char>(c)) != 0;
}

std::string ToUpperHex(std::string v) {
    for (char& c : v) {
        c = static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
    }
    return v;
}

std::optional<std::string> NormalizeColorToArgb(const std::string& raw) {
    if (raw.empty()) {
        return std::nullopt;
    }

    std::string v = raw;
    if (!v.empty() && v.front() == '#') {
        v.erase(v.begin());
    }
    v = ToUpperHex(v);

    if (v.size() == 6) {
        for (const char c : v) {
            if (!IsHexChar(c)) {
                return std::nullopt;
            }
        }
        return std::string("FF") + v;
    }
    if (v.size() == 8) {
        for (const char c : v) {
            if (!IsHexChar(c)) {
                return std::nullopt;
            }
        }
        return v;
    }
    return std::nullopt;
}

pugi::xml_node FindChildWithLocalName(pugi::xml_node parent, const std::string& localName) {
    for (pugi::xml_node child : parent.children()) {
        if (GetLocalName(child.name()) == localName) {
            return child;
        }
    }
    return pugi::xml_node();
}

pugi::xml_node FindOrAppendChildByLocalName(pugi::xml_node parent, const std::string& localName) {
    pugi::xml_node child = FindChildWithLocalName(parent, localName);
    if (!child) {
        child = parent.append_child(localName.c_str());
    }
    return child;
}

ParsedFontInfo ReadFontInfo(pugi::xml_node fontNode) {
    ParsedFontInfo info;
    if (!fontNode) {
        return info;
    }

    info.bold = static_cast<bool>(FindChildWithLocalName(fontNode, "b"));
    info.italic = static_cast<bool>(FindChildWithLocalName(fontNode, "i"));
    info.underline = static_cast<bool>(FindChildWithLocalName(fontNode, "u"));
    info.strike = static_cast<bool>(FindChildWithLocalName(fontNode, "strike"));

    if (pugi::xml_node nameNode = FindChildWithLocalName(fontNode, "name")) {
        info.name = nameNode.attribute("val").as_string("");
    }
    if (pugi::xml_node szNode = FindChildWithLocalName(fontNode, "sz")) {
        info.size = szNode.attribute("val").as_double(0.0);
    }
    if (pugi::xml_node colorNode = FindChildWithLocalName(fontNode, "color")) {
        const std::string rgb = colorNode.attribute("rgb").as_string("");
        if (!rgb.empty()) {
            info.argb = ToUpperHex(rgb);
        }
    }

    return info;
}

bool FontInfoEquals(const ParsedFontInfo& a, const ParsedFontInfo& b) {
    return a.name == b.name && a.size == b.size && a.argb == b.argb && a.bold == b.bold && a.italic == b.italic &&
           a.underline == b.underline && a.strike == b.strike;
}

std::optional<int> FindExistingFontId(pugi::xml_node fontsNode, const ParsedFontInfo& wanted) {
    int idx = 0;
    for (pugi::xml_node fontNode : fontsNode.children()) {
        if (GetLocalName(fontNode.name()) != "font") {
            continue;
        }
        const ParsedFontInfo info = ReadFontInfo(fontNode);
        if (FontInfoEquals(info, wanted)) {
            return idx;
        }
        ++idx;
    }
    return std::nullopt;
}

int AppendFont(pugi::xml_node fontsNode, const ParsedFontInfo& font) {
    pugi::xml_node fontNode = fontsNode.append_child("font");
    if (font.bold) {
        fontNode.append_child("b");
    }
    if (font.italic) {
        fontNode.append_child("i");
    }
    if (font.underline) {
        fontNode.append_child("u");
    }
    if (font.strike) {
        fontNode.append_child("strike");
    }
    if (font.size > 0.0) {
        pugi::xml_node sz = fontNode.append_child("sz");
        sz.append_attribute("val").set_value(font.size);
    }
    if (!font.argb.empty()) {
        pugi::xml_node color = fontNode.append_child("color");
        color.append_attribute("rgb").set_value(font.argb.c_str());
    }
    if (!font.name.empty()) {
        pugi::xml_node name = fontNode.append_child("name");
        name.append_attribute("val").set_value(font.name.c_str());
    }

    int count = 0;
    for (pugi::xml_node n : fontsNode.children()) {
        if (GetLocalName(n.name()) == "font") {
            ++count;
        }
    }
    fontsNode.remove_attribute("count");
    fontsNode.append_attribute("count").set_value(count);
    return count - 1;
}

struct ParsedFillInfo {
    std::string pattern_type; // e.g. solid
    std::string fg_argb;      // 8-hex
};

ParsedFillInfo ReadFillInfo(pugi::xml_node fillNode) {
    ParsedFillInfo info;
    if (!fillNode) {
        return info;
    }

    pugi::xml_node patternFill = FindChildWithLocalName(fillNode, "patternFill");
    if (!patternFill) {
        return info;
    }

    info.pattern_type = patternFill.attribute("patternType").as_string("");
    if (pugi::xml_node fg = FindChildWithLocalName(patternFill, "fgColor")) {
        const std::string rgb = fg.attribute("rgb").as_string("");
        if (!rgb.empty()) {
            info.fg_argb = ToUpperHex(rgb);
        }
    }
    return info;
}

bool FillInfoEquals(const ParsedFillInfo& a, const ParsedFillInfo& b) {
    return a.pattern_type == b.pattern_type && a.fg_argb == b.fg_argb;
}

std::optional<int> FindExistingFillId(pugi::xml_node fillsNode, const ParsedFillInfo& wanted) {
    int idx = 0;
    for (pugi::xml_node fillNode : fillsNode.children()) {
        if (GetLocalName(fillNode.name()) != "fill") {
            continue;
        }
        const ParsedFillInfo info = ReadFillInfo(fillNode);
        if (FillInfoEquals(info, wanted)) {
            return idx;
        }
        ++idx;
    }
    return std::nullopt;
}

int AppendFill(pugi::xml_node fillsNode, const ParsedFillInfo& fill) {
    pugi::xml_node fillNode = fillsNode.append_child("fill");
    pugi::xml_node patternFill = fillNode.append_child("patternFill");
    if (!fill.pattern_type.empty()) {
        patternFill.append_attribute("patternType").set_value(fill.pattern_type.c_str());
    }

    if (!fill.fg_argb.empty()) {
        pugi::xml_node fg = patternFill.append_child("fgColor");
        fg.append_attribute("rgb").set_value(fill.fg_argb.c_str());

        // Excel typically includes bgColor for solid fills; keep it deterministic.
        pugi::xml_node bg = patternFill.append_child("bgColor");
        bg.append_attribute("indexed").set_value(64);
    }

    int count = 0;
    for (pugi::xml_node n : fillsNode.children()) {
        if (GetLocalName(n.name()) == "fill") {
            ++count;
        }
    }
    fillsNode.remove_attribute("count");
    fillsNode.append_attribute("count").set_value(count);
    return count - 1;
}

std::optional<int> FindExistingNumFmtId(pugi::xml_node numFmtsNode, const std::string& formatCode) {
    for (pugi::xml_node node : numFmtsNode.children()) {
        if (GetLocalName(node.name()) != "numFmt") {
            continue;
        }
        const std::string code = node.attribute("formatCode").as_string("");
        if (code == formatCode) {
            return node.attribute("numFmtId").as_int(-1);
        }
    }
    return std::nullopt;
}

int AllocateCustomNumFmtId(pugi::xml_node numFmtsNode) {
    int maxId = 163;
    for (pugi::xml_node node : numFmtsNode.children()) {
        if (GetLocalName(node.name()) != "numFmt") {
            continue;
        }
        const int id = node.attribute("numFmtId").as_int(-1);
        if (id > maxId) {
            maxId = id;
        }
    }
    if (maxId < 163) {
        maxId = 163;
    }
    return maxId + 1;
}

bool HasCustomNumFmtId(pugi::xml_node numFmtsNode, int numFmtId) {
    for (pugi::xml_node node : numFmtsNode.children()) {
        if (GetLocalName(node.name()) != "numFmt") {
            continue;
        }
        if (node.attribute("numFmtId").as_int(-1) == numFmtId) {
            return true;
        }
    }
    return false;
}

void UpdateCountAttr(pugi::xml_node parent, const std::string& childLocalName) {
    int count = 0;
    for (pugi::xml_node n : parent.children()) {
        if (GetLocalName(n.name()) == childLocalName) {
            ++count;
        }
    }
    parent.remove_attribute("count");
    parent.append_attribute("count").set_value(count);
}

bool ApplySetCellFormat(pugi::xml_document& sheetDoc, pugi::xml_document& stylesDoc, const nlohmann::json& op) {
    const std::string cellRef = NormalizeCellReference(op.value("cell", ""));
    if (cellRef.empty()) {
        return false;
    }

    const bool hasFont = op.contains("font") && op["font"].is_object();
    const bool hasNumberFormat = op.contains("number_format") && op["number_format"].is_object();
    const bool hasFill = op.contains("fill") && op["fill"].is_object();
    if (!hasFont && !hasNumberFormat && !hasFill) {
        return false;
    }

    pugi::xml_node cellNode;
    if (!EnsureSheetDataAndCell(sheetDoc, cellRef, cellNode)) {
        return false;
    }

    pugi::xml_node styleSheet = stylesDoc.document_element();
    if (!styleSheet || GetLocalName(styleSheet.name()) != "styleSheet") {
        return false;
    }

    pugi::xml_node fontsNode = FindOrAppendChildByLocalName(styleSheet, "fonts");
    pugi::xml_node fillsNode = FindOrAppendChildByLocalName(styleSheet, "fills");
    pugi::xml_node cellXfsNode = FindOrAppendChildByLocalName(styleSheet, "cellXfs");
    if (!fontsNode || !fillsNode || !cellXfsNode) {
        return false;
    }

    // Collect cellXfs list and pick base xf.
    std::vector<pugi::xml_node> xfs;
    for (pugi::xml_node xfNode : cellXfsNode.children()) {
        if (GetLocalName(xfNode.name()) == "xf") {
            xfs.push_back(xfNode);
        }
    }
    if (xfs.empty()) {
        // Create a default xf if the file is minimal/invalid.
        pugi::xml_node xf = cellXfsNode.append_child("xf");
        xf.append_attribute("numFmtId").set_value(0);
        xf.append_attribute("fontId").set_value(0);
        xf.append_attribute("fillId").set_value(0);
        xf.append_attribute("borderId").set_value(0);
        xf.append_attribute("xfId").set_value(0);
        xfs.push_back(xf);
    }

    int baseStyleId = -1;
    if (op.contains("base_style_id") && op["base_style_id"].is_number_integer()) {
        baseStyleId = op["base_style_id"].get<int>();
    } else {
        baseStyleId = cellNode.attribute("s").as_int(0);
    }
    if (baseStyleId < 0 || baseStyleId >= static_cast<int>(xfs.size())) {
        baseStyleId = 0;
    }
    const pugi::xml_node baseXf = xfs[static_cast<size_t>(baseStyleId)];

    int fontId = baseXf.attribute("fontId").as_int(0);
    int fillId = baseXf.attribute("fillId").as_int(0);
    int numFmtId = baseXf.attribute("numFmtId").as_int(0);

    // Compute new fontId if requested.
    if (hasFont) {
        ParsedFontInfo derived;

        // Read base font if available.
        pugi::xml_node baseFontNode;
        int idx = 0;
        for (pugi::xml_node f : fontsNode.children()) {
            if (GetLocalName(f.name()) != "font") {
                continue;
            }
            if (idx == fontId) {
                baseFontNode = f;
                break;
            }
            ++idx;
        }
        derived = ReadFontInfo(baseFontNode);

        const nlohmann::json fontObj = op["font"];
        if (fontObj.contains("name") && fontObj["name"].is_string()) {
            derived.name = fontObj["name"].get<std::string>();
        }
        if (fontObj.contains("size") && (fontObj["size"].is_number_float() || fontObj["size"].is_number_integer())) {
            derived.size = fontObj["size"].get<double>();
        }
        if (fontObj.contains("color") && fontObj["color"].is_string()) {
            const auto argb = NormalizeColorToArgb(fontObj["color"].get<std::string>());
            if (!argb) {
                return false;
            }
            derived.argb = *argb;
        }
        if (fontObj.contains("bold") && fontObj["bold"].is_boolean()) {
            derived.bold = fontObj["bold"].get<bool>();
        }
        if (fontObj.contains("italic") && fontObj["italic"].is_boolean()) {
            derived.italic = fontObj["italic"].get<bool>();
        }
        if (fontObj.contains("underline") && fontObj["underline"].is_boolean()) {
            derived.underline = fontObj["underline"].get<bool>();
        }
        if (fontObj.contains("strike") && fontObj["strike"].is_boolean()) {
            derived.strike = fontObj["strike"].get<bool>();
        }

        if (auto existing = FindExistingFontId(fontsNode, derived)) {
            fontId = *existing;
        } else {
            fontId = AppendFont(fontsNode, derived);
        }
    }

    if (hasFill) {
        ParsedFillInfo derived;

        // Basic solid fill with fgColor only (MVP).
        derived.pattern_type = "solid";

        const nlohmann::json fillObj = op["fill"];
        if (fillObj.contains("pattern") && fillObj["pattern"].is_string()) {
            derived.pattern_type = fillObj["pattern"].get<std::string>();
        }
        if (fillObj.contains("color") && fillObj["color"].is_string()) {
            const auto argb = NormalizeColorToArgb(fillObj["color"].get<std::string>());
            if (!argb) {
                return false;
            }
            derived.fg_argb = *argb;
        } else {
            return false;
        }

        if (auto existing = FindExistingFillId(fillsNode, derived)) {
            fillId = *existing;
        } else {
            fillId = AppendFill(fillsNode, derived);
        }
    }

    // Compute new numFmtId if requested.
    if (hasNumberFormat) {
        const nlohmann::json nf = op["number_format"];
        if (nf.contains("numFmtId") && nf["numFmtId"].is_number_integer()) {
            const int requested = nf["numFmtId"].get<int>();
            if (requested < 0) {
                return false;
            }
            if (requested >= 164) {
                pugi::xml_node numFmtsNode = FindChildWithLocalName(styleSheet, "numFmts");
                if (!numFmtsNode || !HasCustomNumFmtId(numFmtsNode, requested)) {
                    // Custom numFmtId must exist if user references it directly.
                    return false;
                }
            }
            numFmtId = requested;
        } else if (nf.contains("format_code") && nf["format_code"].is_string()) {
            const std::string formatCode = nf["format_code"].get<std::string>();
            if (formatCode.empty()) {
                return false;
            }

            pugi::xml_node numFmtsNode = FindOrAppendChildByLocalName(styleSheet, "numFmts");
            if (!numFmtsNode) {
                return false;
            }

            if (auto existing = FindExistingNumFmtId(numFmtsNode, formatCode)) {
                numFmtId = *existing;
            } else {
                const int newId = AllocateCustomNumFmtId(numFmtsNode);
                pugi::xml_node numFmt = numFmtsNode.append_child("numFmt");
                numFmt.append_attribute("numFmtId").set_value(newId);
                numFmt.append_attribute("formatCode").set_value(formatCode.c_str());
                UpdateCountAttr(numFmtsNode, "numFmt");
                numFmtId = newId;
            }
        } else {
            return false;
        }
    }

    // Append a new xf as a copy of base xf with overridden ids.
    const int existingXfCount = static_cast<int>(xfs.size());
    pugi::xml_node newXf = cellXfsNode.append_copy(baseXf);
    if (hasFont) {
        newXf.remove_attribute("fontId");
        newXf.append_attribute("fontId").set_value(fontId);
        newXf.remove_attribute("applyFont");
        newXf.append_attribute("applyFont").set_value(1);
    }

    if (hasFill) {
        newXf.remove_attribute("fillId");
        newXf.append_attribute("fillId").set_value(fillId);
        newXf.remove_attribute("applyFill");
        newXf.append_attribute("applyFill").set_value(1);
    }

    if (hasNumberFormat) {
        newXf.remove_attribute("numFmtId");
        newXf.append_attribute("numFmtId").set_value(numFmtId);
        newXf.remove_attribute("applyNumberFormat");
        newXf.append_attribute("applyNumberFormat").set_value(1);
    }

    UpdateCountAttr(cellXfsNode, "xf");

    const int newStyleId = existingXfCount; // appended at the end
    cellNode.remove_attribute("s");
    cellNode.append_attribute("s").set_value(newStyleId);
    return true;
}

bool ApplySetCellStyle(pugi::xml_document& doc, const nlohmann::json& op) {
    const std::string cellRef = NormalizeCellReference(op.value("cell", ""));
    if (cellRef.empty() || !op.contains("style_id") || !op["style_id"].is_number_integer()) {
        return false;
    }

    const int styleId = op["style_id"].get<int>();
    if (styleId < 0) {
        return false;
    }

    pugi::xml_node cellNode;
    if (!EnsureSheetDataAndCell(doc, cellRef, cellNode)) {
        return false;
    }

    cellNode.remove_attribute("s");
    cellNode.append_attribute("s").set_value(styleId);
    return true;
}

bool ApplySetMerge(pugi::xml_document& doc, const nlohmann::json& op) {
    int row1 = 0;
    int col1 = 0;
    int row2 = 0;
    int col2 = 0;
    std::string normalizedRange;
    if (!ParseMergeRange(op.value("range", ""), row1, col1, row2, col2, normalizedRange)) {
        return false;
    }

    const std::string mode = op.value("mode", "add");

    pugi::xml_node worksheetNode = doc.document_element();
    if (!worksheetNode || GetLocalName(worksheetNode.name()) != "worksheet") {
        return false;
    }

    pugi::xml_node mergeCellsNode = FindChildByLocalName(worksheetNode, "mergeCells");

    if (mode == "remove") {
        if (!mergeCellsNode) {
            return true;
        }

        std::vector<pugi::xml_node> toRemove;
        for (pugi::xml_node mergeCellNode : mergeCellsNode.children()) {
            if (GetLocalName(mergeCellNode.name()) != "mergeCell") {
                continue;
            }
            const std::string ref = NormalizeCellReference(mergeCellNode.attribute("ref").as_string(""));
            if (ref == normalizedRange) {
                toRemove.push_back(mergeCellNode);
            }
        }
        for (pugi::xml_node node : toRemove) {
            mergeCellsNode.remove_child(node);
        }

        int count = 0;
        for (pugi::xml_node mergeCellNode : mergeCellsNode.children()) {
            if (GetLocalName(mergeCellNode.name()) == "mergeCell") {
                ++count;
            }
        }

        if (count == 0) {
            worksheetNode.remove_child(mergeCellsNode);
            return true;
        }

        mergeCellsNode.remove_attribute("count");
        mergeCellsNode.append_attribute("count").set_value(count);
        return true;
    }

    if (mode != "add") {
        return false;
    }

    if (!mergeCellsNode) {
        pugi::xml_node sheetDataNode = FindChildByLocalName(worksheetNode, "sheetData");
        if (sheetDataNode) {
            mergeCellsNode = worksheetNode.insert_child_after("mergeCells", sheetDataNode);
        } else {
            mergeCellsNode = worksheetNode.append_child("mergeCells");
        }
    }

    bool exists = false;
    int count = 0;
    for (pugi::xml_node mergeCellNode : mergeCellsNode.children()) {
        if (GetLocalName(mergeCellNode.name()) != "mergeCell") {
            continue;
        }
        ++count;
        const std::string ref = NormalizeCellReference(mergeCellNode.attribute("ref").as_string(""));
        if (ref == normalizedRange) {
            exists = true;
        }
    }

    if (!exists) {
        pugi::xml_node mergeCellNode = mergeCellsNode.append_child("mergeCell");
        mergeCellNode.append_attribute("ref").set_value(normalizedRange.c_str());
        ++count;
    }

    mergeCellsNode.remove_attribute("count");
    mergeCellsNode.append_attribute("count").set_value(count);
    return true;
}

bool ApplyExcelOperation(
    const nlohmann::json& op,
    const std::vector<SheetInfo>& sheets,
    ZipArchive& sourceArchive,
    std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>>& sheetDocs,
    std::unique_ptr<pugi::xml_document>& stylesDoc
) {
    if (!op.is_object()) {
        return false;
    }

    const std::string type = op.value("type", "");
    if (type.empty()) {
        return false;
    }

    std::string sheetPath;
    if (!ResolveSheetPath(op, sheets, sheetPath)) {
        Logger::Error("ExcelWriter: 无法解析 operation 对应 sheet");
        return false;
    }

    pugi::xml_document* doc = GetOrLoadSheetDoc(sourceArchive, sheetPath, sheetDocs);
    if (doc == nullptr) {
        Logger::Error("ExcelWriter: 无法加载 sheet XML: " + sheetPath);
        return false;
    }

    if (type == "set_cell_value") {
        return ApplySetCellValue(*doc, op);
    }
    if (type == "clear_cell") {
        return ApplyClearCell(*doc, op);
    }
    if (type == "set_cell_formula") {
        return ApplySetCellFormula(*doc, op);
    }
    if (type == "set_cell_style") {
        return ApplySetCellStyle(*doc, op);
    }
    if (type == "set_row" || type == "set_row_props") {
        return ApplySetRowProps(*doc, op);
    }
    if (type == "set_col" || type == "set_col_props") {
        return ApplySetColProps(*doc, op);
    }
    if (type == "set_cell_format") {
        const std::string stylesPath = "xl/styles.xml";
        if (!stylesDoc) {
            const std::string stylesXml = sourceArchive.ReadFile(stylesPath);
            if (stylesXml.empty()) {
                Logger::Error("ExcelWriter: 无法读取 styles.xml");
                return false;
            }
            stylesDoc = std::make_unique<pugi::xml_document>();
            if (!stylesDoc->load_string(stylesXml.c_str())) {
                Logger::Error("ExcelWriter: styles.xml 解析失败");
                return false;
            }
        }
        return ApplySetCellFormat(*doc, *stylesDoc, op);
    }
    if (type == "set_merge") {
        return ApplySetMerge(*doc, op);
    }

    Logger::Error("ExcelWriter: 不支持的 operation type: " + type);
    return false;
}

std::string MakeOwnerPartPathFromRelsPath(const std::string& relsPath) {
    const std::string marker = "/_rels/";
    const size_t markerPos = relsPath.find(marker);
    if (markerPos == std::string::npos) {
        return "";
    }

    const std::string prefix = relsPath.substr(0, markerPos);
    const std::string relsFileName = relsPath.substr(markerPos + marker.size());
    if (relsFileName.size() <= 5 || relsFileName.substr(relsFileName.size() - 5) != ".rels") {
        return "";
    }

    const std::string ownerFileName = relsFileName.substr(0, relsFileName.size() - 5);
    if (prefix.empty()) {
        return ownerFileName;
    }
    return prefix + "/" + ownerFileName;
}

bool ValidateRelationshipsPart(
    ZipArchive& archive,
    const std::unordered_set<std::string>& fileSet,
    const std::string& relsPath,
    const std::string& ownerPartPath,
    std::string& error
) {
    const std::string relsXml = archive.ReadFile(relsPath);
    if (relsXml.empty()) {
        error = "无法读取关系文件: " + relsPath;
        return false;
    }

    pugi::xml_document relsDoc;
    if (!relsDoc.load_string(relsXml.c_str())) {
        error = "关系文件 XML 解析失败: " + relsPath;
        return false;
    }

    pugi::xml_node relsRoot = relsDoc.document_element();
    for (pugi::xml_node relNode : relsRoot.children()) {
        if (GetLocalName(relNode.name()) != "Relationship") {
            continue;
        }

        const std::string targetMode = relNode.attribute("TargetMode").as_string("");
        if (targetMode == "External") {
            continue;
        }

        const std::string target = relNode.attribute("Target").as_string("");
        if (target.empty()) {
            continue;
        }

        const std::string resolved = ResolveTargetPath(ownerPartPath, target);
        if (resolved.empty()) {
            error = "关系目标解析失败: " + relsPath + " -> " + target;
            return false;
        }
        if (fileSet.find(resolved) == fileSet.end()) {
            error = "关系目标缺失: " + relsPath + " -> " + resolved;
            return false;
        }
    }

    return true;
}

bool ValidateContentTypesPart(
    ZipArchive& archive,
    const std::unordered_set<std::string>& fileSet,
    std::string& error
) {
    const std::string contentTypesPath = "[Content_Types].xml";
    if (fileSet.find(contentTypesPath) == fileSet.end()) {
        error = "缺少 [Content_Types].xml";
        return false;
    }

    const std::string xml = archive.ReadFile(contentTypesPath);
    if (xml.empty()) {
        error = "无法读取 [Content_Types].xml";
        return false;
    }

    pugi::xml_document doc;
    if (!doc.load_string(xml.c_str())) {
        error = "[Content_Types].xml 解析失败";
        return false;
    }

    pugi::xml_node root = doc.document_element();
    for (pugi::xml_node child : root.children()) {
        if (GetLocalName(child.name()) != "Override") {
            continue;
        }

        std::string partName = child.attribute("PartName").as_string("");
        if (partName.empty() || partName.front() != '/') {
            continue;
        }

        partName = NormalizeZipPath(partName.substr(1));
        if (partName.empty()) {
            continue;
        }

        if (fileSet.find(partName) == fileSet.end()) {
            error = "ContentTypes Override 指向缺失部件: " + partName;
            return false;
        }
    }

    return true;
}

bool ValidateExcelPackageConsistency(ZipArchive& archive, const std::vector<std::string>& files, std::string& error) {
    std::unordered_set<std::string> fileSet;
    fileSet.reserve(files.size());
    for (const auto& file : files) {
        fileSet.insert(file);
    }

    if (fileSet.find("xl/workbook.xml") == fileSet.end()) {
        error = "缺少 xl/workbook.xml";
        return false;
    }

    if (!ValidateContentTypesPart(archive, fileSet, error)) {
        return false;
    }

    for (const auto& file : files) {
        if (file.find("/_rels/") == std::string::npos) {
            continue;
        }
        if (file.size() < 5 || file.substr(file.size() - 5) != ".rels") {
            continue;
        }

        const std::string ownerPart = MakeOwnerPartPathFromRelsPath(file);
        if (ownerPart.empty()) {
            continue;
        }

        if (!ValidateRelationshipsPart(archive, fileSet, file, ownerPart, error)) {
            return false;
        }
    }

    return true;
}

std::string SerializeXml(const pugi::xml_document& doc) {
    std::ostringstream oss;
    doc.save(oss, "  ", pugi::format_indent | pugi::format_default, pugi::encoding_utf8);
    return oss.str();
}

bool WriteArchiveWithOverrides(
    ZipArchive& sourceArchive,
    const std::vector<std::string>& sourceFiles,
    const std::unordered_map<std::string, std::string>& textOverrides,
    const std::string& sourceFile,
    const std::string& outputPath
) {
    std::filesystem::path finalOutput = PathCompat::FromUtf8OrAcp(outputPath);
    std::filesystem::path actualOutput = finalOutput;

    const std::filesystem::path absSource =
        std::filesystem::absolute(PathCompat::ForRead(sourceFile)).lexically_normal();
    const std::filesystem::path absOutput = std::filesystem::absolute(finalOutput).lexically_normal();
    const bool overwriteSource = (absSource == absOutput);
    if (overwriteSource) {
        actualOutput += ".tmp";
    }

    ZipArchiveWriter writer;
    if (!writer.Create(PathCompat::ToUtf8String(actualOutput))) {
        return false;
    }

    for (const auto& file : sourceFiles) {
        if (file.empty()) {
            continue;
        }

        auto it = textOverrides.find(file);
        if (it != textOverrides.end()) {
            if (!writer.WriteFile(file, it->second)) {
                writer.Close();
                return false;
            }
            continue;
        }

        const std::vector<uint8_t> data = sourceArchive.ReadBinaryFile(file);
        if (!writer.WriteBinaryFile(file, data)) {
            writer.Close();
            return false;
        }
    }

    if (!writer.Close()) {
        return false;
    }

    if (overwriteSource) {
        std::error_code ec;
        std::filesystem::remove(finalOutput, ec);
        ec.clear();
        std::filesystem::rename(actualOutput, finalOutput, ec);
        if (ec) {
            return false;
        }
    }

    return true;
}

bool WriteArchiveFromInlineParts(
    const nlohmann::json& package,
    const std::string& outputPath,
    const std::string& jsonBaseDir
) {
    if (!package.is_object() || outputPath.empty()) {
        return false;
    }

    if (!package.contains("parts") || !package["parts"].is_array()) {
        return false;
    }
    const auto& parts = package["parts"];

    std::string mode = "inline";
    std::string sidecarDirRaw;
    if (package.contains("storage") && package["storage"].is_object()) {
        const auto& st = package["storage"];
        if (st.contains("mode") && st["mode"].is_string()) {
            mode = st["mode"].get<std::string>();
        }
        if (st.contains("sidecarDir") && st["sidecarDir"].is_string()) {
            sidecarDirRaw = st["sidecarDir"].get<std::string>();
        }
    }
    if (mode != "inline" && mode != "sidecar") {
        return false;
    }

    std::filesystem::path sidecarBaseDir;
    if (mode == "sidecar") {
        if (sidecarDirRaw.empty()) {
            return false;
        }
        sidecarBaseDir = PathCompat::FromUtf8OrAcp(sidecarDirRaw);
        if (sidecarBaseDir.is_relative() && !jsonBaseDir.empty()) {
            sidecarBaseDir = PathCompat::FromUtf8OrAcp(jsonBaseDir) / sidecarBaseDir;
        }
        sidecarBaseDir = sidecarBaseDir.lexically_normal();
    }

    const std::filesystem::path outFsPath = PathCompat::FromUtf8OrAcp(outputPath);
    const auto outputDir = outFsPath.parent_path();
    if (!outputDir.empty() && !std::filesystem::exists(outputDir)) {
        std::error_code ec;
        (void)std::filesystem::create_directories(outputDir, ec);
    }

    ZipArchiveWriter writer;
    if (!writer.Create(PathCompat::ToUtf8String(outFsPath))) {
        return false;
    }

    for (const auto& p : parts) {
        if (!p.is_object()) {
            writer.Close();
            return false;
        }
        if (!p.contains("path") || !p["path"].is_string()) {
            writer.Close();
            return false;
        }
        const std::string pathRaw = p["path"].get<std::string>();
        const std::string path = NormalizeZipPath(pathRaw);
        if (path.empty()) {
            writer.Close();
            return false;
        }

        if (!p.contains("storage") || !p["storage"].is_object()) {
            writer.Close();
            return false;
        }
        const auto& st = p["storage"];

        std::vector<uint8_t> bytes;
        if (st.contains("inlineBase64") && st["inlineBase64"].is_string()) {
            const std::string b64 = st["inlineBase64"].get<std::string>();
            bytes = Base64::Decode(b64);
        } else if (mode == "sidecar" && st.contains("sidecarPath") && st["sidecarPath"].is_string()) {
            const std::string relRaw = st["sidecarPath"].get<std::string>();
            const std::string rel = NormalizeZipPath(relRaw);
            if (rel.empty()) {
                writer.Close();
                return false;
            }
            const std::filesystem::path relFsPath = PathCompat::FromUtf8OrAcp(rel);
            // Prevent absolute paths or drive-qualified paths from escaping sidecarBaseDir.
            if (relFsPath.is_absolute() || relFsPath.has_root_name() || relFsPath.has_root_directory()) {
                writer.Close();
                return false;
            }

            const std::filesystem::path fullPath = (sidecarBaseDir / relFsPath).lexically_normal();
            if (!FileIO::ReadAllBytes(PathCompat::ToUtf8String(fullPath), bytes)) {
                writer.Close();
                return false;
            }
        } else {
            writer.Close();
            return false;
        }

        if (!writer.WriteBinaryFile(path, bytes)) {
            writer.Close();
            return false;
        }
    }

    return writer.Close();
}

} // namespace

bool ExcelWriter::WriteFromJson(const std::string& jsonData, const std::string& outputPath) const {
    return WriteFromJson(jsonData, outputPath, "");
}

bool ExcelWriter::WriteFromJson(
    const std::string& jsonData,
    const std::string& outputPath,
    const std::string& jsonBaseDir
) const {
    if (jsonData.empty() || outputPath.empty()) {
        return false;
    }

    nlohmann::json root;
    try {
        root = nlohmann::json::parse(jsonData);
    } catch (...) {
        Logger::Error("ExcelWriter: JSON 解析失败");
        return false;
    }

    const nlohmann::json operations =
        (root.contains("operations") && root["operations"].is_array()) ? root["operations"]
        : (root.contains("edit_ops") && root["edit_ops"].is_array()) ? root["edit_ops"]
        : nlohmann::json::array();
    const bool hasOperations = operations.is_array() && !operations.empty();

    const bool hasPackageParts =
        root.contains("package") && root["package"].is_object() &&
        root["package"].contains("parts") && root["package"]["parts"].is_array();

    std::optional<std::filesystem::path> tempSourceToDelete;
    std::string sourceFile;

    if (hasPackageParts) {
        const auto& package = root["package"];
        if (!hasOperations) {
            return WriteArchiveFromInlineParts(package, outputPath, jsonBaseDir);
        }

        // Use a unique temp path to avoid collisions across parallel runs.
        static std::atomic<unsigned long long> gTempCounter{0};
        const auto nowTicks = static_cast<long long>(
            std::chrono::high_resolution_clock::now().time_since_epoch().count()
        );
        const auto seq = gTempCounter.fetch_add(1, std::memory_order_relaxed);
        const std::filesystem::path tmpDir =
            std::filesystem::temp_directory_path() / "OfficeHelperCpp";
        std::error_code ec;
        (void)std::filesystem::create_directories(tmpDir, ec);
        const std::filesystem::path tmpPath =
            tmpDir / ("exceljsonv0_" + std::to_string(nowTicks) + "_" + std::to_string(seq) + ".xlsx");

        if (!WriteArchiveFromInlineParts(package, PathCompat::ToUtf8String(tmpPath), jsonBaseDir)) {
            Logger::Error("ExcelWriter: 无法从 package.parts 写入临时 Excel");
            return false;
        }
        tempSourceToDelete = tmpPath;
        sourceFile = PathCompat::ToUtf8String(tmpPath);
    } else {
        sourceFile = root.value("source_file", "");
        if (sourceFile.empty()) {
            Logger::Error("ExcelWriter: 缺少 source_file 或 package.parts");
            return false;
        }
        if (!PathCompat::Exists(sourceFile)) {
            Logger::Error("ExcelWriter: source_file 不存在: " + PathCompat::NormalizeToUtf8(sourceFile));
            return false;
        }
    }

    const std::filesystem::path sourceFsPath = PathCompat::ForRead(sourceFile);
    const std::string sourceFileUtf8 = PathCompat::ToUtf8String(sourceFsPath);

    const std::filesystem::path outFsPath = PathCompat::FromUtf8OrAcp(outputPath);
    const auto outputDir = outFsPath.parent_path();
    if (!outputDir.empty() && !std::filesystem::exists(outputDir)) {
        std::filesystem::create_directories(outputDir);
    }

    if (!hasOperations) {
        try {
            std::filesystem::copy_file(
                sourceFsPath,
                outFsPath,
                std::filesystem::copy_options::overwrite_existing
            );
            return true;
        } catch (const std::exception& ex) {
            Logger::Error(std::string("ExcelWriter: 写入失败: ") + ex.what());
            return false;
        }
    }

    try {
        ZipArchive sourceArchive;
        if (!sourceArchive.Open(sourceFileUtf8)) {
            Logger::Error("ExcelWriter: 无法打开源 Excel ZIP");
            if (tempSourceToDelete) {
                std::error_code ec;
                std::filesystem::remove(*tempSourceToDelete, ec);
            }
            return false;
        }

        const std::vector<std::string> files = sourceArchive.ListFiles();
        if (files.empty()) {
            Logger::Error("ExcelWriter: 源 Excel ZIP 文件列表为空");
            if (tempSourceToDelete) {
                std::error_code ec;
                std::filesystem::remove(*tempSourceToDelete, ec);
            }
            return false;
        }

        std::string validationError;
        if (!ValidateExcelPackageConsistency(sourceArchive, files, validationError)) {
            Logger::Error("ExcelWriter: 包一致性校验失败: " + validationError);
            if (tempSourceToDelete) {
                std::error_code ec;
                std::filesystem::remove(*tempSourceToDelete, ec);
            }
            return false;
        }

        std::vector<SheetInfo> sheets;
        if (!BuildSheetInfos(sourceArchive, sheets)) {
            Logger::Error("ExcelWriter: 无法构建 workbook sheet 映射");
            if (tempSourceToDelete) {
                std::error_code ec;
                std::filesystem::remove(*tempSourceToDelete, ec);
            }
            return false;
        }

        std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>> sheetDocs;
        std::unique_ptr<pugi::xml_document> stylesDoc;
        for (const auto& op : operations) {
            if (!ApplyExcelOperation(op, sheets, sourceArchive, sheetDocs, stylesDoc)) {
                Logger::Error("ExcelWriter: operation 执行失败");
                if (tempSourceToDelete) {
                    std::error_code ec;
                    std::filesystem::remove(*tempSourceToDelete, ec);
                }
                return false;
            }
        }

        std::unordered_map<std::string, std::string> textOverrides;
        for (const auto& entry : sheetDocs) {
            textOverrides[entry.first] = SerializeXml(*entry.second);
        }
        if (stylesDoc) {
            textOverrides["xl/styles.xml"] = SerializeXml(*stylesDoc);
        }

        if (!WriteArchiveWithOverrides(sourceArchive, files, textOverrides, sourceFile, outputPath)) {
            Logger::Error("ExcelWriter: ZIP 回写失败");
            if (tempSourceToDelete) {
                std::error_code ec;
                std::filesystem::remove(*tempSourceToDelete, ec);
            }
            return false;
        }

        if (tempSourceToDelete) {
            std::error_code ec;
            std::filesystem::remove(*tempSourceToDelete, ec);
        }
        return true;
    } catch (const std::exception& ex) {
        Logger::Error(std::string("ExcelWriter: 写入失败: ") + ex.what());
        if (tempSourceToDelete) {
            std::error_code ec;
            std::filesystem::remove(*tempSourceToDelete, ec);
        }
        return false;
    }
}

bool ExcelWriter::WriteFromJsonToFile(const std::string& jsonData, const std::string& outputPath) {
    ExcelWriter writer;
    return writer.WriteFromJson(jsonData, outputPath);
}

bool ExcelWriter::WriteFromJsonFile(const std::string& jsonPath, const std::string& outputPath) {
    if (jsonPath.empty() || outputPath.empty()) {
        return false;
    }

    std::vector<uint8_t> bytes;
    if (!FileIO::ReadAllBytes(jsonPath, bytes)) {
        return false;
    }
    const std::string jsonData(reinterpret_cast<const char*>(bytes.data()), bytes.size());

    const std::filesystem::path jsonFsPath = PathCompat::ForRead(jsonPath);
    const std::filesystem::path jsonDir = jsonFsPath.parent_path();

    ExcelWriter writer;
    return writer.WriteFromJson(jsonData, outputPath, PathCompat::ToUtf8String(jsonDir));
}

} // namespace OfficeHelper

