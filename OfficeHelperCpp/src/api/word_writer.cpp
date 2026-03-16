#include "api/word_writer.hpp"

#include "utils/base64.hpp"
#include "utils/file_io.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <algorithm>
#include <cctype>
#include <filesystem>
#include <nlohmann/json.hpp>
#include <pugixml.hpp>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace OfficeHelper {

namespace {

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

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return qName;
    }
    return qName.substr(pos + 1);
}

std::string GetPrefixWithColon(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return "";
    }
    return qName.substr(0, pos + 1);
}

bool ApplySetParagraphText(pugi::xml_document& documentXml, const nlohmann::json& op) {
    int paragraphIndex = 0;
    if (op.contains("paragraph_index") && op["paragraph_index"].is_number_integer()) {
        paragraphIndex = op["paragraph_index"].get<int>();
    } else if (op.contains("index") && op["index"].is_number_integer()) {
        paragraphIndex = op["index"].get<int>();
    }

    if (paragraphIndex <= 0) {
        return false;
    }

    if (!op.contains("text") || (!op["text"].is_string() && !op["text"].is_null())) {
        return false;
    }

    std::vector<pugi::xml_node> paragraphs;
    const pugi::xpath_node_set paragraphNodes =
        documentXml.select_nodes("/*[local-name()='document']/*[local-name()='body']//*[local-name()='p']");
    for (const auto& xpathNode : paragraphNodes) {
        paragraphs.push_back(xpathNode.node());
    }

    if (paragraphIndex > static_cast<int>(paragraphs.size())) {
        return false;
    }

    pugi::xml_node paragraph = paragraphs[paragraphIndex - 1];
    if (!paragraph) {
        return false;
    }

    std::vector<pugi::xml_node> toRemove;
    for (pugi::xml_node child : paragraph.children()) {
        if (GetLocalName(child.name()) != "pPr") {
            toRemove.push_back(child);
        }
    }
    for (pugi::xml_node child : toRemove) {
        paragraph.remove_child(child);
    }

    const std::string prefix = GetPrefixWithColon(paragraph.name());
    const std::string runName = prefix + "r";
    const std::string textName = prefix + "t";

    pugi::xml_node runNode = paragraph.append_child(runName.c_str());
    pugi::xml_node textNode = runNode.append_child(textName.c_str());

    const std::string text = op["text"].is_null() ? "" : op["text"].get<std::string>();
    textNode.text().set(text.c_str());
    if (NeedsXmlSpacePreserve(text)) {
        textNode.append_attribute("xml:space").set_value("preserve");
    }

    return true;
}

// ----------------------------
// UTF-8 helpers (avoid splitting multibyte characters when distributing text)
// ----------------------------
size_t Utf8CodepointCount(const std::string& s) {
    size_t count = 0;
    for (size_t i = 0; i < s.size();) {
        const unsigned char c = static_cast<unsigned char>(s[i]);
        size_t adv = 1;
        if ((c & 0x80u) == 0x00u) {
            adv = 1;
        } else if ((c & 0xE0u) == 0xC0u) {
            adv = 2;
        } else if ((c & 0xF0u) == 0xE0u) {
            adv = 3;
        } else if ((c & 0xF8u) == 0xF0u) {
            adv = 4;
        }
        if (i + adv > s.size()) {
            adv = 1; // malformed; advance safely
        }
        i += adv;
        ++count;
    }
    return count;
}

size_t Utf8ByteIndexForCodepoint(const std::string& s, size_t cpIndex) {
    size_t cp = 0;
    for (size_t i = 0; i < s.size();) {
        if (cp >= cpIndex) {
            return i;
        }
        const unsigned char c = static_cast<unsigned char>(s[i]);
        size_t adv = 1;
        if ((c & 0x80u) == 0x00u) {
            adv = 1;
        } else if ((c & 0xE0u) == 0xC0u) {
            adv = 2;
        } else if ((c & 0xF0u) == 0xE0u) {
            adv = 3;
        } else if ((c & 0xF8u) == 0xF0u) {
            adv = 4;
        }
        if (i + adv > s.size()) {
            adv = 1;
        }
        i += adv;
        ++cp;
    }
    return s.size();
}

std::string Utf8SubstrByCodepoints(const std::string& s, size_t startCp, size_t countCp) {
    const size_t startByte = Utf8ByteIndexForCodepoint(s, startCp);
    const size_t endByte = Utf8ByteIndexForCodepoint(s, startCp + countCp);
    if (startByte >= s.size() || endByte <= startByte) {
        return "";
    }
    return s.substr(startByte, endByte - startByte);
}

void CollectTextNodes(const pugi::xml_node& root, std::vector<pugi::xml_node>& out) {
    const auto walk = [&](const auto& self, const pugi::xml_node& node) -> void {
        for (pugi::xml_node child : node.children()) {
            if (GetLocalName(child.name()) == "t") {
                out.push_back(child);
            }
            self(self, child);
        }
    };
    walk(walk, root);
}

std::string FlattenTextNodes(const std::vector<pugi::xml_node>& nodes) {
    std::ostringstream oss;
    for (const auto& n : nodes) {
        oss << n.text().as_string();
    }
    return oss.str();
}

void SetTextNodeValue(pugi::xml_node textNode, const std::string& value) {
    textNode.text().set(value.c_str());

    pugi::xml_attribute spaceAttr = textNode.attribute("xml:space");
    if (NeedsXmlSpacePreserve(value)) {
        if (!spaceAttr) {
            spaceAttr = textNode.append_attribute("xml:space");
        }
        spaceAttr.set_value("preserve");
    } else if (spaceAttr) {
        textNode.remove_attribute(spaceAttr);
    }
}

bool RewriteTextNodesPreserveStructure(const pugi::xml_node& container, const std::string& newText) {
    std::vector<pugi::xml_node> textNodes;
    CollectTextNodes(container, textNodes);
    if (textNodes.empty()) {
        return false;
    }

    std::vector<size_t> nodeCpLens;
    nodeCpLens.reserve(textNodes.size());
    for (const auto& t : textNodes) {
        nodeCpLens.push_back(Utf8CodepointCount(t.text().as_string()));
    }

    const size_t totalCp = Utf8CodepointCount(newText);
    size_t writtenCp = 0;
    for (size_t i = 0; i < textNodes.size(); ++i) {
        const size_t cap = (i + 1 == textNodes.size()) ? (totalCp - writtenCp)
                                                        : std::min(nodeCpLens[i], totalCp - writtenCp);
        const std::string slice = Utf8SubstrByCodepoints(newText, writtenCp, cap);
        SetTextNodeValue(textNodes[i], slice);
        writtenCp += cap;
    }

    // If there is remaining text beyond the last original node, append it to the last run as extra <w:t> nodes.
    if (writtenCp < totalCp) {
        pugi::xml_node lastT = textNodes.back();
        pugi::xml_node lastRun = lastT.parent();
        if (!lastRun) {
            return false;
        }
        const std::string prefix = GetPrefixWithColon(lastT.name());
        const std::string textName = prefix + "t";
        const std::string remaining = Utf8SubstrByCodepoints(newText, writtenCp, totalCp - writtenCp);
        pugi::xml_node extraT = lastRun.append_child(textName.c_str());
        SetTextNodeValue(extraT, remaining);
    }

    return true;
}

std::vector<pugi::xml_node> CollectParagraphs(pugi::xml_document& documentXml) {
    std::vector<pugi::xml_node> paragraphs;
    const pugi::xpath_node_set paragraphNodes =
        documentXml.select_nodes("/*[local-name()='document']/*[local-name()='body']//*[local-name()='p']");
    for (const auto& xpathNode : paragraphNodes) {
        paragraphs.push_back(xpathNode.node());
    }
    return paragraphs;
}

bool ApplyReplaceText(pugi::xml_document& documentXml, const nlohmann::json& op) {
    int paragraphIndex = 0;
    if (op.contains("paragraph_index") && op["paragraph_index"].is_number_integer()) {
        paragraphIndex = op["paragraph_index"].get<int>();
    } else if (op.contains("index") && op["index"].is_number_integer()) {
        paragraphIndex = op["index"].get<int>();
    }
    if (paragraphIndex <= 0) {
        return false;
    }

    if (!op.contains("find") || !op["find"].is_string()) {
        return false;
    }
    if (!op.contains("replace") || (!op["replace"].is_string() && !op["replace"].is_null())) {
        return false;
    }

    const std::string find = op["find"].get<std::string>();
    const std::string replace = op["replace"].is_null() ? "" : op["replace"].get<std::string>();
    if (find.empty()) {
        return false;
    }

    const bool replaceAll = op.value("replace_all", true);

    auto paragraphs = CollectParagraphs(documentXml);
    if (paragraphIndex > static_cast<int>(paragraphs.size())) {
        return false;
    }

    const pugi::xml_node paragraph = paragraphs[paragraphIndex - 1];
    std::vector<pugi::xml_node> textNodes;
    CollectTextNodes(paragraph, textNodes);
    if (textNodes.empty()) {
        return false;
    }

    std::string flat = FlattenTextNodes(textNodes);
    bool changed = false;
    if (replaceAll) {
        size_t pos = 0;
        while ((pos = flat.find(find, pos)) != std::string::npos) {
            flat.replace(pos, find.size(), replace);
            pos += replace.size();
            changed = true;
        }
    } else {
        const size_t pos = flat.find(find);
        if (pos != std::string::npos) {
            flat.replace(pos, find.size(), replace);
            changed = true;
        }
    }

    if (!changed) {
        return false;
    }

    return RewriteTextNodesPreserveStructure(paragraph, flat);
}

bool ApplySetTableCellText(pugi::xml_document& documentXml, const nlohmann::json& op) {
    if (!op.contains("table_index") || !op["table_index"].is_number_integer()) {
        return false;
    }
    if (!op.contains("row_index") || !op["row_index"].is_number_integer()) {
        return false;
    }
    if (!op.contains("col_index") || !op["col_index"].is_number_integer()) {
        return false;
    }
    if (!op.contains("text") || (!op["text"].is_string() && !op["text"].is_null())) {
        return false;
    }

    const int tableIndex = op["table_index"].get<int>();
    const int rowIndex = op["row_index"].get<int>();
    const int colIndex = op["col_index"].get<int>();
    if (tableIndex <= 0 || rowIndex <= 0 || colIndex <= 0) {
        return false;
    }

    const std::string newText = op["text"].is_null() ? "" : op["text"].get<std::string>();

    std::vector<pugi::xml_node> tables;
    const pugi::xpath_node_set tableNodes =
        documentXml.select_nodes("/*[local-name()='document']/*[local-name()='body']//*[local-name()='tbl']");
    for (const auto& xpathNode : tableNodes) {
        tables.push_back(xpathNode.node());
    }
    if (tableIndex > static_cast<int>(tables.size())) {
        return false;
    }

    const pugi::xml_node tbl = tables[tableIndex - 1];
    if (!tbl) {
        return false;
    }

    std::vector<pugi::xml_node> rows;
    for (pugi::xml_node child : tbl.children()) {
        if (GetLocalName(child.name()) == "tr") {
            rows.push_back(child);
        }
    }
    if (rowIndex > static_cast<int>(rows.size())) {
        return false;
    }

    const pugi::xml_node tr = rows[rowIndex - 1];
    std::vector<pugi::xml_node> cells;
    for (pugi::xml_node child : tr.children()) {
        if (GetLocalName(child.name()) == "tc") {
            cells.push_back(child);
        }
    }
    if (colIndex > static_cast<int>(cells.size())) {
        return false;
    }

    const pugi::xml_node tc = cells[colIndex - 1];
    if (!tc) {
        return false;
    }

    // MVP: update the first paragraph in the target cell; keep all existing structure/run properties.
    pugi::xml_node targetParagraph;
    for (pugi::xml_node child : tc.children()) {
        if (GetLocalName(child.name()) == "p") {
            targetParagraph = child;
            break;
        }
    }
    if (!targetParagraph) {
        return false;
    }

    return RewriteTextNodesPreserveStructure(targetParagraph, newText);
}

size_t Utf8CodepointsBeforeByteIndex(const std::string& s, size_t byteIndex) {
    if (byteIndex > s.size()) {
        byteIndex = s.size();
    }
    size_t cp = 0;
    for (size_t i = 0; i < byteIndex;) {
        const unsigned char c = static_cast<unsigned char>(s[i]);
        size_t adv = 1;
        if ((c & 0x80u) == 0x00u) {
            adv = 1;
        } else if ((c & 0xE0u) == 0xC0u) {
            adv = 2;
        } else if ((c & 0xF0u) == 0xE0u) {
            adv = 3;
        } else if ((c & 0xF8u) == 0xF0u) {
            adv = 4;
        }
        if (i + adv > byteIndex) {
            break;
        }
        i += adv;
        ++cp;
    }
    return cp;
}

bool EnsureDocNamespacesForDrawing(pugi::xml_document& documentXml) {
    pugi::xml_node root = documentXml.document_element();
    if (!root) {
        return false;
    }

    auto ensure = [&](const char* attrName, const char* value) {
        pugi::xml_attribute attr = root.attribute(attrName);
        if (!attr) {
            attr = root.append_attribute(attrName);
        }
        attr.set_value(value);
    };

    // Common namespaces required for DrawingML inline pictures.
    ensure("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
    ensure("xmlns:wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
    ensure("xmlns:a", "http://schemas.openxmlformats.org/drawingml/2006/main");
    ensure("xmlns:pic", "http://schemas.openxmlformats.org/drawingml/2006/picture");

    return true;
}

int GetMaxDocPrId(const pugi::xml_document& documentXml) {
    int maxId = 0;
    const pugi::xpath_node_set nodes = documentXml.select_nodes("//*[local-name()='docPr']");
    for (const auto& n : nodes) {
        const int id = n.node().attribute("id").as_int(0);
        if (id > maxId) {
            maxId = id;
        }
    }
    return maxId;
}

int GetMaxRelationshipNumericId(const pugi::xml_document& relsDoc) {
    int maxId = 0;
    pugi::xml_node root = relsDoc.document_element();
    for (pugi::xml_node rel : root.children()) {
        if (GetLocalName(rel.name()) != "Relationship") {
            continue;
        }
        const std::string id = rel.attribute("Id").as_string("");
        if (id.rfind("rId", 0) != 0) {
            continue;
        }
        const std::string numStr = id.substr(3);
        if (numStr.empty()) {
            continue;
        }
        bool ok = true;
        for (char c : numStr) {
            if (c < '0' || c > '9') {
                ok = false;
                break;
            }
        }
        if (!ok) {
            continue;
        }
        const int n = std::stoi(numStr);
        if (n > maxId) {
            maxId = n;
        }
    }
    return maxId;
}

int GetMaxMediaImageIndex(const std::vector<std::string>& files) {
    int maxIndex = 0;
    const std::string prefix = "word/media/image";
    for (const auto& f : files) {
        if (f.rfind(prefix, 0) != 0) {
            continue;
        }
        const size_t dot = f.find('.', prefix.size());
        if (dot == std::string::npos) {
            continue;
        }
        const std::string numStr = f.substr(prefix.size(), dot - prefix.size());
        if (numStr.empty()) {
            continue;
        }
        bool ok = true;
        for (char c : numStr) {
            if (c < '0' || c > '9') {
                ok = false;
                break;
            }
        }
        if (!ok) {
            continue;
        }
        const int n = std::stoi(numStr);
        if (n > maxIndex) {
            maxIndex = n;
        }
    }
    return maxIndex;
}

bool EnsureContentTypesDefault(
    pugi::xml_document& contentTypesDoc,
    const std::string& extensionNoDotLower,
    const std::string& contentType
) {
    if (extensionNoDotLower.empty() || contentType.empty()) {
        return false;
    }

    pugi::xml_node root = contentTypesDoc.document_element();
    if (!root) {
        return false;
    }

    for (pugi::xml_node child : root.children()) {
        if (GetLocalName(child.name()) != "Default") {
            continue;
        }
        std::string ext = child.attribute("Extension").as_string("");
        std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
        if (ext == extensionNoDotLower) {
            // Keep existing if present; update content-type if it differs.
            child.attribute("ContentType").set_value(contentType.c_str());
            return true;
        }
    }

    pugi::xml_node node = root.append_child("Default");
    node.append_attribute("Extension").set_value(extensionNoDotLower.c_str());
    node.append_attribute("ContentType").set_value(contentType.c_str());
    return true;
}

pugi::xml_node BuildInlinePictureRun(
    pugi::xml_node paragraph,
    pugi::xml_node insertAfterRunOrNull,
    const std::string& relationshipId,
    int docPrId,
    int64_t widthEmu,
    int64_t heightEmu
) {
    const std::string pPrefix = GetPrefixWithColon(paragraph.name());
    const std::string runName = pPrefix + "r";
    const std::string drawingName = pPrefix + "drawing";

    pugi::xml_node run;
    if (insertAfterRunOrNull) {
        run = paragraph.insert_child_after(runName.c_str(), insertAfterRunOrNull);
    } else {
        run = paragraph.append_child(runName.c_str());
    }

    pugi::xml_node drawing = run.append_child(drawingName.c_str());

    // wp:inline subtree (DrawingML)
    pugi::xml_node wpInline = drawing.append_child("wp:inline");
    wpInline.append_attribute("distT").set_value("0");
    wpInline.append_attribute("distB").set_value("0");
    wpInline.append_attribute("distL").set_value("0");
    wpInline.append_attribute("distR").set_value("0");

    pugi::xml_node wpExtent = wpInline.append_child("wp:extent");
    wpExtent.append_attribute("cx").set_value(std::to_string(widthEmu).c_str());
    wpExtent.append_attribute("cy").set_value(std::to_string(heightEmu).c_str());

    pugi::xml_node wpDocPr = wpInline.append_child("wp:docPr");
    wpDocPr.append_attribute("id").set_value(std::to_string(docPrId).c_str());
    wpDocPr.append_attribute("name").set_value(("Picture " + std::to_string(docPrId)).c_str());

    pugi::xml_node aGraphic = wpInline.append_child("a:graphic");
    pugi::xml_node aGraphicData = aGraphic.append_child("a:graphicData");
    aGraphicData.append_attribute("uri").set_value("http://schemas.openxmlformats.org/drawingml/2006/picture");

    pugi::xml_node picPic = aGraphicData.append_child("pic:pic");
    pugi::xml_node picNvPicPr = picPic.append_child("pic:nvPicPr");
    pugi::xml_node picCNvPr = picNvPicPr.append_child("pic:cNvPr");
    picCNvPr.append_attribute("id").set_value(std::to_string(docPrId).c_str());
    picCNvPr.append_attribute("name").set_value(("Picture " + std::to_string(docPrId)).c_str());
    picNvPicPr.append_child("pic:cNvPicPr");

    pugi::xml_node picBlipFill = picPic.append_child("pic:blipFill");
    pugi::xml_node aBlip = picBlipFill.append_child("a:blip");
    aBlip.append_attribute("r:embed").set_value(relationshipId.c_str());
    pugi::xml_node aStretch = picBlipFill.append_child("a:stretch");
    aStretch.append_child("a:fillRect");

    pugi::xml_node picSpPr = picPic.append_child("pic:spPr");
    pugi::xml_node aXfrm = picSpPr.append_child("a:xfrm");
    pugi::xml_node aOff = aXfrm.append_child("a:off");
    aOff.append_attribute("x").set_value("0");
    aOff.append_attribute("y").set_value("0");
    pugi::xml_node aExt = aXfrm.append_child("a:ext");
    aExt.append_attribute("cx").set_value(std::to_string(widthEmu).c_str());
    aExt.append_attribute("cy").set_value(std::to_string(heightEmu).c_str());
    pugi::xml_node aPrstGeom = picSpPr.append_child("a:prstGeom");
    aPrstGeom.append_attribute("prst").set_value("rect");
    aPrstGeom.append_child("a:avLst");

    return run;
}

bool ApplyInsertImage(
    pugi::xml_document& documentXml,
    pugi::xml_document& relsDoc,
    pugi::xml_document& contentTypesDoc,
    const std::vector<std::string>& currentFiles,
    const nlohmann::json& op,
    int& nextImageIndexInOut,
    int& nextRidInOut,
    int& nextDocPrIdInOut,
    std::unordered_map<std::string, std::vector<uint8_t>>& binaryOverrides,
    std::vector<std::string>& extraFiles
) {
    if (!op.contains("image_path") || !op["image_path"].is_string()) {
        return false;
    }
    if (!op.contains("width_emu") || !op["width_emu"].is_number_integer()) {
        return false;
    }
    if (!op.contains("height_emu") || !op["height_emu"].is_number_integer()) {
        return false;
    }

    const std::string imagePath = op["image_path"].get<std::string>();
    const int64_t widthEmu = op["width_emu"].get<int64_t>();
    const int64_t heightEmu = op["height_emu"].get<int64_t>();
    if (imagePath.empty() || widthEmu <= 0 || heightEmu <= 0) {
        return false;
    }

    const std::filesystem::path imgPathFs = PathCompat::FromUtf8OrAcp(imagePath);

    std::string ext = imgPathFs.extension().string();
    std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    if (ext.empty() || ext[0] != '.') {
        return false;
    }

    std::string contentType;
    std::string extNoDot = ext.substr(1);
    if (extNoDot == "png") {
        contentType = "image/png";
    } else if (extNoDot == "jpg" || extNoDot == "jpeg") {
        contentType = "image/jpeg";
    } else {
        return false;
    }

    std::vector<uint8_t> bytes;
    if (!FileIO::ReadAllBytes(imagePath, bytes) || bytes.empty()) {
        return false;
    }

    if (!EnsureDocNamespacesForDrawing(documentXml)) {
        return false;
    }

    // Allocate new media part and relationship id.
    ++nextImageIndexInOut;
    const std::string imagePartPath =
        "word/media/image" + std::to_string(nextImageIndexInOut) + ext;

    ++nextRidInOut;
    const std::string rid = "rId" + std::to_string(nextRidInOut);

    ++nextDocPrIdInOut;
    const int docPrId = nextDocPrIdInOut;

    // Update rels.
    pugi::xml_node relsRoot = relsDoc.document_element();
    if (!relsRoot) {
        return false;
    }
    pugi::xml_node rel = relsRoot.append_child("Relationship");
    rel.append_attribute("Id").set_value(rid.c_str());
    rel.append_attribute("Type").set_value("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
    rel.append_attribute("Target").set_value(("media/" + std::filesystem::path(imagePartPath).filename().string()).c_str());

    // Update content-types.
    if (!EnsureContentTypesDefault(contentTypesDoc, extNoDot, contentType)) {
        return false;
    }

    // Determine insertion target.
    pugi::xml_node targetParagraph;
    pugi::xml_node insertAfterRun;

    const bool hasPlaceholder = op.contains("placeholder_text") && op["placeholder_text"].is_string();
    if (hasPlaceholder) {
        const std::string placeholder = op["placeholder_text"].get<std::string>();
        if (placeholder.empty()) {
            return false;
        }
        const bool removePlaceholder = op.value("remove_placeholder", true);

        auto paragraphs = CollectParagraphs(documentXml);
        for (auto p : paragraphs) {
            std::vector<pugi::xml_node> tNodes;
            CollectTextNodes(p, tNodes);
            if (tNodes.empty()) {
                continue;
            }
            const std::string flat = FlattenTextNodes(tNodes);
            const size_t bytePos = flat.find(placeholder);
            if (bytePos == std::string::npos) {
                continue;
            }

            targetParagraph = p;

            // Compute which run to insert after (roughly: after the run containing the first matched char).
            const size_t startCp = Utf8CodepointsBeforeByteIndex(flat, bytePos);
            size_t accCp = 0;
            for (const auto& tn : tNodes) {
                const size_t lenCp = Utf8CodepointCount(tn.text().as_string());
                if (startCp < accCp + lenCp) {
                    insertAfterRun = tn.parent(); // expected <w:r>
                    break;
                }
                accCp += lenCp;
            }

            if (removePlaceholder) {
                std::string replaced = flat;
                replaced.erase(bytePos, placeholder.size());
                if (!RewriteTextNodesPreserveStructure(targetParagraph, replaced)) {
                    return false;
                }
            }

            break;
        }

        if (!targetParagraph) {
            return false;
        }
    } else {
        int paragraphIndex = 0;
        if (op.contains("paragraph_index") && op["paragraph_index"].is_number_integer()) {
            paragraphIndex = op["paragraph_index"].get<int>();
        } else if (op.contains("index") && op["index"].is_number_integer()) {
            paragraphIndex = op["index"].get<int>();
        }
        if (paragraphIndex <= 0) {
            return false;
        }

        auto paragraphs = CollectParagraphs(documentXml);
        if (paragraphIndex > static_cast<int>(paragraphs.size())) {
            return false;
        }
        targetParagraph = paragraphs[paragraphIndex - 1];
    }

    if (!targetParagraph) {
        return false;
    }

    BuildInlinePictureRun(targetParagraph, insertAfterRun, rid, docPrId, widthEmu, heightEmu);

    // Stage the new image part.
    binaryOverrides[imagePartPath] = bytes;
    extraFiles.push_back(imagePartPath);

    return true;
}

std::string SerializeXml(const pugi::xml_document& doc) {
    std::ostringstream oss;
    doc.save(oss, "  ", pugi::format_indent | pugi::format_default, pugi::encoding_utf8);
    return oss.str();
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

bool ValidateWordPackageConsistency(ZipArchive& archive, const std::vector<std::string>& files, std::string& error) {
    std::unordered_set<std::string> fileSet;
    fileSet.reserve(files.size());
    for (const auto& file : files) {
        fileSet.insert(file);
    }

    if (fileSet.find("word/document.xml") == fileSet.end()) {
        error = "缺少 word/document.xml";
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

bool WriteArchiveWithOverrides(
    ZipArchive& sourceArchive,
    const std::vector<std::string>& sourceFiles,
    const std::unordered_map<std::string, std::string>& textOverrides,
    const std::unordered_map<std::string, std::vector<uint8_t>>& binaryOverrides,
    const std::vector<std::string>& extraFiles,
    const std::string& sourceFile,
    const std::string& outputPath
);

bool WriteArchiveWithOverrides(
    ZipArchive& sourceArchive,
    const std::vector<std::string>& sourceFiles,
    const std::unordered_map<std::string, std::string>& textOverrides,
    const std::string& sourceFile,
    const std::string& outputPath
) {
    const std::unordered_map<std::string, std::vector<uint8_t>> emptyBinaryOverrides;
    const std::vector<std::string> emptyExtraFiles;
    return WriteArchiveWithOverrides(
        sourceArchive, sourceFiles, textOverrides, emptyBinaryOverrides, emptyExtraFiles, sourceFile, outputPath
    );
}

bool WriteArchiveWithOverrides(
    ZipArchive& sourceArchive,
    const std::vector<std::string>& sourceFiles,
    const std::unordered_map<std::string, std::string>& textOverrides,
    const std::unordered_map<std::string, std::vector<uint8_t>>& binaryOverrides,
    const std::vector<std::string>& extraFiles,
    const std::string& sourceFile,
    const std::string& outputPath
) {
    const std::filesystem::path finalOutput = PathCompat::FromUtf8OrAcp(outputPath);
    std::filesystem::path actualOutput = finalOutput;

    const std::filesystem::path sourcePath = PathCompat::ForRead(sourceFile);

    const std::filesystem::path absSource = std::filesystem::absolute(sourcePath).lexically_normal();
    const std::filesystem::path absOutput = std::filesystem::absolute(finalOutput).lexically_normal();
    const bool overwriteSource = (absSource == absOutput);
    if (overwriteSource) {
        actualOutput += ".tmp";
    }

    ZipArchiveWriter writer;
    if (!writer.Create(PathCompat::ToUtf8String(actualOutput))) {
        return false;
    }

    std::vector<std::string> filesToWrite = sourceFiles;
    if (!extraFiles.empty()) {
        std::unordered_set<std::string> seen(filesToWrite.begin(), filesToWrite.end());
        for (const auto& f : extraFiles) {
            if (f.empty()) {
                continue;
            }
            if (seen.insert(f).second) {
                filesToWrite.push_back(f);
            }
        }
    }

    for (const auto& file : filesToWrite) {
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

        auto bit = binaryOverrides.find(file);
        if (bit != binaryOverrides.end()) {
            if (!writer.WriteBinaryFile(file, bit->second)) {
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

} // namespace

bool WordWriter::WriteFromJson(const std::string& jsonData, const std::string& outputPath) const {
    if (jsonData.empty() || outputPath.empty()) {
        return false;
    }

    nlohmann::json root;
    try {
        root = nlohmann::json::parse(jsonData);
    } catch (...) {
        Logger::Error("WordWriter: JSON 解析失败");
        return false;
    }

    {
        const std::filesystem::path outFsPath = PathCompat::FromUtf8OrAcp(outputPath);
        const std::filesystem::path outputDir = outFsPath.parent_path();
        if (!outputDir.empty() && !std::filesystem::exists(outputDir)) {
            std::error_code ec;
            (void)std::filesystem::create_directories(outputDir, ec);
        }
    }

    const nlohmann::json operations =
        (root.contains("operations") && root["operations"].is_array()) ? root["operations"]
        : (root.contains("edit_ops") && root["edit_ops"].is_array()) ? root["edit_ops"]
        : nlohmann::json::array();

    const bool hasOperations = operations.is_array() && !operations.empty();

    // Preferred: exact round-trip from embedded package bytes (no dependency on source_file).
    if (root.contains("package") && root["package"].is_object()) {
        const auto& pkg = root["package"];
        if (pkg.contains("docx_bytes_base64") && pkg["docx_bytes_base64"].is_string()) {
            const std::string b64 = pkg["docx_bytes_base64"].get<std::string>();
            const std::vector<uint8_t> bytes = Base64::Decode(b64);
            if (bytes.empty()) {
                Logger::Error("WordWriter: package.docx_bytes_base64 解码失败或为空");
                return false;
            }

            if (!hasOperations) {
                // Byte-identical restore.
                return FileIO::WriteAllBytes(outputPath, bytes);
            }

            const std::filesystem::path tmpPath =
                std::filesystem::temp_directory_path() / "OfficeHelperCpp_docx_roundtrip_tmp.docx";
            if (!FileIO::WriteAllBytes(tmpPath.string(), bytes)) {
                Logger::Error("WordWriter: 写入临时 DOCX 失败");
                return false;
            }

            bool ok = false;
            try {
                ZipArchive sourceArchive;
                if (!sourceArchive.Open(tmpPath.string())) {
                    Logger::Error("WordWriter: 无法打开临时 Word ZIP");
                    ok = false;
                } else {
                    const std::vector<std::string> files = sourceArchive.ListFiles();
                    if (files.empty()) {
                        Logger::Error("WordWriter: 临时 Word ZIP 文件列表为空");
                        ok = false;
                    } else {
                        std::string validationError;
                        if (!ValidateWordPackageConsistency(sourceArchive, files, validationError)) {
                            Logger::Error("WordWriter: 包一致性校验失败: " + validationError);
                            ok = false;
                        } else {
                            const std::string documentPath = "word/document.xml";
                            const std::string documentXml = sourceArchive.ReadFile(documentPath);
                            if (documentXml.empty()) {
                                Logger::Error("WordWriter: 无法读取 word/document.xml");
                                ok = false;
                            } else {
                                pugi::xml_document doc;
                                if (!doc.load_string(documentXml.c_str())) {
                                    Logger::Error("WordWriter: 解析 word/document.xml 失败");
                                    ok = false;
                                } else {
                                    ok = true;
                                    std::unordered_map<std::string, std::string> textOverrides;
                                    std::unordered_map<std::string, std::vector<uint8_t>> binaryOverrides;
                                    std::vector<std::string> extraFiles;

                                    pugi::xml_document relsDoc;
                                    bool relsLoaded = false;
                                    pugi::xml_document contentTypesDoc;
                                    bool contentTypesLoaded = false;

                                    int nextImageIndex = GetMaxMediaImageIndex(files);
                                    int nextRid = 0;
                                    int nextDocPrId = GetMaxDocPrId(doc);

                                    for (const auto& op : operations) {
                                        if (!op.is_object()) {
                                            Logger::Error("WordWriter: operation 格式错误");
                                            ok = false;
                                            break;
                                        }
                                        const std::string type = op.value("type", "");
                                        if (type == "set_paragraph_text") {
                                            if (!ApplySetParagraphText(doc, op)) {
                                                Logger::Error("WordWriter: set_paragraph_text 执行失败");
                                                ok = false;
                                                break;
                                            }
                                            continue;
                                        }
                                        if (type == "replace_text") {
                                            if (!ApplyReplaceText(doc, op)) {
                                                Logger::Error("WordWriter: replace_text 执行失败");
                                                ok = false;
                                                break;
                                            }
                                            continue;
                                        }
                                        if (type == "set_table_cell_text") {
                                            if (!ApplySetTableCellText(doc, op)) {
                                                Logger::Error("WordWriter: set_table_cell_text 执行失败");
                                                ok = false;
                                                break;
                                            }
                                            continue;
                                        }
                                        if (type == "insert_image") {
                                            const std::string relsPath = "word/_rels/document.xml.rels";
                                            const std::string contentTypesPath = "[Content_Types].xml";

                                            if (!relsLoaded) {
                                                const std::string relsXml = sourceArchive.ReadFile(relsPath);
                                                if (relsXml.empty() || !relsDoc.load_string(relsXml.c_str())) {
                                                    Logger::Error("WordWriter: 解析 document.xml.rels 失败");
                                                    ok = false;
                                                    break;
                                                }
                                                relsLoaded = true;
                                                nextRid = GetMaxRelationshipNumericId(relsDoc);
                                            }

                                            if (!contentTypesLoaded) {
                                                const std::string ctXml = sourceArchive.ReadFile(contentTypesPath);
                                                if (ctXml.empty() || !contentTypesDoc.load_string(ctXml.c_str())) {
                                                    Logger::Error("WordWriter: 解析 [Content_Types].xml 失败");
                                                    ok = false;
                                                    break;
                                                }
                                                contentTypesLoaded = true;
                                            }

                                            if (!ApplyInsertImage(
                                                    doc,
                                                    relsDoc,
                                                    contentTypesDoc,
                                                    files,
                                                    op,
                                                    nextImageIndex,
                                                    nextRid,
                                                    nextDocPrId,
                                                    binaryOverrides,
                                                    extraFiles
                                                )) {
                                                Logger::Error("WordWriter: insert_image 执行失败");
                                                ok = false;
                                                break;
                                            }
                                            continue;
                                        }

                                        Logger::Error("WordWriter: 不支持的 operation type: " + type);
                                        ok = false;
                                        break;
                                    }

                                    if (ok) {
                                        textOverrides[documentPath] = SerializeXml(doc);
                                        if (relsLoaded) {
                                            textOverrides["word/_rels/document.xml.rels"] = SerializeXml(relsDoc);
                                        }
                                        if (contentTypesLoaded) {
                                            textOverrides["[Content_Types].xml"] = SerializeXml(contentTypesDoc);
                                        }
                                        ok = WriteArchiveWithOverrides(
                                            sourceArchive,
                                            files,
                                            textOverrides,
                                            binaryOverrides,
                                            extraFiles,
                                            tmpPath.string(),
                                            outputPath
                                        );
                                    }
                                }
                            }
                        }
                    }
                }
            } catch (const std::exception& ex) {
                Logger::Error(std::string("WordWriter: 写入失败: ") + ex.what());
                ok = false;
            }

            std::error_code ec;
            std::filesystem::remove(tmpPath, ec);
            return ok;
        }
    }

    // Backward compatible mode: read source_file from disk and optionally apply operations.
    const std::string sourceFile = root.value("source_file", "");
    if (sourceFile.empty()) {
        Logger::Error("WordWriter: 缺少 source_file 或 package.docx_bytes_base64");
        return false;
    }

    if (!hasOperations) {
        std::vector<uint8_t> bytes;
        if (!FileIO::ReadAllBytes(sourceFile, bytes)) {
            Logger::Error("WordWriter: 无法读取 source_file: " + sourceFile);
            return false;
        }
        if (!FileIO::WriteAllBytes(outputPath, bytes)) {
            Logger::Error("WordWriter: 写入失败: " + outputPath);
            return false;
        }
        return true;
    }

    try {
        ZipArchive sourceArchive;
        if (!sourceArchive.Open(sourceFile)) {
            Logger::Error("WordWriter: 无法打开源 Word ZIP");
            return false;
        }

        const std::vector<std::string> files = sourceArchive.ListFiles();
        if (files.empty()) {
            Logger::Error("WordWriter: 源 Word ZIP 文件列表为空");
            return false;
        }

        std::string validationError;
        if (!ValidateWordPackageConsistency(sourceArchive, files, validationError)) {
            Logger::Error("WordWriter: 包一致性校验失败: " + validationError);
            return false;
        }

        const std::string documentPath = "word/document.xml";
        const std::string documentXml = sourceArchive.ReadFile(documentPath);
        if (documentXml.empty()) {
            Logger::Error("WordWriter: 无法读取 word/document.xml");
            return false;
        }

        pugi::xml_document doc;
        if (!doc.load_string(documentXml.c_str())) {
            Logger::Error("WordWriter: 解析 word/document.xml 失败");
            return false;
        }

        std::unordered_map<std::string, std::string> textOverrides;
        std::unordered_map<std::string, std::vector<uint8_t>> binaryOverrides;
        std::vector<std::string> extraFiles;

        pugi::xml_document relsDoc;
        bool relsLoaded = false;
        pugi::xml_document contentTypesDoc;
        bool contentTypesLoaded = false;

        int nextImageIndex = GetMaxMediaImageIndex(files);
        int nextRid = 0;
        int nextDocPrId = GetMaxDocPrId(doc);

        for (const auto& op : operations) {
            if (!op.is_object()) {
                Logger::Error("WordWriter: operation 格式错误");
                return false;
            }

            const std::string type = op.value("type", "");
            if (type == "set_paragraph_text") {
                if (!ApplySetParagraphText(doc, op)) {
                    Logger::Error("WordWriter: set_paragraph_text 执行失败");
                    return false;
                }
                continue;
            }
            if (type == "replace_text") {
                if (!ApplyReplaceText(doc, op)) {
                    Logger::Error("WordWriter: replace_text 执行失败");
                    return false;
                }
                continue;
            }
            if (type == "set_table_cell_text") {
                if (!ApplySetTableCellText(doc, op)) {
                    Logger::Error("WordWriter: set_table_cell_text 执行失败");
                    return false;
                }
                continue;
            }
            if (type == "insert_image") {
                const std::string relsPath = "word/_rels/document.xml.rels";
                const std::string contentTypesPath = "[Content_Types].xml";

                if (!relsLoaded) {
                    const std::string relsXml = sourceArchive.ReadFile(relsPath);
                    if (relsXml.empty() || !relsDoc.load_string(relsXml.c_str())) {
                        Logger::Error("WordWriter: 解析 document.xml.rels 失败");
                        return false;
                    }
                    relsLoaded = true;
                    nextRid = GetMaxRelationshipNumericId(relsDoc);
                }

                if (!contentTypesLoaded) {
                    const std::string ctXml = sourceArchive.ReadFile(contentTypesPath);
                    if (ctXml.empty() || !contentTypesDoc.load_string(ctXml.c_str())) {
                        Logger::Error("WordWriter: 解析 [Content_Types].xml 失败");
                        return false;
                    }
                    contentTypesLoaded = true;
                }

                if (!ApplyInsertImage(
                        doc,
                        relsDoc,
                        contentTypesDoc,
                        files,
                        op,
                        nextImageIndex,
                        nextRid,
                        nextDocPrId,
                        binaryOverrides,
                        extraFiles
                    )) {
                    Logger::Error("WordWriter: insert_image 执行失败");
                    return false;
                }
                continue;
            }

            Logger::Error("WordWriter: 不支持的 operation type: " + type);
            return false;
        }

        textOverrides[documentPath] = SerializeXml(doc);
        if (relsLoaded) {
            textOverrides["word/_rels/document.xml.rels"] = SerializeXml(relsDoc);
        }
        if (contentTypesLoaded) {
            textOverrides["[Content_Types].xml"] = SerializeXml(contentTypesDoc);
        }

        if (!WriteArchiveWithOverrides(sourceArchive, files, textOverrides, binaryOverrides, extraFiles, sourceFile, outputPath)) {
            Logger::Error("WordWriter: ZIP 回写失败");
            return false;
        }

        return true;
    } catch (const std::exception& ex) {
        Logger::Error(std::string("WordWriter: 写入失败: ") + ex.what());
        return false;
    }
}

bool WordWriter::WriteFromJsonToFile(const std::string& jsonData, const std::string& outputPath) {
    WordWriter writer;
    return writer.WriteFromJson(jsonData, outputPath);
}

} // namespace OfficeHelper


