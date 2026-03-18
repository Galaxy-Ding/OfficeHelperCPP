#include "api/word_template_filler.hpp"

#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <algorithm>
#include <cctype>
#include <filesystem>
#include <nlohmann/json.hpp>
#include <pugixml.hpp>
#include <random>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace OfficeHelper {

namespace {

struct PartWorkItem {
    std::string part_path;
    std::string rels_path;
    pugi::xml_document xml;
    pugi::xml_document rels;
    bool xml_modified = false;
    bool rels_modified = false;
    WordTemplatePartReport report;
};

struct ParagraphMatch {
    pugi::xml_node paragraph;
    std::vector<pugi::xml_node> text_nodes;
    size_t start = 0;
    size_t end = 0;
    int paragraph_index = 0;
};

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    return (pos == std::string::npos) ? qName : qName.substr(pos + 1);
}

std::string GetPrefixWithColon(const std::string& qName) {
    const size_t pos = qName.find(':');
    return (pos == std::string::npos) ? "" : qName.substr(0, pos + 1);
}

std::string ToLowerAscii(std::string value) {
    for (char& ch : value) {
        ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
    }
    return value;
}

bool NeedsXmlSpacePreserve(const std::string& text) {
    if (text.empty()) {
        return false;
    }
    const unsigned char first = static_cast<unsigned char>(text.front());
    const unsigned char last = static_cast<unsigned char>(text.back());
    return std::isspace(first) != 0 || std::isspace(last) != 0;
}

void SetTextPreservingSpaceAttr(pugi::xml_node tNode, const std::string& newText) {
    if (!tNode) {
        return;
    }
    tNode.text().set(newText.c_str());
    pugi::xml_attribute spaceAttr = tNode.attribute("xml:space");
    if (NeedsXmlSpacePreserve(newText)) {
        if (!spaceAttr) {
            tNode.append_attribute("xml:space").set_value("preserve");
        } else {
            spaceAttr.set_value("preserve");
        }
    } else if (spaceAttr) {
        tNode.remove_attribute(spaceAttr);
    }
}

std::string SerializeXmlRaw(const pugi::xml_document& doc) {
    std::ostringstream oss;
    doc.save(oss, "", pugi::format_raw, pugi::encoding_utf8);
    return oss.str();
}

bool EnsureParentDirExists(const std::string& filePath) {
    const std::filesystem::path path = PathCompat::FromUtf8OrAcp(filePath);
    const std::filesystem::path dir = path.parent_path();
    if (dir.empty()) {
        return true;
    }
    std::error_code ec;
    if (std::filesystem::exists(dir, ec)) {
        return true;
    }
    return std::filesystem::create_directories(dir, ec) && !ec;
}

std::string BuildRelsPathForWordPart(const std::string& partPath) {
    const size_t slash = partPath.find_last_of('/');
    if (slash == std::string::npos) {
        return {};
    }
    const std::string dir = partPath.substr(0, slash);
    const std::string file = partPath.substr(slash + 1);
    return dir + "/_rels/" + file + ".rels";
}

bool IsHeaderPart(const std::string& partPath) {
    return partPath.rfind("word/header", 0) == 0 && partPath.size() > 8 && partPath.substr(partPath.size() - 4) == ".xml";
}

bool IsFooterPart(const std::string& partPath) {
    return partPath.rfind("word/footer", 0) == 0 && partPath.size() > 8 && partPath.substr(partPath.size() - 4) == ".xml";
}

bool ScopeMatches(const std::string& partPath, const std::string& rawScope) {
    const std::string scope = ToLowerAscii(rawScope);
    if (scope.empty() || scope == "all") {
        return true;
    }
    if (scope == "document") {
        return partPath == "word/document.xml";
    }
    if (scope == "header" || scope == "headers") {
        return IsHeaderPart(partPath);
    }
    if (scope == "footer" || scope == "footers") {
        return IsFooterPart(partPath);
    }
    return partPath == rawScope;
}

std::vector<pugi::xml_node> CollectParagraphs(pugi::xml_document& documentXml) {
    std::vector<pugi::xml_node> paragraphs;
    const pugi::xpath_node_set nodes = documentXml.select_nodes("//*[local-name()='p']");
    for (const auto& node : nodes) {
        paragraphs.push_back(node.node());
    }
    return paragraphs;
}

bool ReplaceRangeAcrossTextNodes(
    const std::vector<pugi::xml_node>& textNodes,
    size_t start,
    size_t end,
    const std::string& replacement
) {
    if (start >= end) {
        return false;
    }

    size_t offset = 0;
    bool inserted = false;
    bool touched = false;
    for (pugi::xml_node tNode : textNodes) {
        const std::string oldText = tNode.text().as_string();
        const size_t nodeStart = offset;
        const size_t nodeEnd = offset + oldText.size();
        offset = nodeEnd;
        if (end <= nodeStart || start >= nodeEnd) {
            continue;
        }
        const size_t localStart = (start > nodeStart) ? (start - nodeStart) : 0;
        const size_t localEnd = (end < nodeEnd) ? (end - nodeStart) : oldText.size();
        const std::string prefix = oldText.substr(0, localStart);
        const std::string suffix = oldText.substr(localEnd);
        if (!inserted) {
            SetTextPreservingSpaceAttr(tNode, prefix + replacement + suffix);
            inserted = true;
        } else {
            SetTextPreservingSpaceAttr(tNode, prefix + suffix);
        }
        touched = true;
    }
    return touched;
}

int ReplaceAllInParagraph(pugi::xml_node paragraph, const std::string& needle, const std::string& replacement) {
    if (!paragraph || needle.empty()) {
        return 0;
    }

    int count = 0;
    while (true) {
        std::vector<pugi::xml_node> textNodes;
        const pugi::xpath_node_set nodeSet = paragraph.select_nodes(".//*[local-name()='t']");
        std::string flat;
        for (const auto& node : nodeSet) {
            textNodes.push_back(node.node());
            flat += node.node().text().as_string();
        }
        const size_t pos = flat.find(needle);
        if (pos == std::string::npos) {
            break;
        }
        if (!ReplaceRangeAcrossTextNodes(textNodes, pos, pos + needle.size(), replacement)) {
            break;
        }
        ++count;
    }
    return count;
}

pugi::xml_node FindAncestorByLocalName(pugi::xml_node node, const char* localName) {
    while (node) {
        if (GetLocalName(node.name()) == localName) {
            return node;
        }
        node = node.parent();
    }
    return {};
}

bool FindParagraphMatch(pugi::xml_document& documentXml, const std::string& needle, ParagraphMatch& outMatch) {
    if (needle.empty()) {
        return false;
    }

    const auto paragraphs = CollectParagraphs(documentXml);
    for (size_t i = 0; i < paragraphs.size(); ++i) {
        const pugi::xml_node paragraph = paragraphs[i];
        const pugi::xpath_node_set nodeSet = paragraph.select_nodes(".//*[local-name()='t']");
        if (nodeSet.empty()) {
            continue;
        }

        ParagraphMatch match;
        match.paragraph = paragraph;
        match.paragraph_index = static_cast<int>(i) + 1;
        for (const auto& node : nodeSet) {
            match.text_nodes.push_back(node.node());
        }

        std::string flat;
        for (const auto& textNode : match.text_nodes) {
            flat += textNode.text().as_string();
        }

        const size_t pos = flat.find(needle);
        if (pos == std::string::npos) {
            continue;
        }

        match.start = pos;
        match.end = pos + needle.size();
        outMatch = std::move(match);
        return true;
    }

    return false;
}

bool ResolveOverlappedRuns(
    const std::vector<pugi::xml_node>& textNodes,
    size_t start,
    size_t end,
    pugi::xml_node& firstRun,
    pugi::xml_node& lastRun
) {
    firstRun = {};
    lastRun = {};

    size_t offset = 0;
    for (pugi::xml_node textNode : textNodes) {
        const std::string text = textNode.text().as_string();
        const size_t nodeStart = offset;
        const size_t nodeEnd = offset + text.size();
        offset = nodeEnd;
        if (end <= nodeStart || start >= nodeEnd) {
            continue;
        }
        pugi::xml_node runNode = FindAncestorByLocalName(textNode, "r");
        if (!runNode) {
            continue;
        }
        if (!firstRun) {
            firstRun = runNode;
        }
        lastRun = runNode;
    }

    return firstRun && lastRun;
}

int ExtractMaxRidNumber(const pugi::xml_document& relsDoc) {
    int maxRid = 0;
    const pugi::xml_node root = relsDoc.document_element();
    for (pugi::xml_node rel : root.children()) {
        if (GetLocalName(rel.name()) != "Relationship") {
            continue;
        }
        const std::string id = rel.attribute("Id").as_string();
        if (id.rfind("rId", 0) != 0) {
            continue;
        }
        try {
            maxRid = std::max(maxRid, std::stoi(id.substr(3)));
        } catch (...) {
        }
    }
    return maxRid;
}

int ExtractMaxBookmarkId(const pugi::xml_document& xml) {
    int maxId = 0;
    const pugi::xpath_node_set nodes = xml.select_nodes("//*[local-name()='bookmarkStart']");
    for (const auto& node : nodes) {
        maxId = std::max(maxId, node.node().attribute("w:id").as_int(node.node().attribute("id").as_int(0)));
    }
    return maxId;
}

int ExtractMaxDocPrId(const pugi::xml_document& xml) {
    int maxId = 0;
    const pugi::xpath_node_set nodes = xml.select_nodes("//*[local-name()='docPr']");
    for (const auto& node : nodes) {
        maxId = std::max(maxId, node.node().attribute("id").as_int(0));
    }
    return maxId;
}

int ExtractMaxMediaImageNumber(const std::vector<std::string>& filePaths) {
    int maxNum = 0;
    for (const auto& path : filePaths) {
        const std::string lower = ToLowerAscii(path);
        if (lower.rfind("word/media/image", 0) != 0) {
            continue;
        }
        const size_t prefixLen = std::string("word/media/image").size();
        const size_t dot = lower.find('.', prefixLen);
        if (dot == std::string::npos) {
            continue;
        }
        try {
            maxNum = std::max(maxNum, std::stoi(lower.substr(prefixLen, dot - prefixLen)));
        } catch (...) {
        }
    }
    return maxNum;
}

void InitializeRelationshipsDocument(pugi::xml_document& relsDoc) {
    relsDoc.reset();
    pugi::xml_node decl = relsDoc.append_child(pugi::node_declaration);
    decl.append_attribute("version").set_value("1.0");
    decl.append_attribute("encoding").set_value("UTF-8");
    decl.append_attribute("standalone").set_value("yes");
    pugi::xml_node root = relsDoc.append_child("Relationships");
    root.append_attribute("xmlns").set_value("http://schemas.openxmlformats.org/package/2006/relationships");
}

std::string ContentTypeForImageExtension(const std::string& extLowerNoDot) {
    if (extLowerNoDot == "png") return "image/png";
    if (extLowerNoDot == "jpg" || extLowerNoDot == "jpeg") return "image/jpeg";
    if (extLowerNoDot == "gif") return "image/gif";
    if (extLowerNoDot == "bmp") return "image/bmp";
    return {};
}

void EnsureContentTypeDefault(pugi::xml_document& contentTypesDoc, const std::string& extensionNoDotLower, const std::string& contentType) {
    if (extensionNoDotLower.empty() || contentType.empty()) {
        return;
    }
    pugi::xml_node root = contentTypesDoc.document_element();
    if (!root) {
        return;
    }

    for (pugi::xml_node child : root.children()) {
        if (GetLocalName(child.name()) != "Default") {
            continue;
        }
        if (ToLowerAscii(child.attribute("Extension").as_string()) == extensionNoDotLower) {
            return;
        }
    }

    pugi::xml_node child = root.append_child("Default");
    child.append_attribute("Extension").set_value(extensionNoDotLower.c_str());
    child.append_attribute("ContentType").set_value(contentType.c_str());
}

bool AddBookmark(
    pugi::xml_document& xml,
    const WordTemplateBookmarkSpec& spec,
    int& nextBookmarkId,
    WordTemplateBookmarkReport& outReport
) {
    ParagraphMatch match;
    if (!FindParagraphMatch(xml, spec.anchor_text, match)) {
        return false;
    }

    pugi::xml_node firstRun;
    pugi::xml_node lastRun;
    if (!ResolveOverlappedRuns(match.text_nodes, match.start, match.end, firstRun, lastRun)) {
        return false;
    }

    const std::string prefix = GetPrefixWithColon(match.paragraph.name());
    const std::string startName = prefix + "bookmarkStart";
    const std::string endName = prefix + "bookmarkEnd";
    const std::string placement = ToLowerAscii(spec.placement.empty() ? "after" : spec.placement);
    const int bookmarkId = nextBookmarkId++;

    auto setBookmarkAttrs = [&](pugi::xml_node node, bool isStart) {
        if (!node) {
            return;
        }
        node.append_attribute((prefix + "id").c_str()).set_value(bookmarkId);
        if (isStart) {
            node.append_attribute((prefix + "name").c_str()).set_value(spec.name.c_str());
        }
    };

    if (placement == "around") {
        pugi::xml_node startParent = firstRun.parent();
        pugi::xml_node endParent = lastRun.parent();
        if (!startParent || !endParent) {
            return false;
        }
        pugi::xml_node startNode = startParent.insert_child_before(startName.c_str(), firstRun);
        pugi::xml_node endNode = endParent.insert_child_after(endName.c_str(), lastRun);
        setBookmarkAttrs(startNode, true);
        setBookmarkAttrs(endNode, false);
    } else if (placement == "before") {
        pugi::xml_node parent = firstRun.parent();
        if (!parent) {
            return false;
        }
        pugi::xml_node endNode = parent.insert_child_before(endName.c_str(), firstRun);
        pugi::xml_node startNode = parent.insert_child_before(startName.c_str(), endNode);
        setBookmarkAttrs(startNode, true);
        setBookmarkAttrs(endNode, false);
    } else {
        pugi::xml_node parent = lastRun.parent();
        if (!parent) {
            return false;
        }
        pugi::xml_node startNode = parent.insert_child_after(startName.c_str(), lastRun);
        pugi::xml_node endNode = parent.insert_child_after(endName.c_str(), startNode);
        setBookmarkAttrs(startNode, true);
        setBookmarkAttrs(endNode, false);
    }

    outReport.name = spec.name;
    outReport.anchor_text = spec.anchor_text;
    outReport.placement = placement;
    outReport.paragraph_index = match.paragraph_index;
    return true;
}

bool InsertInlineImageAtPlaceholder(
    pugi::xml_document& xml,
    const std::string& placeholder,
    const std::string& relationshipId,
    int cxEmu,
    int cyEmu
) {
    ParagraphMatch match;
    if (!FindParagraphMatch(xml, placeholder, match)) {
        return false;
    }

    pugi::xml_node firstRun;
    pugi::xml_node lastRun;
    if (!ResolveOverlappedRuns(match.text_nodes, match.start, match.end, firstRun, lastRun)) {
        return false;
    }
    if (!ReplaceRangeAcrossTextNodes(match.text_nodes, match.start, match.end, "")) {
        return false;
    }

    pugi::xml_node parent = firstRun.parent();
    if (!parent) {
        return false;
    }

    const char* firstRunName = firstRun.name();
    const std::string prefix = GetPrefixWithColon(
        (firstRunName == nullptr || firstRunName[0] == '\0') ? match.paragraph.name() : firstRunName
    );
    const std::string runName = prefix + "r";
    const int docPrId = ExtractMaxDocPrId(xml) + 1;

    pugi::xml_node newRun = parent.insert_child_before(runName.c_str(), firstRun);
    if (!newRun) {
        return false;
    }

    pugi::xml_node drawing = newRun.append_child((prefix + "drawing").c_str());
    pugi::xml_node inlineNode = drawing.append_child("wp:inline");
    inlineNode.append_attribute("distT").set_value("0");
    inlineNode.append_attribute("distB").set_value("0");
    inlineNode.append_attribute("distL").set_value("0");
    inlineNode.append_attribute("distR").set_value("0");
    inlineNode.append_attribute("xmlns:a").set_value("http://schemas.openxmlformats.org/drawingml/2006/main");
    inlineNode.append_attribute("xmlns:pic").set_value("http://schemas.openxmlformats.org/drawingml/2006/picture");

    pugi::xml_node extent = inlineNode.append_child("wp:extent");
    extent.append_attribute("cx").set_value(cxEmu);
    extent.append_attribute("cy").set_value(cyEmu);

    pugi::xml_node effectExtent = inlineNode.append_child("wp:effectExtent");
    effectExtent.append_attribute("l").set_value("0");
    effectExtent.append_attribute("t").set_value("0");
    effectExtent.append_attribute("r").set_value("0");
    effectExtent.append_attribute("b").set_value("0");

    pugi::xml_node docPr = inlineNode.append_child("wp:docPr");
    docPr.append_attribute("id").set_value(docPrId);
    docPr.append_attribute("name").set_value("Picture");
    docPr.append_attribute("descr").set_value("Inserted image");

    pugi::xml_node cNv = inlineNode.append_child("wp:cNvGraphicFramePr");
    pugi::xml_node locks = cNv.append_child("a:graphicFrameLocks");
    locks.append_attribute("noChangeAspect").set_value("1");

    pugi::xml_node graphic = inlineNode.append_child("a:graphic");
    pugi::xml_node graphicData = graphic.append_child("a:graphicData");
    graphicData.append_attribute("uri").set_value("http://schemas.openxmlformats.org/drawingml/2006/picture");

    pugi::xml_node pic = graphicData.append_child("pic:pic");
    pugi::xml_node nvPicPr = pic.append_child("pic:nvPicPr");
    pugi::xml_node cNvPr = nvPicPr.append_child("pic:cNvPr");
    cNvPr.append_attribute("id").set_value(docPrId);
    cNvPr.append_attribute("name").set_value("InsertedImage");
    nvPicPr.append_child("pic:cNvPicPr");

    pugi::xml_node blipFill = pic.append_child("pic:blipFill");
    pugi::xml_node blip = blipFill.append_child("a:blip");
    blip.append_attribute("r:embed").set_value(relationshipId.c_str());
    pugi::xml_node stretch = blipFill.append_child("a:stretch");
    stretch.append_child("a:fillRect");

    pugi::xml_node spPr = pic.append_child("pic:spPr");
    pugi::xml_node xfrm = spPr.append_child("a:xfrm");
    pugi::xml_node off = xfrm.append_child("a:off");
    off.append_attribute("x").set_value("0");
    off.append_attribute("y").set_value("0");
    pugi::xml_node ext2 = xfrm.append_child("a:ext");
    ext2.append_attribute("cx").set_value(cxEmu);
    ext2.append_attribute("cy").set_value(cyEmu);
    pugi::xml_node geom = spPr.append_child("a:prstGeom");
    geom.append_attribute("prst").set_value("rect");
    geom.append_child("a:avLst");

    return true;
}

std::string MakeRandomMixedSymbols(std::mt19937& rng, size_t minLen, size_t maxLen) {
    static const std::vector<std::string> pool = {
        "0", "1", "2", "3", "4", "5", "6", "7", "8", "9",
        "A", "B", "C", "D", "E", "F", "G", "H", "I", "J",
        "_", "-", "+", "@", "#", "$", "%", "&", "*"
    };

    if (minLen > maxLen) {
        std::swap(minLen, maxLen);
    }

    std::uniform_int_distribution<size_t> lenDist(minLen, maxLen);
    std::uniform_int_distribution<size_t> pickDist(0, pool.size() - 1);

    std::string out;
    const size_t len = lenDist(rng);
    out.reserve(len * 2);
    for (size_t i = 0; i < len; ++i) {
        out += pool[pickDist(rng)];
    }
    return out;
}

nlohmann::json ReportToJsonValue(const WordTemplateFillReport& report) {
    nlohmann::json root = {
        {"ok", report.ok},
        {"error", report.error.empty() ? nullptr : nlohmann::json(report.error)},
        {"input_docx", report.input_docx},
        {"output_docx", report.output_docx},
        {"processed_part_count", report.processed_part_count},
        {"text_replacement_count", report.textReplacementCount},
        {"image_insert_count", report.imageInsertedCount},
        {"bookmark_insert_count", report.bookmarkInsertedCount},
        {"processed_headers", report.processedHeaders},
        {"processed_footers", report.processedFooters},
        {"modified_parts", report.modified_parts},
        {"unresolved_placeholders", report.unresolved_placeholders},
        {"legacy", {
            {"imageInserted", report.imageInserted},
            {"imageRelationshipId", report.imageRelationshipId},
            {"imageTargetZipPath", report.imageTargetZipPath},
            {"placeholderTextGone", report.placeholderTextGone},
            {"relationshipPresent", report.relationshipPresent},
            {"mediaPartPresent", report.mediaPartPresent}
        }}
    };

    root["part_reports"] = nlohmann::json::array();
    for (const auto& part : report.part_reports) {
        root["part_reports"].push_back({
            {"part_path", part.part_path},
            {"text_replacement_count", part.text_replacement_count},
            {"image_insert_count", part.image_insert_count},
            {"bookmark_insert_count", part.bookmark_insert_count}
        });
    }

    root["bookmark_reports"] = nlohmann::json::array();
    for (const auto& bookmark : report.bookmark_reports) {
        root["bookmark_reports"].push_back({
            {"name", bookmark.name},
            {"part_path", bookmark.part_path},
            {"anchor_text", bookmark.anchor_text},
            {"placement", bookmark.placement},
            {"paragraph_index", bookmark.paragraph_index}
        });
    }

    return root;
}

} // namespace

bool WordTemplateFiller::ParseRequestJson(
    const std::string& requestJson,
    WordTemplateFillRequest& outRequest,
    std::string* outError
) {
    outRequest = WordTemplateFillRequest();
    if (outError) {
        outError->clear();
    }

    nlohmann::json root = nlohmann::json::parse(requestJson, nullptr, false);
    if (root.is_discarded() || !root.is_object()) {
        if (outError) {
            *outError = "request JSON parse failed";
        }
        return false;
    }

    if (root.contains("options") && root["options"].is_object()) {
        outRequest.options.include_headers = root["options"].value("include_headers", true);
        outRequest.options.include_footers = root["options"].value("include_footers", true);
    }

    if (root.contains("replacements")) {
        if (root["replacements"].is_object()) {
            for (auto it = root["replacements"].begin(); it != root["replacements"].end(); ++it) {
                if (!it.value().is_string() && !it.value().is_null()) {
                    continue;
                }
                outRequest.replacements.push_back({
                    it.key(),
                    it.value().is_null() ? std::string{} : it.value().get<std::string>(),
                    "all"
                });
            }
        } else if (root["replacements"].is_array()) {
            for (const auto& item : root["replacements"]) {
                if (!item.is_object() || !item.contains("key") || !item["key"].is_string()) {
                    continue;
                }
                outRequest.replacements.push_back({
                    item["key"].get<std::string>(),
                    item.value("value", std::string{}),
                    item.value("scope", std::string{"all"})
                });
            }
        }
    }

    if (root.contains("images") && root["images"].is_array()) {
        for (const auto& item : root["images"]) {
            if (!item.is_object() || !item.contains("placeholder") || !item["placeholder"].is_string() ||
                !item.contains("image_path") || !item["image_path"].is_string()) {
                continue;
            }
            outRequest.images.push_back({
                item["placeholder"].get<std::string>(),
                item["image_path"].get<std::string>(),
                item.value("scope", std::string{"all"}),
                item.value("width_emu", 1905000),
                item.value("height_emu", 1143000)
            });
        }
    }

    if (root.contains("bookmarks") && root["bookmarks"].is_array()) {
        for (const auto& item : root["bookmarks"]) {
            if (!item.is_object() || !item.contains("name") || !item["name"].is_string() ||
                !item.contains("anchor_text") || !item["anchor_text"].is_string()) {
                continue;
            }
            outRequest.bookmarks.push_back({
                item["name"].get<std::string>(),
                item["anchor_text"].get<std::string>(),
                item.value("scope", std::string{"all"}),
                item.value("placement", std::string{"after"})
            });
        }
    }

    if (outRequest.replacements.empty() && outRequest.images.empty() && outRequest.bookmarks.empty()) {
        if (outError) {
            *outError = "request JSON does not contain any replacements, images, or bookmarks";
        }
        return false;
    }

    return true;
}

WordTemplateFillReport WordTemplateFiller::FillTemplate(
    const std::string& inputDocx,
    const std::string& outputDocx,
    const WordTemplateFillRequest& request
) {
    WordTemplateFillReport report;
    report.input_docx = PathCompat::NormalizeToUtf8(inputDocx);
    report.output_docx = PathCompat::NormalizeToUtf8(outputDocx);

    if (inputDocx.empty() || outputDocx.empty()) {
        report.error = "input/output path is empty";
        return report;
    }
    if (!EnsureParentDirExists(outputDocx)) {
        report.error = "failed to create output directory";
        return report;
    }

    const std::string inputUtf8 = PathCompat::ToUtf8String(PathCompat::ForRead(inputDocx));
    const std::string outputUtf8 = PathCompat::ToUtf8String(PathCompat::FromUtf8OrAcp(outputDocx));
    ZipArchive src(inputUtf8);
    if (!src.IsValid()) {
        report.error = "cannot open input docx zip";
        return report;
    }

    const std::vector<std::string> files = src.ListFiles();
    if (files.empty()) {
        report.error = "input docx has no parts";
        return report;
    }

    const std::string contentTypesText = src.ReadFile("[Content_Types].xml");
    pugi::xml_document contentTypesDoc;
    if (contentTypesText.empty() || !contentTypesDoc.load_string(contentTypesText.c_str())) {
        report.error = "failed to load [Content_Types].xml";
        return report;
    }

    std::vector<std::string> partPaths = {"word/document.xml"};
    for (const auto& file : files) {
        if (request.options.include_headers && IsHeaderPart(file)) {
            partPaths.push_back(file);
        } else if (request.options.include_footers && IsFooterPart(file)) {
            partPaths.push_back(file);
        }
    }
    std::sort(partPaths.begin(), partPaths.end());
    partPaths.erase(std::unique(partPaths.begin(), partPaths.end()), partPaths.end());

    std::unordered_map<std::string, PartWorkItem> parts;
    int nextBookmarkId = 1;
    for (const auto& partPath : partPaths) {
        PartWorkItem item;
        item.part_path = partPath;
        item.rels_path = BuildRelsPathForWordPart(partPath);
        item.report.part_path = partPath;

        const std::string xmlText = src.ReadFile(partPath);
        if (xmlText.empty() || !item.xml.load_string(xmlText.c_str())) {
            report.error = "failed to parse " + partPath;
            return report;
        }

        const std::string relsText = item.rels_path.empty() ? "" : src.ReadFile(item.rels_path);
        if (!relsText.empty()) {
            if (!item.rels.load_string(relsText.c_str())) {
                report.error = "failed to parse " + item.rels_path;
                return report;
            }
        } else {
            InitializeRelationshipsDocument(item.rels);
        }

        nextBookmarkId = std::max(nextBookmarkId, ExtractMaxBookmarkId(item.xml) + 1);
        if (IsHeaderPart(partPath)) {
            report.processedHeaders = true;
        }
        if (IsFooterPart(partPath)) {
            report.processedFooters = true;
        }
        parts.emplace(partPath, std::move(item));
    }

    std::unordered_map<std::string, std::vector<uint8_t>> newBinaryParts;
    std::vector<std::string> knownFilePaths = files;
    int nextImageNum = ExtractMaxMediaImageNumber(knownFilePaths) + 1;

    for (auto& kv : parts) {
        PartWorkItem& part = kv.second;
        const auto paragraphs = CollectParagraphs(part.xml);
        for (pugi::xml_node paragraph : paragraphs) {
            for (const auto& replacement : request.replacements) {
                if (!ScopeMatches(part.part_path, replacement.scope)) {
                    continue;
                }
                const int replaced = ReplaceAllInParagraph(paragraph, replacement.key, replacement.value);
                if (replaced > 0) {
                    part.report.text_replacement_count += replaced;
                    part.xml_modified = true;
                }
            }
        }

        for (const auto& bookmark : request.bookmarks) {
            if (!ScopeMatches(part.part_path, bookmark.scope)) {
                continue;
            }
            WordTemplateBookmarkReport bookmarkReport;
            if (AddBookmark(part.xml, bookmark, nextBookmarkId, bookmarkReport)) {
                bookmarkReport.part_path = part.part_path;
                part.report.bookmark_insert_count += 1;
                part.xml_modified = true;
                report.bookmark_reports.push_back(std::move(bookmarkReport));
            }
        }
    }

    for (const auto& image : request.images) {
        std::vector<uint8_t> imageBytes;
        if (!FileIO::ReadAllBytes(image.image_path, imageBytes) || imageBytes.empty()) {
            report.error = "failed to read image file: " + PathCompat::NormalizeToUtf8(image.image_path);
            return report;
        }

        const std::filesystem::path imagePath = PathCompat::ForRead(image.image_path);
        const std::string ext = ToLowerAscii(imagePath.extension().string());
        const std::string extNoDot = ext.empty() ? "png" : ext.substr(1);
        const std::string contentType = ContentTypeForImageExtension(extNoDot);
        if (contentType.empty()) {
            report.error = "unsupported image extension for template fill: " + ext;
            return report;
        }

        bool inserted = false;
        for (auto& kv : parts) {
            PartWorkItem& part = kv.second;
            if (!ScopeMatches(part.part_path, image.scope)) {
                continue;
            }

            const std::string targetPart = "word/media/image" + std::to_string(nextImageNum) + "." + extNoDot;
            const std::string relationshipId = "rId" + std::to_string(ExtractMaxRidNumber(part.rels) + 1);
            pugi::xml_node relsRoot = part.rels.document_element();
            if (!relsRoot) {
                InitializeRelationshipsDocument(part.rels);
                relsRoot = part.rels.document_element();
            }

            pugi::xml_node relNode = relsRoot.append_child("Relationship");
            relNode.append_attribute("Id").set_value(relationshipId.c_str());
            relNode.append_attribute("Type").set_value("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
            relNode.append_attribute("Target").set_value(("media/image" + std::to_string(nextImageNum) + "." + extNoDot).c_str());

            if (!InsertInlineImageAtPlaceholder(part.xml, image.placeholder, relationshipId, image.width_emu, image.height_emu)) {
                relsRoot.remove_child(relNode);
                continue;
            }

            part.report.image_insert_count += 1;
            part.xml_modified = true;
            part.rels_modified = true;
            newBinaryParts[targetPart] = imageBytes;
            knownFilePaths.push_back(targetPart);
            EnsureContentTypeDefault(contentTypesDoc, extNoDot, contentType);

            report.imageInsertedCount += 1;
            if (!report.imageInserted) {
                report.imageInserted = true;
                report.imageRelationshipId = relationshipId;
                report.imageTargetZipPath = targetPart;
            }
            ++nextImageNum;
            inserted = true;
            break;
        }

        if (!inserted) {
            report.unresolved_placeholders.push_back("image:" + image.placeholder);
        }
    }

    for (auto& kv : parts) {
        PartWorkItem& part = kv.second;
        report.textReplacementCount += part.report.text_replacement_count;
        report.bookmarkInsertedCount += part.report.bookmark_insert_count;
        if (part.xml_modified) {
            report.modified_parts.push_back(part.part_path);
        }
        if (part.rels_modified) {
            report.modified_parts.push_back(part.rels_path);
        }
        report.part_reports.push_back(part.report);
    }

    for (const auto& replacement : request.replacements) {
        for (const auto& kv : parts) {
            const PartWorkItem& part = kv.second;
            if (!ScopeMatches(part.part_path, replacement.scope)) {
                continue;
            }
            if (SerializeXmlRaw(part.xml).find(replacement.key) != std::string::npos) {
                report.unresolved_placeholders.push_back(part.part_path + ":" + replacement.key);
            }
        }
    }
    for (const auto& image : request.images) {
        for (const auto& kv : parts) {
            const PartWorkItem& part = kv.second;
            if (!ScopeMatches(part.part_path, image.scope)) {
                continue;
            }
            if (SerializeXmlRaw(part.xml).find(image.placeholder) != std::string::npos) {
                report.unresolved_placeholders.push_back(part.part_path + ":" + image.placeholder);
            }
        }
    }

    std::sort(report.modified_parts.begin(), report.modified_parts.end());
    report.modified_parts.erase(std::unique(report.modified_parts.begin(), report.modified_parts.end()), report.modified_parts.end());
    std::sort(report.unresolved_placeholders.begin(), report.unresolved_placeholders.end());
    report.unresolved_placeholders.erase(std::unique(report.unresolved_placeholders.begin(), report.unresolved_placeholders.end()), report.unresolved_placeholders.end());

    ZipArchiveWriter writer;
    if (!writer.Create(outputUtf8)) {
        report.error = "failed to create output docx";
        return report;
    }

    std::unordered_set<std::string> skipParts;
    skipParts.insert("[Content_Types].xml");
    for (const auto& kv : parts) {
        skipParts.insert(kv.second.part_path);
        if (!kv.second.rels_path.empty()) {
            skipParts.insert(kv.second.rels_path);
        }
    }
    for (const auto& kv : newBinaryParts) {
        skipParts.insert(kv.first);
    }

    for (const auto& file : files) {
        if (skipParts.find(file) != skipParts.end()) {
            continue;
        }
        if (!writer.CopyFileFromArchive(src, file)) {
            report.error = "failed to copy part into output docx: " + file;
            (void)writer.Close();
            return report;
        }
    }

    if (!writer.WriteFile("[Content_Types].xml", SerializeXmlRaw(contentTypesDoc))) {
        report.error = "failed to write updated [Content_Types].xml";
        (void)writer.Close();
        return report;
    }

    for (const auto& kv : parts) {
        const PartWorkItem& part = kv.second;
        if (!writer.WriteFile(part.part_path, SerializeXmlRaw(part.xml))) {
            report.error = "failed to write modified xml part: " + part.part_path;
            (void)writer.Close();
            return report;
        }
        if (!part.rels_path.empty() && !writer.WriteFile(part.rels_path, SerializeXmlRaw(part.rels))) {
            report.error = "failed to write rels part: " + part.rels_path;
            (void)writer.Close();
            return report;
        }
    }

    for (const auto& kv : newBinaryParts) {
        if (!writer.WriteBinaryFile(kv.first, kv.second)) {
            report.error = "failed to write image part: " + kv.first;
            (void)writer.Close();
            return report;
        }
    }

    if (!writer.Close()) {
        report.error = "failed to finalize output docx zip";
        return report;
    }

    ZipArchive outZip(outputUtf8);
    if (!outZip.IsValid()) {
        report.error = "failed to re-open output docx";
        return report;
    }

    report.placeholderTextGone = report.unresolved_placeholders.empty();
    report.relationshipPresent = report.imageRelationshipId.empty();
    if (!report.imageRelationshipId.empty()) {
        for (const auto& kv : parts) {
            const PartWorkItem& part = kv.second;
            const std::string relsXml = outZip.ReadFile(part.rels_path);
            if (relsXml.find(report.imageRelationshipId) != std::string::npos) {
                report.relationshipPresent = true;
                break;
            }
        }
    }
    report.mediaPartPresent = report.imageTargetZipPath.empty() || outZip.FileExists(report.imageTargetZipPath);
    report.processed_part_count = static_cast<int>(parts.size());
    report.ok =
        report.error.empty() &&
        report.processed_part_count > 0 &&
        (request.images.empty() || report.imageInsertedCount > 0) &&
        report.unresolved_placeholders.empty() &&
        report.relationshipPresent &&
        report.mediaPartPresent;

    if (!report.ok && report.error.empty()) {
        report.error = "verification failed";
    }
    return report;
}

WordTemplateFillReport WordTemplateFiller::FillTemplateFromJson(
    const std::string& inputDocx,
    const std::string& outputDocx,
    const std::string& requestJson
) {
    WordTemplateFillRequest request;
    std::string parseError;
    if (!ParseRequestJson(requestJson, request, &parseError)) {
        WordTemplateFillReport report;
        report.input_docx = PathCompat::NormalizeToUtf8(inputDocx);
        report.output_docx = PathCompat::NormalizeToUtf8(outputDocx);
        report.error = parseError;
        return report;
    }
    return FillTemplate(inputDocx, outputDocx, request);
}

std::string WordTemplateFiller::ReportToJson(const WordTemplateFillReport& report) {
    return ReportToJsonValue(report).dump(2);
}

WordTemplateFillReport WordTemplateFiller::FillAndVerify(
    const std::string& inputDocx,
    const std::string& outputDocx
) {
    WordTemplateFillReport errorReport;
    errorReport.input_docx = PathCompat::NormalizeToUtf8(inputDocx);
    errorReport.output_docx = PathCompat::NormalizeToUtf8(outputDocx);

    ZipArchive src(PathCompat::ToUtf8String(PathCompat::ForRead(inputDocx)));
    if (!src.IsValid()) {
        errorReport.error = "cannot open input docx zip";
        return errorReport;
    }

    const std::vector<std::string> files = src.ListFiles();
    std::vector<std::string> pngParts;
    for (const auto& file : files) {
        const std::string lower = ToLowerAscii(file);
        if (lower.rfind("word/media/", 0) == 0 && lower.size() >= 4 && lower.substr(lower.size() - 4) == ".png") {
            pngParts.push_back(file);
        }
    }
    if (pngParts.empty()) {
        errorReport.error = "no png parts found in input docx";
        return errorReport;
    }

    std::mt19937 rng(std::random_device{}());
    const std::string tempImagePath =
        PathCompat::ToUtf8String(std::filesystem::temp_directory_path() / "OfficeHelperCpp_word_fill_legacy.png");
    const std::vector<uint8_t> imageBytes = src.ReadBinaryFile(pngParts.front());
    if (imageBytes.empty() || !FileIO::WriteAllBytes(tempImagePath, imageBytes)) {
        errorReport.error = "failed to materialize legacy image placeholder source";
        return errorReport;
    }

    WordTemplateFillRequest request;
    request.replacements.push_back({"Version", MakeRandomMixedSymbols(rng, 6, 10), "all"});
    request.replacements.push_back({"Name", MakeRandomMixedSymbols(rng, 6, 10), "all"});
    request.replacements.push_back({"Action", MakeRandomMixedSymbols(rng, 6, 10), "all"});
    request.images.push_back({"ImgDevFrontlooking", tempImagePath, "document", 1905000, 1143000});
    return FillTemplate(inputDocx, outputDocx, request);
}

} // namespace OfficeHelper
