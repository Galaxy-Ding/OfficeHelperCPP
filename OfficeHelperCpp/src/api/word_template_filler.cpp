#include "api/word_template_filler.hpp"

#include "utils/file_io.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"

#include <algorithm>
#include <cctype>
#include <filesystem>
#include <pugixml.hpp>
#include <random>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace OfficeHelper {

namespace {

std::string GetLocalName(const std::string& qName) {
    const size_t pos = qName.find(':');
    if (pos == std::string::npos) {
        return qName;
    }
    return qName.substr(pos + 1);
}

bool NeedsXmlSpacePreserve(const std::string& text) {
    if (text.empty()) {
        return false;
    }
    const unsigned char first = static_cast<unsigned char>(text.front());
    const unsigned char last = static_cast<unsigned char>(text.back());
    return (std::isspace(first) != 0) || (std::isspace(last) != 0);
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
    } else {
        if (spaceAttr) {
            tNode.remove_attribute(spaceAttr);
        }
    }
}

std::string SerializeXmlRaw(const pugi::xml_document& doc) {
    std::ostringstream oss;
    doc.save(oss, "", pugi::format_raw, pugi::encoding_utf8);
    return oss.str();
}

std::string MakeRandomMixedSymbols(std::mt19937& rng, size_t minLen, size_t maxLen) {
    // UTF-8 string literals are needed here; MSVC compilation uses /utf-8 in this repo.
    const std::vector<std::string> pool = {
        // Keep to symbols + digits + a few CJK characters to avoid accidentally regenerating
        // the original placeholders like "Name"/"Version"/"Action".
        "0", "1", "2", "3", "4", "5", "6", "7", "8", "9",
        "(", ")", "[", "]", "{", "}", "<", ">", "_", "-", "+", "=", "@", "#", "$", "%", "&", "*",
        ",", ".", "!", "?", ":", ";", "/", "\\", "|", "~",
        u8"，", u8"。", u8"！", u8"？", u8"（", u8"）", u8"【", u8"】", u8"《", u8"》", u8"、", u8"；", u8"：",
        u8"“", u8"”", u8"‘", u8"’", u8"￥", u8"…",
        u8"测", u8"试", u8"替", u8"换", u8"随", u8"机", u8"中", u8"英", u8"符", u8"号"
    };

    if (minLen > maxLen) {
        std::swap(minLen, maxLen);
    }
    std::uniform_int_distribution<size_t> lenDist(minLen, maxLen);
    std::uniform_int_distribution<size_t> pickDist(0, pool.size() - 1);

    const size_t len = lenDist(rng);
    std::string out;
    out.reserve(len * 3);
    for (size_t i = 0; i < len; ++i) {
        out += pool[pickDist(rng)];
    }
    return out;
}

// Replace a substring range [start, end) in the concatenated sequence of w:t nodes under a paragraph.
// The replacement is inserted into the first overlapped w:t; other overlapped nodes have their
// overlapped region removed. This keeps run properties (formatting) intact.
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
    bool anyTouched = false;

    for (pugi::xml_node tNode : textNodes) {
        if (!tNode) {
            continue;
        }
        const std::string t = tNode.text().as_string();
        const size_t nodeStart = offset;
        const size_t nodeEnd = offset + t.size();
        offset = nodeEnd;

        if (end <= nodeStart || start >= nodeEnd) {
            continue;
        }

        const size_t localStart = (start > nodeStart) ? (start - nodeStart) : 0;
        const size_t localEnd = (end < nodeEnd) ? (end - nodeStart) : t.size();

        const std::string prefix = t.substr(0, localStart);
        const std::string suffix = t.substr(localEnd);

        if (!inserted) {
            SetTextPreservingSpaceAttr(tNode, prefix + replacement + suffix);
            inserted = true;
        } else {
            SetTextPreservingSpaceAttr(tNode, prefix + suffix);
        }

        anyTouched = true;
    }

    return anyTouched;
}

int ReplaceAllInParagraph(pugi::xml_node paragraph, const std::string& needle, const std::string& replacement) {
    if (!paragraph || needle.empty()) {
        return 0;
    }

    int replaced = 0;

    while (true) {
        std::vector<pugi::xml_node> textNodes;
        const pugi::xpath_node_set tSet = paragraph.select_nodes(".//*[local-name()='t']");
        textNodes.reserve(tSet.size());
        std::string concatenated;
        concatenated.reserve(256);

        for (const auto& x : tSet) {
            pugi::xml_node tNode = x.node();
            textNodes.push_back(tNode);
            concatenated += tNode.text().as_string();
        }

        const size_t pos = concatenated.find(needle);
        if (pos == std::string::npos) {
            break;
        }

        if (!ReplaceRangeAcrossTextNodes(textNodes, pos, pos + needle.size(), replacement)) {
            // Defensive: avoid infinite loops.
            break;
        }
        ++replaced;
    }

    return replaced;
}

bool FindAndReplaceTextPlaceholders(pugi::xml_document& documentXml, std::mt19937& rng, int& outCount) {
    outCount = 0;

    const std::vector<std::string> placeholders = {"Version", "Name", "Action"};
    std::unordered_map<std::string, std::string> replMap;
    for (const auto& ph : placeholders) {
        replMap[ph] = MakeRandomMixedSymbols(rng, 6, 12);
    }

    const pugi::xpath_node_set paragraphs =
        documentXml.select_nodes("/*[local-name()='document']/*[local-name()='body']//*[local-name()='p']");

    for (const auto& x : paragraphs) {
        pugi::xml_node p = x.node();
        for (const auto& ph : placeholders) {
            const auto it = replMap.find(ph);
            if (it == replMap.end()) {
                continue;
            }
            outCount += ReplaceAllInParagraph(p, ph, it->second);
        }
    }

    return outCount > 0;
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

int ExtractMaxRidNumber(const pugi::xml_document& relsDoc) {
    int maxRid = 0;
    const pugi::xml_node root = relsDoc.document_element();
    for (pugi::xml_node rel : root.children()) {
        if (GetLocalName(rel.name()) != "Relationship") {
            continue;
        }
        const std::string id = rel.attribute("Id").as_string();
        if (id.size() < 4 || id.rfind("rId", 0) != 0) {
            continue;
        }
        try {
            const int v = std::stoi(id.substr(3));
            maxRid = std::max(maxRid, v);
        } catch (...) {
        }
    }
    return maxRid;
}

int ExtractMaxMediaImageNumber(const std::vector<std::string>& zipFiles) {
    int maxNum = 0;
    for (const auto& f : zipFiles) {
        // Expect "word/media/imageN.png"
        const std::string prefix = "word/media/image";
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
        bool digits = true;
        for (char c : numStr) {
            if (c < '0' || c > '9') {
                digits = false;
                break;
            }
        }
        if (!digits) {
            continue;
        }
        try {
            const int v = std::stoi(numStr);
            maxNum = std::max(maxNum, v);
        } catch (...) {
        }
    }
    return maxNum;
}

int ExtractMaxDocPrId(const pugi::xml_document& doc) {
    int maxId = 0;
    const pugi::xpath_node_set docPrNodes = doc.select_nodes("//*[local-name()='docPr']");
    for (const auto& x : docPrNodes) {
        const int id = x.node().attribute("id").as_int(0);
        maxId = std::max(maxId, id);
    }
    return maxId;
}

bool InsertInlineImageAtPlaceholder(
    pugi::xml_document& documentXml,
    const std::string& placeholder,
    const std::string& relationshipId,
    int cxEmu,
    int cyEmu
) {
    const pugi::xpath_node_set tNodes = documentXml.select_nodes("//*[local-name()='t']");
    pugi::xml_node placeholderT;
    for (const auto& x : tNodes) {
        pugi::xml_node t = x.node();
        if (std::string(t.text().as_string()) == placeholder) {
            placeholderT = t;
            break;
        }
    }

    if (!placeholderT) {
        return false;
    }

    pugi::xml_node runNode = FindAncestorByLocalName(placeholderT, "r");
    if (!runNode) {
        return false;
    }

    pugi::xml_node parent = runNode.parent();
    if (!parent) {
        return false;
    }

    const int docPrId = ExtractMaxDocPrId(documentXml) + 1;

    // Insert new run before placeholder run.
    pugi::xml_node newRun = parent.insert_child_before(runNode.name(), runNode);
    if (!newRun) {
        return false;
    }

    pugi::xml_node drawing = newRun.append_child("w:drawing");
    pugi::xml_node inl = drawing.append_child("wp:inline");
    inl.append_attribute("distT").set_value("0");
    inl.append_attribute("distB").set_value("0");
    inl.append_attribute("distL").set_value("0");
    inl.append_attribute("distR").set_value("0");
    // Namespace declarations for children in this subtree.
    inl.append_attribute("xmlns:a").set_value("http://schemas.openxmlformats.org/drawingml/2006/main");
    inl.append_attribute("xmlns:pic").set_value("http://schemas.openxmlformats.org/drawingml/2006/picture");

    pugi::xml_node extent = inl.append_child("wp:extent");
    extent.append_attribute("cx").set_value(cxEmu);
    extent.append_attribute("cy").set_value(cyEmu);

    pugi::xml_node effectExtent = inl.append_child("wp:effectExtent");
    effectExtent.append_attribute("l").set_value("0");
    effectExtent.append_attribute("t").set_value("0");
    effectExtent.append_attribute("r").set_value("0");
    effectExtent.append_attribute("b").set_value("0");

    pugi::xml_node docPr = inl.append_child("wp:docPr");
    docPr.append_attribute("id").set_value(docPrId);
    docPr.append_attribute("name").set_value("Picture");
    docPr.append_attribute("descr").set_value(placeholder.c_str());

    pugi::xml_node cNv = inl.append_child("wp:cNvGraphicFramePr");
    pugi::xml_node locks = cNv.append_child("a:graphicFrameLocks");
    locks.append_attribute("noChangeAspect").set_value("1");

    pugi::xml_node graphic = inl.append_child("a:graphic");
    pugi::xml_node graphicData = graphic.append_child("a:graphicData");
    graphicData.append_attribute("uri").set_value("http://schemas.openxmlformats.org/drawingml/2006/picture");

    pugi::xml_node pic = graphicData.append_child("pic:pic");

    pugi::xml_node nvPicPr = pic.append_child("pic:nvPicPr");
    pugi::xml_node cNvPr = nvPicPr.append_child("pic:cNvPr");
    cNvPr.append_attribute("id").set_value(docPrId);
    cNvPr.append_attribute("name").set_value(placeholder.c_str());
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

    // Remove the original placeholder run entirely.
    parent.remove_child(runNode);
    return true;
}

bool EnsureParentDirExists(const std::string& filePath) {
    const std::filesystem::path p = PathCompat::FromUtf8OrAcp(filePath);
    const std::filesystem::path dir = p.parent_path();
    if (dir.empty()) {
        return true;
    }
    std::error_code ec;
    if (std::filesystem::exists(dir, ec)) {
        return true;
    }
    return std::filesystem::create_directories(dir, ec) && !ec;
}

} // namespace

WordTemplateFillReport WordTemplateFiller::FillAndVerify(const std::string& inputDocx, const std::string& outputDocx) {
    WordTemplateFillReport report;

    if (inputDocx.empty() || outputDocx.empty()) {
        report.error = "input/output path is empty";
        return report;
    }

    const std::string inputUtf8 = PathCompat::ToUtf8String(PathCompat::ForRead(inputDocx));
    const std::string outputUtf8 = PathCompat::ToUtf8String(PathCompat::FromUtf8OrAcp(outputDocx));

    if (!EnsureParentDirExists(outputDocx)) {
        report.error = "failed to create output directory";
        return report;
    }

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

    const std::string documentPath = "word/document.xml";
    const std::string relsPath = "word/_rels/document.xml.rels";

    const std::string documentXmlText = src.ReadFile(documentPath);
    const std::string relsXmlText = src.ReadFile(relsPath);
    if (documentXmlText.empty() || relsXmlText.empty()) {
        report.error = "missing document.xml or document.xml.rels";
        return report;
    }

    pugi::xml_document documentXml;
    if (!documentXml.load_string(documentXmlText.c_str())) {
        report.error = "failed to parse word/document.xml";
        return report;
    }

    pugi::xml_document relsDoc;
    if (!relsDoc.load_string(relsXmlText.c_str())) {
        report.error = "failed to parse word/_rels/document.xml.rels";
        return report;
    }

    std::random_device rd;
    std::mt19937 rng(rd());

    // 1) Replace text placeholders while preserving formatting (run properties).
    int textCount = 0;
    (void)FindAndReplaceTextPlaceholders(documentXml, rng, textCount);
    report.textReplacementCount = textCount;

    // 2) Pick a random existing PNG and add it as a new media part.
    std::vector<std::string> pngParts;
    for (const auto& f : files) {
        if (f.rfind("word/media/", 0) == 0) {
            const std::string lf = f;
            if (lf.size() >= 4 && lf.substr(lf.size() - 4) == ".png") {
                pngParts.push_back(f);
            }
        }
    }
    if (pngParts.empty()) {
        report.error = "no png parts found in input docx; cannot create replacement image";
        return report;
    }
    std::uniform_int_distribution<size_t> pngPick(0, pngParts.size() - 1);
    const std::string srcPngPart = pngParts[pngPick(rng)];
    const std::vector<uint8_t> imageBytes = src.ReadBinaryFile(srcPngPart);
    if (imageBytes.empty()) {
        report.error = "failed to read source png bytes from docx: " + srcPngPart;
        return report;
    }

    const int nextRid = ExtractMaxRidNumber(relsDoc) + 1;
    report.imageRelationshipId = "rId" + std::to_string(nextRid);

    const int nextImageNum = ExtractMaxMediaImageNumber(files) + 1;
    report.imageTargetZipPath = "word/media/image" + std::to_string(nextImageNum) + ".png";

    // Add relationship entry.
    pugi::xml_node relsRoot = relsDoc.document_element();
    pugi::xml_node newRel = relsRoot.append_child("Relationship");
    newRel.append_attribute("Id").set_value(report.imageRelationshipId.c_str());
    newRel.append_attribute("Type").set_value("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
    newRel.append_attribute("Target").set_value(("media/image" + std::to_string(nextImageNum) + ".png").c_str());

    // 3) Replace image placeholder text with an inline image run.
    // Random displayed size in EMUs (roughly 1.0" - 3.5").
    std::uniform_int_distribution<int> sizeDist(914400, 3200400);
    const int cx = sizeDist(rng);
    const int cy = sizeDist(rng);
    const std::string imagePlaceholder = "ImgDevFrontlooking";
    report.imageInserted = InsertInlineImageAtPlaceholder(
        documentXml, imagePlaceholder, report.imageRelationshipId, cx, cy
    );
    if (!report.imageInserted) {
        report.error = "failed to find/replace image placeholder: " + imagePlaceholder;
        return report;
    }

    const std::string outDocumentXml = SerializeXmlRaw(documentXml);
    const std::string outRelsXml = SerializeXmlRaw(relsDoc);
    if (outDocumentXml.empty() || outRelsXml.empty()) {
        report.error = "failed to serialize modified xml";
        return report;
    }

    // 4) Write new DOCX zip: copy all parts except modified ones; then add the new image part.
    ZipArchiveWriter writer;
    if (!writer.Create(outputUtf8)) {
        report.error = "failed to create output docx: " + PathCompat::NormalizeToUtf8(outputDocx);
        return report;
    }

    std::unordered_set<std::string> skipParts = {documentPath, relsPath, report.imageTargetZipPath};

    for (const auto& f : files) {
        if (skipParts.find(f) != skipParts.end()) {
            continue;
        }
        if (!writer.CopyFileFromArchive(src, f)) {
            report.error = "failed to copy part into output docx: " + f;
            (void)writer.Close();
            return report;
        }
    }

    if (!writer.WriteFile(documentPath, outDocumentXml)) {
        report.error = "failed to write modified document.xml";
        (void)writer.Close();
        return report;
    }
    if (!writer.WriteFile(relsPath, outRelsXml)) {
        report.error = "failed to write modified document.xml.rels";
        (void)writer.Close();
        return report;
    }
    if (!writer.WriteBinaryFile(report.imageTargetZipPath, imageBytes)) {
        report.error = "failed to write new media part: " + report.imageTargetZipPath;
        (void)writer.Close();
        return report;
    }

    if (!writer.Close()) {
        report.error = "failed to finalize output docx zip";
        return report;
    }

    // 5) Verify post-conditions by re-opening the output DOCX.
    ZipArchive outZip(outputUtf8);
    if (!outZip.IsValid()) {
        report.error = "failed to re-open output docx for verification";
        return report;
    }

    const std::string verifyDoc = outZip.ReadFile(documentPath);
    const std::string verifyRels = outZip.ReadFile(relsPath);

    report.placeholderTextGone = true;
    pugi::xml_document verifyDocXml;
    if (verifyDocXml.load_string(verifyDoc.c_str())) {
        const std::vector<std::string> needles = {"Version", "Name", "Action", imagePlaceholder};
        const pugi::xpath_node_set vtNodes = verifyDocXml.select_nodes("//*[local-name()='t']");
        for (const auto& x : vtNodes) {
            const std::string t = x.node().text().as_string();
            for (const auto& needle : needles) {
                if (t.find(needle) != std::string::npos) {
                    report.placeholderTextGone = false;
                    break;
                }
            }
            if (!report.placeholderTextGone) {
                break;
            }
        }
    } else {
        // Fallback: substring check on the raw XML.
        report.placeholderTextGone =
            (verifyDoc.find("Version") == std::string::npos) &&
            (verifyDoc.find("Name") == std::string::npos) &&
            (verifyDoc.find("Action") == std::string::npos) &&
            (verifyDoc.find(imagePlaceholder) == std::string::npos);
    }

    report.relationshipPresent = (verifyRels.find(report.imageRelationshipId) != std::string::npos);
    report.mediaPartPresent = outZip.FileExists(report.imageTargetZipPath);

    report.ok = report.imageInserted && report.placeholderTextGone && report.relationshipPresent && report.mediaPartPresent;
    if (!report.ok && report.error.empty()) {
        report.error = "verification failed";
    }

    return report;
}

} // namespace OfficeHelper
