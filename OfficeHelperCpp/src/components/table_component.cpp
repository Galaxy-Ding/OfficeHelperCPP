#include "components/table_component.hpp"

#include "core/readers/font_resolver.hpp"
#include "utils/color_helper.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"
#include "utils/zip_archive.hpp"

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <iomanip>
#include <sstream>

#include <pugixml.hpp>

namespace OfficeHelper {

namespace {

std::string HexToUpper(std::string hex) {
    std::transform(
        hex.begin(),
        hex.end(),
        hex.begin(),
        [](unsigned char c) { return static_cast<char>(std::toupper(c)); }
    );
    return hex;
}

} // namespace

TableComponent::TableComponent() {
    Reset();
}

void TableComponent::Reset() {
    rows = 0;
    columns = 0;
    hasTable = false;
    cells.clear();
    style.clear();
    level = 0;
    hasHeaderRow = 0;
    headerRowIndex = -1;
    firstColumnHighlighted = 0;
    lastColumnHighlighted = 0;
    headerRowHighlighted = 0;
    lastRowHighlighted = 0;
    hasHorizontalBanding = 0;
    hasVerticalBanding = 0;
}

std::string TableComponent::EscapeJson(const std::string& value) {
    std::string result;
    result.reserve(value.size() * 2);
    for (char c : value) {
        switch (c) {
            case '\\': result += "\\\\"; break;
            case '"': result += "\\\""; break;
            case '\n': result += "\\n"; break;
            case '\r': result += "\\r"; break;
            case '\t': result += "\\t"; break;
            default: result += c; break;
        }
    }
    return result;
}

std::string TableComponent::ToLowerAscii(std::string value) {
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value;
}

bool TableComponent::IsTrueAttr(const char* raw) {
    if (raw == nullptr) {
        return false;
    }
    std::string value = ToLowerAscii(raw);
    return value == "1" || value == "true" || value == "on" || value == "yes";
}

std::string TableComponent::RgbString(int r, int g, int b) {
    char color[32];
    std::snprintf(color, sizeof(color), "RGB(%d, %d, %d)", r, g, b);
    return std::string(color);
}

std::string TableComponent::ConvertAnchorToVertical(const std::string& value) {
    const std::string lowered = ToLowerAscii(value);
    if (lowered == "t" || lowered == "top") {
        return "top";
    }
    if (lowered == "ctr" || lowered == "center" || lowered == "middle") {
        return "middle";
    }
    if (lowered == "b" || lowered == "bottom") {
        return "bottom";
    }
    return "middle";
}

std::string TableComponent::ConvertVertToOrientation(const std::string& value) {
    const std::string lowered = ToLowerAscii(value);
    if (lowered == "vert" || lowered == "vertical" || lowered == "eavert") {
        return "vertical";
    }
    if (lowered == "vert270" || lowered == "vertical270") {
        return "vertical270";
    }
    if (lowered == "mongolian" || lowered == "mongolianvert") {
        return "mongolian";
    }
    if (lowered == "wordartvert" || lowered == "wordartvertical") {
        return "wordArtVertical";
    }
    if (lowered == "wordartvertrtl" || lowered == "wordartverticalrtl") {
        return "wordArtVerticalRTL";
    }
    return "horizontal";
}

std::string TableComponent::ConvertParagraphAlign(const std::string& value) {
    const std::string lowered = ToLowerAscii(value);
    if (lowered == "l" || lowered == "left") {
        return "left";
    }
    if (lowered == "ctr" || lowered == "center") {
        return "center";
    }
    if (lowered == "r" || lowered == "right") {
        return "right";
    }
    if (lowered == "just" || lowered == "justified" || lowered == "dist" || lowered == "distributed") {
        return "justify";
    }
    return "left";
}

float TableComponent::ParseRotationDegrees(const char* rawRot) {
    if (rawRot == nullptr || *rawRot == '\0') {
        return 0.0f;
    }
    try {
        return static_cast<float>(std::stod(rawRot) / 60000.0);
    } catch (...) {
        return 0.0f;
    }
}

float TableComponent::FormatOneDecimal(float value) {
    return std::round(value * 10.0f) / 10.0f;
}

float TableComponent::ParseCellMarginCm(const pugi::xml_node& tcPr, const char* attrName) {
    if (!tcPr || attrName == nullptr) {
        return 0.0f;
    }
    const pugi::xml_attribute attr = tcPr.attribute(attrName);
    if (!attr) {
        return 0.0f;
    }
    const long long emu = attr.as_llong(0);
    return static_cast<float>(UnitConverter::EmuToCm(emu));
}

long long TableComponent::GetPrefixValue(const std::vector<long long>& prefix, int index) {
    if (prefix.empty()) {
        return 0;
    }
    if (index <= 0) {
        return prefix.front();
    }
    if (index >= static_cast<int>(prefix.size())) {
        return prefix.back();
    }
    return prefix[static_cast<size_t>(index)];
}

long long TableComponent::GetSpanLength(const std::vector<long long>& prefix, int startIndex, int span) {
    if (prefix.empty()) {
        return 0;
    }
    if (startIndex < 0) {
        startIndex = 0;
    }
    if (span < 1) {
        span = 1;
    }
    const int endIndex = std::min(
        static_cast<int>(prefix.size()) - 1,
        startIndex + span
    );
    if (startIndex >= static_cast<int>(prefix.size())) {
        return 0;
    }
    return prefix[static_cast<size_t>(endIndex)] - prefix[static_cast<size_t>(startIndex)];
}

std::vector<long long> TableComponent::BuildPrefixSums(const std::vector<long long>& values) {
    std::vector<long long> prefix;
    prefix.reserve(values.size() + 1);
    long long sum = 0;
    prefix.push_back(0);
    for (long long value : values) {
        sum += value;
        prefix.push_back(sum);
    }
    return prefix;
}

void TableComponent::NormalizeAndFillLengths(
    std::vector<long long>& values,
    int expectedCount,
    long long fallbackTotalEmu
) {
    if (expectedCount <= 0) {
        values.clear();
        return;
    }

    if (static_cast<int>(values.size()) < expectedCount) {
        values.resize(static_cast<size_t>(expectedCount), 0);
    } else if (static_cast<int>(values.size()) > expectedCount) {
        values.resize(static_cast<size_t>(expectedCount));
    }

    long long knownSum = 0;
    int unknownCount = 0;
    for (long long value : values) {
        if (value > 0) {
            knownSum += value;
        } else {
            unknownCount++;
        }
    }

    if (unknownCount > 0) {
        long long fill = 0;
        if (fallbackTotalEmu > 0) {
            const long long remaining = std::max(0LL, fallbackTotalEmu - knownSum);
            fill = remaining / unknownCount;
        }
        for (long long& value : values) {
            if (value <= 0) {
                value = fill;
            }
        }
    }
}

std::vector<long long> TableComponent::ParseColumnWidthsEmu(
    pugi::xml_node tableNode,
    int expectedCols,
    long long fallbackTableWidthEmu
) {
    std::vector<long long> widths;
    pugi::xml_node tblGrid = tableNode.child("a:tblGrid");
    if (tblGrid) {
        for (pugi::xml_node gridCol : tblGrid.children("a:gridCol")) {
            widths.push_back(std::max(0LL, gridCol.attribute("w").as_llong(0)));
        }
    }
    NormalizeAndFillLengths(widths, expectedCols, fallbackTableWidthEmu);
    return widths;
}

std::vector<long long> TableComponent::ParseRowHeightsEmu(
    const std::vector<pugi::xml_node>& rowNodes,
    int expectedRows,
    long long fallbackTableHeightEmu
) {
    std::vector<long long> heights;
    heights.reserve(rowNodes.size());
    for (const auto& rowNode : rowNodes) {
        heights.push_back(std::max(0LL, rowNode.attribute("h").as_llong(0)));
    }
    NormalizeAndFillLengths(heights, expectedRows, fallbackTableHeightEmu);
    return heights;
}

void TableComponent::EnsureThemeInfoLoaded(ZipArchive& zip) {
    if (!themeColorHexByName_.empty()) {
        return;
    }

    std::string themeXml = zip.ReadFile("ppt/theme/theme1.xml");
    if (themeXml.empty()) {
        return;
    }

    pugi::xml_document themeDoc;
    if (!themeDoc.load_string(themeXml.c_str())) {
        return;
    }

    pugi::xml_node colorScheme = themeDoc.select_node("//a:clrScheme").node();
    if (colorScheme) {
        ParseThemeColors(colorScheme);
    }
    pugi::xml_node fontScheme = themeDoc.select_node("//a:fontScheme").node();
    if (fontScheme) {
        ParseThemeFonts(fontScheme);
    }
}

void TableComponent::ParseThemeColors(pugi::xml_node colorSchemeNode) {
    static const std::vector<std::string> names = {
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
        "accent4", "accent5", "accent6", "hlink", "folHlink"
    };

    for (const auto& name : names) {
        pugi::xml_node colorNode = colorSchemeNode.child(("a:" + name).c_str());
        if (!colorNode) {
            continue;
        }
        pugi::xml_node srgb = colorNode.child("a:srgbClr");
        if (srgb && srgb.attribute("val")) {
            themeColorHexByName_[ToLowerAscii(name)] = "#" + HexToUpper(srgb.attribute("val").as_string(""));
            continue;
        }
        pugi::xml_node sys = colorNode.child("a:sysClr");
        if (sys && sys.attribute("lastClr")) {
            themeColorHexByName_[ToLowerAscii(name)] = "#" + HexToUpper(sys.attribute("lastClr").as_string(""));
        }
    }

    if (themeColorHexByName_.find("tx1") == themeColorHexByName_.end()) {
        themeColorHexByName_["tx1"] = ResolveThemeColorHex("dk1");
    }
    if (themeColorHexByName_.find("bg1") == themeColorHexByName_.end()) {
        themeColorHexByName_["bg1"] = ResolveThemeColorHex("lt1");
    }
    if (themeColorHexByName_.find("tx2") == themeColorHexByName_.end()) {
        themeColorHexByName_["tx2"] = ResolveThemeColorHex("dk2");
    }
    if (themeColorHexByName_.find("bg2") == themeColorHexByName_.end()) {
        themeColorHexByName_["bg2"] = ResolveThemeColorHex("lt2");
    }
}

void TableComponent::ParseThemeFonts(pugi::xml_node fontSchemeNode) {
    pugi::xml_node minorFont = fontSchemeNode.child("a:minorFont");
    if (minorFont) {
        for (pugi::xml_node font : minorFont.children("a:font")) {
            if (std::string(font.attribute("script").as_string("")) == "Hans") {
                const std::string typeface = font.attribute("typeface").as_string("");
                if (!typeface.empty()) {
                    minorEastAsiaFont_ = typeface;
                    break;
                }
            }
        }
    }

    pugi::xml_node majorFont = fontSchemeNode.child("a:majorFont");
    if (majorFont) {
        for (pugi::xml_node font : majorFont.children("a:font")) {
            if (std::string(font.attribute("script").as_string("")) == "Hans") {
                const std::string typeface = font.attribute("typeface").as_string("");
                if (!typeface.empty()) {
                    majorEastAsiaFont_ = typeface;
                    break;
                }
            }
        }
    }
}

std::string TableComponent::ResolveThemeColorHex(const std::string& schemeColorName) const {
    const std::string key = ToLowerAscii(schemeColorName);
    // Keep backward-compatible fallback mapping with old C# defaults.
    static const std::unordered_map<std::string, std::string> fallback = {
        {"dk1", "#000000"},
        {"lt1", "#FFFFFF"},
        {"dk2", "#44546A"},
        {"lt2", "#E7E6E6"},
        {"tx1", "#000000"},
        {"bg1", "#FFFFFF"},
        {"tx2", "#44546A"},
        {"bg2", "#E7E6E6"},
        {"accent1", "#4472C4"},
        {"accent2", "#ED7D31"},
        {"accent3", "#A5A5A5"},
        {"accent4", "#FFC000"},
        {"accent5", "#5B9BD5"},
        {"accent6", "#70AD47"},
        {"hlink", "#0563C1"},
        {"folhlink", "#954F72"}
    };
    auto fallbackIt = fallback.find(key);
    if (fallbackIt != fallback.end()) {
        return fallbackIt->second;
    }

    auto it = themeColorHexByName_.find(key);
    if (it != themeColorHexByName_.end() && !it->second.empty()) {
        return it->second;
    }
    return "";
}

std::string TableComponent::ResolveTypefaceAlias(const std::string& rawTypeface) const {
    if (rawTypeface.empty()) {
        return rawTypeface;
    }
    if (rawTypeface == "+mn-ea") {
        return minorEastAsiaFont_;
    }
    if (rawTypeface == "+mj-ea") {
        return majorEastAsiaFont_;
    }
    return rawTypeface;
}

std::string TableComponent::ResolveRunFontColor(pugi::xml_node rPrNode) const {
    if (!rPrNode) {
        return "RGB(0, 0, 0)";
    }
    pugi::xml_node solidFill = rPrNode.child("a:solidFill");
    if (!solidFill) {
        return "RGB(0, 0, 0)";
    }

    ColorInfo color = ColorHelper::ParseColor(solidFill);
    if (color.type == "rgb") {
        return RgbString(color.r, color.g, color.b);
    }
    if (color.type == "theme") {
        const std::string hex = ResolveThemeColorHex(color.themeColor);
        if (hex.size() == 7 && hex[0] == '#') {
            uint8_t r = 0;
            uint8_t g = 0;
            uint8_t b = 0;
            ColorHelper::HexToRgb(hex, r, g, b);
            return RgbString(r, g, b);
        }
    }
    return "RGB(0, 0, 0)";
}

std::string TableComponent::ResolveCellFillColorHex(pugi::xml_node tcPrNode) const {
    if (!tcPrNode) {
        return "";
    }
    pugi::xml_node solidFill = tcPrNode.child("a:solidFill");
    if (!solidFill) {
        return "";
    }
    ColorInfo color = ColorHelper::ParseColor(solidFill);
    if (color.type == "rgb") {
        return "#" + HexToUpper(ColorHelper::RgbToHex(color.r, color.g, color.b));
    }
    if (color.type == "theme") {
        return ResolveThemeColorHex(color.themeColor);
    }
    return "";
}

void TableComponent::ExtractFromGraphicFrame(
    pugi::xml_node graphicFrameNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    const std::string& tableName,
    int slideIndex,
    TextComponent* sharedTextComponent
) {
    (void)comInteropReader;
    (void)tableName;
    (void)sharedTextComponent;

    Reset();
    EnsureThemeInfoLoaded(zip);

    try {
        pugi::xml_node tableNode = graphicFrameNode.select_node(".//a:tbl").node();
        if (!tableNode) {
            return;
        }

        pugi::xml_node tblPr = tableNode.child("a:tblPr");
        if (tblPr) {
            style.clear();
            hasHeaderRow = IsTrueAttr(tblPr.attribute("firstRow").as_string("")) ? 1 : 0;
            headerRowIndex = hasHeaderRow == 1 ? 0 : -1;
            headerRowHighlighted = hasHeaderRow;
            firstColumnHighlighted = IsTrueAttr(tblPr.attribute("firstCol").as_string("")) ? 1 : 0;
            lastRowHighlighted = IsTrueAttr(tblPr.attribute("lastRow").as_string("")) ? 1 : 0;
            lastColumnHighlighted = IsTrueAttr(tblPr.attribute("lastCol").as_string("")) ? 1 : 0;
            hasHorizontalBanding = IsTrueAttr(tblPr.attribute("bandRow").as_string("")) ? 1 : 0;
            hasVerticalBanding = IsTrueAttr(tblPr.attribute("bandCol").as_string("")) ? 1 : 0;
        }

        std::vector<pugi::xml_node> rowNodes;
        for (pugi::xml_node rowNode : tableNode.children("a:tr")) {
            rowNodes.push_back(rowNode);
        }
        rows = static_cast<int>(rowNodes.size());
        if (rows <= 0) {
            return;
        }

        for (pugi::xml_node cellNode : rowNodes[0].children("a:tc")) {
            (void)cellNode;
            ++columns;
        }
        if (columns <= 0) {
            return;
        }

        long long tableXEmu = 0;
        long long tableYEmu = 0;
        long long tableWEmu = 0;
        long long tableHEmu = 0;
        pugi::xml_node xfrm = graphicFrameNode.child("p:xfrm");
        if (xfrm) {
            pugi::xml_node off = xfrm.child("a:off");
            pugi::xml_node ext = xfrm.child("a:ext");
            if (off) {
                tableXEmu = off.attribute("x").as_llong(0);
                tableYEmu = off.attribute("y").as_llong(0);
            }
            if (ext) {
                tableWEmu = ext.attribute("cx").as_llong(0);
                tableHEmu = ext.attribute("cy").as_llong(0);
            }
        }

        const std::vector<long long> colWidthsEmu = ParseColumnWidthsEmu(tableNode, columns, tableWEmu);
        const std::vector<long long> rowHeightsEmu = ParseRowHeightsEmu(rowNodes, rows, tableHEmu);
        (void)colWidthsEmu;
        (void)rowHeightsEmu;
        (void)tableXEmu;
        (void)tableYEmu;

        FontResolver fontResolver(zip);
        cells.reserve(static_cast<size_t>(rows));

        for (int rowIndex = 0; rowIndex < rows; ++rowIndex) {
            std::vector<CellData> rowCells;
            int colIndex = 0;
            for (pugi::xml_node tcNode : rowNodes[static_cast<size_t>(rowIndex)].children("a:tc")) {
                CellData cell;
                cell.row = rowIndex;
                cell.col = colIndex;

                pugi::xml_node tcPr = tcNode.child("a:tcPr");
                if (tcPr) {
                    cell.rowSpan = std::max(1, tcPr.attribute("rowSpan").as_int(1));
                    cell.colSpan = std::max(1, tcPr.attribute("gridSpan").as_int(1));
                }
                cell.merged = (cell.rowSpan > 1 || cell.colSpan > 1) ? 1 : 0;

                pugi::xml_node txBody = tcNode.child("a:txBody");
                if (txBody) {
                    pugi::xml_node bodyPr = txBody.child("a:bodyPr");
                    std::string vertical = tcPr ? ConvertAnchorToVertical(tcPr.attribute("anchor").as_string("")) : "middle";
                    if (vertical == "middle" && bodyPr && bodyPr.attribute("anchor")) {
                        vertical = ConvertAnchorToVertical(bodyPr.attribute("anchor").as_string(""));
                    }
                    cell.textAlignVertical = vertical;

                    std::string orientation = tcPr ? ConvertVertToOrientation(tcPr.attribute("vert").as_string("")) : "horizontal";
                    if (orientation == "horizontal" && bodyPr && bodyPr.attribute("vert")) {
                        orientation = ConvertVertToOrientation(bodyPr.attribute("vert").as_string(""));
                    }
                    cell.textOrientation = orientation;

                    cell.textRotation = 0.0f;
                    if (bodyPr && bodyPr.attribute("rot")) {
                        cell.textRotation = FormatOneDecimal(ParseRotationDegrees(bodyPr.attribute("rot").as_string("")));
                    } else if (orientation == "vertical") {
                        cell.textRotation = 90.0f;
                    } else if (orientation == "vertical270") {
                        cell.textRotation = 270.0f;
                    }

                    cell.textAlignHorizontal = "left";
                    pugi::xml_node firstParagraph = txBody.child("a:p");
                    if (firstParagraph) {
                        pugi::xml_node pPr = firstParagraph.child("a:pPr");
                        if (pPr && pPr.attribute("algn")) {
                            cell.textAlignHorizontal = ConvertParagraphAlign(pPr.attribute("algn").as_string(""));
                        }
                    }

                    for (pugi::xml_node paragraphNode : txBody.children("a:p")) {
                        for (pugi::xml_node runNode : paragraphNode.children("a:r")) {
                            pugi::xml_node textNode = runNode.child("a:t");
                            if (!textNode) {
                                continue;
                            }

                            TextRunData run;
                            run.content = textNode.text().as_string("");
                            if (run.content.empty()) {
                                continue;
                            }

                            pugi::xml_node rPr = runNode.child("a:rPr");
                            std::string typeface;
                            if (rPr) {
                                pugi::xml_node ea = rPr.child("a:ea");
                                pugi::xml_node latin = rPr.child("a:latin");
                                typeface = ea ? ea.attribute("typeface").as_string("") : "";
                                if (typeface.empty() && latin) {
                                    typeface = latin.attribute("typeface").as_string("");
                                }
                            }
                            run.font = ResolveTypefaceAlias(typeface);

                            FontResolver::FontInfo fontInfo = fontResolver.ResolveFont(
                                runNode,
                                paragraphNode,
                                graphicFrameNode,
                                slideIndex
                            );
                            if (run.font.empty()) {
                                run.font = ResolveTypefaceAlias(fontInfo.fontName);
                            }

                            run.fontSize = 0.0f;
                            bool hasExplicitRunSize = false;
                            if (rPr && rPr.attribute("sz")) {
                                run.fontSize = static_cast<float>(rPr.attribute("sz").as_int(0) / 100.0);
                                hasExplicitRunSize = true;
                            }
                            if (!hasExplicitRunSize) {
                                pugi::xml_node pPr = paragraphNode.child("a:pPr");
                                pugi::xml_node defRPr = pPr ? pPr.child("a:defRPr") : pugi::xml_node();
                                if (defRPr && defRPr.attribute("sz")) {
                                    run.fontSize = static_cast<float>(defRPr.attribute("sz").as_int(0) / 100.0);
                                }
                            }
                            if (run.fontSize <= 0.0f) {
                                run.fontSize = 14.0f;
                            }
                            run.fontSize = FormatOneDecimal(run.fontSize);

                            run.fontColor = ResolveRunFontColor(rPr);

                            if (rPr) {
                                run.fontBold = IsTrueAttr(rPr.attribute("b").as_string("")) ? 1 : 0;
                                run.fontItalic = IsTrueAttr(rPr.attribute("i").as_string("")) ? 1 : 0;
                                const std::string underline = ToLowerAscii(rPr.attribute("u").as_string(""));
                                run.fontUnderline = (!underline.empty() && underline != "none" && underline != "0") ? 1 : 0;
                                const std::string strike = ToLowerAscii(rPr.attribute("strike").as_string(""));
                                run.fontStrikethrough = (!strike.empty() && strike != "nostrike" && strike != "none" && strike != "0")
                                    ? 1
                                    : 0;
                            }

                            cell.text.push_back(std::move(run));
                        }
                    }
                }

                cell.hasText = cell.text.empty() ? 0 : 1;

                cell.fill.color = ResolveCellFillColorHex(tcPr);
                cell.fill.hasFill = 0;
                cell.fill.opacity = 0.0f;

                cell.paddingTop = FormatOneDecimal(ParseCellMarginCm(tcPr, "marT"));
                cell.paddingRight = FormatOneDecimal(ParseCellMarginCm(tcPr, "marR"));
                cell.paddingBottom = FormatOneDecimal(ParseCellMarginCm(tcPr, "marB"));
                cell.paddingLeft = FormatOneDecimal(ParseCellMarginCm(tcPr, "marL"));

                // Keep legacy output: table cell box remains empty string.
                cell.box.clear();

                if (rowIndex == 0 && hasHeaderRow == 1) {
                    cell.isHeader = 1;
                }
                if (colIndex == 0) {
                    cell.isFirstColumn = 1;
                }

                rowCells.push_back(std::move(cell));
                ++colIndex;
            }

            cells.push_back(std::move(rowCells));
        }

        hasTable = rows > 0 && columns > 0;
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Components,
            "TableComponent",
            "ExtractFromGraphicFrame",
            "提取表格信息时出错: " + std::string(ex.what())
        );
        Reset();
    }
}

void TableComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    (void)shapeNode;
    (void)zip;
    Reset();
}

bool TableComponent::HasAnyCellText() const {
    for (const auto& row : cells) {
        for (const auto& cell : row) {
            if (cell.hasText == 1 && !cell.text.empty()) {
                for (const auto& run : cell.text) {
                    if (!run.content.empty()) {
                        return true;
                    }
                }
            }
        }
    }
    return false;
}

std::string TableComponent::ToJson() const {
    if (!IsEnabled() || !hasTable) {
        return "null";
    }

    std::ostringstream oss;
    oss << "{";
    oss << "\"rows\":" << rows;
    oss << ",\"columns\":" << columns;
    oss << ",\"cells\":[";
    for (size_t rowIndex = 0; rowIndex < cells.size(); ++rowIndex) {
        if (rowIndex > 0) {
            oss << ",";
        }
        oss << "[";
        const auto& row = cells[rowIndex];
        for (size_t colIndex = 0; colIndex < row.size(); ++colIndex) {
            if (colIndex > 0) {
                oss << ",";
            }
            const CellData& cell = row[colIndex];
            oss << "{";
            oss << "\"row\":" << cell.row;
            oss << ",\"col\":" << cell.col;
            oss << ",\"text\":[";
            for (size_t runIndex = 0; runIndex < cell.text.size(); ++runIndex) {
                if (runIndex > 0) {
                    oss << ",";
                }
                const TextRunData& run = cell.text[runIndex];
                oss << "{";
                oss << "\"content\":\"" << EscapeJson(run.content) << "\"";
                oss << ",\"font\":\"" << EscapeJson(run.font) << "\"";
                oss << ",\"font_size\":" << std::fixed << std::setprecision(1) << run.fontSize;
                oss << ",\"font_color\":\"" << EscapeJson(run.fontColor) << "\"";
                oss << ",\"font_bold\":" << run.fontBold;
                oss << ",\"font_italic\":" << run.fontItalic;
                oss << ",\"font_underline\":" << run.fontUnderline;
                oss << ",\"font_strikethrough\":" << run.fontStrikethrough;
                oss << "}";
            }
            oss << "]";
            oss << ",\"hastext\":" << cell.hasText;
            oss << ",\"fill\":{";
            oss << "\"has_fill\":" << cell.fill.hasFill;
            oss << ",\"color\":\"" << EscapeJson(cell.fill.color) << "\"";
            oss << ",\"opacity\":" << std::fixed << std::setprecision(1) << cell.fill.opacity;
            oss << ",\"schemeColor\":\"" << EscapeJson(cell.fill.schemeColor) << "\"";
            oss << ",\"fill_type\":\"" << EscapeJson(cell.fill.fillType) << "\"";
            oss << ",\"originalHex\":\"" << EscapeJson(cell.fill.originalHex) << "\"";
            oss << ",\"gradient_type\":\"" << EscapeJson(cell.fill.gradientType) << "\"";
            oss << ",\"angle\":" << std::fixed << std::setprecision(1) << cell.fill.angle;
            oss << ",\"path_type\":\"" << EscapeJson(cell.fill.pathType) << "\"";
            oss << "}";
            oss << ",\"border\":{";
            oss << "\"color\":\"" << EscapeJson(cell.border.color) << "\"";
            oss << ",\"width\":" << std::fixed << std::setprecision(1) << cell.border.width;
            oss << "}";
            oss << ",\"box\":\"" << EscapeJson(cell.box) << "\"";
            oss << ",\"merged\":" << cell.merged;
            oss << ",\"rowspan\":" << cell.rowSpan;
            oss << ",\"colspan\":" << cell.colSpan;
            oss << ",\"text_align_horizontal\":\"" << EscapeJson(cell.textAlignHorizontal) << "\"";
            oss << ",\"text_align_vertical\":\"" << EscapeJson(cell.textAlignVertical) << "\"";
            oss << ",\"text_orientation\":\"" << EscapeJson(cell.textOrientation) << "\"";
            oss << ",\"text_rotation\":" << std::fixed << std::setprecision(1) << cell.textRotation;
            oss << ",\"padding_top\":" << std::fixed << std::setprecision(1) << cell.paddingTop;
            oss << ",\"padding_right\":" << std::fixed << std::setprecision(1) << cell.paddingRight;
            oss << ",\"padding_bottom\":" << std::fixed << std::setprecision(1) << cell.paddingBottom;
            oss << ",\"padding_left\":" << std::fixed << std::setprecision(1) << cell.paddingLeft;
            oss << ",\"is_header\":" << cell.isHeader;
            oss << ",\"is_first_column\":" << cell.isFirstColumn;
            oss << "}";
        }
        oss << "]";
    }
    oss << "]";
    oss << ",\"style\":\"" << EscapeJson(style) << "\"";
    oss << ",\"level\":" << level;
    oss << ",\"has_header_row\":" << hasHeaderRow;
    oss << ",\"header_row_index\":" << headerRowIndex;
    oss << ",\"first_column_highlighted\":" << firstColumnHighlighted;
    oss << ",\"last_column_highlighted\":" << lastColumnHighlighted;
    oss << ",\"header_row_highlighted\":" << headerRowHighlighted;
    oss << ",\"last_row_highlighted\":" << lastRowHighlighted;
    oss << ",\"has_horizontal_banding\":" << hasHorizontalBanding;
    oss << ",\"has_vertical_banding\":" << hasVerticalBanding;
    oss << "}";

    return oss.str();
}

} // namespace OfficeHelper
