#include "core/converters/legacy_json_converter.hpp"

#include "components/text_component.hpp"
#include "components/fill_component.hpp"
#include "components/line_component.hpp"
#include "components/line_coordinates_component.hpp"
#include "components/position_component.hpp"
#include "components/shadow_component.hpp"
#include "components/table_component.hpp"
#include "core/title/title_config_manager.hpp"
#include "core/title/title_detector.hpp"
#include "elements/base_element.hpp"
#include "elements/group_element.hpp"
#include "utils/logger.hpp"

#include <nlohmann/json.hpp>

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <sstream>
#include <string>

namespace OfficeHelper {

namespace {

using json = nlohmann::json;

std::string TrimCopy(const std::string& value) {
    size_t begin = 0;
    while (begin < value.size() && std::isspace(static_cast<unsigned char>(value[begin]))) {
        ++begin;
    }
    size_t end = value.size();
    while (end > begin && std::isspace(static_cast<unsigned char>(value[end - 1]))) {
        --end;
    }
    return value.substr(begin, end - begin);
}

std::string RemoveWhitespace(const std::string& value) {
    std::string result;
    result.reserve(value.size());
    for (char c : value) {
        if (!std::isspace(static_cast<unsigned char>(c))) {
            result.push_back(c);
        }
    }
    return result;
}

std::string SanitizeRawJson(const std::string& value) {
    std::string sanitized;
    sanitized.reserve(value.size());
    for (unsigned char c : value) {
        // Keep common whitespace, replace other control characters.
        if (c < 0x20 && c != '\n' && c != '\r' && c != '\t') {
            sanitized.push_back(' ');
        } else {
            sanitized.push_back(static_cast<char>(c));
        }
    }
    return sanitized;
}

std::string ToLowerAsciiCopy(const std::string& value) {
    std::string lowered = value;
    std::transform(
        lowered.begin(),
        lowered.end(),
        lowered.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return lowered;
}

bool ParseBox(const std::string& box, double& x, double& y, double& w, double& h) {
    std::istringstream stream(box);
    std::string token;
    double values[4] = {0.0, 0.0, 0.0, 0.0};
    int index = 0;
    while (std::getline(stream, token, ',')) {
        if (index >= 4) {
            return false;
        }
        try {
            values[index] = std::stod(token);
        } catch (...) {
            return false;
        }
        ++index;
    }
    if (index != 4) {
        return false;
    }
    x = values[0];
    y = values[1];
    w = values[2];
    h = values[3];
    return true;
}

bool TryExtractTrailingNumber(const std::string& value, std::string& stem, std::string& number) {
    size_t end = value.size();
    while (end > 0 && std::isspace(static_cast<unsigned char>(value[end - 1]))) {
        --end;
    }
    size_t begin = end;
    while (begin > 0 && std::isdigit(static_cast<unsigned char>(value[begin - 1]))) {
        --begin;
    }
    if (begin == end) {
        return false;
    }
    stem = TrimCopy(value.substr(0, begin));
    number = value.substr(begin, end - begin);
    return !number.empty();
}

bool ContainsAnyToken(const std::string& text, const std::vector<std::string>& tokens) {
    for (const auto& token : tokens) {
        if (!token.empty() && text.find(token) != std::string::npos) {
            return true;
        }
    }
    return false;
}

bool ContainsNonAscii(const std::string& value) {
    for (unsigned char c : value) {
        if (c >= 0x80) {
            return true;
        }
    }
    return false;
}

std::string NormalizeAsciiToken(const std::string& value) {
    std::string normalized;
    normalized.reserve(value.size());
    for (unsigned char c : value) {
        if (std::isalnum(c)) {
            normalized.push_back(static_cast<char>(std::tolower(c)));
        }
    }
    return normalized;
}

bool ContainsAsciiAlias(const std::string& text, const std::vector<std::string>& aliases) {
    const std::string normalizedText = NormalizeAsciiToken(text);
    if (normalizedText.empty()) {
        return false;
    }

    for (const auto& alias : aliases) {
        const std::string normalizedAlias = NormalizeAsciiToken(alias);
        if (!normalizedAlias.empty() &&
            normalizedText.find(normalizedAlias) != std::string::npos) {
            return true;
        }
    }
    return false;
}

bool StemMatches(const std::string& stem, const std::vector<std::string>& asciiAliases) {
    return ContainsAsciiAlias(stem, asciiAliases);
}

std::string CanonicalizeLegacyShapeName(
    const std::string& typeLower,
    const std::string& specialTypeLower,
    const std::string& originalName
) {
    std::string stem;
    std::string number;
    if (!TryExtractTrailingNumber(originalName, stem, number)) {
        return originalName;
    }

    const bool hasNonAsciiStem = ContainsNonAscii(stem);
    const std::string specialTypeKey = NormalizeAsciiToken(specialTypeLower);

    if (typeLower == "table") {
        if (StemMatches(stem, {"table"}) || hasNonAsciiStem) {
            return "Table " + number;
        }
    }
    if (typeLower == "picture") {
        if (StemMatches(stem, {"picture"}) || hasNonAsciiStem) {
            return "Picture " + number;
        }
    }
    if (typeLower == "textbox") {
        if (StemMatches(stem, {"textbox", "text box"}) || hasNonAsciiStem) {
            return "Text Box " + number;
        }
    }
    if (typeLower == "group") {
        if (StemMatches(stem, {"group"}) || hasNonAsciiStem) {
            return "Group " + number;
        }
    }

    if (typeLower == "autoshape") {
        const bool specialTypeIsRectangle =
            (specialTypeKey == "rectangle") ||
            ContainsAnyToken(specialTypeLower, {"矩形", "鐭╁舰"});
        const bool specialTypeIsRoundedRectangle =
            (specialTypeKey == "roundedrectangle") ||
            ContainsAnyToken(specialTypeLower, {"圆角矩形", "鍦嗚鐭╁舰"});

        if (specialTypeIsRectangle &&
            StemMatches(stem, {"rectangle"})) {
            return "Rectangle " + number;
        }

        if (specialTypeIsRoundedRectangle &&
            StemMatches(stem, {"rounded rectangle", "roundedrectangle"})) {
            return "Rounded Rectangle " + number;
        }
    }

    if (typeLower == "autoshape" || typeLower == "line") {
        const bool connectorLike =
            (specialTypeKey.find("line") != std::string::npos) ||
            (specialTypeKey.find("connector") != std::string::npos) ||
            ContainsAnyToken(specialTypeLower, {"连接", "連接", "接点", "接點", "连接器", "連接器"});
        if (connectorLike) {
            if (StemMatches(stem, {"elbow connector", "elbowconnector"})) {
                return "Elbow Connector " + number;
            }
            if (StemMatches(
                    stem,
                    {"straight arrow connector", "straightarrowconnector", "straight connector", "straightconnector"}) ||
                hasNonAsciiStem) {
                return "Straight Arrow Connector " + number;
            }
        }
    }

    return originalName;
}

void ApplyLegacyShapeNormalization(json& shape) {
    std::string type = ToLowerAsciiCopy(shape.value("type", ""));
    std::string specialType = ToLowerAsciiCopy(shape.value("special_type", ""));

    // Matching-key stability: treat all line-like variants as a single canonical type.
    // This removes false mismatches such as line vs autoshape(line).
    if (type == "connection" || type == "connector") {
        type = "line";
        specialType = "line";
    } else if (type == "autoshape") {
        const std::string specialTypeKey = NormalizeAsciiToken(specialType);
        if (specialTypeKey.find("line") != std::string::npos ||
            specialTypeKey.find("connector") != std::string::npos ||
            ContainsAnyToken(specialType, {"连接", "連接", "接点", "接點", "连接器", "連接器"})) {
            type = "line";
            specialType = "line";
        }
    } else if (type == "line" && specialType.empty()) {
        specialType = "line";
    }

    shape["type"] = type;
    shape["special_type"] = specialType;

    const std::string name = shape.value("name", "");
    shape["name"] = CanonicalizeLegacyShapeName(type, specialType, name);
}
bool IsNearlyZero(double value) {
    return std::fabs(value) <= 1e-6;
}

bool ShouldFilterLegacyZeroShape(const json& shape) {
    if (!shape.is_object()) {
        return false;
    }

    // Keep containers/tables to avoid dropping structure that may carry children or cell data.
    if (shape.contains("children") && shape["children"].is_array() && !shape["children"].empty()) {
        return false;
    }
    if (shape.contains("table") && shape["table"].is_object()) {
        return false;
    }

    if (shape.value("type", "") != "autoshape") {
        return false;
    }

    const int hasText = shape.value("hastext", 0);
    if (hasText != 0) {
        return false;
    }
    if (shape.contains("text") && shape["text"].is_array() && !shape["text"].empty()) {
        return false;
    }

    double x = 0.0;
    double y = 0.0;
    double w = 0.0;
    double h = 0.0;
    if (!ParseBox(shape.value("box", ""), x, y, w, h)) {
        return false;
    }
    if (!IsNearlyZero(x) || !IsNearlyZero(y) || !IsNearlyZero(w) || !IsNearlyZero(h)) {
        return false;
    }

    const double startX = shape.value("start_x", 1.0);
    const double startY = shape.value("start_y", 1.0);
    const double endX = shape.value("end_x", 1.0);
    const double endY = shape.value("end_y", 1.0);
    return IsNearlyZero(startX) && IsNearlyZero(startY) &&
           IsNearlyZero(endX) && IsNearlyZero(endY);
}

json MakeLegacyFill(const json& source) {
    json fill = json::object();
    fill["color"] = source.value("color", "");
    fill["opacity"] = source.value("opacity", 0.0);
    return fill;
}

json MakeLegacyShadow(const json& source) {
    json shadow = json::object();
    shadow["has_shadow"] = source.value("has_shadow", 0);
    shadow["color"] = source.value("color", "RGB(0, 0, 0)");
    shadow["opacity"] = source.value("opacity", 0.0);
    shadow["blur"] = source.value("blur", 0.0);
    shadow["offset_x"] = source.value("offset_x", 0.0);
    shadow["offset_y"] = source.value("offset_y", 0.0);
    shadow["size"] = source.value("size", 0.0);
    shadow["transparency"] = source.value("transparency", 0.0);
    shadow["type"] = source.value("type", "无阴影");
    shadow["style"] = source.value("style", 0);
    shadow["shadow_type"] = source.value("shadow_type", "无阴影");
    return shadow;
}

int DashStyleCodeFromName(const std::string& dashStyle) {
    if (dashStyle.empty()) {
        return 0;
    }
    if (dashStyle.find("虚") != std::string::npos ||
        dashStyle.find("dash") != std::string::npos) {
        return 1;
    }
    return 0;
}

json MakeLegacyLine(const json& source) {
    json line = json::object();
    line["has_outline"] = source.value("has_outline", 0);
    line["color"] = source.value("color", "RGB(0, 0, 0)");
    line["width"] = source.value("width", 0.0);
    line["dash_style"] = source.value("dash_style", "");
    line["dash_style_code"] = source.value("dash_style_code", DashStyleCodeFromName(line["dash_style"].get<std::string>()));
    line["has_begin_arrow"] = source.value("has_begin_arrow", 0);
    line["begin_arrow_style"] = source.value("begin_arrow_style", "");
    line["begin_arrow_style_code"] = source.value("begin_arrow_style_code", 0);
    line["begin_arrow_width"] = source.value("begin_arrow_width", 0);
    line["begin_arrow_length"] = source.value("begin_arrow_length", 0);
    line["has_end_arrow"] = source.value("has_end_arrow", source.value("has_end_arrow", 0));
    line["end_arrow_style"] = source.value("end_arrow_style", "");
    line["end_arrow_style_code"] = source.value("end_arrow_style_code", 0);
    line["end_arrow_width"] = source.value("end_arrow_width", 0);
    line["end_arrow_length"] = source.value("end_arrow_length", 0);
    line["transparency"] = source.value("transparency", 0.0);
    return line;
}

json MakeLegacyTextShadow() {
    json shadow = json::object();
    shadow["has_shadow"] = 0;
    shadow["color"] = "";
    shadow["opacity"] = 0.0;
    shadow["blur"] = 0.0;
    shadow["offset_x"] = 0.0;
    shadow["offset_y"] = 0.0;
    shadow["size"] = 0.0;
    shadow["transparency"] = 0.0;
    shadow["type"] = 0;
    shadow["style"] = 0;
    shadow["shadow_type"] = "";
    return shadow;
}

json MakeLegacyText(const json& sourceText) {
    json textArray = json::array();
    if (!sourceText.is_array()) {
        return textArray;
    }

    for (const auto& run : sourceText) {
        json converted = json::object();
        converted["content"] = run.value("content", "");
        converted["font"] = run.value("font", "");
        converted["font_size"] = run.value("font_size", 0.0);
        converted["font_color"] = run.value("font_color", "RGB(0, 0, 0)");
        converted["font_bold"] = run.value("font_bold", 0);
        converted["font_italic"] = run.value("font_italic", 0);
        converted["font_underline"] = run.value("font_underline", 0);
        converted["font_strikethrough"] = run.value("font_strikethrough", 0);
        converted["shadow"] = MakeLegacyTextShadow();
        textArray.push_back(std::move(converted));
    }
    return textArray;
}

std::string RgbStringFromColor(const ColorInfo& color) {
    char buffer[32];
    std::snprintf(
        buffer,
        sizeof(buffer),
        "RGB(%u, %u, %u)",
        static_cast<unsigned>(color.r),
        static_cast<unsigned>(color.g),
        static_cast<unsigned>(color.b)
    );
    return buffer;
}

json ConvertTableToLegacy(const json& source);
json ConvertElementsToLegacy(const std::vector<std::shared_ptr<BaseElement>>& elements);

json BuildFallbackShapeFromComponents(const std::shared_ptr<BaseElement>& element) {
    json shape = json::object();
    shape["type"] = element ? element->GetElementType() : "";
    shape["name"] = element ? element->name : "";
    shape["special_type"] = element ? element->specialType : "";
    shape["box"] = "";
    shape["rotation"] = 0.0;
    shape["hastext"] = 0;
    shape["text"] = json::array();
    shape["fill"] = MakeLegacyFill(json::object());
    shape["line"] = MakeLegacyLine(json::object());
    shape["shadow"] = MakeLegacyShadow(json::object());
    shape["start_x"] = 0.0;
    shape["start_y"] = 0.0;
    shape["end_x"] = 0.0;
    shape["end_y"] = 0.0;

    if (!element) {
        return shape;
    }

    auto position = element->GetComponent<PositionComponent>();
    auto lineCoordinates = element->GetComponent<LineCoordinatesComponent>();
    if (lineCoordinates && lineCoordinates->HasValidCoordinates()) {
        shape["start_x"] = lineCoordinates->startX;
        shape["start_y"] = lineCoordinates->startY;
        shape["end_x"] = lineCoordinates->endX;
        shape["end_y"] = lineCoordinates->endY;
    } else if (position) {
        const double x = position->bounds.x;
        const double y = position->bounds.y;
        const double w = position->bounds.width;
        const double h = position->bounds.height;

        char boxBuffer[128];
        std::snprintf(boxBuffer, sizeof(boxBuffer), "%.2f,%.2f,%.2f,%.2f", x, y, w, h);
        shape["box"] = boxBuffer;
        shape["rotation"] = position->bounds.rotation;
        shape["start_x"] = x;
        shape["start_y"] = y;
        shape["end_x"] = x + w;
        shape["end_y"] = y + h;
    }

    auto text = element->GetComponent<TextComponent>();
    if (text) {
        shape["hastext"] = text->hasText ? 1 : 0;
        json runs = json::array();

        for (const auto& para : text->paragraphs) {
            for (const auto& run : para.runs) {
                json converted = json::object();
                converted["content"] = run.text;
                converted["font"] = run.fontName;
                converted["font_size"] = run.fontSize;
                converted["font_color"] = RgbStringFromColor(run.fontColor);
                converted["font_bold"] = run.bold ? 1 : 0;
                converted["font_italic"] = run.italic ? 1 : 0;
                converted["font_underline"] = run.underline ? 1 : 0;
                converted["font_strikethrough"] = run.strikethrough ? 1 : 0;
                converted["shadow"] = MakeLegacyTextShadow();
                runs.push_back(std::move(converted));
            }
        }
        if (runs.empty() && text->hasText && !text->textContent.empty()) {
            json converted = json::object();
            converted["content"] = text->textContent;
            converted["font"] = text->fontName;
            converted["font_size"] = text->fontSize;
            converted["font_color"] = RgbStringFromColor(text->fontColor);
            converted["font_bold"] = 0;
            converted["font_italic"] = 0;
            converted["font_underline"] = 0;
            converted["font_strikethrough"] = 0;
            converted["shadow"] = MakeLegacyTextShadow();
            runs.push_back(std::move(converted));
        }
        shape["text"] = std::move(runs);
    }

    auto fill = element->GetComponent<FillComponent>();
    if (fill && fill->type != "none") {
        json fillSource = json::object();
        fillSource["color"] = RgbStringFromColor(fill->solidColor);
        fillSource["opacity"] = fill->transparency;
        shape["fill"] = MakeLegacyFill(fillSource);
    }

    auto line = element->GetComponent<LineComponent>();
    if (line) {
        json lineSource = json::object();
        lineSource["has_outline"] = line->hasLine ? 1 : 0;
        lineSource["color"] = RgbStringFromColor(line->lineColor);
        lineSource["width"] = line->lineWidth;
        lineSource["dash_style"] = line->dashStyle;
        lineSource["has_end_arrow"] = line->hasEndArrow ? 1 : 0;
        lineSource["transparency"] = line->transparency;
        shape["line"] = MakeLegacyLine(lineSource);
    }

    auto shadow = element->GetComponent<ShadowComponent>();
    if (shadow) {
        json shadowSource = json::object();
        shadowSource["has_shadow"] = shadow->hasShadow ? 1 : 0;
        shadowSource["color"] = "RGB(0, 0, 0)";
        shadowSource["opacity"] = 0.0;
        shape["shadow"] = MakeLegacyShadow(shadowSource);
    }

    auto table = element->GetComponent<TableComponent>();
    if (table && table->hasTable) {
        json tableSource = json::object();
        tableSource["rows"] = table->rows;
        tableSource["columns"] = table->columns;
        tableSource["style"] = table->style;
        tableSource["level"] = table->level;
        tableSource["has_header_row"] = table->hasHeaderRow;
        tableSource["header_row_index"] = table->headerRowIndex;
        tableSource["first_column_highlighted"] = table->firstColumnHighlighted;
        tableSource["last_column_highlighted"] = table->lastColumnHighlighted;
        tableSource["header_row_highlighted"] = table->headerRowHighlighted;
        tableSource["last_row_highlighted"] = table->lastRowHighlighted;
        tableSource["has_horizontal_banding"] = table->hasHorizontalBanding;
        tableSource["has_vertical_banding"] = table->hasVerticalBanding;

        json tableCells = json::array();
        for (const auto& row : table->cells) {
            json rowArray = json::array();
            for (const auto& cell : row) {
                json cellJson = json::object();
                cellJson["row"] = cell.row;
                cellJson["col"] = cell.col;
                cellJson["has_text"] = cell.hasText;
                cellJson["box"] = cell.box;
                cellJson["merged"] = cell.merged;
                cellJson["row_span"] = cell.rowSpan;
                cellJson["col_span"] = cell.colSpan;
                cellJson["text_align_horizontal"] = cell.textAlignHorizontal;
                cellJson["text_align_vertical"] = cell.textAlignVertical;
                cellJson["text_orientation"] = cell.textOrientation;
                cellJson["text_rotation"] = cell.textRotation;
                cellJson["padding_top"] = cell.paddingTop;
                cellJson["padding_right"] = cell.paddingRight;
                cellJson["padding_bottom"] = cell.paddingBottom;
                cellJson["padding_left"] = cell.paddingLeft;
                cellJson["is_header"] = cell.isHeader;
                cellJson["is_first_column"] = cell.isFirstColumn;

                json runs = json::array();
                for (const auto& run : cell.text) {
                    json runJson = json::object();
                    runJson["content"] = run.content;
                    runJson["font"] = run.font;
                    runJson["font_size"] = run.fontSize;
                    runJson["font_color"] = run.fontColor;
                    runJson["font_bold"] = run.fontBold;
                    runJson["font_italic"] = run.fontItalic;
                    runJson["font_underline"] = run.fontUnderline;
                    runJson["font_strikethrough"] = run.fontStrikethrough;
                    runs.push_back(std::move(runJson));
                }
                cellJson["text"] = std::move(runs);

                json fillJson = json::object();
                fillJson["color"] = cell.fill.color;
                fillJson["opacity"] = cell.fill.opacity;
                cellJson["fill"] = std::move(fillJson);

                json borderJson = json::object();
                borderJson["color"] = cell.border.color;
                borderJson["width"] = cell.border.width;
                cellJson["border"] = std::move(borderJson);

                rowArray.push_back(std::move(cellJson));
            }
            tableCells.push_back(std::move(rowArray));
        }
        tableSource["cells"] = std::move(tableCells);
        shape["table"] = ConvertTableToLegacy(tableSource);
    }

    auto group = std::dynamic_pointer_cast<GroupElement>(element);
    if (group) {
        shape["children"] = ConvertElementsToLegacy(group->GetChildren());
    }

    ApplyLegacyShapeNormalization(shape);
    return shape;
}

json ConvertShapeToLegacy(const json& source) {
    json shape = json::object();
    shape["type"] = source.value("type", "");
    shape["name"] = source.value("name", "");
    shape["special_type"] = source.value("special_type", "");
    shape["box"] = source.value("box", "");
    shape["rotation"] = source.value("rotation", 0.0);
    shape["hastext"] = source.value("hastext", 0);
    shape["text"] = MakeLegacyText(source.value("text", json::array()));
    shape["fill"] = MakeLegacyFill(source.value("fill", json::object()));
    shape["line"] = MakeLegacyLine(source.value("line", json::object()));
    shape["shadow"] = MakeLegacyShadow(source.value("shadow", json::object()));

    double x = 0.0;
    double y = 0.0;
    double w = 0.0;
    double h = 0.0;
    if (ParseBox(shape["box"].get<std::string>(), x, y, w, h)) {
        shape["start_x"] = source.value("start_x", x);
        shape["start_y"] = source.value("start_y", y);
        shape["end_x"] = source.value("end_x", x + w);
        shape["end_y"] = source.value("end_y", y + h);
    } else {
        shape["start_x"] = source.value("start_x", 0.0);
        shape["start_y"] = source.value("start_y", 0.0);
        shape["end_x"] = source.value("end_x", 0.0);
        shape["end_y"] = source.value("end_y", 0.0);
    }

    if (source.contains("table") && source["table"].is_object()) {
        shape["table"] = ConvertTableToLegacy(source["table"]);
    }

    if (source.contains("children") && source["children"].is_array()) {
        json children = json::array();
        for (const auto& child : source["children"]) {
            json convertedChild = ConvertShapeToLegacy(child);
            if (!ShouldFilterLegacyZeroShape(convertedChild)) {
                children.push_back(std::move(convertedChild));
            }
        }
        shape["children"] = std::move(children);
    }

    ApplyLegacyShapeNormalization(shape);
    return shape;
}

json ConvertCellToLegacy(const json& source) {
    json cell = json::object();
    cell["row"] = source.value("row", 0);
    cell["col"] = source.value("col", 0);
    cell["text"] = MakeLegacyText(source.value("text", json::array()));
    cell["hastext"] = source.value("hastext", source.value("has_text", 0));

    json fill = source.value("fill", json::object());
    json convertedFill = json::object();
    convertedFill["color"] = fill.value("color", "");
    convertedFill["opacity"] = fill.value("opacity", 0.0);
    cell["fill"] = std::move(convertedFill);

    json border = source.value("border", json::object());
    json convertedBorder = json::object();
    convertedBorder["color"] = border.value("color", "");
    convertedBorder["width"] = border.value("width", 0.0);
    cell["border"] = std::move(convertedBorder);

    cell["box"] = source.value("box", "");
    cell["merged"] = source.value("merged", 0);
    cell["rowspan"] = source.value("rowspan", source.value("row_span", 1));
    cell["colspan"] = source.value("colspan", source.value("col_span", 1));
    cell["text_align_horizontal"] = source.value("text_align_horizontal", "left");
    cell["text_align_vertical"] = source.value("text_align_vertical", "middle");
    cell["text_orientation"] = source.value("text_orientation", "horizontal");
    cell["text_rotation"] = source.value("text_rotation", 0.0);
    cell["padding_top"] = source.value("padding_top", 0.0);
    cell["padding_right"] = source.value("padding_right", 0.0);
    cell["padding_bottom"] = source.value("padding_bottom", 0.0);
    cell["padding_left"] = source.value("padding_left", 0.0);
    cell["is_header"] = source.value("is_header", 0);
    cell["is_first_column"] = source.value("is_first_column", 0);
    return cell;
}

json ConvertTableToLegacy(const json& source) {
    json table = json::object();
    table["rows"] = source.value("rows", 0);
    table["columns"] = source.value("columns", 0);

    json convertedCells = json::array();
    if (source.contains("cells") && source["cells"].is_array()) {
        for (const auto& row : source["cells"]) {
            json convertedRow = json::array();
            if (row.is_array()) {
                for (const auto& cell : row) {
                    convertedRow.push_back(ConvertCellToLegacy(cell));
                }
            }
            convertedCells.push_back(std::move(convertedRow));
        }
    }
    table["cells"] = std::move(convertedCells);

    table["style"] = source.value("style", "");
    table["level"] = source.value("level", 0);
    table["has_header_row"] = source.value("has_header_row", 0);
    table["header_row_index"] = source.value("header_row_index", -1);
    table["first_column_highlighted"] = source.value("first_column_highlighted", 0);
    table["last_column_highlighted"] = source.value("last_column_highlighted", 0);
    table["header_row_highlighted"] = source.value("header_row_highlighted", 0);
    table["last_row_highlighted"] = source.value("last_row_highlighted", 0);
    table["has_horizontal_banding"] = source.value("has_horizontal_banding", 0);
    table["has_vertical_banding"] = source.value("has_vertical_banding", 0);
    table["applied_style"] = source.value("applied_style", source.value("style", ""));
    return table;
}

json ConvertElementsToLegacy(const std::vector<std::shared_ptr<BaseElement>>& elements) {
    json result = json::array();
    for (const auto& element : elements) {
        if (!element) {
            continue;
        }
        try {
            const std::string rawJson = element->ToJson();
            const std::string safeJson = SanitizeRawJson(rawJson);
            const json parsed = json::parse(safeJson);
            json converted = ConvertShapeToLegacy(parsed);
            if (!ShouldFilterLegacyZeroShape(converted)) {
                result.push_back(std::move(converted));
            }
        } catch (...) {
            json fallback = BuildFallbackShapeFromComponents(element);
            if (!ShouldFilterLegacyZeroShape(fallback)) {
                result.push_back(std::move(fallback));
            }
        }
    }
    return result;
}

void ApplyTitleDetectionRecursive(
    const std::vector<std::shared_ptr<BaseElement>>& elements,
    const TitleDetectionConfig& config
) {
    for (const auto& element : elements) {
        if (!element) {
            continue;
        }
        TitleDetector::DetectTitle(element, &config);
        auto group = std::dynamic_pointer_cast<GroupElement>(element);
        if (group) {
            ApplyTitleDetectionRecursive(group->GetChildren(), config);
        }
    }
}

struct TitleCandidate {
    std::string text;
    std::string shapeName;
    int shapeIndex = -1;
    int level = 0;
};

struct TitleRefreshTrace {
    std::string titleSource = "empty";
    std::string subTitleSource = "empty";
    std::string secondTitleSource = "empty";
    bool hasLevel1 = false;
    bool hasLevel2 = false;
    int fallbackCount = 0;
};

void CollectTitleCandidates(
    const std::vector<std::shared_ptr<BaseElement>>& elements,
    int& runningIndex,
    TitleCandidate& level1,
    TitleCandidate& level2,
    std::vector<TitleCandidate>& fallbacks
) {
    for (const auto& element : elements) {
        if (!element) {
            continue;
        }
        const int currentIndex = runningIndex++;

        auto text = element->GetComponent<TextComponent>();
        if (text && text->hasText) {
            const std::string content = TrimCopy(text->textContent);
            if (!content.empty()) {
                if (element->titleDetection.level == 1 && level1.shapeIndex < 0) {
                    level1 = {content, element->name, currentIndex, 1};
                } else if (element->titleDetection.level == 2 && level2.shapeIndex < 0) {
                    level2 = {content, element->name, currentIndex, 2};
                }
                fallbacks.push_back({content, element->name, currentIndex, element->titleDetection.level});
            }
        }

        auto group = std::dynamic_pointer_cast<GroupElement>(element);
        if (group) {
            CollectTitleCandidates(group->GetChildren(), runningIndex, level1, level2, fallbacks);
        }
    }
}

TitleRefreshTrace RefreshSlideTitles(
    SlideInfo& slide,
    const CompatibilityOptions& options
) {
    TitleCandidate level1;
    TitleCandidate level2;
    std::vector<TitleCandidate> fallbacks;
    int runningIndex = 0;
    CollectTitleCandidates(slide.elements, runningIndex, level1, level2, fallbacks);
    TitleRefreshTrace trace;
    trace.hasLevel1 = (level1.shapeIndex >= 0);
    trace.hasLevel2 = (level2.shapeIndex >= 0);
    trace.fallbackCount = static_cast<int>(fallbacks.size());

    if (level1.shapeIndex >= 0) {
        slide.title = level1.text;
        slide.titleShapeIndex = level1.shapeIndex;
        slide.titleShapeName = level1.shapeName;
        slide.titleLevel = 1;
        trace.titleSource = "detected_level1";
    } else if (options.enableTitleFallback && !fallbacks.empty() && slide.title.empty()) {
        slide.title = fallbacks.front().text;
        slide.titleShapeIndex = fallbacks.front().shapeIndex;
        slide.titleShapeName = fallbacks.front().shapeName;
        slide.titleLevel = fallbacks.front().level;
        trace.titleSource = "fallback_text";
    } else if (!slide.title.empty()) {
        trace.titleSource = "preserved_existing";
    }

    if (level2.shapeIndex >= 0) {
        slide.subTitle = level2.text;
        slide.secondTitle = RemoveWhitespace(level2.text);
        trace.subTitleSource = "detected_level2";
        trace.secondTitleSource = "detected_level2";
    } else if (options.enableTitleFallback && slide.subTitle.empty() && fallbacks.size() > 1) {
        slide.subTitle = fallbacks[1].text;
        trace.subTitleSource = "fallback_text";
    } else if (!slide.subTitle.empty()) {
        trace.subTitleSource = "preserved_existing";
    }

    if (trace.secondTitleSource == "empty" && !slide.secondTitle.empty()) {
        trace.secondTitleSource = "preserved_existing";
    }

    return trace;
}

json BuildLegacySlideJson(const SlideInfo& slide) {
    json output = json::object();
    output["page_number"] = slide.slideNumber;
    output["title"] = slide.title;
    output["sub_title"] = slide.subTitle;
    output["second_title"] = slide.secondTitle;
    output["design_index"] = slide.designIndex;
    output["master_index"] = slide.masterIndex;
    output["layout_index"] = slide.layoutIndex;
    output["layout_name"] = slide.layoutName;
    output["title_shape_index"] = slide.titleShapeIndex;
    output["title_shape_name"] = slide.titleShapeName;
    output["title_level"] = slide.titleLevel;
    output["shapes"] = ConvertElementsToLegacy(slide.elements);
    return output;
}

json BuildLegacyMasterEntry(
    int pageNumber,
    const std::string& title,
    const std::vector<std::shared_ptr<BaseElement>>& shapes
) {
    json entry = json::object();
    entry["page_number"] = pageNumber;
    entry["title"] = title;
    entry["sub_title"] = "";
    entry["design_index"] = 0;
    entry["master_index"] = 0;
    entry["layout_index"] = 0;
    entry["layout_name"] = "";
    entry["title_shape_index"] = -1;
    entry["title_shape_name"] = "";
    entry["title_level"] = 0;
    entry["shapes"] = ConvertElementsToLegacy(shapes);
    return entry;
}

} // namespace

std::string LegacyJsonConverter::ConvertToLegacyJson(
    PresentationInfo& info,
    const CompatibilityOptions& options
) {
    TitleConfigManager::Instance().EnsureLoaded(options.titleYamlPath, options.titleConfigVersion);
    const TitleDetectionConfig& activeConfig = TitleConfigManager::Instance().CurrentConfig();

    for (auto& slide : info.slides) {
        if (!slide) {
            continue;
        }
        ApplyTitleDetectionRecursive(slide->elements, activeConfig);
        const TitleRefreshTrace trace = RefreshSlideTitles(*slide, options);
        if (options.enableTitleDiagnostics) {
            Logger::Log(
                LogLevel::Info,
                LogLayer::Core,
                ProcessNode::Step,
                "LegacyJsonConverter",
                "ConvertToLegacyJson",
                "slide=" + std::to_string(slide->slideNumber) +
                    ", title_source=" + trace.titleSource +
                    ", subtitle_source=" + trace.subTitleSource +
                    ", second_title_source=" + trace.secondTitleSource +
                    ", has_level1=" + (trace.hasLevel1 ? "1" : "0") +
                    ", has_level2=" + (trace.hasLevel2 ? "1" : "0") +
                    ", fallback_count=" + std::to_string(trace.fallbackCount) +
                    ", title_level=" + std::to_string(slide->titleLevel) +
                    ", title_shape_index=" + std::to_string(slide->titleShapeIndex)
            );
        }
    }

    json result = json::object();
    if (!info.error.empty()) {
        result["error"] = info.error;
    }

    json masterSlides = json::array();
    for (size_t i = 0; i < info.masterSlides.size(); ++i) {
        const auto& master = info.masterSlides[i];
        masterSlides.push_back(
            BuildLegacyMasterEntry(static_cast<int>(i) + 1, "幻灯片母版", master.shapes)
        );
        for (size_t j = 0; j < master.layouts.size(); ++j) {
            masterSlides.push_back(
                BuildLegacyMasterEntry(
                    static_cast<int>(j) + 1,
                    "布局母版 (母版 " + std::to_string(static_cast<int>(i) + 1) + ")",
                    master.layouts[j].shapes
                )
            );
        }
    }
    result["master_slides"] = std::move(masterSlides);

    json contentSlides = json::array();
    for (const auto& slide : info.slides) {
        if (!slide) {
            continue;
        }
        contentSlides.push_back(BuildLegacySlideJson(*slide));
    }
    result["content_slides"] = std::move(contentSlides);

    return result.dump(2);
}

} // namespace OfficeHelper

