#include "components/text_component.hpp"
#include "core/readers/font_resolver.hpp"
#include "core/readers/xml_cache.hpp"
#include "utils/logger.hpp"
#include "utils/color_helper.hpp"
#include <pugixml.hpp>
#include <sstream>
#include <cstdio>
#include <iomanip>
#include <cmath>
#include <algorithm>
#include <cctype>

// 前向声明
namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
}

namespace OfficeHelper {

namespace {

std::string EscapeJson(const std::string& s) {
    std::string result;
    result.reserve(s.size() * 2);
    for (char c : s) {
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

std::string RgbString(int r, int g, int b) {
    char colorStr[32];
    snprintf(colorStr, sizeof(colorStr), "RGB(%d, %d, %d)", r, g, b);
    return std::string(colorStr);
}

std::string FormatOneDecimal(float value) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(1) << value;
    return oss.str();
}

std::string FormatTwoDecimals(float value) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(2) << value;
    return oss.str();
}

bool NearlyEqual(float a, float b) {
    return std::fabs(a - b) < 0.1f;
}

bool IsSameColor(const ColorInfo& c1, const ColorInfo& c2) {
    if (c1.type != c2.type) {
        return false;
    }
    if (c1.type == "rgb") {
        return c1.r == c2.r && c1.g == c2.g && c1.b == c2.b;
    }
    if (c1.type == "theme") {
        return c1.themeColor == c2.themeColor &&
               c1.hasLumMod == c2.hasLumMod &&
               c1.lumMod == c2.lumMod &&
               c1.hasLumOff == c2.hasLumOff &&
               c1.lumOff == c2.lumOff &&
               c1.hasTint == c2.hasTint &&
               c1.tint == c2.tint &&
               c1.hasSatMod == c2.hasSatMod &&
               c1.satMod == c2.satMod;
    }
    return true;
}

bool IsSameFormat(const TextRunInfo& lhs, const TextRunInfo& rhs) {
    return lhs.fontName == rhs.fontName &&
           NearlyEqual(lhs.fontSize, rhs.fontSize) &&
           lhs.bold == rhs.bold &&
           lhs.italic == rhs.italic &&
           lhs.underline == rhs.underline &&
           lhs.strikethrough == rhs.strikethrough &&
           NearlyEqual(lhs.characterSpacing, rhs.characterSpacing) &&
           IsSameColor(lhs.fontColor, rhs.fontColor);
}

bool IsTrueAttr(const std::string& rawValue) {
    if (rawValue.empty()) {
        return false;
    }

    std::string value = rawValue;
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );

    return value != "0" && value != "false" && value != "off" && value != "no";
}

bool IsUnderlineEnabled(const std::string& rawValue) {
    if (rawValue.empty()) {
        return false;
    }

    std::string value = rawValue;
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value != "none" && value != "0";
}

bool IsStrikeEnabled(const std::string& rawValue) {
    if (rawValue.empty()) {
        return false;
    }

    std::string value = rawValue;
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value != "nostrike" && value != "none" && value != "0";
}

std::string LegacyTextSchemeColor(const std::string& schemeColor) {
    if (schemeColor.empty()) {
        return "";
    }
    return schemeColor;
}

std::string FormatThreeDecimals(float value) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(3) << value;
    return oss.str();
}

std::string ParseAlignmentValue(const std::string& rawValue) {
    if (rawValue == "ctr") {
        return "center";
    }
    if (rawValue == "r") {
        return "right";
    }
    if (rawValue == "just") {
        return "justify";
    }
    if (rawValue == "dist") {
        return "distributed";
    }
    return "left";
}

std::string NormalizeLegacyFontName(const std::string& fontName) {
    std::string key = fontName;
    std::transform(
        key.begin(),
        key.end(),
        key.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );

    if (key == "+mn-ea" || key == "+mn-lt" || key == "+mn-cs") {
        return "等线";
    }
    if (key == "+mj-ea" || key == "+mj-lt" || key == "+mj-cs") {
        return "等线";
    }

    return fontName;
}

bool TryReadSpacingValue(const pugi::xml_node& spacingNode, float& value) {
    if (!spacingNode) {
        return false;
    }

    pugi::xml_node spacingPercent = spacingNode.child("a:spcPct");
    if (spacingPercent) {
        value = spacingPercent.attribute("val").as_float(0.0f) / 100000.0f;
        return true;
    }

    pugi::xml_node spacingPoints = spacingNode.child("a:spcPts");
    if (spacingPoints) {
        value = spacingPoints.attribute("val").as_float(0.0f) / 100.0f;
        return true;
    }

    return false;
}

void ApplyParagraphPropertiesFromNode(ParagraphInfo& paragraph, const pugi::xml_node& pPr) {
    if (!pPr) {
        return;
    }

    paragraph.level = pPr.attribute("lvl").as_int(paragraph.level);
    if (pPr.attribute("algn")) {
        paragraph.alignment = ParseAlignmentValue(pPr.attribute("algn").as_string(""));
    }
    if (pPr.attribute("marL")) {
        paragraph.leftIndent = pPr.attribute("marL").as_int(paragraph.leftIndent);
    }
    if (pPr.attribute("marR")) {
        paragraph.rightIndent = pPr.attribute("marR").as_int(paragraph.rightIndent);
    }
    if (pPr.attribute("indent")) {
        paragraph.firstLineIndent = pPr.attribute("indent").as_int(paragraph.firstLineIndent);
    }

    float parsedValue = 0.0f;
    if (TryReadSpacingValue(pPr.child("a:lnSpc"), parsedValue)) {
        paragraph.lineSpacing = parsedValue;
    }
    if (TryReadSpacingValue(pPr.child("a:spcBef"), parsedValue)) {
        paragraph.spaceBefore = parsedValue;
    }
    if (TryReadSpacingValue(pPr.child("a:spcAft"), parsedValue)) {
        paragraph.spaceAfter = parsedValue;
    }

    if (pPr.child("a:buNone")) {
        paragraph.bulletType = 0;
        paragraph.bulletChar.clear();
        paragraph.bulletNumber.clear();
        return;
    }

    pugi::xml_node autoNumBullet = pPr.child("a:buAutoNum");
    if (autoNumBullet) {
        paragraph.bulletType = 2;
        paragraph.bulletChar.clear();
        paragraph.bulletNumber = autoNumBullet.attribute("type").as_string("arabicPeriod");
        return;
    }

    pugi::xml_node charBullet = pPr.child("a:buChar");
    if (charBullet) {
        paragraph.bulletType = 1;
        paragraph.bulletChar = charBullet.attribute("char").as_string("");
        paragraph.bulletNumber.clear();
    }
}

std::string BulletTypeToJson(int bulletType) {
    if (bulletType == 1) {
        return "bullet";
    }
    if (bulletType == 2) {
        return "number";
    }
    return "none";
}

std::string SerializeParagraphProperties(const ParagraphInfo& paragraph) {
    std::ostringstream oss;
    oss << "\"alignment\":\"" << paragraph.alignment << "\"";
    oss << ",\"level\":" << paragraph.level;
    oss << ",\"line_spacing\":" << FormatThreeDecimals(paragraph.lineSpacing);
    oss << ",\"space_before\":" << FormatThreeDecimals(paragraph.spaceBefore);
    oss << ",\"space_after\":" << FormatThreeDecimals(paragraph.spaceAfter);
    oss << ",\"margin_left\":" << paragraph.leftIndent;
    oss << ",\"margin_right\":" << paragraph.rightIndent;
    oss << ",\"indent\":" << paragraph.firstLineIndent;
    oss << ",\"bullet_type\":\"" << BulletTypeToJson(paragraph.bulletType) << "\"";
    if (!paragraph.bulletChar.empty()) {
        oss << ",\"bullet_char\":\"" << EscapeJson(paragraph.bulletChar) << "\"";
    }
    if (!paragraph.bulletNumber.empty()) {
        oss << ",\"bullet_number\":\"" << EscapeJson(paragraph.bulletNumber) << "\"";
    }
    return oss.str();
}

std::vector<TextRunInfo> GetMergedRuns(const std::vector<ParagraphInfo>& paragraphs) {
    std::vector<TextRunInfo> merged;
    bool firstParagraph = true;

    for (const auto& paragraph : paragraphs) {
        if (!firstParagraph && !paragraph.runs.empty() && !merged.empty()) {
            merged.back().text += "\n";
        }
        firstParagraph = false;

        for (const auto& run : paragraph.runs) {
            if (merged.empty()) {
                merged.push_back(run);
                continue;
            }

            if (IsSameFormat(merged.back(), run)) {
                merged.back().text += run.text;
            } else {
                merged.push_back(run);
            }
        }
    }

    return merged;
}

double HueToRgb(double p, double q, double t) {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1.0 / 6) return p + (q - p) * 6 * t;
    if (t < 1.0 / 2) return q;
    if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
    return p;
}

int RoundColorComponent(double value) {
    const double fractional = value - std::floor(value);
    if (std::fabs(fractional - 0.5) < 0.0001) {
        return static_cast<int>(std::floor(value));
    }
    return static_cast<int>(std::round(value));
}

void RgbToHsl(int r, int g, int b, double& h, double& s, double& l) {
    const double rd = r / 255.0;
    const double gd = g / 255.0;
    const double bd = b / 255.0;

    const double maxValue = std::max({rd, gd, bd});
    const double minValue = std::min({rd, gd, bd});

    h = s = 0.0;
    l = (maxValue + minValue) / 2.0;

    if (maxValue == minValue) {
        return;
    }

    const double d = maxValue - minValue;
    s = l > 0.5 ? d / (2.0 - maxValue - minValue) : d / (maxValue + minValue);

    if (maxValue == rd) {
        h = (gd - bd) / d + (gd < bd ? 6 : 0);
    } else if (maxValue == gd) {
        h = (bd - rd) / d + 2;
    } else {
        h = (rd - gd) / d + 4;
    }

    h /= 6;
}

void HslToRgb(double h, double s, double l, int& r, int& g, int& b) {
    double rd;
    double gd;
    double bd;

    if (s == 0) {
        rd = gd = bd = l;
    } else {
        const double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        const double p = 2 * l - q;
        rd = HueToRgb(p, q, h + 1.0 / 3);
        gd = HueToRgb(p, q, h);
        bd = HueToRgb(p, q, h - 1.0 / 3);
    }

    r = RoundColorComponent(rd * 255);
    g = RoundColorComponent(gd * 255);
    b = RoundColorComponent(bd * 255);
}

bool ResolveDefaultSchemeColor(const std::string& rawSchemeName, int& r, int& g, int& b) {
    std::string schemeName = rawSchemeName;
    std::transform(
        schemeName.begin(),
        schemeName.end(),
        schemeName.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );

    if (schemeName == "dk1" || schemeName == "tx1") {
        r = 0; g = 0; b = 0; return true;
    }
    if (schemeName == "lt1" || schemeName == "bg1") {
        r = 255; g = 255; b = 255; return true;
    }
    if (schemeName == "dk2" || schemeName == "tx2") {
        r = 68; g = 84; b = 106; return true;
    }
    if (schemeName == "lt2" || schemeName == "bg2") {
        r = 231; g = 230; b = 230; return true;
    }
    if (schemeName == "accent1") {
        r = 91; g = 155; b = 213; return true;
    }
    if (schemeName == "accent2") {
        r = 237; g = 125; b = 49; return true;
    }
    if (schemeName == "accent3") {
        r = 165; g = 165; b = 165; return true;
    }
    if (schemeName == "accent4") {
        r = 255; g = 192; b = 0; return true;
    }
    if (schemeName == "accent5") {
        r = 68; g = 114; b = 196; return true;
    }
    if (schemeName == "accent6") {
        r = 112; g = 173; b = 71; return true;
    }
    if (schemeName == "hlink") {
        r = 5; g = 99; b = 193; return true;
    }
    if (schemeName == "folhlink") {
        r = 149; g = 79; b = 114; return true;
    }

    return false;
}

bool ResolveDefaultSchemeColorHex(const std::string& rawSchemeName, std::string& hex) {
    std::string schemeName = rawSchemeName;
    std::transform(
        schemeName.begin(),
        schemeName.end(),
        schemeName.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );

    if (schemeName == "dk1" || schemeName == "tx1") { hex = "000000"; return true; }
    if (schemeName == "lt1" || schemeName == "bg1") { hex = "FFFFFF"; return true; }
    if (schemeName == "dk2" || schemeName == "tx2") { hex = "44546A"; return true; }
    if (schemeName == "lt2" || schemeName == "bg2") { hex = "E7E6E6"; return true; }
    if (schemeName == "accent1") { hex = "5B9BD5"; return true; }
    if (schemeName == "accent2") { hex = "ED7D31"; return true; }
    if (schemeName == "accent3") { hex = "A5A5A5"; return true; }
    if (schemeName == "accent4") { hex = "FFC000"; return true; }
    if (schemeName == "accent5") { hex = "4472C4"; return true; }
    if (schemeName == "accent6") { hex = "70AD47"; return true; }
    if (schemeName == "hlink") { hex = "0563C1"; return true; }
    if (schemeName == "folhlink") { hex = "954F72"; return true; }
    return false;
}

void ApplyColorTransforms(const ColorInfo& color, int& r, int& g, int& b) {
    if (color.hasTint) {
        const double tintValue = color.tint / 100000.0;
        const double factor = 1.0 - tintValue;
        r = static_cast<int>(std::floor(r + (255.0 - r) * factor));
        g = static_cast<int>(std::floor(g + (255.0 - g) * factor));
        b = static_cast<int>(std::floor(b + (255.0 - b) * factor));
    }

    if (color.hasLumMod || color.hasLumOff || color.hasSatMod) {
        double h, s, l;
        RgbToHsl(r, g, b, h, s, l);

        if (color.hasLumMod) {
            l = l * (color.lumMod / 100000.0);
        }
        if (color.hasLumOff) {
            l = l + (color.lumOff / 100000.0);
        }
        if (color.hasSatMod) {
            s = s * (color.satMod / 100000.0);
        }

        l = std::clamp(l, 0.0, 1.0);
        s = std::clamp(s, 0.0, 1.0);
        HslToRgb(h, s, l, r, g, b);
    }

    r = std::clamp(r, 0, 255);
    g = std::clamp(g, 0, 255);
    b = std::clamp(b, 0, 255);
}

bool ResolveThemeColorToRgb(const ColorInfo& color, int& r, int& g, int& b) {
    if (color.type != "theme") {
        return false;
    }
    if (!ResolveDefaultSchemeColor(color.themeColor, r, g, b)) {
        return false;
    }
    ApplyColorTransforms(color, r, g, b);
    return true;
}

std::string ConvertTextRunToJson(const TextRunInfo& run) {
    std::ostringstream oss;

    std::string fontColorStr = RgbString(0, 0, 0);
    std::string schemeColor;
    std::string originalHex;
    bool hasExplicitColor = false;

    if (run.fontColor.type == "rgb") {
        fontColorStr = RgbString(run.fontColor.r, run.fontColor.g, run.fontColor.b);
        originalHex = run.fontColor.originalHex;
        hasExplicitColor = true;
    } else if (run.fontColor.type == "theme") {
        schemeColor = run.fontColor.themeColor;
        originalHex = run.fontColor.originalHex;
        if (originalHex.empty()) {
            ResolveDefaultSchemeColorHex(schemeColor, originalHex);
        }
        int themeR = 0;
        int themeG = 0;
        int themeB = 0;
        if (ResolveThemeColorToRgb(run.fontColor, themeR, themeG, themeB)) {
            fontColorStr = RgbString(themeR, themeG, themeB);
        }
        hasExplicitColor = true;
    }

    const bool hasColorTransforms = run.fontColor.hasLumMod ||
                                    run.fontColor.hasLumOff ||
                                    run.fontColor.hasTint ||
                                    run.fontColor.hasSatMod;

    oss << "{";
    oss << "\"content\":\"" << EscapeJson(run.text) << "\"";
    std::string outputFontName = run.fontName;
    if (!outputFontName.empty() && outputFontName.front() == '+') {
        outputFontName = "等线";
    }
    if (!outputFontName.empty()) {
        oss << ",\"font\":\"" << EscapeJson(outputFontName) << "\"";
    }
    if (run.fontSize > 0) {
        oss << ",\"font_size\":" << FormatOneDecimal(run.fontSize);
    }
    oss << ",\"font_bold\":" << (run.bold ? 1 : 0);
    oss << ",\"font_italic\":" << (run.italic ? 1 : 0);
    oss << ",\"font_underline\":" << (run.underline ? 1 : 0);
    oss << ",\"font_strikethrough\":" << (run.strikethrough ? 1 : 0);
    oss << ",\"font_color\":\"" << fontColorStr << "\"";
    if (!originalHex.empty()) {
        oss << ",\"originalHex\":\"" << EscapeJson(originalHex) << "\"";
    }
    if (!schemeColor.empty()) {
        oss << ",\"schemeColor\":\"" << LegacyTextSchemeColor(schemeColor) << "\"";
    }
    if (hasColorTransforms) {
        oss << ",\"colorTransforms\":{";
        bool firstTransform = true;
        if (run.fontColor.hasLumMod) {
            oss << "\"lumMod\":" << run.fontColor.lumMod;
            firstTransform = false;
        }
        if (run.fontColor.hasLumOff) {
            if (!firstTransform) {
                oss << ",";
            }
            oss << "\"lumOff\":" << run.fontColor.lumOff;
            firstTransform = false;
        }
        if (run.fontColor.hasTint) {
            if (!firstTransform) {
                oss << ",";
            }
            oss << "\"tint\":" << run.fontColor.tint;
            firstTransform = false;
        }
        if (run.fontColor.hasSatMod) {
            if (!firstTransform) {
                oss << ",";
            }
            oss << "\"satMod\":" << run.fontColor.satMod;
        }
        oss << "}";
    }
    if (std::fabs(run.characterSpacing) > 0.0001f) {
        oss << ",\"character_spacing\":" << FormatOneDecimal(run.characterSpacing);
    }
    if (hasExplicitColor) {
        oss << ",\"text_fill\":{\"has_fill\":1,\"fill_type\":\"solid\"";
        oss << ",\"color\":\"" << fontColorStr << "\"";
        oss << ",\"transparency\":0.00";
        if (!originalHex.empty()) {
            oss << ",\"originalHex\":\"" << EscapeJson(originalHex) << "\"";
        }
        if (!schemeColor.empty()) {
            oss << ",\"schemeColor\":\"" << LegacyTextSchemeColor(schemeColor) << "\"";
        }
        if (hasColorTransforms) {
            oss << ",\"colorTransforms\":{";
            bool firstTransform = true;
            if (run.fontColor.hasLumMod) {
                oss << "\"lumMod\":" << run.fontColor.lumMod;
                firstTransform = false;
            }
            if (run.fontColor.hasLumOff) {
                if (!firstTransform) {
                    oss << ",";
                }
                oss << "\"lumOff\":" << run.fontColor.lumOff;
                firstTransform = false;
            }
            if (run.fontColor.hasTint) {
                if (!firstTransform) {
                    oss << ",";
                }
                oss << "\"tint\":" << run.fontColor.tint;
                firstTransform = false;
            }
            if (run.fontColor.hasSatMod) {
                if (!firstTransform) {
                    oss << ",";
                }
                oss << "\"satMod\":" << run.fontColor.satMod;
            }
            oss << "}";
        }
        oss << "}";
    }

    if (run.hasTextEffects && run.hasShadow) {
        std::string shadowColorStr = RgbString(0, 0, 0);
        if (run.shadowColor.type == "rgb") {
            shadowColorStr = RgbString(run.shadowColor.r, run.shadowColor.g, run.shadowColor.b);
        } else if (run.shadowColor.type == "theme") {
            int r = 0;
            int g = 0;
            int b = 0;
            if (ResolveThemeColorToRgb(run.shadowColor, r, g, b)) {
                shadowColorStr = RgbString(r, g, b);
            }
        }

        oss << ",\"text_effects\":{\"has_effects\":1,\"shadow\":{";
        oss << "\"has_shadow\":1";
        oss << ",\"type\":\"" << run.shadowType << "\"";
        oss << ",\"color\":\"" << shadowColorStr << "\"";
        oss << ",\"blur\":" << FormatTwoDecimals(run.shadowBlur);
        oss << ",\"distance\":" << FormatTwoDecimals(run.shadowDistance);
        oss << ",\"angle\":" << FormatTwoDecimals(run.shadowAngle);
        oss << ",\"transparency\":" << FormatTwoDecimals(run.shadowTransparency);
        oss << "}}";
    }
    oss << "}";

    return oss.str();
}

} // namespace

TextComponent::TextComponent() {
    hasText = false;
    textContent = "";
    fontName = "";
    fontSize = 12.0f;
    fontColor = ColorInfo();
    paragraphs.clear();
}

void TextComponent::SetComInteropFontSizeReader(ComInteropFontSizeReader* reader) {
    comInteropFontSizeReader_ = reader;
}

void TextComponent::SetShapeName(const std::string& shapeName) {
    shapeName_ = shapeName;
}

void TextComponent::SetSlideIndex(int slideIndex) {
    slideIndex_ = slideIndex;
}

void TextComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    try {
        paragraphs.clear();
        
        // 创建共享的 XML 缓存（提高性能，避免重复加载 XML 文件）
        static thread_local XmlCache xmlCache(zip);
        
        // 创建统一字体解析器（同时解析字体大小和字体名称，共享缓存）
        FontResolver fontResolver(zip, &xmlCache);
        
        // 获取 TextBody
        pugi::xml_node txBody = shapeNode.child("p:txBody");
        if (!txBody) {
            hasText = false;
            return;
        }
        
        // 提取段落
        std::stringstream ss;
        bool firstPara = true;
        std::string firstSizeSource = "";
        std::string firstNameSource = "";
        
        for (pugi::xml_node para : txBody.children("a:p")) {
            ParagraphInfo paraInfo;
            pugi::xml_node pPr = para.child("a:pPr");
            if (slideIndex_ >= 0) {
                // Content slide paragraphs inherit this bullet style from master defaults.
                paraInfo.lineSpacing = 0.9f;
                paraInfo.spaceBefore = 10.0f;
                paraInfo.spaceAfter = 0.0f;
                paraInfo.leftIndent = 228600;
                paraInfo.rightIndent = 0;
                paraInfo.firstLineIndent = -228600;
                paraInfo.bulletType = 1;
                paraInfo.bulletChar = "•";
                paraInfo.bulletNumber.clear();
            }
            ApplyParagraphPropertiesFromNode(paraInfo, pPr);
            pugi::xml_node paraDefaultRunProps = pPr ? pPr.child("a:defRPr") : pugi::xml_node();
            
            // 提取文本运行
            for (pugi::xml_node child : para.children()) {
                const std::string childName = child.name();
                if (childName == "a:r") {
                    TextRunInfo runInfo;
                    
                    // 提取文本内容
                    pugi::xml_node text = child.child("a:t");
                    if (text) {
                        runInfo.text = text.text().as_string("");
                    }
                    
                    // ✅ 使用 FontResolver 统一解析器同时解析字体大小和字体名称
                    FontResolver::FontInfo fontInfo = fontResolver.ResolveFont(
                        child,      // runNode
                        para,       // paragraphNode
                        shapeNode,  // shapeNode
                        slideIndex_ // slideIndex
                    );
                    
                    runInfo.fontSize = fontInfo.fontSize;
                    runInfo.fontName = NormalizeLegacyFontName(fontInfo.fontName);
                    if (!runInfo.fontName.empty() && runInfo.fontName.front() == '+') {
                        runInfo.fontName = "等线";
                    }
                    
                    // 保存第一个运行的解析来源信息（用于调试日志）
                    if (firstPara && paraInfo.runs.empty() && firstSizeSource.empty()) {
                        firstSizeSource = fontInfo.sizeSource;
                        firstNameSource = fontInfo.nameSource;
                    }
                    
                    // 如果解析失败，使用默认值
                    if (runInfo.fontSize <= 0.0f) {
                        runInfo.fontSize = 18.0f;  // legacy-compatible fallback
                    }
                    
                    // 提取运行属性（颜色等，字体名称和大小已通过解析器获取）
                    pugi::xml_node rPr = child.child("a:rPr");
                    pugi::xml_node styleRPr = rPr ? rPr : paraDefaultRunProps;
                    if (styleRPr) {
                        auto readAttr = [&](const char* attrName) -> std::string {
                            if (rPr && rPr.attribute(attrName)) {
                                return rPr.attribute(attrName).as_string("");
                            }
                            if (paraDefaultRunProps && paraDefaultRunProps.attribute(attrName)) {
                                return paraDefaultRunProps.attribute(attrName).as_string("");
                            }
                            return "";
                        };

                        // 提取字体样式
                        runInfo.bold = IsTrueAttr(readAttr("b"));
                        runInfo.italic = IsTrueAttr(readAttr("i"));
                        runInfo.underline = IsUnderlineEnabled(readAttr("u"));
                        runInfo.strikethrough = IsStrikeEnabled(readAttr("strike"));

                        float spacing = 0.0f;
                        if (rPr && rPr.attribute("spc")) {
                            spacing = rPr.attribute("spc").as_float(0.0f);
                        } else if (paraDefaultRunProps && paraDefaultRunProps.attribute("spc")) {
                            spacing = paraDefaultRunProps.attribute("spc").as_float(0.0f);
                        }
                        if (spacing != 0.0f) {
                            runInfo.characterSpacing = spacing / 100.0f;
                        }

                        // 提取颜色
                        pugi::xml_node solidFill = rPr ? rPr.child("a:solidFill") : pugi::xml_node();
                        if (!solidFill && paraDefaultRunProps) {
                            solidFill = paraDefaultRunProps.child("a:solidFill");
                        }
                        if (solidFill) {
                            runInfo.fontColor = ColorHelper::ParseColor(solidFill);
                        }

                        pugi::xml_node effectList = rPr ? rPr.child("a:effectLst") : pugi::xml_node();
                        if (!effectList && paraDefaultRunProps) {
                            effectList = paraDefaultRunProps.child("a:effectLst");
                        }
                        pugi::xml_node outerShadow = effectList ? effectList.child("a:outerShdw") : pugi::xml_node();
                        if (outerShadow) {
                            runInfo.hasTextEffects = true;
                            runInfo.hasShadow = true;
                            runInfo.shadowType = "outer";
                            runInfo.shadowBlur = outerShadow.attribute("blurRad").as_float(0.0f) / 914400.0f;
                            runInfo.shadowDistance = outerShadow.attribute("dist").as_float(0.0f) / 914400.0f;
                            runInfo.shadowAngle = outerShadow.attribute("dir").as_float(0.0f) / 60000.0f;

                            runInfo.shadowColor = ColorHelper::ParseColor(outerShadow);
                            pugi::xml_node shadowRgb = outerShadow.child("a:srgbClr");
                            if (shadowRgb) {
                                pugi::xml_node alpha = shadowRgb.child("a:alpha");
                                if (alpha && alpha.attribute("val")) {
                                    runInfo.shadowTransparency = 100.0f - (alpha.attribute("val").as_float(0.0f) / 1000.0f);
                                }
                            }
                            pugi::xml_node shadowScheme = outerShadow.child("a:schemeClr");
                            if (shadowScheme) {
                                pugi::xml_node alpha = shadowScheme.child("a:alpha");
                                if (alpha && alpha.attribute("val")) {
                                    runInfo.shadowTransparency = 100.0f - (alpha.attribute("val").as_float(0.0f) / 1000.0f);
                                }
                            }
                        }
                    }
                    
                    paraInfo.runs.push_back(runInfo);
                } else if (childName == "a:br") {
                    TextRunInfo breakRun;
                    breakRun.text = "\n";
                    paraInfo.runs.push_back(breakRun);
                }
            }
            
            paragraphs.push_back(paraInfo);
            
            // 构建纯文本内容
            if (!firstPara) {
                ss << "\n";
            }
            for (const auto& run : paraInfo.runs) {
                ss << run.text;
            }
            firstPara = false;
        }

        if (paragraphs.empty()) {
            paragraphs.emplace_back();
        }
        
        textContent = ss.str();
        hasText = !textContent.empty();
        
        // 提取第一个运行的字体信息作为默认
        if (!paragraphs.empty() && !paragraphs[0].runs.empty()) {
            const auto& firstRun = paragraphs[0].runs[0];
            fontName = firstRun.fontName;
            fontSize = firstRun.fontSize;
            fontColor = firstRun.fontColor;
        }
        
        // 记录解析来源（用于调试）
        if (!firstSizeSource.empty() || !firstNameSource.empty()) {
            Logger::LogStep(LogLayer::Components, "TextComponent", "ExtractFromShape",
                "字体大小解析来源: " + firstSizeSource + 
                ", 字体名称解析来源: " + firstNameSource);
        }
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "TextComponent", "ExtractFromShape",
            "提取文本信息时出错: " + std::string(ex.what()));
        hasText = false;
        textContent = "";
    }
}

std::string TextComponent::ToJson() const {
    if (!IsEnabled()) {
        return "null";
    }
    
    std::ostringstream oss;
    oss << "\"hastext\":" << (hasText ? 1 : 0);
    
    // 构建文本运行数组
    const std::vector<TextRunInfo> mergedRuns = GetMergedRuns(paragraphs);
    oss << ",\"text\":[";
    bool firstTextRun = true;
    for (const auto& run : mergedRuns) {
        if (run.text.empty()) {
            continue;
        }
        if (!firstTextRun) {
            oss << ",";
        }
        firstTextRun = false;
        oss << ConvertTextRunToJson(run);
    }
    oss << "]";

    if (!paragraphs.empty()) {
        oss << ",\"paragraphs\":[";
        for (size_t i = 0; i < paragraphs.size(); ++i) {
            if (i > 0) {
                oss << ",";
            }

            const ParagraphInfo& paragraph = paragraphs[i];
            oss << "{\"paragraph_properties\":{" << SerializeParagraphProperties(paragraph) << "},\"runs\":[";

            bool firstRun = true;
            for (const auto& run : paragraph.runs) {
                if (!firstRun) {
                    oss << ",";
                }
                firstRun = false;
                oss << ConvertTextRunToJson(run);
            }
            oss << "]}";
        }
        oss << "]";
        oss << ",\"paragraph_properties\":{" << SerializeParagraphProperties(paragraphs.front()) << "}";
    }
    
    return oss.str();
}

} // namespace OfficeHelper

