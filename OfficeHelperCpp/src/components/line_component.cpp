#include "components/line_component.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"
#include "utils/color_helper.hpp"
#include <pugixml.hpp>
#include <sstream>
#include <cstdio>
#include <iomanip>
#include <algorithm>
#include <cmath>
#include <cctype>

namespace OfficeHelper {

namespace {

std::string RgbString(int r, int g, int b) {
    char colorStr[32];
    snprintf(colorStr, sizeof(colorStr), "RGB(%d, %d, %d)", r, g, b);
    return std::string(colorStr);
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

    if (schemeName == "dk1" || schemeName == "tx1") { r = 0; g = 0; b = 0; return true; }
    if (schemeName == "lt1" || schemeName == "bg1") { r = 255; g = 255; b = 255; return true; }
    if (schemeName == "dk2" || schemeName == "tx2") { r = 68; g = 84; b = 106; return true; }
    if (schemeName == "lt2" || schemeName == "bg2") { r = 231; g = 230; b = 230; return true; }
    if (schemeName == "accent1") { r = 91; g = 155; b = 213; return true; }
    if (schemeName == "accent2") { r = 237; g = 125; b = 49; return true; }
    if (schemeName == "accent3") { r = 165; g = 165; b = 165; return true; }
    if (schemeName == "accent4") { r = 255; g = 192; b = 0; return true; }
    if (schemeName == "accent5") { r = 68; g = 114; b = 196; return true; }
    if (schemeName == "accent6") { r = 112; g = 173; b = 71; return true; }
    if (schemeName == "hlink") { r = 5; g = 99; b = 193; return true; }
    if (schemeName == "folhlink") { r = 149; g = 79; b = 114; return true; }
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

} // namespace

LineComponent::LineComponent() {
    hasLine = false;
    lineStyle = "solid";
    fillType = "none";
    lineWidth = 0.0f;
    lineColor = ColorInfo();
    transparency = 0.0f;
    hasEndArrow = false;
    endArrowStyle = "";
    dashStyle = "";
}

void LineComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    try {
        hasLine = false;
        lineStyle = "solid";
        fillType = "none";
        lineWidth = 0.0f;
        lineColor = ColorInfo();
        hasEndArrow = false;
        endArrowStyle.clear();
        dashStyle.clear();

        pugi::xml_node spPr = shapeNode.child("p:spPr");
        if (!spPr) {
            hasLine = false;
            return;
        }
        
        pugi::xml_node ln = spPr.child("a:ln");
        if (!ln) {
            hasLine = false;
            fillType = "none";
            return;
        }
        
        // 检查无线条
        if (ln.child("a:noFill")) {
            hasLine = false;
            fillType = "none";
            return;
        }
        
        hasLine = true;
        fillType = "none";
        
        // 提取线条宽度（EMU 转厘米）
        if (ln.attribute("w")) {
            int64_t emu = ln.attribute("w").as_llong(0);
            // Keep consistent with legacy JSON format: width in points.
            lineWidth = static_cast<float>(UnitConverter::EmuToPoints(emu));
        }
        
        // 提取线条样式
        pugi::xml_node prstDash = ln.child("a:prstDash");
        if (prstDash) {
            const std::string dashValue = prstDash.attribute("val").as_string("");
            if (!dashValue.empty() && dashValue != "solid") {
                dashStyle = "虚线";
            }
        }
        
        // 提取颜色
        pugi::xml_node solidFill = ln.child("a:solidFill");
        if (solidFill) {
            fillType = "solid";
            lineColor = ColorHelper::ParseColor(solidFill);
        } else if (ln.child("a:gradFill")) {
            fillType = "gradient";
        }

        pugi::xml_node tailEnd = ln.child("a:tailEnd");
        if (tailEnd) {
            const std::string arrowType = tailEnd.attribute("type").as_string("");
            if (!arrowType.empty() && arrowType != "none") {
                hasEndArrow = true;
                endArrowStyle = "三角形";
            }
        }
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "LineComponent", "ExtractFromShape",
            "提取线条信息时出错: " + std::string(ex.what()));
        hasLine = false;
    }
}

std::string LineComponent::ToJson() const {
    if (!IsEnabled()) {
        return "null";
    }

    std::string color = RgbString(0, 0, 0);
    std::string schemeColor;
    if (lineColor.type == "rgb") {
        color = RgbString(lineColor.r, lineColor.g, lineColor.b);
    } else if (lineColor.type == "theme") {
        schemeColor = lineColor.themeColor;
        int r = 0;
        int g = 0;
        int b = 0;
        if (ResolveDefaultSchemeColor(schemeColor, r, g, b)) {
            ApplyColorTransforms(lineColor, r, g, b);
            color = RgbString(r, g, b);
        }
    }

    std::ostringstream oss;
    oss << "\"has_outline\":" << (hasLine ? 1 : 0);
    oss << ",\"color\":\"" << color << "\"";
    if (!schemeColor.empty()) {
        oss << ",\"schemeColor\":\"" << schemeColor << "\"";
    }
    oss << ",\"width\":" << std::fixed << std::setprecision(2) << lineWidth;
    oss << ",\"fill_type\":\"" << fillType << "\"";
    if (lineColor.hasLumMod || lineColor.hasLumOff || lineColor.hasTint || lineColor.hasSatMod) {
        oss << ",\"colorTransforms\":{";
        bool first = true;
        if (lineColor.hasLumMod) {
            oss << "\"lumMod\":" << lineColor.lumMod;
            first = false;
        }
        if (lineColor.hasLumOff) {
            if (!first) {
                oss << ",";
            }
            oss << "\"lumOff\":" << lineColor.lumOff;
            first = false;
        }
        if (lineColor.hasTint) {
            if (!first) {
                oss << ",";
            }
            oss << "\"tint\":" << lineColor.tint;
            first = false;
        }
        if (lineColor.hasSatMod) {
            if (!first) {
                oss << ",";
            }
            oss << "\"satMod\":" << lineColor.satMod;
        }
        oss << "}";
    }
    if (!dashStyle.empty()) {
        oss << ",\"dash_style\":\"" << dashStyle << "\"";
    }
    if (hasEndArrow) {
        oss << ",\"has_end_arrow\":1";
        oss << ",\"end_arrow_style\":\"" << endArrowStyle << "\"";
    }

    return oss.str();
}

} // namespace OfficeHelper

