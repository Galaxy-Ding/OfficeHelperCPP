#include "components/fill_component.hpp"
#include "utils/logger.hpp"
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

} // namespace

FillComponent::FillComponent() {
    type = "none";
    solidColor = ColorInfo();
    transparency = 0.0f;
    gradientType = "";
    angle = 0.0;
    pathType = "";
    hasFillToRect = false;
    fillToRectL = 0;
    fillToRectT = 0;
    fillToRectR = 0;
    fillToRectB = 0;
    gradientStops.clear();
}

void FillComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    try {
        type = "none";
        solidColor = ColorInfo();
        transparency = 0.0f;
        gradientType.clear();
        angle = 0.0;
        pathType.clear();
        hasFillToRect = false;
        fillToRectL = 0;
        fillToRectT = 0;
        fillToRectR = 0;
        fillToRectB = 0;
        gradientStops.clear();

        pugi::xml_node spPr = shapeNode.child("p:spPr");
        if (!spPr) {
            type = "none";
            return;
        }
        
        // 检查无填充
        if (spPr.child("a:noFill")) {
            type = "none";
            return;
        }
        
        // 检查纯色填充
        pugi::xml_node solidFill = spPr.child("a:solidFill");
        if (solidFill) {
            type = "solid";
            solidColor = ColorHelper::ParseColor(solidFill);

            // Legacy format uses opacity (1.0 means opaque).
            transparency = 1.0f;
            pugi::xml_node srgbClr = solidFill.child("a:srgbClr");
            pugi::xml_node schemeClr = solidFill.child("a:schemeClr");
            pugi::xml_node colorNode = srgbClr ? srgbClr : schemeClr;
            if (colorNode) {
                pugi::xml_node alpha = colorNode.child("a:alpha");
                if (alpha && alpha.attribute("val")) {
                    transparency = static_cast<float>(alpha.attribute("val").as_int(100000) / 100000.0);
                }
            }
            return;
        }
        
        // 检查渐变填充
        pugi::xml_node gradFill = spPr.child("a:gradFill");
        if (gradFill) {
            type = "gradient";
            transparency = 1.0f;

            pugi::xml_node lin = gradFill.child("a:lin");
            if (lin) {
                gradientType = "Linear";
                angle = static_cast<double>(lin.attribute("ang").as_llong(0)) / 60000.0;
            }

            pugi::xml_node path = gradFill.child("a:path");
            if (path) {
                gradientType = "Path";
                const std::string rawPathType = path.attribute("path").as_string("");
                if (!rawPathType.empty()) {
                    pathType = rawPathType + "shadevalues { }";
                }
            }

            pugi::xml_node fillToRect = gradFill.child("a:fillToRect");
            if (fillToRect) {
                hasFillToRect = true;
                fillToRectL = fillToRect.attribute("l").as_int(0);
                fillToRectT = fillToRect.attribute("t").as_int(0);
                fillToRectR = fillToRect.attribute("r").as_int(0);
                fillToRectB = fillToRect.attribute("b").as_int(0);
            }

            pugi::xml_node gsLst = gradFill.child("a:gsLst");
            for (pugi::xml_node gs : gsLst.children("a:gs")) {
                GradientStopInfo stop;
                stop.position = gs.attribute("pos").as_double(0.0) / 100000.0;
                stop.color = ColorHelper::ParseColor(gs);
                gradientStops.push_back(stop);
            }
            return;
        }
        
        // 检查图片填充
        if (spPr.child("a:blipFill")) {
            type = "picture";
            transparency = 1.0f;
            // TODO: 解析图片信息
            return;
        }

        // 兼容旧版: 当未声明显式填充时，回退读取 p:style/a:fillRef
        // 例如 group 内子图形通常只有 fillRef(schemeClr)。
        pugi::xml_node styleNode = shapeNode.child("p:style");
        if (styleNode) {
            pugi::xml_node fillRef = styleNode.child("a:fillRef");
            if (fillRef) {
                ColorInfo styleColor = ColorHelper::ParseColor(fillRef);
                if (!styleColor.type.empty()) {
                    type = "solid";
                    solidColor = styleColor;
                    transparency = 1.0f;
                    return;
                }
            }
        }
        
        type = "none";
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "FillComponent", "ExtractFromShape",
            "提取填充信息时出错: " + std::string(ex.what()));
        type = "none";
    }
}

std::string FillComponent::ToJson() const {
    if (!IsEnabled()) {
        return "null";
    }

    std::string color = RgbString(0, 0, 0);
    std::string schemeColor;
    std::string originalHex;
    bool hasColorTransforms = false;
    int lumMod = 0;
    int lumOff = 0;
    int tint = 0;
    int satMod = 0;

    if (type == "solid") {
        if (solidColor.type == "rgb") {
            color = RgbString(solidColor.r, solidColor.g, solidColor.b);
            originalHex = ColorHelper::RgbToHex(solidColor.r, solidColor.g, solidColor.b);
        } else if (solidColor.type == "theme") {
            schemeColor = solidColor.themeColor;
            int r = 0, g = 0, b = 0;
            if (ResolveThemeColorToRgb(solidColor, r, g, b)) {
                color = RgbString(r, g, b);
            }
        }

        hasColorTransforms = solidColor.hasLumMod || solidColor.hasLumOff || solidColor.hasTint || solidColor.hasSatMod;
        lumMod = solidColor.lumMod;
        lumOff = solidColor.lumOff;
        tint = solidColor.tint;
        satMod = solidColor.satMod;
    } else if (type == "gradient" && !gradientStops.empty()) {
        const GradientStopInfo& firstStop = gradientStops.front();
        if (firstStop.color.type == "rgb") {
            color = RgbString(firstStop.color.r, firstStop.color.g, firstStop.color.b);
            originalHex = ColorHelper::RgbToHex(firstStop.color.r, firstStop.color.g, firstStop.color.b);
        } else if (firstStop.color.type == "theme") {
            schemeColor = firstStop.color.themeColor;
            int r = 0, g = 0, b = 0;
            if (ResolveThemeColorToRgb(firstStop.color, r, g, b)) {
                color = RgbString(r, g, b);
            }
        }
    }

    std::ostringstream oss;
    oss << "\"has_fill\":" << (type != "none" ? 1 : 0) << ",";
    oss << "\"fill_type\":\"" << type << "\"";
    oss << ",\"color\":\"" << color << "\"";
    oss << ",\"opacity\":" << std::fixed << std::setprecision(1) << transparency;

    if (!schemeColor.empty()) {
        oss << ",\"schemeColor\":\"" << schemeColor << "\"";
    }
    if (!originalHex.empty()) {
        oss << ",\"originalHex\":\"" << originalHex << "\"";
    }
    if (hasColorTransforms) {
        oss << ",\"colorTransforms\":{";
        bool first = true;
        if (solidColor.hasLumMod) {
            oss << "\"lumMod\":" << lumMod;
            first = false;
        }
        if (solidColor.hasLumOff) {
            if (!first) {
                oss << ",";
            }
            oss << "\"lumOff\":" << lumOff;
            first = false;
        }
        if (solidColor.hasTint) {
            if (!first) {
                oss << ",";
            }
            oss << "\"tint\":" << tint;
            first = false;
        }
        if (solidColor.hasSatMod) {
            if (!first) {
                oss << ",";
            }
            oss << "\"satMod\":" << satMod;
        }
        oss << "}";
    }

    if (type == "gradient") {
        const std::string gradientTypeValue = gradientType.empty() ? "Linear" : gradientType;
        oss << ",\"gradient_type\":\"" << gradientTypeValue << "\"";
        oss << ",\"angle\":" << std::fixed << std::setprecision(2) << angle;
        if (!pathType.empty()) {
            oss << ",\"path_type\":\"" << pathType << "\"";
        }
        if (hasFillToRect || !pathType.empty()) {
            int outL = fillToRectL;
            int outT = fillToRectT;
            int outR = fillToRectR;
            int outB = fillToRectB;
            if (!hasFillToRect && !pathType.empty()) {
                // Legacy default values used by C# exporter for path gradients.
                outL = 100000;
                outT = 100000;
                outR = 0;
                outB = 0;
            }
            oss << ",\"fill_to_rect\":{";
            oss << "\"l\":" << outL << ",\"t\":" << outT
                << ",\"r\":" << outR << ",\"b\":" << outB;
            oss << "}";
        }

        oss << ",\"gradient_stops\":[";
        for (size_t i = 0; i < gradientStops.size(); ++i) {
            if (i > 0) {
                oss << ",";
            }

            const auto& stop = gradientStops[i];
            std::string stopColor = RgbString(0, 0, 0);
            std::string stopOriginalHex;
            std::string stopSchemeColor;
            if (stop.color.type == "rgb") {
                stopColor = RgbString(stop.color.r, stop.color.g, stop.color.b);
                stopOriginalHex = ColorHelper::RgbToHex(stop.color.r, stop.color.g, stop.color.b);
            } else if (stop.color.type == "theme") {
                stopSchemeColor = stop.color.themeColor;
                int r = 0, g = 0, b = 0;
                if (ResolveThemeColorToRgb(stop.color, r, g, b)) {
                    stopColor = RgbString(r, g, b);
                }
            }

            oss << "{";
            oss << "\"position\":" << std::fixed << std::setprecision(4) << stop.position;
            oss << ",\"color\":\"" << stopColor << "\"";
            if (!stopOriginalHex.empty()) {
                oss << ",\"originalHex\":\"" << stopOriginalHex << "\"";
            }
            if (!stopSchemeColor.empty()) {
                oss << ",\"schemeColor\":\"" << stopSchemeColor << "\"";
            }
            if (stop.color.hasLumMod || stop.color.hasLumOff || stop.color.hasTint || stop.color.hasSatMod) {
                oss << ",\"colorTransforms\":{";
                bool firstTransform = true;
                if (stop.color.hasLumMod) {
                    oss << "\"lumMod\":" << stop.color.lumMod;
                    firstTransform = false;
                }
                if (stop.color.hasLumOff) {
                    if (!firstTransform) {
                        oss << ",";
                    }
                    oss << "\"lumOff\":" << stop.color.lumOff;
                    firstTransform = false;
                }
                if (stop.color.hasTint) {
                    if (!firstTransform) {
                        oss << ",";
                    }
                    oss << "\"tint\":" << stop.color.tint;
                    firstTransform = false;
                }
                if (stop.color.hasSatMod) {
                    if (!firstTransform) {
                        oss << ",";
                    }
                    oss << "\"satMod\":" << stop.color.satMod;
                }
                oss << "}";
            }
            oss << "}";
        }
        oss << "]";
    }

    return oss.str();
}

} // namespace OfficeHelper

