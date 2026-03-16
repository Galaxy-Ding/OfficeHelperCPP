#include "components/textbox_properties_component.hpp"

#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"

#include <pugixml.hpp>

#include <iomanip>
#include <sstream>

namespace OfficeHelper {

TextboxPropertiesComponent::TextboxPropertiesComponent() = default;

void TextboxPropertiesComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    (void)zip;

    try {
        hasBodyProperties_ = false;
        autoFit_ = "resize";
        hasExplicitAutoFit_ = false;
        verticalAlign_.clear();
        wrap_.clear();
        hasMarginLeft_ = false;
        hasMarginRight_ = false;
        hasMarginTop_ = false;
        hasMarginBottom_ = false;
        marginLeftCm_ = 0.0;
        marginRightCm_ = 0.0;
        marginTopCm_ = 0.0;
        marginBottomCm_ = 0.0;

        pugi::xml_node txBody = shapeNode.child("p:txBody");
        if (!txBody) {
            return;
        }

        pugi::xml_node bodyPr = txBody.child("a:bodyPr");
        if (!bodyPr) {
            return;
        }

        hasBodyProperties_ = true;

        if (bodyPr.child("a:normAutofit")) {
            autoFit_ = "shrink";
            hasExplicitAutoFit_ = true;
        } else if (bodyPr.child("a:spAutoFit")) {
            autoFit_ = "resize";
            hasExplicitAutoFit_ = true;
        } else if (bodyPr.child("a:noAutofit")) {
            autoFit_ = "none";
            hasExplicitAutoFit_ = true;
        }

        if (bodyPr.attribute("lIns")) {
            hasMarginLeft_ = true;
            marginLeftCm_ = UnitConverter::EmuToCm(bodyPr.attribute("lIns").as_llong(0));
        }
        if (bodyPr.attribute("rIns")) {
            hasMarginRight_ = true;
            marginRightCm_ = UnitConverter::EmuToCm(bodyPr.attribute("rIns").as_llong(0));
        }
        if (bodyPr.attribute("tIns")) {
            hasMarginTop_ = true;
            marginTopCm_ = UnitConverter::EmuToCm(bodyPr.attribute("tIns").as_llong(0));
        }
        if (bodyPr.attribute("bIns")) {
            hasMarginBottom_ = true;
            marginBottomCm_ = UnitConverter::EmuToCm(bodyPr.attribute("bIns").as_llong(0));
        }

        const std::string wrapValue = bodyPr.attribute("wrap").as_string("");
        if (!wrapValue.empty()) {
            if (wrapValue == "none") {
                wrap_ = "none";
            } else {
                wrap_ = wrapValue;
            }
        }

        const std::string anchor = bodyPr.attribute("anchor").as_string("");
        if (anchor == "ctr") {
            verticalAlign_ = "center";
        } else if (anchor == "t") {
            verticalAlign_ = "top";
        } else if (anchor == "b") {
            verticalAlign_ = "bottom";
        }
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Components,
            "TextboxPropertiesComponent",
            "ExtractFromShape",
            "提取文本框属性时出错: " + std::string(ex.what())
        );
        hasBodyProperties_ = false;
    }
}

std::string TextboxPropertiesComponent::ToJson() const {
    if (!IsEnabled() || !hasBodyProperties_) {
        return "null";
    }

    const bool hasAnyCustomProperty =
        hasMarginLeft_ || hasMarginRight_ || hasMarginTop_ || hasMarginBottom_ ||
        !verticalAlign_.empty() || !wrap_.empty();

    if (!hasAnyCustomProperty && !hasExplicitAutoFit_) {
        return "null";
    }

    const bool includeAutoFit = hasExplicitAutoFit_;

    std::ostringstream oss;
    bool hasOutput = false;
    if (!verticalAlign_.empty()) {
        oss << "\"vertical_align\":\"" << verticalAlign_ << "\"";
        hasOutput = true;
    }

    if (includeAutoFit) {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"auto_fit\":\"" << autoFit_ << "\"";
        hasOutput = true;
    }

    if (hasMarginLeft_) {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"margin_left\":" << std::fixed << std::setprecision(6) << marginLeftCm_;
        hasOutput = true;
    }
    if (hasMarginRight_) {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"margin_right\":" << std::fixed << std::setprecision(6) << marginRightCm_;
        hasOutput = true;
    }
    if (hasMarginTop_) {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"margin_top\":" << std::fixed << std::setprecision(6) << marginTopCm_;
        hasOutput = true;
    }
    if (hasMarginBottom_) {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"margin_bottom\":" << std::fixed << std::setprecision(6) << marginBottomCm_;
        hasOutput = true;
    }

    if (wrap_ == "none") {
        if (hasOutput) {
            oss << ",";
        }
        oss << "\"wrap\":\"" << wrap_ << "\"";
        hasOutput = true;
    }

    if (!hasOutput) {
        return "null";
    }

    return oss.str();
}

} // namespace OfficeHelper
