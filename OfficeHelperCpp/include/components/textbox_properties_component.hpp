#pragma once

#include "interfaces/i_element_component.hpp"

#include <string>

// Forward declarations
namespace pugi {
class xml_node;
}

namespace OfficeHelper {
class ZipArchive;
}

namespace OfficeHelper {

class TextboxPropertiesComponent : public IElementComponent {
public:
    TextboxPropertiesComponent();
    ~TextboxPropertiesComponent() override = default;

    std::string GetComponentType() const override { return "TextboxProperties"; }

    void ExtractFromShape(pugi::xml_node shapeNode, ZipArchive& zip) override;
    std::string ToJson() const override;

private:
    bool hasBodyProperties_ = false;
    std::string autoFit_ = "resize";
    bool hasExplicitAutoFit_ = false;
    std::string verticalAlign_;
    std::string wrap_;

    bool hasMarginLeft_ = false;
    bool hasMarginRight_ = false;
    bool hasMarginTop_ = false;
    bool hasMarginBottom_ = false;
    double marginLeftCm_ = 0.0;
    double marginRightCm_ = 0.0;
    double marginTopCm_ = 0.0;
    double marginBottomCm_ = 0.0;
};

} // namespace OfficeHelper
