#include "elements/textbox_element.hpp"
#include "components/position_component.hpp"
#include "components/text_component.hpp"
#include "components/fill_component.hpp"
#include "components/line_component.hpp"
#include "components/shadow_component.hpp"
#include "components/textbox_properties_component.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>

// 前向声明
namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
}

namespace OfficeHelper {

TextBoxElement::TextBoxElement() {
    id = "";
    name = "";
    specialType = "";
}

void TextBoxElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    try {
        // 提取基本属性
        pugi::xml_node nvSpPr = shapeNode.child("p:nvSpPr");
        if (nvSpPr) {
            pugi::xml_node cNvPr = nvSpPr.child("p:cNvPr");
            if (cNvPr) {
                name = cNvPr.attribute("name").as_string("");
                id = cNvPr.attribute("id").as_string("");
            }
        }
        
        // 初始化组件
        InitializeComponents(shapeNode, zip, comInteropReader, slideIndex);
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Elements, "TextBoxElement", "InitializeFromShape",
            "初始化文本框元素时出错: " + std::string(ex.what()));
    }
}

void TextBoxElement::InitializeComponents(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    // 1. 位置组件
    auto positionComponent = std::make_shared<PositionComponent>();
    positionComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(positionComponent);
    
    // 2. 文本组件
    auto textComponent = std::make_shared<TextComponent>();
    textComponent->SetComInteropFontSizeReader(comInteropReader);
    textComponent->SetShapeName(name);
    textComponent->SetSlideIndex(slideIndex);
    textComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(textComponent);

    // 3. 文本框属性组件
    auto textboxPropertiesComponent = std::make_shared<TextboxPropertiesComponent>();
    textboxPropertiesComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(textboxPropertiesComponent);
    
    // 4. 填充组件
    auto fillComponent = std::make_shared<FillComponent>();
    fillComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(fillComponent);
    
    // 5. 线条组件
    auto lineComponent = std::make_shared<LineComponent>();
    lineComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(lineComponent);
    
    // 6. 阴影组件
    auto shadowComponent = std::make_shared<ShadowComponent>();
    shadowComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(shadowComponent);
}

} // namespace OfficeHelper

