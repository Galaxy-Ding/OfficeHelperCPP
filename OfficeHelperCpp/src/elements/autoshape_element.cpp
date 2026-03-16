#include "elements/autoshape_element.hpp"
#include "components/position_component.hpp"
#include "components/text_component.hpp"
#include "components/fill_component.hpp"
#include "components/line_component.hpp"
#include "components/shadow_component.hpp"
#include "components/textbox_properties_component.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>
#include <algorithm>
#include <cctype>
#include <string>

namespace OfficeHelper {

namespace {

std::string GetLocalName(const char* qualifiedName) {
    if (qualifiedName == nullptr) {
        return "";
    }
    std::string name(qualifiedName);
    const size_t colonPos = name.find(':');
    if (colonPos == std::string::npos) {
        return name;
    }
    return name.substr(colonPos + 1);
}

} // namespace

AutoShapeElement::AutoShapeElement() {
    id = "";
    name = "";
    specialType = "rectangle";
    shapeType = "Rectangle";
    shapeTypeCode = 1;
    elementType_ = "autoshape";
}

std::string AutoShapeElement::GetElementType() const {
    return elementType_;
}

void AutoShapeElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    try {
        const bool isConnection = (GetLocalName(shapeNode.name()) == "cxnSp");

        if (isConnection) {
            // p:cxnSp 归类到 autoshape 实现，但保持输出 type=connection。
            elementType_ = "connection";
            specialType.clear();
            shapeType.clear();
            shapeTypeCode = 0;

            pugi::xml_node nvCxnSpPr = shapeNode.child("p:nvCxnSpPr");
            if (nvCxnSpPr) {
                pugi::xml_node cNvPr = nvCxnSpPr.child("p:cNvPr");
                if (cNvPr) {
                    name = cNvPr.attribute("name").as_string("");
                    id = cNvPr.attribute("id").as_string("");
                }
            }
        } else {
            elementType_ = "autoshape";

            // 提取基本属性
            pugi::xml_node nvSpPr = shapeNode.child("p:nvSpPr");
            if (nvSpPr) {
                pugi::xml_node cNvPr = nvSpPr.child("p:cNvPr");
                if (cNvPr) {
                    name = cNvPr.attribute("name").as_string("");
                    id = cNvPr.attribute("id").as_string("");
                }
            }

            // 提取形状类型
            ExtractShapeType(shapeNode);
        }
        
        // 初始化组件
        InitializeComponents(
            shapeNode,
            zip,
            comInteropReader,
            slideIndex,
            !isConnection
        );
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Elements, "AutoShapeElement", "InitializeFromShape",
            "初始化自动形状元素时出错: " + std::string(ex.what()));
    }
}

void AutoShapeElement::InitializeComponents(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex,
    bool includeTextComponents
) {
    // 1. 位置组件
    auto positionComponent = std::make_shared<PositionComponent>();
    positionComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(positionComponent);
    
    // 2. 填充组件
    auto fillComponent = std::make_shared<FillComponent>();
    fillComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(fillComponent);
    
    // 3. 线条组件
    auto lineComponent = std::make_shared<LineComponent>();
    lineComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(lineComponent);
    
    // 4. 阴影组件
    auto shadowComponent = std::make_shared<ShadowComponent>();
    shadowComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(shadowComponent);

    if (!includeTextComponents) {
        return;
    }
    
    // 5. 文本组件
    auto textComponent = std::make_shared<TextComponent>();
    textComponent->SetComInteropFontSizeReader(comInteropReader);
    textComponent->SetShapeName(name);
    textComponent->SetSlideIndex(slideIndex);
    textComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(textComponent);

    // 6. 文本框属性组件（兼容旧版输出）
    auto textboxPropertiesComponent = std::make_shared<TextboxPropertiesComponent>();
    textboxPropertiesComponent->ExtractFromShape(shapeNode, zip);
    AddComponent(textboxPropertiesComponent);
}

void AutoShapeElement::ExtractShapeType(const pugi::xml_node& shapeNode) {
    try {
        pugi::xml_node spPr = shapeNode.child("p:spPr");
        if (!spPr) {
            return;
        }
        
        pugi::xml_node prstGeom = spPr.child("a:prstGeom");
        if (!prstGeom) {
            return;
        }
        
        std::string prst = prstGeom.attribute("prst").as_string("");
        if (!prst.empty()) {
            shapeType = GetShapeTypeName(prst);
            specialType = shapeType;
            std::transform(
                specialType.begin(),
                specialType.end(),
                specialType.begin(),
                [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
            );
            // TODO: 映射形状类型代码
            shapeTypeCode = 1; // 占位符
        }
        
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Elements,
            "AutoShapeElement",
            "ExtractShapeType",
            std::string("Error while extracting shape type: ") + ex.what()
        );
    }
}

std::string AutoShapeElement::GetShapeTypeName(const std::string& prst) {
    // Map OpenXML preset shape names to user-friendly names
    if (prst == "rect") return "Rectangle";
    if (prst == "roundRect") return "Rounded Rectangle";
    if (prst == "ellipse") return "Ellipse";
    if (prst == "triangle") return "Triangle";
    if (prst == "rtTriangle") return "Right Triangle";
    if (prst == "parallelogram") return "Parallelogram";
    if (prst == "trapezoid") return "Trapezoid";
    if (prst == "diamond") return "Diamond";
    if (prst == "pentagon") return "Pentagon";
    if (prst == "hexagon") return "Hexagon";
    if (prst == "line") return "Line";
    if (prst == "rightArrow") return "Right Arrow";
    if (prst == "leftArrow") return "Left Arrow";
    if (prst == "heart") return "Heart";
    if (prst == "cloud") return "Cloud";
    
    // 默认返回原始名称
    return prst;
}

} // namespace OfficeHelper

