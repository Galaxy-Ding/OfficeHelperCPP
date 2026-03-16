#include "elements/picture_element.hpp"
#include "components/picture_component.hpp"
#include "components/position_component.hpp"
#include "components/line_component.hpp"
#include "components/shadow_component.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"
#include <pugixml.hpp>

namespace OfficeHelper {

PictureElement::PictureElement() {
    id = "";
    name = "";
    specialType = "";
}

void PictureElement::InitializeFromPicture(
    const pugi::xml_node& pictureNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex,
    bool includePictureData,
    const std::string& sourcePartPath
) {
    try {
        // 提取基本属性
        pugi::xml_node nvPicPr = pictureNode.child("p:nvPicPr");
        if (nvPicPr) {
            pugi::xml_node cNvPr = nvPicPr.child("p:cNvPr");
            if (cNvPr) {
                name = cNvPr.attribute("name").as_string("");
                id = cNvPr.attribute("id").as_string("");
            }
        }
        
        // 提取位置信息
        pugi::xml_node spPr = pictureNode.child("p:spPr");
        if (spPr) {
            auto positionComponent = std::make_shared<PositionComponent>();
            // 创建临时 Shape 节点以使用 PositionComponent
            pugi::xml_document tempDoc;
            pugi::xml_node tempShape = tempDoc.append_child("p:sp");
            tempShape.append_copy(spPr);
            positionComponent->ExtractFromShape(tempShape, zip);
            AddComponent(positionComponent);
        }
        
        // 提取图片信息
        if (includePictureData) {
            auto pictureComponent = std::make_shared<PictureComponent>();
            std::string slidePath;
            if (!sourcePartPath.empty()) {
                slidePath = sourcePartPath;
            } else if (slideIndex >= 0) {
                slidePath = "slides/slide" + std::to_string(slideIndex + 1) + ".xml";
            }
            pictureComponent->ExtractFromPicture(pictureNode, zip, slidePath);
            if (pictureComponent->hasPicture) {
                AddComponent(pictureComponent);
            }
        }
        
        // 提取线条信息
        if (spPr) {
            auto lineComponent = std::make_shared<LineComponent>();
            pugi::xml_document tempDoc;
            pugi::xml_node tempShape = tempDoc.append_child("p:sp");
            tempShape.append_copy(spPr);
            lineComponent->ExtractFromShape(tempShape, zip);
            AddComponent(lineComponent);
        }
        
        // 提取阴影信息
        if (spPr) {
            auto shadowComponent = std::make_shared<ShadowComponent>();
            pugi::xml_document tempDoc;
            pugi::xml_node tempShape = tempDoc.append_child("p:sp");
            tempShape.append_copy(spPr);
            shadowComponent->ExtractFromShape(tempShape, zip);
            AddComponent(shadowComponent);
        }
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Elements, "PictureElement", "InitializeFromPicture",
            "初始化图片元素时出错: " + std::string(ex.what()));
    }
}

void PictureElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    // PictureElement 应该从 Picture 节点初始化，而不是 Shape 节点
    // 这里作为兼容接口，尝试查找 Picture 节点
    // 实际上 Picture 节点就是 shapeNode 本身（在 SlideReader 中已经识别为 pic）
    InitializeFromPicture(shapeNode, zip, comInteropReader, slideIndex);
}

} // namespace OfficeHelper

