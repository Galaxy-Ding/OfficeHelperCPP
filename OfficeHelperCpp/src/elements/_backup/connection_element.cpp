#include "elements/_backup/connection_element.hpp"

#include "components/fill_component.hpp"
#include "components/line_component.hpp"
#include "components/position_component.hpp"
#include "components/shadow_component.hpp"
#include "utils/logger.hpp"

#include <pugixml.hpp>

namespace OfficeHelper {

ConnectionElement::ConnectionElement() {
    id = "";
    name = "";
    specialType = "";
}

void ConnectionElement::InitializeFromConnection(
    const pugi::xml_node& connectionNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    (void)comInteropReader;
    (void)slideIndex;

    try {
        pugi::xml_node nvCxnSpPr = connectionNode.child("p:nvCxnSpPr");
        if (nvCxnSpPr) {
            pugi::xml_node cNvPr = nvCxnSpPr.child("p:cNvPr");
            if (cNvPr) {
                name = cNvPr.attribute("name").as_string("");
                id = cNvPr.attribute("id").as_string("");
            }
        }

        auto positionComponent = std::make_shared<PositionComponent>();
        positionComponent->ExtractFromShape(connectionNode, zip);
        AddComponent(positionComponent);

        auto fillComponent = std::make_shared<FillComponent>();
        fillComponent->ExtractFromShape(connectionNode, zip);
        AddComponent(fillComponent);

        auto lineComponent = std::make_shared<LineComponent>();
        lineComponent->ExtractFromShape(connectionNode, zip);
        AddComponent(lineComponent);

        auto shadowComponent = std::make_shared<ShadowComponent>();
        shadowComponent->ExtractFromShape(connectionNode, zip);
        AddComponent(shadowComponent);
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Elements,
            "ConnectionElement",
            "InitializeFromConnection",
            "初始化连接线元素时出错: " + std::string(ex.what())
        );
    }
}

void ConnectionElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    InitializeFromConnection(shapeNode, zip, comInteropReader, slideIndex);
}

} // namespace OfficeHelper
