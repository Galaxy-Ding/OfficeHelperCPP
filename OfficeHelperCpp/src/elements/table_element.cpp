#include "elements/table_element.hpp"

#include "components/fill_component.hpp"
#include "components/line_component.hpp"
#include "components/position_component.hpp"
#include "components/table_component.hpp"
#include "utils/logger.hpp"

#include <pugixml.hpp>

#include <algorithm>
#include <sstream>
#include <unordered_map>

namespace OfficeHelper {
namespace {

std::string EscapeJson(const std::string& value) {
    std::string result;
    result.reserve(value.size() * 2);
    for (char c : value) {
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

std::string StripOuterBraces(std::string json) {
    if (json.size() >= 2 && json.front() == '{' && json.back() == '}') {
        json = json.substr(1, json.size() - 2);
    }
    return json;
}

} // namespace

TableElement::TableElement() {
    id = "";
    name = "";
    specialType = "";
}

void TableElement::InitializeFromGraphicFrame(
    pugi::xml_node graphicFrameNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    try {
        pugi::xml_node nvGraphicFramePr = graphicFrameNode.child("p:nvGraphicFramePr");
        if (nvGraphicFramePr) {
            pugi::xml_node cNvPr = nvGraphicFramePr.child("p:cNvPr");
            if (cNvPr) {
                name = cNvPr.attribute("name").as_string("");
                id = cNvPr.attribute("id").as_string("");
            }
        }

        // Build a temporary shape with copied transform so common components can reuse the same parser.
        pugi::xml_document tempDoc;
        pugi::xml_node tempShape = tempDoc.append_child("p:sp");
        pugi::xml_node tempSpPr = tempShape.append_child("p:spPr");
        pugi::xml_node xfrm = graphicFrameNode.child("p:xfrm");
        if (xfrm) {
            tempSpPr.append_copy(xfrm);
        }

        auto positionComponent = std::make_shared<PositionComponent>();
        positionComponent->ExtractFromShape(tempShape, zip);
        AddComponent(positionComponent);

        auto fillComponent = std::make_shared<FillComponent>();
        fillComponent->ExtractFromShape(tempShape, zip);
        AddComponent(fillComponent);

        auto lineComponent = std::make_shared<LineComponent>();
        lineComponent->ExtractFromShape(tempShape, zip);
        AddComponent(lineComponent);

        auto tableComponent = std::make_shared<TableComponent>();
        tableComponent->ExtractFromGraphicFrame(
            graphicFrameNode,
            zip,
            comInteropReader,
            name,
            slideIndex,
            nullptr
        );
        if (tableComponent->hasTable) {
            AddComponent(tableComponent);
        }
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Elements,
            "TableElement",
            "InitializeFromGraphicFrame",
            "初始化表格元素时出错: " + std::string(ex.what())
        );
    }
}

void TableElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    (void)shapeNode;
    (void)zip;
    (void)comInteropReader;
    (void)slideIndex;
    Logger::Log(
        LogLevel::Warning,
        LogLayer::Elements,
        ProcessNode::Step,
        "TableElement",
        "InitializeFromShape",
        "TableElement should be initialized from a GraphicFrame node, not a Shape node"
    );
}

std::string TableElement::ToJson() const {
    std::vector<std::string> parts;
    parts.push_back("\"type\":\"table\"");
    parts.push_back("\"name\":\"" + EscapeJson(name) + "\"");
    if (!id.empty()) {
        parts.push_back("\"id\":\"" + EscapeJson(id) + "\"");
    }

    int hasText = 0;
    std::shared_ptr<TableComponent> tableComponent = GetComponent<TableComponent>();
    if (tableComponent) {
        hasText = tableComponent->HasAnyCellText() ? 1 : 0;
    }
    parts.push_back("\"hastext\":" + std::to_string(hasText));

    if (tableComponent) {
        const std::string tableJson = tableComponent->ToJson();
        if (tableJson != "null" && !tableJson.empty()) {
            parts.push_back("\"table\":" + tableJson);
        }
    }

    const std::unordered_map<std::string, std::string> nestedComponents = {
        {"Fill", "fill"},
        {"Line", "line"}
    };
    const std::vector<std::string> orderedComponentTypes = {
        "Position",
        "Fill",
        "Line"
    };

    for (const auto& componentType : orderedComponentTypes) {
        auto it = components_.find(componentType);
        if (it == components_.end()) {
            continue;
        }
        const std::shared_ptr<IElementComponent>& component = it->second;
        if (!component || !component->IsEnabled() || component->GetComponentType() == "Table") {
            continue;
        }
        std::string json = component->ToJson();
        if (json == "null" || json.empty()) {
            continue;
        }

        std::string content = StripOuterBraces(std::move(json));
        auto nestedIt = nestedComponents.find(component->GetComponentType());
        if (nestedIt != nestedComponents.end()) {
            if (!content.empty()) {
                parts.push_back("\"" + nestedIt->second + "\":{" + content + "}");
            }
        } else if (component->GetComponentType() == "Position") {
            if (!content.empty()) {
                parts.push_back(content);
            }
        }
    }

    std::ostringstream oss;
    oss << "{";
    for (size_t i = 0; i < parts.size(); ++i) {
        if (i > 0) {
            oss << ",";
        }
        oss << parts[i];
    }
    oss << "}";
    return oss.str();
}

} // namespace OfficeHelper
