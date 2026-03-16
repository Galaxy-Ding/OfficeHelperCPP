#include "elements/line_element.hpp"

#include "components/line_component.hpp"
#include "components/line_coordinates_component.hpp"
#include "components/position_component.hpp"
#include "components/shadow_component.hpp"
#include "utils/logger.hpp"

#include <pugixml.hpp>

#include <algorithm>
#include <cctype>
#include <sstream>
#include <string>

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

std::string ToLowerCopy(std::string value) {
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value;
}

} // namespace

LineElement::LineElement() {
    id.clear();
    name.clear();
    specialType = "line";
}

void LineElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    (void)comInteropReader;
    (void)slideIndex;

    try {
        ExtractBasicProperties(shapeNode);
        ExtractSpecialType(shapeNode);
        ExtractConnectionBinding(shapeNode);

        auto positionComponent = std::make_shared<PositionComponent>();
        positionComponent->ExtractFromShape(shapeNode, zip);
        AddComponent(positionComponent);

        auto lineComponent = std::make_shared<LineComponent>();
        lineComponent->ExtractFromShape(shapeNode, zip);
        AddComponent(lineComponent);

        auto shadowComponent = std::make_shared<ShadowComponent>();
        shadowComponent->ExtractFromShape(shapeNode, zip);
        AddComponent(shadowComponent);

        auto lineCoordinatesComponent = std::make_shared<LineCoordinatesComponent>();
        lineCoordinatesComponent->ExtractFromShape(shapeNode, zip);
        AddComponent(lineCoordinatesComponent);

        ApplyCoordinateBasedBoundsOverride();
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Elements,
            "LineElement",
            "InitializeFromShape",
            std::string("初始化线条元素失败: ") + ex.what()
        );
    }
}

void LineElement::ExtractBasicProperties(const pugi::xml_node& shapeNode) {
    id.clear();
    name.clear();

    const std::string localName = GetLocalName(shapeNode.name());
    if (localName == "cxnSp") {
        pugi::xml_node cNvPr = shapeNode.child("p:nvCxnSpPr").child("p:cNvPr");
        if (cNvPr) {
            name = cNvPr.attribute("name").as_string("");
            id = cNvPr.attribute("id").as_string("");
        }
        return;
    }

    pugi::xml_node cNvPr = shapeNode.child("p:nvSpPr").child("p:cNvPr");
    if (cNvPr) {
        name = cNvPr.attribute("name").as_string("");
        id = cNvPr.attribute("id").as_string("");
    }
}

void LineElement::ExtractSpecialType(const pugi::xml_node& shapeNode) {
    specialType = "line";
    pugi::xml_node prstGeom = shapeNode.child("p:spPr").child("a:prstGeom");
    if (!prstGeom) {
        return;
    }

    const std::string preset = ToLowerCopy(prstGeom.attribute("prst").as_string(""));
    if (preset.find("bentconnector") != std::string::npos) {
        specialType = "elbow";
    } else if (preset.find("curvedconnector") != std::string::npos) {
        specialType = "curved";
    } else if (preset.find("straightconnector") != std::string::npos) {
        specialType = "straight";
    } else if (preset == "line" || preset == "lineinv") {
        specialType = "line";
    }
}

void LineElement::ExtractConnectionBinding(const pugi::xml_node& shapeNode) {
    startShapeId_.clear();
    endShapeId_.clear();
    startIndex_ = 0;
    endIndex_ = 0;

    pugi::xml_node cNvCxnSpPr = shapeNode.child("p:nvCxnSpPr").child("p:cNvCxnSpPr");
    if (!cNvCxnSpPr) {
        return;
    }

    pugi::xml_node stCxn = cNvCxnSpPr.child("a:stCxn");
    if (stCxn) {
        const int64_t idValue = stCxn.attribute("id").as_llong(0);
        if (idValue > 0) {
            startShapeId_ = std::to_string(idValue);
            startIndex_ = stCxn.attribute("idx").as_int(0);
        }
    }

    pugi::xml_node endCxn = cNvCxnSpPr.child("a:endCxn");
    if (endCxn) {
        const int64_t idValue = endCxn.attribute("id").as_llong(0);
        if (idValue > 0) {
            endShapeId_ = std::to_string(idValue);
            endIndex_ = endCxn.attribute("idx").as_int(0);
        }
    }
}

void LineElement::ApplyCoordinateBasedBoundsOverride() {
    auto position = GetComponent<PositionComponent>();
    auto coordinates = GetComponent<LineCoordinatesComponent>();
    if (!position || !coordinates) {
        return;
    }

    if (!coordinates->HasValidCoordinates()) {
        return;
    }

    if (coordinates->extractionMethod.empty() || coordinates->extractionMethod == "Bounds") {
        return;
    }

    const ShapeBounds oldBounds = position->bounds;
    ShapeBounds newBounds = coordinates->CalculateBoundsFromCoordinates(oldBounds.rotation);
    if (!newBounds.IsValid()) {
        return;
    }

    position->bounds = newBounds;

    std::ostringstream oss;
    oss << "Override line bounds by coordinates"
        << ", method=" << coordinates->extractionMethod
        << ", old=(" << oldBounds.x << "," << oldBounds.y << "," << oldBounds.width << "," << oldBounds.height << ")"
        << ", new=(" << newBounds.x << "," << newBounds.y << "," << newBounds.width << "," << newBounds.height << ")";
    Logger::LogStep(LogLayer::Elements, "LineElement", "ApplyCoordinateBasedBoundsOverride", oss.str());
}

std::string LineElement::ToJson() const {
    std::string json = BaseElement::ToJson();
    if (json.empty() || json.back() != '}') {
        return json;
    }

    if (startShapeId_.empty() && endShapeId_.empty()) {
        return json;
    }

    std::ostringstream extra;
    if (!startShapeId_.empty()) {
        extra << ",\"start_shape_id\":\"" << EscapeJson(startShapeId_) << "\"";
        extra << ",\"start_index\":" << startIndex_;
    }
    if (!endShapeId_.empty()) {
        extra << ",\"end_shape_id\":\"" << EscapeJson(endShapeId_) << "\"";
        extra << ",\"end_index\":" << endIndex_;
    }

    json.pop_back();
    json += extra.str();
    json.push_back('}');
    return json;
}

} // namespace OfficeHelper

