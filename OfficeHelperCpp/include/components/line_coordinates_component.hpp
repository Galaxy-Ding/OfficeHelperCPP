#pragma once

#include "interfaces/i_element_component.hpp"
#include "models/shape_bounds.hpp"

#include <string>

// Forward declarations
namespace pugi {
class xml_node;
}

namespace OfficeHelper {
class ZipArchive;
}

namespace OfficeHelper {

/**
 * 线条坐标组件
 * 提取 start_x/start_y/end_x/end_y，并记录提取方式。
 */
class LineCoordinatesComponent : public IElementComponent {
public:
    LineCoordinatesComponent();
    ~LineCoordinatesComponent() override = default;

    std::string GetComponentType() const override { return "LineCoordinates"; }

    void ExtractFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip
    ) override;

    std::string ToJson() const override;

    bool HasValidCoordinates() const;
    ShapeBounds CalculateBoundsFromCoordinates(double rotation) const;

    double startX = -1.0;
    double startY = -1.0;
    double endX = -1.0;
    double endY = -1.0;

    // "ConnectorFormat" / "Nodes" / "Bounds" / ""
    std::string extractionMethod;

private:
    void Reset();

    bool TryExtractConnectorFormat(const pugi::xml_node& shapeNode);
    bool TryExtractFromNodes(const pugi::xml_node& shapeNode);
    bool TryExtractFromBounds(const pugi::xml_node& shapeNode);

    bool TryReadTransformBounds(const pugi::xml_node& shapeNode, ShapeBounds& bounds) const;
    bool TryExtractFromBoundsInternal(
        const ShapeBounds& bounds,
        const std::string& method,
        const std::string& presetGeometry
    );
    std::string ResolvePresetGeometry(const pugi::xml_node& shapeNode) const;
    bool IsConnectorShape(const pugi::xml_node& shapeNode) const;
};

} // namespace OfficeHelper
