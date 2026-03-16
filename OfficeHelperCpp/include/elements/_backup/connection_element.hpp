#pragma once

#include "elements/base_element.hpp"

// Forward declarations
namespace pugi {
class xml_node;
}

namespace OfficeHelper {
class ZipArchive;
class ComInteropFontSizeReader;
}

namespace OfficeHelper {

class ConnectionElement : public BaseElement {
public:
    ConnectionElement();
    ~ConnectionElement() override = default;

    std::string GetElementType() const override { return "connection"; }

    void InitializeFromConnection(
        const pugi::xml_node& connectionNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    );

    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;
};

} // namespace OfficeHelper

