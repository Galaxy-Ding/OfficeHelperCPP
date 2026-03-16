#include "elements/element_factory.hpp"
#include "elements/textbox_element.hpp"
#include "elements/autoshape_element.hpp"
#include "elements/line_element.hpp"
#include "elements/table_element.hpp"
#include "utils/logger.hpp"
#include "utils/zip_archive.hpp"
#include <pugixml.hpp>
#include <cstring>
#include <algorithm>
#include <cctype>

// 前向声明
namespace OfficeHelper {
    class ComInteropFontSizeReader;
}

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

std::shared_ptr<BaseElement> ElementFactory::CreateFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    if (!shapeNode) {
        return nullptr;
    }

    try {
        std::string shapeType = DetermineShapeType(shapeNode);
        std::shared_ptr<BaseElement> element;

        if (shapeType == "textbox") {
            element = std::make_shared<TextBoxElement>();
        } else if (shapeType == "line") {
            element = std::make_shared<LineElement>();
        } else {
            // 创建 AutoShapeElement
            element = std::make_shared<AutoShapeElement>();
        }

        if (element) {
            element->InitializeFromShape(shapeNode, zip, comInteropReader, slideIndex);
        }

        return element;

    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "ElementFactory", "CreateFromShape",
            "创建元素时出错: " + std::string(ex.what()));
        return nullptr;
    }
}

std::shared_ptr<BaseElement> ElementFactory::CreateFromGraphicFrame(
    pugi::xml_node graphicFrameNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    if (!graphicFrameNode) {
        return nullptr;
    }

    try {
        // 检查是否有表格
        pugi::xpath_node table = graphicFrameNode.select_node(".//a:tbl");
        if (table.node()) {
            auto element = std::make_shared<TableElement>();
            element->InitializeFromGraphicFrame(
                graphicFrameNode, zip, comInteropReader, slideIndex
            );
            return element;
        }

        return nullptr;

    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Core,
            "ElementFactory",
            "CreateFromGraphicFrame",
            std::string("Error while creating GraphicFrame element: ") + ex.what()
        );
        return nullptr;
    }
}

std::string ElementFactory::DetermineShapeType(pugi::xml_node shapeNode) {
    const std::string nodeLocalName = GetLocalName(shapeNode.name());
    if (nodeLocalName == "cxnSp") {
        return "line";
    }

    // Primary signal: txBox=true
    pugi::xml_node nvSpPr = shapeNode.child("p:nvSpPr");
    if (nvSpPr) {
        pugi::xml_node cNvSpPr = nvSpPr.child("p:cNvSpPr");
        if (cNvSpPr) {
            pugi::xml_attribute txBox = cNvSpPr.attribute("txBox");
            if (txBox &&
                (std::strcmp(txBox.as_string(""), "1") == 0 ||
                 std::strcmp(txBox.as_string(""), "true") == 0)) {
                return "textbox";
            }
        }

        // Fallback: name contains TextBox
        pugi::xml_node cNvPr = nvSpPr.child("p:cNvPr");
        if (cNvPr) {
            std::string name = cNvPr.attribute("name").as_string("");
            if (name.find("TextBox") != std::string::npos) {
                return "textbox";
            }
        }
    }

    pugi::xml_node prstGeom = shapeNode.child("p:spPr").child("a:prstGeom");
    if (prstGeom) {
        const std::string preset = ToLowerCopy(prstGeom.attribute("prst").as_string(""));
        if (preset == "line" ||
            preset == "lineinv" ||
            preset.find("connector") != std::string::npos) {
            return "line";
        }
    }

    return "autoshape";
}

bool ElementFactory::HasText(pugi::xml_node shapeNode) {
    pugi::xml_node txBody = shapeNode.child("p:txBody");
    if (!txBody) {
        return false;
    }

    // 检查是否有文本内容
    for (pugi::xml_node para : txBody.children("a:p")) {
        for (pugi::xml_node run : para.children("a:r")) {
            pugi::xml_node text = run.child("a:t");
            if (text && text.text() && strlen(text.text().as_string()) > 0) {
                return true;
            }
        }
    }

    return false;
}

bool ElementFactory::IsPlaceholder(pugi::xml_node shapeNode) {
    pugi::xml_node nvSpPr = shapeNode.child("p:nvSpPr");
    if (nvSpPr) {
        pugi::xml_node nvPr = nvSpPr.child("p:nvPr");
        if (nvPr) {
            pugi::xml_node ph = nvPr.child("p:ph");
            if (ph) {
                return true;
            }
        }
    }
    return false;
}

} // namespace OfficeHelper
