#include "core/readers/slide_reader.hpp"

#include "elements/element_factory.hpp"
#include "elements/group_element.hpp"
#include "elements/picture_element.hpp"
#include "core/title/title_config_manager.hpp"
#include "core/title/title_detector.hpp"
#include "utils/logger.hpp"
#include "utils/zip_archive.hpp"

#include <pugixml.hpp>
#include <utility>

// 前向声明
namespace OfficeHelper {
class ComInteropFontSizeReader;
}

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

namespace OfficeHelper {

SlideReader::SlideReader() = default;

void SlideReader::SetComInteropFontSizeReader(ComInteropFontSizeReader* reader) {
    comInteropFontSizeReader_ = reader;
}

void SlideReader::SetPresentationFilePath(const std::string& filePath) {
    presentationFilePath_ = filePath;
}

void SlideReader::SetCurrentPartPath(const std::string& partPath) {
    currentPartPath_ = partPath;
}

std::vector<std::shared_ptr<BaseElement>> SlideReader::ReadSlide(
    pugi::xml_document& slideDoc,
    int slideIndex,
    ZipArchive& zip
) {
    Logger::LogEnter(
        LogLayer::Core,
        "SlideReader",
        "ReadSlide",
        "slideIndex=" + std::to_string(slideIndex)
    );

    std::vector<std::shared_ptr<BaseElement>> elements;
    TitleConfigManager::Instance().EnsureLoaded();

    try {
        // 查找 cSld (common slide data)
        pugi::xpath_node cSld = slideDoc.select_node("//p:cSld");
        if (!cSld.node()) {
            Logger::Log(
                LogLevel::Warning,
                LogLayer::Core,
                ProcessNode::Step,
                "SlideReader",
                "ReadSlide",
                "cSld node not found"
            );
            Logger::LogExit(
                LogLayer::Core,
                "SlideReader",
                "ReadSlide",
                "empty result"
            );
            return elements;
        }

        // 查找 spTree (shape tree)
        pugi::xml_node spTree = cSld.node().child("p:spTree");
        if (!spTree) {
            Logger::Log(
                LogLevel::Warning,
                LogLayer::Core,
                ProcessNode::Step,
                "SlideReader",
                "ReadSlide",
                "spTree node not found"
            );
            Logger::LogExit(
                LogLayer::Core,
                "SlideReader",
                "ReadSlide",
                "empty result"
            );
            return elements;
        }

        // 读取形状树
        elements = ReadShapeTree(spTree, zip, slideIndex, 0);

        Logger::LogStep(
            LogLayer::Core,
            "SlideReader",
            "ReadSlide",
            "Read " + std::to_string(elements.size()) + " elements"
        );
        Logger::LogExit(
            LogLayer::Core,
            "SlideReader",
            "ReadSlide",
            "success"
        );

    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Core,
            "SlideReader",
            "ReadSlide",
            std::string("Error while reading slide: ") + ex.what()
        );
        Logger::LogExit(
            LogLayer::Core,
            "SlideReader",
            "ReadSlide",
            "failed"
        );
    }

    return elements;
}

std::vector<std::shared_ptr<BaseElement>> SlideReader::ReadShapeTree(
    pugi::xml_node shapeTree,
    ZipArchive& zip,
    int slideIndex,
    int depth
) {
    Logger::LogEnter(
        LogLayer::Core,
        "SlideReader",
        "ReadShapeTree",
        "slideIndex=" + std::to_string(slideIndex)
    );

    std::vector<std::shared_ptr<BaseElement>> elements;

    if (!shapeTree) {
        Logger::LogExit(
            LogLayer::Core,
            "SlideReader",
            "ReadShapeTree",
            "empty result"
        );
        return elements;
    }

    // 遍历所有子元素
    for (pugi::xml_node child : shapeTree.children()) {
        try {
            const std::string nodeName = GetLocalName(child.name());

            // 处理 Shape / ConnectionShape (sp / cxnSp)
            if (nodeName == "sp" || nodeName == "cxnSp") {
                auto element = ElementFactory::CreateFromShape(
                    child, zip, comInteropFontSizeReader_, slideIndex
                );
                if (element) {
                    TitleDetector::DetectTitle(element);
                    elements.push_back(element);
                }
            }
            // 处理 Picture (pic)
            else if (nodeName == "pic") {
                auto element = std::make_shared<PictureElement>();
                element->InitializeFromPicture(
                    child,
                    zip,
                    comInteropFontSizeReader_,
                    slideIndex,
                    depth == 0,
                    currentPartPath_
                );
                TitleDetector::DetectTitle(element);
                elements.push_back(element);
            }
            // 处理 GroupShape (grpSp)
            else if (nodeName == "grpSp") {
                auto groupElement = std::make_shared<GroupElement>();
                groupElement->InitializeFromGroupShape(
                    child, zip, comInteropFontSizeReader_, slideIndex
                );

                pugi::xml_node groupShapeTree = child.child("p:spTree");
                auto childElements = groupShapeTree
                    ? ReadShapeTree(groupShapeTree, zip, slideIndex, depth + 1)
                    : ReadShapeTree(child, zip, slideIndex, depth + 1);
                groupElement->SetChildren(std::move(childElements));
                elements.push_back(groupElement);
            }
            // 处理 GraphicFrame (表格)
            else if (nodeName == "graphicFrame") {
                auto element = ElementFactory::CreateFromGraphicFrame(
                    child, zip, comInteropFontSizeReader_, slideIndex
                );
                if (element) {
                    TitleDetector::DetectTitle(element);
                    elements.push_back(element);
                }
            }
            // 处理兼容层中的嵌套 ShapeTree
            else if (nodeName == "spTree") {
                auto nestedElements = ReadShapeTree(child, zip, slideIndex, depth + 1);
                for (const auto& nestedElement : nestedElements) {
                    elements.push_back(nestedElement);
                }
            }

        } catch (const std::exception& ex) {
            Logger::LogError(
                LogLayer::Core,
                "SlideReader",
                "ReadShapeTree",
                std::string("Error while reading shape: ") + ex.what()
            );
        }
    }

    Logger::LogExit(
        LogLayer::Core,
        "SlideReader",
        "ReadShapeTree",
        "Read " + std::to_string(elements.size()) + " elements"
    );

    return elements;
}

} // namespace OfficeHelper
