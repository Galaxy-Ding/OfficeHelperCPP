#include "core/readers/presentation_reader.hpp"
#include "core/readers/slide_reader.hpp"
#include "core/readers/style_reader.hpp"
#include "components/text_component.hpp"
#include "elements/group_element.hpp"
#include "utils/zip_archive.hpp"
#include "utils/unit_converter.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include <pugixml.hpp>
#include <filesystem>
#include <algorithm>
#include <vector>
#include <cctype>

namespace {

std::string NormalizeZipPath(const std::string& rawPath) {
    if (rawPath.empty()) {
        return "";
    }

    std::string path = rawPath;
    std::replace(path.begin(), path.end(), '\\', '/');
    while (!path.empty() && path.front() == '/') {
        path.erase(path.begin());
    }

    std::filesystem::path fsPath(path);
    std::string normalized = fsPath.lexically_normal().generic_string();
    std::replace(normalized.begin(), normalized.end(), '\\', '/');

    while (!normalized.empty() && normalized.front() == '/') {
        normalized.erase(normalized.begin());
    }
    while (normalized.rfind("./", 0) == 0) {
        normalized = normalized.substr(2);
    }
    if (normalized == ".") {
        return "";
    }
    return normalized;
}

std::string NormalizeIdPath(const std::string& rawPath) {
    if (rawPath.empty()) {
        return "";
    }
    if (rawPath.front() == '/') {
        return NormalizeZipPath(rawPath.substr(1));
    }
    return NormalizeZipPath(rawPath);
}

std::string ToPartPathForReader(const std::string& rawPath) {
    const std::string normalized = NormalizeZipPath(rawPath);
    if (normalized.rfind("ppt/", 0) == 0) {
        return normalized.substr(4);
    }
    return normalized;
}

std::string ResolveRelationshipTarget(
    const std::string& sourceFile,
    const std::string& target
) {
    if (target.empty()) {
        return "";
    }

    // Skip external targets such as http://... or https://...
    if (target.find("://") != std::string::npos) {
        return "";
    }

    std::string normalizedTarget = target;
    std::replace(normalizedTarget.begin(), normalizedTarget.end(), '\\', '/');
    if (!normalizedTarget.empty() && normalizedTarget.front() == '/') {
        return NormalizeZipPath(normalizedTarget);
    }

    std::filesystem::path sourcePath = std::filesystem::path(NormalizeZipPath(sourceFile));
    std::filesystem::path sourceDir = sourcePath.parent_path();
    std::filesystem::path combined = sourceDir / normalizedTarget;
    return NormalizeZipPath(combined.generic_string());
}

std::string FileStemFromPath(const std::string& path) {
    return std::filesystem::path(path).stem().string();
}

std::string ReadCommonSlideName(
    const pugi::xml_document& doc,
    const std::string& fallback
) {
    pugi::xpath_node cSld = doc.select_node("//p:cSld");
    if (cSld.node()) {
        const std::string name = cSld.node().attribute("name").as_string("");
        if (!name.empty()) {
            return name;
        }
    }
    if (fallback.find("slideMaster") != std::string::npos) {
        return "幻灯片母版";
    }
    return fallback;
}

std::vector<std::string> ExtractLayoutPlaceholders(const pugi::xml_document& layoutDoc) {
    std::vector<std::string> placeholders;
    pugi::xpath_node_set phNodes = layoutDoc.select_nodes("//p:ph");
    for (const pugi::xpath_node& node : phNodes) {
        const pugi::xml_node ph = node.node();
        const std::string typeValue = ph.attribute("type").as_string("");
        if (typeValue.empty()) {
            continue;
        }
        // Keep consistent with legacy C# output format.
        placeholders.push_back("PlaceholderValues { }");
    }

    return placeholders;
}

std::string FindRelationshipTargetByType(
    OfficeHelper::ZipArchive& zip,
    const std::string& sourceFile,
    const std::string& typeKeyword
) {
    std::string relsPath = zip.ReadRelationship(sourceFile, typeKeyword);
    if (relsPath.empty()) {
        return "";
    }

    std::string relsContent = zip.ReadFile(relsPath);
    if (relsContent.empty()) {
        return "";
    }

    pugi::xml_document relsDoc;
    if (!relsDoc.load_string(relsContent.c_str())) {
        return "";
    }

    for (const pugi::xpath_node& relationship : relsDoc.select_nodes("//Relationship")) {
        const pugi::xml_node relNode = relationship.node();
        const std::string relType = relNode.attribute("Type").as_string("");
        if (relType.find(typeKeyword) == std::string::npos) {
            continue;
        }

        const std::string target = relNode.attribute("Target").as_string("");
        return ResolveRelationshipTarget(sourceFile, target);
    }

    return "";
}

std::vector<std::string> FindOrderedLayoutTargets(
    OfficeHelper::ZipArchive& zip,
    const std::string& masterPath
) {
    std::vector<std::string> layoutPaths;
    const std::string relsPath = zip.ReadRelationship(masterPath, "");
    if (relsPath.empty()) {
        return layoutPaths;
    }

    const std::string relsContent = zip.ReadFile(relsPath);
    if (relsContent.empty()) {
        return layoutPaths;
    }

    pugi::xml_document relsDoc;
    if (!relsDoc.load_string(relsContent.c_str())) {
        return layoutPaths;
    }

    for (const pugi::xpath_node& relationship : relsDoc.select_nodes("//Relationship")) {
        const pugi::xml_node relNode = relationship.node();
        const std::string relType = relNode.attribute("Type").as_string("");
        if (relType.find("slideLayout") == std::string::npos) {
            continue;
        }

        const std::string target = relNode.attribute("Target").as_string("");
        const std::string resolved = ResolveRelationshipTarget(masterPath, target);
        if (!resolved.empty()) {
            layoutPaths.push_back(resolved);
        }
    }

    return layoutPaths;
}

std::string TrimCopy(const std::string& value) {
    size_t begin = 0;
    while (begin < value.size() && std::isspace(static_cast<unsigned char>(value[begin]))) {
        ++begin;
    }
    size_t end = value.size();
    while (end > begin && std::isspace(static_cast<unsigned char>(value[end - 1]))) {
        --end;
    }
    return value.substr(begin, end - begin);
}

std::string RemoveWhitespace(const std::string& value) {
    std::string result;
    result.reserve(value.size());
    for (char c : value) {
        if (!std::isspace(static_cast<unsigned char>(c))) {
            result.push_back(c);
        }
    }
    return result;
}

struct TitleCandidate {
    std::string text;
    std::string shapeName;
    int level = 0;
    int index = -1;
};

void CollectTitleCandidatesRecursive(
    const std::vector<std::shared_ptr<OfficeHelper::BaseElement>>& elements,
    int& runningIndex,
    TitleCandidate& level1,
    TitleCandidate& level2
) {
    for (const auto& element : elements) {
        if (!element) {
            continue;
        }

        const int currentIndex = runningIndex++;
        auto textComponent = element->GetComponent<OfficeHelper::TextComponent>();
        if (textComponent && textComponent->hasText) {
            const std::string text = TrimCopy(textComponent->textContent);
            if (!text.empty()) {
                if (element->titleDetection.level == 1 && level1.index < 0) {
                    level1 = {text, element->name, 1, currentIndex};
                } else if (element->titleDetection.level == 2 && level2.index < 0) {
                    level2 = {text, element->name, 2, currentIndex};
                }
            }
        }

        auto groupElement = std::dynamic_pointer_cast<OfficeHelper::GroupElement>(element);
        if (groupElement) {
            CollectTitleCandidatesRecursive(
                groupElement->GetChildren(),
                runningIndex,
                level1,
                level2
            );
        }
    }
}

void ExtractSlideTitleInfo(
    const std::vector<std::shared_ptr<OfficeHelper::BaseElement>>& elements,
    std::string& title,
    std::string& subTitle,
    std::string& secondTitle,
    int& titleShapeIndex,
    std::string& titleShapeName,
    int& titleLevel
) {
    TitleCandidate level1;
    TitleCandidate level2;
    int runningIndex = 0;
    CollectTitleCandidatesRecursive(elements, runningIndex, level1, level2);

    if (level1.index >= 0) {
        title = level1.text;
        titleShapeIndex = level1.index;
        titleShapeName = level1.shapeName;
        titleLevel = 1;
    }

    if (level2.index >= 0) {
        subTitle = level2.text;
        secondTitle = RemoveWhitespace(level2.text);
    }
}

} // namespace

namespace OfficeHelper {

PresentationReader::PresentationReader()
    : slideReader_(std::make_unique<SlideReader>())
    , styleReader_(std::make_unique<StyleReader>()) {
}

PresentationReader::~PresentationReader() = default;

std::unique_ptr<PresentationInfo> PresentationReader::ReadPresentation(
    const std::string& filePath
) {
    Logger::LogEnter(LogLayer::Core, "PresentationReader", "ReadPresentation",
        "filePath=" + filePath);
    
    auto info = std::make_unique<PresentationInfo>();
    
    try {
        Logger::LogStart(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "开始读取演示文稿: " + filePath);
        
        // 1. 检查文件是否存在
        if (!PathCompat::Exists(filePath)) {
            info->error = "文件不存在: " + PathCompat::NormalizeToUtf8(filePath);
            Logger::LogError(LogLayer::Core, "PresentationReader", "ReadPresentation",
                info->error);
            Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "失败");
            return info;
        }
        
        // 2. 打开 ZIP 文件
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "打开 ZIP 文件");
        const std::string inputUtf8 = PathCompat::ToUtf8String(PathCompat::ForRead(filePath));
        ZipArchive zip(inputUtf8);
        if (!zip.IsValid()) {
            info->error = "无法打开 PPTX 文件";
            Logger::LogError(LogLayer::Core, "PresentationReader", "ReadPresentation",
                info->error);
            Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "失败");
            return info;
        }
        
        // 3. 读取 ppt/presentation.xml
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "读取 presentation.xml");
        std::string presentationXml = zip.ReadFile("ppt/presentation.xml");
        if (presentationXml.empty()) {
            info->error = "无法读取 ppt/presentation.xml";
            Logger::LogError(LogLayer::Core, "PresentationReader", "ReadPresentation",
                info->error);
            Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "失败");
            return info;
        }
        
        // 4. 解析 presentation.xml
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "解析 XML 文档");
        pugi::xml_document presentationDoc;
        pugi::xml_parse_result parseResult = presentationDoc.load_string(presentationXml.c_str());
        if (!parseResult) {
            info->error = "解析 ppt/presentation.xml 失败: " + std::string(parseResult.description());
            Logger::LogError(LogLayer::Core, "PresentationReader", "ReadPresentation",
                info->error);
            Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "失败");
            return info;
        }
        
        // 5. 设置命名空间
        pugi::xml_node root = presentationDoc.document_element();
        
        // 6. Read slide size
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "Read slide size");
        ReadSlideSize(root, *info);
        
        // 7. Read master slides
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "Read master slides");
        ReadMasterSlides(zip, root, *info);
        
        // 8. Read content slides
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "Read content slides");
        ReadContentSlides(zip, root, *info);
        
        info->slideCount = static_cast<int>(info->slides.size());
        
        Logger::LogEnd(LogLayer::Core, "PresentationReader", "ReadPresentation",
            "Finished reading presentation, total slides: " + std::to_string(info->slideCount));
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "成功");
        
    } catch (const std::exception& ex) {
        info->error = "读取演示文稿时出错: " + std::string(ex.what());
        Logger::LogError(LogLayer::Core, "PresentationReader", "ReadPresentation",
            info->error);
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadPresentation", "失败");
    }
    
    return info;
}

void PresentationReader::ReadSlideSize(pugi::xml_node presentationDoc, PresentationInfo& info) {
    Logger::LogEnter(LogLayer::Core, "PresentationReader", "ReadSlideSize", "");
    
    // Find sldSz node
    pugi::xpath_node slideSize = presentationDoc.select_node("//p:sldSz");
    if (!slideSize.node()) {
        Logger::Log(LogLevel::Warning, LogLayer::Core, ProcessNode::Step,
            "PresentationReader", "ReadSlideSize",
            "sldSz node not found, using default size");
        info.slideWidth = 25.4f;  // default 10 inch = 25.4 cm
        info.slideHeight = 19.05f; // default 7.5 inch = 19.05 cm
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadSlideSize", "use default value");
        return;
    }
    
    // Read size (EMU)
    int64_t cx = slideSize.node().attribute("cx").as_llong(0);
    int64_t cy = slideSize.node().attribute("cy").as_llong(0);
    
    if (cx > 0 && cy > 0) {
        info.slideWidth = static_cast<float>(UnitConverter::EmuToCm(cx));
        info.slideHeight = static_cast<float>(UnitConverter::EmuToCm(cy));
        
        Logger::LogStep(LogLayer::Core, "PresentationReader", "ReadSlideSize",
            "Size: " + std::to_string(info.slideWidth) + " x " + std::to_string(info.slideHeight) + " cm");
    } else {
        Logger::Log(LogLevel::Warning, LogLayer::Core, ProcessNode::Step,
            "PresentationReader", "ReadSlideSize",
            "Invalid size, using default size");
        info.slideWidth = 25.4f;
        info.slideHeight = 19.05f;
    }
    
    Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadSlideSize", "成功");
}

void PresentationReader::ReadMasterSlides(
    ZipArchive& zip,
    pugi::xml_node presentationDoc,
    PresentationInfo& info
) {
    Logger::LogEnter(LogLayer::Core, "PresentationReader", "ReadMasterSlides", "");

    pugi::xpath_node_set masterIdNodes = presentationDoc.select_nodes("//p:sldMasterId");
    int masterCount = 0;

    for (const pugi::xpath_node& masterXPathNode : masterIdNodes) {
        const pugi::xml_node masterNode = masterXPathNode.node();
        const std::string masterRid = masterNode.attribute("r:id").as_string("");
        if (masterRid.empty()) {
            continue;
        }

        const std::string masterPath = ParseRelationship(
            zip,
            "ppt/presentation.xml",
            masterRid
        );
        if (masterPath.empty()) {
            continue;
        }

        const std::string masterXml = zip.ReadFile(masterPath);
        if (masterXml.empty()) {
            continue;
        }

        pugi::xml_document masterDoc;
        if (!masterDoc.load_string(masterXml.c_str())) {
            continue;
        }

        MasterSlideInfo masterInfo;
        masterInfo.masterId = "/" + NormalizeZipPath(masterPath);
        masterInfo.masterName = ReadCommonSlideName(masterDoc, FileStemFromPath(masterPath));
        slideReader_->SetCurrentPartPath(ToPartPathForReader(masterPath));
        masterInfo.shapes = slideReader_->ReadSlide(masterDoc, -1, zip);
        std::string unusedTitle;
        std::string unusedSubTitle;
        std::string unusedSecondTitle;
        int unusedShapeIndex = -1;
        std::string unusedShapeName;
        int unusedTitleLevel = 0;
        ExtractSlideTitleInfo(
            masterInfo.shapes,
            unusedTitle,
            unusedSubTitle,
            unusedSecondTitle,
            unusedShapeIndex,
            unusedShapeName,
            unusedTitleLevel
        );
        std::vector<std::string> orderedLayoutPaths = FindOrderedLayoutTargets(zip, masterPath);
        if (orderedLayoutPaths.empty()) {
            // Fallback to XML id list when relationship ordering is unavailable.
            pugi::xpath_node_set layoutIdNodes = masterDoc.select_nodes("//p:sldLayoutId");
            for (const pugi::xpath_node& layoutXPathNode : layoutIdNodes) {
                const pugi::xml_node layoutIdNode = layoutXPathNode.node();
                const std::string layoutRid = layoutIdNode.attribute("r:id").as_string("");
                if (layoutRid.empty()) {
                    continue;
                }
                const std::string layoutPath = ParseRelationship(zip, masterPath, layoutRid);
                if (!layoutPath.empty()) {
                    orderedLayoutPaths.push_back(layoutPath);
                }
            }
        }

        int layoutIndex = 1;
        for (const std::string& layoutPath : orderedLayoutPaths) {
            const std::string layoutXml = zip.ReadFile(layoutPath);
            if (layoutXml.empty()) {
                ++layoutIndex;
                continue;
            }

            pugi::xml_document layoutDoc;
            if (!layoutDoc.load_string(layoutXml.c_str())) {
                ++layoutIndex;
                continue;
            }

            LayoutInfo layoutInfo;
            layoutInfo.layoutIndex = layoutIndex;
            layoutInfo.layoutId = "/" + NormalizeZipPath(layoutPath);
            layoutInfo.layoutName = ReadCommonSlideName(layoutDoc, FileStemFromPath(layoutPath));
            layoutInfo.placeholders = ExtractLayoutPlaceholders(layoutDoc);
            slideReader_->SetCurrentPartPath(ToPartPathForReader(layoutPath));
            layoutInfo.shapes = slideReader_->ReadSlide(layoutDoc, -1, zip);
            ExtractSlideTitleInfo(
                layoutInfo.shapes,
                layoutInfo.title,
                layoutInfo.subTitle,
                layoutInfo.secondTitle,
                unusedShapeIndex,
                unusedShapeName,
                unusedTitleLevel
            );

            masterInfo.layouts.push_back(std::move(layoutInfo));
            ++layoutIndex;
        }

        info.masterSlides.push_back(std::move(masterInfo));
        ++masterCount;
    }

    Logger::LogStep(
        LogLayer::Core,
        "PresentationReader",
        "ReadMasterSlides",
        "Read " + std::to_string(masterCount) + " master slides"
    );
    Logger::LogExit(LogLayer::Core, "PresentationReader", "ReadMasterSlides", "成功");
}

void PresentationReader::ReadContentSlides(
    ZipArchive& zip,
    pugi::xml_node presentationDoc,
    PresentationInfo& info
) {
    Logger::LogEnter(LogLayer::Core, "PresentationReader", "ReadContentSlides", "");
    
    // 查找所有幻灯片 ID
    pugi::xpath_node_set slideIds = presentationDoc.select_nodes("//p:sldId");
    
    for (size_t i = 0; i < slideIds.size(); ++i) {
        const int slideIndex = static_cast<int>(i);
        const pugi::xpath_node xpathNode = slideIds[i];
        pugi::xml_node slideIdNode = xpathNode.node();
        
        try {
            // 获取关系 ID
            std::string rId = slideIdNode.attribute("r:id").as_string("");
            if (rId.empty()) {
                Logger::Log(
                    LogLevel::Warning,
                    LogLayer::Core,
                    ProcessNode::Step,
                    "PresentationReader",
                    "ReadContentSlides",
                    std::string("Slide ") + std::to_string(slideIndex + 1) +
                        " relation ID is empty, skip"
                );
                continue;
            }
            
            // 读取关系文件找到实际的幻灯片文件
            std::string slideRelPath = ParseRelationship(
                zip,
                "ppt/presentation.xml",
                rId
            );
            if (slideRelPath.empty()) {
                Logger::Log(
                    LogLevel::Warning,
                    LogLayer::Core,
                    ProcessNode::Step,
                    "PresentationReader",
                    "ReadContentSlides",
                    std::string("Cannot find relation for slide ") +
                        std::to_string(slideIndex + 1) +
                        ", skip"
                );
                continue;
            }
            
            // 读取幻灯片 XML
            std::string slideXml = zip.ReadFile(slideRelPath);
            if (slideXml.empty()) {
                Logger::Log(
                    LogLevel::Warning,
                    LogLayer::Core,
                    ProcessNode::Step,
                    "PresentationReader",
                    "ReadContentSlides",
                    std::string("Cannot read XML of slide ") +
                        std::to_string(slideIndex + 1) +
                        ", skip"
                );
                continue;
            }
            
            // 解析幻灯片 XML
            pugi::xml_document slideDoc;
            pugi::xml_parse_result parseResult = slideDoc.load_string(
                slideXml.c_str()
            );
            if (!parseResult) {
                Logger::Log(
                    LogLevel::Warning,
                    LogLayer::Core,
                    ProcessNode::Step,
                    "PresentationReader",
                    "ReadContentSlides",
                    std::string("Failed to parse XML of slide ") +
                        std::to_string(slideIndex + 1) +
                        ", skip"
                );
                continue;
            }
            
            // 读取幻灯片元素
            auto slideInfo = std::make_unique<SlideInfo>();
            slideInfo->slideIndex = slideIndex;
            slideInfo->slideNumber = slideIndex + 1;
            slideReader_->SetCurrentPartPath(ToPartPathForReader(slideRelPath));
            slideInfo->elements = slideReader_->ReadSlide(
                slideDoc,
                slideIndex,
                zip
            );

            // 回填布局和母版信息（如果可解析）
            const std::string slideLayoutPath = FindRelationshipTargetByType(
                zip,
                slideRelPath,
                "slideLayout"
            );
            if (!slideLayoutPath.empty()) {
                const std::string normalizedLayoutPath = NormalizeZipPath(slideLayoutPath);
                bool mapped = false;

                for (size_t masterPos = 0; masterPos < info.masterSlides.size(); ++masterPos) {
                    const auto& masterInfo = info.masterSlides[masterPos];
                    for (const auto& layoutInfo : masterInfo.layouts) {
                        if (NormalizeIdPath(layoutInfo.layoutId) != normalizedLayoutPath) {
                            continue;
                        }

                        slideInfo->layoutName = layoutInfo.layoutName;
                        slideInfo->layoutIndex = layoutInfo.layoutIndex;
                        slideInfo->masterId = masterInfo.masterId;
                        slideInfo->masterName = masterInfo.masterName;
                        slideInfo->designIndex = static_cast<int>(masterPos) + 1;
                        slideInfo->masterIndex = slideInfo->designIndex;
                        if (slideInfo->title.empty()) {
                            slideInfo->title = layoutInfo.title;
                        }
                        if (slideInfo->subTitle.empty()) {
                            slideInfo->subTitle = layoutInfo.subTitle;
                        }
                        if (slideInfo->secondTitle.empty()) {
                            slideInfo->secondTitle = layoutInfo.secondTitle;
                        }
                        mapped = true;
                        break;
                    }
                    if (mapped) {
                        break;
                    }
                }

                if (!mapped) {
                    const std::string layoutXml = zip.ReadFile(slideLayoutPath);
                    if (!layoutXml.empty()) {
                        pugi::xml_document layoutDoc;
                        if (layoutDoc.load_string(layoutXml.c_str())) {
                            slideInfo->layoutName = ReadCommonSlideName(
                                layoutDoc,
                                FileStemFromPath(slideLayoutPath)
                            );
                        }
                    }

                    const std::string masterPath = FindRelationshipTargetByType(
                        zip,
                        slideLayoutPath,
                        "slideMaster"
                    );
                    if (!masterPath.empty()) {
                        slideInfo->masterId = "/" + NormalizeZipPath(masterPath);
                        for (size_t masterPos = 0; masterPos < info.masterSlides.size(); ++masterPos) {
                            const auto& masterInfo = info.masterSlides[masterPos];
                            if (NormalizeIdPath(masterInfo.masterId) == NormalizeZipPath(masterPath)) {
                                slideInfo->masterName = masterInfo.masterName;
                                slideInfo->designIndex = static_cast<int>(masterPos) + 1;
                                slideInfo->masterIndex = slideInfo->designIndex;
                                break;
                            }
                        }
                    }
                }
            }

            ExtractSlideTitleInfo(
                slideInfo->elements,
                slideInfo->title,
                slideInfo->subTitle,
                slideInfo->secondTitle,
                slideInfo->titleShapeIndex,
                slideInfo->titleShapeName,
                slideInfo->titleLevel
            );
            if (slideInfo->title.empty() || slideInfo->subTitle.empty()) {
                for (size_t masterPos = 0; masterPos < info.masterSlides.size(); ++masterPos) {
                    const auto& masterInfo = info.masterSlides[masterPos];
                    if (slideInfo->masterIndex > 0 &&
                        static_cast<int>(masterPos) + 1 != slideInfo->masterIndex) {
                        continue;
                    }
                    bool filled = false;
                    for (const auto& layoutInfo : masterInfo.layouts) {
                        if (layoutInfo.layoutIndex != slideInfo->layoutIndex) {
                            continue;
                        }
                        if (slideInfo->title.empty()) {
                            slideInfo->title = layoutInfo.title;
                        }
                        if (slideInfo->subTitle.empty()) {
                            slideInfo->subTitle = layoutInfo.subTitle;
                        }
                        if (slideInfo->secondTitle.empty()) {
                            slideInfo->secondTitle = layoutInfo.secondTitle;
                        }
                        filled = true;
                        break;
                    }
                    if (filled) {
                        break;
                    }
                }
            }
            
            const auto elementCount = slideInfo->elements.size();
            info.slides.push_back(std::move(slideInfo));
            
            Logger::LogStep(
                LogLayer::Core,
                "PresentationReader",
                "ReadContentSlides",
                std::string("Successfully read slide ") +
                    std::to_string(slideIndex + 1) +
                    ", contains " +
                    std::to_string(elementCount) +
                    " elements"
            );
            
        } catch (const std::exception& ex) {
            Logger::LogError(
                LogLayer::Core,
                "PresentationReader",
                "ReadContentSlides",
                std::string("Error while reading slide ") +
                    std::to_string(slideIndex + 1) +
                    ": " +
                    ex.what()
            );
        }
    }
    
    Logger::LogExit(
        LogLayer::Core,
        "PresentationReader",
        "ReadContentSlides",
        std::string("Successfully read ") +
            std::to_string(info.slides.size()) +
            " slides"
    );
}

std::string PresentationReader::ParseRelationship(
    ZipArchive& zip,
    const std::string& sourceFile,
    const std::string& relationshipId
) {
    Logger::LogEnter(LogLayer::Core, "PresentationReader", "ParseRelationship",
        "sourceFile=" + sourceFile + ", relationshipId=" + relationshipId);
    
    // 读取关系文件
    std::string relsPath = zip.ReadRelationship(sourceFile, relationshipId);
    if (relsPath.empty()) {
        Logger::LogError(LogLayer::Core, "PresentationReader", "ParseRelationship",
            "无法读取关系文件");
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", "失败");
        return "";
    }
    
    // 读取关系文件内容
    std::string relsContent = zip.ReadFile(relsPath);
    if (relsContent.empty()) {
        Logger::LogError(LogLayer::Core, "PresentationReader", "ParseRelationship",
            "关系文件内容为空");
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", "失败");
        return "";
    }
    
    // 解析关系文件 XML
    pugi::xml_document relsDoc;
    pugi::xml_parse_result parseResult = relsDoc.load_string(relsContent.c_str());
    if (!parseResult) {
        Logger::LogError(LogLayer::Core, "PresentationReader", "ParseRelationship",
            "解析关系文件失败");
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", "失败");
        return "";
    }
    
    // 查找指定的关系 ID
    std::string xpath = "//Relationship[@Id='" + relationshipId + "']";
    pugi::xpath_node relationship = relsDoc.select_node(xpath.c_str());
    if (!relationship.node()) {
        Logger::LogError(LogLayer::Core, "PresentationReader", "ParseRelationship",
            "未找到关系 ID: " + relationshipId);
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", "失败");
        return "";
    }
    
    // 获取 Target 属性
    std::string target = relationship.node().attribute("Target").as_string("");
    std::string resolvedTarget = ResolveRelationshipTarget(sourceFile, target);
    if (resolvedTarget.empty()) {
        Logger::LogError(LogLayer::Core, "PresentationReader", "ParseRelationship",
            "目标路径为空或为外部引用: " + target);
        Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", "失败");
        return "";
    }
    
    Logger::LogStep(LogLayer::Core, "PresentationReader", "ParseRelationship",
        "找到目标: " + resolvedTarget);
    Logger::LogExit(LogLayer::Core, "PresentationReader", "ParseRelationship", resolvedTarget);
    
    return resolvedTarget;
}

} // namespace OfficeHelper

