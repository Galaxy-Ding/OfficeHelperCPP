#include "core/writers/openxml_slide_writer.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"
#include "utils/openxml_helper.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>
#include <algorithm>
#include <filesystem>
#include <sstream>

namespace OfficeHelper {
namespace {

std::string NormalizeZipPath(const std::string& rawPath) {
    if (rawPath.empty()) {
        return "";
    }

    std::string path = rawPath;
    std::replace(path.begin(), path.end(), '\\', '/');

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

std::string ResolveRelationshipTarget(const std::string& sourceFile, const std::string& target) {
    if (target.empty()) {
        return "";
    }

    std::string normalizedTarget = target;
    std::replace(normalizedTarget.begin(), normalizedTarget.end(), '\\', '/');

    if (!normalizedTarget.empty() && normalizedTarget.front() == '/') {
        return NormalizeZipPath(normalizedTarget.substr(1));
    }

    std::filesystem::path sourcePath(NormalizeZipPath(sourceFile));
    std::filesystem::path sourceDir = sourcePath.parent_path();
    std::filesystem::path combined = sourceDir / normalizedTarget;
    return NormalizeZipPath(combined.generic_string());
}

bool StartsWith(const std::string& value, const std::string& prefix) {
    return value.rfind(prefix, 0) == 0;
}

std::string MakeRelativeTarget(const std::string& sourceFile, const std::string& targetFile) {
    std::filesystem::path sourcePath(NormalizeZipPath(sourceFile));
    std::filesystem::path sourceDir = sourcePath.parent_path();
    std::filesystem::path targetPath(NormalizeZipPath(targetFile));
    std::filesystem::path relative = targetPath.lexically_relative(sourceDir);

    std::string relativePath = NormalizeZipPath(relative.generic_string());
    if (!relativePath.empty()) {
        return relativePath;
    }

    return NormalizeZipPath(targetPath.generic_string());
}

} // namespace

OpenXmlSlideWriter::OpenXmlSlideWriter(
    ZipArchive* sourceZip,
    ZipArchiveWriter* targetZipWriter
)
    : sourceZip_(sourceZip)
    , targetZipWriter_(targetZipWriter)
    , shapeWriter_(std::make_unique<OpenXmlShapeWriter>())
    , nextRelationshipIdNumber_(1)
    , slideCounter_(1)
{
}

std::unique_ptr<pugi::xml_document> OpenXmlSlideWriter::CreateSlide(
    int slideIndex,
    const SlideJsonData* slideData,
    pugi::xml_document& presentationDoc
) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide",
        "slideIndex=" + std::to_string(slideIndex));
    
    try {
        // 1. 计算当前幻灯片路径并解析布局
        std::string slideRelationshipTarget = "slides/slide" + std::to_string(slideCounter_) + ".xml";
        std::string slideZipPath = "ppt/" + slideRelationshipTarget;
        bool isExistingSlide = sourceZip_ && sourceZip_->FileExists(slideZipPath);
        std::string layoutPath = ResolveLayout(slideData);

        // 2. 优先加载模板中的原始 slide（增量写回基础），失败再创建新文档
        std::unique_ptr<pugi::xml_document> slideDoc;
        if (isExistingSlide && sourceZip_) {
            std::string existingSlideXml = sourceZip_->ReadFile(slideZipPath);
            if (!existingSlideXml.empty()) {
                auto existingDoc = std::make_unique<pugi::xml_document>();
                if (existingDoc->load_string(existingSlideXml.c_str())) {
                    slideDoc = std::move(existingDoc);
                }
            }
        }

        if (!slideDoc) {
            slideDoc = CreateSlideDocument(layoutPath);
            if (!slideDoc) {
                Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide",
                    "创建幻灯片文档失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide", "失败");
                return nullptr;
            }

            // 新建 slide 时才从布局复制形状
            if (!layoutPath.empty() && sourceZip_) {
                auto layoutDoc = ReadLayoutFile(layoutPath);
                if (layoutDoc) {
                    CopyLayoutShapesToSlide(*slideDoc, *layoutDoc);
                }
            }
        }
        
        // 5. 新增幻灯片时，才更新 presentation.xml 与关系文件
        if (!isExistingSlide) {
            presentationChanged_ = true;
            std::string relationshipId = GetNextRelationshipId(presentationDoc);

            pugi::xml_node presentationNode = presentationDoc.document_element();
            pugi::xml_node sldIdLst = presentationNode.child("p:sldIdLst");
            if (!sldIdLst) {
                sldIdLst = OpenXmlHelper::CreateElement(
                    presentationNode,
                    "sldIdLst",
                    OpenXmlHelper::NS_PRESENTATION,
                    OpenXmlHelper::NS_PRESENTATION_PREFIX
                );
            }
            
            pugi::xml_node sldId = OpenXmlHelper::CreateElement(
                sldIdLst,
                "sldId",
                OpenXmlHelper::NS_PRESENTATION,
                OpenXmlHelper::NS_PRESENTATION_PREFIX
            );
            
            // 生成幻灯片 ID（从 256 开始，每个幻灯片递增）
            int64_t slideId = 256 + slideIndex;
            sldId.append_attribute("id").set_value(slideId);
            // 设置关系ID属性（r:id）
            std::string rIdAttrName = OpenXmlHelper::NS_RELATIONSHIPS_PREFIX + std::string(":id");
            sldId.append_attribute(rIdAttrName.c_str()).set_value(relationshipId.c_str());
            
            UpdatePresentationRelationship(
                relationshipId,
                slideRelationshipTarget,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
            );
        }

        // 7. 为每张幻灯片写入布局关系文件，确保布局映射与解析结果一致
        if (!layoutPath.empty()) {
            std::string normalizedLayoutPath = NormalizeZipPath(layoutPath);
            if (!StartsWith(normalizedLayoutPath, "ppt/")) {
                normalizedLayoutPath = NormalizeZipPath("ppt/" + normalizedLayoutPath);
            }

            std::string slideRelsPath = "ppt/slides/_rels/slide" + std::to_string(slideCounter_) + ".xml.rels";
            std::string layoutTarget = MakeRelativeTarget(slideZipPath, normalizedLayoutPath);

            pugi::xml_document slideRelsDoc;
            pugi::xml_node declaration = slideRelsDoc.append_child(pugi::node_declaration);
            declaration.append_attribute("version").set_value("1.0");

            pugi::xml_node relRoot = slideRelsDoc.append_child("Relationships");
            relRoot.append_attribute("xmlns").set_value(OpenXmlHelper::NS_RELATIONSHIPS);

            pugi::xml_node relNode = relRoot.append_child("Relationship");
            relNode.append_attribute("Id").set_value("rId1");
            relNode.append_attribute("Type").set_value(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
            );
            relNode.append_attribute("Target").set_value(layoutTarget.c_str());

            std::string slideRelsXml = OpenXmlHelper::DocumentToString(slideRelsDoc, true);
            if (!targetZipWriter_->WriteFile(slideRelsPath, slideRelsXml)) {
                Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "CreateSlide",
                    "写入幻灯片关系文件失败: " + slideRelsPath);
            }
        }
        
        slideCounter_++;
        
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide", "成功");
        return slideDoc;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide",
            "创建幻灯片失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CreateSlide", "失败");
        return nullptr;
    }
}

void OpenXmlSlideWriter::ClearSlideContent(pugi::xml_document& slideDoc) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "");
    
    try {
        pugi::xml_node slideNode = slideDoc.document_element();
        if (!slideNode) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ClearSlideContent",
                "幻灯片文档根节点不存在");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "失败");
            return;
        }
        
        // 查找 cSld (common slide data)
        pugi::xml_node cSld = slideNode.child("p:cSld");
        if (!cSld) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ClearSlideContent",
                "未找到 cSld 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "失败");
            return;
        }
        
        // 查找 spTree (shape tree)
        pugi::xml_node spTree = cSld.child("p:spTree");
        if (!spTree) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ClearSlideContent",
                "未找到 spTree 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "失败");
            return;
        }
        
        // 删除所有子形状节点（保留 spTree 本身）
        // 注意：只删除用户添加的形状，不删除母版形状
        int deletedCount = 0;
        std::vector<pugi::xml_node> toRemove;
        
        for (pugi::xml_node child : spTree.children()) {
            std::string nodeName = child.name();
            // 删除形状节点（sp, pic, grpSp, cxnSp, graphicFrame）
            if (nodeName == "p:sp" || nodeName == "p:pic" || nodeName == "p:grpSp" ||
                nodeName == "p:cxnSp" || nodeName == "p:graphicFrame") {
                toRemove.push_back(child);
            }
        }
        
        for (auto& node : toRemove) {
            spTree.remove_child(node);
            deletedCount++;
        }
        
        Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlSlideWriter", "ClearSlideContent",
            "清除幻灯片内容完成: 删除 " + std::to_string(deletedCount) + " 个形状");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "成功");
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent",
            "清除幻灯片内容失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ClearSlideContent", "失败");
    }
}

void OpenXmlSlideWriter::WriteSlides(
    const std::vector<SlideJsonData>& slides,
    pugi::xml_document& presentationDoc,
    std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>>& writtenSlides
) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides",
        "slides count=" + std::to_string(slides.size()));
    
    if (!targetZipWriter_ || !targetZipWriter_->IsValid()) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides",
            "ZIP 写入器无效");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides", "失败");
        return;
    }
    
    try {
        presentationChanged_ = false;
        for (size_t i = 0; i < slides.size(); i++) {
            const auto& slideData = slides[i];

            // 第1步优化：未改动页直接复用模板中的原始 XML，最大限度减少差异
            std::string currentSlideZipPath = "ppt/slides/slide" + std::to_string(slideCounter_) + ".xml";
            std::string currentSlideRelsPath = "ppt/slides/_rels/slide" + std::to_string(slideCounter_) + ".xml.rels";
            bool canReuseOriginalSlide = sourceZip_ && sourceZip_->IsValid()
                && !slideData.sourceSignature.empty()
                && slideData.sourceSignature == slideData.currentSignature
                && sourceZip_->FileExists(currentSlideZipPath);

            if (canReuseOriginalSlide) {
                bool copiedSlide = targetZipWriter_->CopyFileFromArchive(*sourceZip_, currentSlideZipPath);
                bool copiedRels = true;
                if (sourceZip_->FileExists(currentSlideRelsPath)) {
                    copiedRels = targetZipWriter_->CopyFileFromArchive(*sourceZip_, currentSlideRelsPath);
                }

                if (copiedSlide && copiedRels) {
                    Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlSlideWriter", "WriteSlides",
                        "复用未改动幻灯片: slide" + std::to_string(slideCounter_));
                    slideCounter_++;
                    continue;
                }

                Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "WriteSlides",
                    "复用未改动幻灯片失败，回退到重建: " + currentSlideZipPath);
            }
            
            // 创建或获取幻灯片
            auto slideDoc = CreateSlide(static_cast<int>(i), &slideData, presentationDoc);
            if (!slideDoc) {
                Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides",
                    "无法创建幻灯片 " + std::to_string(i + 1));
                continue;
            }
            
            // 清除幻灯片内容（如果需要）
            ClearSlideContent(*slideDoc);
            
            // 写入形状
            if (!slideData.shapes.empty()) {
                // 获取 spTree 节点
                pugi::xml_node slideNode = slideDoc->document_element();
                pugi::xml_node cSld = slideNode.child("p:cSld");
                if (!cSld) {
                    Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "WriteSlides",
                        "幻灯片 " + std::to_string(i + 1) + " 未找到 cSld 节点");
                    continue;
                }
                
                pugi::xml_node spTree = cSld.child("p:spTree");
                if (!spTree) {
                    // 创建 spTree 节点
                    spTree = OpenXmlHelper::CreateElement(
                        cSld,
                        "spTree",
                        OpenXmlHelper::NS_PRESENTATION,
                        OpenXmlHelper::NS_PRESENTATION_PREFIX
                    );
                }
                
                // 创建形状ID映射（用于连接线绑定）
                std::unordered_map<std::string, pugi::xml_node> shapeMapById;
                
                // 形状 ID 从 2 开始（1 通常保留）
                int32_t nextShapeId = 2;
                
                for (const auto& shapeData : slideData.shapes) {
                    pugi::xml_node shapeNode = shapeWriter_->CreateShape(
                        spTree,
                        shapeData,
                        nextShapeId,
                        &shapeMapById
                    );
                    
                    if (shapeNode) {
                        // 更新形状ID映射
                        if (!shapeData.id.empty()) {
                            shapeMapById[shapeData.id] = shapeNode;
                        }
                        
                        // 更新下一个形状ID
                        nextShapeId = OpenXmlHelper::GetNextShapeId(nextShapeId);
                    } else {
                        Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "WriteSlides",
                            "创建形状失败: " + shapeData.name);
                    }
                }
            }
            
            // 更新幻灯片文件
            std::string slideZipPath = "ppt/slides/slide" + std::to_string(slideCounter_ - 1) + ".xml";
            std::string slideXml = OpenXmlHelper::DocumentToString(*slideDoc, true);
            if (targetZipWriter_->WriteFile(slideZipPath, slideXml)) {
                // 保存已写入的幻灯片文档引用（移动所有权）
                writtenSlides[slideZipPath] = std::move(slideDoc);
            } else {
                Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides",
                    "写入幻灯片文件失败: " + slideZipPath);
            }
        }
        
        Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlSlideWriter", "WriteSlides",
            "成功写入 " + std::to_string(slides.size()) + " 张幻灯片");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides", "成功");
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides",
            "写入幻灯片失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "WriteSlides", "失败");
    }
}

std::string OpenXmlSlideWriter::ResolveLayout(const SlideJsonData* slideData) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "");
    
    if (!sourceZip_ || !sourceZip_->IsValid()) {
        Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
            "源 ZIP 归档无效，无法解析布局");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
        return "";
    }
    
    try {
        // 兼容旧工程：layout_index 直接映射 slideLayouts/slideLayout{N}.xml
        if (slideData && slideData->layoutIndex > 0) {
            std::string directLayoutPath = "ppt/slideLayouts/slideLayout" +
                std::to_string(slideData->layoutIndex) + ".xml";
            if (sourceZip_->FileExists(directLayoutPath)) {
                Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", directLayoutPath);
                return directLayoutPath;
            }
        }

        // 读取 presentation.xml
        std::string presentationXml = sourceZip_->ReadFile("ppt/presentation.xml");
        if (presentationXml.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "无法读取 presentation.xml");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        pugi::xml_document presentationDoc;
        if (!presentationDoc.load_string(presentationXml.c_str())) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "解析 presentation.xml 失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        // 查找母版
        std::string masterPath = FindMaster(
            slideData ? slideData->masterId : "",
            slideData ? slideData->masterName : ""
        );
        
        // 读取母版文件以获取布局列表
        if (masterPath.empty()) {
            // 使用默认母版
            masterPath = "slideMasters/master1.xml";
        }
        
        std::string normalizedMasterPath = ResolveRelationshipTarget("ppt/presentation.xml", masterPath);
        if (normalizedMasterPath.empty()) {
            normalizedMasterPath = NormalizeZipPath("ppt/" + masterPath);
        }

        std::string masterXml = sourceZip_->ReadFile(normalizedMasterPath);
        if (masterXml.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "无法读取母版文件: " + normalizedMasterPath);
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        pugi::xml_document masterDoc;
        if (!masterDoc.load_string(masterXml.c_str())) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "解析母版文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        // 读取母版的关系文件
        std::filesystem::path masterFsPath(normalizedMasterPath);
        std::string masterFileName = masterFsPath.filename().generic_string();
        std::string masterDir = masterFsPath.parent_path().generic_string();
        std::string masterRelsPath = masterDir + "/_rels/" + masterFileName + ".rels";
        
        std::string masterRelsXml = sourceZip_->ReadFile(masterRelsPath);
        if (masterRelsXml.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "无法读取母版关系文件");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        pugi::xml_document masterRelsDoc;
        if (!masterRelsDoc.load_string(masterRelsXml.c_str())) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "解析母版关系文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        // 查找布局关系
        pugi::xpath_node_set layouts = masterRelsDoc.select_nodes(
            "//Relationship[@Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout']"
        );
        
        if (layouts.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "ResolveLayout",
                "未找到布局关系");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
            return "";
        }
        
        // 如果提供了布局索引，使用索引查找
        if (slideData && slideData->layoutIndex > 0) {
            size_t layoutIndex = static_cast<size_t>(slideData->layoutIndex - 1); // 转换为 0-based
            if (layoutIndex < layouts.size()) {
                std::string target = layouts[layoutIndex].node().attribute("Target").as_string("");
                std::string layoutPath = ResolveRelationshipTarget(normalizedMasterPath, target);
                if (!layoutPath.empty()) {
                    Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", layoutPath);
                    return layoutPath;
                }
            }
        }
        
        // 如果提供了布局名称，使用名称查找
        if (slideData && !slideData->layoutName.empty()) {
            // 需要读取每个布局文件来获取名称
            for (pugi::xpath_node layoutRel : layouts) {
                std::string target = layoutRel.node().attribute("Target").as_string("");
                std::string layoutPath = ResolveRelationshipTarget(normalizedMasterPath, target);
                
                std::string layoutXml = sourceZip_->ReadFile(layoutPath);
                if (!layoutXml.empty()) {
                    pugi::xml_document layoutDoc;
                    if (layoutDoc.load_string(layoutXml.c_str())) {
                        // 查找布局名称（在 cSld 的 name 属性中，或通过其他方式）
                        // 注意：OpenXML 中布局名称可能存储在多个位置
                        // 这里简化处理，如果找不到精确匹配，使用第一个布局
                        // TODO: 完善布局名称匹配逻辑
                    }
                }
            }
        }
        
        // 使用第一个布局作为默认布局
        std::string target = layouts[0].node().attribute("Target").as_string("");
        std::string layoutPath = ResolveRelationshipTarget(normalizedMasterPath, target);
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", layoutPath);
        return layoutPath;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout",
            "解析布局失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "ResolveLayout", "空");
        return "";
    }
}

std::string OpenXmlSlideWriter::FindMaster(const std::string& masterId, const std::string& masterName) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster",
        "masterId=" + masterId + ", masterName=" + masterName);
    
    if (!sourceZip_ || !sourceZip_->IsValid()) {
        Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
            "源 ZIP 归档无效");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
        return "";
    }
    
    try {
        // 读取 presentation.xml
        std::string presentationXml = sourceZip_->ReadFile("ppt/presentation.xml");
        if (presentationXml.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
                "无法读取 presentation.xml");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
            return "";
        }
        
        pugi::xml_document presentationDoc;
        if (!presentationDoc.load_string(presentationXml.c_str())) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
                "解析 presentation.xml 失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
            return "";
        }
        
        // 读取 presentation.xml.rels
        std::string relsXml = sourceZip_->ReadFile("ppt/_rels/presentation.xml.rels");
        if (relsXml.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
                "无法读取 presentation.xml.rels");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
            return "";
        }
        
        pugi::xml_document relsDoc;
        if (!relsDoc.load_string(relsXml.c_str())) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
                "解析关系文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
            return "";
        }
        
        // 查找母版关系
        pugi::xpath_node_set masters = relsDoc.select_nodes(
            "//Relationship[@Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster']"
        );
        
        if (masters.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "FindMaster",
                "未找到母版关系");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
            return "";
        }
        
        // 如果提供了母版名称，尝试匹配
        if (!masterName.empty()) {
            for (pugi::xpath_node masterRel : masters) {
                std::string target = masterRel.node().attribute("Target").as_string("");
                std::string masterPath = ResolveRelationshipTarget("ppt/presentation.xml", target);
                
                std::string masterXml = sourceZip_->ReadFile(masterPath);
                if (!masterXml.empty()) {
                    pugi::xml_document masterDoc;
                    if (masterDoc.load_string(masterXml.c_str())) {
                        // TODO: 读取母版名称并匹配
                        // OpenXML 中母版名称可能存储在多个位置
                        // 这里简化处理，使用第一个母版
                    }
                }
            }
        }
        
        // 使用第一个母版作为默认母版
        std::string target = masters[0].node().attribute("Target").as_string("");
        std::string masterPath = ResolveRelationshipTarget("ppt/presentation.xml", target);
        if (StartsWith(masterPath, "ppt/")) {
            masterPath = masterPath.substr(4);
        }
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", masterPath);
        return masterPath;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster",
            "查找母版失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "FindMaster", "空");
        return "";
    }
}

std::string OpenXmlSlideWriter::GetNextRelationshipId(pugi::xml_document& presentationDoc) {
    // 读取现有的关系 ID，找到最大的数字
    int32_t maxId = 0;
    
    pugi::xml_node presentationNode = presentationDoc.document_element();
    if (presentationNode) {
        // 查找所有 sldId 节点
        pugi::xpath_node_set slideIds = presentationNode.select_nodes("//p:sldId[@r:id]");
        for (pugi::xpath_node xpathNode : slideIds) {
            std::string rId = xpathNode.node().attribute("r:id").as_string("");
            int32_t idNum = OpenXmlHelper::ExtractRelationshipIdNumber(rId);
            if (idNum > maxId) {
                maxId = idNum;
            }
        }
    }
    
    // 生成下一个关系 ID
    nextRelationshipIdNumber_ = std::max(nextRelationshipIdNumber_, maxId + 1);
    std::string relationshipId = OpenXmlHelper::GenerateRelationshipId(nextRelationshipIdNumber_);
    nextRelationshipIdNumber_++;
    
    return relationshipId;
}

void OpenXmlSlideWriter::UpdatePresentationRelationship(
    const std::string& relationshipId,
    const std::string& target,
    const std::string& type
) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
        "relationshipId=" + relationshipId + ", target=" + target);
    
    if (!sourceZip_ || !sourceZip_->IsValid()) {
        Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
            "源 ZIP 归档无效，无法更新关系文件");
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "失败");
        return;
    }
    
    try {
        // 读取现有的关系文件
        std::string relsPath = "ppt/_rels/presentation.xml.rels";
        std::string relsXml = sourceZip_->ReadFile(relsPath);
        
        pugi::xml_document relsDoc;
        if (relsXml.empty()) {
            // 创建新的关系文件
            auto relsDocPtr = OpenXmlHelper::CreateDocument(
                "Relationships",
                OpenXmlHelper::NS_RELATIONSHIPS,
                ""
            );
            if (!relsDocPtr) {
                Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
                    "创建关系文件失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "失败");
                return;
            }
            relsDoc = std::move(*relsDocPtr);
            pugi::xml_node root = relsDoc.document_element();
            OpenXmlHelper::SetNamespace(root, "", OpenXmlHelper::NS_RELATIONSHIPS);
        } else {
            if (!relsDoc.load_string(relsXml.c_str())) {
                Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
                    "解析关系文件失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "失败");
                return;
            }
        }
        
        pugi::xml_node root = relsDoc.document_element();
        
        // 检查关系 ID 是否已存在
        std::string xpath = "//Relationship[@Id='" + relationshipId + "']";
        pugi::xpath_node existing = root.select_node(xpath.c_str());
        
        if (existing.node()) {
            // 更新现有关系
            existing.node().attribute("Target").set_value(target.c_str());
            existing.node().attribute("Type").set_value(type.c_str());
        } else {
            // 添加新关系
            pugi::xml_node relationship = root.append_child("Relationship");
            relationship.append_attribute("Id").set_value(relationshipId.c_str());
            relationship.append_attribute("Type").set_value(type.c_str());
            relationship.append_attribute("Target").set_value(target.c_str());
        }
        
        // 写入关系文件
        std::string newRelsXml = OpenXmlHelper::DocumentToString(relsDoc, true);
        if (!targetZipWriter_->WriteFile(relsPath, newRelsXml)) {
            Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
                "写入关系文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "失败");
            return;
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "成功");
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship",
            "更新关系文件失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "UpdatePresentationRelationship", "失败");
    }
}

std::unique_ptr<pugi::xml_document> OpenXmlSlideWriter::ReadLayoutFile(const std::string& layoutPath) {
    if (!sourceZip_ || !sourceZip_->IsValid()) {
        return nullptr;
    }
    
    std::string normalizedLayoutPath = NormalizeZipPath(layoutPath);
    if (!StartsWith(normalizedLayoutPath, "ppt/")) {
        normalizedLayoutPath = NormalizeZipPath("ppt/" + normalizedLayoutPath);
    }

    std::string layoutXml = sourceZip_->ReadFile(normalizedLayoutPath);
    if (layoutXml.empty()) {
        return nullptr;
    }
    
    auto doc = std::make_unique<pugi::xml_document>();
    if (!doc->load_string(layoutXml.c_str())) {
        return nullptr;
    }
    
    return doc;
}

std::unique_ptr<pugi::xml_document> OpenXmlSlideWriter::CreateSlideDocument(const std::string& layoutPath) {
    auto doc = std::make_unique<pugi::xml_document>();

    pugi::xml_node declaration = doc->append_child(pugi::node_declaration);
    declaration.append_attribute("version").set_value("1.0");
    declaration.append_attribute("encoding").set_value("UTF-8");
    declaration.append_attribute("standalone").set_value("yes");

    pugi::xml_node slideNode = doc->append_child("p:sld");
    slideNode.append_attribute("xmlns:a").set_value(OpenXmlHelper::NS_DRAWING);
    slideNode.append_attribute("xmlns:r").set_value(OpenXmlHelper::NS_OFFICE_DOCUMENT);
    slideNode.append_attribute("xmlns:p").set_value(OpenXmlHelper::NS_PRESENTATION);
    
    // 创建 cSld (common slide data)
    pugi::xml_node cSld = OpenXmlHelper::CreateElement(
        slideNode,
        "cSld",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // 创建 spTree (shape tree)
    pugi::xml_node spTree = OpenXmlHelper::CreateElement(
        cSld,
        "spTree",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // 创建 nvGrpSpPr (non-visual group shape properties)
    pugi::xml_node nvGrpSpPr = OpenXmlHelper::CreateElement(
        spTree,
        "nvGrpSpPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
        nvGrpSpPr,
        "cNvPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    cNvPr.append_attribute("id").set_value(1);
    cNvPr.append_attribute("name").set_value("");
    
    pugi::xml_node cNvGrpSpPr = OpenXmlHelper::CreateElement(
        nvGrpSpPr,
        "cNvGrpSpPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    pugi::xml_node nvPr = OpenXmlHelper::CreateElement(
        nvGrpSpPr,
        "nvPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // 创建 grpSpPr (group shape properties)
    pugi::xml_node grpSpPr = OpenXmlHelper::CreateElement(
        spTree,
        "grpSpPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    pugi::xml_node xfrm = OpenXmlHelper::CreateElement(
        grpSpPr,
        "xfrm",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    pugi::xml_node off = OpenXmlHelper::CreateElement(
        xfrm,
        "off",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    off.append_attribute("x").set_value("0");
    off.append_attribute("y").set_value("0");

    pugi::xml_node ext = OpenXmlHelper::CreateElement(
        xfrm,
        "ext",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    ext.append_attribute("cx").set_value("0");
    ext.append_attribute("cy").set_value("0");

    pugi::xml_node chOff = OpenXmlHelper::CreateElement(
        xfrm,
        "chOff",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    chOff.append_attribute("x").set_value("0");
    chOff.append_attribute("y").set_value("0");

    pugi::xml_node chExt = OpenXmlHelper::CreateElement(
        xfrm,
        "chExt",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    chExt.append_attribute("cx").set_value("0");
    chExt.append_attribute("cy").set_value("0");

    // 兼容 PowerPoint：幻灯片根节点需要颜色映射覆盖信息
    pugi::xml_node clrMapOvr = OpenXmlHelper::CreateElement(
        slideNode,
        "clrMapOvr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    OpenXmlHelper::CreateElement(
        clrMapOvr,
        "masterClrMapping",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    return doc;
}

void OpenXmlSlideWriter::CopyLayoutShapesToSlide(
    pugi::xml_document& slideDoc,
    pugi::xml_document& layoutDoc
) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "");
    
    try {
        // 从布局文档中获取 spTree
        pugi::xml_node layoutNode = layoutDoc.document_element();
        pugi::xml_node layoutCSld = layoutNode.child("p:cSld");
        if (!layoutCSld) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide",
                "布局文档中未找到 cSld 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "失败");
            return;
        }
        
        pugi::xml_node layoutSpTree = layoutCSld.child("p:spTree");
        if (!layoutSpTree) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide",
                "布局文档中未找到 spTree 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "失败");
            return;
        }
        
        // 获取幻灯片的 spTree
        pugi::xml_node slideNode = slideDoc.document_element();
        pugi::xml_node slideCSld = slideNode.child("p:cSld");
        if (!slideCSld) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide",
                "幻灯片文档中未找到 cSld 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "失败");
            return;
        }
        
        pugi::xml_node slideSpTree = slideCSld.child("p:spTree");
        if (!slideSpTree) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Error, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide",
                "幻灯片中未找到 spTree 节点");
            Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "失败");
            return;
        }
        
        // 复制布局中的形状到幻灯片（深拷贝）
        for (pugi::xml_node child : layoutSpTree.children()) {
            std::string nodeName = child.name();
            // 复制形状节点（sp, pic, grpSp, cxnSp, graphicFrame）
            if (nodeName == "p:sp" || nodeName == "p:pic" || nodeName == "p:grpSp" ||
                nodeName == "p:cxnSp" || nodeName == "p:graphicFrame") {
                slideSpTree.append_copy(child);
            }
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "成功");
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide",
            "复制布局形状失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlSlideWriter", "CopyLayoutShapesToSlide", "失败");
    }
}

} // namespace OfficeHelper

