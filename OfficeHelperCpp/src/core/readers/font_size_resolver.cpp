#include "core/readers/font_size_resolver.hpp"
#include "core/readers/xml_cache.hpp"
#include "utils/zip_archive.hpp"
#include "utils/logger.hpp"
#include "utils/openxml_helper.hpp"
#include <sstream>
#include <stdexcept>

namespace OfficeHelper {

FontSizeResolver::FontSizeResolver(ZipArchive& zip, XmlCache* cache) 
    : zip_(zip), xmlCache_(cache) {
    lastSource_ = "";
}

float FontSizeResolver::ResolveFontSize(
    const pugi::xml_node& runNode,
    const pugi::xml_node& paragraphNode,
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    // 优先级 1：Run 级别
    auto runSize = QueryRunLevel(runNode);
    if (runSize.has_value()) {
        lastSource_ = "run_properties";
        return runSize.value();
    }
    
    // 优先级 2：Paragraph 级别
    auto paraSize = QueryParagraphLevel(paragraphNode);
    if (paraSize.has_value()) {
        lastSource_ = "paragraph_defaults";
        return paraSize.value();
    }
    
    // 优先级 3：TextBody 级别
    auto bodySize = QueryTextBodyLevel(shapeNode);
    if (bodySize.has_value()) {
        lastSource_ = "textbody_defaults";
        return bodySize.value();
    }
    
    // 优先级 4：Placeholder 级别
    auto placeholderSize = QueryPlaceholderLevel(shapeNode, slideIndex);
    if (placeholderSize.has_value()) {
        lastSource_ = "placeholder";
        return placeholderSize.value();
    }
    
    // 优先级 5：Master 级别
    auto masterSize = QueryMasterLevel(shapeNode, slideIndex);
    if (masterSize.has_value()) {
        lastSource_ = "master_slide";
        return masterSize.value();
    }
    
    // 优先级 6：Theme 级别
    auto themeSize = QueryThemeLevel(slideIndex);
    if (themeSize.has_value()) {
        lastSource_ = "theme";
        return themeSize.value();
    }
    
    // 优先级 7：Office 默认值
    lastSource_ = "office_default";
    std::string phType = GetPlaceholderType(shapeNode);
    return GetOfficeDefault(phType);
}

std::optional<float> FontSizeResolver::QueryRunLevel(const pugi::xml_node& runNode) {
    auto rPr = runNode.child("a:rPr");
    if (!rPr) {
        return std::nullopt;
    }
    
    return ExtractFontSizeFromRPr(rPr);
}

std::optional<float> FontSizeResolver::QueryParagraphLevel(const pugi::xml_node& paragraphNode) {
    auto pPr = paragraphNode.child("a:pPr");
    if (!pPr) {
        return std::nullopt;
    }
    
    auto defRPr = pPr.child("a:defRPr");
    if (!defRPr) {
        return std::nullopt;
    }
    
    return ExtractFontSizeFromRPr(defRPr);
}

std::optional<float> FontSizeResolver::QueryTextBodyLevel(const pugi::xml_node& shapeNode) {
    auto txBody = shapeNode.child("p:txBody");
    if (!txBody) {
        return std::nullopt;
    }
    
    auto bodyPr = txBody.child("a:bodyPr");
    if (!bodyPr) {
        return std::nullopt;
    }
    
    auto defRPr = bodyPr.child("a:defRPr");
    if (!defRPr) {
        return std::nullopt;
    }
    
    return ExtractFontSizeFromRPr(defRPr);
}

std::optional<float> FontSizeResolver::QueryPlaceholderLevel(
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    // 检查是否是占位符
    auto nvSpPr = shapeNode.child("p:nvSpPr");
    if (!nvSpPr) {
        return std::nullopt;
    }
    
    auto nvPr = nvSpPr.child("p:nvPr");
    if (!nvPr) {
        return std::nullopt;
    }
    
    auto ph = nvPr.child("p:ph");
    if (!ph) {
        return std::nullopt;  // 不是占位符
    }
    
    // 获取占位符类型
    std::string phType = ph.attribute("type").as_string("");
    if (phType.empty()) {
        // 尝试从 idx 属性推断
        int idx = ph.attribute("idx").as_int(-1);
        if (idx == 0) phType = "ctrTitle";
        else if (idx == 1) phType = "body";
        else if (idx == 2) phType = "subTitle";
        else return std::nullopt;
    }
    
    // 读取 Layout XML
    std::string layoutPath = GetLayoutPath(slideIndex);
    if (layoutPath.empty()) {
        return std::nullopt;
    }
    
    try {
        auto layoutDoc = LoadXmlFromZip(layoutPath);
        
        // 在 Layout 中查找对应类型的占位符
        std::string xpath = "//p:ph[@type='" + phType + "']";
        auto phNode = layoutDoc.select_node(xpath.c_str());
        
        if (!phNode.node()) {
            // 尝试通过 idx 查找
            int idx = ph.attribute("idx").as_int(-1);
            if (idx >= 0) {
                xpath = "//p:ph[@idx='" + std::to_string(idx) + "']";
                phNode = layoutDoc.select_node(xpath.c_str());
            }
        }
        
        if (phNode.node()) {
            // 查找占位符对应的形状
            auto parentShape = phNode.node().parent().parent().parent();  // p:sp
            if (parentShape) {
                auto txBody = parentShape.child("p:txBody");
                if (txBody) {
                    auto para = txBody.child("a:p");
                    if (para) {
                        auto run = para.child("a:r");
                        if (run) {
                            auto rPr = run.child("a:rPr");
                            if (rPr) {
                                auto size = ExtractFontSizeFromRPr(rPr);
                                if (size.has_value()) {
                                    return size;
                                }
                            }
                            // 如果没有 run 级别的，尝试 paragraph 级别
                            auto pPr = para.child("a:pPr");
                            if (pPr) {
                                auto defRPr = pPr.child("a:defRPr");
                                if (defRPr) {
                                    return ExtractFontSizeFromRPr(defRPr);
                                }
                            }
                        }
                    }
                }
            }
        }
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "FontSizeResolver", "QueryPlaceholderLevel",
            "读取 Layout 失败: " + std::string(ex.what()));
    }
    
    return std::nullopt;
}

std::optional<float> FontSizeResolver::QueryMasterLevel(
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    std::string masterPath = GetMasterPath(slideIndex);
    if (masterPath.empty()) {
        return std::nullopt;
    }
    
    try {
        auto masterDoc = LoadXmlFromZip(masterPath);
        
        // 获取占位符类型
        std::string phType = GetPlaceholderType(shapeNode);
        if (phType.empty()) {
            return std::nullopt;
        }
        
        // 在 Master 中查找对应占位符的默认格式
        std::string xpath = "//p:ph[@type='" + phType + "']";
        auto phNode = masterDoc.select_node(xpath.c_str());
        
        if (!phNode.node()) {
            // 尝试通过 idx 查找
            auto nvSpPr = shapeNode.child("p:nvSpPr");
            if (nvSpPr) {
                auto nvPr = nvSpPr.child("p:nvPr");
                if (nvPr) {
                    auto ph = nvPr.child("p:ph");
                    if (ph) {
                        int idx = ph.attribute("idx").as_int(-1);
                        if (idx >= 0) {
                            xpath = "//p:ph[@idx='" + std::to_string(idx) + "']";
                            phNode = masterDoc.select_node(xpath.c_str());
                        }
                    }
                }
            }
        }
        
        if (phNode.node()) {
            // 类似 QueryPlaceholderLevel 的逻辑
            auto parentShape = phNode.node().parent().parent().parent();
            if (parentShape) {
                auto txBody = parentShape.child("p:txBody");
                if (txBody) {
                    auto para = txBody.child("a:p");
                    if (para) {
                        auto run = para.child("a:r");
                        if (run) {
                            auto rPr = run.child("a:rPr");
                            if (rPr) {
                                return ExtractFontSizeFromRPr(rPr);
                            }
                        }
                        // 如果没有 run 级别的，尝试 paragraph 级别
                        auto pPr = para.child("a:pPr");
                        if (pPr) {
                            auto defRPr = pPr.child("a:defRPr");
                            if (defRPr) {
                                return ExtractFontSizeFromRPr(defRPr);
                            }
                        }
                    }
                }
            }
        }
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "FontSizeResolver", "QueryMasterLevel",
            "读取 Master 失败: " + std::string(ex.what()));
    }
    
    return std::nullopt;
}

std::optional<float> FontSizeResolver::QueryThemeLevel(int slideIndex) {
    // Theme 通常不直接定义字体大小，但可以定义字体方案
    // 虽然 Theme 不直接定义字体大小，但我们可以尝试从 Theme 的默认格式中读取
    // 不过，大多数情况下 Theme 不包含字体大小信息
    // 这里返回 nullopt，让系统回退到 Office 默认值
    // 注意：如果未来需要支持从 Theme 读取字体大小，可以在这里实现
    return std::nullopt;
}

float FontSizeResolver::GetOfficeDefault(const std::string& placeholderType) {
    (void)placeholderType;
    // Legacy C# exporter fallback.
    return 18.0f;
}

std::optional<float> FontSizeResolver::ExtractFontSizeFromRPr(const pugi::xml_node& rPrNode) {
    // 方法1：从 <a:sz> 子节点读取
    auto szNode = rPrNode.child("a:sz");
    if (szNode) {
        auto val = szNode.attribute("val");
        if (val) {
            float sz = val.as_float(0.0f);
            if (sz > 0) {
                return sz / 100.0f;  // 转换为点
            }
        }
    }
    
    // 方法2：从 rPr 节点的 sz 属性读取（某些情况下可能直接是属性）
    auto szAttr = rPrNode.attribute("sz");
    if (szAttr) {
        float sz = szAttr.as_float(0.0f);
        if (sz > 0) {
            return sz / 100.0f;
        }
    }
    
    return std::nullopt;
}

std::string FontSizeResolver::GetPlaceholderType(const pugi::xml_node& shapeNode) {
    auto nvSpPr = shapeNode.child("p:nvSpPr");
    if (!nvSpPr) {
        return "";
    }
    
    auto nvPr = nvSpPr.child("p:nvPr");
    if (!nvPr) {
        return "";
    }
    
    auto ph = nvPr.child("p:ph");
    if (!ph) {
        return "";
    }
    
    std::string type = ph.attribute("type").as_string("");
    if (type.empty()) {
        // 从 idx 推断
        int idx = ph.attribute("idx").as_int(-1);
        if (idx == 0) return "ctrTitle";
        else if (idx == 1) return "body";
        else if (idx == 2) return "subTitle";
    }
    
    return type;
}

std::string FontSizeResolver::GetLayoutPath(int slideIndex) {
    if (slideIndex < 0) {
        return "";
    }

    // 读取幻灯片关系文件，找到对应的 Layout
    std::string relsPath = "ppt/slides/_rels/slide" + std::to_string(slideIndex + 1) + ".xml.rels";
    
    try {
        std::string relsContent = zip_.ReadFile(relsPath);
        if (relsContent.empty()) {
            return "";
        }
        
        pugi::xml_document relsDoc;
        pugi::xml_parse_result parseResult = relsDoc.load_string(relsContent.c_str());
        if (!parseResult) {
            return "";
        }
        
        // 查找 type 包含 "slideLayout" 的关系
        for (auto rel : relsDoc.select_nodes("//Relationship")) {
            std::string type = rel.node().attribute("Type").as_string("");
            if (type.find("slideLayout") != std::string::npos) {
                std::string target = rel.node().attribute("Target").as_string("");
                // 处理相对路径
                if (target.find("../") == 0) {
                    return "ppt/" + target.substr(3);
                } else {
                    return "ppt/" + target;
                }
            }
        }
    } catch (...) {
        // 忽略错误
    }
    
    return "";
}

std::string FontSizeResolver::GetMasterPath(int slideIndex) {
    // 先获取 Layout，再从 Layout 的关系文件获取 Master
    std::string layoutPath = GetLayoutPath(slideIndex);
    if (layoutPath.empty()) {
        return "";
    }
    
    // 构造 Layout 的关系文件路径
    size_t lastSlash = layoutPath.find_last_of('/');
    if (lastSlash == std::string::npos) {
        return "";
    }
    
    std::string layoutDir = layoutPath.substr(0, lastSlash);
    std::string layoutFile = layoutPath.substr(lastSlash + 1);
    std::string relsPath = layoutDir + "/_rels/" + layoutFile + ".rels";
    
    try {
        std::string relsContent = zip_.ReadFile(relsPath);
        if (relsContent.empty()) {
            return "";
        }
        
        pugi::xml_document relsDoc;
        pugi::xml_parse_result parseResult = relsDoc.load_string(relsContent.c_str());
        if (!parseResult) {
            return "";
        }
        
        // 查找 type 包含 "slideMaster" 的关系
        for (auto rel : relsDoc.select_nodes("//Relationship")) {
            std::string type = rel.node().attribute("Type").as_string("");
            if (type.find("slideMaster") != std::string::npos) {
                std::string target = rel.node().attribute("Target").as_string("");
                // 处理相对路径
                if (target.find("../") == 0) {
                    return "ppt/" + target.substr(3);
                } else {
                    return "ppt/" + target;
                }
            }
        }
    } catch (...) {
        // 忽略错误
    }
    
    return "";
}

std::string FontSizeResolver::GetThemePath(int slideIndex) {
    // Theme 通常通过 Master 的关系文件引用
    std::string masterPath = GetMasterPath(slideIndex);
    if (masterPath.empty()) {
        return "";
    }
    
    size_t lastSlash = masterPath.find_last_of('/');
    if (lastSlash == std::string::npos) {
        return "";
    }
    
    std::string masterDir = masterPath.substr(0, lastSlash);
    std::string masterFile = masterPath.substr(lastSlash + 1);
    std::string relsPath = masterDir + "/_rels/" + masterFile + ".rels";
    
    try {
        std::string relsContent = zip_.ReadFile(relsPath);
        if (relsContent.empty()) {
            return "";
        }
        
        pugi::xml_document relsDoc;
        pugi::xml_parse_result parseResult = relsDoc.load_string(relsContent.c_str());
        if (!parseResult) {
            return "";
        }
        
        // 查找 type 包含 "theme" 的关系
        for (auto rel : relsDoc.select_nodes("//Relationship")) {
            std::string type = rel.node().attribute("Type").as_string("");
            if (type.find("theme") != std::string::npos) {
                std::string target = rel.node().attribute("Target").as_string("");
                // 处理相对路径
                if (target.find("../") == 0) {
                    return "ppt/" + target.substr(3);
                } else {
                    return "ppt/" + target;
                }
            }
        }
    } catch (...) {
        // 忽略错误
    }
    
    return "";
}

pugi::xml_document FontSizeResolver::LoadXmlFromZip(const std::string& path) {
    // 如果使用缓存，从缓存获取
    if (xmlCache_) {
        const pugi::xml_document& cachedDoc = xmlCache_->GetOrLoad(path);
        // 返回一个副本（因为缓存返回的是引用）
        pugi::xml_document doc;
        std::string xmlString = OpenXmlHelper::DocumentToString(cachedDoc, false);
        doc.load_string(xmlString.c_str());
        return doc;
    }
    
    // 不使用缓存，直接加载
    pugi::xml_document doc;
    std::string content = zip_.ReadFile(path);
    if (content.empty()) {
        throw std::runtime_error("无法读取文件: " + path);
    }
    
    pugi::xml_parse_result result = doc.load_string(content.c_str());
    if (!result) {
        throw std::runtime_error("解析 XML 失败: " + path + ", 错误: " + result.description());
    }
    
    return doc;
}

} // namespace OfficeHelper

