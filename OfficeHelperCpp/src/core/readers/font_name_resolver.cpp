#include "core/readers/font_name_resolver.hpp"
#include "core/readers/xml_cache.hpp"
#include "utils/zip_archive.hpp"
#include "utils/logger.hpp"
#include "utils/openxml_helper.hpp"
#include <sstream>
#include <stdexcept>

namespace OfficeHelper {

FontNameResolver::FontNameResolver(ZipArchive& zip, XmlCache* cache) 
    : zip_(zip), xmlCache_(cache) {
    lastSource_ = "";
}

std::string FontNameResolver::ResolveFontName(
    const pugi::xml_node& runNode,
    const pugi::xml_node& paragraphNode,
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    // 优先级 1：Run 级别
    auto runName = QueryRunLevel(runNode);
    if (runName.has_value() && !runName.value().empty()) {
        lastSource_ = "run_properties";
        return runName.value();
    }
    
    // 优先级 2：Paragraph 级别
    auto paraName = QueryParagraphLevel(paragraphNode);
    if (paraName.has_value() && !paraName.value().empty()) {
        lastSource_ = "paragraph_defaults";
        return paraName.value();
    }
    
    // 优先级 3：TextBody 级别
    auto bodyName = QueryTextBodyLevel(shapeNode);
    if (bodyName.has_value() && !bodyName.value().empty()) {
        lastSource_ = "textbody_defaults";
        return bodyName.value();
    }
    
    // 优先级 4：Placeholder 级别
    auto placeholderName = QueryPlaceholderLevel(shapeNode, slideIndex);
    if (placeholderName.has_value() && !placeholderName.value().empty()) {
        lastSource_ = "placeholder";
        return placeholderName.value();
    }
    
    // 优先级 5：Master 级别
    auto masterName = QueryMasterLevel(shapeNode, slideIndex);
    if (masterName.has_value() && !masterName.value().empty()) {
        lastSource_ = "master_slide";
        return masterName.value();
    }
    
    // 优先级 6：Theme 级别
    auto themeName = QueryThemeLevel(slideIndex);
    if (themeName.has_value() && !themeName.value().empty()) {
        lastSource_ = "theme";
        return themeName.value();
    }
    
    // 优先级 7：Office 默认值
    lastSource_ = "office_default";
    std::string phType = GetPlaceholderType(shapeNode);
    return GetOfficeDefault(phType);
}

std::optional<std::string> FontNameResolver::QueryRunLevel(const pugi::xml_node& runNode) {
    auto rPr = runNode.child("a:rPr");
    if (!rPr) {
        return std::nullopt;
    }
    
    return ExtractFontNameFromRPr(rPr);
}

std::optional<std::string> FontNameResolver::QueryParagraphLevel(const pugi::xml_node& paragraphNode) {
    auto pPr = paragraphNode.child("a:pPr");
    if (!pPr) {
        return std::nullopt;
    }
    
    auto defRPr = pPr.child("a:defRPr");
    if (!defRPr) {
        return std::nullopt;
    }
    
    return ExtractFontNameFromRPr(defRPr);
}

std::optional<std::string> FontNameResolver::QueryTextBodyLevel(const pugi::xml_node& shapeNode) {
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
    
    return ExtractFontNameFromRPr(defRPr);
}

std::optional<std::string> FontNameResolver::QueryPlaceholderLevel(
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
                                auto name = ExtractFontNameFromRPr(rPr);
                                if (name.has_value() && !name.value().empty()) {
                                    return name;
                                }
                            }
                        }
                        // 如果没有 run 级别的，尝试 paragraph 级别
                        auto pPr = para.child("a:pPr");
                        if (pPr) {
                            auto defRPr = pPr.child("a:defRPr");
                            if (defRPr) {
                                return ExtractFontNameFromRPr(defRPr);
                            }
                        }
                    }
                }
            }
        }
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "FontNameResolver", "QueryPlaceholderLevel",
            "读取 Layout 失败: " + std::string(ex.what()));
    }
    
    return std::nullopt;
}

std::optional<std::string> FontNameResolver::QueryMasterLevel(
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
                                auto name = ExtractFontNameFromRPr(rPr);
                                if (name.has_value() && !name.value().empty()) {
                                    return name;
                                }
                            }
                        }
                        // 如果没有 run 级别的，尝试 paragraph 级别
                        auto pPr = para.child("a:pPr");
                        if (pPr) {
                            auto defRPr = pPr.child("a:defRPr");
                            if (defRPr) {
                                return ExtractFontNameFromRPr(defRPr);
                            }
                        }
                    }
                }
            }
        }
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "FontNameResolver", "QueryMasterLevel",
            "读取 Master 失败: " + std::string(ex.what()));
    }
    
    return std::nullopt;
}

std::optional<std::string> FontNameResolver::QueryThemeLevel(int slideIndex) {
    std::string themePath = GetThemePath(slideIndex);
    if (themePath.empty()) {
        return std::nullopt;
    }
    
    try {
        auto themeDoc = LoadXmlFromZip(themePath);
        
        // Theme root is usually <a:theme>, then <a:themeElements>/<a:fontScheme>.
        pugi::xpath_node fontSchemeNode = themeDoc.select_node("//a:fontScheme");
        if (!fontSchemeNode.node()) {
            return std::nullopt;
        }

        auto fontScheme = fontSchemeNode.node();

        auto extractHansFont = [](const pugi::xml_node& fontSet) -> std::optional<std::string> {
            for (pugi::xml_node font : fontSet.children("a:font")) {
                const std::string script = font.attribute("script").as_string("");
                if (script == "Hans") {
                    const std::string name = font.attribute("typeface").as_string("");
                    if (!name.empty()) {
                        return name;
                    }
                }
            }
            return std::nullopt;
        };

        auto extractEaFont = [](const pugi::xml_node& fontSet) -> std::optional<std::string> {
            auto eaFont = fontSet.child("a:ea");
            if (!eaFont) {
                return std::nullopt;
            }
            const std::string name = eaFont.attribute("typeface").as_string("");
            if (name.empty()) {
                return std::nullopt;
            }
            return name;
        };

        auto extractLatinFont = [](const pugi::xml_node& fontSet) -> std::optional<std::string> {
            auto latinFont = fontSet.child("a:latin");
            if (!latinFont) {
                return std::nullopt;
            }
            const std::string name = latinFont.attribute("typeface").as_string("");
            if (name.empty()) {
                return std::nullopt;
            }
            return name;
        };

        // Prefer minor fonts, and prefer Hans script first to match legacy Chinese output.
        auto minorFont = fontScheme.child("a:minorFont");
        if (minorFont) {
            if (auto hans = extractHansFont(minorFont)) {
                return hans;
            }
            if (auto ea = extractEaFont(minorFont)) {
                return ea;
            }
            if (auto latin = extractLatinFont(minorFont)) {
                return latin;
            }
        }

        // Fallback to major fonts.
        auto majorFont = fontScheme.child("a:majorFont");
        if (majorFont) {
            if (auto hans = extractHansFont(majorFont)) {
                return hans;
            }
            if (auto ea = extractEaFont(majorFont)) {
                return ea;
            }
            if (auto latin = extractLatinFont(majorFont)) {
                return latin;
            }
        }
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "FontNameResolver", "QueryThemeLevel",
            "读取 Theme 失败: " + std::string(ex.what()));
    }
    
    return std::nullopt;
}

std::string FontNameResolver::GetOfficeDefault(const std::string& placeholderType) {
    (void)placeholderType;
    // Legacy C# exporter fallback.
    return "宋体";
}

std::optional<std::string> FontNameResolver::ExtractFontNameFromRPr(const pugi::xml_node& rPrNode) {
    // 优先 East Asian 字体，保持与旧版导出一致。
    auto eaNode = rPrNode.child("a:ea");
    if (eaNode) {
        auto typeface = eaNode.attribute("typeface");
        if (typeface) {
            std::string name = typeface.as_string("");
            if (!name.empty()) {
                return name;
            }
        }
    }

    // 其次拉丁字体。
    auto latinNode = rPrNode.child("a:latin");
    if (latinNode) {
        auto typeface = latinNode.attribute("typeface");
        if (typeface) {
            std::string name = typeface.as_string("");
            if (!name.empty()) {
                return name;
            }
        }
    }
    
    // 最后复杂脚本字体。
    auto csNode = rPrNode.child("a:cs");
    if (csNode) {
        auto typeface = csNode.attribute("typeface");
        if (typeface) {
            std::string name = typeface.as_string("");
            if (!name.empty()) {
                return name;
            }
        }
    }
    
    return std::nullopt;
}

std::string FontNameResolver::GetPlaceholderType(const pugi::xml_node& shapeNode) {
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

std::string FontNameResolver::GetLayoutPath(int slideIndex) {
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

std::string FontNameResolver::GetMasterPath(int slideIndex) {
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

std::string FontNameResolver::GetThemePath(int slideIndex) {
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

pugi::xml_document FontNameResolver::LoadXmlFromZip(const std::string& path) {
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

