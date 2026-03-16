#pragma once

#include <string>
#include <optional>
#include "pugixml.hpp"

namespace OfficeHelper {
    class ZipArchive;
    class XmlCache;
}

namespace OfficeHelper {

/**
 * 字体名称解析器
 * 实现完整的 PPTX 字体名称继承链解析
 */
class FontNameResolver {
public:
    explicit FontNameResolver(ZipArchive& zip, XmlCache* cache = nullptr);
    
    /**
     * 解析文本运行的字体名称
     * @param runNode: <a:r> 节点
     * @param paragraphNode: <a:p> 节点
     * @param shapeNode: <p:sp> 节点
     * @param slideIndex: 幻灯片索引（用于查找母版）
     * @return: 字体名称，如果未找到返回空字符串
     */
    std::string ResolveFontName(
        const pugi::xml_node& runNode,
        const pugi::xml_node& paragraphNode,
        const pugi::xml_node& shapeNode,
        int slideIndex
    );
    
    /**
     * 获取解析来源（用于调试）
     */
    std::string GetLastSource() const { return lastSource_; }

private:
    // 第1层：Run 级别直接属性
    std::optional<std::string> QueryRunLevel(const pugi::xml_node& runNode);
    
    // 第2层：Paragraph 级别默认格式
    std::optional<std::string> QueryParagraphLevel(const pugi::xml_node& paragraphNode);
    
    // 第3层：TextBody 级别默认格式
    std::optional<std::string> QueryTextBodyLevel(const pugi::xml_node& shapeNode);
    
    // 第4层：Placeholder 级别（从 Layout 查询）
    std::optional<std::string> QueryPlaceholderLevel(
        const pugi::xml_node& shapeNode,
        int slideIndex
    );
    
    // 第5层：Master 级别（从 SlideMaster 查询）
    std::optional<std::string> QueryMasterLevel(
        const pugi::xml_node& shapeNode,
        int slideIndex
    );
    
    // 第6层：Theme 级别（从 Theme 查询）
    std::optional<std::string> QueryThemeLevel(int slideIndex);
    
    // 第7层：Office 默认值
    std::string GetOfficeDefault(const std::string& placeholderType = "");
    
    // 辅助方法
    std::optional<std::string> ExtractFontNameFromRPr(const pugi::xml_node& rPrNode);
    std::string GetPlaceholderType(const pugi::xml_node& shapeNode);
    std::string GetLayoutPath(int slideIndex);
    std::string GetMasterPath(int slideIndex);
    std::string GetThemePath(int slideIndex);
    pugi::xml_document LoadXmlFromZip(const std::string& path);
    
    ZipArchive& zip_;
    XmlCache* xmlCache_;  // XML 缓存（可选，如果为 nullptr 则不使用缓存）
    std::string lastSource_;  // 记录最后解析来源（用于调试）
};

} // namespace OfficeHelper

