#pragma once

#include <string>
#include <optional>
#include <memory>
#include "pugixml.hpp"

namespace OfficeHelper {
    class ZipArchive;
    class XmlCache;
    class FontSizeResolver;
    class FontNameResolver;
}

namespace OfficeHelper {

/**
 * 统一字体解析器
 * 同时解析字体大小和字体名称，内部使用 FontSizeResolver 和 FontNameResolver
 * 共享 XML 缓存，避免重复加载 XML 文件
 * 
 * 使用建议：
 * - 如果需要同时解析字体大小和字体名称，使用 FontResolver（推荐）
 * - 如果只需要解析字体大小或字体名称，使用 FontSizeResolver 或 FontNameResolver
 */
class FontResolver {
public:
    explicit FontResolver(ZipArchive& zip, XmlCache* cache = nullptr);
    ~FontResolver();
    
    /**
     * 字体信息结构
     */
    struct FontInfo {
        float fontSize = 0.0f;      // 字体大小（单位：点）
        std::string fontName = "";  // 字体名称
        std::string sizeSource = ""; // 字体大小解析来源（用于调试）
        std::string nameSource = ""; // 字体名称解析来源（用于调试）
    };
    
    /**
     * 同时解析字体大小和字体名称
     * @param runNode: <a:r> 节点
     * @param paragraphNode: <a:p> 节点
     * @param shapeNode: <p:sp> 节点
     * @param slideIndex: 幻灯片索引（用于查找母版）
     * @return: 字体信息
     */
    FontInfo ResolveFont(
        const pugi::xml_node& runNode,
        const pugi::xml_node& paragraphNode,
        const pugi::xml_node& shapeNode,
        int slideIndex
    );
    
    /**
     * 仅解析字体大小
     */
    float ResolveFontSize(
        const pugi::xml_node& runNode,
        const pugi::xml_node& paragraphNode,
        const pugi::xml_node& shapeNode,
        int slideIndex
    );
    
    /**
     * 仅解析字体名称
     */
    std::string ResolveFontName(
        const pugi::xml_node& runNode,
        const pugi::xml_node& paragraphNode,
        const pugi::xml_node& shapeNode,
        int slideIndex
    );

private:
    ZipArchive& zip_;
    XmlCache* xmlCache_;
    
    // 内部使用 FontSizeResolver 和 FontNameResolver
    std::unique_ptr<FontSizeResolver> fontSizeResolver_;
    std::unique_ptr<FontNameResolver> fontNameResolver_;
};

} // namespace OfficeHelper
