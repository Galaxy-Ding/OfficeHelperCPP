#include "core/readers/font_resolver.hpp"
#include "core/readers/font_size_resolver.hpp"
#include "core/readers/font_name_resolver.hpp"

namespace OfficeHelper {

FontResolver::FontResolver(ZipArchive& zip, XmlCache* cache)
    : zip_(zip), xmlCache_(cache) {
    // 创建字体大小和字体名称解析器，共享缓存
    fontSizeResolver_ = std::make_unique<FontSizeResolver>(zip, cache);
    fontNameResolver_ = std::make_unique<FontNameResolver>(zip, cache);
}

FontResolver::~FontResolver() = default;

FontResolver::FontInfo FontResolver::ResolveFont(
    const pugi::xml_node& runNode,
    const pugi::xml_node& paragraphNode,
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    FontInfo info;
    
    // 同时解析字体大小和字体名称
    info.fontSize = fontSizeResolver_->ResolveFontSize(
        runNode, paragraphNode, shapeNode, slideIndex);
    info.sizeSource = fontSizeResolver_->GetLastSource();
    
    info.fontName = fontNameResolver_->ResolveFontName(
        runNode, paragraphNode, shapeNode, slideIndex);
    info.nameSource = fontNameResolver_->GetLastSource();
    
    return info;
}

float FontResolver::ResolveFontSize(
    const pugi::xml_node& runNode,
    const pugi::xml_node& paragraphNode,
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    return fontSizeResolver_->ResolveFontSize(
        runNode, paragraphNode, shapeNode, slideIndex);
}

std::string FontResolver::ResolveFontName(
    const pugi::xml_node& runNode,
    const pugi::xml_node& paragraphNode,
    const pugi::xml_node& shapeNode,
    int slideIndex)
{
    return fontNameResolver_->ResolveFontName(
        runNode, paragraphNode, shapeNode, slideIndex);
}

} // namespace OfficeHelper

