#pragma once

#include "interfaces/i_element_component.hpp"
#include "models/color_info.hpp"
#include <string>
#include <vector>

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
}

namespace OfficeHelper {

struct TextRunInfo {
    std::string text;
    std::string fontName;
    float fontSize = 12.0f;
    float characterSpacing = 0.0f;
    ColorInfo fontColor;
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strikethrough = false;
    bool hasTextEffects = false;
    bool hasShadow = false;
    std::string shadowType = "outer";
    ColorInfo shadowColor;
    float shadowBlur = 0.0f;         // inch
    float shadowDistance = 0.0f;     // inch
    float shadowAngle = 0.0f;        // degree
    float shadowTransparency = 0.0f; // 0-100
};

struct ParagraphInfo {
    std::vector<TextRunInfo> runs;
    std::string alignment = "left";
    int level = 0;
    float lineSpacing = 1.0f;
    float spaceBefore = 0.0f;
    float spaceAfter = 0.0f;
    int leftIndent = 0;
    int rightIndent = 0;
    int firstLineIndent = 0;
    int bulletType = 0; // 0:none, 1:bullet, 2:number
    std::string bulletChar;
    std::string bulletNumber;
};

/**
 * 文本组件
 * 处理文本相关的所有属性
 */
class TextComponent : public IElementComponent {
public:
    TextComponent();
    ~TextComponent() override = default;
    
    std::string GetComponentType() const override { return "Text"; }
    
    // COM Interop 支持
    void SetComInteropFontSizeReader(ComInteropFontSizeReader* reader);
    void SetShapeName(const std::string& shapeName);
    void SetSlideIndex(int slideIndex);
    
    /**
     * 从 Shape 节点提取文本信息
     */
    void ExtractFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip
    ) override;
    
    /**
     * 转换为JSON字符串
     */
    std::string ToJson() const override;
    
    // 属性
    bool hasText = false;
    std::string textContent;
    std::string fontName;
    float fontSize = 12.0f;
    ColorInfo fontColor;
    std::vector<ParagraphInfo> paragraphs;

private:
    ComInteropFontSizeReader* comInteropFontSizeReader_ = nullptr;
    std::string shapeName_;
    int slideIndex_ = -1;
};

} // namespace OfficeHelper

