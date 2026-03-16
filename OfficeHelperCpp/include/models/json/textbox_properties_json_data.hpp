#pragma once

#include <string>
#include <cmath>

namespace OfficeHelper {

// 默认值常量
namespace TextBoxPropertiesDefaults {
    constexpr const char* VerticalAlign = "top";
    constexpr const char* TextOrientation = "horizontal";
    constexpr const char* AutoFit = "none";
    constexpr float MarginLeft = 0.25f;
    constexpr float MarginRight = 0.25f;
    constexpr float MarginTop = 0.13f;
    constexpr float MarginBottom = 0.13f;
    constexpr const char* Wrap = "square";
}

struct TextBoxPropertiesJsonData {
    // 垂直对齐："top", "center", "bottom"
    std::string verticalAlign = TextBoxPropertiesDefaults::VerticalAlign;
    
    // 文本方向："horizontal", "vertical", "vertical270", "mongolian", "wordArtVertical", "wordArtVerticalRTL"
    std::string textOrientation = TextBoxPropertiesDefaults::TextOrientation;
    
    // 自动适应："none", "shrink", "resize"
    std::string autoFit = TextBoxPropertiesDefaults::AutoFit;
    
    // 边距（厘米）
    float marginLeft = TextBoxPropertiesDefaults::MarginLeft;
    float marginRight = TextBoxPropertiesDefaults::MarginRight;
    float marginTop = TextBoxPropertiesDefaults::MarginTop;
    float marginBottom = TextBoxPropertiesDefaults::MarginBottom;
    
    // 文字换行："none", "square"
    std::string wrap = TextBoxPropertiesDefaults::Wrap;
    
    // 判断是否为默认值的方法
    bool IsVerticalAlignDefault() const {
        return verticalAlign == TextBoxPropertiesDefaults::VerticalAlign;
    }
    
    bool IsTextOrientationDefault() const {
        return textOrientation == TextBoxPropertiesDefaults::TextOrientation;
    }
    
    bool IsAutoFitDefault() const {
        return autoFit == TextBoxPropertiesDefaults::AutoFit;
    }
    
    bool IsMarginLeftDefault() const {
        return std::abs(marginLeft - TextBoxPropertiesDefaults::MarginLeft) < 0.001f;
    }
    
    bool IsMarginRightDefault() const {
        return std::abs(marginRight - TextBoxPropertiesDefaults::MarginRight) < 0.001f;
    }
    
    bool IsMarginTopDefault() const {
        return std::abs(marginTop - TextBoxPropertiesDefaults::MarginTop) < 0.001f;
    }
    
    bool IsMarginBottomDefault() const {
        return std::abs(marginBottom - TextBoxPropertiesDefaults::MarginBottom) < 0.001f;
    }
    
    bool IsWrapDefault() const {
        return wrap == TextBoxPropertiesDefaults::Wrap;
    }
    
    bool HasNonDefaultProperties() const {
        return !IsVerticalAlignDefault() ||
               !IsTextOrientationDefault() ||
               !IsAutoFitDefault() ||
               !IsMarginLeftDefault() ||
               !IsMarginRightDefault() ||
               !IsMarginTopDefault() ||
               !IsMarginBottomDefault() ||
               !IsWrapDefault();
    }
};

} // namespace OfficeHelper

