#include "core/converters/json_converter.hpp"
#include "models/info/presentation_info.hpp"
#include "models/info/slide_info.hpp"
#include "models/info/master_slide_info.hpp"
#include "models/info/layout_info.hpp"
#include "elements/base_element.hpp"
#include <nlohmann/json.hpp>
#include <sstream>

namespace OfficeHelper {

namespace {

using ordered_json = nlohmann::ordered_json;

ordered_json BuildCompatContentSlide(const SlideInfo& slide) {
    ordered_json entry = ordered_json::object();
    entry["page_number"] = slide.slideNumber;
    entry["title"] = slide.title;
    entry["sub_title"] = slide.subTitle;
    entry["second_title"] = slide.secondTitle;
    entry["design_index"] = slide.designIndex;
    entry["master_index"] = slide.masterIndex;
    entry["layout_index"] = slide.layoutIndex;
    entry["layout_name"] = slide.layoutName;
    entry["title_shape_index"] = slide.titleShapeIndex;
    entry["title_shape_name"] = slide.titleShapeName;
    entry["title_level"] = slide.titleLevel;
    return entry;
}

ordered_json BuildCompatMasterSlideEntry(
    int pageNumber,
    const std::string& title,
    int masterIndex,
    int layoutIndex,
    const std::string& layoutName
) {
    ordered_json entry = ordered_json::object();
    entry["page_number"] = pageNumber;
    entry["title"] = title;
    entry["sub_title"] = "";
    entry["design_index"] = 0;
    entry["master_index"] = masterIndex;
    entry["layout_index"] = layoutIndex;
    entry["layout_name"] = layoutName;
    entry["title_shape_index"] = -1;
    entry["title_shape_name"] = "";
    entry["title_level"] = 0;
    return entry;
}

ordered_json BuildCompatView(
    const PresentationInfo& info,
    const CompatibilityOptions& options
) {
    ordered_json compat = ordered_json::object();
    compat["compat_mode"] = options.compatMode;
    compat["title_fallback_enabled"] = options.enableTitleFallback;
    compat["title_diagnostics_enabled"] = options.enableTitleDiagnostics;

    ordered_json contentSlides = ordered_json::array();
    for (const auto& slide : info.slides) {
        if (!slide) {
            continue;
        }
        contentSlides.push_back(BuildCompatContentSlide(*slide));
    }
    compat["content_slides"] = std::move(contentSlides);

    ordered_json masterSlides = ordered_json::array();
    for (size_t i = 0; i < info.masterSlides.size(); ++i) {
        const auto& master = info.masterSlides[i];
        masterSlides.push_back(
            BuildCompatMasterSlideEntry(
                static_cast<int>(i) + 1,
                "幻灯片母版",
                static_cast<int>(i) + 1,
                0,
                master.masterName
            )
        );
        for (const auto& layout : master.layouts) {
            masterSlides.push_back(
                BuildCompatMasterSlideEntry(
                    layout.layoutIndex,
                    "布局母版 (母版 " + std::to_string(static_cast<int>(i) + 1) + ")",
                    static_cast<int>(i) + 1,
                    layout.layoutIndex,
                    layout.layoutName
                )
            );
        }
    }
    compat["master_slides"] = std::move(masterSlides);

    return compat;
}

} // namespace

// 转义JSON字符串
std::string JsonConverter::EscapeJson(const std::string& s) {
    if (s.empty()) {
        return "";
    }
    
    std::string result;
    result.reserve(s.length() * 2);
    for (char c : s) {
        switch (c) {
            case '\\': result += "\\\\"; break;
            case '"': result += "\\\""; break;
            case '\n': result += "\\n"; break;
            case '\r': result += "\\r"; break;
            case '\t': result += "\\t"; break;
            default: result += c; break;
        }
    }
    return result;
}

std::string JsonConverter::ConvertToJson(const PresentationInfo* info) {
    if (!info) {
        return "{}";
    }
    return ConvertToJson(*info);
}

std::string JsonConverter::ConvertToJsonWithCompatView(
    const PresentationInfo* info,
    const CompatibilityOptions& options
) {
    if (!info) {
        return "{}";
    }
    return ConvertToJsonWithCompatView(*info, options);
}

std::string JsonConverter::ConvertToJson(const PresentationInfo& info) {
    std::ostringstream oss;
    oss << "{\n";
    
    // 错误信息
    if (!info.error.empty()) {
        oss << "\"error\":\"" << EscapeJson(info.error) << "\",\n";
    }
    
    // 输出 master_slides（层次结构：母版包含其下的所有布局）
    oss << "\"master_slides\":[\n";
    for (size_t i = 0; i < info.masterSlides.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        oss << ConvertMasterSlideToJson(info.masterSlides[i]);
    }
    oss << "\n],\n";
    
    // 输出 content_slides
    oss << "\"content_slides\":[\n";
    for (size_t i = 0; i < info.slides.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        oss << "  " << ConvertSlideToJson(*info.slides[i]);
    }
    oss << "\n]";
    oss << "\n}";
    
    return oss.str();
}

std::string JsonConverter::ConvertSlideToJson(const SlideInfo& slide) {
    std::ostringstream oss;
    oss << "{\n";
    oss << "    \"page_number\":" << slide.slideNumber << ",\n";
    oss << "    \"title\":\"" << EscapeJson(slide.title) << "\",\n";
    oss << "    \"sub_title\":\"" << EscapeJson(slide.subTitle) << "\",\n";
    
    // 添加布局信息
    if (!slide.layoutName.empty()) {
        oss << "    \"layout_name\":\"" << EscapeJson(slide.layoutName) << "\",\n";
    }
    
    if (!slide.masterId.empty()) {
        oss << "    \"master_id\":\"" << EscapeJson(slide.masterId) << "\",\n";
    }
    
    if (slide.layoutIndex > 0) {
        oss << "    \"layout_index\":" << slide.layoutIndex << ",\n";
    }
    
    oss << "    \"shapes\":[\n";
    
    for (size_t i = 0; i < slide.elements.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        try {
            oss << "      " << slide.elements[i]->ToJson();
        } catch (const std::exception&) {
            oss << "      {}";
        }
    }
    
    oss << "\n    ]";
    oss << "\n  }";
    return oss.str();
}

std::string JsonConverter::ConvertToJsonWithCompatView(
    const PresentationInfo& info,
    const CompatibilityOptions& options
) {
    const std::string canonicalJson = ConvertToJson(info);

    ordered_json root;
    try {
        root = ordered_json::parse(canonicalJson);
    } catch (...) {
        // Keep behavior robust: return canonical JSON if parsing unexpectedly fails.
        return canonicalJson;
    }

    root["compat_view"] = BuildCompatView(info, options);
    return root.dump(2);
}

std::string JsonConverter::ConvertMasterSlideToJson(const MasterSlideInfo& master) {
    std::ostringstream oss;
    oss << "  {\n";
    oss << "    \"master_id\":\"" << EscapeJson(master.masterId) << "\",\n";
    oss << "    \"master_name\":\"" << EscapeJson(master.masterName) << "\",\n";
    
    // 输出母版形状
    oss << "    \"shapes\":[\n";
    for (size_t i = 0; i < master.shapes.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        try {
            oss << "      " << master.shapes[i]->ToJson();
        } catch (const std::exception&) {
            oss << "      {}";
        }
    }
    oss << "\n    ],\n";
    
    // 输出布局列表
    oss << "    \"layouts\":[\n";
    for (size_t i = 0; i < master.layouts.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        oss << ConvertLayoutToJson(master.layouts[i]);
    }
    oss << "\n    ]";
    oss << "\n  }";
    
    return oss.str();
}

std::string JsonConverter::ConvertLayoutToJson(const LayoutInfo& layout) {
    std::ostringstream oss;
    oss << "      {\n";
    oss << "        \"layout_index\":" << layout.layoutIndex << ",\n";
    oss << "        \"layout_name\":\"" << EscapeJson(layout.layoutName) << "\",\n";
    oss << "        \"layout_id\":\"" << EscapeJson(layout.layoutId) << "\",\n";
    
    // 输出占位符
    oss << "        \"placeholders\":[";
    for (size_t i = 0; i < layout.placeholders.size(); ++i) {
        if (i > 0) {
            oss << ",";
        }
        oss << "\"" << EscapeJson(layout.placeholders[i]) << "\"";
    }
    oss << "],\n";
    
    // 输出布局形状
    oss << "        \"shapes\":[\n";
    for (size_t i = 0; i < layout.shapes.size(); ++i) {
        if (i > 0) {
            oss << ",\n";
        }
        try {
            oss << "          " << layout.shapes[i]->ToJson();
        } catch (const std::exception&) {
            oss << "          {}";
        }
    }
    oss << "\n        ]";
    oss << "\n      }";
    
    return oss.str();
}

} // namespace OfficeHelper

