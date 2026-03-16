#include "elements/base_element.hpp"
#include <algorithm>
#include <sstream>
#include <cctype>

namespace OfficeHelper {

void BaseElement::AddComponent(std::shared_ptr<IElementComponent> component) {
    if (!component) {
        return;
    }
    components_[component->GetComponentType()] = component;
}

void BaseElement::RemoveComponent(const std::string& componentType) {
    components_.erase(componentType);
}

bool BaseElement::HasComponent(const std::string& componentType) const {
    return components_.find(componentType) != components_.end();
}

std::vector<std::shared_ptr<IElementComponent>> BaseElement::GetAllComponents() const {
    std::vector<std::shared_ptr<IElementComponent>> result;
    result.reserve(components_.size());
    for (const auto& pair : components_) {
        result.push_back(pair.second);
    }
    return result;
}

// 辅助函数：转义JSON字符串
static std::string EscapeJson(const std::string& s) {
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

// 辅助函数：将字符串转为小写
static std::string ToLower(const std::string& s) {
    std::string result = s;
    std::transform(
        result.begin(),
        result.end(),
        result.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return result;
}

std::string BaseElement::ToJson() const {
    std::vector<std::string> parts;
    
    // 基本属性
    std::string elementType = ToLower(GetElementType());
    parts.push_back("\"type\":\"" + EscapeJson(elementType) + "\"");
    parts.push_back("\"name\":\"" + EscapeJson(name) + "\"");
    if (!id.empty()) {
        parts.push_back("\"id\":\"" + EscapeJson(id) + "\"");
    }
    
    if (!specialType.empty()) {
        parts.push_back("\"special_type\":\"" + EscapeJson(specialType) + "\"");
    } else if (elementType == "autoshape") {
        // 兼容旧版导出：自动形状默认输出 rectangle。
        parts.push_back("\"special_type\":\"rectangle\"");
    }
    
    // 嵌套组件映射（组件类型 -> JSON字段名）
    std::unordered_map<std::string, std::string> nestedComponents = {
        {"Shadow", "shadow"},
        {"Fill", "fill"},
        {"Line", "line"},
        {"Picture", "picture"},
        {"TextboxProperties", "textbox_properties"}
    };

    auto appendComponent = [&](const std::shared_ptr<IElementComponent>& component) {
        if (!component || !component->IsEnabled()) {
            return;
        }

        try {
            std::string json = component->ToJson();
            if (json == "null") {
                return;
            }

            std::string componentType = component->GetComponentType();
            std::string content = json;

            // 移除可能的外层大括号
            if (content.length() >= 2 && content[0] == '{' && content[content.length() - 1] == '}') {
                content = content.substr(1, content.length() - 2);
            }

            auto nestedIt = nestedComponents.find(componentType);
            if (nestedIt != nestedComponents.end()) {
                if (!content.empty()) {
                    parts.push_back("\"" + nestedIt->second + "\":{" + content + "}");
                }
                return;
            }

            if (componentType == "Position") {
                if (!content.empty()) {
                    parts.push_back(content);
                }
                return;
            }

            if (componentType == "Text" || componentType == "LineCoordinates") {
                if (!content.empty()) {
                    parts.push_back(content);
                }
                return;
            }
        } catch (const std::exception&) {
            // 忽略组件转换错误
        }
    };

    // 固定输出顺序，保持与历史 JSON 一致。
    const std::vector<std::string> orderedComponentTypes = {
        "Position",
        "LineCoordinates",
        "Picture",
        "Fill",
        "Line",
        "Shadow",
        "Text",
        "TextboxProperties"
    };

    bool hasEffectiveTextComponent = false;
    auto textIt = components_.find("Text");
    if (textIt != components_.end() && textIt->second && textIt->second->IsEnabled()) {
        try {
            hasEffectiveTextComponent = (textIt->second->ToJson() != "null");
        } catch (const std::exception&) {
            hasEffectiveTextComponent = false;
        }
    }

    const bool needsDefaultHasText =
        !hasEffectiveTextComponent &&
        (elementType == "autoshape" || elementType == "textbox" ||
         elementType == "picture" || elementType == "connection" ||
         elementType == "line");
    bool appendedDefaultHasText = false;

    for (const auto& componentType : orderedComponentTypes) {
        auto it = components_.find(componentType);
        if (it == components_.end()) {
            continue;
        }
        appendComponent(it->second);

        if (componentType == "Position" && needsDefaultHasText && !appendedDefaultHasText) {
            parts.push_back("\"hastext\":0");
            appendedDefaultHasText = true;
        }
    }
    
    // 连接所有部分
    std::ostringstream oss;
    oss << "{";
    for (size_t i = 0; i < parts.size(); ++i) {
        if (i > 0) {
            oss << ",";
        }
        oss << parts[i];
    }
    oss << "}";
    return oss.str();
}

} // namespace OfficeHelper

