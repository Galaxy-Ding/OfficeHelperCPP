#include "utils/openxml_helper.hpp"
#include "utils/logger.hpp"
#include <sstream>
#include <algorithm>
#include <regex>
#include <iostream>

namespace OfficeHelper {

// ========== XML 文档创建辅助函数 ==========

std::unique_ptr<pugi::xml_document> OpenXmlHelper::CreateDocument(
    const std::string& rootElementName,
    const std::string& rootNamespace,
    const std::string& rootNamespacePrefix) {
    
    Logger::LogEnter(LogLayer::Utils, "OpenXmlHelper", "CreateDocument",
        "rootElement=" + rootElementName + ", namespace=" + rootNamespace);

    auto doc = std::make_unique<pugi::xml_document>();
    
    // 创建根元素
    std::string rootName = rootElementName;
    if (!rootNamespacePrefix.empty()) {
        rootName = rootNamespacePrefix + ":" + rootElementName;
    }
    
    pugi::xml_node root = doc->append_child(rootName.c_str());
    
    // 设置命名空间属性
    if (!rootNamespacePrefix.empty()) {
        std::string xmlnsAttr = "xmlns:" + rootNamespacePrefix;
        root.append_attribute(xmlnsAttr.c_str()).set_value(rootNamespace.c_str());
    } else {
        root.append_attribute("xmlns").set_value(rootNamespace.c_str());
    }
    
    Logger::LogExit(LogLayer::Utils, "OpenXmlHelper", "CreateDocument", "成功");
    return doc;
}

void OpenXmlHelper::SetNamespace(pugi::xml_node node, const std::string& prefix, const std::string& uri) {
    if (prefix.empty()) {
        node.append_attribute("xmlns").set_value(uri.c_str());
    } else {
        std::string xmlnsAttr = "xmlns:" + prefix;
        node.append_attribute(xmlnsAttr.c_str()).set_value(uri.c_str());
    }
}

pugi::xml_node OpenXmlHelper::CreateElement(
    pugi::xml_node parent,
    const std::string& name,
    const std::string& namespaceUri,
    const std::string& namespacePrefix) {
    
    std::string elementName = name;
    if (!namespacePrefix.empty()) {
        elementName = namespacePrefix + ":" + name;
    }
    
    pugi::xml_node node = parent.append_child(elementName.c_str());
    
    // 如果父节点还没有这个命名空间，添加命名空间声明
    // 注意：pugixml 不直接支持命名空间，我们使用前缀方式
    // 实际使用时需要在文档根节点声明命名空间
    
    return node;
}

pugi::xml_attribute OpenXmlHelper::CreateAttribute(
    pugi::xml_node node,
    const std::string& name,
    const std::string& value,
    const std::string& namespaceUri,
    const std::string& namespacePrefix) {
    
    std::string attrName = name;
    if (!namespacePrefix.empty()) {
        attrName = namespacePrefix + ":" + name;
    }
    
    pugi::xml_attribute attr = node.append_attribute(attrName.c_str());
    attr.set_value(value.c_str());
    
    return attr;
}

// ========== 单位转换函数 ==========

int64_t OpenXmlHelper::CmToEmu(double cm) {
    return static_cast<int64_t>(cm * EMU_PER_CM);
}

double OpenXmlHelper::EmuToCm(int64_t emu) {
    return static_cast<double>(emu) / EMU_PER_CM;
}

int64_t OpenXmlHelper::PointsToEmu(double points) {
    return static_cast<int64_t>(points * EMU_PER_POINT);
}

double OpenXmlHelper::EmuToPoints(int64_t emu) {
    return static_cast<double>(emu) / EMU_PER_POINT;
}

int32_t OpenXmlHelper::PointsToFontSize(double points) {
    return static_cast<int32_t>(points * FONT_SIZE_UNIT_PER_POINT);
}

double OpenXmlHelper::FontSizeToPoints(int32_t fontSize) {
    return static_cast<double>(fontSize) / FONT_SIZE_UNIT_PER_POINT;
}

// ========== 关系 ID 管理 ==========

std::string OpenXmlHelper::GetNextRelationshipId(const std::string& currentId) {
    int32_t number = ExtractRelationshipIdNumber(currentId);
    if (number < 0) {
        return GenerateRelationshipId(1);
    }
    return GenerateRelationshipId(number + 1);
}

int32_t OpenXmlHelper::ExtractRelationshipIdNumber(const std::string& relationshipId) {
    // 关系 ID 格式：rId1, rId2, ...
    std::regex pattern(R"(rId(\d+))");
    std::smatch match;
    
    if (std::regex_match(relationshipId, match, pattern)) {
        try {
            return std::stoi(match[1].str());
        } catch (...) {
            return -1;
        }
    }
    
    return -1;
}

std::string OpenXmlHelper::GenerateRelationshipId(int32_t number) {
    return "rId" + std::to_string(number);
}

// ========== 形状 ID 管理 ==========

int32_t OpenXmlHelper::GetNextShapeId(int32_t currentId) {
    // 形状 ID 通常从 2 开始（1 通常保留）
    if (currentId < 2) {
        return 2;
    }
    return currentId + 1;
}

// ========== XML 序列化辅助 ==========

std::string OpenXmlHelper::DocumentToString(const pugi::xml_document& doc, bool indent) {
    std::ostringstream oss;
    
    if (indent) {
        doc.save(oss, "  ", pugi::format_indent | pugi::format_default, pugi::encoding_utf8);
    } else {
        doc.save(oss, "", pugi::format_default, pugi::encoding_utf8);
    }
    
    return oss.str();
}

std::string OpenXmlHelper::NodeToString(const pugi::xml_node& node, bool indent) {
    std::ostringstream oss;
    
    if (indent) {
        node.print(oss, "  ", pugi::format_indent | pugi::format_default, pugi::encoding_utf8);
    } else {
        node.print(oss, "", pugi::format_default, pugi::encoding_utf8);
    }
    
    return oss.str();
}

} // namespace OfficeHelper

