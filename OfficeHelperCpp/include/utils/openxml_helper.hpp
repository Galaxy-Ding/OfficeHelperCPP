#pragma once

#include <string>
#include <cstdint>
#include <memory>
#include "pugixml.hpp"

namespace OfficeHelper {

/**
 * OpenXML 辅助类
 * 提供 OpenXML 操作所需的常量、命名空间、单位转换和 XML 节点创建辅助函数
 */
class OpenXmlHelper {
public:
    OpenXmlHelper() = delete; // 静态类

    // ========== OpenXML 命名空间常量 ==========
    
    // Presentation 命名空间
    static constexpr const char* NS_PRESENTATION = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static constexpr const char* NS_PRESENTATION_PREFIX = "p";
    
    // Drawing 命名空间
    static constexpr const char* NS_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static constexpr const char* NS_DRAWING_PREFIX = "a";
    
    // Relationships 命名空间
    static constexpr const char* NS_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";
    static constexpr const char* NS_RELATIONSHIPS_PREFIX = "r";
    
    // Office Document 命名空间
    static constexpr const char* NS_OFFICE_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    
    // Content Types 命名空间
    static constexpr const char* NS_CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
    
    // ========== 单位转换常量 ==========
    
    // EMU (English Metric Units) 转换常量
    static constexpr int64_t EMU_PER_INCH = 914400;
    static constexpr int64_t EMU_PER_CM = 360000;  // 914400 / 2.54 ≈ 360000
    static constexpr int64_t EMU_PER_POINT = 12700;  // 914400 / 72 ≈ 12700
    
    // 字体大小：OpenXML 使用 1/100 point 作为单位
    static constexpr int32_t FONT_SIZE_UNIT_PER_POINT = 100;

    // ========== XML 文档创建辅助函数 ==========
    
    /**
     * 创建新的 XML 文档并设置命名空间
     * @param rootElementName 根元素名称（如 "presentation"）
     * @param rootNamespace 根元素命名空间
     * @param rootNamespacePrefix 根元素命名空间前缀
     * @return XML 文档指针
     */
    static std::unique_ptr<pugi::xml_document> CreateDocument(
        const std::string& rootElementName,
        const std::string& rootNamespace,
        const std::string& rootNamespacePrefix = ""
    );

    /**
     * 为 XML 节点设置命名空间属性
     * @param node XML 节点
     * @param prefix 命名空间前缀
     * @param uri 命名空间 URI
     */
    static void SetNamespace(pugi::xml_node node, const std::string& prefix, const std::string& uri);

    /**
     * 创建带命名空间的元素节点
     * @param parent 父节点
     * @param name 元素名称（不含前缀）
     * @param namespaceUri 命名空间 URI
     * @param namespacePrefix 命名空间前缀
     * @return 创建的节点
     */
    static pugi::xml_node CreateElement(
        pugi::xml_node parent,
        const std::string& name,
        const std::string& namespaceUri,
        const std::string& namespacePrefix
    );

    /**
     * 创建带命名空间的属性
     * @param node 节点
     * @param name 属性名称（不含前缀）
     * @param value 属性值
     * @param namespaceUri 命名空间 URI
     * @param namespacePrefix 命名空间前缀
     * @return 创建的属性
     */
    static pugi::xml_attribute CreateAttribute(
        pugi::xml_node node,
        const std::string& name,
        const std::string& value,
        const std::string& namespaceUri,
        const std::string& namespacePrefix
    );

    // ========== 单位转换函数 ==========
    
    /**
     * 厘米转 EMU
     * @param cm 厘米值
     * @return EMU 值
     */
    static int64_t CmToEmu(double cm);

    /**
     * EMU 转厘米
     * @param emu EMU 值
     * @return 厘米值
     */
    static double EmuToCm(int64_t emu);

    /**
     * Points 转 EMU
     * @param points Points 值
     * @return EMU 值
     */
    static int64_t PointsToEmu(double points);

    /**
     * EMU 转 Points
     * @param emu EMU 值
     * @return Points 值
     */
    static double EmuToPoints(int64_t emu);

    /**
     * Points 转字体大小单位（1/100 point）
     * @param points Points 值
     * @return 字体大小单位值（如 12pt = 1200）
     */
    static int32_t PointsToFontSize(double points);

    /**
     * 字体大小单位转 Points
     * @param fontSize 字体大小单位值
     * @return Points 值
     */
    static double FontSizeToPoints(int32_t fontSize);

    // ========== 关系 ID 管理 ==========
    
    /**
     * 生成下一个关系 ID
     * @param currentId 当前关系 ID（如 "rId1"）
     * @return 下一个关系 ID（如 "rId2"）
     */
    static std::string GetNextRelationshipId(const std::string& currentId);

    /**
     * 从关系 ID 字符串中提取数字
     * @param relationshipId 关系 ID（如 "rId1"）
     * @return 数字部分（如 1），失败返回 -1
     */
    static int32_t ExtractRelationshipIdNumber(const std::string& relationshipId);

    /**
     * 生成关系 ID
     * @param number 关系 ID 数字
     * @return 关系 ID 字符串（如 "rId1"）
     */
    static std::string GenerateRelationshipId(int32_t number);

    // ========== 形状 ID 管理 ==========
    
    /**
     * 生成下一个形状 ID
     * @param currentId 当前形状 ID
     * @return 下一个形状 ID
     */
    static int32_t GetNextShapeId(int32_t currentId);

    // ========== XML 序列化辅助 ==========
    
    /**
     * 将 XML 文档序列化为字符串
     * @param doc XML 文档
     * @param indent 是否格式化（添加缩进）
     * @return XML 字符串
     */
    static std::string DocumentToString(const pugi::xml_document& doc, bool indent = true);

    /**
     * 将 XML 节点序列化为字符串
     * @param node XML 节点
     * @param indent 是否格式化（添加缩进）
     * @return XML 字符串
     */
    static std::string NodeToString(const pugi::xml_node& node, bool indent = true);
};

} // namespace OfficeHelper

