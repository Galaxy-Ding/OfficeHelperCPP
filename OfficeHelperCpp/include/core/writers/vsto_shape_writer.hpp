#pragma once

/**
 * @deprecated 此文件已废弃，不再使用。
 * 第五阶段已完成从 VSTO/COM 到 OpenXML 的迁移。
 * 请使用 OpenXmlShapeWriter 替代。
 * 
 * 此文件保留仅作为参考，可能会在后续版本中移除。
 */

#include <string>
#include <memory>
#include <unordered_map>
#include "models/json/shape_json_data.hpp"

// COM 前向声明
struct ISlide;
struct IShape;

namespace OfficeHelper {

/**
 * @deprecated VSTO 形状写入器 - 已废弃
 * 负责创建和配置各种形状（文本框、图片、表格等）
 * 
 * 此类已不再使用，请使用 OpenXmlShapeWriter 替代。
 */
class VstoShapeWriter {
public:
    VstoShapeWriter();
    ~VstoShapeWriter() = default;
    
    /**
     * 创建形状
     * @param slide 幻灯片对象
     * @param shapeData 形状数据
     * @param shapeMapById 形状ID映射（用于连接线绑定，可选）
     * @return 创建的形状对象，失败返回 nullptr
     */
    void* CreateShape(void* slide, const ShapeJsonData& shapeData, 
                     std::unordered_map<std::string, void*>* shapeMapById = nullptr);
    
    /**
     * 创建文本框
     */
    void* CreateTextBox(void* slide, const ShapeJsonData& shapeData);
    
    /**
     * 创建图片
     */
    void* CreatePicture(void* slide, const ShapeJsonData& shapeData);
    
    /**
     * 创建表格
     */
    void* CreateTable(void* slide, const ShapeJsonData& shapeData);
    
    /**
     * 创建自动形状
     */
    void* CreateAutoShape(void* slide, const ShapeJsonData& shapeData);
    
    /**
     * 创建组合
     */
    void* CreateGroup(void* slide, const ShapeJsonData& shapeData);
    
    /**
     * 创建连接线
     */
    void* CreateConnection(void* slide, const ShapeJsonData& shapeData,
                       std::unordered_map<std::string, void*>* shapeMapById = nullptr);

private:
    /**
     * 应用位置和大小
     */
    void ApplyPositionAndSize(void* shape, const ShapeJsonData& shapeData);
    
    /**
     * 应用文本
     */
    void ApplyText(void* shape, const std::vector<TextRunJsonData>& textRuns);
    
    /**
     * 应用文本框格式
     */
    void ApplyTextBoxFormatting(void* shape, const TextBoxPropertiesJsonData* textboxProperties);
    
    /**
     * 从 Base64 创建临时图片文件
     */
    std::string CreateTempImageFile(const std::string& base64Image, const std::string& imageFormat);
    
    /**
     * 创建占位符形状
     */
    void* CreatePlaceholderShape(void* slide, const ShapeJsonData& shapeData, const std::string& defaultName);
    
    /**
     * 获取自动形状类型
     */
    int GetAutoShapeType(const std::string& specialType);
    
    /**
     * 映射文本方向
     */
    int MapOrientation(const std::string& textOrientation);
    
    /**
     * 映射自动调整大小
     */
    int ConvertStringToAutoSize(const std::string& autoFit);
    
    /**
     * 映射垂直对齐
     */
    int ConvertStringToVerticalAnchor(const std::string& verticalAlign);
    
    /**
     * 获取连接线类型
     */
    int GetConnectorType(const std::string& specialType);
    
    /**
     * 尝试绑定连接点到目标形状
     */
    void TryBindConnectionPoints(void* connectorShape, void* slide, const ShapeJsonData& shapeData,
                                std::unordered_map<std::string, void*>* shapeMapById);
};

} // namespace OfficeHelper

