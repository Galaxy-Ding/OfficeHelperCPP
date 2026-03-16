#pragma once

#include <string>
#include <memory>
#include <unordered_map>
#include "models/json/shape_json_data.hpp"
#include "pugixml.hpp"

namespace OfficeHelper {

/**
 * OpenXML 形状写入器
 * 负责生成各种形状的 OpenXML XML 节点（文本框、图片、表格等）
 */
class OpenXmlShapeWriter {
public:
    OpenXmlShapeWriter();
    ~OpenXmlShapeWriter() = default;

    /**
     * 创建形状 XML 节点
     * @param parentNode 父节点（通常是 slide 的 shapeTree）
     * @param shapeData 形状数据
     * @param shapeId 形状 ID（从 2 开始）
     * @param shapeMapById 形状ID映射（用于连接线绑定，可选）
     * @return 创建的 XML 节点，失败返回空节点
     */
    pugi::xml_node CreateShape(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId,
        std::unordered_map<std::string, pugi::xml_node>* shapeMapById = nullptr
    );

    /**
     * 创建文本框 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreateTextBox(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId
    );

    /**
     * 创建自动形状 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreateAutoShape(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId
    );

    /**
     * 创建图片 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @param relationshipId 关系 ID（用于引用媒体文件）
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreatePicture(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId,
        const std::string& relationshipId
    );

    /**
     * 创建表格 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreateTable(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId
    );

    /**
     * 创建组合 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @param nextShapeId 下一个可用的形状 ID（会被更新）
     * @param shapeMapById 形状ID映射（可选）
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreateGroup(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId,
        int32_t& nextShapeId,
        std::unordered_map<std::string, pugi::xml_node>* shapeMapById = nullptr
    );

    /**
     * 创建连接线 XML 节点
     * @param parentNode 父节点
     * @param shapeData 形状数据
     * @param shapeId 形状 ID
     * @param shapeMapById 形状ID映射（用于查找连接目标）
     * @return 创建的 XML 节点
     */
    pugi::xml_node CreateConnection(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId,
        const std::unordered_map<std::string, pugi::xml_node>* shapeMapById = nullptr
    );

    /**
     * 应用文本到形状节点
     * @param shapeNode 形状节点（必须包含 <p:txBody>）
     * @param textRuns 文本运行列表
     */
    void ApplyText(
        pugi::xml_node shapeNode,
        const std::vector<TextRunJsonData>& textRuns
    );

    /**
     * 应用文本框格式
     * @param shapeNode 形状节点
     * @param textBoxProperties 文本框属性
     */
    void ApplyTextBoxFormatting(
        pugi::xml_node shapeNode,
        const TextBoxPropertiesJsonData* textBoxProperties
    );

private:
    /**
     * 创建形状的非可视属性节点（nvSpPr）
     */
    pugi::xml_node CreateNonVisualShapeProperties(
        pugi::xml_node parentNode,
        const std::string& shapeName,
        int32_t shapeId
    );

    /**
     * 创建形状属性节点（spPr）- 位置、大小、几何等
     */
    pugi::xml_node CreateShapeProperties(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData
    );

    /**
     * 创建普通线条（p:sp + a:prstGeom=line）
     */
    pugi::xml_node CreateLineShape(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData,
        int32_t shapeId
    );

    /**
     * 创建文本框体节点（txBody）
     */
    pugi::xml_node CreateTextBoxBody(
        pugi::xml_node parentNode,
        const ShapeJsonData& shapeData
    );

    /**
     * 创建文本运行节点（a:r）
     */
    pugi::xml_node CreateTextRun(
        pugi::xml_node parentNode,
        const TextRunJsonData& textRun
    );

    /**
     * 创建文本运行属性节点（a:rPr）
     */
    pugi::xml_node CreateTextRunProperties(
        pugi::xml_node parentNode,
        const TextRunJsonData& textRun
    );

    /**
     * 创建填充节点（a:fill）
     */
    pugi::xml_node CreateFill(
        pugi::xml_node parentNode,
        const FillJsonData* fillData
    );

    /**
     * 创建线条节点（a:ln）
     */
    pugi::xml_node CreateLine(
        pugi::xml_node parentNode,
        const LineJsonData* lineData
    );

    /**
     * 获取自动形状的预设几何类型
     */
    std::string GetPresetGeometryType(const std::string& specialType);

    /**
     * 获取文本方向枚举值
     */
    std::string GetTextOrientation(const std::string& orientation);

    /**
     * 获取自动适应类型
     */
    std::string GetAutoFitType(const std::string& autoFit);

    /**
     * 获取垂直对齐类型
     */
    std::string GetVerticalAnchor(const std::string& verticalAlign);

    /**
     * 获取连接线类型
     */
    std::string GetConnectorType(const std::string& specialType);

    /**
     * 解析颜色值（支持 RGB 和 schemeColor）
     */
    std::string ParseColor(const std::string& color, const std::string& schemeColor = "");

    bool IsConnectorLine(const ShapeJsonData& shapeData) const;
    bool TryResolveLineEndpoints(
        const ShapeJsonData& shapeData,
        double& startX,
        double& startY,
        double& endX,
        double& endY
    ) const;
    void BuildBoundsFromLineEndpoints(
        double startX,
        double startY,
        double endX,
        double endY,
        double& left,
        double& top,
        double& width,
        double& height,
        bool& flipHorizontal,
        bool& flipVertical
    ) const;
};

} // namespace OfficeHelper

