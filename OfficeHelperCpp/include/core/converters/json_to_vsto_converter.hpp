#pragma once

#include <string>
#include <memory>
#include "models/json/presentation_json_data.hpp"
#include <nlohmann/json.hpp>

namespace OfficeHelper {

/**
 * JSON到VSTO转换器
 * 将JSON字符串解析为PresentationJsonData对象
 */
class JsonToVstoConverter {
public:
    JsonToVstoConverter() = default;
    ~JsonToVstoConverter() = default;
    
    /**
     * 从JSON字符串解析为PresentationJsonData
     * @param json JSON字符串
     * @return PresentationJsonData对象，失败时返回nullptr
     */
    std::unique_ptr<PresentationJsonData> ParseJson(const std::string& json);
    
    /**
     * 验证JSON数据
     * @param data PresentationJsonData对象
     * @return 是否有效
     */
    bool ValidateJsonData(const PresentationJsonData& data);

private:
    /**
     * 解析幻灯片
     */
    SlideJsonData ParseSlide(const nlohmann::json& slideJson);
    
    /**
     * 解析形状
     */
    ShapeJsonData ParseShape(const nlohmann::json& shapeJson);
    
    /**
     * 解析文本运行
     */
    TextRunJsonData ParseTextRun(const nlohmann::json& textRunJson);
    
    /**
     * 解析填充
     */
    std::unique_ptr<FillJsonData> ParseFill(const nlohmann::json& fillJson);
    
    /**
     * 解析线条
     */
    std::unique_ptr<LineJsonData> ParseLine(const nlohmann::json& lineJson);
    
    /**
     * 解析阴影
     */
    std::unique_ptr<ShadowJsonData> ParseShadow(const nlohmann::json& shadowJson);
    
    /**
     * 解析图片
     */
    std::unique_ptr<PictureJsonData> ParsePicture(const nlohmann::json& pictureJson);
    
    /**
     * 解析表格
     */
    std::unique_ptr<TableJsonData> ParseTable(const nlohmann::json& tableJson);
};

} // namespace OfficeHelper

