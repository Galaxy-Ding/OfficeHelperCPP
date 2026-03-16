#pragma once

#include <string>
#include <vector>
#include <memory>
#include <sstream>
#include <optional>
#include "models/json/text_run_json_data.hpp"
#include "models/json/fill_json_data.hpp"
#include "models/json/line_json_data.hpp"
#include "models/json/shadow_json_data.hpp"
#include "models/json/picture_json_data.hpp"
#include "models/json/table_json_data.hpp"
#include "models/json/textbox_properties_json_data.hpp"

namespace OfficeHelper {

struct ShapeJsonData {
    std::string id;
    std::string type;  // "textbox", "picture", "table", "autoshape", "group", "connection", "line"
    std::string name;
    std::string specialType;
    
    // 位置信息（格式："left,top,width,height" 厘米）
    std::string box;
    float rotation = 0.0f;
    
    // 组件数据（可选）
    int hasText = 0;
    std::vector<TextRunJsonData> text;
    std::unique_ptr<TextBoxPropertiesJsonData> textBoxProperties;
    
    std::unique_ptr<FillJsonData> fill;
    std::unique_ptr<LineJsonData> line;
    std::unique_ptr<ShadowJsonData> shadow;
    std::unique_ptr<PictureJsonData> picture;
    std::unique_ptr<TableJsonData> table;
    
    // 子元素（用于Group）
    std::vector<ShapeJsonData> children;
    
    // 连接线信息（用于Connection）
    std::string startShapeId;
    int startIndex = 0;
    std::string endShapeId;
    int endIndex = 0;

    // 线条起终点坐标（单位：cm）
    std::optional<double> startX;
    std::optional<double> startY;
    std::optional<double> endX;
    std::optional<double> endY;
    
    /**
     * 解析位置和大小信息
     * @param left 输出：左边距（厘米）
     * @param top 输出：上边距（厘米）
     * @param width 输出：宽度（厘米）
     * @param height 输出：高度（厘米）
     * @return 是否成功解析
     */
    bool TryParseBox(double& left, double& top, double& width, double& height) const {
        if (box.empty()) {
            return false;
        }
        
        // 解析格式："left,top,width,height"
        std::istringstream iss(box);
        std::string token;
        std::vector<double> values;
        
        while (std::getline(iss, token, ',')) {
            try {
                values.push_back(std::stod(token));
            } catch (...) {
                return false;
            }
        }
        
        if (values.size() != 4) {
            return false;
        }
        
        left = values[0];
        top = values[1];
        width = values[2];
        height = values[3];
        
        return true;
    }

    bool HasValidLineCoordinates() const {
        return startX.has_value() && startY.has_value() && endX.has_value() && endY.has_value() &&
               *startX >= 0.0 && *startY >= 0.0 && *endX >= 0.0 && *endY >= 0.0;
    }

    bool TryGetLineCoordinates(
        double& sx,
        double& sy,
        double& ex,
        double& ey
    ) const {
        if (!HasValidLineCoordinates()) {
            return false;
        }
        sx = *startX;
        sy = *startY;
        ex = *endX;
        ey = *endY;
        return true;
    }
};

} // namespace OfficeHelper

