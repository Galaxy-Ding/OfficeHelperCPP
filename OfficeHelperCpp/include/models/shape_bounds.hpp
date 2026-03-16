#pragma once

namespace OfficeHelper {

struct ShapeBounds {
    double x = 0.0;      // 厘米
    double y = 0.0;     // 厘米
    double width = 0.0; // 厘米
    double height = 0.0; // 厘米
    double rotation = 0.0; // 旋转角度（度）
    bool flipHorizontal = false;
    bool flipVertical = false;
    
    bool IsValid() const {
        return width > 0.0 && height > 0.0;
    }
};

} // namespace OfficeHelper

