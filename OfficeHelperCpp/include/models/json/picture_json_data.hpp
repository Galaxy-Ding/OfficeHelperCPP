#pragma once

#include <string>

namespace OfficeHelper {

struct PictureJsonData {
    std::string imageBase64;
    std::string imageFormat;
    int originalWidth = 0;
    int originalHeight = 0;
};

} // namespace OfficeHelper

