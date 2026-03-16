#include "models/color_info.hpp"
#include <sstream>
#include <iomanip>

namespace OfficeHelper {

std::string ColorInfo::ToHexString() const {
    if (type != "rgb") {
        return "";
    }
    
    std::ostringstream oss;
    oss << std::hex << std::setfill('0') << std::setw(2) << static_cast<int>(r)
        << std::setw(2) << static_cast<int>(g)
        << std::setw(2) << static_cast<int>(b);
    return oss.str();
}

} // namespace OfficeHelper

