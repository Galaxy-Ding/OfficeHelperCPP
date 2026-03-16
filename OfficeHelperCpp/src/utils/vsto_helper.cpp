#include "utils/vsto_helper.hpp"

namespace OfficeHelper {

double VstoHelper::CmToPoints(double cm) {
    return UnitConverter::CmToPoints(cm);
}

double VstoHelper::PointsToCm(double points) {
    return UnitConverter::PointsToCm(points);
}

} // namespace OfficeHelper

