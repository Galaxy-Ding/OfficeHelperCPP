#pragma once

#include <string>
#include "models/json/text_shadow_json_data.hpp"
#include "models/json/text_glow_json_data.hpp"
#include "models/json/text_reflection_json_data.hpp"
#include "models/json/text_soft_edge_json_data.hpp"

namespace OfficeHelper {

struct TextEffectsJsonData {
    std::unique_ptr<TextShadowJsonData> shadow;
    std::unique_ptr<TextGlowJsonData> glow;
    std::unique_ptr<TextReflectionJsonData> reflection;
    std::unique_ptr<TextSoftEdgeJsonData> softEdge;
};

} // namespace OfficeHelper

