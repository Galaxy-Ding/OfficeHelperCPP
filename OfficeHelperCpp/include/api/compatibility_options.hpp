#pragma once

#include <string>

namespace OfficeHelper {

struct CompatibilityOptions {
    std::string compatMode = "legacy_debug_v1";
    std::string titleYamlPath;
    std::string titleConfigVersion;
    // Keep legacy-aligned behavior by default: no text-order fallback when
    // TitleDetector has no level-1/level-2 hit.
    bool enableTitleFallback = false;
    // Emit per-slide title source diagnostics in legacy conversion logs.
    bool enableTitleDiagnostics = false;
    bool strictSchema = false;
    bool strictValues = false;
    bool emitDiffReport = true;
};

struct CompareOptions {
    bool strictSchema = true;
    bool strictValues = true;
};

} // namespace OfficeHelper
