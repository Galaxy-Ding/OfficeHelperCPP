#include "core/validators/json_diff_validator.hpp"

#include <nlohmann/json.hpp>

#include <string>
#include <vector>

namespace OfficeHelper {

namespace {

using json = nlohmann::json;

struct DiffStats {
    int missingField = 0;
    int extraField = 0;
    int typeMismatch = 0;
    int valueMismatch = 0;
    int countMismatch = 0;
    std::vector<json> details;
};

std::string TypeName(const json& value) {
    if (value.is_null()) return "null";
    if (value.is_boolean()) return "boolean";
    if (value.is_number_integer()) return "integer";
    if (value.is_number_float()) return "number";
    if (value.is_number_unsigned()) return "unsigned";
    if (value.is_string()) return "string";
    if (value.is_array()) return "array";
    if (value.is_object()) return "object";
    return "unknown";
}

void AppendDetail(DiffStats& stats, const json& item) {
    if (stats.details.size() < 200) {
        stats.details.push_back(item);
    }
}

void CompareNode(
    const json& generated,
    const json& baseline,
    const std::string& path,
    const CompareOptions& options,
    DiffStats& stats
) {
    if (generated.type() != baseline.type()) {
        stats.typeMismatch++;
        AppendDetail(stats, {
            {"type", "TYPE_MISMATCH"},
            {"path", path},
            {"expected_type", TypeName(baseline)},
            {"actual_type", TypeName(generated)}
        });
        return;
    }

    if (baseline.is_object()) {
        for (auto it = baseline.begin(); it != baseline.end(); ++it) {
            const std::string key = it.key();
            const std::string nextPath = path.empty() ? key : (path + "." + key);
            if (!generated.contains(key)) {
                stats.missingField++;
                AppendDetail(stats, {
                    {"type", "MISSING_FIELD"},
                    {"path", nextPath}
                });
                continue;
            }
            CompareNode(generated.at(key), it.value(), nextPath, options, stats);
        }

        for (auto it = generated.begin(); it != generated.end(); ++it) {
            const std::string key = it.key();
            if (baseline.contains(key)) {
                continue;
            }
            stats.extraField++;
            const std::string nextPath = path.empty() ? key : (path + "." + key);
            AppendDetail(stats, {
                {"type", "EXTRA_FIELD"},
                {"path", nextPath}
            });
        }
        return;
    }

    if (baseline.is_array()) {
        if (generated.size() != baseline.size()) {
            stats.countMismatch++;
            AppendDetail(stats, {
                {"type", "COUNT_MISMATCH"},
                {"path", path},
                {"expected_size", baseline.size()},
                {"actual_size", generated.size()}
            });
        }

        const size_t minSize = std::min(generated.size(), baseline.size());
        for (size_t i = 0; i < minSize; ++i) {
            CompareNode(
                generated.at(i),
                baseline.at(i),
                path + "[" + std::to_string(i) + "]",
                options,
                stats
            );
        }
        return;
    }

    if (options.strictValues && generated != baseline) {
        stats.valueMismatch++;
        AppendDetail(stats, {
            {"type", "VALUE_MISMATCH"},
            {"path", path},
            {"expected", baseline},
            {"actual", generated}
        });
    }
}

} // namespace

std::string JsonDiffValidator::CompareJson(
    const std::string& generatedJson,
    const std::string& baselineJson,
    const CompareOptions& options
) {
    json report = json::object();
    try {
        const json generated = json::parse(generatedJson);
        const json baseline = json::parse(baselineJson);

        DiffStats stats;
        CompareNode(generated, baseline, "", options, stats);

        report["missing_field"] = stats.missingField;
        report["extra_field"] = stats.extraField;
        report["type_mismatch"] = stats.typeMismatch;
        report["value_mismatch"] = stats.valueMismatch;
        report["count_mismatch"] = stats.countMismatch;
        report["passed"] = (stats.missingField == 0 &&
                            stats.extraField == 0 &&
                            stats.typeMismatch == 0 &&
                            (!options.strictValues || stats.valueMismatch == 0));
        report["details"] = std::move(stats.details);
        return report.dump(2);
    } catch (const std::exception& ex) {
        report["passed"] = false;
        report["error"] = std::string("Failed to compare JSON: ") + ex.what();
        return report.dump(2);
    }
}

} // namespace OfficeHelper

