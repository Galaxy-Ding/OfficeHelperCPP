#pragma once

#include <string>
#include <vector>

namespace OfficeHelper {

struct WordTemplateTextReplacement {
    std::string key;
    std::string value;
    std::string scope = "all"; // all | document | header | footer | exact part path
};

struct WordTemplateImageSpec {
    std::string placeholder;
    std::string image_path;
    std::string scope = "all";
    int width_emu = 1905000;
    int height_emu = 1143000;
};

struct WordTemplateBookmarkSpec {
    std::string name;
    std::string anchor_text;
    std::string scope = "all";
    std::string placement = "after"; // before | after | around
};

struct WordTemplateFillOptions {
    bool include_headers = true;
    bool include_footers = true;
};

struct WordTemplateFillRequest {
    std::vector<WordTemplateTextReplacement> replacements;
    std::vector<WordTemplateImageSpec> images;
    std::vector<WordTemplateBookmarkSpec> bookmarks;
    WordTemplateFillOptions options;
};

struct WordTemplateBookmarkReport {
    std::string name;
    std::string part_path;
    std::string anchor_text;
    std::string placement;
    int paragraph_index = 0;
};

struct WordTemplatePartReport {
    std::string part_path;
    int text_replacement_count = 0;
    int image_insert_count = 0;
    int bookmark_insert_count = 0;
};

struct WordTemplateFillReport {
    bool ok = false;
    std::string error;
    std::string input_docx;
    std::string output_docx;

    int processed_part_count = 0;
    int textReplacementCount = 0;
    int imageInsertedCount = 0;
    int bookmarkInsertedCount = 0;
    bool processedHeaders = false;
    bool processedFooters = false;

    // Legacy fields kept for the existing word runner.
    bool imageInserted = false;
    std::string imageRelationshipId;
    std::string imageTargetZipPath;
    bool placeholderTextGone = false;
    bool relationshipPresent = false;
    bool mediaPartPresent = false;

    std::vector<std::string> modified_parts;
    std::vector<std::string> unresolved_placeholders;
    std::vector<WordTemplatePartReport> part_reports;
    std::vector<WordTemplateBookmarkReport> bookmark_reports;
};

class WordTemplateFiller {
public:
    static bool ParseRequestJson(
        const std::string& requestJson,
        WordTemplateFillRequest& outRequest,
        std::string* outError = nullptr
    );

    static WordTemplateFillReport FillTemplate(
        const std::string& inputDocx,
        const std::string& outputDocx,
        const WordTemplateFillRequest& request
    );

    static WordTemplateFillReport FillTemplateFromJson(
        const std::string& inputDocx,
        const std::string& outputDocx,
        const std::string& requestJson
    );

    static std::string ReportToJson(const WordTemplateFillReport& report);

    // Backward-compatible demo entry retained for the existing runner binary.
    static WordTemplateFillReport FillAndVerify(
        const std::string& inputDocx,
        const std::string& outputDocx
    );
};

} // namespace OfficeHelper
