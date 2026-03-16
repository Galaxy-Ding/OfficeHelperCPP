#pragma once

#include <string>
#include <vector>

namespace OfficeHelper {

struct WordTemplateFillReport {
    bool ok = false;
    std::string error;

    int textReplacementCount = 0;
    bool imageInserted = false;
    std::string imageRelationshipId;   // e.g. "rId20"
    std::string imageTargetZipPath;    // e.g. "word/media/image8.png"

    // Simple post-conditions used for "verify" in the runner.
    bool placeholderTextGone = false;
    bool relationshipPresent = false;
    bool mediaPartPresent = false;
};

class WordTemplateFiller {
public:
    // Reads a DOCX, replaces placeholders (Version/Name/Action) with random mixed symbols,
    // replaces the ImgDevFrontlooking placeholder with an inline image, writes to outputDocx,
    // then verifies basic post-conditions by re-opening the output docx.
    static WordTemplateFillReport FillAndVerify(
        const std::string& inputDocx,
        const std::string& outputDocx
    );
};

} // namespace OfficeHelper

