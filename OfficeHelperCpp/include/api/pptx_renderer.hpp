#pragma once

#include <string>

namespace OfficeHelper {

struct PptxRenderOptions {
    // Currently supported: "libreoffice"
    std::string engine = "libreoffice";

    // Optional explicit path to soffice.com/soffice.exe. If empty, resolver searches env/PATH/common install dirs.
    std::string soffice_path;

    // External process timeout. 0 = no timeout.
    int timeout_sec = 300;
};

class PptxRenderer {
public:
    // Render PPTX slides to images into output_dir (creates rendered/ + report files).
    // out_report_json_utf8: optional JSON report string (UTF-8).
    static bool RenderToDirectory(
        const std::string& pptx_path,
        const std::string& output_dir,
        const PptxRenderOptions& options = PptxRenderOptions(),
        std::string* out_report_json_utf8 = nullptr
    );
};

} // namespace OfficeHelper
