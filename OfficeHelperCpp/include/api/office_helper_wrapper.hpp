#pragma once

#include <string>
#include "api/compatibility_options.hpp"
#include "api/excel_read_options.hpp"
#include "api/pptx_renderer.hpp"
#include "api/word_template_filler.hpp"

namespace OfficeHelper {

/**
 * OfficeHelper 静态包装器
 * 提供简洁的静态方法，封装底层实现
 */
class OfficeHelperWrapper {
public:
    // 禁止实例化（静态类）
    OfficeHelperWrapper() = delete;
    ~OfficeHelperWrapper() = delete;
    OfficeHelperWrapper(const OfficeHelperWrapper&) = delete;
    OfficeHelperWrapper& operator=(const OfficeHelperWrapper&) = delete;

    // 版本信息
    static constexpr const char* VERSION = "2.0.0-CPP";

    /**
     * 分析 PowerPoint 文件，返回 JSON 字符串
     * @param filePath PowerPoint 文件路径（UTF-8）
     * @return JSON 字符串，失败时返回包含 error 字段的 JSON
     */
    static std::string AnalyzePowerPoint(const std::string& filePath);
    static std::string AnalyzePowerPointToCanonicalJson(const std::string& filePath);
    static std::string AnalyzePowerPointToCanonicalCompatJson(
        const std::string& filePath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );

    /**
     * 分析 PowerPoint 文件并保存到 JSON 文件
     * @param filePath PowerPoint 文件路径
     * @param outputPath 输出 JSON 文件路径
     * @return 是否成功
     */
    static bool AnalyzePowerPointToFile(
        const std::string& filePath,
        const std::string& outputPath
    );
    static bool AnalyzePowerPointToCanonicalCompatJsonFile(
        const std::string& filePath,
        const std::string& outputPath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
    static std::string AnalyzePowerPointToLegacyJson(
        const std::string& filePath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
    static bool AnalyzePowerPointToLegacyJsonFile(
        const std::string& filePath,
        const std::string& outputPath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
    static std::string CompareWithLegacyJson(
        const std::string& generatedJson,
        const std::string& baselineJson,
        const CompareOptions& options = CompareOptions()
    );
    static std::string CompareWithLegacyJsonFiles(
        const std::string& generatedJsonPath,
        const std::string& baselineJsonPath,
        const CompareOptions& options = CompareOptions()
    );

    /**
     * 从 JSON 数据创建 PowerPoint 文件
     * @param templatePath 模板 PowerPoint 文件路径
     * @param jsonData JSON 数据字符串
     * @param outputPath 输出 PowerPoint 文件路径
     * @return 是否成功
     */
    static bool WritePowerPointFromJson(
        const std::string& templatePath,
        const std::string& jsonData,
        const std::string& outputPath
    );

    /**
     * 分析 Excel 文件，返回 JSON 字符串
     * @param filePath Excel 文件路径（UTF-8）
     * @return JSON 字符串，失败时返回包含 error 字段的 JSON
     */
    static std::string AnalyzeExcelToCanonicalJson(const std::string& filePath);
    static std::string AnalyzeExcelToCanonicalJson(
        const std::string& filePath,
        const ExcelReadOptions& options
    );

    /**
     * 分析 Excel 文件并保存到 JSON 文件
     * @param filePath Excel 文件路径
     * @param outputPath 输出 JSON 文件路径
     * @return 是否成功
     */
    static bool AnalyzeExcelToFile(
        const std::string& filePath,
        const std::string& outputPath
    );
    static bool AnalyzeExcelToFile(
        const std::string& filePath,
        const std::string& outputPath,
        const ExcelReadOptions& options
    );

    /**
     * 从 Excel JSON 数据创建 Excel 文件
     * @param jsonData JSON 数据字符串
     * @param outputPath 输出 Excel 文件路径
     * @return 是否成功
     */
    static bool WriteExcelFromJson(
        const std::string& jsonData,
        const std::string& outputPath
    );
    static bool WriteExcelFromJsonFile(
        const std::string& jsonPath,
        const std::string& outputPath
    );

    /**
     * 导出 Excel JSON v0（对应 docs/excel-db/schema/excel-json.schema.json）
     * - 包含 package.parts（inlineBase64）以支持不依赖 source_file 的 round-trip
     * - sheets 结构按 schema 组织（rows/cells），并尽量从现有 semantic 输出映射
     */
    static std::string AnalyzeExcelToExcelJsonV0(
        const std::string& filePath,
        const ExcelReadOptions& options = ExcelReadOptions()
    );
    static bool AnalyzeExcelToExcelJsonV0ToFile(
        const std::string& filePath,
        const std::string& outputJsonPath,
        const ExcelReadOptions& options = ExcelReadOptions(),
        const std::string& storageMode = "inline",
        const std::string& sidecarDir = ""
    );

    /**
     * L1（part-level）校验：解包后逐 part 计算 sha256，对比两份 Excel 的差异。
     * 返回 JSON 报告：passed、missing_parts、extra_parts、mismatched_parts 等。
     */
    static std::string VerifyExcelRoundtripL1(
        const std::string& originalFilePath,
        const std::string& roundtripFilePath
    );
    static std::string VerifyExcelRoundtripL1WithAllowlist(
        const std::string& originalFilePath,
        const std::string& roundtripFilePath,
        const std::string& rulesJson
    );

    /**
     * 分析 Word 文件，返回 JSON 字符串
     * @param filePath Word 文件路径（UTF-8）
     * @return JSON 字符串，失败时返回包含 error 字段的 JSON
     */
    static std::string AnalyzeWordToCanonicalJson(const std::string& filePath);

    /**
     * 分析 Word 文件并保存到 JSON 文件
     * @param filePath Word 文件路径
     * @param outputPath 输出 JSON 文件路径
     * @return 是否成功
     */
    static bool AnalyzeWordToFile(
        const std::string& filePath,
        const std::string& outputPath
    );

    /**
     * 从 Word JSON 数据创建 Word 文件
     * @param jsonData JSON 数据字符串
     * @param outputPath 输出 Word 文件路径
     * @return 是否成功
     */
    static bool WriteWordFromJson(
        const std::string& jsonData,
        const std::string& outputPath
    );

    /**
     * Fill a DOCX template with configurable replacements/images/bookmarks.
     * @param inputDocx source DOCX template path
     * @param outputDocx output DOCX path
     * @param requestJson JSON request payload
     * @param outReportJson optional JSON report text
     */
    static bool FillWordTemplate(
        const std::string& inputDocx,
        const std::string& outputDocx,
        const std::string& requestJson,
        std::string* outReportJson = nullptr
    );

    /**
     * Render PPTX slides to images (no Office/COM). Writes outputs to a directory.
     * - <outputDir>/render_report.json
     * - <outputDir>/rendered/slide-001.png ...
     * - <outputDir>/engine_name_version.txt
     * - <outputDir>/stdout.txt, <outputDir>/stderr.txt
     *
     * @param filePath PPTX file path
     * @param outputDir output directory
     * @param options render options (engine/path/timeout)
     * @param outReportJson optional JSON report text
     */
    static bool RenderPowerPointToImages(
        const std::string& filePath,
        const std::string& outputDir,
        const PptxRenderOptions& options = PptxRenderOptions(),
        std::string* outReportJson = nullptr
    );

    /**
     * 检查文件是否存在
     * @param filePath 文件路径
     * @return 是否存在
     */
    static bool FileExists(const std::string& filePath);

    /**
     * 获取版本信息
     * @return 版本字符串
     */
    static std::string GetVersion();

    /**
     * 获取库信息（JSON 格式）
     * @return 库信息 JSON 字符串
     */
    static std::string GetLibraryInfo();
};

} // namespace OfficeHelper
