#pragma once

#include "interfaces/i_element_component.hpp"
#include <string>
#include <vector>
#include <unordered_map>

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
    class TextComponent;
}

namespace OfficeHelper {

/**
 * 表格组件
 * 处理表格相关的所有属性
 */
class TableComponent : public IElementComponent {
public:
    struct TextRunData {
        std::string content;
        std::string font;
        float fontSize = 0.0f;
        std::string fontColor = "RGB(0, 0, 0)";
        int fontBold = 0;
        int fontItalic = 0;
        int fontUnderline = 0;
        int fontStrikethrough = 0;
    };

    struct CellFillData {
        int hasFill = 0;
        std::string color;
        float opacity = 0.0f;
        std::string schemeColor;
        std::string fillType;
        std::string originalHex;
        std::string gradientType;
        float angle = 0.0f;
        std::string pathType;
    };

    struct CellBorderData {
        std::string color;
        float width = 0.0f;
    };

    struct CellData {
        int row = 0;
        int col = 0;
        std::vector<TextRunData> text;
        int hasText = 0;
        CellFillData fill;
        CellBorderData border;
        std::string box;
        int merged = 0;
        int rowSpan = 1;
        int colSpan = 1;
        std::string textAlignHorizontal = "left";
        std::string textAlignVertical = "middle";
        std::string textOrientation = "horizontal";
        float textRotation = 0.0f;
        float paddingTop = 0.0f;
        float paddingRight = 0.0f;
        float paddingBottom = 0.0f;
        float paddingLeft = 0.0f;
        int isHeader = 0;
        int isFirstColumn = 0;
    };

    TableComponent();
    ~TableComponent() override = default;
    
    std::string GetComponentType() const override { return "Table"; }
    
    /**
     * 从 GraphicFrame 节点提取表格信息
     */
    void ExtractFromGraphicFrame(
        pugi::xml_node graphicFrameNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        const std::string& tableName = "",
        int slideIndex = -1,
        TextComponent* sharedTextComponent = nullptr
    );
    
    /**
     * 从 Shape 节点提取（占位符，表格不使用此方法）
     */
    void ExtractFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip
    ) override;
    
    /**
     * 转换为JSON字符串
     */
    std::string ToJson() const override;

    bool HasAnyCellText() const;
    
    // 属性
    int rows = 0;
    int columns = 0;
    bool hasTable = false;
    std::vector<std::vector<CellData>> cells;
    std::string style;
    int level = 0;
    int hasHeaderRow = 0;
    int headerRowIndex = -1;
    int firstColumnHighlighted = 0;
    int lastColumnHighlighted = 0;
    int headerRowHighlighted = 0;
    int lastRowHighlighted = 0;
    int hasHorizontalBanding = 0;
    int hasVerticalBanding = 0;

private:
    std::string minorEastAsiaFont_ = "等线";
    std::string majorEastAsiaFont_ = "等线 Light";
    std::unordered_map<std::string, std::string> themeColorHexByName_;

    void Reset();
    static std::string EscapeJson(const std::string& value);
    static std::string ToLowerAscii(std::string value);
    static bool IsTrueAttr(const char* raw);
    static std::string RgbString(int r, int g, int b);
    static std::string ConvertAnchorToVertical(const std::string& value);
    static std::string ConvertVertToOrientation(const std::string& value);
    static std::string ConvertParagraphAlign(const std::string& value);
    static float ParseRotationDegrees(const char* rawRot);
    static float FormatOneDecimal(float value);
    static float ParseCellMarginCm(const pugi::xml_node& tcPr, const char* attrName);
    static long long GetPrefixValue(const std::vector<long long>& prefix, int index);
    static long long GetSpanLength(const std::vector<long long>& prefix, int startIndex, int span);
    static std::vector<long long> BuildPrefixSums(const std::vector<long long>& values);
    static std::vector<long long> ParseColumnWidthsEmu(
        pugi::xml_node tableNode,
        int expectedCols,
        long long fallbackTableWidthEmu
    );
    static std::vector<long long> ParseRowHeightsEmu(
        const std::vector<pugi::xml_node>& rowNodes,
        int expectedRows,
        long long fallbackTableHeightEmu
    );
    static void NormalizeAndFillLengths(
        std::vector<long long>& values,
        int expectedCount,
        long long fallbackTotalEmu
    );

    void EnsureThemeInfoLoaded(ZipArchive& zip);
    void ParseThemeColors(pugi::xml_node colorSchemeNode);
    void ParseThemeFonts(pugi::xml_node fontSchemeNode);
    std::string ResolveThemeColorHex(const std::string& schemeColorName) const;
    std::string ResolveTypefaceAlias(const std::string& rawTypeface) const;
    std::string ResolveRunFontColor(pugi::xml_node rPrNode) const;
    std::string ResolveCellFillColorHex(pugi::xml_node tcPrNode) const;
};

} // namespace OfficeHelper

