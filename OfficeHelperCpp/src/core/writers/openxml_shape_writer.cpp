#include "core/writers/openxml_shape_writer.hpp"
#include "utils/openxml_helper.hpp"
#include "utils/logger.hpp"
#include "utils/color_helper.hpp"
#include <sstream>
#include <cmath>
#include <algorithm>
#include <cctype>
#include <iomanip>

namespace OfficeHelper {

OpenXmlShapeWriter::OpenXmlShapeWriter() {
    // 鏋勯€犲嚱鏁帮紝鐩墠鏃犻渶鍒濆鍖?
}

// ========== 杈呭姪鏂规硶锛氭灇涓惧€艰浆鎹?==========

std::string OpenXmlShapeWriter::GetPresetGeometryType(const std::string& specialType) {
    // 灏嗙壒娈婄被鍨嬪悕绉版槧灏勫埌 OpenXML 棰勮鍑犱綍绫诲瀷
    // 杩欓噷闇€瑕佹牴鎹疄闄呴渶姹傝繘琛屾槧灏?
    if (specialType == "Rectangle" || specialType == "rect") return "rect";
    if (specialType == "Rounded Rectangle" || specialType == "roundRect") return "roundRect";
    if (specialType == "Ellipse" || specialType == "ellipse") return "ellipse";
    if (specialType == "Triangle" || specialType == "triangle") return "triangle";
    if (specialType == "Right Triangle" || specialType == "rtTriangle") return "rtTriangle";
    if (specialType == "Parallelogram" || specialType == "parallelogram") return "parallelogram";
    if (specialType == "Trapezoid" || specialType == "trapezoid") return "trapezoid";
    if (specialType == "Diamond" || specialType == "diamond") return "diamond";
    if (specialType == "Pentagon" || specialType == "pentagon") return "pentagon";
    if (specialType == "Hexagon" || specialType == "hexagon") return "hexagon";
    if (specialType == "Line" || specialType == "line") return "line";
    if (specialType == "Right Arrow" || specialType == "rightArrow") return "rightArrow";
    if (specialType == "Left Arrow" || specialType == "leftArrow") return "leftArrow";
    if (specialType == "Heart" || specialType == "heart") return "heart";
    if (specialType == "Cloud" || specialType == "cloud") return "cloud";
    
    // 榛樿杩斿洖鐭╁舰
    return "rect";
}

std::string OpenXmlShapeWriter::GetTextOrientation(const std::string& orientation) {
    if (orientation == "horizontal") return "horz";
    if (orientation == "vertical") return "vert";
    if (orientation == "vertical270") return "vert270";
    if (orientation == "mongolian") return "mongolian";
    if (orientation == "wordArtVertical") return "wordArtVert";
    if (orientation == "wordArtVerticalRTL") return "wordArtVertRtl";
    
    // 榛樿杩斿洖姘村钩
    return "horz";
}

std::string OpenXmlShapeWriter::GetAutoFitType(const std::string& autoFit) {
    if (autoFit == "none") return "none";
    if (autoFit == "shrink") return "shrink";
    if (autoFit == "resize") return "spAutoFit";
    
    // 榛樿杩斿洖 none
    return "none";
}

std::string OpenXmlShapeWriter::GetVerticalAnchor(const std::string& verticalAlign) {
    if (verticalAlign == "top") return "t";
    if (verticalAlign == "center") return "ctr";
    if (verticalAlign == "bottom") return "b";
    
    // 榛樿杩斿洖 top
    return "t";
}

std::string OpenXmlShapeWriter::GetConnectorType(const std::string& specialType) {
    if (specialType == "straight" || specialType == "line") return "straightConnector1";
    if (specialType == "elbow") return "bentConnector2";
    if (specialType == "curved") return "curvedConnector2";
    
    // 榛樿杩斿洖鐩寸嚎杩炴帴鍣?
    return "straightConnector1";
}

std::string OpenXmlShapeWriter::ParseColor(const std::string& color, const std::string& schemeColor) {
    // 濡傛灉鎻愪緵浜?schemeColor锛屼紭鍏堜娇鐢?
    if (!schemeColor.empty()) {
        return schemeColor;
    }
    
    // 鍚﹀垯瑙ｆ瀽 RGB 棰滆壊
    if (color.empty()) {
        return "";
    }
    
    // 濡傛灉宸茬粡鏄崄鍏繘鍒舵牸寮忥紙濡?#FF0000锛夛紝鐩存帴杩斿洖
    if (color[0] == '#') {
        return color.substr(1); // 绉婚櫎 # 绗﹀彿
    }
    
    // 濡傛灉鏄?RGB(r,g,b) 鏍煎紡锛岃浆鎹负鍗佸叚杩涘埗
    if (color.find("RGB(") == 0) {
        // 鎻愬彇 RGB 鍊?
        std::string rgbStr = color.substr(4); // 绉婚櫎 "RGB("
        if (rgbStr.back() == ')') {
            rgbStr.pop_back(); // 绉婚櫎 ")"
        }
        
        std::istringstream iss(rgbStr);
        std::string token;
        int r = 0, g = 0, b = 0;
        
        if (std::getline(iss, token, ',')) r = std::stoi(token);
        if (std::getline(iss, token, ',')) g = std::stoi(token);
        if (std::getline(iss, token, ',')) b = std::stoi(token);
        
        // 杞崲涓哄崄鍏繘鍒?
        char hexStr[7];
        snprintf(hexStr, sizeof(hexStr), "%02X%02X%02X", r, g, b);
        return std::string(hexStr);
    }
    
    // 鍏朵粬鎯呭喌锛岀洿鎺ヨ繑鍥?
    return color;
}

bool OpenXmlShapeWriter::IsConnectorLine(const ShapeJsonData& shapeData) const {
    if (!shapeData.startShapeId.empty() || !shapeData.endShapeId.empty()) {
        return true;
    }

    std::string specialType = shapeData.specialType;
    std::transform(
        specialType.begin(),
        specialType.end(),
        specialType.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );

    return specialType.find("connector") != std::string::npos ||
           specialType == "straight" ||
           specialType == "elbow" ||
           specialType == "curved";
}

bool OpenXmlShapeWriter::TryResolveLineEndpoints(
    const ShapeJsonData& shapeData,
    double& startX,
    double& startY,
    double& endX,
    double& endY
) const {
    if (shapeData.TryGetLineCoordinates(startX, startY, endX, endY)) {
        return true;
    }

    double left = 0.0;
    double top = 0.0;
    double width = 0.0;
    double height = 0.0;
    if (!shapeData.TryParseBox(left, top, width, height)) {
        return false;
    }

    startX = left;
    startY = top;
    endX = left + width;
    endY = top + height;
    return true;
}

void OpenXmlShapeWriter::BuildBoundsFromLineEndpoints(
    double startX,
    double startY,
    double endX,
    double endY,
    double& left,
    double& top,
    double& width,
    double& height,
    bool& flipHorizontal,
    bool& flipVertical
) const {
    constexpr double kMinLineThicknessCm = 0.01;

    const double rawWidth = std::abs(endX - startX);
    const double rawHeight = std::abs(endY - startY);

    left = std::min(startX, endX);
    top = std::min(startY, endY);
    width = rawWidth;
    height = rawHeight;

    flipHorizontal = startX > endX;
    flipVertical = startY > endY;

    if (width < kMinLineThicknessCm) {
        const double diff = kMinLineThicknessCm - width;
        left -= diff / 2.0;
        width = kMinLineThicknessCm;
    }

    if (height < kMinLineThicknessCm) {
        const double diff = kMinLineThicknessCm - height;
        top -= diff / 2.0;
        height = kMinLineThicknessCm;
    }
}

// ========== 涓昏鏂规硶瀹炵幇 ==========

pugi::xml_node OpenXmlShapeWriter::CreateShape(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId,
    std::unordered_map<std::string, pugi::xml_node>* shapeMapById) {
    
    if (!parentNode) {
        Logger::Error("鐖惰妭鐐逛负绌猴紝鏃犳硶鍒涘缓褰㈢姸");
        return pugi::xml_node();
    }
    
    try {
        std::string type = shapeData.type;
        std::transform(
            type.begin(),
            type.end(),
            type.begin(),
            [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
        );
        
        pugi::xml_node shapeNode;
        
        if (type == "textbox") {
            shapeNode = CreateTextBox(parentNode, shapeData, shapeId);
        } else if (type == "line") {
            if (IsConnectorLine(shapeData)) {
                const std::unordered_map<std::string, pugi::xml_node>* constShapeMap = shapeMapById;
                shapeNode = CreateConnection(parentNode, shapeData, shapeId, constShapeMap);
            } else {
                shapeNode = CreateLineShape(parentNode, shapeData, shapeId);
            }
        } else if (type == "autoshape") {
            shapeNode = CreateAutoShape(parentNode, shapeData, shapeId);
        } else if (type == "picture") {
            // 娉ㄦ剰锛欳reatePicture 闇€瑕?relationshipId锛岃繖閲屽厛浣跨敤绌哄瓧绗︿覆
            // 瀹為檯浣跨敤鏃跺簲璇ョ敱璋冪敤鑰呮彁渚涙纭殑鍏崇郴ID
            shapeNode = CreatePicture(parentNode, shapeData, shapeId, "");
        } else if (type == "table") {
            shapeNode = CreateTable(parentNode, shapeData, shapeId);
        } else if (type == "group") {
            int32_t nextShapeId = shapeId;
            shapeNode = CreateGroup(parentNode, shapeData, shapeId, nextShapeId, shapeMapById);
        } else if (type == "connection") {
            const std::unordered_map<std::string, pugi::xml_node>* constShapeMap = shapeMapById;
            shapeNode = CreateConnection(parentNode, shapeData, shapeId, constShapeMap);
        } else {
            // 榛樿鍒涘缓鏂囨湰妗?
            Logger::Warning("鏈煡褰㈢姸绫诲瀷: " + type + "锛岄粯璁ゅ垱寤烘枃鏈");
            shapeNode = CreateTextBox(parentNode, shapeData, shapeId);
        }
        
        // 璁板綍鏄犲皠
        if (shapeNode && shapeMapById != nullptr && !shapeData.id.empty()) {
            (*shapeMapById)[shapeData.id] = shapeNode;
        }
        
        return shapeNode;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓褰㈢姸澶辫触: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

// ========== 绉佹湁杈呭姪鏂规硶瀹炵幇 ==========

pugi::xml_node OpenXmlShapeWriter::CreateNonVisualShapeProperties(
    pugi::xml_node parentNode,
    const std::string& shapeName,
    int32_t shapeId) {
    
    pugi::xml_node nvSpPr = OpenXmlHelper::CreateElement(
        parentNode, "nvSpPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // cNvPr (common non-visual properties)
    pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
        nvSpPr, "cNvPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    cNvPr.append_attribute("id").set_value(shapeId);
    cNvPr.append_attribute("name").set_value(shapeName.c_str());
    
    // cNvSpPr (common non-visual shape properties)
    OpenXmlHelper::CreateElement(
        nvSpPr, "cNvSpPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // nvPr (non-visual properties)
    OpenXmlHelper::CreateElement(
        nvSpPr, "nvPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    return nvSpPr;
}

pugi::xml_node OpenXmlShapeWriter::CreateShapeProperties(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData) {
    
    pugi::xml_node spPr = OpenXmlHelper::CreateElement(
        parentNode, "spPr",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // 瑙ｆ瀽浣嶇疆鍜屽ぇ灏?
    double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
    if (!shapeData.TryParseBox(left, top, width, height)) {
        double startX = 0.0;
        double startY = 0.0;
        double endX = 0.0;
        double endY = 0.0;
        if (TryResolveLineEndpoints(shapeData, startX, startY, endX, endY)) {
            bool flipHorizontal = false;
            bool flipVertical = false;
            BuildBoundsFromLineEndpoints(
                startX,
                startY,
                endX,
                endY,
                left,
                top,
                width,
                height,
                flipHorizontal,
                flipVertical
            );
        } else {
            Logger::Warning("Failed to parse shape bounds; using defaults");
            return spPr;
        }
    }
    
    // 杞崲涓?EMU
    int64_t xEmu = OpenXmlHelper::CmToEmu(left);
    int64_t yEmu = OpenXmlHelper::CmToEmu(top);
    int64_t cxEmu = OpenXmlHelper::CmToEmu(width);
    int64_t cyEmu = OpenXmlHelper::CmToEmu(height);
    
    // xfrm (transform)
    pugi::xml_node xfrm = OpenXmlHelper::CreateElement(
        spPr, "xfrm",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // off (offset)
    pugi::xml_node off = OpenXmlHelper::CreateElement(
        xfrm, "off",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    off.append_attribute("x").set_value(xEmu);
    off.append_attribute("y").set_value(yEmu);
    
    // ext (extent)
    pugi::xml_node ext = OpenXmlHelper::CreateElement(
        xfrm, "ext",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    ext.append_attribute("cx").set_value(cxEmu);
    ext.append_attribute("cy").set_value(cyEmu);
    
    // 濡傛灉鏈夋棆杞?
    if (std::abs(shapeData.rotation) > 0.001) {
        // 鏃嬭浆瑙掑害锛堝崟浣嶏細60000鍒嗕箣涓€搴︼級
        int64_t rot = static_cast<int64_t>(shapeData.rotation * 60000);
        xfrm.append_attribute("rot").set_value(rot);
    }
    
    // prstGeom (preset geometry) - 榛樿鐭╁舰
    pugi::xml_node prstGeom = OpenXmlHelper::CreateElement(
        spPr, "prstGeom",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    prstGeom.append_attribute("prst").set_value("rect");
    
    // avLst (adjustment value list)
    OpenXmlHelper::CreateElement(
        prstGeom, "avLst",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 濉厖
    if (shapeData.fill && shapeData.fill->hasFill) {
        CreateFill(spPr, shapeData.fill.get());
    }
    
    // 绾挎潯
    if (shapeData.line && shapeData.line->hasOutline) {
        CreateLine(spPr, shapeData.line.get());
    }
    
    return spPr;
}

pugi::xml_node OpenXmlShapeWriter::CreateTextBoxBody(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData) {
    
    pugi::xml_node txBody = OpenXmlHelper::CreateElement(
        parentNode, "txBody",
        OpenXmlHelper::NS_PRESENTATION,
        OpenXmlHelper::NS_PRESENTATION_PREFIX
    );
    
    // bodyPr (body properties)
    pugi::xml_node bodyPr = OpenXmlHelper::CreateElement(
        txBody, "bodyPr",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 榛樿灞炴€?
    bodyPr.append_attribute("wrap").set_value("square");
    bodyPr.append_attribute("rtlCol").set_value("0");
    
    // 濡傛灉鏈夋枃鏈灞炴€э紝搴旂敤瀹冧滑
    if (shapeData.textBoxProperties) {
        const TextBoxPropertiesJsonData& props = *shapeData.textBoxProperties;
        
        // wrap
        if (!props.wrap.empty() && props.wrap != "none") {
            bodyPr.append_attribute("wrap").set_value(props.wrap.c_str());
        }
        
        // 鑷姩閫傚簲
        std::string autoFitType = GetAutoFitType(props.autoFit);
        if (autoFitType == "spAutoFit") {
            OpenXmlHelper::CreateElement(
                bodyPr, "spAutoFit",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
        } else if (autoFitType == "shrink") {
            OpenXmlHelper::CreateElement(
                bodyPr, "noAutofit",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            // 娉ㄦ剰锛歴hrink 瀹為檯涓婂簲璇ヤ娇鐢?fitAutofit锛屼絾杩欓噷绠€鍖栧鐞?
        }
        
        // 杈硅窛锛堣浆鎹负 EMU锛?
        if (!props.IsMarginLeftDefault()) {
            int64_t marginLeftEmu = OpenXmlHelper::CmToEmu(props.marginLeft);
            bodyPr.append_attribute("lIns").set_value(marginLeftEmu);
        }
        if (!props.IsMarginRightDefault()) {
            int64_t marginRightEmu = OpenXmlHelper::CmToEmu(props.marginRight);
            bodyPr.append_attribute("rIns").set_value(marginRightEmu);
        }
        if (!props.IsMarginTopDefault()) {
            int64_t marginTopEmu = OpenXmlHelper::CmToEmu(props.marginTop);
            bodyPr.append_attribute("tIns").set_value(marginTopEmu);
        }
        if (!props.IsMarginBottomDefault()) {
            int64_t marginBottomEmu = OpenXmlHelper::CmToEmu(props.marginBottom);
            bodyPr.append_attribute("bIns").set_value(marginBottomEmu);
        }
        
        // 鍨傜洿瀵归綈
        std::string anchor = GetVerticalAnchor(props.verticalAlign);
        bodyPr.append_attribute("anchor").set_value(anchor.c_str());
    }
    
    // 鏂囨湰娈佃惤
    if (shapeData.hasText && !shapeData.text.empty()) {
        pugi::xml_node p = OpenXmlHelper::CreateElement(
            txBody, "p",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        // 涓烘瘡涓枃鏈繍琛屽垱寤鸿妭鐐?
        for (const auto& textRun : shapeData.text) {
            CreateTextRun(p, textRun);
        }
    } else {
        // 鍗充娇娌℃湁鏂囨湰锛屼篃瑕佸垱寤轰竴涓┖娈佃惤
        OpenXmlHelper::CreateElement(
            txBody, "p",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    
    return txBody;
}

pugi::xml_node OpenXmlShapeWriter::CreateTextRun(
    pugi::xml_node parentNode,
    const TextRunJsonData& textRun) {
    
    pugi::xml_node r = OpenXmlHelper::CreateElement(
        parentNode, "r",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 鏂囨湰杩愯灞炴€?
    CreateTextRunProperties(r, textRun);
    
    // 鏂囨湰鍐呭
    pugi::xml_node t = OpenXmlHelper::CreateElement(
        r, "t",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    t.text().set(textRun.content.c_str());
    
    return r;
}

pugi::xml_node OpenXmlShapeWriter::CreateTextRunProperties(
    pugi::xml_node parentNode,
    const TextRunJsonData& textRun) {
    
    pugi::xml_node rPr = OpenXmlHelper::CreateElement(
        parentNode, "rPr",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 瀛椾綋鍚嶇О
    if (!textRun.font.empty()) {
        pugi::xml_node latin = OpenXmlHelper::CreateElement(
            rPr, "latin",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        latin.append_attribute("typeface").set_value(textRun.font.c_str());
    }
    
    // 瀛椾綋澶у皬
    if (textRun.fontSize > 0.0f) {
        int32_t fontSize = OpenXmlHelper::PointsToFontSize(textRun.fontSize);
        rPr.append_attribute("sz").set_value(fontSize);
    }
    
    // 绮椾綋
    if (textRun.fontBold) {
        OpenXmlHelper::CreateElement(
            rPr, "b",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    
    // 鏂滀綋
    if (textRun.fontItalic) {
        OpenXmlHelper::CreateElement(
            rPr, "i",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    
    // 涓嬪垝绾?
    if (textRun.fontUnderline) {
        OpenXmlHelper::CreateElement(
            rPr, "u",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    
    // 鍒犻櫎绾?
    if (textRun.fontStrikethrough) {
        OpenXmlHelper::CreateElement(
            rPr, "strike",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    
    // 瀛椾綋棰滆壊
    if (!textRun.fontColor.empty() || !textRun.schemeColor.empty()) {
        pugi::xml_node solidFill = OpenXmlHelper::CreateElement(
            rPr, "solidFill",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        std::string color = ParseColor(textRun.fontColor, textRun.schemeColor);
        if (!color.empty()) {
            // 濡傛灉鏄?schemeColor锛屼娇鐢?schemeClr
            if (!textRun.schemeColor.empty()) {
                pugi::xml_node schemeClr = OpenXmlHelper::CreateElement(
                    solidFill, "schemeClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                schemeClr.append_attribute("val").set_value(color.c_str());
            } else {
                // 鍚﹀垯浣跨敤 RGB 棰滆壊
                pugi::xml_node srgbClr = OpenXmlHelper::CreateElement(
                    solidFill, "srgbClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                srgbClr.append_attribute("val").set_value(color.c_str());
            }
        }
    }
    
    return rPr;
}

pugi::xml_node OpenXmlShapeWriter::CreateFill(
    pugi::xml_node parentNode,
    const FillJsonData* fillData) {
    
    if (!fillData || !fillData->hasFill) {
        return pugi::xml_node();
    }
    
    pugi::xml_node fill = OpenXmlHelper::CreateElement(
        parentNode, "fill",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 鏍规嵁濉厖绫诲瀷鍒涘缓涓嶅悓鐨勫～鍏呰妭鐐?
    if (fillData->fillType == "solid" || fillData->fillType.empty()) {
        pugi::xml_node solidFill = OpenXmlHelper::CreateElement(
            fill, "solidFill",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        std::string color = ParseColor(fillData->color, fillData->schemeColor);
        if (!color.empty()) {
            if (!fillData->schemeColor.empty()) {
                pugi::xml_node schemeClr = OpenXmlHelper::CreateElement(
                    solidFill, "schemeClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                schemeClr.append_attribute("val").set_value(color.c_str());
            } else {
                pugi::xml_node srgbClr = OpenXmlHelper::CreateElement(
                    solidFill, "srgbClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                srgbClr.append_attribute("val").set_value(color.c_str());
                
                // 閫忔槑搴?
                if (fillData->opacity < 1.0f) {
                    int32_t alpha = static_cast<int32_t>((1.0f - fillData->opacity) * 100000);
                    pugi::xml_node alphaNode = OpenXmlHelper::CreateElement(
                        srgbClr, "alpha",
                        OpenXmlHelper::NS_DRAWING,
                        OpenXmlHelper::NS_DRAWING_PREFIX
                    );
                    alphaNode.append_attribute("val").set_value(alpha);
                }
            }
        }
    } else if (fillData->fillType == "none") {
        OpenXmlHelper::CreateElement(
            fill, "noFill",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
    }
    // TODO: 瀹炵幇娓愬彉銆佸浘妗堛€佸浘鐗囧～鍏?
    
    return fill;
}

pugi::xml_node OpenXmlShapeWriter::CreateLine(
    pugi::xml_node parentNode,
    const LineJsonData* lineData) {
    
    if (!lineData || !lineData->hasOutline) {
        return pugi::xml_node();
    }
    
    pugi::xml_node ln = OpenXmlHelper::CreateElement(
        parentNode, "ln",
        OpenXmlHelper::NS_DRAWING,
        OpenXmlHelper::NS_DRAWING_PREFIX
    );
    
    // 绾挎潯瀹藉害锛堣浆鎹负 EMU锛?
    if (lineData->width > 0.0f) {
        int64_t widthEmu = OpenXmlHelper::CmToEmu(lineData->width);
        ln.append_attribute("w").set_value(widthEmu);
    }
    
    // 绾挎潯棰滆壊
    if (!lineData->color.empty() || !lineData->schemeColor.empty()) {
        pugi::xml_node solidFill = OpenXmlHelper::CreateElement(
            ln, "solidFill",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        std::string color = ParseColor(lineData->color, lineData->schemeColor);
        if (!color.empty()) {
            if (!lineData->schemeColor.empty()) {
                pugi::xml_node schemeClr = OpenXmlHelper::CreateElement(
                    solidFill, "schemeClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                schemeClr.append_attribute("val").set_value(color.c_str());
            } else {
                pugi::xml_node srgbClr = OpenXmlHelper::CreateElement(
                    solidFill, "srgbClr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                srgbClr.append_attribute("val").set_value(color.c_str());
            }
        }
    }
    
    return ln;
}

// ========== 褰㈢姸鍒涘缓鏂规硶瀹炵幇 ==========

pugi::xml_node OpenXmlShapeWriter::CreateTextBox(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId) {
    
    if (!parentNode) {
        Logger::Error("Parent node is null; cannot create text box");
        return pugi::xml_node();
    }
    
    try {
        // 鍒涘缓褰㈢姸鑺傜偣
        pugi::xml_node sp = OpenXmlHelper::CreateElement(
            parentNode, "sp",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 褰㈢姸鍚嶇О
        std::string shapeName = shapeData.name.empty() ? "TextBox" : shapeData.name;
        
        // 闈炲彲瑙嗗睘鎬?
        CreateNonVisualShapeProperties(sp, shapeName, shapeId);
        
        // 褰㈢姸灞炴€?
        CreateShapeProperties(sp, shapeData);
        
        // 鏂囨湰妗嗕綋
        CreateTextBoxBody(sp, shapeData);
        
        // 搴旂敤鏂囨湰妗嗘牸寮?
        if (shapeData.textBoxProperties) {
            ApplyTextBoxFormatting(sp, shapeData.textBoxProperties.get());
        }
        
        return sp;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓鏂囨湰妗嗗け璐? " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreateLineShape(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId
) {
    if (!parentNode) {
        Logger::Error("Parent node is null; cannot create line shape");
        return pugi::xml_node();
    }

    try {
        pugi::xml_node sp = OpenXmlHelper::CreateElement(
            parentNode, "sp",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );

        std::string shapeName = shapeData.name.empty() ? "Line" : shapeData.name;
        CreateNonVisualShapeProperties(sp, shapeName, shapeId);

        double startX = 0.0;
        double startY = 0.0;
        double endX = 0.0;
        double endY = 0.0;
        bool flipHorizontal = false;
        bool flipVertical = false;
        bool fromCoordinates = false;

        double left = 0.0;
        double top = 0.0;
        double width = 0.0;
        double height = 0.0;

        if (TryResolveLineEndpoints(shapeData, startX, startY, endX, endY)) {
            BuildBoundsFromLineEndpoints(
                startX,
                startY,
                endX,
                endY,
                left,
                top,
                width,
                height,
                flipHorizontal,
                flipVertical
            );
            fromCoordinates = true;
        } else if (!shapeData.TryParseBox(left, top, width, height)) {
            Logger::Warning("Failed to create line shape: missing both line coordinates and box");
        }

        pugi::xml_node spPr = OpenXmlHelper::CreateElement(
            sp, "spPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );

        pugi::xml_node xfrm = OpenXmlHelper::CreateElement(
            spPr, "xfrm",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );

        if (fromCoordinates || shapeData.TryParseBox(left, top, width, height)) {
            pugi::xml_node off = OpenXmlHelper::CreateElement(
                xfrm, "off",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            off.append_attribute("x").set_value(OpenXmlHelper::CmToEmu(left));
            off.append_attribute("y").set_value(OpenXmlHelper::CmToEmu(top));

            pugi::xml_node ext = OpenXmlHelper::CreateElement(
                xfrm, "ext",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            ext.append_attribute("cx").set_value(OpenXmlHelper::CmToEmu(width));
            ext.append_attribute("cy").set_value(OpenXmlHelper::CmToEmu(height));
        }

        if (fromCoordinates) {
            if (flipHorizontal) {
                xfrm.append_attribute("flipH").set_value("1");
            }
            if (flipVertical) {
                xfrm.append_attribute("flipV").set_value("1");
            }
        } else if (std::abs(shapeData.rotation) > 0.001f) {
            const int64_t rot = static_cast<int64_t>(shapeData.rotation * 60000.0f);
            xfrm.append_attribute("rot").set_value(rot);
        }

        pugi::xml_node prstGeom = spPr.child("a:prstGeom");
        if (!prstGeom) {
            prstGeom = OpenXmlHelper::CreateElement(
                spPr, "prstGeom",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
        }
        pugi::xml_attribute prstAttr = prstGeom.attribute("prst");
        if (!prstAttr) {
            prstAttr = prstGeom.append_attribute("prst");
        }
        prstAttr.set_value("line");

        if (!prstGeom.child("a:avLst")) {
            OpenXmlHelper::CreateElement(
                prstGeom, "avLst",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
        }

        if (shapeData.fill && shapeData.fill->hasFill) {
            CreateFill(spPr, shapeData.fill.get());
        }
        if (shapeData.line && shapeData.line->hasOutline) {
            CreateLine(spPr, shapeData.line.get());
        }

        return sp;
    } catch (const std::exception& ex) {
        Logger::Error("Failed to create line shape: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreateAutoShape(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId) {
    
    if (!parentNode) {
        Logger::Error("鐖惰妭鐐逛负绌猴紝鏃犳硶鍒涘缓鑷姩褰㈢姸");
        return pugi::xml_node();
    }
    
    try {
        // 鍒涘缓褰㈢姸鑺傜偣
        pugi::xml_node sp = OpenXmlHelper::CreateElement(
            parentNode, "sp",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 褰㈢姸鍚嶇О
        std::string shapeName = shapeData.name.empty() ? "AutoShape" : shapeData.name;
        
        // 闈炲彲瑙嗗睘鎬?
        CreateNonVisualShapeProperties(sp, shapeName, shapeId);
        
        // 褰㈢姸灞炴€э紙鍖呭惈鍑犱綍绫诲瀷锛?
        pugi::xml_node spPr = CreateShapeProperties(sp, shapeData);
        
        // 璁剧疆棰勮鍑犱綍绫诲瀷
        if (!shapeData.specialType.empty()) {
            pugi::xml_node prstGeom = spPr.child("a:prstGeom");
            if (prstGeom) {
                std::string presetType = GetPresetGeometryType(shapeData.specialType);
                prstGeom.attribute("prst").set_value(presetType.c_str());
            }
        }
        
        // 濡傛灉鏈夋枃鏈紝娣诲姞鏂囨湰妗嗕綋
        if (shapeData.hasText && !shapeData.text.empty()) {
            CreateTextBoxBody(sp, shapeData);
        }
        
        return sp;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓鑷姩褰㈢姸澶辫触: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreatePicture(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId,
    const std::string& relationshipId) {
    
    if (!parentNode) {
        Logger::Error("鐖惰妭鐐逛负绌猴紝鏃犳硶鍒涘缓鍥剧墖");
        return pugi::xml_node();
    }
    
    if (relationshipId.empty()) {
        Logger::Warning("Relationship ID is empty; image may not display correctly");
    }
    
    try {
        // 鍒涘缓鍥剧墖鑺傜偣
        pugi::xml_node pic = OpenXmlHelper::CreateElement(
            parentNode, "pic",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 闈炲彲瑙嗗浘鐗囧睘鎬?
        pugi::xml_node nvPicPr = OpenXmlHelper::CreateElement(
            pic, "nvPicPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
            nvPicPr, "cNvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        std::string shapeName = shapeData.name.empty() ? "Picture" : shapeData.name;
        cNvPr.append_attribute("id").set_value(shapeId);
        cNvPr.append_attribute("name").set_value(shapeName.c_str());
        
        OpenXmlHelper::CreateElement(
            nvPicPr, "cNvPicPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        OpenXmlHelper::CreateElement(
            nvPicPr, "nvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 鍥剧墖濉厖
        pugi::xml_node blipFill = OpenXmlHelper::CreateElement(
            pic, "blipFill",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        if (!relationshipId.empty()) {
            pugi::xml_node blip = OpenXmlHelper::CreateElement(
                blipFill, "blip",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            OpenXmlHelper::CreateAttribute(
                blip, "embed",
                relationshipId,
                OpenXmlHelper::NS_RELATIONSHIPS,
                OpenXmlHelper::NS_RELATIONSHIPS_PREFIX
            );
        }
        
        pugi::xml_node stretch = OpenXmlHelper::CreateElement(
            blipFill, "stretch",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        OpenXmlHelper::CreateElement(
            stretch, "fillRect",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        // 褰㈢姸灞炴€?
        CreateShapeProperties(pic, shapeData);
        
        return pic;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓鍥剧墖澶辫触: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreateTable(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId) {
    
    if (!parentNode) {
        Logger::Error("鐖惰妭鐐逛负绌猴紝鏃犳硶鍒涘缓琛ㄦ牸");
        return pugi::xml_node();
    }
    
    if (!shapeData.table) {
        Logger::Error("琛ㄦ牸鏁版嵁涓虹┖");
        return pugi::xml_node();
    }
    
    try {
        // 鍒涘缓鍥惧舰妗嗘灦鑺傜偣锛堣〃鏍间娇鐢?graphicFrame锛?
        pugi::xml_node graphicFrame = OpenXmlHelper::CreateElement(
            parentNode, "graphicFrame",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 闈炲彲瑙嗗浘褰㈡鏋跺睘鎬?
        pugi::xml_node nvGraphicFramePr = OpenXmlHelper::CreateElement(
            graphicFrame, "nvGraphicFramePr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
            nvGraphicFramePr, "cNvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        std::string shapeName = shapeData.name.empty() ? "Table" : shapeData.name;
        cNvPr.append_attribute("id").set_value(shapeId);
        cNvPr.append_attribute("name").set_value(shapeName.c_str());
        
        OpenXmlHelper::CreateElement(
            nvGraphicFramePr, "cNvGraphicFramePr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        OpenXmlHelper::CreateElement(
            nvGraphicFramePr, "nvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 鍙樻崲锛堜綅缃拰澶у皬锛?
        pugi::xml_node xfrm = OpenXmlHelper::CreateElement(
            graphicFrame, "xfrm",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (shapeData.TryParseBox(left, top, width, height)) {
            int64_t xEmu = OpenXmlHelper::CmToEmu(left);
            int64_t yEmu = OpenXmlHelper::CmToEmu(top);
            int64_t cxEmu = OpenXmlHelper::CmToEmu(width);
            int64_t cyEmu = OpenXmlHelper::CmToEmu(height);
            
            pugi::xml_node off = OpenXmlHelper::CreateElement(
                xfrm, "off",
                OpenXmlHelper::NS_PRESENTATION,
                OpenXmlHelper::NS_PRESENTATION_PREFIX
            );
            off.append_attribute("x").set_value(xEmu);
            off.append_attribute("y").set_value(yEmu);
            
            pugi::xml_node ext = OpenXmlHelper::CreateElement(
                xfrm, "ext",
                OpenXmlHelper::NS_PRESENTATION,
                OpenXmlHelper::NS_PRESENTATION_PREFIX
            );
            ext.append_attribute("cx").set_value(cxEmu);
            ext.append_attribute("cy").set_value(cyEmu);
        }
        
        // 鍥惧舰
        pugi::xml_node graphic = OpenXmlHelper::CreateElement(
            graphicFrame, "graphic",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        pugi::xml_node graphicData = OpenXmlHelper::CreateElement(
            graphic, "graphicData",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        graphicData.append_attribute("uri").set_value("http://schemas.openxmlformats.org/drawingml/2006/table");
        
        // 琛ㄦ牸
        pugi::xml_node tbl = OpenXmlHelper::CreateElement(
            graphicData, "tbl",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        // 琛ㄦ牸灞炴€?
        pugi::xml_node tblPr = OpenXmlHelper::CreateElement(
            tbl, "tblPr",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        tblPr.append_attribute("firstRow").set_value(shapeData.table->hasHeaderRow ? 1 : 0);
        tblPr.append_attribute("bandRow").set_value(shapeData.table->hasHorizontalBanding ? 1 : 0);
        tblPr.append_attribute("bandCol").set_value(shapeData.table->hasVerticalBanding ? 1 : 0);
        
        // 琛ㄦ牸缃戞牸
        pugi::xml_node tblGrid = OpenXmlHelper::CreateElement(
            tbl, "tblGrid",
            OpenXmlHelper::NS_DRAWING,
            OpenXmlHelper::NS_DRAWING_PREFIX
        );
        
        // 璁＄畻鍒楀锛堝钩鍧囧垎閰嶏級
        double colWidth = 0.0;
        if (shapeData.table->columns > 0) {
            double totalWidth = 0.0;
            shapeData.TryParseBox(left, top, totalWidth, height);
            colWidth = totalWidth / shapeData.table->columns;
        }
        int64_t colWidthEmu = OpenXmlHelper::CmToEmu(colWidth);
        
        for (int i = 0; i < shapeData.table->columns; ++i) {
            pugi::xml_node gridCol = OpenXmlHelper::CreateElement(
                tblGrid, "gridCol",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            gridCol.append_attribute("w").set_value(colWidthEmu);
        }
        
        // 琛ㄦ牸琛?
        const TableJsonData& tableData = *shapeData.table;
        for (int row = 0; row < tableData.rows && row < static_cast<int>(tableData.cells.size()); ++row) {
            pugi::xml_node tr = OpenXmlHelper::CreateElement(
                tbl, "tr",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            
            int64_t rowHeightEmu = OpenXmlHelper::CmToEmu(1.0); // 榛樿琛岄珮
            tr.append_attribute("h").set_value(rowHeightEmu);
            
            // 琛ㄦ牸鍗曞厓鏍?
            const auto& rowCells = tableData.cells[row];
            for (int col = 0; col < tableData.columns && col < static_cast<int>(rowCells.size()); ++col) {
                const TableCellJsonData& cellData = rowCells[col];
                
                pugi::xml_node tc = OpenXmlHelper::CreateElement(
                    tr, "tc",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                
                // 鍗曞厓鏍煎睘鎬?
                pugi::xml_node tcPr = OpenXmlHelper::CreateElement(
                    tc, "tcPr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                
                // 鍚堝苟淇℃伅
                if (cellData.rowSpan > 1) {
                    tcPr.append_attribute("rowSpan").set_value(cellData.rowSpan);
                }
                if (cellData.colSpan > 1) {
                    tcPr.append_attribute("gridSpan").set_value(cellData.colSpan);
                }
                
                // 鍗曞厓鏍兼枃鏈?
                pugi::xml_node txBody = OpenXmlHelper::CreateElement(
                    tc, "txBody",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                
                pugi::xml_node bodyPr = OpenXmlHelper::CreateElement(
                    txBody, "bodyPr",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                bodyPr.append_attribute("wrap").set_value("square");
                
                pugi::xml_node p = OpenXmlHelper::CreateElement(
                    txBody, "p",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
                
                // 鍒涘缓鏂囨湰杩愯
                TextRunJsonData textRun;
                textRun.content = cellData.text;
                textRun.font = cellData.font;
                textRun.fontSize = cellData.fontSize;
                textRun.fontColor = cellData.fontColor;
                textRun.fontBold = cellData.fontBold;
                textRun.fontItalic = cellData.fontItalic;
                textRun.fontUnderline = cellData.fontUnderline;
                textRun.fontStrikethrough = cellData.fontStrikethrough;
                
                CreateTextRun(p, textRun);
            }
        }
        
        return graphicFrame;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓琛ㄦ牸澶辫触: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreateGroup(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId,
    int32_t& nextShapeId,
    std::unordered_map<std::string, pugi::xml_node>* shapeMapById) {
    
    if (!parentNode) {
        Logger::Error("鐖惰妭鐐逛负绌猴紝鏃犳硶鍒涘缓缁勫悎");
        return pugi::xml_node();
    }
    
    try {
        // 鍒涘缓缁勫悎鑺傜偣
        pugi::xml_node grpSp = OpenXmlHelper::CreateElement(
            parentNode, "grpSp",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 闈炲彲瑙嗙粍鍚堝睘鎬?
        pugi::xml_node nvGrpSpPr = OpenXmlHelper::CreateElement(
            grpSp, "nvGrpSpPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
            nvGrpSpPr, "cNvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        std::string shapeName = shapeData.name.empty() ? "Group" : shapeData.name;
        cNvPr.append_attribute("id").set_value(shapeId);
        cNvPr.append_attribute("name").set_value(shapeName.c_str());
        
        OpenXmlHelper::CreateElement(
            nvGrpSpPr, "cNvGrpSpPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        OpenXmlHelper::CreateElement(
            nvGrpSpPr, "nvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 缁勫悎灞炴€э紙浣嶇疆鍜屽ぇ灏忥級
        pugi::xml_node grpSpPr = OpenXmlHelper::CreateElement(
            grpSp, "grpSpPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (shapeData.TryParseBox(left, top, width, height)) {
            pugi::xml_node xfrm = OpenXmlHelper::CreateElement(
                grpSpPr, "xfrm",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            
            int64_t xEmu = OpenXmlHelper::CmToEmu(left);
            int64_t yEmu = OpenXmlHelper::CmToEmu(top);
            int64_t cxEmu = OpenXmlHelper::CmToEmu(width);
            int64_t cyEmu = OpenXmlHelper::CmToEmu(height);
            
            pugi::xml_node off = OpenXmlHelper::CreateElement(
                xfrm, "off",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            off.append_attribute("x").set_value(xEmu);
            off.append_attribute("y").set_value(yEmu);
            
            pugi::xml_node ext = OpenXmlHelper::CreateElement(
                xfrm, "ext",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            ext.append_attribute("cx").set_value(cxEmu);
            ext.append_attribute("cy").set_value(cyEmu);
        }
        
        // 褰㈢姸鏍戯紙鍖呭惈瀛愬舰鐘讹級
        pugi::xml_node spTree = OpenXmlHelper::CreateElement(
            grpSp, "spTree",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 鍒涘缓瀛愬舰鐘?
        for (const auto& childShape : shapeData.children) {
            pugi::xml_node childNode = CreateShape(spTree, childShape, nextShapeId, shapeMapById);
            if (childNode) {
                nextShapeId = OpenXmlHelper::GetNextShapeId(nextShapeId);
            }
        }
        
        return grpSp;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓缁勫悎澶辫触: " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

pugi::xml_node OpenXmlShapeWriter::CreateConnection(
    pugi::xml_node parentNode,
    const ShapeJsonData& shapeData,
    int32_t shapeId,
    const std::unordered_map<std::string, pugi::xml_node>* shapeMapById) {
    
    if (!parentNode) {
        Logger::Error("Parent node is null; cannot create connector");
        return pugi::xml_node();
    }
    
    try {
        // 鍒涘缓杩炴帴褰㈢姸鑺傜偣
        pugi::xml_node cxnSp = OpenXmlHelper::CreateElement(
            parentNode, "cxnSp",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 闈炲彲瑙嗚繛鎺ュ睘鎬?
        pugi::xml_node nvCxnSpPr = OpenXmlHelper::CreateElement(
            cxnSp, "nvCxnSpPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        pugi::xml_node cNvPr = OpenXmlHelper::CreateElement(
            nvCxnSpPr, "cNvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        std::string shapeName = shapeData.name.empty() ? "Connector" : shapeData.name;
        cNvPr.append_attribute("id").set_value(shapeId);
        cNvPr.append_attribute("name").set_value(shapeName.c_str());
        
        pugi::xml_node cNvCxnSpPr = OpenXmlHelper::CreateElement(
            nvCxnSpPr, "cNvCxnSpPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        OpenXmlHelper::CreateElement(
            nvCxnSpPr, "nvPr",
            OpenXmlHelper::NS_PRESENTATION,
            OpenXmlHelper::NS_PRESENTATION_PREFIX
        );
        
        // 褰㈢姸灞炴€?
        pugi::xml_node spPr = CreateShapeProperties(cxnSp, shapeData);
        
        // 璁剧疆杩炴帴鍣ㄥ嚑浣曠被鍨?
        if (!shapeData.specialType.empty()) {
            pugi::xml_node prstGeom = spPr.child("a:prstGeom");
            if (prstGeom) {
                std::string connectorType = GetConnectorType(shapeData.specialType);
                prstGeom.attribute("prst").set_value(connectorType.c_str());
            }
        }
        
        auto resolveTargetShapeXmlId = [&](const std::string& targetShapeId, int32_t& xmlId) -> bool {
            if (targetShapeId.empty()) {
                return false;
            }

            try {
                xmlId = std::stoi(targetShapeId);
                if (xmlId > 0) {
                    return true;
                }
            } catch (...) {
                // Continue and resolve from map.
            }

            if (shapeMapById == nullptr) {
                return false;
            }

            auto it = shapeMapById->find(targetShapeId);
            if (it == shapeMapById->end()) {
                return false;
            }

            pugi::xml_node targetShapeNode = it->second;
            if (!targetShapeNode) {
                return false;
            }

            pugi::xml_node cNvPrNode;
            const std::string nodeName = targetShapeNode.name();
            if (nodeName == std::string("p:sp")) {
                cNvPrNode = targetShapeNode.child("p:nvSpPr").child("p:cNvPr");
            } else if (nodeName == std::string("p:pic")) {
                cNvPrNode = targetShapeNode.child("p:nvPicPr").child("p:cNvPr");
            } else if (nodeName == std::string("p:grpSp")) {
                cNvPrNode = targetShapeNode.child("p:nvGrpSpPr").child("p:cNvPr");
            } else if (nodeName == std::string("p:graphicFrame")) {
                cNvPrNode = targetShapeNode.child("p:nvGraphicFramePr").child("p:cNvPr");
            } else if (nodeName == std::string("p:cxnSp")) {
                cNvPrNode = targetShapeNode.child("p:nvCxnSpPr").child("p:cNvPr");
            }

            if (!cNvPrNode) {
                return false;
            }

            xmlId = cNvPrNode.attribute("id").as_int(0);
            return xmlId > 0;
        };

        int32_t startTargetXmlId = 0;
        if (resolveTargetShapeXmlId(shapeData.startShapeId, startTargetXmlId)) {
            pugi::xml_node stCxn = OpenXmlHelper::CreateElement(
                cNvCxnSpPr, "stCxn",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            stCxn.append_attribute("id").set_value(startTargetXmlId);
            stCxn.append_attribute("idx").set_value(std::max(0, shapeData.startIndex));
        }

        int32_t endTargetXmlId = 0;
        if (resolveTargetShapeXmlId(shapeData.endShapeId, endTargetXmlId)) {
            pugi::xml_node endCxn = OpenXmlHelper::CreateElement(
                cNvCxnSpPr, "endCxn",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            endCxn.append_attribute("id").set_value(endTargetXmlId);
            endCxn.append_attribute("idx").set_value(std::max(0, shapeData.endIndex));
        }
        
        return cxnSp;
    } catch (const std::exception& ex) {
        Logger::Error("鍒涘缓杩炴帴绾垮け璐? " + std::string(ex.what()));
        return pugi::xml_node();
    }
}

void OpenXmlShapeWriter::ApplyText(
    pugi::xml_node shapeNode,
    const std::vector<TextRunJsonData>& textRuns) {
    
    if (!shapeNode) {
        Logger::Error("Shape node is null; cannot apply text");
        return;
    }
    
    try {
        // 鏌ユ壘鎴栧垱寤?txBody
        pugi::xml_node txBody = shapeNode.child("p:txBody");
        if (!txBody) {
            txBody = OpenXmlHelper::CreateElement(
                shapeNode, "txBody",
                OpenXmlHelper::NS_PRESENTATION,
                OpenXmlHelper::NS_PRESENTATION_PREFIX
            );
            
            // 鍒涘缓榛樿 bodyPr
            pugi::xml_node bodyPr = OpenXmlHelper::CreateElement(
                txBody, "bodyPr",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
            bodyPr.append_attribute("wrap").set_value("square");
        }
        
        // 鏌ユ壘鎴栧垱寤烘钀?
        pugi::xml_node p = txBody.child("a:p");
        if (!p) {
            p = OpenXmlHelper::CreateElement(
                txBody, "p",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
        } else {
            // 娓呴櫎鐜版湁鍐呭
            p.remove_children();
        }
        
        // 鍒涘缓鏂囨湰杩愯
        for (const auto& textRun : textRuns) {
            CreateTextRun(p, textRun);
        }
    } catch (const std::exception& ex) {
        Logger::Error("搴旂敤鏂囨湰澶辫触: " + std::string(ex.what()));
    }
}

void OpenXmlShapeWriter::ApplyTextBoxFormatting(
    pugi::xml_node shapeNode,
    const TextBoxPropertiesJsonData* textBoxProperties) {
    
    if (!shapeNode || !textBoxProperties) {
        return;
    }
    
    try {
        // 鏌ユ壘 txBody
        pugi::xml_node txBody = shapeNode.child("p:txBody");
        if (!txBody) {
            return;
        }
        
        // 鏌ユ壘鎴栧垱寤?bodyPr
        pugi::xml_node bodyPr = txBody.child("a:bodyPr");
        if (!bodyPr) {
            bodyPr = OpenXmlHelper::CreateElement(
                txBody, "bodyPr",
                OpenXmlHelper::NS_DRAWING,
                OpenXmlHelper::NS_DRAWING_PREFIX
            );
        }
        
        // 搴旂敤鑷姩閫傚簲
        if (!textBoxProperties->IsAutoFitDefault()) {
            std::string autoFitType = GetAutoFitType(textBoxProperties->autoFit);
            // 娓呴櫎鐜版湁鐨勮嚜鍔ㄩ€傚簲鑺傜偣
            bodyPr.remove_child("a:spAutoFit");
            bodyPr.remove_child("a:noAutofit");
            bodyPr.remove_child("a:normAutofit");
            
            if (autoFitType == "spAutoFit") {
                OpenXmlHelper::CreateElement(
                    bodyPr, "spAutoFit",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
            } else if (autoFitType == "none") {
                OpenXmlHelper::CreateElement(
                    bodyPr, "noAutofit",
                    OpenXmlHelper::NS_DRAWING,
                    OpenXmlHelper::NS_DRAWING_PREFIX
                );
            }
        }
        
        // 搴旂敤鍨傜洿瀵归綈
        if (!textBoxProperties->IsVerticalAlignDefault()) {
            std::string anchor = GetVerticalAnchor(textBoxProperties->verticalAlign);
            bodyPr.append_attribute("anchor").set_value(anchor.c_str());
        }
        
        // 搴旂敤杈硅窛
        if (!textBoxProperties->IsMarginLeftDefault()) {
            int64_t marginLeftEmu = OpenXmlHelper::CmToEmu(textBoxProperties->marginLeft);
            bodyPr.append_attribute("lIns").set_value(marginLeftEmu);
        }
        if (!textBoxProperties->IsMarginRightDefault()) {
            int64_t marginRightEmu = OpenXmlHelper::CmToEmu(textBoxProperties->marginRight);
            bodyPr.append_attribute("rIns").set_value(marginRightEmu);
        }
        if (!textBoxProperties->IsMarginTopDefault()) {
            int64_t marginTopEmu = OpenXmlHelper::CmToEmu(textBoxProperties->marginTop);
            bodyPr.append_attribute("tIns").set_value(marginTopEmu);
        }
        if (!textBoxProperties->IsMarginBottomDefault()) {
            int64_t marginBottomEmu = OpenXmlHelper::CmToEmu(textBoxProperties->marginBottom);
            bodyPr.append_attribute("bIns").set_value(marginBottomEmu);
        }
        
        // 搴旂敤鏂囧瓧鎹㈣
        if (!textBoxProperties->IsWrapDefault()) {
            if (textBoxProperties->wrap == "none") {
                bodyPr.remove_attribute("wrap");
            } else {
                bodyPr.append_attribute("wrap").set_value(textBoxProperties->wrap.c_str());
            }
        }
    } catch (const std::exception& ex) {
        Logger::Warning("搴旂敤鏂囨湰妗嗘牸寮忓け璐? " + std::string(ex.what()));
    }
}

} // namespace OfficeHelper

