#include "core/converters/json_to_vsto_converter.hpp"
#include "models/json/presentation_json_data.hpp"
#include "models/json/slide_json_data.hpp"
#include "models/json/shape_json_data.hpp"
#include "models/json/text_run_json_data.hpp"
#include "models/json/fill_json_data.hpp"
#include "models/json/line_json_data.hpp"
#include "models/json/shadow_json_data.hpp"
#include "models/json/picture_json_data.hpp"
#include "models/json/table_json_data.hpp"
#include "utils/logger.hpp"
#include <stdexcept>
#include <utility>
#include <iomanip>
#include <sstream>

namespace OfficeHelper {
namespace {

uint64_t Fnv1a64(const std::string& text) {
    uint64_t hash = 14695981039346656037ULL;
    for (unsigned char c : text) {
        hash ^= static_cast<uint64_t>(c);
        hash *= 1099511628211ULL;
    }
    return hash;
}

std::string ToHex(uint64_t value) {
    std::ostringstream oss;
    oss << std::hex << std::nouppercase << std::setfill('0') << std::setw(16) << value;
    return oss.str();
}

std::string ComputeSlideSignature(const nlohmann::json& slideJsonWithoutSignature) {
    const std::string canonical = slideJsonWithoutSignature.dump();
    return ToHex(Fnv1a64(canonical));
}

} // namespace

std::unique_ptr<PresentationJsonData> JsonToVstoConverter::ParseJson(const std::string& json) {
    if (json.empty()) {
        throw std::invalid_argument("JSON string cannot be empty");
    }
    
    try {
        nlohmann::json j = nlohmann::json::parse(json);
        
        auto data = std::make_unique<PresentationJsonData>();
        
        // 解析内容幻灯片
        if (j.contains("content_slides") && j["content_slides"].is_array()) {
            for (const auto& slideJson : j["content_slides"]) {
                data->contentSlides.push_back(ParseSlide(slideJson));
            }
        }
        
        // 解析母版幻灯片
        if (j.contains("master_slides") && j["master_slides"].is_array()) {
            for (const auto& masterJson : j["master_slides"]) {
                MasterSlideJsonData master;
                if (masterJson.contains("master_id")) {
                    master.masterId = masterJson["master_id"].get<std::string>();
                }
                if (masterJson.contains("master_name")) {
                    master.masterName = masterJson["master_name"].get<std::string>();
                }
                if (masterJson.contains("shapes") && masterJson["shapes"].is_array()) {
                    for (const auto& shapeJson : masterJson["shapes"]) {
                        master.shapes.push_back(ParseShape(shapeJson));
                    }
                }
                // TODO: 解析layouts
                data->masterSlides.push_back(std::move(master));
            }
        }
        
        // 解析幻灯片尺寸
        if (j.contains("slide_width")) {
            data->slideWidth = j["slide_width"].get<float>();
        }
        if (j.contains("slide_height")) {
            data->slideHeight = j["slide_height"].get<float>();
        }
        
        // 验证数据
        if (!ValidateJsonData(*data)) {
            Logger::LogCore(
                LogLevel::Warning,
                ProcessNode::Step,
                "JsonToVstoConverter",
                "ParseJson",
                "JSON data validation failed, continue processing"
            );
        }
        
        return data;
        
    } catch (const nlohmann::json::exception& ex) {
        throw std::invalid_argument("JSON parse failed: " + std::string(ex.what()));
    }
}

bool JsonToVstoConverter::ValidateJsonData(const PresentationJsonData& data) {
    // 基本验证
    // 可以添加更多验证逻辑
    return true;
}

SlideJsonData JsonToVstoConverter::ParseSlide(const nlohmann::json& slideJson) {
    SlideJsonData slide;

    if (slideJson.contains("source_signature") && slideJson["source_signature"].is_string()) {
        slide.sourceSignature = slideJson["source_signature"].get<std::string>();
    }

    try {
        nlohmann::json signatureObj = slideJson;
        signatureObj.erase("source_signature");
        slide.currentSignature = ComputeSlideSignature(signatureObj);
    } catch (...) {
        slide.currentSignature.clear();
    }
    
    if (slideJson.contains("page_number")) {
        slide.pageNumber = slideJson["page_number"].get<int>();
    }
    if (slideJson.contains("title")) {
        slide.title = slideJson["title"].get<std::string>();
    }
    if (slideJson.contains("sub_title")) {
        slide.subTitle = slideJson["sub_title"].get<std::string>();
    }
    if (slideJson.contains("layout_name")) {
        slide.layoutName = slideJson["layout_name"].get<std::string>();
    }
    if (slideJson.contains("master_name")) {
        slide.masterName = slideJson["master_name"].get<std::string>();
    }
    if (slideJson.contains("master_id")) {
        slide.masterId = slideJson["master_id"].get<std::string>();
    }
    if (slideJson.contains("layout_index")) {
        slide.layoutIndex = slideJson["layout_index"].get<int>();
    }
    if (slideJson.contains("shapes") && slideJson["shapes"].is_array()) {
        for (const auto& shapeJson : slideJson["shapes"]) {
            slide.shapes.push_back(ParseShape(shapeJson));
        }
    }
    
    return slide;
}

ShapeJsonData JsonToVstoConverter::ParseShape(const nlohmann::json& shapeJson) {
    ShapeJsonData shape;
    
    if (shapeJson.contains("id")) {
        shape.id = shapeJson["id"].get<std::string>();
    }
    if (shapeJson.contains("type")) {
        shape.type = shapeJson["type"].get<std::string>();
    }
    if (shapeJson.contains("name")) {
        shape.name = shapeJson["name"].get<std::string>();
    }
    if (shapeJson.contains("special_type")) {
        shape.specialType = shapeJson["special_type"].get<std::string>();
    }
    if (shapeJson.contains("box")) {
        shape.box = shapeJson["box"].get<std::string>();
    }
    if (shapeJson.contains("rotation")) {
        shape.rotation = shapeJson["rotation"].get<float>();
    }
    if (shapeJson.contains("hastext")) {
        shape.hasText = shapeJson["hastext"].get<int>();
    }
    if (shapeJson.contains("text") && shapeJson["text"].is_array()) {
        for (const auto& textRunJson : shapeJson["text"]) {
            shape.text.push_back(ParseTextRun(textRunJson));
        }
    }
    if (shapeJson.contains("fill")) {
        shape.fill = ParseFill(shapeJson["fill"]);
    }
    if (shapeJson.contains("line")) {
        shape.line = ParseLine(shapeJson["line"]);
    }
    if (shapeJson.contains("shadow")) {
        shape.shadow = ParseShadow(shapeJson["shadow"]);
    }
    if (shapeJson.contains("picture")) {
        shape.picture = ParsePicture(shapeJson["picture"]);
    }
    if (shapeJson.contains("table")) {
        shape.table = ParseTable(shapeJson["table"]);
    }
    if (shapeJson.contains("children") && shapeJson["children"].is_array()) {
        for (const auto& childJson : shapeJson["children"]) {
            shape.children.push_back(ParseShape(childJson));
        }
    }
    if (shapeJson.contains("start_shape_id")) {
        shape.startShapeId = shapeJson["start_shape_id"].get<std::string>();
    }
    if (shapeJson.contains("start_index")) {
        shape.startIndex = shapeJson["start_index"].get<int>();
    }
    if (shapeJson.contains("end_shape_id")) {
        shape.endShapeId = shapeJson["end_shape_id"].get<std::string>();
    }
    if (shapeJson.contains("end_index")) {
        shape.endIndex = shapeJson["end_index"].get<int>();
    }
    if (shapeJson.contains("start_x") && shapeJson["start_x"].is_number()) {
        shape.startX = shapeJson["start_x"].get<double>();
    }
    if (shapeJson.contains("start_y") && shapeJson["start_y"].is_number()) {
        shape.startY = shapeJson["start_y"].get<double>();
    }
    if (shapeJson.contains("end_x") && shapeJson["end_x"].is_number()) {
        shape.endX = shapeJson["end_x"].get<double>();
    }
    if (shapeJson.contains("end_y") && shapeJson["end_y"].is_number()) {
        shape.endY = shapeJson["end_y"].get<double>();
    }
    
    return shape;
}

TextRunJsonData JsonToVstoConverter::ParseTextRun(const nlohmann::json& textRunJson) {
    TextRunJsonData textRun;
    
    if (textRunJson.contains("content")) {
        textRun.content = textRunJson["content"].get<std::string>();
    }
    if (textRunJson.contains("font")) {
        textRun.font = textRunJson["font"].get<std::string>();
    }
    if (textRunJson.contains("font_size")) {
        textRun.fontSize = textRunJson["font_size"].get<float>();
    }
    if (textRunJson.contains("font_color")) {
        textRun.fontColor = textRunJson["font_color"].get<std::string>();
    }
    if (textRunJson.contains("font_bold")) {
        textRun.fontBold = textRunJson["font_bold"].get<int>();
    }
    if (textRunJson.contains("font_italic")) {
        textRun.fontItalic = textRunJson["font_italic"].get<int>();
    }
    if (textRunJson.contains("font_underline")) {
        textRun.fontUnderline = textRunJson["font_underline"].get<int>();
    }
    if (textRunJson.contains("font_strikethrough")) {
        textRun.fontStrikethrough = textRunJson["font_strikethrough"].get<int>();
    }
    
    return textRun;
}

std::unique_ptr<FillJsonData> JsonToVstoConverter::ParseFill(const nlohmann::json& fillJson) {
    if (fillJson.is_null()) {
        return nullptr;
    }
    
    auto fill = std::make_unique<FillJsonData>();
    
    if (fillJson.contains("has_fill")) {
        fill->hasFill = fillJson["has_fill"].get<int>();
    }
    if (fillJson.contains("color")) {
        fill->color = fillJson["color"].get<std::string>();
    }
    if (fillJson.contains("opacity")) {
        fill->opacity = fillJson["opacity"].get<float>();
    }
    if (fillJson.contains("fill_type")) {
        fill->fillType = fillJson["fill_type"].get<std::string>();
    }
    // TODO: 解析渐变停止点等其他字段
    
    return fill;
}

std::unique_ptr<LineJsonData> JsonToVstoConverter::ParseLine(const nlohmann::json& lineJson) {
    if (lineJson.is_null()) {
        return nullptr;
    }
    
    auto line = std::make_unique<LineJsonData>();
    
    if (lineJson.contains("has_outline")) {
        line->hasOutline = lineJson["has_outline"].get<int>();
    }
    if (lineJson.contains("color")) {
        line->color = lineJson["color"].get<std::string>();
    }
    if (lineJson.contains("width")) {
        line->width = lineJson["width"].get<float>();
    }
    
    return line;
}

std::unique_ptr<ShadowJsonData> JsonToVstoConverter::ParseShadow(const nlohmann::json& shadowJson) {
    if (shadowJson.is_null()) {
        return nullptr;
    }
    
    auto shadow = std::make_unique<ShadowJsonData>();
    
    if (shadowJson.contains("has_shadow")) {
        shadow->hasShadow = shadowJson["has_shadow"].get<int>();
    }
    if (shadowJson.contains("color")) {
        shadow->color = shadowJson["color"].get<std::string>();
    }
    if (shadowJson.contains("opacity")) {
        shadow->opacity = shadowJson["opacity"].get<float>();
    }
    // TODO: 解析其他阴影字段
    
    return shadow;
}

std::unique_ptr<PictureJsonData> JsonToVstoConverter::ParsePicture(const nlohmann::json& pictureJson) {
    if (pictureJson.is_null()) {
        return nullptr;
    }
    
    auto picture = std::make_unique<PictureJsonData>();
    
    if (pictureJson.contains("image_base64")) {
        picture->imageBase64 = pictureJson["image_base64"].get<std::string>();
    }
    if (pictureJson.contains("image_format")) {
        picture->imageFormat = pictureJson["image_format"].get<std::string>();
    }
    if (pictureJson.contains("original_width")) {
        picture->originalWidth = pictureJson["original_width"].get<int>();
    }
    if (pictureJson.contains("original_height")) {
        picture->originalHeight = pictureJson["original_height"].get<int>();
    }
    
    return picture;
}

std::unique_ptr<TableJsonData> JsonToVstoConverter::ParseTable(const nlohmann::json& tableJson) {
    if (tableJson.is_null()) {
        return nullptr;
    }
    
    auto table = std::make_unique<TableJsonData>();
    
    if (tableJson.contains("rows")) {
        table->rows = tableJson["rows"].get<int>();
    }
    if (tableJson.contains("columns")) {
        table->columns = tableJson["columns"].get<int>();
    }
    // TODO: 解析单元格数据
    
    return table;
}

} // namespace OfficeHelper

