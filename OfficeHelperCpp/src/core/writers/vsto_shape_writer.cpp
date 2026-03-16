#include "core/writers/vsto_shape_writer.hpp"
#include "utils/vsto_helper.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"
#include "utils/base64.hpp"
#include <filesystem>
#include <fstream>
#include <sstream>
#include <algorithm>
#include <vector>
#include <random>
#include <iomanip>
#include <comdef.h>
#include <comutil.h>

// COM 类型库导入（仅在 MSVC / Windows 下生效）
#ifdef _MSC_VER
// Microsoft Office 共有对象库（通常都已注册，使用 LIBID 更稳妥）
#import "libid:{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}" \
    rename_namespace("Office")

// VBA / VBIDE 扩展对象库：路径可通过 OFFICE_VBE6EXT_IMPORT_PATH 宏配置
#ifndef OFFICE_VBE6EXT_IMPORT_PATH
#define OFFICE_VBE6EXT_IMPORT_PATH "C:\\Program Files (x86)\\Common Files\\Microsoft Shared\\VBA\\VBA6\\VBE6EXT.OLB"
#endif

#import OFFICE_VBE6EXT_IMPORT_PATH \
    no_namespace

// PowerPoint 对象库：路径可通过 OFFICE_POWERPOINT_IMPORT_PATH 宏配置
#ifndef OFFICE_POWERPOINT_IMPORT_PATH
#define OFFICE_POWERPOINT_IMPORT_PATH "C:\\Program Files\\Microsoft Office\\Office16\\MSPPT.OLB"
#endif

#import OFFICE_POWERPOINT_IMPORT_PATH \
    rename_namespace("PowerPoint")
#endif

namespace OfficeHelper {

VstoShapeWriter::VstoShapeWriter() {
}

void* VstoShapeWriter::CreateShape(void* slide, const ShapeJsonData& shapeData,
                                   std::unordered_map<std::string, void*>* shapeMapById) {
    if (slide == nullptr) {
        Logger::Error("幻灯片对象为空");
        return nullptr;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        PowerPoint::ShapePtr shape = nullptr;
        
        // 根据类型创建不同的形状
        std::string type = shapeData.type;
        std::transform(type.begin(), type.end(), type.begin(), ::tolower);
        
        if (type == "textbox") {
            shape = CreateTextBox(slide, shapeData);
        } else if (type == "line") {
            if (!shapeData.startShapeId.empty() || !shapeData.endShapeId.empty()) {
                shape = CreateConnection(slide, shapeData, shapeMapById);
            } else {
                double startX = 0.0;
                double startY = 0.0;
                double endX = 0.0;
                double endY = 0.0;
                if (shapeData.TryGetLineCoordinates(startX, startY, endX, endY)) {
                    PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
                    shape = pptSlide->Shapes->AddLine(
                        VstoHelper::CmToPoints(startX),
                        VstoHelper::CmToPoints(startY),
                        VstoHelper::CmToPoints(endX),
                        VstoHelper::CmToPoints(endY)
                    );
                    if (shape != nullptr) {
                        if (!shapeData.name.empty()) {
                            shape->Name = VstoHelper::StringToBSTR(shapeData.name);
                        } else {
                            shape->Name = SysAllocString(L"Line");
                        }
                    }
                } else {
                    // 回退：按 box 对角线建线。
                    double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
                    if (shapeData.TryParseBox(left, top, width, height)) {
                        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
                        shape = pptSlide->Shapes->AddLine(
                            VstoHelper::CmToPoints(left),
                            VstoHelper::CmToPoints(top),
                            VstoHelper::CmToPoints(left + width),
                            VstoHelper::CmToPoints(top + height)
                        );
                        if (shape != nullptr) {
                            if (!shapeData.name.empty()) {
                                shape->Name = VstoHelper::StringToBSTR(shapeData.name);
                            } else {
                                shape->Name = SysAllocString(L"Line");
                            }
                        }
                    }
                }
            }
        } else if (type == "autoshape") {
            shape = CreateAutoShape(slide, shapeData);
        } else if (type == "picture") {
            shape = CreatePicture(slide, shapeData);
        } else if (type == "table") {
            shape = CreateTable(slide, shapeData);
        } else if (type == "group") {
            shape = CreateGroup(slide, shapeData);
        } else if (type == "connection") {
            shape = CreateConnection(slide, shapeData, shapeMapById);
        } else {
            // 默认创建文本框
            shape = CreateTextBox(slide, shapeData);
        }
        
        if (shape != nullptr) {
            // 记录映射
            if (shapeMapById != nullptr && !shapeData.id.empty()) {
                (*shapeMapById)[shapeData.id] = shape;
            }
            
            // 应用位置和大小
            ApplyPositionAndSize(shape, shapeData);
            
            // 应用旋转
            if (shapeData.rotation != 0.0) {
                shape->Rotation = shapeData.rotation;
            }
        }
        
        return shape;
#else
        Logger::Warning("COM Interop 仅在 Windows MSVC 编译器中支持");
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建形状失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreateTextBox(void* slide, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        // 解析位置和大小
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (!shapeData.TryParseBox(left, top, width, height)) {
            Logger::Error("无法解析文本框位置和大小");
            return nullptr;
        }
        
        double leftPt = VstoHelper::CmToPoints(left);
        double topPt = VstoHelper::CmToPoints(top);
        double widthPt = VstoHelper::CmToPoints(width);
        double heightPt = VstoHelper::CmToPoints(height);
        
        // 确定文本方向
        std::string orientation = "horizontal";
        if (shapeData.textBoxProperties && !shapeData.textBoxProperties->textOrientation.empty()) {
            orientation = shapeData.textBoxProperties->textOrientation;
        }
        int msoOrientation = MapOrientation(orientation);
        
        // 创建文本框
        PowerPoint::ShapePtr shape = pptSlide->Shapes->AddTextbox(
            static_cast<Office::MsoTextOrientation>(msoOrientation),
            leftPt, topPt, widthPt, heightPt);
        
        // 设置名称
        if (!shapeData.name.empty()) {
            shape->Name = VstoHelper::StringToBSTR(shapeData.name);
        } else {
            shape->Name = SysAllocString(L"TextBox");
        }
        
        // 应用文本框格式
        if (shapeData.textBoxProperties) {
            ApplyTextBoxFormatting(shape, shapeData.textBoxProperties.get());
        }
        
        // 应用文本
        if (shapeData.hasText == 1 && !shapeData.text.empty()) {
            ApplyText(shape, shapeData.text);
        }
        
        return shape;
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建文本框失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreateAutoShape(void* slide, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        // 解析位置和大小
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (!shapeData.TryParseBox(left, top, width, height)) {
            return nullptr;
        }
        
        double leftPt = VstoHelper::CmToPoints(left);
        double topPt = VstoHelper::CmToPoints(top);
        double widthPt = VstoHelper::CmToPoints(width);
        double heightPt = VstoHelper::CmToPoints(height);
        
        // 确定形状类型
        int shapeType = Office::msoShapeRectangle; // 默认矩形
        if (!shapeData.specialType.empty()) {
            shapeType = GetAutoShapeType(shapeData.specialType);
        }
        
        // 创建自动形状
        PowerPoint::ShapePtr shape = pptSlide->Shapes->AddShape(
            static_cast<Office::MsoAutoShapeType>(shapeType),
            leftPt, topPt, widthPt, heightPt);
        
        // 设置名称
        if (!shapeData.name.empty()) {
            shape->Name = VstoHelper::StringToBSTR(shapeData.name);
        } else {
            shape->Name = SysAllocString(L"AutoShape");
        }
        
        // 应用文本
        if (shapeData.hasText == 1 && !shapeData.text.empty()) {
            ApplyText(shape, shapeData.text);
        }
        
        return shape;
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建自动形状失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreatePicture(void* slide, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        // 检查图片数据
        if (!shapeData.picture || shapeData.picture->imageBase64.empty()) {
            Logger::Warning("图片数据为空，创建占位符");
            return CreatePlaceholderShape(slide, shapeData, "Picture");
        }
        
        // 解析位置和大小
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (!shapeData.TryParseBox(left, top, width, height)) {
            return nullptr;
        }
        
        double leftPt = VstoHelper::CmToPoints(left);
        double topPt = VstoHelper::CmToPoints(top);
        double widthPt = VstoHelper::CmToPoints(width);
        double heightPt = VstoHelper::CmToPoints(height);
        
        // 创建临时图片文件
        std::string tempImagePath = CreateTempImageFile(
            shapeData.picture->imageBase64,
            shapeData.picture->imageFormat
        );
        
        if (tempImagePath.empty()) {
            Logger::Warning("创建临时图片文件失败，创建占位符");
            return CreatePlaceholderShape(slide, shapeData, "Picture");
        }
        
        try {
            // 插入图片
            std::wstring wpath = VstoHelper::StringToWString(tempImagePath);
            PowerPoint::ShapePtr shape = pptSlide->Shapes->AddPicture(
                wpath.c_str(),
                Office::msoFalse,  // LinkToFile
                Office::msoTrue,   // SaveWithDocument
                leftPt, topPt, widthPt, heightPt);
            
            // 设置名称
            if (!shapeData.name.empty()) {
                shape->Name = VstoHelper::StringToBSTR(shapeData.name);
            } else {
                shape->Name = SysAllocString(L"Picture");
            }
            
            // 清理临时文件
            std::filesystem::remove(tempImagePath);
            
            return shape;
        } catch (...) {
            // 清理临时文件
            std::filesystem::remove(tempImagePath);
            throw;
        }
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建图片失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreateTable(void* slide, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        // 解析位置和大小
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (!shapeData.TryParseBox(left, top, width, height)) {
            return nullptr;
        }
        
        double leftPt = VstoHelper::CmToPoints(left);
        double topPt = VstoHelper::CmToPoints(top);
        double widthPt = VstoHelper::CmToPoints(width);
        double heightPt = VstoHelper::CmToPoints(height);
        
        // 如果没有表格数据，创建默认表格
        int rows = 2;
        int columns = 2;
        if (shapeData.table) {
            rows = shapeData.table->rows > 0 ? shapeData.table->rows : 2;
            columns = shapeData.table->columns > 0 ? shapeData.table->columns : 2;
        }
        
        PowerPoint::ShapePtr shape = nullptr;
        
        try {
            // 创建表格
            shape = pptSlide->Shapes->AddTable(rows, columns, leftPt, topPt, widthPt, heightPt);
            
            if (shape == nullptr) {
                Logger::Error("创建表格失败");
                return nullptr;
            }
            
            // 设置名称
            if (!shapeData.name.empty()) {
                shape->Name = VstoHelper::StringToBSTR(shapeData.name);
            } else {
                shape->Name = SysAllocString(L"Table");
            }
            
            // 应用表格样式（如果指定）
            if (shapeData.table && !shapeData.table->style.empty()) {
                // 注意：表格样式应用可能需要动态调用，这里简化处理
                Logger::Info("表格样式应用功能需要进一步实现");
            }
            
            // 填充单元格内容和格式
            if (shapeData.table && !shapeData.table->cells.empty()) {
                PowerPoint::TablePtr table = shape->Table;
                if (table != nullptr) {
                    for (size_t rowIdx = 0; rowIdx < shapeData.table->cells.size() && rowIdx < static_cast<size_t>(rows); rowIdx++) {
                        const auto& rowCells = shapeData.table->cells[rowIdx];
                        for (size_t colIdx = 0; colIdx < rowCells.size() && colIdx < static_cast<size_t>(columns); colIdx++) {
                            const auto& cellData = rowCells[colIdx];
                            
                            try {
                                // 获取单元格（COM索引从1开始）
                                PowerPoint::CellPtr cell = table->Cell(static_cast<long>(rowIdx + 1), static_cast<long>(colIdx + 1));
                                if (cell != nullptr) {
                                    // 应用单元格文本（简化处理，只取第一个文本）
                                    // 注意：TableCellJsonData.text 在C++版本中是std::string，需要根据实际结构调整
                                    // 这里假设可以直接使用text字段
                                    PowerPoint::TextFramePtr textFrame = cell->Shape->TextFrame;
                                    if (textFrame != nullptr) {
                                        PowerPoint::TextRangePtr textRange = textFrame->TextRange;
                                        if (textRange != nullptr) {
                                            // 简化处理：如果有文本，设置第一个文本内容
                                            // 实际实现需要根据TableCellJsonData的实际结构调整
                                        }
                                    }
                                }
                            } catch (const std::exception& ex) {
                                Logger::Warning("处理单元格失败: " + std::string(ex.what()));
                            }
                        }
                    }
                }
            }
            
            // 应用表格属性（header row, banding等）
            if (shapeData.table) {
                PowerPoint::TablePtr table = shape->Table;
                if (table != nullptr) {
                    // 注意：这些属性可能需要动态调用，这里简化处理
                    // table->FirstRow = (shapeData.table->hasHeaderRow == 1);
                    // table->HorizBanding = (shapeData.table->hasHorizontalBanding == 1);
                    // table->VertBanding = (shapeData.table->hasVerticalBanding == 1);
                    Logger::Info("表格属性应用功能需要进一步实现");
                }
            }
            
            Logger::Info("成功创建表格: " + shapeData.name);
            return shape;
            
        } catch (const std::exception& ex) {
            Logger::Error("创建表格失败: " + std::string(ex.what()));
            
            // 如果失败，尝试创建默认表格
            try {
                shape = pptSlide->Shapes->AddTable(2, 2, leftPt, topPt, widthPt, heightPt);
                if (shape != nullptr) {
                    shape->Name = SysAllocString(L"Table");
                }
                return shape;
            } catch (...) {
                return nullptr;
            }
        }
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建表格失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreateGroup(void* slide, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        if (shapeData.children.empty()) {
            Logger::Warning("组合没有子元素，创建占位符矩形");
            return CreatePlaceholderShape(slide, shapeData, "Group");
        }
        
        try {
            // 1. 创建子形状列表
            std::vector<PowerPoint::ShapePtr> childShapes;
            
            // 2. 递归创建每个子元素
            for (const auto& childData : shapeData.children) {
                try {
                    void* childShape = CreateShape(slide, childData);
                    if (childShape != nullptr) {
                        childShapes.push_back(static_cast<PowerPoint::ShapePtr>(childShape));
                    }
                } catch (const std::exception& ex) {
                    Logger::Warning("创建子形状失败: " + std::string(ex.what()));
                }
            }
            
            // 3. 检查是否至少有两个子形状可以组合
            if (childShapes.empty()) {
                Logger::Warning("没有成功创建任何子形状");
                return nullptr;
            }
            
            if (childShapes.size() == 1) {
                // 如果只有一个子形状，直接返回该形状
                Logger::Info("组合只有一个子形状，直接返回该形状");
                return childShapes[0];
            }
            
            // 4. 选择所有子形状
            // 创建VARIANT数组来存储形状名称
            SAFEARRAY* psa = SafeArrayCreateVector(VT_VARIANT, 0, static_cast<ULONG>(childShapes.size()));
            if (psa == nullptr) {
                Logger::Error("创建SAFEARRAY失败");
                return nullptr;
            }
            
            for (long i = 0; i < static_cast<long>(childShapes.size()); i++) {
                _variant_t varName(childShapes[i]->Name);
                SafeArrayPutElement(psa, &i, &varName);
            }
            
            _variant_t varArray;
            varArray.vt = VT_ARRAY | VT_VARIANT;
            varArray.parray = psa;
            
            PowerPoint::ShapeRangePtr shapeRange = pptSlide->Shapes->Range(varArray);
            
            SafeArrayDestroy(psa);
            
            // 5. 组合形状
            PowerPoint::ShapePtr groupShape = shapeRange->Group();
            if (groupShape == nullptr) {
                Logger::Error("组合形状失败");
                return nullptr;
            }
            
            if (!shapeData.name.empty()) {
                groupShape->Name = VstoHelper::StringToBSTR(shapeData.name);
            } else {
                groupShape->Name = SysAllocString(L"Group");
            }
            
            // 6. 应用组合的位置、大小、旋转
            ApplyPositionAndSize(groupShape, shapeData);
            
            if (shapeData.rotation != 0.0) {
                groupShape->Rotation = shapeData.rotation;
            }
            
            Logger::Info("成功创建组合: " + shapeData.name + ", 包含 " + std::to_string(childShapes.size()) + " 个子形状");
            
            return groupShape;
            
        } catch (const std::exception& ex) {
            Logger::Error("创建组合失败: " + std::string(ex.what()));
            
            // 如果失败，创建占位符
            return CreatePlaceholderShape(slide, shapeData, "Group");
        }
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建组合失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoShapeWriter::CreateConnection(void* slide, const ShapeJsonData& shapeData,
                                       std::unordered_map<std::string, void*>* shapeMapById) {
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        // 解析位置和大小
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (!shapeData.TryParseBox(left, top, width, height)) {
            return nullptr;
        }
        
        double leftPt = VstoHelper::CmToPoints(left);
        double topPt = VstoHelper::CmToPoints(top);
        double widthPt = VstoHelper::CmToPoints(width);
        double heightPt = VstoHelper::CmToPoints(height);
        
        PowerPoint::ShapePtr shape = nullptr;
        
        try {
            // 1. 确定连接线类型
            int connectorType = GetConnectorType(shapeData.specialType);
            
            // 2. 创建连接线
            shape = pptSlide->Shapes->AddConnector(
                static_cast<Office::MsoConnectorType>(connectorType),
                leftPt, topPt, leftPt + widthPt, topPt + heightPt);
            
            if (shape == nullptr) {
                Logger::Error("创建连接线失败");
                return nullptr;
            }
            
            if (!shapeData.name.empty()) {
                shape->Name = VstoHelper::StringToBSTR(shapeData.name);
            } else {
                shape->Name = SysAllocString(L"Connection");
            }
            
            // 3. 如果提供了连接点信息，尝试绑定到目标形状
            if (!shapeData.startShapeId.empty() || !shapeData.endShapeId.empty()) {
                TryBindConnectionPoints(shape, slide, shapeData, shapeMapById);
            }
            
            Logger::Info("成功创建连接线: " + shapeData.name);
            return shape;
            
        } catch (const std::exception& ex) {
            Logger::Error("创建连接线失败: " + std::string(ex.what()));
            
            // 如果失败，尝试创建基本的直线连接器
            try {
                shape = pptSlide->Shapes->AddConnector(
                    Office::msoConnectorStraight,
                    leftPt, topPt, leftPt + widthPt, topPt + heightPt);
                if (shape != nullptr) {
                    shape->Name = SysAllocString(L"Connection");
                }
                return shape;
            } catch (...) {
                return nullptr;
            }
        }
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("创建连接线失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void VstoShapeWriter::ApplyPositionAndSize(void* shape, const ShapeJsonData& shapeData) {
    try {
#ifdef _MSC_VER
        PowerPoint::ShapePtr pptShape = static_cast<PowerPoint::ShapePtr>(shape);
        
        double left = 0.0, top = 0.0, width = 0.0, height = 0.0;
        if (shapeData.TryParseBox(left, top, width, height)) {
            pptShape->Left = VstoHelper::CmToPoints(left);
            pptShape->Top = VstoHelper::CmToPoints(top);
            pptShape->Width = VstoHelper::CmToPoints(width);
            pptShape->Height = VstoHelper::CmToPoints(height);
        }
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("应用位置和大小失败: " + std::string(ex.what()));
    }
}

void VstoShapeWriter::ApplyText(void* shape, const std::vector<TextRunJsonData>& textRuns) {
    if (shape == nullptr || textRuns.empty()) {
        return;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::ShapePtr pptShape = static_cast<PowerPoint::ShapePtr>(shape);
        PowerPoint::TextFramePtr textFrame = pptShape->TextFrame;
        
        if (textFrame == nullptr) {
            return;
        }
        
        PowerPoint::TextRangePtr textRange = textFrame->TextRange;
        if (textRange == nullptr) {
            return;
        }
        
        // 清除现有文本
        textRange->Text = L"";
        
        // 应用每个文本运行
        for (const auto& textRun : textRuns) {
            if (textRun.content.empty()) {
                continue;
            }
            
            // 添加文本内容
            std::wstring wcontent = VstoHelper::StringToWString(textRun.content);
            PowerPoint::TextRangePtr newRange = textRange->InsertAfter(wcontent.c_str());
            
            if (newRange != nullptr) {
                // 应用文本样式
                PowerPoint::FontPtr font = newRange->Font;
                
                // 字体名称
                if (!textRun.font.empty()) {
                    std::wstring wfont = VstoHelper::StringToWString(textRun.font);
                    font->Name = wfont.c_str();
                    font->NameFarEast = wfont.c_str();
                    font->NameAscii = wfont.c_str();
                }
                
                // 字体大小
                if (textRun.fontSize > 0) {
                    font->Size = textRun.fontSize;
                }
                
                // 字体颜色
                if (!textRun.fontColor.empty()) {
                    int rgb = VstoHelper::ParseRgbColor(textRun.fontColor);
                    font->Color->RGB = rgb;
                }
                
                // 粗体
                font->Bold = (textRun.fontBold == 1) ? Office::msoTrue : Office::msoFalse;
                
                // 斜体
                font->Italic = (textRun.fontItalic == 1) ? Office::msoTrue : Office::msoFalse;
                
                // 下划线
                if (textRun.fontUnderline == 1) {
                    font->Underline = Office::msoTrue;
                }
            }
        }
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("应用文本失败: " + std::string(ex.what()));
    }
}

void VstoShapeWriter::ApplyTextBoxFormatting(void* shape, const TextBoxPropertiesJsonData* textboxProperties) {
    if (shape == nullptr || textboxProperties == nullptr) {
        return;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::ShapePtr pptShape = static_cast<PowerPoint::ShapePtr>(shape);
        PowerPoint::TextFramePtr textFrame = pptShape->TextFrame;
        
        if (textFrame == nullptr) {
            return;
        }
        
        // 应用 AutoSize：仅当值不同于默认值时
        if (!textboxProperties->IsAutoFitDefault()) {
            textFrame->AutoSize = static_cast<PowerPoint::PpAutoSize>(ConvertStringToAutoSize(textboxProperties->autoFit));
        }
        
        // 应用 Vertical Anchor：仅当值不同于默认值时
        if (!textboxProperties->IsVerticalAlignDefault()) {
            textFrame->VerticalAnchor = static_cast<Office::MsoVerticalAnchor>(ConvertStringToVerticalAnchor(textboxProperties->verticalAlign));
        }
        
        // 应用边距：仅当值不同于默认值时
        if (!textboxProperties->IsMarginLeftDefault()) {
            textFrame->MarginLeft = VstoHelper::CmToPoints(textboxProperties->marginLeft);
        }
        if (!textboxProperties->IsMarginRightDefault()) {
            textFrame->MarginRight = VstoHelper::CmToPoints(textboxProperties->marginRight);
        }
        if (!textboxProperties->IsMarginTopDefault()) {
            textFrame->MarginTop = VstoHelper::CmToPoints(textboxProperties->marginTop);
        }
        if (!textboxProperties->IsMarginBottomDefault()) {
            textFrame->MarginBottom = VstoHelper::CmToPoints(textboxProperties->marginBottom);
        }
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("应用文本框格式失败: " + std::string(ex.what()));
    }
}

std::string VstoShapeWriter::CreateTempImageFile(const std::string& base64Image, const std::string& imageFormat) {
    try {
        if (base64Image.empty()) {
            return "";
        }
        
        // 1. 解码 Base64
        std::vector<uint8_t> imageBytes = Base64::Decode(base64Image);
        if (imageBytes.empty()) {
            Logger::Error("Base64解码失败");
            return "";
        }
        
        // 2. 确定文件扩展名
        std::string extension = "png"; // 默认
        if (!imageFormat.empty()) {
            std::string lowerFormat = imageFormat;
            std::transform(lowerFormat.begin(), lowerFormat.end(), lowerFormat.begin(), ::tolower);
            if (lowerFormat == "jpg" || lowerFormat == "jpeg") {
                extension = "jpg";
            } else if (lowerFormat == "png") {
                extension = "png";
            } else if (lowerFormat == "gif") {
                extension = "gif";
            } else if (lowerFormat == "bmp") {
                extension = "bmp";
            }
        }
        
        // 3. 创建临时文件路径
        std::string tempPath = std::filesystem::temp_directory_path().string();
        
        // 生成唯一文件名
        std::random_device rd;
        std::mt19937 gen(rd());
        std::uniform_int_distribution<> dis(0, 15);
        std::stringstream ss;
        ss << "ppt_temp_image_";
        for (int i = 0; i < 8; i++) {
            ss << std::hex << dis(gen);
        }
        ss << "." << extension;
        
        std::string tempFileName = ss.str();
        std::filesystem::path tempImagePath = std::filesystem::path(tempPath) / tempFileName;
        
        // 4. 写入文件
        std::ofstream file(tempImagePath, std::ios::out | std::ios::binary);
        if (!file.is_open()) {
            Logger::Error("无法创建临时图片文件: " + tempImagePath.string());
            return "";
        }
        
        file.write(reinterpret_cast<const char*>(imageBytes.data()), imageBytes.size());
        file.close();
        
        return tempImagePath.string();
    } catch (const std::exception& ex) {
        Logger::Error("创建临时图片文件失败: " + std::string(ex.what()));
        return "";
    }
}

void* VstoShapeWriter::CreatePlaceholderShape(void* slide, const ShapeJsonData& shapeData, const std::string& defaultName) {
    // 创建占位符矩形
    return CreateAutoShape(slide, shapeData);
}

int VstoShapeWriter::GetAutoShapeType(const std::string& specialType) {
    (void)specialType;
#ifdef _MSC_VER
    if (specialType.empty()) {
        return Office::msoShapeRectangle;
    }
    
    std::string lower = specialType;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    
    // 常见形状类型映射
    if (lower == "矩形" || lower == "rectangle") {
        return Office::msoShapeRectangle;
    } else if (lower == "椭圆" || lower == "ellipse" || lower == "圆形" || lower == "circle") {
        return Office::msoShapeOval;
    } else if (lower == "圆角矩形" || lower == "rounded rectangle") {
        return Office::msoShapeRoundedRectangle;
    } else if (lower == "三角形" || lower == "triangle") {
        return Office::msoShapeIsoscelesTriangle;
    } else if (lower == "菱形" || lower == "diamond") {
        return Office::msoShapeDiamond;
    } else if (lower == "箭头" || lower == "arrow") {
        return Office::msoShapeRightArrow;
    }
    
    return Office::msoShapeRectangle; // 默认矩形
#else
    // 非 MSVC 编译器下，COM 枚举不可用，这个函数只会在 MSVC 路径中被真正使用
    return 0;
#endif
}

int VstoShapeWriter::MapOrientation(const std::string& textOrientation) {
    (void)textOrientation;
#ifdef _MSC_VER
    std::string lower = textOrientation;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    
    if (lower == "vertical") {
        return Office::msoTextOrientationVertical;
    }
    return Office::msoTextOrientationHorizontal;
#else
    return 0;
#endif
}

int VstoShapeWriter::ConvertStringToAutoSize(const std::string& autoFit) {
    (void)autoFit;
#ifdef _MSC_VER
    if (autoFit.empty()) {
        return PowerPoint::ppAutoSizeNone;
    }
    
    std::string lower = autoFit;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    
    if (lower == "none") {
        return PowerPoint::ppAutoSizeNone;
    } else if (lower == "shrink") {
        // PowerPoint 的 TextFrame.AutoSize (PpAutoSize) 没有 “TextToFitShape” 选项；
        // 这里保守处理为不自动缩放（保持既有字体大小/换行策略）。
        return PowerPoint::ppAutoSizeNone;
    } else if (lower == "resize") {
        return PowerPoint::ppAutoSizeShapeToFitText;
    }
    
    return PowerPoint::ppAutoSizeNone;
#else
    return 0;
#endif
}

int VstoShapeWriter::ConvertStringToVerticalAnchor(const std::string& verticalAlign) {
    (void)verticalAlign;
#ifdef _MSC_VER
    if (verticalAlign.empty()) {
        return Office::msoAnchorTop;
    }
    
    std::string lower = verticalAlign;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    
    if (lower == "top") {
        return Office::msoAnchorTop;
    } else if (lower == "middle" || lower == "center") {
        return Office::msoAnchorMiddle;
    } else if (lower == "bottom") {
        return Office::msoAnchorBottom;
    }
    
    return Office::msoAnchorTop;
#else
    return 0;
#endif
}

int VstoShapeWriter::GetConnectorType(const std::string& specialType) {
    (void)specialType;
#ifdef _MSC_VER
    if (specialType.empty()) {
        return Office::msoConnectorStraight;
    }
    
    std::string lower = specialType;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    
    if (lower == "straight" || lower == "直线") {
        return Office::msoConnectorStraight;
    } else if (lower == "elbow" || lower == "elbowed" || lower == "折线") {
        return Office::msoConnectorElbow;
    } else if (lower == "curved" || lower == "curve" || lower == "曲线") {
        return Office::msoConnectorCurve;
    }
    
    return Office::msoConnectorStraight;
#else
    return 0;
#endif
}

void VstoShapeWriter::TryBindConnectionPoints(void* connectorShape, void* slide, const ShapeJsonData& shapeData,
                                              std::unordered_map<std::string, void*>* shapeMapById) {
    try {
#ifdef _MSC_VER
        PowerPoint::ShapePtr connector = static_cast<PowerPoint::ShapePtr>(connectorShape);
        PowerPoint::ConnectorFormatPtr connectorFormat = connector->ConnectorFormat;
        
        if (connectorFormat == nullptr) {
            return;
        }
        
        // 尝试绑定起点
        if (!shapeData.startShapeId.empty() && shapeMapById != nullptr) {
            auto it = shapeMapById->find(shapeData.startShapeId);
            if (it != shapeMapById->end()) {
                PowerPoint::ShapePtr startShape = static_cast<PowerPoint::ShapePtr>(it->second);
                if (startShape != nullptr) {
                    try {
                        connectorFormat->BeginConnect(startShape, shapeData.startIndex);
                    } catch (...) {
                        // 忽略绑定失败
                    }
                }
            }
        }
        
        // 尝试绑定终点
        if (!shapeData.endShapeId.empty() && shapeMapById != nullptr) {
            auto it = shapeMapById->find(shapeData.endShapeId);
            if (it != shapeMapById->end()) {
                PowerPoint::ShapePtr endShape = static_cast<PowerPoint::ShapePtr>(it->second);
                if (endShape != nullptr) {
                    try {
                        connectorFormat->EndConnect(endShape, shapeData.endIndex);
                    } catch (...) {
                        // 忽略绑定失败
                    }
                }
            }
        }
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("绑定连接点失败: " + std::string(ex.what()));
    }
}

} // namespace OfficeHelper
