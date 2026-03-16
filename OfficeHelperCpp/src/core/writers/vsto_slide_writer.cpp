#include "core/writers/vsto_slide_writer.hpp"
#include "utils/logger.hpp"
#include "utils/vsto_helper.hpp"
#include <algorithm>

// COM 类型库导入：Office 通过 LIBID，PowerPoint 通过可配置文件路径
#ifdef _MSC_VER
// Microsoft Office 共有对象库（通常都已注册，使用 LIBID 更稳妥）
#import "libid:{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}" \
    rename_namespace("Office")

// VBA / VBIDE 扩展对象库：PowerPoint 类型库会引用其中的 VBE / VBProject 等类型。
// 必须先 import，否则会导致编译器在生成的 MSPPT.tlh 中找不到 VBEPtr / _VBProjectPtr 等类型。
#ifndef OFFICE_VBE6EXT_IMPORT_PATH
#define OFFICE_VBE6EXT_IMPORT_PATH "C:\\Program Files (x86)\\Common Files\\Microsoft Shared\\VBA\\VBA6\\VBE6EXT.OLB"
#endif

#import OFFICE_VBE6EXT_IMPORT_PATH \
    no_namespace

// PowerPoint 对象库：有些环境没有注册类型库，因此改为按文件路径导入。
// 默认使用 Office16 的 MSPPT.OLB 类型库文件，如不匹配请在项目属性中
// 自行定义 OFFICE_POWERPOINT_IMPORT_PATH 宏为你实际的 MSPPT.OLB 路径。
#ifndef OFFICE_POWERPOINT_IMPORT_PATH
#define OFFICE_POWERPOINT_IMPORT_PATH "C:\\Program Files\\Microsoft Office\\Office16\\MSPPT.OLB"
#endif

#import OFFICE_POWERPOINT_IMPORT_PATH \
    rename_namespace("PowerPoint")
#endif

namespace OfficeHelper {

VstoSlideWriter::VstoSlideWriter(void* presentation)
    : presentation_(presentation)
    , shapeWriter_(std::make_unique<VstoShapeWriter>()) {
}

void* VstoSlideWriter::GetOrCreateSlide(int slideIndex, const SlideJsonData* slideData) {
    if (presentation_ == nullptr) {
        return nullptr;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_PresentationPtr pres = static_cast<PowerPoint::_PresentationPtr>(presentation_);
        
        // slideIndex 是 0-based，转换为 VSTO 的 1-based 索引
        int vstoIndex = slideIndex + 1;
        
        // 如果幻灯片已存在，返回它
        if (vstoIndex <= pres->Slides->Count) {
            return pres->Slides->Item(vstoIndex);
        }
        
        // 否则创建新幻灯片
        void* layout = ResolveLayout(slideData);
        PowerPoint::CustomLayoutPtr customLayout = static_cast<PowerPoint::CustomLayoutPtr>(layout);
        
        PowerPoint::_SlidePtr slide = pres->Slides->AddSlide(vstoIndex, customLayout.GetInterfacePtr());
        return slide;
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Error("获取或创建幻灯片失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void VstoSlideWriter::ClearSlideContent(void* slide) {
    if (slide == nullptr) {
        return;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_SlidePtr pptSlide = static_cast<PowerPoint::_SlidePtr>(slide);
        
        int shapeCount = pptSlide->Shapes->Count;
        int deletedCount = 0;
        int skippedCount = 0;
        
        // 从后往前删除，避免索引问题
        for (int i = shapeCount; i >= 1; i--) {
            try {
                PowerPoint::ShapePtr shape = pptSlide->Shapes->Item(i);
                
                try {
                    // 尝试删除形状
                    shape->Delete();
                    deletedCount++;
                } catch (const _com_error&) {
                    // 如果删除失败（可能是母版形状或锁定形状），跳过
                    skippedCount++;
                }
            } catch (const std::exception& ex) {
                Logger::Warning("删除形状时出错: " + std::string(ex.what()));
            }
        }
        
        Logger::Info("清除幻灯片内容完成: 删除 " + std::to_string(deletedCount) + 
                    " 个形状，跳过 " + std::to_string(skippedCount) + " 个形状");
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("清除幻灯片内容失败: " + std::string(ex.what()));
    }
}

void VstoSlideWriter::ClearAllContentSlides() {
    if (presentation_ == nullptr) {
        return;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_PresentationPtr pres = static_cast<PowerPoint::_PresentationPtr>(presentation_);
        
        int slideCount = pres->Slides->Count;
        for (int i = slideCount; i >= 1; i--) {
            try {
                PowerPoint::_SlidePtr slide = pres->Slides->Item(i);
                ClearSlideContent(slide);
            } catch (const std::exception& ex) {
                Logger::Warning("清除幻灯片 " + std::to_string(i) + " 失败: " + std::string(ex.what()));
            }
        }
        
        Logger::Info("已清除所有内容幻灯片");
#endif
    } catch (const std::exception& ex) {
        Logger::Error("清除所有内容幻灯片失败: " + std::string(ex.what()));
    }
}

void VstoSlideWriter::WriteSlides(const std::vector<SlideJsonData>& slides) {
    if (presentation_ == nullptr) {
        Logger::Error("演示文稿未打开");
        return;
    }
    
    try {
        for (size_t i = 0; i < slides.size(); i++) {
            const auto& slideData = slides[i];
            
            // 获取或创建幻灯片
            void* slide = GetOrCreateSlide(static_cast<int>(i), &slideData);
            if (slide == nullptr) {
                Logger::Error("无法获取或创建幻灯片 " + std::to_string(i + 1));
                continue;
            }
            
            // 清除幻灯片内容
            ClearSlideContent(slide);
            
            // 写入形状
            if (!slideData.shapes.empty()) {
                // 创建形状ID映射（用于连接线绑定）
                std::unordered_map<std::string, void*> shapeMapById;
                
                for (const auto& shapeData : slideData.shapes) {
                    void* shape = shapeWriter_->CreateShape(slide, shapeData, &shapeMapById);
                    if (shape == nullptr) {
                        Logger::Warning("创建形状失败: " + shapeData.name);
                    }
                }
            }
        }
        
        Logger::Info("成功写入 " + std::to_string(slides.size()) + " 张幻灯片");
    } catch (const std::exception& ex) {
        Logger::Error("写入幻灯片失败: " + std::string(ex.what()));
    }
}

void* VstoSlideWriter::ResolveLayout(const SlideJsonData* data) {
    if (presentation_ == nullptr) {
        return nullptr;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_PresentationPtr pres = static_cast<PowerPoint::_PresentationPtr>(presentation_);
        
        if (data == nullptr) {
            // 使用默认布局
            return pres->SlideMaster->CustomLayouts->Item(1);
        }
        
        // 查找母版
        void* master = FindMaster(data->masterId, data->masterName);
        PowerPoint::_MasterPtr pptMaster = static_cast<PowerPoint::_MasterPtr>(master);
        if (pptMaster == nullptr) {
            pptMaster = pres->SlideMaster;
        }
        
        PowerPoint::CustomLayoutsPtr layouts = pptMaster->CustomLayouts;
        
        // 优先使用布局索引（1-based）
        if (data->layoutIndex.has_value() && 
            data->layoutIndex.value() >= 1 && 
            data->layoutIndex.value() <= layouts->Count) {
            return layouts->Item(data->layoutIndex.value());
        }
        
        // 其次使用布局名称精确匹配
        if (!data->layoutName.empty()) {
            for (int i = 1; i <= layouts->Count; i++) {
                PowerPoint::CustomLayoutPtr layout = layouts->Item(i);
                std::wstring layoutName(layout->Name);
                std::string layoutNameStr = VstoHelper::WStringToString(layoutName);
                
                if (layoutNameStr == data->layoutName) {
                    return layout;
                }
            }
        }
        
        // 找不到布局时使用默认布局
        Logger::Warning("找不到布局，使用默认布局");
        return pres->SlideMaster->CustomLayouts->Item(1);
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("解析布局失败: " + std::string(ex.what()));
        return nullptr;
    }
}

void* VstoSlideWriter::FindMaster(const std::string& masterId, const std::string& masterName) {
    if (presentation_ == nullptr) {
        return nullptr;
    }
    
    try {
#ifdef _MSC_VER
        PowerPoint::_PresentationPtr pres = static_cast<PowerPoint::_PresentationPtr>(presentation_);
        
        // 如果没有指定母版信息，使用默认母版
        if (masterId.empty() && masterName.empty()) {
            return pres->SlideMaster;
        }
        
        // 尝试按名称查找
        if (!masterName.empty()) {
            std::wstring masterNameW = VstoHelper::StringToWString(masterName);
            std::wstring defaultMasterName(pres->SlideMaster->Name);
            
            if (masterNameW == defaultMasterName) {
                return pres->SlideMaster;
            }
        }
        
        // 找不到母版时返回默认母版
        if (!masterName.empty()) {
            Logger::Warning("找不到母版 '" + masterName + "'，使用默认母版");
        }
        
        return pres->SlideMaster;
#else
        return nullptr;
#endif
    } catch (const std::exception& ex) {
        Logger::Warning("查找母版失败: " + std::string(ex.what()));
        return nullptr;
    }
}

} // namespace OfficeHelper

