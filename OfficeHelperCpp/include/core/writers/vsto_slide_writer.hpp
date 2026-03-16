#pragma once

/**
 * @deprecated 此文件已废弃，不再使用。
 * 第五阶段已完成从 VSTO/COM 到 OpenXML 的迁移。
 * 请使用 OpenXmlSlideWriter 替代。
 * 
 * 此文件保留仅作为参考，可能会在后续版本中移除。
 */

#include <vector>
#include <memory>
#include <string>
#include "models/json/slide_json_data.hpp"
#include "core/writers/vsto_shape_writer.hpp"

// COM 前向声明
struct IPresentation;
struct ISlide;
struct ICustomLayout;
struct IMaster;

namespace OfficeHelper {

/**
 * @deprecated VSTO 幻灯片写入器 - 已废弃
 * 负责通过 COM Interop 创建和写入幻灯片
 * 
 * 此类已不再使用，请使用 OpenXmlSlideWriter 替代。
 */
class VstoSlideWriter {
public:
    /**
     * 构造函数
     * @param presentation 演示文稿对象（COM 对象）
     */
    explicit VstoSlideWriter(void* presentation);
    ~VstoSlideWriter() = default;
    
    /**
     * 获取或创建幻灯片
     * @param slideIndex 幻灯片索引（0-based）
     * @param slideData 幻灯片数据（可选，用于解析布局）
     * @return 幻灯片对象，失败返回 nullptr
     */
    void* GetOrCreateSlide(int slideIndex, const SlideJsonData* slideData = nullptr);
    
    /**
     * 清除幻灯片内容
     * @param slide 幻灯片对象
     */
    void ClearSlideContent(void* slide);
    
    /**
     * 清除所有内容幻灯片
     */
    void ClearAllContentSlides();
    
    /**
     * 写入幻灯片列表
     * @param slides 幻灯片数据列表
     */
    void WriteSlides(const std::vector<SlideJsonData>& slides);

private:
    /**
     * 解析布局：根据 slideData 中的布局信息找到合适的 CustomLayout
     */
    void* ResolveLayout(const SlideJsonData* data);
    
    /**
     * 查找母版：按 MasterId 或 MasterName 查找
     */
    void* FindMaster(const std::string& masterId, const std::string& masterName);
    
    void* presentation_;  // COM 对象（IPresentation*）
    std::unique_ptr<VstoShapeWriter> shapeWriter_;
};

} // namespace OfficeHelper

