#pragma once

#include <string>
#include <memory>
#include "core/writers/openxml_powerpoint_writer.hpp"
#include "core/converters/json_to_vsto_converter.hpp"
#include "models/json/presentation_json_data.hpp"

namespace OfficeHelper {

/**
 * PowerPoint 写入器
 * 提供从 JSON 创建 PowerPoint 文件的功能，使用 OpenXML 直接操作 PPTX 文件
 */
class PowerPointWriter {
public:
    PowerPointWriter();
    ~PowerPointWriter();
    
    // 禁止拷贝
    PowerPointWriter(const PowerPointWriter&) = delete;
    PowerPointWriter& operator=(const PowerPointWriter&) = delete;
    
    // 允许移动
    PowerPointWriter(PowerPointWriter&&) noexcept;
    PowerPointWriter& operator=(PowerPointWriter&&) noexcept;
    
    /**
     * 从模板文件打开演示文稿
     * @param templatePath 模板文件路径
     * @return 是否成功
     */
    bool OpenFromTemplate(const std::string& templatePath);
    
    /**
     * 清除所有内容幻灯片
     * @return 是否成功
     */
    bool ClearAllContentSlides();
    
    /**
     * 从 JSON 字符串写入内容
     * @param jsonData JSON 数据字符串
     * @return 是否成功
     */
    bool WriteFromJson(const std::string& jsonData);
    
    /**
     * 从 PresentationJsonData 对象写入内容
     * @param jsonData 数据对象
     * @return 是否成功
     */
    bool WriteFromJsonData(const PresentationJsonData& jsonData);
    
    /**
     * 保存到文件
     * @param outputPath 输出文件路径
     * @return 是否成功
     */
    bool SaveAs(const std::string& outputPath);
    
    /**
     * 关闭文档
     */
    void Close();

private:
    void Cleanup();
    
    // OpenXML 写入器
    std::unique_ptr<OpenXmlPowerPointWriter> openXmlWriter_;
    
    // JSON 转换器
    std::unique_ptr<JsonToVstoConverter> converter_;
    
    // 状态标志
    bool disposed_;
};

} // namespace OfficeHelper

