#pragma once

#include <string>
#include <vector>
#include <memory>
#include "core/readers/presentation_reader.hpp"
#include "api/compatibility_options.hpp"
#include "elements/base_element.hpp"
#include "models/info/presentation_info.hpp"

namespace OfficeHelper {

/**
 * PowerPoint 读取器接口
 * 提供 PowerPoint 文件读取功能，封装底层 OpenXML 解析
 */
class PowerPointReader {
public:
    PowerPointReader();
    ~PowerPointReader();
    
    // 禁止拷贝
    PowerPointReader(const PowerPointReader&) = delete;
    PowerPointReader& operator=(const PowerPointReader&) = delete;
    
    // 允许移动
    PowerPointReader(PowerPointReader&&) noexcept;
    PowerPointReader& operator=(PowerPointReader&&) noexcept;
    
    /**
     * 加载 PowerPoint 文件
     * @param filePath 文件路径
     * @return 是否成功
     */
    bool Load(const std::string& filePath);
    bool Load(const std::string& filePath, const CompatibilityOptions& options);
    
    /**
     * 重新加载当前文件
     * @return 是否成功
     */
    bool Reload();
    
    /**
     * 转换为 JSON 字符串
     * @return JSON 字符串
     */
    std::string ToJson() const;
    std::string ToJsonWithCompatView(
        const CompatibilityOptions& options = CompatibilityOptions()
    ) const;
    std::string ToLegacyJson(const CompatibilityOptions& options = CompatibilityOptions()) const;
    
    /**
     * 保存为 JSON 文件
     * @param outputPath 输出文件路径
     * @return 是否成功
     */
    bool SaveToJson(const std::string& outputPath) const;
    bool SaveToJsonWithCompatView(
        const std::string& outputPath,
        const CompatibilityOptions& options = CompatibilityOptions()
    ) const;
    bool SaveToLegacyJson(
        const std::string& outputPath,
        const CompatibilityOptions& options = CompatibilityOptions()
    ) const;
    
    /**
     * 获取指定页的元素
     * @param pageNumber 页码（1-based）
     * @return 元素列表
     */
    std::vector<std::shared_ptr<BaseElement>> GetPageElements(int pageNumber) const;
    
    /**
     * 获取所有元素
     * @return 所有元素的列表
     */
    std::vector<std::shared_ptr<BaseElement>> GetAllElements() const;
    
    /**
     * 读取文件并转换为 JSON（一次性操作）
     * @param filePath 文件路径
     * @return JSON 字符串，失败时返回包含 error 的 JSON
     */
    static std::string ReadToJson(const std::string& filePath);
    static std::string ReadToJsonWithCompatView(
        const std::string& filePath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
    static std::string ReadToLegacyJson(
        const std::string& filePath,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
    
    /**
     * 读取文件并返回 PresentationInfo
     * @param filePath 文件路径
     * @return PresentationInfo 对象，失败时 error 字段不为空
     */
    static std::unique_ptr<PresentationInfo> Read(const std::string& filePath);
    
    // 属性访问
    const std::string& GetFilePath() const { return filePath_; }
    bool IsLoaded() const { return info_ != nullptr && info_->error.empty(); }
    const PresentationInfo* GetPresentationInfo() const { return info_.get(); }

private:
    std::unique_ptr<PresentationReader> reader_;
    std::unique_ptr<PresentationInfo> info_;
    std::string filePath_;
};

} // namespace OfficeHelper

