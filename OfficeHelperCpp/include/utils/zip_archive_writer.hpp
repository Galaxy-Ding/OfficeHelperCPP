#pragma once

#include <string>
#include <vector>
#include <memory>
#include <cstdint>
#include <minizip/zip.h>

namespace OfficeHelper {

/**
 * ZIP 归档写入器 - 封装 minizip 写入功能
 * 提供便捷的 ZIP 文件写入接口，用于创建和修改 PPTX 文件
 */
class ZipArchiveWriter {
public:
    /**
     * 默认构造函数
     * 创建一个未打开的 ZipArchiveWriter，需调用 Open 或 Create 打开文件
     */
    ZipArchiveWriter();

    /**
     * 析构函数
     */
    ~ZipArchiveWriter();

    // 禁止拷贝
    ZipArchiveWriter(const ZipArchiveWriter&) = delete;
    ZipArchiveWriter& operator=(const ZipArchiveWriter&) = delete;

    // 允许移动
    ZipArchiveWriter(ZipArchiveWriter&& other) noexcept;
    ZipArchiveWriter& operator=(ZipArchiveWriter&& other) noexcept;

    /**
     * 检查 ZIP 文件是否有效
     * @return 是否有效
     */
    bool IsValid() const { return zipFile_ != nullptr; }

    /**
     * 创建新的 ZIP 文件
     * @param filePath ZIP 文件路径
     * @return 是否创建成功
     */
    bool Create(const std::string& filePath);

    /**
     * 打开现有 ZIP 文件用于追加（用于修改现有文件）
     * @param filePath ZIP 文件路径
     * @return 是否打开成功
     */
    bool OpenForAppend(const std::string& filePath);

    /**
     * 写入文本文件到 ZIP
     * @param filePath ZIP 内的文件路径（如 "ppt/presentation.xml"）
     * @param content 文件内容
     * @return 是否写入成功
     */
    bool WriteFile(const std::string& filePath, const std::string& content);

    /**
     * 写入二进制文件到 ZIP
     * @param filePath ZIP 内的文件路径（如 "ppt/media/image1.png"）
     * @param data 文件数据
     * @return 是否写入成功
     */
    bool WriteBinaryFile(const std::string& filePath, const std::vector<uint8_t>& data);

    /**
     * 写入二进制文件到 ZIP（使用指针和大小）
     * @param filePath ZIP 内的文件路径
     * @param data 数据指针
     * @param size 数据大小
     * @return 是否写入成功
     */
    bool WriteBinaryFile(const std::string& filePath, const void* data, size_t size);

    /**
     * 从现有 ZIP 文件复制文件到新 ZIP（用于从模板创建新文件）
     * 注意：此方法需要先打开源 ZIP 文件读取，然后写入到当前 ZIP
     * @param sourceZip 源 ZIP 归档（ZipArchive 读取器）
     * @param filePath 要复制的文件路径
     * @return 是否复制成功
     */
    bool CopyFileFromArchive(class ZipArchive& sourceZip, const std::string& filePath);

    /**
     * 关闭 ZIP 文件
     * @return 是否关闭成功
     */
    bool Close();

private:
    zipFile zipFile_;
    std::string filePath_;

    /**
     * 规范化文件路径（统一使用正斜杠）
     * @param filePath 原始路径
     * @return 规范化后的路径
     */
    std::string NormalizePath(const std::string& filePath) const;
};

} // namespace OfficeHelper

