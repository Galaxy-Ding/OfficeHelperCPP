#pragma once

#include <string>
#include <vector>
#include <memory>
#include <cstdint>
#include <minizip/unzip.h>

namespace OfficeHelper {

/**
 * ZIP 归档类 - 封装 minizip 功能
 * 提供便捷的 ZIP 文件操作接口
 */
class ZipArchive {
public:
    /**
     * 默认构造函数
     * 创建一个未打开的 ZipArchive，需调用 Open 打开文件
     */
    ZipArchive();

    /**
     * 构造函数
     * @param filePath ZIP 文件路径
     */
    explicit ZipArchive(const std::string& filePath);
    
    /**
     * 析构函数
     */
    ~ZipArchive();
    
    // 禁止拷贝
    ZipArchive(const ZipArchive&) = delete;
    ZipArchive& operator=(const ZipArchive&) = delete;
    
    // 允许移动
    ZipArchive(ZipArchive&& other) noexcept;
    ZipArchive& operator=(ZipArchive&& other) noexcept;
    
    /**
     * 检查 ZIP 文件是否有效
     * @return 是否有效
     */
    bool IsValid() const { return zipFile_ != nullptr; }

    /**
     * 打开 ZIP 文件
     * @param filePath ZIP 文件路径
     * @return 是否打开成功
     */
    bool Open(const std::string& filePath);
    
    /**
     * 读取文件内容（文本）
     * @param filePath ZIP 内的文件路径（如 "ppt/presentation.xml"）
     * @return 文件内容，失败返回空字符串
     */
    std::string ReadFile(const std::string& filePath);

    /**
     * 读取文件内容（文本），可区分“读取失败”与“文件为空”两种情况
     * @param filePath ZIP 内的文件路径（如 "ppt/presentation.xml"）
     * @param outContent 输出内容（成功时写入；失败时清空）
     * @return 是否读取成功（成功时允许 outContent 为空）
     */
    bool TryReadFile(const std::string& filePath, std::string& outContent);
    
    /**
     * 读取文件内容（二进制）
     * @param filePath ZIP 内的文件路径（如 "ppt/media/image1.png"）
     * @return 文件内容，失败返回空向量
     */
    std::vector<uint8_t> ReadBinaryFile(const std::string& filePath);

    /**
     * 读取文件内容（二进制），可区分“读取失败”与“文件为空”两种情况
     * @param filePath ZIP 内的文件路径（如 "ppt/media/image1.png"）
     * @param outData 输出数据（成功时写入；失败时清空）
     * @return 是否读取成功（成功时允许 outData 为空）
     */
    bool TryReadBinaryFile(const std::string& filePath, std::vector<uint8_t>& outData);
    
    /**
     * 读取关系文件
     * @param sourceFile 源文件路径（如 "ppt/presentation.xml"）
     * @param relationshipId 关系 ID（如 "rId1"）
     * @return 目标文件路径，失败返回空字符串
     */
    std::string ReadRelationship(
        const std::string& sourceFile,
        const std::string& relationshipId
    );
    
    /**
     * 列出所有文件
     * @return 文件路径列表
     */
    std::vector<std::string> ListFiles();
    
    /**
     * 检查文件是否存在
     * @param filePath ZIP 内的文件路径
     * @return 是否存在
     */
    bool FileExists(const std::string& filePath);

private:
    unzFile zipFile_;
    std::string filePath_;
    
    /**
     * 定位到指定文件
     * @param filePath ZIP 内的文件路径
     * @return 是否成功
     */
    bool LocateFile(const std::string& filePath);

    // Read all bytes from the currently opened entry (unzOpenCurrentFile already called).
    // Returns false on minizip error or if the entry expands beyond a safety cap.
    bool ReadCurrentFileToBytes(std::vector<uint8_t>& outBytes);
};

} // namespace OfficeHelper

