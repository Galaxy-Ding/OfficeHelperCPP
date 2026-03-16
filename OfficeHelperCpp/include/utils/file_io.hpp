#pragma once

#include <cstdint>
#include <string>
#include <vector>

namespace OfficeHelper {

/**
 * 文件 IO 工具：以二进制方式读写整个文件。
 *
 * 说明：
 * - DOCX/PPTX/XLSX 都是 ZIP 包，本工具用于无损读写原始字节流（用于 round-trip）。
 * - 失败时返回 false，不抛异常（调用方负责日志与错误处理）。
 */
class FileIO {
public:
    static bool ReadAllBytes(const std::string& filePath, std::vector<uint8_t>& outBytes);
    static bool WriteAllBytes(const std::string& filePath, const std::vector<uint8_t>& bytes);
};

} // namespace OfficeHelper

