#pragma once

#include <string>
#include <vector>
#include <cstdint>

namespace OfficeHelper {

/**
 * Base64 编解码工具类
 */
class Base64 {
public:
    /**
     * 解码 Base64 字符串为二进制数据
     * @param encoded Base64 编码的字符串
     * @return 解码后的二进制数据
     */
    static std::vector<uint8_t> Decode(const std::string& encoded);
    
    /**
     * 编码二进制数据为 Base64 字符串
     * @param data 二进制数据
     * @return Base64 编码的字符串
     */
    static std::string Encode(const std::vector<uint8_t>& data);
    
    /**
     * 检查字符串是否为有效的 Base64 编码
     * @param encoded Base64 编码的字符串
     * @return 是否为有效的 Base64 编码
     */
    static bool IsValid(const std::string& encoded);

private:
    static constexpr const char* BASE64_CHARS = 
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    
    static int GetCharIndex(char c);
    static bool IsBase64Char(char c);
};

} // namespace OfficeHelper

