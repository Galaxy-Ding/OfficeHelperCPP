#include "utils/base64.hpp"
#include <algorithm>
#include <stdexcept>
#include <cstdint>

namespace OfficeHelper {

std::vector<uint8_t> Base64::Decode(const std::string& encoded) {
    std::vector<uint8_t> result;
    
    if (encoded.empty()) {
        return result;
    }
    
    // 移除空白字符
    std::string clean;
    for (char c : encoded) {
        if (!std::isspace(static_cast<unsigned char>(c))) {
            clean += c;
        }
    }
    
    if (clean.empty()) {
        return result;
    }
    
    // 计算填充字符数量
    size_t padding = 0;
    if (clean.length() > 0 && clean[clean.length() - 1] == '=') {
        padding++;
    }
    if (clean.length() > 1 && clean[clean.length() - 2] == '=') {
        padding++;
    }
    
    // 解码
    result.reserve((clean.length() * 3) / 4);
    
    for (size_t i = 0; i < clean.length(); i += 4) {
        // 获取4个字符的索引
        int indices[4] = {0, 0, 0, 0};
        int count = 0;
        
        for (int j = 0; j < 4 && (i + j) < clean.length(); j++) {
            char c = clean[i + j];
            if (c == '=') {
                indices[j] = 0;
            } else {
                indices[j] = GetCharIndex(c);
                if (indices[j] < 0) {
                    // 无效字符，跳过
                    continue;
                }
            }
            count++;
        }
        
        if (count < 2) {
            break; // 至少需要2个字符
        }
        
        // 将4个6位值组合成3个8位值
        uint32_t combined = (indices[0] << 18) | (indices[1] << 12);
        
        if (count >= 3) {
            combined |= (indices[2] << 6);
        }
        if (count >= 4) {
            combined |= indices[3];
        }
        
        // 提取字节
        result.push_back(static_cast<uint8_t>((combined >> 16) & 0xFF));
        
        if (count >= 3 && (i + 2) < clean.length() && clean[i + 2] != '=') {
            result.push_back(static_cast<uint8_t>((combined >> 8) & 0xFF));
        }
        
        if (count >= 4 && (i + 3) < clean.length() && clean[i + 3] != '=') {
            result.push_back(static_cast<uint8_t>(combined & 0xFF));
        }
    }
    
    return result;
}

std::string Base64::Encode(const std::vector<uint8_t>& data) {
    std::string result;
    
    if (data.empty()) {
        return result;
    }
    
    result.reserve(((data.size() + 2) / 3) * 4);
    
    for (size_t i = 0; i < data.size(); i += 3) {
        uint32_t combined = 0;
        int count = 0;
        
        for (int j = 0; j < 3 && (i + j) < data.size(); j++) {
            combined |= (static_cast<uint32_t>(data[i + j]) << (16 - j * 8));
            count++;
        }
        
        // 提取4个6位值
        result += BASE64_CHARS[(combined >> 18) & 0x3F];
        result += BASE64_CHARS[(combined >> 12) & 0x3F];
        
        if (count >= 2) {
            result += BASE64_CHARS[(combined >> 6) & 0x3F];
        } else {
            result += '=';
        }
        
        if (count >= 3) {
            result += BASE64_CHARS[combined & 0x3F];
        } else {
            result += '=';
        }
    }
    
    return result;
}

bool Base64::IsValid(const std::string& encoded) {
    if (encoded.empty()) {
        // Empty string is a valid Base64 encoding of empty bytes.
        return true;
    }
    
    // 检查是否只包含有效的 Base64 字符
    for (char c : encoded) {
        if (std::isspace(static_cast<unsigned char>(c))) {
            continue; // 允许空白字符
        }
        if (!IsBase64Char(c)) {
            return false;
        }
    }
    
    // 检查长度（必须是4的倍数，或考虑填充）
    std::string clean;
    for (char c : encoded) {
        if (!std::isspace(static_cast<unsigned char>(c))) {
            clean += c;
        }
    }
    
    if (clean.length() % 4 != 0) {
        return false;
    }
    
    return true;
}

int Base64::GetCharIndex(char c) {
    if (c >= 'A' && c <= 'Z') {
        return c - 'A';
    } else if (c >= 'a' && c <= 'z') {
        return c - 'a' + 26;
    } else if (c >= '0' && c <= '9') {
        return c - '0' + 52;
    } else if (c == '+') {
        return 62;
    } else if (c == '/') {
        return 63;
    } else if (c == '=') {
        return 0; // 填充字符
    }
    return -1; // 无效字符
}

bool Base64::IsBase64Char(char c) {
    return (c >= 'A' && c <= 'Z') ||
           (c >= 'a' && c <= 'z') ||
           (c >= '0' && c <= '9') ||
           (c == '+') ||
           (c == '/') ||
           (c == '=');
}

} // namespace OfficeHelper

