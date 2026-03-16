#pragma once

#include <string>
#include <exception>
#include <stdexcept>

namespace OfficeHelper {

/**
 * 错误类型枚举
 */
enum class ErrorType {
    None,               // 无错误
    InvalidArgument,    // 无效参数
    FileNotFound,       // 文件未找到
    FileAccess,         // 文件访问错误
    ParseError,         // 解析错误
    COMError,           // COM 错误
    MemoryError,        // 内存错误
    Unknown             // 未知错误
};

/**
 * 错误信息结构
 */
struct ErrorInfo {
    ErrorType type;
    std::string message;
    std::string details;
    int code;  // 错误代码（如 HRESULT）
    
    ErrorInfo() : type(ErrorType::None), code(0) {}
    ErrorInfo(ErrorType t, const std::string& msg) 
        : type(t), message(msg), code(0) {}
    ErrorInfo(ErrorType t, const std::string& msg, int c) 
        : type(t), message(msg), code(c) {}
    
    bool IsError() const { return type != ErrorType::None; }
    std::string ToString() const;
};

/**
 * 统一错误处理类
 */
class ErrorHandler {
public:
    /**
     * 创建错误信息
     */
    static ErrorInfo CreateError(ErrorType type, const std::string& message);
    static ErrorInfo CreateError(ErrorType type, const std::string& message, int code);
    static ErrorInfo CreateError(ErrorType type, const std::string& message, 
                                 const std::string& details);
    
    /**
     * 从异常创建错误信息
     */
    static ErrorInfo FromException(const std::exception& ex);
    static ErrorInfo FromCOMError(int hresult, const std::string& context = "");
    
    /**
     * 验证文件路径
     */
    static ErrorInfo ValidateFilePath(const std::string& filePath);
    
    /**
     * 验证 JSON 数据
     */
    static ErrorInfo ValidateJsonData(const std::string& jsonData);
    
    /**
     * 格式化错误信息为字符串
     */
    static std::string FormatError(const ErrorInfo& error);
    
    /**
     * 格式化错误信息为 JSON
     */
    static std::string FormatErrorJson(const ErrorInfo& error);
};

} // namespace OfficeHelper

