#include "utils/error_handler.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include <sstream>
#include <filesystem>

namespace OfficeHelper {

std::string ErrorInfo::ToString() const {
    std::ostringstream oss;
    oss << "ErrorType: " << static_cast<int>(type);
    if (!message.empty()) {
        oss << ", Message: " << message;
    }
    if (!details.empty()) {
        oss << ", Details: " << details;
    }
    if (code != 0) {
        oss << ", Code: 0x" << std::hex << code;
    }
    return oss.str();
}

ErrorInfo ErrorHandler::CreateError(ErrorType type, const std::string& message) {
    ErrorInfo error(type, message);
    Logger::Error("Error: " + message);
    return error;
}

ErrorInfo ErrorHandler::CreateError(ErrorType type, const std::string& message, int code) {
    ErrorInfo error(type, message, code);
    Logger::Error("Error: " + message + " (Code: 0x" + std::to_string(code) + ")");
    return error;
}

ErrorInfo ErrorHandler::CreateError(ErrorType type, const std::string& message, 
                                   const std::string& details) {
    ErrorInfo error(type, message);
    error.details = details;
    Logger::Error("Error: " + message + " - " + details);
    return error;
}

ErrorInfo ErrorHandler::FromException(const std::exception& ex) {
    ErrorInfo error(ErrorType::Unknown, ex.what());
    Logger::Error("Exception: " + std::string(ex.what()));
    return error;
}

ErrorInfo ErrorHandler::FromCOMError(int hresult, const std::string& context) {
    std::string message = "COM Error";
    if (!context.empty()) {
        message += " in " + context;
    }
    ErrorInfo error(ErrorType::COMError, message, hresult);
    
    std::ostringstream oss;
    oss << "COM Error (HRESULT: 0x" << std::hex << hresult << ")";
    if (!context.empty()) {
        oss << " in " << context;
    }
    Logger::Error(oss.str());
    
    return error;
}

ErrorInfo ErrorHandler::ValidateFilePath(const std::string& filePath) {
    if (filePath.empty()) {
        return CreateError(ErrorType::InvalidArgument, "文件路径不能为空");
    }
    
    const std::filesystem::path p = PathCompat::ForRead(filePath);
    std::error_code ec;
    if (!std::filesystem::exists(p, ec) || ec) {
        return CreateError(ErrorType::FileNotFound, "文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
    }
    
    ec.clear();
    if (!std::filesystem::is_regular_file(p, ec) || ec) {
        return CreateError(ErrorType::InvalidArgument, "路径不是文件: " + PathCompat::NormalizeToUtf8(filePath));
    }
    
    return ErrorInfo(); // 无错误
}

ErrorInfo ErrorHandler::ValidateJsonData(const std::string& jsonData) {
    if (jsonData.empty()) {
        return CreateError(ErrorType::InvalidArgument, "JSON 数据不能为空");
    }
    
    // 基本验证：检查是否以 { 或 [ 开头
    if (jsonData[0] != '{' && jsonData[0] != '[') {
        return CreateError(ErrorType::ParseError, "无效的 JSON 格式");
    }
    
    return ErrorInfo(); // 无错误
}

std::string ErrorHandler::FormatError(const ErrorInfo& error) {
    if (!error.IsError()) {
        return "Success";
    }
    
    std::ostringstream oss;
    oss << "[" << static_cast<int>(error.type) << "] " << error.message;
    if (!error.details.empty()) {
        oss << " - " << error.details;
    }
    if (error.code != 0) {
        oss << " (Code: 0x" << std::hex << error.code << ")";
    }
    return oss.str();
}

std::string ErrorHandler::FormatErrorJson(const ErrorInfo& error) {
    std::ostringstream oss;
    oss << "{\"error\":true";
    oss << ",\"type\":" << static_cast<int>(error.type);
    oss << ",\"message\":\"" << error.message << "\"";
    if (!error.details.empty()) {
        oss << ",\"details\":\"" << error.details << "\"";
    }
    if (error.code != 0) {
        oss << ",\"code\":" << std::dec << error.code;
    }
    oss << "}";
    return oss.str();
}

} // namespace OfficeHelper

