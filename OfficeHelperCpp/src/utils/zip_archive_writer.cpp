#include "utils/zip_archive_writer.hpp"
#include "utils/zip_archive.hpp"
#include "utils/logger.hpp"
#include <minizip/zip.h>
#include <minizip/ioapi.h>
#ifdef _WIN32
#include <minizip/iowin32.h>
#include <windows.h>
#endif
#include <algorithm>
#include <cstring>
#include <limits>

namespace OfficeHelper {

ZipArchiveWriter::ZipArchiveWriter()
    : zipFile_(nullptr)
    , filePath_() {
}

ZipArchiveWriter::~ZipArchiveWriter() {
    Close();
}

ZipArchiveWriter::ZipArchiveWriter(ZipArchiveWriter&& other) noexcept
    : zipFile_(other.zipFile_)
    , filePath_(std::move(other.filePath_)) {
    other.zipFile_ = nullptr;
}

ZipArchiveWriter& ZipArchiveWriter::operator=(ZipArchiveWriter&& other) noexcept {
    if (this != &other) {
        Close();
        zipFile_ = other.zipFile_;
        filePath_ = std::move(other.filePath_);
        other.zipFile_ = nullptr;
    }
    return *this;
}

bool ZipArchiveWriter::Create(const std::string& filePath) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "Create",
        "filePath=" + filePath);

    if (filePath.empty()) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "Create",
            "文件路径为空");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "Create", "失败");
        return false;
    }

    // 先关闭已有的文件
    if (zipFile_ != nullptr) {
        Close();
    }

    // 创建新的 ZIP 文件
    #ifdef _WIN32
    // Use Win32 wide-path IO to support non-ASCII file paths on Windows.
    zlib_filefunc64_def ffunc;
    fill_win32_filefunc64W(&ffunc);

    auto toWide = [&](UINT codePage, std::wstring& out) -> bool {
        out.clear();
        const DWORD flags = (codePage == CP_UTF8) ? MB_ERR_INVALID_CHARS : 0;
        const int required = MultiByteToWideChar(codePage, flags, filePath.c_str(), -1, nullptr, 0);
        if (required <= 0) {
            return false;
        }
        out.assign(static_cast<size_t>(required), L'\0');
        MultiByteToWideChar(codePage, flags, filePath.c_str(), -1, &out[0], required);
        if (!out.empty() && out.back() == L'\0') {
            out.pop_back();
        }
        return !out.empty();
    };

    std::wstring wpathUtf8;
    std::wstring wpathAcp;

    zipFile_ = nullptr;
    if (toWide(CP_UTF8, wpathUtf8)) {
        zipFile_ = zipOpen2_64(wpathUtf8.c_str(), APPEND_STATUS_CREATE, nullptr, &ffunc);
    }
    if (zipFile_ == nullptr && toWide(CP_ACP, wpathAcp)) {
        // Fallback: treat the input as ANSI code page (common for Windows argv in non-UTF8 consoles).
        zipFile_ = zipOpen2_64(wpathAcp.c_str(), APPEND_STATUS_CREATE, nullptr, &ffunc);
    }
    #else
    zipFile_ = zipOpen(filePath.c_str(), APPEND_STATUS_CREATE);
    #endif
    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "Create",
            "无法创建 ZIP 文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "Create", "失败");
        return false;
    }

    filePath_ = filePath;

    Logger::LogStep(LogLayer::Utils, "ZipArchiveWriter", "Create",
        "成功创建 ZIP 文件: " + filePath);
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "Create", "成功");
    return true;
}

bool ZipArchiveWriter::OpenForAppend(const std::string& filePath) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend",
        "filePath=" + filePath);

    if (filePath.empty()) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend",
            "文件路径为空");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend", "失败");
        return false;
    }

    // 先关闭已有的文件
    if (zipFile_ != nullptr) {
        Close();
    }

    // 打开现有 ZIP 文件用于追加
    #ifdef _WIN32
    // Use Win32 wide-path IO to support non-ASCII file paths on Windows.
    zlib_filefunc64_def ffunc;
    fill_win32_filefunc64W(&ffunc);

    auto toWide = [&](UINT codePage, std::wstring& out) -> bool {
        out.clear();
        const DWORD flags = (codePage == CP_UTF8) ? MB_ERR_INVALID_CHARS : 0;
        const int required = MultiByteToWideChar(codePage, flags, filePath.c_str(), -1, nullptr, 0);
        if (required <= 0) {
            return false;
        }
        out.assign(static_cast<size_t>(required), L'\0');
        MultiByteToWideChar(codePage, flags, filePath.c_str(), -1, &out[0], required);
        if (!out.empty() && out.back() == L'\0') {
            out.pop_back();
        }
        return !out.empty();
    };

    std::wstring wpathUtf8;
    std::wstring wpathAcp;

    zipFile_ = nullptr;
    if (toWide(CP_UTF8, wpathUtf8)) {
        zipFile_ = zipOpen2_64(wpathUtf8.c_str(), APPEND_STATUS_ADDINZIP, nullptr, &ffunc);
    }
    if (zipFile_ == nullptr && toWide(CP_ACP, wpathAcp)) {
        // Fallback: treat the input as ANSI code page (common for Windows argv in non-UTF8 consoles).
        zipFile_ = zipOpen2_64(wpathAcp.c_str(), APPEND_STATUS_ADDINZIP, nullptr, &ffunc);
    }
    #else
    zipFile_ = zipOpen(filePath.c_str(), APPEND_STATUS_ADDINZIP);
    #endif
    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend",
            "无法打开 ZIP 文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend", "失败");
        return false;
    }

    filePath_ = filePath;

    Logger::LogStep(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend",
        "成功打开 ZIP 文件: " + filePath);
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "OpenForAppend", "成功");
    return true;
}

std::string ZipArchiveWriter::NormalizePath(const std::string& filePath) const {
    std::string normalized = filePath;
    std::replace(normalized.begin(), normalized.end(), '\\', '/');
    return normalized;
}

bool ZipArchiveWriter::WriteFile(const std::string& filePath, const std::string& content) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
        "filePath=" + filePath + ", size=" + std::to_string(content.size()));

    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
            "ZIP 文件未打开");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteFile", "失败");
        return false;
    }

    std::string normalizedPath = NormalizePath(filePath);

    // 打开 ZIP 中的新文件
    zip_fileinfo zipInfo = {};
    int result = zipOpenNewFileInZip(zipFile_,
        normalizedPath.c_str(),
        &zipInfo,
        nullptr, 0,  // 无额外本地字段
        nullptr, 0,  // 无额外全局字段
        nullptr,     // 无注释
        Z_DEFLATED,  // 压缩方法：deflate
        Z_DEFAULT_COMPRESSION);  // 默认压缩级别

    if (result != ZIP_OK) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
            "无法在 ZIP 中创建文件: " + normalizedPath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteFile", "失败");
        return false;
    }

    // 写入文件内容
    if (!content.empty()) {
        const char* p = content.data();
        size_t remaining = content.size();
        while (remaining > 0) {
            // Avoid Windows headers' max macro expansion (NOMINMAX is not guaranteed across TU boundaries).
            const size_t chunk = (std::min)(
                remaining,
                static_cast<size_t>((std::numeric_limits<unsigned int>::max)())
            );
            result = zipWriteInFileInZip(zipFile_, p, static_cast<unsigned int>(chunk));
            if (result != ZIP_OK) {
                zipCloseFileInZip(zipFile_);
                Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
                    "写入文件内容失败: " + normalizedPath);
                Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteFile", "失败");
                return false;
            }
            p += chunk;
            remaining -= chunk;
        }
    }

    // 关闭 ZIP 中的文件
    result = zipCloseFileInZip(zipFile_);
    if (result != ZIP_OK) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
            "关闭 ZIP 文件失败: " + normalizedPath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteFile", "失败");
        return false;
    }

    Logger::LogStep(LogLayer::Utils, "ZipArchiveWriter", "WriteFile",
        "成功写入文件: " + normalizedPath + ", 大小: " + std::to_string(content.size()) + " 字节");
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteFile", "成功");
    return true;
}

bool ZipArchiveWriter::WriteBinaryFile(const std::string& filePath, const std::vector<uint8_t>& data) {
    if (data.empty()) {
        return WriteBinaryFile(filePath, nullptr, 0);
    }
    return WriteBinaryFile(filePath, data.data(), data.size());
}

bool ZipArchiveWriter::WriteBinaryFile(const std::string& filePath, const void* data, size_t size) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
        "filePath=" + filePath + ", size=" + std::to_string(size));

    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
            "ZIP 文件未打开");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile", "失败");
        return false;
    }

    std::string normalizedPath = NormalizePath(filePath);

    // 打开 ZIP 中的新文件
    zip_fileinfo zipInfo = {};
    int result = zipOpenNewFileInZip(zipFile_,
        normalizedPath.c_str(),
        &zipInfo,
        nullptr, 0,  // 无额外本地字段
        nullptr, 0,  // 无额外全局字段
        nullptr,     // 无注释
        Z_DEFLATED,  // 压缩方法：deflate
        Z_DEFAULT_COMPRESSION);  // 默认压缩级别

    if (result != ZIP_OK) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
            "无法在 ZIP 中创建文件: " + normalizedPath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile", "失败");
        return false;
    }

    // 写入文件内容
    if (data != nullptr && size > 0) {
        const uint8_t* p = static_cast<const uint8_t*>(data);
        size_t remaining = size;
        while (remaining > 0) {
            // Avoid Windows headers' max macro expansion (NOMINMAX is not guaranteed across TU boundaries).
            const size_t chunk = (std::min)(
                remaining,
                static_cast<size_t>((std::numeric_limits<unsigned int>::max)())
            );
            result = zipWriteInFileInZip(zipFile_, p, static_cast<unsigned int>(chunk));
            if (result != ZIP_OK) {
                zipCloseFileInZip(zipFile_);
                Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
                    "写入文件内容失败: " + normalizedPath);
                Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile", "失败");
                return false;
            }
            p += chunk;
            remaining -= chunk;
        }
    }

    // 关闭 ZIP 中的文件
    result = zipCloseFileInZip(zipFile_);
    if (result != ZIP_OK) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
            "关闭 ZIP 文件失败: " + normalizedPath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile", "失败");
        return false;
    }

    Logger::LogStep(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile",
        "成功写入文件: " + normalizedPath + ", 大小: " + std::to_string(size) + " 字节");
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "WriteBinaryFile", "成功");
    return true;
}

bool ZipArchiveWriter::CopyFileFromArchive(ZipArchive& sourceZip, const std::string& filePath) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive",
        "filePath=" + filePath);

    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive",
            "ZIP 文件未打开");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive", "失败");
        return false;
    }

    // 从源 ZIP 读取文件
    std::vector<uint8_t> data;
    if (!sourceZip.TryReadBinaryFile(filePath, data)) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive",
            "无法从源 ZIP 读取文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive", "失败");
        return false;
    }

    // 写入到当前 ZIP
    bool result = WriteBinaryFile(filePath, data);
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "CopyFileFromArchive",
        result ? "成功" : "失败");
    return result;
}

bool ZipArchiveWriter::Close() {
    if (zipFile_ == nullptr) {
        return true;  // 已经关闭
    }

    Logger::LogEnter(LogLayer::Utils, "ZipArchiveWriter", "Close", "");

    int result = zipClose(zipFile_, nullptr);
    zipFile_ = nullptr;

    if (result != ZIP_OK) {
        Logger::LogError(LogLayer::Utils, "ZipArchiveWriter", "Close",
            "关闭 ZIP 文件失败");
        Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "Close", "失败");
        return false;
    }

    Logger::LogStep(LogLayer::Utils, "ZipArchiveWriter", "Close",
        "成功关闭 ZIP 文件: " + filePath_);
    Logger::LogExit(LogLayer::Utils, "ZipArchiveWriter", "Close", "成功");
    filePath_.clear();
    return true;
}

} // namespace OfficeHelper

