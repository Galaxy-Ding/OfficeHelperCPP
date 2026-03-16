#include "utils/zip_archive.hpp"
#include "utils/logger.hpp"
#include <minizip/unzip.h>
#include <minizip/ioapi.h>
#ifdef _WIN32
#include <minizip/iowin32.h>
#include <windows.h>
#endif
#include <cstring>
#include <algorithm>
#include <limits>

namespace OfficeHelper {

namespace {
struct UnzCurrentFileCloser {
    unzFile file = nullptr;
    ~UnzCurrentFileCloser() {
        if (file != nullptr) {
            unzCloseCurrentFile(file);
        }
    }
};

constexpr size_t kZipEntryReadChunk = 64 * 1024;
// Safety cap against zip bombs / accidental huge allocations. Office OpenXML parts should be far smaller.
constexpr size_t kMaxZipEntryBytes = 512ull * 1024ull * 1024ull; // 512 MiB
} // namespace

ZipArchive::ZipArchive()
    : zipFile_(nullptr)
    , filePath_() {
}

ZipArchive::ZipArchive(const std::string& filePath)
    : zipFile_(nullptr)
    , filePath_() {
    Open(filePath);
}

ZipArchive::~ZipArchive() {
    if (zipFile_ != nullptr) {
        unzClose(zipFile_);
        zipFile_ = nullptr;
    }
}

ZipArchive::ZipArchive(ZipArchive&& other) noexcept
    : zipFile_(other.zipFile_)
    , filePath_(std::move(other.filePath_)) {
    other.zipFile_ = nullptr;
}

ZipArchive& ZipArchive::operator=(ZipArchive&& other) noexcept {
    if (this != &other) {
        if (zipFile_ != nullptr) {
            unzClose(zipFile_);
        }
        zipFile_ = other.zipFile_;
        filePath_ = std::move(other.filePath_);
        other.zipFile_ = nullptr;
    }
    return *this;
}

bool ZipArchive::Open(const std::string& filePath) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchive", "Open",
        "filePath=" + filePath);

    if (filePath.empty()) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "Open",
            "文件路径为空");
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "Open", "失败");
        return false;
    }

    // 先关闭已有的文件
    if (zipFile_ != nullptr) {
        unzClose(zipFile_);
        zipFile_ = nullptr;
    }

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

    unzFile opened = nullptr;
    if (toWide(CP_UTF8, wpathUtf8)) {
        opened = unzOpen2_64(wpathUtf8.c_str(), &ffunc);
    }
    if (opened == nullptr && toWide(CP_ACP, wpathAcp)) {
        // Fallback: treat the input as ANSI code page (common for Windows argv in non-UTF8 consoles).
        opened = unzOpen2_64(wpathAcp.c_str(), &ffunc);
    }

    zipFile_ = opened;
    #else
    zipFile_ = unzOpen(filePath.c_str());
    #endif
    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "Open",
            "无法打开 ZIP 文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "Open", "失败");
        return false;
    }

    filePath_ = filePath;

    Logger::LogStep(LogLayer::Utils, "ZipArchive", "Open",
        "成功打开 ZIP 文件: " + filePath);
    Logger::LogExit(LogLayer::Utils, "ZipArchive", "Open", "成功");
    return true;
}

bool ZipArchive::LocateFile(const std::string& filePath) {
    if (zipFile_ == nullptr) {
        return false;
    }
    
    // 在 ZIP 文件中定位文件
    // 注意：minizip 使用正斜杠作为路径分隔符
    std::string normalizedPath = filePath;
    std::replace(normalizedPath.begin(), normalizedPath.end(), '\\', '/');
    
    int result = unzLocateFile(zipFile_, normalizedPath.c_str(), 0);
    if (result != UNZ_OK) {
        return false;
    }
    
    result = unzOpenCurrentFile(zipFile_);
    return result == UNZ_OK;
}

bool ZipArchive::ReadCurrentFileToBytes(std::vector<uint8_t>& outBytes) {
    outBytes.clear();
    if (zipFile_ == nullptr) {
        return false;
    }

    std::vector<uint8_t> chunk(kZipEntryReadChunk);
    size_t total = 0;

    while (true) {
        const int n = unzReadCurrentFile(zipFile_, chunk.data(), static_cast<unsigned int>(chunk.size()));
        if (n < 0) {
            outBytes.clear();
            return false;
        }
        if (n == 0) {
            break;
        }

        total += static_cast<size_t>(n);
        if (total > kMaxZipEntryBytes) {
            outBytes.clear();
            return false;
        }

        const size_t oldSize = outBytes.size();
        outBytes.resize(oldSize + static_cast<size_t>(n));
        std::memcpy(outBytes.data() + oldSize, chunk.data(), static_cast<size_t>(n));
    }

    return true;
}

std::string ZipArchive::ReadFile(const std::string& filePath) {
    std::string content;
    if (!TryReadFile(filePath, content)) {
        return "";
    }
    return content;
}

bool ZipArchive::TryReadFile(const std::string& filePath, std::string& outContent) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchive", "ReadFile",
        "filePath=" + filePath);

    outContent.clear();

    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadFile",
            "ZIP 文件未打开");
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadFile", "失败");
        return false;
    }

    if (!LocateFile(filePath)) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadFile",
            "无法定位文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadFile", "失败");
        return false;
    }

    UnzCurrentFileCloser closer{zipFile_};

    // Best-effort preflight: if size is known and beyond our cap, fail early.
    unz_file_info64 fileInfo64 = {};
    if (unzGetCurrentFileInfo64(zipFile_, &fileInfo64, nullptr, 0, nullptr, 0, nullptr, 0) == UNZ_OK) {
        if (static_cast<unsigned long long>(fileInfo64.uncompressed_size) > static_cast<unsigned long long>(kMaxZipEntryBytes)) {
            Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadFile",
                "ZIP entry too large: " + filePath);
            Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadFile", "失败");
            return false;
        }
    }

    std::vector<uint8_t> bytes;
    if (!ReadCurrentFileToBytes(bytes)) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadFile",
            "读取文件失败: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadFile", "失败");
        return false;
    }

    outContent.assign(reinterpret_cast<const char*>(bytes.data()), bytes.size());

    Logger::LogStep(LogLayer::Utils, "ZipArchive", "ReadFile",
        "成功读取文件: " + filePath + ", 大小: " + std::to_string(outContent.size()) + " 字节");
    Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadFile", "成功");

    return true;
}

std::vector<uint8_t> ZipArchive::ReadBinaryFile(const std::string& filePath) {
    std::vector<uint8_t> result;
    if (!TryReadBinaryFile(filePath, result)) {
        return {};
    }
    return result;
}

bool ZipArchive::TryReadBinaryFile(const std::string& filePath, std::vector<uint8_t>& outData) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
        "filePath=" + filePath);

    outData.clear();

    if (zipFile_ == nullptr) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
            "ZIP 文件未打开");
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadBinaryFile", "失败");
        return false;
    }

    if (!LocateFile(filePath)) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
            "无法定位文件: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadBinaryFile", "失败");
        return false;
    }

    UnzCurrentFileCloser closer{zipFile_};

    // Best-effort preflight: if size is known and beyond our cap, fail early.
    unz_file_info64 fileInfo64 = {};
    if (unzGetCurrentFileInfo64(zipFile_, &fileInfo64, nullptr, 0, nullptr, 0, nullptr, 0) == UNZ_OK) {
        if (static_cast<unsigned long long>(fileInfo64.uncompressed_size) > static_cast<unsigned long long>(kMaxZipEntryBytes)) {
            Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
                "ZIP entry too large: " + filePath);
            Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadBinaryFile", "失败");
            return false;
        }
    }

    if (!ReadCurrentFileToBytes(outData)) {
        Logger::LogError(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
            "读取文件失败: " + filePath);
        Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadBinaryFile", "失败");
        return false;
    }

    Logger::LogStep(LogLayer::Utils, "ZipArchive", "ReadBinaryFile",
        "成功读取文件: " + filePath + ", 大小: " + std::to_string(outData.size()) + " 字节");
    Logger::LogExit(LogLayer::Utils, "ZipArchive", "ReadBinaryFile", "成功");

    return true;
}

std::string ZipArchive::ReadRelationship(
    const std::string& sourceFile,
    const std::string& relationshipId
) {
    Logger::LogEnter(LogLayer::Utils, "ZipArchive", "ReadRelationship",
        "sourceFile=" + sourceFile + ", relationshipId=" + relationshipId);
    
    // 构建关系文件路径
    // 例如: ppt/presentation.xml -> ppt/_rels/presentation.xml.rels
    std::string relsPath;
    size_t lastSlash = sourceFile.find_last_of('/');
    if (lastSlash != std::string::npos) {
        std::string dir = sourceFile.substr(0, lastSlash);
        std::string filename = sourceFile.substr(lastSlash + 1);
        relsPath = dir + "/_rels/" + filename + ".rels";
    } else {
        // 根目录文件
        relsPath = "_rels/" + sourceFile + ".rels";
    }
    
    // 读取关系文件
    std::string relsContent = ReadFile(relsPath);
    if (relsContent.empty()) {
        Logger::LogError(
            LogLayer::Utils,
            "ZipArchive",
            "ReadRelationship",
            std::string("Failed to read relationship file: ") + relsPath
        );
        Logger::LogExit(
            LogLayer::Utils,
            "ZipArchive",
            "ReadRelationship",
            "failed"
        );
        return "";
    }
    
    // 解析 XML 查找关系 ID
    // 这里需要 pugixml，但为了解耦，我们先返回关系文件路径
    // 实际解析在调用方进行
    Logger::LogStep(
        LogLayer::Utils,
        "ZipArchive",
        "ReadRelationship",
        std::string("Found relationship file: ") + relsPath
    );
    Logger::LogExit(
        LogLayer::Utils,
        "ZipArchive",
        "ReadRelationship",
        relsPath
    );
    
    return relsPath;
}

std::vector<std::string> ZipArchive::ListFiles() {
    Logger::LogEnter(LogLayer::Utils, "ZipArchive", "ListFiles", "");
    
    std::vector<std::string> files;
    
    if (zipFile_ == nullptr) {
        Logger::LogError(
            LogLayer::Utils,
            "ZipArchive",
            "ListFiles",
            "ZIP file is not open"
        );
        Logger::LogExit(
            LogLayer::Utils,
            "ZipArchive",
            "ListFiles",
            "failed"
        );
        return files;
    }
    
    // 定位到第一个文件
    if (unzGoToFirstFile(zipFile_) != UNZ_OK) {
        Logger::LogError(
            LogLayer::Utils,
            "ZipArchive",
            "ListFiles",
            "Cannot locate first file in zip"
        );
        Logger::LogExit(
            LogLayer::Utils,
            "ZipArchive",
            "ListFiles",
            "failed"
        );
        return files;
    }
    
    // 遍历所有文件
    do {
        unz_file_info64 fileInfo = {};
        if (unzGetCurrentFileInfo64(zipFile_, &fileInfo, nullptr, 0,
                                    nullptr, 0, nullptr, 0) == UNZ_OK) {
            const size_t n = static_cast<size_t>(fileInfo.size_filename);
            std::vector<char> filename(n + 1, '\0');
            if (unzGetCurrentFileInfo64(zipFile_, &fileInfo,
                                        filename.data(), static_cast<uLong>(filename.size()),
                                        nullptr, 0, nullptr, 0) == UNZ_OK) {
                files.push_back(std::string(filename.data()));
            }
        }
    } while (unzGoToNextFile(zipFile_) == UNZ_OK);
    
    Logger::LogStep(
        LogLayer::Utils,
        "ZipArchive",
        "ListFiles",
        std::string("Listed ") + std::to_string(files.size()) + " files"
    );
    Logger::LogExit(
        LogLayer::Utils,
        "ZipArchive",
        "ListFiles",
        "success"
    );
    
    return files;
}

bool ZipArchive::FileExists(const std::string& filePath) {
    if (zipFile_ == nullptr) {
        return false;
    }
    
    std::string normalizedPath = filePath;
    std::replace(normalizedPath.begin(), normalizedPath.end(), '\\', '/');
    
    int result = unzLocateFile(zipFile_, normalizedPath.c_str(), 0);
    return result == UNZ_OK;
}

} // namespace OfficeHelper

