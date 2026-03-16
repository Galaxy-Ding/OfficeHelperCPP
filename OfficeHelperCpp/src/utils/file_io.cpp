#include "utils/file_io.hpp"
#include "utils/path_compat.hpp"

#include <filesystem>
#include <fstream>

namespace OfficeHelper {

bool FileIO::ReadAllBytes(const std::string& filePath, std::vector<uint8_t>& outBytes) {
    outBytes.clear();

    if (filePath.empty()) {
        return false;
    }

    const std::filesystem::path path = PathCompat::ForRead(filePath);

    std::error_code ec;
    if (!std::filesystem::exists(path, ec) || ec) {
        return false;
    }

    std::ifstream ifs(path, std::ios::in | std::ios::binary);
    if (!ifs.is_open()) {
        return false;
    }

    ifs.seekg(0, std::ios::end);
    const std::streamoff size = ifs.tellg();
    if (size < 0) {
        return false;
    }
    ifs.seekg(0, std::ios::beg);

    outBytes.resize(static_cast<size_t>(size));
    if (size == 0) {
        return true;
    }

    ifs.read(reinterpret_cast<char*>(outBytes.data()), size);
    return ifs.good() || ifs.eof();
}

bool FileIO::WriteAllBytes(const std::string& filePath, const std::vector<uint8_t>& bytes) {
    if (filePath.empty()) {
        return false;
    }

    const std::filesystem::path path = PathCompat::FromUtf8OrAcp(filePath);

    try {
        const auto dir = path.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }
    } catch (...) {
        return false;
    }

    std::ofstream ofs(path, std::ios::out | std::ios::binary | std::ios::trunc);
    if (!ofs.is_open()) {
        return false;
    }

    if (!bytes.empty()) {
        ofs.write(reinterpret_cast<const char*>(bytes.data()), static_cast<std::streamsize>(bytes.size()));
        if (!ofs.good()) {
            return false;
        }
    }

    return true;
}

} // namespace OfficeHelper
