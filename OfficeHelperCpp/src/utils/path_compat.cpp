#include "utils/path_compat.hpp"

#include <system_error>

#ifdef _WIN32
#include <windows.h>
#endif

namespace OfficeHelper {
namespace PathCompat {

#ifdef _WIN32
static bool TryMultiByteToWide(UINT codePage, DWORD flags, const std::string& raw, std::wstring& out) {
    out.clear();
    if (raw.empty()) {
        return true;
    }

    const int required = MultiByteToWideChar(codePage, flags, raw.c_str(), -1, nullptr, 0);
    if (required <= 0) {
        return false;
    }

    out.assign(static_cast<size_t>(required), L'\0');
    const int written = MultiByteToWideChar(codePage, flags, raw.c_str(), -1, &out[0], required);
    if (written <= 0) {
        out.clear();
        return false;
    }

    if (!out.empty() && out.back() == L'\0') {
        out.pop_back();
    }
    return true;
}

static bool TryUtf8StrictToWide(const std::string& raw, std::wstring& out) {
    // Fail fast on invalid UTF-8 so we can fall back to ACP safely.
    return TryMultiByteToWide(CP_UTF8, MB_ERR_INVALID_CHARS, raw, out);
}

static bool TryAcpToWide(const std::string& raw, std::wstring& out) {
    return TryMultiByteToWide(CP_ACP, 0, raw, out);
}

static std::string WideToUtf8(const std::wstring& wide) {
    if (wide.empty()) {
        return {};
    }

    const int required =
        WideCharToMultiByte(CP_UTF8, 0, wide.c_str(), -1, nullptr, 0, nullptr, nullptr);
    if (required <= 0) {
        return {};
    }

    std::string out(static_cast<size_t>(required), '\0');
    const int written =
        WideCharToMultiByte(CP_UTF8, 0, wide.c_str(), -1, &out[0], required, nullptr, nullptr);
    if (written <= 0) {
        return {};
    }

    if (!out.empty() && out.back() == '\0') {
        out.pop_back();
    }
    return out;
}
#endif

std::filesystem::path FromUtf8OrAcp(const std::string& raw) {
    if (raw.empty()) {
        return {};
    }

#ifdef _WIN32
    std::wstring wide;
    if (TryUtf8StrictToWide(raw, wide)) {
        return std::filesystem::path(wide);
    }
    if (TryAcpToWide(raw, wide)) {
        return std::filesystem::path(wide);
    }
    // Last resort: let std::filesystem try its native narrow conversion.
    return std::filesystem::path(raw);
#else
    return std::filesystem::u8path(raw);
#endif
}

std::filesystem::path ForRead(const std::string& raw) {
    if (raw.empty()) {
        return {};
    }

#ifdef _WIN32
    std::error_code ec;

    std::wstring wideUtf8;
    if (TryUtf8StrictToWide(raw, wideUtf8)) {
        const std::filesystem::path pUtf8(wideUtf8);
        ec.clear();
        if (std::filesystem::exists(pUtf8, ec) && !ec) {
            return pUtf8;
        }
    }

    std::wstring wideAcp;
    if (TryAcpToWide(raw, wideAcp)) {
        const std::filesystem::path pAcp(wideAcp);
        ec.clear();
        if (std::filesystem::exists(pAcp, ec) && !ec) {
            return pAcp;
        }
    }

    // Prefer whichever conversion succeeded.
    if (!wideUtf8.empty()) {
        return std::filesystem::path(wideUtf8);
    }
    if (!wideAcp.empty()) {
        return std::filesystem::path(wideAcp);
    }
    return std::filesystem::path(raw);
#else
    return std::filesystem::u8path(raw);
#endif
}

bool Exists(const std::string& raw) {
    const std::filesystem::path p = ForRead(raw);
    if (p.empty()) {
        return false;
    }
    std::error_code ec;
    const bool ok = std::filesystem::exists(p, ec);
    return ok && !ec;
}

std::string ToUtf8String(const std::filesystem::path& p) {
    if (p.empty()) {
        return {};
    }

#ifdef _WIN32
    const std::wstring wide = p.wstring();
    const std::string out = WideToUtf8(wide);
    if (!out.empty()) {
        return out;
    }
    // Last resort: best-effort narrow string.
    return p.string();
#else
    return p.u8string();
#endif
}

std::string NormalizeToUtf8(const std::string& raw) {
    if (raw.empty()) {
        return {};
    }

#ifdef _WIN32
    std::wstring wide;
    if (TryUtf8StrictToWide(raw, wide) || TryAcpToWide(raw, wide)) {
        const std::string out = WideToUtf8(wide);
        if (!out.empty()) {
            return out;
        }
    }
    return raw;
#else
    return raw;
#endif
}

} // namespace PathCompat
} // namespace OfficeHelper

