#include "utils/process_runner.hpp"

#include "utils/path_compat.hpp"

#include <chrono>
#include <fstream>
#include <system_error>

#ifdef _WIN32
#include <windows.h>
#endif

namespace OfficeHelper {
namespace {

static void EnsureParentDirBestEffort(const std::filesystem::path& p) {
    try {
        const auto dir = p.parent_path();
        if (!dir.empty()) {
            std::error_code ec;
            std::filesystem::create_directories(dir, ec);
        }
    } catch (...) {
    }
}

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

static std::wstring Utf8OrAcpToWide(const std::string& raw) {
    std::wstring wide;
    // Prefer strict UTF-8, fall back to ACP.
    if (TryMultiByteToWide(CP_UTF8, MB_ERR_INVALID_CHARS, raw, wide)) {
        return wide;
    }
    if (TryMultiByteToWide(CP_ACP, 0, raw, wide)) {
        return wide;
    }
    // Last resort: interpret as ANSI and widen byte-wise.
    wide.assign(raw.begin(), raw.end());
    return wide;
}

static std::wstring QuoteWindowsArg(const std::wstring& arg) {
    if (arg.empty()) {
        return L"\"\"";
    }
    bool needsQuotes = false;
    for (wchar_t c : arg) {
        if (c == L' ' || c == L'\t' || c == L'\n' || c == L'\v' || c == L'"') {
            needsQuotes = true;
            break;
        }
    }
    if (!needsQuotes) {
        return arg;
    }

    std::wstring out;
    out.push_back(L'"');
    size_t backslashes = 0;
    for (wchar_t c : arg) {
        if (c == L'\\') {
            ++backslashes;
            continue;
        }
        if (c == L'"') {
            // Escape all backslashes, then escape the quote.
            out.append(backslashes * 2 + 1, L'\\');
            out.push_back(L'"');
            backslashes = 0;
            continue;
        }
        // Normal char: keep backslashes as-is.
        if (backslashes) {
            out.append(backslashes, L'\\');
            backslashes = 0;
        }
        out.push_back(c);
    }
    // Escape trailing backslashes before the closing quote.
    if (backslashes) {
        out.append(backslashes * 2, L'\\');
    }
    out.push_back(L'"');
    return out;
}

static std::wstring BuildCommandLine(const std::filesystem::path& exe, const std::vector<std::string>& args) {
    std::wstring cmd;
    cmd += QuoteWindowsArg(exe.wstring());
    for (const auto& a : args) {
        cmd.push_back(L' ');
        cmd += QuoteWindowsArg(Utf8OrAcpToWide(a));
    }
    return cmd;
}
#endif

} // namespace

bool RunProcessToFiles(
    const std::filesystem::path& exe_path,
    const std::vector<std::string>& args,
    const std::filesystem::path& work_dir,
    const std::filesystem::path& stdout_file,
    const std::filesystem::path& stderr_file,
    uint32_t timeout_ms,
    ProcessRunResult& out,
    std::string* out_error_message_utf8
) {
    out = ProcessRunResult();
    if (out_error_message_utf8) {
        out_error_message_utf8->clear();
    }

    const auto t0 = std::chrono::steady_clock::now();

    EnsureParentDirBestEffort(stdout_file);
    EnsureParentDirBestEffort(stderr_file);

#ifdef _WIN32
    SECURITY_ATTRIBUTES sa{};
    sa.nLength = sizeof(sa);
    sa.bInheritHandle = TRUE;
    sa.lpSecurityDescriptor = nullptr;

    HANDLE hStdOut = CreateFileW(
        stdout_file.wstring().c_str(),
        GENERIC_WRITE,
        FILE_SHARE_READ | FILE_SHARE_WRITE,
        &sa,
        CREATE_ALWAYS,
        FILE_ATTRIBUTE_NORMAL,
        nullptr
    );
    if (hStdOut == INVALID_HANDLE_VALUE) {
        if (out_error_message_utf8) *out_error_message_utf8 = "failed to open stdout file";
        return false;
    }

    HANDLE hStdErr = CreateFileW(
        stderr_file.wstring().c_str(),
        GENERIC_WRITE,
        FILE_SHARE_READ | FILE_SHARE_WRITE,
        &sa,
        CREATE_ALWAYS,
        FILE_ATTRIBUTE_NORMAL,
        nullptr
    );
    if (hStdErr == INVALID_HANDLE_VALUE) {
        CloseHandle(hStdOut);
        if (out_error_message_utf8) *out_error_message_utf8 = "failed to open stderr file";
        return false;
    }

    HANDLE hStdIn = CreateFileW(
        L"NUL",
        GENERIC_READ,
        FILE_SHARE_READ | FILE_SHARE_WRITE,
        &sa,
        OPEN_EXISTING,
        FILE_ATTRIBUTE_NORMAL,
        nullptr
    );
    if (hStdIn == INVALID_HANDLE_VALUE) {
        // Fallback to inheriting parent's stdin.
        hStdIn = GetStdHandle(STD_INPUT_HANDLE);
    }

    STARTUPINFOW si{};
    si.cb = sizeof(si);
    si.dwFlags = STARTF_USESTDHANDLES;
    si.hStdInput = hStdIn;
    si.hStdOutput = hStdOut;
    si.hStdError = hStdErr;

    PROCESS_INFORMATION pi{};

    const std::filesystem::path exeNative = exe_path;
    std::wstring cmdline = BuildCommandLine(exeNative, args);
    std::vector<wchar_t> cmdBuf(cmdline.begin(), cmdline.end());
    cmdBuf.push_back(L'\0');

    std::wstring workDirW;
    if (!work_dir.empty()) {
        workDirW = work_dir.wstring();
    }

    // If exeNative is not an absolute/qualified path, let CreateProcess search via command line token.
    const std::wstring exeW = exeNative.wstring();
    const bool hasQualifiedExe =
        exeNative.is_absolute() || (!exeNative.parent_path().empty() && exeNative.has_parent_path());
    const wchar_t* appName = hasQualifiedExe ? exeW.c_str() : nullptr;

    BOOL ok = CreateProcessW(
        appName,                             // lpApplicationName
        cmdBuf.data(),                       // lpCommandLine (mutable)
        nullptr,                             // lpProcessAttributes
        nullptr,                             // lpThreadAttributes
        TRUE,                                // bInheritHandles
        CREATE_NO_WINDOW,                    // dwCreationFlags
        nullptr,                             // lpEnvironment
        workDirW.empty() ? nullptr : workDirW.c_str(), // lpCurrentDirectory
        &si,
        &pi
    );

    // Child inherited stdout/err handles; parent can close its copies now.
    CloseHandle(hStdOut);
    CloseHandle(hStdErr);
    if (hStdIn != INVALID_HANDLE_VALUE && hStdIn != GetStdHandle(STD_INPUT_HANDLE)) {
        CloseHandle(hStdIn);
    }

    if (!ok) {
        if (out_error_message_utf8) {
            const DWORD err = GetLastError();
            *out_error_message_utf8 = "CreateProcessW failed: " + std::to_string(static_cast<unsigned long long>(err));
        }
        return false;
    }

    out.started = true;

    DWORD waitMs = timeout_ms == 0 ? INFINITE : timeout_ms;
    DWORD waitRes = WaitForSingleObject(pi.hProcess, waitMs);
    if (waitRes == WAIT_TIMEOUT) {
        out.timed_out = true;
        TerminateProcess(pi.hProcess, 124);
        WaitForSingleObject(pi.hProcess, 5000);
    }

    DWORD exitCode = 0;
    if (GetExitCodeProcess(pi.hProcess, &exitCode)) {
        out.exit_code = static_cast<int>(exitCode);
    } else {
        out.exit_code = -1;
    }

    CloseHandle(pi.hThread);
    CloseHandle(pi.hProcess);

    const auto t1 = std::chrono::steady_clock::now();
    out.duration_ms = static_cast<uint64_t>(
        std::chrono::duration_cast<std::chrono::milliseconds>(t1 - t0).count()
    );
    return true;
#else
    // Non-Windows fallback: best-effort. We still create/truncate the output files.
    // Note: this does not reliably escape arguments on all shells.
    try {
        std::ofstream(stdout_file, std::ios::out | std::ios::trunc).close();
        std::ofstream(stderr_file, std::ios::out | std::ios::trunc).close();
    } catch (...) {
    }

    std::string cmd = exe_path.string();
    for (const auto& a : args) {
        cmd.push_back(' ');
        cmd += a;
    }
    // Redirect.
    cmd += " >\"" + stdout_file.string() + "\" 2>\"" + stderr_file.string() + "\"";

    out.started = true;
    const int rc = std::system(cmd.c_str());
    out.exit_code = rc;

    const auto t1 = std::chrono::steady_clock::now();
    out.duration_ms = static_cast<uint64_t>(
        std::chrono::duration_cast<std::chrono::milliseconds>(t1 - t0).count()
    );
    return true;
#endif
}

} // namespace OfficeHelper
