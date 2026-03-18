#pragma once

#include <cstdint>
#include <filesystem>
#include <string>
#include <vector>

namespace OfficeHelper {

struct ProcessRunResult {
    bool started = false;
    bool timed_out = false;
    int exit_code = -1;
    uint64_t duration_ms = 0;
};

// Run a process and redirect stdout/stderr to files (create/truncate).
// - exe_path: full path to executable (or resolvable name on PATH, platform-dependent).
// - args: arguments excluding argv[0].
// - work_dir: working directory (best-effort; may be ignored on some platforms).
// - timeout_ms: if 0, wait indefinitely.
//
// Returns true if the process was started (even if it later fails with non-zero exit code).
// Use out.exit_code/out.timed_out to decide success/failure semantics.
bool RunProcessToFiles(
    const std::filesystem::path& exe_path,
    const std::vector<std::string>& args,
    const std::filesystem::path& work_dir,
    const std::filesystem::path& stdout_file,
    const std::filesystem::path& stderr_file,
    uint32_t timeout_ms,
    ProcessRunResult& out,
    std::string* out_error_message_utf8 = nullptr
);

} // namespace OfficeHelper
