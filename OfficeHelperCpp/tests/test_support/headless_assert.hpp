#pragma once

// Keep test runs automation-friendly on Windows/MSVC:
// - avoid modal CRT assert dialogs (hangs CI or one-click runners)
// - route assertion reports to stderr

#if defined(_WIN32)
#include <windows.h>
#endif

#if defined(_MSC_VER)
#include <crtdbg.h>
#endif

namespace OfficeHelperTestSupport {

inline void ConfigureHeadlessAssertBehavior() {
#if defined(_WIN32)
    ::SetErrorMode(SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX | SEM_NOOPENFILEERRORBOX);
#endif
#if defined(_MSC_VER) && defined(_DEBUG)
    _CrtSetReportMode(_CRT_ASSERT, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ASSERT, _CRTDBG_FILE_STDERR);
    _CrtSetReportMode(_CRT_ERROR, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ERROR, _CRTDBG_FILE_STDERR);
    _CrtSetReportMode(_CRT_WARN, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_WARN, _CRTDBG_FILE_STDERR);
#endif
}

} // namespace OfficeHelperTestSupport

