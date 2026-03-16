#pragma once

#include <filesystem>
#include <string>

namespace OfficeHelper {

// Windows path encoding is tricky: external callers may provide UTF-8 strings (preferred) or
// legacy ANSI code page strings (common when coming from argv in non-UTF8 consoles).
// This module provides consistent best-effort conversions so public APIs can accept Chinese paths.
namespace PathCompat {

// Convert an input path string (UTF-8 preferred, ACP fallback on Windows) to filesystem::path.
// UTF-8 decoding is strict on Windows: if the byte sequence is not valid UTF-8, we fall back to ACP.
std::filesystem::path FromUtf8OrAcp(const std::string& raw);

// For reading, prefer a decoded path that actually exists on disk (try UTF-8 first, then ACP).
std::filesystem::path ForRead(const std::string& raw);

// Check for path existence with UTF-8/ACP compatibility.
bool Exists(const std::string& raw);

// Convert a filesystem::path to a UTF-8 string (best-effort, never throws).
std::string ToUtf8String(const std::filesystem::path& p);

// Normalize an incoming path string (UTF-8 preferred, ACP fallback on Windows) into UTF-8 so that
// JSON payloads and logs remain valid UTF-8 even when callers pass ACP-encoded strings.
std::string NormalizeToUtf8(const std::string& raw);

} // namespace PathCompat

} // namespace OfficeHelper

