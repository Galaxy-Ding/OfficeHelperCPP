#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace OfficeHelper {

// Minimal SHA-256 implementation used for part-level L1 verification and content-addressing.
// Output is lowercase hex (64 chars).
class Sha256 {
public:
    static std::string HashToHex(const std::vector<uint8_t>& data);
    static std::string HashToHex(const uint8_t* data, size_t len);
};

} // namespace OfficeHelper

