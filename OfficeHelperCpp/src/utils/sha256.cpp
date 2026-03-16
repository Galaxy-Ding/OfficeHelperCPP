#include "utils/sha256.hpp"

#include <array>
#include <sstream>
#include <iomanip>

namespace OfficeHelper {

namespace {

constexpr std::array<uint32_t, 64> K = {
    0x428a2f98u, 0x71374491u, 0xb5c0fbcfu, 0xe9b5dba5u,
    0x3956c25bu, 0x59f111f1u, 0x923f82a4u, 0xab1c5ed5u,
    0xd807aa98u, 0x12835b01u, 0x243185beu, 0x550c7dc3u,
    0x72be5d74u, 0x80deb1feu, 0x9bdc06a7u, 0xc19bf174u,
    0xe49b69c1u, 0xefbe4786u, 0x0fc19dc6u, 0x240ca1ccu,
    0x2de92c6fu, 0x4a7484aau, 0x5cb0a9dcu, 0x76f988dau,
    0x983e5152u, 0xa831c66du, 0xb00327c8u, 0xbf597fc7u,
    0xc6e00bf3u, 0xd5a79147u, 0x06ca6351u, 0x14292967u,
    0x27b70a85u, 0x2e1b2138u, 0x4d2c6dfcu, 0x53380d13u,
    0x650a7354u, 0x766a0abbu, 0x81c2c92eu, 0x92722c85u,
    0xa2bfe8a1u, 0xa81a664bu, 0xc24b8b70u, 0xc76c51a3u,
    0xd192e819u, 0xd6990624u, 0xf40e3585u, 0x106aa070u,
    0x19a4c116u, 0x1e376c08u, 0x2748774cu, 0x34b0bcb5u,
    0x391c0cb3u, 0x4ed8aa4au, 0x5b9cca4fu, 0x682e6ff3u,
    0x748f82eeu, 0x78a5636fu, 0x84c87814u, 0x8cc70208u,
    0x90befffau, 0xa4506cebu, 0xbef9a3f7u, 0xc67178f2u
};

inline uint32_t RotR(uint32_t x, uint32_t n) {
    return (x >> n) | (x << (32u - n));
}

inline uint32_t Ch(uint32_t x, uint32_t y, uint32_t z) {
    return (x & y) ^ (~x & z);
}

inline uint32_t Maj(uint32_t x, uint32_t y, uint32_t z) {
    return (x & y) ^ (x & z) ^ (y & z);
}

inline uint32_t Sigma0(uint32_t x) {
    return RotR(x, 2) ^ RotR(x, 13) ^ RotR(x, 22);
}

inline uint32_t Sigma1(uint32_t x) {
    return RotR(x, 6) ^ RotR(x, 11) ^ RotR(x, 25);
}

inline uint32_t sigma0(uint32_t x) {
    return RotR(x, 7) ^ RotR(x, 18) ^ (x >> 3);
}

inline uint32_t sigma1(uint32_t x) {
    return RotR(x, 17) ^ RotR(x, 19) ^ (x >> 10);
}

std::array<uint8_t, 32> Sha256Digest(const uint8_t* data, size_t len) {
    // Initial hash values (H0..H7)
    uint32_t h0 = 0x6a09e667u;
    uint32_t h1 = 0xbb67ae85u;
    uint32_t h2 = 0x3c6ef372u;
    uint32_t h3 = 0xa54ff53au;
    uint32_t h4 = 0x510e527fu;
    uint32_t h5 = 0x9b05688cu;
    uint32_t h6 = 0x1f83d9abu;
    uint32_t h7 = 0x5be0cd19u;

    // Pre-processing: padding
    const uint64_t bitLen = static_cast<uint64_t>(len) * 8ull;
    const size_t withOne = len + 1;
    size_t padLen = 0;
    if (withOne % 64 <= 56) {
        padLen = 56 - (withOne % 64);
    } else {
        padLen = 56 + (64 - (withOne % 64));
    }
    const size_t totalLen = withOne + padLen + 8;

    // Process message in 512-bit chunks without allocating the whole padded buffer when possible.
    auto readByte = [&](size_t i) -> uint8_t {
        if (i < len) {
            return data[i];
        }
        if (i == len) {
            return 0x80u;
        }
        // Last 8 bytes are big-endian length.
        const size_t lenStart = totalLen - 8;
        if (i >= lenStart) {
            const size_t off = i - lenStart;
            return static_cast<uint8_t>((bitLen >> ((7 - off) * 8)) & 0xFFu);
        }
        return 0x00u;
    };

    std::array<uint32_t, 64> w{};
    for (size_t chunk = 0; chunk < totalLen; chunk += 64) {
        for (size_t i = 0; i < 16; ++i) {
            const size_t base = chunk + i * 4;
            const uint32_t b0 = static_cast<uint32_t>(readByte(base + 0));
            const uint32_t b1 = static_cast<uint32_t>(readByte(base + 1));
            const uint32_t b2 = static_cast<uint32_t>(readByte(base + 2));
            const uint32_t b3 = static_cast<uint32_t>(readByte(base + 3));
            w[i] = (b0 << 24) | (b1 << 16) | (b2 << 8) | b3;
        }
        for (size_t i = 16; i < 64; ++i) {
            w[i] = sigma1(w[i - 2]) + w[i - 7] + sigma0(w[i - 15]) + w[i - 16];
        }

        uint32_t a = h0;
        uint32_t b = h1;
        uint32_t c = h2;
        uint32_t d = h3;
        uint32_t e = h4;
        uint32_t f = h5;
        uint32_t g = h6;
        uint32_t h = h7;

        for (size_t i = 0; i < 64; ++i) {
            const uint32_t t1 = h + Sigma1(e) + Ch(e, f, g) + K[i] + w[i];
            const uint32_t t2 = Sigma0(a) + Maj(a, b, c);
            h = g;
            g = f;
            f = e;
            e = d + t1;
            d = c;
            c = b;
            b = a;
            a = t1 + t2;
        }

        h0 += a;
        h1 += b;
        h2 += c;
        h3 += d;
        h4 += e;
        h5 += f;
        h6 += g;
        h7 += h;
    }

    std::array<uint8_t, 32> out{};
    auto write32 = [&](size_t offset, uint32_t v) {
        out[offset + 0] = static_cast<uint8_t>((v >> 24) & 0xFFu);
        out[offset + 1] = static_cast<uint8_t>((v >> 16) & 0xFFu);
        out[offset + 2] = static_cast<uint8_t>((v >> 8) & 0xFFu);
        out[offset + 3] = static_cast<uint8_t>(v & 0xFFu);
    };
    write32(0, h0);
    write32(4, h1);
    write32(8, h2);
    write32(12, h3);
    write32(16, h4);
    write32(20, h5);
    write32(24, h6);
    write32(28, h7);
    return out;
}

std::string DigestToHex(const std::array<uint8_t, 32>& digest) {
    std::ostringstream oss;
    oss << std::hex << std::nouppercase << std::setfill('0');
    for (const auto b : digest) {
        oss << std::setw(2) << static_cast<int>(b);
    }
    return oss.str();
}

} // namespace

std::string Sha256::HashToHex(const std::vector<uint8_t>& data) {
    return HashToHex(data.data(), data.size());
}

std::string Sha256::HashToHex(const uint8_t* data, size_t len) {
    if (data == nullptr && len != 0) {
        return "";
    }
    const auto digest = Sha256Digest(data ? data : reinterpret_cast<const uint8_t*>(""), len);
    return DigestToHex(digest);
}

} // namespace OfficeHelper

