#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"
#include "test_support/headless_assert.hpp"
#include <cassert>
#include <iostream>
#include <filesystem>
#include <chrono>

using namespace OfficeHelper;

static void TestZipArchiveOpen() {
    std::cout << "Testing ZipArchive::Open..." << std::endl;
    
    // 注意：这个测试需要实际的 ZIP 文件
    // 在实际测试中，应该使用测试数据文件
    
    // 测试打开不存在的文件
    ZipArchive archive;
    bool opened = archive.Open("nonexistent.zip");
    assert(!opened);
    
    std::cout << "  ✓ ZipArchive::Open passed (negative test)" << std::endl;
}

static void TestZipArchiveFileExists() {
    std::cout << "Testing ZipArchive::FileExists..." << std::endl;
    
    ZipArchive archive;
    
    // 未打开的文件，任何文件都不存在
    assert(!archive.FileExists("any_file.txt"));
    
    std::cout << "  ✓ ZipArchive::FileExists passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
static std::filesystem::path MakeTempZipPath(const char* stem) {
    const auto now = std::chrono::steady_clock::now().time_since_epoch().count();
    std::filesystem::path p = std::filesystem::temp_directory_path();
    p /= (std::string(stem) + "_" + std::to_string(static_cast<long long>(now)) + ".zip");
    return p;
}

static void TestZipArchiveReadWriteRoundtrip() {
    std::cout << "Testing ZipArchive read/write roundtrip..." << std::endl;

    const std::filesystem::path zipPath = MakeTempZipPath("officehelper_zip_roundtrip");
    std::error_code ec;
    std::filesystem::remove(zipPath, ec);

    ZipArchiveWriter writer;
    assert(writer.Create(zipPath.string()));
    assert(writer.WriteFile("a.txt", "hello"));
    assert(writer.WriteBinaryFile("empty.bin", std::vector<uint8_t>{}));
    assert(writer.Close());

    ZipArchive archive;
    assert(archive.Open(zipPath.string()));

    std::string text;
    assert(archive.TryReadFile("a.txt", text));
    assert(text == "hello");

    std::vector<uint8_t> empty;
    assert(archive.TryReadBinaryFile("empty.bin", empty));
    assert(empty.empty());

    std::filesystem::remove(zipPath, ec);

    std::cout << "  OK: ZipArchive read/write roundtrip" << std::endl;
}

static void TestZipArchiveCopyEmptyFile() {
    std::cout << "Testing ZipArchiveWriter::CopyFileFromArchive with empty file..." << std::endl;

    const std::filesystem::path srcZipPath = MakeTempZipPath("officehelper_zip_src");
    const std::filesystem::path dstZipPath = MakeTempZipPath("officehelper_zip_dst");

    std::error_code ec;
    std::filesystem::remove(srcZipPath, ec);
    std::filesystem::remove(dstZipPath, ec);

    {
        ZipArchiveWriter writer;
        assert(writer.Create(srcZipPath.string()));
        assert(writer.WriteFile("a.txt", "hello"));
        assert(writer.WriteBinaryFile("empty.bin", std::vector<uint8_t>{}));
        assert(writer.Close());
    }

    ZipArchive src(srcZipPath.string());
    assert(src.IsValid());

    ZipArchiveWriter dstWriter;
    assert(dstWriter.Create(dstZipPath.string()));
    assert(dstWriter.CopyFileFromArchive(src, "empty.bin"));
    assert(dstWriter.CopyFileFromArchive(src, "a.txt"));
    assert(dstWriter.Close());

    ZipArchive dst(dstZipPath.string());
    assert(dst.IsValid());

    std::vector<uint8_t> empty;
    assert(dst.TryReadBinaryFile("empty.bin", empty));
    assert(empty.empty());

    std::string text;
    assert(dst.TryReadFile("a.txt", text));
    assert(text == "hello");

    std::filesystem::remove(srcZipPath, ec);
    std::filesystem::remove(dstZipPath, ec);

    std::cout << "  OK: CopyFileFromArchive handles empty file" << std::endl;
}

#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== ZipArchive Unit Tests ===" << std::endl;
    std::cout << "Note: Some tests create temporary ZIP files on disk" << std::endl;
    
    try {
        TestZipArchiveOpen();
        TestZipArchiveFileExists();
        TestZipArchiveReadWriteRoundtrip();
        TestZipArchiveCopyEmptyFile();
        
        std::cout << "\n=== All ZipArchive tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

