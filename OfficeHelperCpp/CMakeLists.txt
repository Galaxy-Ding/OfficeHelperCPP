cmake_minimum_required(VERSION 3.15)
project(OfficeHelperCpp VERSION 2.0.0 LANGUAGES CXX)

# C++ 鏍囧噯
set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

# 缂栬瘧閫夐」锛圡SVC锛?
if(MSVC)
	    # Ensure MSVC treats source files as UTF-8 (fixes C4819/C4566 and raw-string tokenization issues)
	    add_compile_options(/utf-8)

    # /FS 鍏佽澶氫釜缂栬瘧鍣ㄨ繘绋嬪悓鏃跺啓鍏ュ悓涓€涓?PDB 鏂囦欢锛堝苟琛岀紪璇戝繀闇€锛?    add_compile_options(/W4 /EHsc /FS /utf-8 /wd4100 /wd4189)
    # 纭繚鎵€鏈夐厤缃兘鍖呭惈 /FS
    set(CMAKE_CXX_FLAGS "${CMAKE_CXX_FLAGS} /FS")
    set(CMAKE_CXX_FLAGS_DEBUG "${CMAKE_CXX_FLAGS_DEBUG} /FS")
    set(CMAKE_CXX_FLAGS_RELEASE "${CMAKE_CXX_FLAGS_RELEASE} /FS")
    set(CMAKE_CXX_FLAGS_MINSIZEREL "${CMAKE_CXX_FLAGS_MINSIZEREL} /FS")
    set(CMAKE_CXX_FLAGS_RELWITHDEBINFO "${CMAKE_CXX_FLAGS_RELWITHDEBINFO} /FS")
else()
    add_compile_options(-Wall -Wextra)
endif()
add_compile_definitions(_CRT_SECURE_NO_WARNINGS)

# 杈撳嚭鐩綍
set(CMAKE_RUNTIME_OUTPUT_DIRECTORY ${CMAKE_BINARY_DIR}/bin)
set(CMAKE_LIBRARY_OUTPUT_DIRECTORY ${CMAKE_BINARY_DIR}/lib)
set(CMAKE_ARCHIVE_OUTPUT_DIRECTORY ${CMAKE_BINARY_DIR}/lib)

# 绗笁鏂瑰簱锛堜娇鐢?vcpkg 鎴栨墜鍔ㄩ泦鎴愶級
# 濡傛灉浣跨敤 vcpkg锛屽彇娑堟敞閲婁互涓嬭骞惰缃?CMAKE_TOOLCHAIN_FILE
# find_package(pugixml REQUIRED)
# find_package(nlohmann_json REQUIRED)
# find_package(minizip REQUIRED)

# 浣跨敤 vcpkg_installed 鐩綍涓嬬殑搴擄紙MSVC 浣跨敤 x64-windows triplet锛?
set(OFFICEHELPER_VCPKG_TRIPLET "x64-windows")

set(OFFICEHELPER_VCPKG_TRIPLET "${OFFICEHELPER_VCPKG_TRIPLET}" CACHE STRING "vcpkg triplet used under vcpkg_installed/")

set(OFFICEHELPER_VCPKG_ROOT "${CMAKE_SOURCE_DIR}/vcpkg_installed/${OFFICEHELPER_VCPKG_TRIPLET}")
set(OFFICEHELPER_VCPKG_LIB_DIR "${OFFICEHELPER_VCPKG_ROOT}/lib")
set(OFFICEHELPER_VCPKG_LIB_DIR_DEBUG "${OFFICEHELPER_VCPKG_ROOT}/debug/lib")
set(OFFICEHELPER_VCPKG_BIN_DIR "${OFFICEHELPER_VCPKG_ROOT}/bin")
set(OFFICEHELPER_VCPKG_BIN_DIR_DEBUG "${OFFICEHELPER_VCPKG_ROOT}/debug/bin")

function(officehelper_copy_vcpkg_runtime_dlls target_name)
    # These executables depend on vcpkg-provided runtime DLLs at run time.
    # Copy them next to the produced .exe so tests can be run without manual PATH tweaks.
    add_custom_command(TARGET ${target_name} POST_BUILD
        COMMAND ${CMAKE_COMMAND} -E copy_if_different
            "$<IF:$<CONFIG:Debug>,${OFFICEHELPER_VCPKG_BIN_DIR_DEBUG}/pugixml.dll,${OFFICEHELPER_VCPKG_BIN_DIR}/pugixml.dll>"
            "$<IF:$<CONFIG:Debug>,${OFFICEHELPER_VCPKG_BIN_DIR_DEBUG}/minizip.dll,${OFFICEHELPER_VCPKG_BIN_DIR}/minizip.dll>"
            "$<IF:$<CONFIG:Debug>,${OFFICEHELPER_VCPKG_BIN_DIR_DEBUG}/zlibd1.dll,${OFFICEHELPER_VCPKG_BIN_DIR}/zlib1.dll>"
            "$<TARGET_FILE_DIR:${target_name}>"
        VERBATIM
    )
endfunction()

# 鍖呭惈鐩綍
include_directories(
    ${CMAKE_SOURCE_DIR}/include
    ${CMAKE_SOURCE_DIR}/third_party/pugixml/src
    ${CMAKE_SOURCE_DIR}/third_party/nlohmann
    ${CMAKE_SOURCE_DIR}/third_party/minizip
    ${OFFICEHELPER_VCPKG_ROOT}/include
    ${CMAKE_SOURCE_DIR}/vcpkg_installed/x64-windows/include
)

# 婧愭枃浠讹紙搴擄級
file(GLOB_RECURSE LIB_SOURCES
    "src/api/*.cpp"
    "src/core/*.cpp"
    "src/elements/*.cpp"
    "src/components/*.cpp"
    "src/models/*.cpp"
    "src/utils/*.cpp"
)

# 鎺掗櫎宸插簾寮冪殑 VSTO 鍐欏叆鍣ㄦ枃浠讹紙鍖呭惈 COM 渚濊禆锛?list(FILTER LIB_SOURCES EXCLUDE REGEX ".*vsto_slide_writer\\.cpp$")
list(FILTER LIB_SOURCES EXCLUDE REGEX ".*vsto_shape_writer\\.cpp$")
list(FILTER LIB_SOURCES EXCLUDE REGEX ".*vsto_slide_writer\\.cpp$")
list(FILTER LIB_SOURCES EXCLUDE REGEX ".*vsto_helper\\.cpp$")
list(FILTER LIB_SOURCES EXCLUDE REGEX ".*[\\\\/]_backup[\\\\/].*")
list(FILTER LIB_SOURCES EXCLUDE REGEX ".*openxml_shape_writer1\\.cpp$")
# 鎺掗櫎閲嶅瀹炵幇鏂囦欢锛岄伩鍏嶉噸澶嶇鍙烽摼鎺ュ憡璀?list(FILTER LIB_SOURCES EXCLUDE REGEX ".*openxml_shape_writer1\\.cpp$")

# 澶存枃浠讹紙搴擄級
file(GLOB_RECURSE LIB_HEADERS
    "include/*.hpp"
)

# 闈欐€佸簱
add_library(OfficeHelperCpp STATIC
    ${LIB_SOURCES}
    ${LIB_HEADERS}
)

# Demo 鍙墽琛岀▼搴忥紙鐢ㄤ簬浠ｆ浛鍘?C# Program.cs 璋冭瘯鍏ュ彛锛?
add_executable(OfficeHelperCppDemo
    src/demo_main.cpp
)

target_link_libraries(OfficeHelperCppDemo
    OfficeHelperCpp
)
target_link_directories(OfficeHelperCppDemo PRIVATE
    ${OFFICEHELPER_VCPKG_LIB_DIR}
    ${OFFICEHELPER_VCPKG_LIB_DIR_DEBUG}
)

# One-click Word runner (reads word_runner_config.json next to the exe)
add_executable(OfficeHelperWordRunner
    src/word_runner_main.cpp
)
target_link_libraries(OfficeHelperWordRunner
    OfficeHelperCpp
)
target_link_directories(OfficeHelperWordRunner PRIVATE
    ${OFFICEHELPER_VCPKG_LIB_DIR}
    ${OFFICEHELPER_VCPKG_LIB_DIR_DEBUG}
)
officehelper_copy_vcpkg_runtime_dlls(OfficeHelperWordRunner)
add_custom_command(TARGET OfficeHelperWordRunner POST_BUILD
    COMMAND ${CMAKE_COMMAND} -E copy_if_different
        "${CMAKE_SOURCE_DIR}/config/word_runner_config.json"
        "$<TARGET_FILE_DIR:OfficeHelperWordRunner>/word_runner_config.json"
    VERBATIM
)

# Word MVP demo: patch existing docx with 4 ops, or generate a minimal docx from plain text.
add_executable(OfficeHelperWordDemo
    src/word_demo_main.cpp
)
target_link_libraries(OfficeHelperWordDemo
    OfficeHelperCpp
)
target_link_directories(OfficeHelperWordDemo PRIVATE
    ${OFFICEHELPER_VCPKG_LIB_DIR}
    ${OFFICEHELPER_VCPKG_LIB_DIR_DEBUG}
)
officehelper_copy_vcpkg_runtime_dlls(OfficeHelperWordDemo)

# vcpkg 绗笁鏂瑰簱锛堜粠鏈湴 vcpkg_installed/${OFFICEHELPER_VCPKG_TRIPLET} 鐩綍閾炬帴锛?
# 鍛婅瘔閾炬帴鍣ㄥ幓 vcpkg 鐨?lib 鐩綍鏌ユ壘搴?
link_directories(
    ${OFFICEHELPER_VCPKG_LIB_DIR}
    ${OFFICEHELPER_VCPKG_LIB_DIR_DEBUG}
)

# 绗笁鏂瑰簱閾炬帴锛圡SVC锛?
target_link_libraries(OfficeHelperCpp
    pugixml      # XML 瑙ｆ瀽锛坧ugixml.lib锛?
    minizip      # ZIP 璇诲啓锛坢inizip.lib锛?
    zlib         # 鍘嬬缉鍩虹搴擄紙zlib.lib锛?
)

# ========== 娴嬭瘯閰嶇疆 ==========
# 浣跨敤鍚勬祴璇曟簮鐮佽嚜甯︾殑绠€鏄撴祴璇?main锛屾瘡涓祴璇曟枃浠剁敓鎴愪竴涓嫭绔嬪彲鎵ц鏂囦欢銆?
option(BUILD_TESTS "Build tests (simple internal framework, no external GTest)" ON)

if(BUILD_TESTS)
    message(STATUS "Building tests with simple internal framework (no external Google Test)")
    # Test-only support headers (e.g. headless assert behavior on Windows)
    include_directories(${CMAKE_SOURCE_DIR}/tests)

    # 鍗曞厓娴嬭瘯锛氭瘡涓祴璇曟枃浠朵竴涓彲鎵ц绋嬪簭
    add_executable(OfficeHelperCppTest_Main
        tests/unit/test_main.cpp
    )
    target_link_libraries(OfficeHelperCppTest_Main
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_Main)

    add_executable(OfficeHelperCppTest_UnitConverter
        tests/unit/test_unit_converter.cpp
    )
    target_link_libraries(OfficeHelperCppTest_UnitConverter
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_UnitConverter)

    add_executable(OfficeHelperCppTest_ColorHelper
        tests/unit/test_color_helper.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ColorHelper
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ColorHelper)

    add_executable(OfficeHelperCppTest_ColorInfo
        tests/unit/test_color_info.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ColorInfo
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ColorInfo)

    add_executable(OfficeHelperCppTest_Logger
        tests/unit/test_logger.cpp
    )
    target_link_libraries(OfficeHelperCppTest_Logger
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_Logger)

    add_executable(OfficeHelperCppTest_Base64
        tests/unit/test_base64.cpp
    )
    target_link_libraries(OfficeHelperCppTest_Base64
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_Base64)

    add_executable(OfficeHelperCppTest_Sha256
        tests/unit/test_sha256.cpp
    )
    target_link_libraries(OfficeHelperCppTest_Sha256
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_Sha256)

    add_executable(OfficeHelperCppTest_ZipArchive
        tests/unit/test_zip_archive.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ZipArchive
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ZipArchive)

    add_executable(OfficeHelperCppTest_LineCoordinates
        tests/unit/test_line_coordinates.cpp
    )
    target_link_libraries(OfficeHelperCppTest_LineCoordinates
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_LineCoordinates)

    add_executable(OfficeHelperCppTest_OfficeDocumentApi
        tests/unit/test_office_document_api.cpp
    )
    target_link_libraries(OfficeHelperCppTest_OfficeDocumentApi
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_OfficeDocumentApi)

    add_executable(OfficeHelperCppTest_WordRoundTrip
        tests/unit/test_word_roundtrip.cpp
    )
    target_link_libraries(OfficeHelperCppTest_WordRoundTrip
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_WordRoundTrip)

    # PPTX canonical JSON -> OpenXML writer -> re-analyze semantic roundtrip
    add_executable(OfficeHelperCppTest_PptxRoundTrip
        tests/unit/test_pptx_roundtrip.cpp
    )
    target_link_libraries(OfficeHelperCppTest_PptxRoundTrip
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_PptxRoundTrip)

    # 闆嗘垚娴嬭瘯锛氫粛鐒跺崟鐙竴涓彲鎵ц绋嬪簭
    add_executable(OfficeHelperCppIntegrationTests
        tests/integration/test_integration.cpp
    )
    target_link_libraries(OfficeHelperCppIntegrationTests
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppIntegrationTests)

    # 瀛椾綋瑙ｆ瀽鍣ㄦ祴璇?
    add_executable(OfficeHelperCppTest_FontResolver
        tests/integration/test_font_resolver.cpp
    )
    target_link_libraries(OfficeHelperCppTest_FontResolver
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_FontResolver)

    # Excel 读取 JSON 功能单元测试（基于 docs/test_excel_tips L1-L5）
    add_executable(OfficeHelperCppTest_ExcelJsonRead
        tests/unit/test_excel_json_read.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelJsonRead
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelJsonRead)

    # ExcelJsonV0（docs/excel-db/schema）无损 round-trip 单元测试
    add_executable(OfficeHelperCppTest_ExcelJsonV0Roundtrip
        tests/unit/test_excel_json_v0_roundtrip.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelJsonV0Roundtrip
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelJsonV0Roundtrip)

    # ExcelJsonV0 sidecar export + restore roundtrip (no-op) + L1 verify
    add_executable(OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip
        tests/unit/test_excel_json_v0_sidecar_roundtrip.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip)

    # Excel M4 writeback ops: rows/cols + basic cell edits
    add_executable(OfficeHelperCppTest_ExcelWriterM4Ops
        tests/unit/test_excel_writer_m4_ops.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelWriterM4Ops
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelWriterM4Ops)

    # L1 verifier allowlist rules
    add_executable(OfficeHelperCppTest_ExcelL1Allowlist
        tests/unit/test_excel_verify_allowlist.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelL1Allowlist
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelL1Allowlist)

    # Excel 读取 JSON 集成测试（使用 test_excel/ 真实文件）
    add_executable(OfficeHelperCppTest_ExcelJsonIntegration
        tests/integration/test_excel_json_integration.cpp
    )
    target_link_libraries(OfficeHelperCppTest_ExcelJsonIntegration
        OfficeHelperCpp
    )
    officehelper_copy_vcpkg_runtime_dlls(OfficeHelperCppTest_ExcelJsonIntegration)
endif()

# 瀹夎瑙勫垯
install(TARGETS OfficeHelperCpp
    ARCHIVE DESTINATION lib
    LIBRARY DESTINATION lib
    RUNTIME DESTINATION bin
)

install(DIRECTORY include/
    DESTINATION include
    FILES_MATCHING PATTERN "*.hpp"
)
