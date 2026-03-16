#include "api/powerpoint_reader.hpp"
#include "elements/textbox_element.hpp"
#include "components/text_component.hpp"
#include <iostream>
#include <sstream>
#include <iomanip>
#include <algorithm>
#include <cctype>
#include <filesystem>
#include <cstdlib>

using namespace OfficeHelper;

// 解析文本内容，提取字体名和大小
// 格式：字体名-字体大小，如：等线-12
bool ParseTextContent(const std::string& text, std::string& expectedFontName, float& expectedFontSize) {
    size_t dashPos = text.find('-');
    if (dashPos == std::string::npos) {
        return false;
    }
    
    expectedFontName = text.substr(0, dashPos);
    std::string sizeStr = text.substr(dashPos + 1);
    
    try {
        expectedFontSize = std::stof(sizeStr);
        return true;
    } catch (...) {
        return false;
    }
}

// 比较字体名称（忽略大小写和空格）
bool CompareFontName(const std::string& actual, const std::string& expected) {
    std::string actualLower = actual;
    std::string expectedLower = expected;
    
    std::transform(
        actualLower.begin(),
        actualLower.end(),
        actualLower.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    std::transform(
        expectedLower.begin(),
        expectedLower.end(),
        expectedLower.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    
    // 移除空格
    actualLower.erase(std::remove(actualLower.begin(), actualLower.end(), ' '), actualLower.end());
    expectedLower.erase(std::remove(expectedLower.begin(), expectedLower.end(), ' '), expectedLower.end());
    
    return actualLower == expectedLower;
}

std::filesystem::path ResolveDefaultTestFilePath() {
    const std::filesystem::path relativeAsset = std::filesystem::path("test_ppt") / "textboxFontMulti.pptx";

    if (const char* testRoot = std::getenv("OFFICEHELPER_TEST_ROOT")) {
        const std::filesystem::path envPath = std::filesystem::path(testRoot) / relativeAsset;
        if (std::filesystem::exists(envPath)) {
            return envPath;
        }
    }

    std::filesystem::path cursor = std::filesystem::current_path();
    for (int i = 0; i < 10; ++i) {
        const std::filesystem::path candidate = cursor / relativeAsset;
        if (std::filesystem::exists(candidate)) {
            return candidate;
        }

        if (!cursor.has_parent_path()) {
            break;
        }

        const std::filesystem::path parent = cursor.parent_path();
        if (parent == cursor) {
            break;
        }

        cursor = parent;
    }

    return relativeAsset;
}

int main(int argc, char* argv[]) {
    std::string testFilePath;
    
    if (argc > 1) {
        testFilePath = argv[1];
    } else {
        // 默认测试文件路径
        testFilePath = ResolveDefaultTestFilePath().string();
    }
    
    std::cout << "========================================\n";
    std::cout << "字体名称和大小解析测试\n";
    std::cout << "========================================\n";
    std::cout << "测试文件: " << testFilePath << "\n\n";
    
    // 读取PPTX文件
    PowerPointReader reader;
    if (!reader.Load(testFilePath)) {
        std::cerr << "错误: 无法加载文件 " << testFilePath << std::endl;
        return 1;
    }
    
    // 获取所有元素
    auto allElements = reader.GetAllElements();
    
    int totalTextboxes = 0;
    int matchedFontName = 0;
    int matchedFontSize = 0;
    int matchedBoth = 0;
    
    std::cout << "开始分析文本框...\n\n";
    
    // 遍历所有元素，查找文本框
    for (const auto& element : allElements) {
        if (element->GetElementType() != "textbox") {
            continue;
        }
        
        totalTextboxes++;
        
        // 获取文本组件
        auto textComponent = element->GetComponent<TextComponent>();
        if (!textComponent || !textComponent->hasText) {
            std::cout << "文本框 #" << totalTextboxes << ": 无文本内容\n";
            continue;
        }
        
        // 获取第一个文本运行（通常只有一个）
        if (textComponent->paragraphs.empty() || textComponent->paragraphs[0].runs.empty()) {
            std::cout << "文本框 #" << totalTextboxes << ": 无文本运行\n";
            continue;
        }
        
        const auto& firstRun = textComponent->paragraphs[0].runs[0];
        std::string textContent = firstRun.text;
        std::string actualFontName = firstRun.fontName;
        float actualFontSize = firstRun.fontSize;
        
        // 解析文本内容，提取期望的字体名和大小
        std::string expectedFontName;
        float expectedFontSize;
        
        if (!ParseTextContent(textContent, expectedFontName, expectedFontSize)) {
            std::cout << "文本框 #" << totalTextboxes << ": 无法解析文本格式 \"" << textContent << "\"\n";
            continue;
        }
        
        // 对比结果
        bool fontNameMatch = CompareFontName(actualFontName, expectedFontName);
        bool fontSizeMatch = std::abs(actualFontSize - expectedFontSize) < 0.1f; // 允许0.1pt误差
        
        if (fontNameMatch) matchedFontName++;
        if (fontSizeMatch) matchedFontSize++;
        if (fontNameMatch && fontSizeMatch) matchedBoth++;
        
        // 输出对比结果
        std::cout << "----------------------------------------\n";
        std::cout << "文本框 #" << totalTextboxes << "\n";
        std::cout << "  文本内容: " << textContent << "\n";
        std::cout << "  期望字体名: " << expectedFontName << "\n";
        std::cout << "  实际字体名: " << (actualFontName.empty() ? "(空)" : actualFontName) << "\n";
        std::cout << "  字体名匹配: " << (fontNameMatch ? "OK" : "FAIL") << "\n";
        std::cout << "  期望字体大小: " << std::fixed << std::setprecision(1) << expectedFontSize << "pt\n";
        std::cout << "  实际字体大小: " << std::fixed << std::setprecision(1) << actualFontSize << "pt\n";
        std::cout << "  字体大小匹配: " << (fontSizeMatch ? "OK" : "FAIL") << "\n";
        std::cout << "\n";
    }
    
    // 输出统计结果
    std::cout << "========================================\n";
    std::cout << "统计结果\n";
    std::cout << "========================================\n";
    std::cout << "总文本框数: " << totalTextboxes << "\n";
    std::cout << "字体名匹配: " << matchedFontName << " / " << totalTextboxes 
              << " (" << std::fixed << std::setprecision(1) 
              << (totalTextboxes > 0 ? (matchedFontName * 100.0 / totalTextboxes) : 0.0) << "%)\n";
    std::cout << "字体大小匹配: " << matchedFontSize << " / " << totalTextboxes 
              << " (" << std::fixed << std::setprecision(1) 
              << (totalTextboxes > 0 ? (matchedFontSize * 100.0 / totalTextboxes) : 0.0) << "%)\n";
    std::cout << "两者都匹配: " << matchedBoth << " / " << totalTextboxes 
              << " (" << std::fixed << std::setprecision(1) 
              << (totalTextboxes > 0 ? (matchedBoth * 100.0 / totalTextboxes) : 0.0) << "%)\n";
    std::cout << "========================================\n";
    
    return 0;
}

