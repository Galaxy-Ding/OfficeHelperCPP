#include "components/picture_component.hpp"
#include "utils/logger.hpp"
#include "utils/zip_archive.hpp"
#include "utils/base64.hpp"
#include <pugixml.hpp>
#include <sstream>
#include <iomanip>
#include <algorithm>
#include <cctype>
#include <cstdint>

namespace OfficeHelper {

namespace {

uint16_t ReadBe16(const std::vector<uint8_t>& data, size_t offset) {
    return static_cast<uint16_t>((static_cast<uint16_t>(data[offset]) << 8) |
                                 static_cast<uint16_t>(data[offset + 1]));
}

uint32_t ReadBe32(const std::vector<uint8_t>& data, size_t offset) {
    return (static_cast<uint32_t>(data[offset]) << 24) |
           (static_cast<uint32_t>(data[offset + 1]) << 16) |
           (static_cast<uint32_t>(data[offset + 2]) << 8) |
            static_cast<uint32_t>(data[offset + 3]);
}

uint16_t ReadLe16(const std::vector<uint8_t>& data, size_t offset) {
    return static_cast<uint16_t>(static_cast<uint16_t>(data[offset]) |
                                 (static_cast<uint16_t>(data[offset + 1]) << 8));
}

uint32_t ReadLe32(const std::vector<uint8_t>& data, size_t offset) {
    return static_cast<uint32_t>(data[offset]) |
           (static_cast<uint32_t>(data[offset + 1]) << 8) |
           (static_cast<uint32_t>(data[offset + 2]) << 16) |
           (static_cast<uint32_t>(data[offset + 3]) << 24);
}

bool ParsePngDimensions(const std::vector<uint8_t>& data, int& width, int& height) {
    static const uint8_t kPngSig[] = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A};
    if (data.size() < 24 || !std::equal(std::begin(kPngSig), std::end(kPngSig), data.begin())) {
        return false;
    }
    width = static_cast<int>(ReadBe32(data, 16));
    height = static_cast<int>(ReadBe32(data, 20));
    return width > 0 && height > 0;
}

bool ParseGifDimensions(const std::vector<uint8_t>& data, int& width, int& height) {
    if (data.size() < 10) {
        return false;
    }
    const bool isGif87a = data[0] == 'G' && data[1] == 'I' && data[2] == 'F' &&
                          data[3] == '8' && data[4] == '7' && data[5] == 'a';
    const bool isGif89a = data[0] == 'G' && data[1] == 'I' && data[2] == 'F' &&
                          data[3] == '8' && data[4] == '9' && data[5] == 'a';
    if (!isGif87a && !isGif89a) {
        return false;
    }
    width = static_cast<int>(ReadLe16(data, 6));
    height = static_cast<int>(ReadLe16(data, 8));
    return width > 0 && height > 0;
}

bool ParseBmpDimensions(const std::vector<uint8_t>& data, int& width, int& height) {
    if (data.size() < 26 || data[0] != 'B' || data[1] != 'M') {
        return false;
    }
    width = static_cast<int>(ReadLe32(data, 18));
    int rawHeight = static_cast<int>(ReadLe32(data, 22));
    height = rawHeight < 0 ? -rawHeight : rawHeight;
    return width > 0 && height > 0;
}

bool ParseJpegDimensions(const std::vector<uint8_t>& data, int& width, int& height) {
    if (data.size() < 4 || data[0] != 0xFF || data[1] != 0xD8) {
        return false;
    }

    size_t pos = 2;
    while (pos + 4 <= data.size()) {
        if (data[pos] != 0xFF) {
            ++pos;
            continue;
        }

        while (pos < data.size() && data[pos] == 0xFF) {
            ++pos;
        }
        if (pos >= data.size()) {
            break;
        }

        const uint8_t marker = data[pos++];
        if (marker == 0xD9 || marker == 0xDA) {
            break;
        }
        if (pos + 2 > data.size()) {
            break;
        }

        const uint16_t segmentLen = ReadBe16(data, pos);
        if (segmentLen < 2 || pos + segmentLen > data.size()) {
            break;
        }

        const bool isSof =
            (marker >= 0xC0 && marker <= 0xC3) ||
            (marker >= 0xC5 && marker <= 0xC7) ||
            (marker >= 0xC9 && marker <= 0xCB) ||
            (marker >= 0xCD && marker <= 0xCF);

        if (isSof && segmentLen >= 7) {
            const size_t payload = pos + 2;
            height = static_cast<int>(ReadBe16(data, payload + 1));
            width = static_cast<int>(ReadBe16(data, payload + 3));
            return width > 0 && height > 0;
        }

        pos += segmentLen;
    }

    return false;
}

bool TryExtractImageDimensions(const std::vector<uint8_t>& data, int& width, int& height) {
    return ParsePngDimensions(data, width, height) ||
           ParseJpegDimensions(data, width, height) ||
           ParseGifDimensions(data, width, height) ||
           ParseBmpDimensions(data, width, height);
}

std::string LocalName(const char* qname) {
    if (qname == nullptr) {
        return "";
    }
    const std::string name(qname);
    const size_t colon = name.find(':');
    if (colon == std::string::npos) {
        return name;
    }
    return name.substr(colon + 1);
}

} // namespace

PictureComponent::PictureComponent() {
    hasPicture = false;
    imageBase64 = "";
    imageFormat = "";
    imagePath = "";
    originalWidth = 0;
    originalHeight = 0;
}

void PictureComponent::ExtractFromPicture(
    pugi::xml_node pictureNode,
    ZipArchive& zip,
    const std::string& slidePath
) {
    try {
        hasPicture = false;
        imageFormat = "";
        originalWidth = 0;
        originalHeight = 0;
        
        // 获取 BlipFill
        pugi::xml_node blipFill = pictureNode.child("p:blipFill");
        if (!blipFill) {
            return;
        }
        
        // 获取 Blip
        pugi::xml_node blip = blipFill.child("a:blip");
        if (!blip) {
            return;
        }
        
        // 获取嵌入关系 ID
        pugi::xml_attribute embed = blip.attribute("r:embed");
        if (!embed) {
            return;
        }
        
        std::string relationshipId = embed.as_string("");
        if (relationshipId.empty()) {
            return;
        }
        
        // 从关系文件中获取图片路径
        std::string resolvedImagePath;
        if (!slidePath.empty()) {
            // 构建关系文件路径：ppt/slides/_rels/slide1.xml.rels
            std::string relsPath;
            size_t lastSlash = slidePath.find_last_of('/');
            if (lastSlash != std::string::npos) {
                std::string dir = slidePath.substr(0, lastSlash);
                std::string filename = slidePath.substr(lastSlash + 1);
                relsPath = "ppt/" + dir + "/_rels/" + filename + ".rels";
            } else {
                relsPath = "ppt/_rels/" + slidePath + ".rels";
            }
            
            // 读取关系文件
            std::string relsContent = zip.ReadFile(relsPath);
            if (!relsContent.empty()) {
                // 解析关系文件 XML
                pugi::xml_document relsDoc;
                pugi::xml_parse_result parseResult = relsDoc.load_string(relsContent.c_str());
                if (parseResult) {
                    // 关系文件带默认命名空间，使用手动遍历避免 XPath 命名空间匹配失败。
                    pugi::xml_node root;
                    for (pugi::xml_node child : relsDoc.children()) {
                        if (LocalName(child.name()) == "Relationships") {
                            root = child;
                            break;
                        }
                    }
                    for (pugi::xml_node rel : root.children()) {
                        if (LocalName(rel.name()) != "Relationship") {
                            continue;
                        }
                        if (relationshipId != rel.attribute("Id").as_string("")) {
                            continue;
                        }

                        std::string target = rel.attribute("Target").as_string("");
                        if (!target.empty()) {
                            if (target.find("../") == 0) {
                                resolvedImagePath = "ppt/" + target.substr(3);
                            } else if (target.rfind("ppt/", 0) == 0) {
                                resolvedImagePath = target;
                            } else {
                                resolvedImagePath = "ppt/" + target;
                            }
                        }
                        break;
                    }
                }
            }
        }
        
        // 如果无法从关系文件获取，尝试默认路径
        if (resolvedImagePath.empty()) {
            // 尝试在 ppt/media/ 目录下查找
            std::vector<std::string> possibleExtensions = {".png", ".jpg", ".jpeg", ".gif", ".bmp"};
            for (const auto& ext : possibleExtensions) {
                std::string testPath = "ppt/media/image" + relationshipId + ext;
                if (zip.FileExists(testPath)) {
                    resolvedImagePath = testPath;
                    break;
                }
            }
        }
        
        // 尝试读取图片文件
        if (!resolvedImagePath.empty() && zip.FileExists(resolvedImagePath)) {
            std::vector<uint8_t> imageData = zip.ReadBinaryFile(resolvedImagePath);
            if (!imageData.empty()) {
                // 转换为 Base64
                imageBase64 = Base64::Encode(imageData);
                
                // 根据文件扩展名确定格式
                std::string lowerPath = resolvedImagePath;
                std::transform(
                    lowerPath.begin(),
                    lowerPath.end(),
                    lowerPath.begin(),
                    [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
                );
                if (lowerPath.find(".png") != std::string::npos) {
                    imageFormat = "png";
                } else if (lowerPath.find(".jpg") != std::string::npos || 
                          lowerPath.find(".jpeg") != std::string::npos) {
                    imageFormat = "jpg";
                } else if (lowerPath.find(".gif") != std::string::npos) {
                    imageFormat = "gif";
                } else if (lowerPath.find(".bmp") != std::string::npos) {
                    imageFormat = "bmp";
                } else {
                    imageFormat = "png";
                }
                
                hasPicture = true;
                this->imagePath = resolvedImagePath;

                int parsedWidth = 0;
                int parsedHeight = 0;
                if (TryExtractImageDimensions(imageData, parsedWidth, parsedHeight)) {
                    originalWidth = parsedWidth;
                    originalHeight = parsedHeight;
                }
            }
        }

        // 无法解析实际文件时，仍保留图片占位信息（兼容旧版 JSON 结构）
        if (!hasPicture) {
            hasPicture = true;
            imageFormat = "jpg";
        }
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "PictureComponent", "ExtractFromPicture",
            "提取图片信息时出错: " + std::string(ex.what()));
        hasPicture = false;
    }
}

void PictureComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    // 图片组件不从 Shape 节点提取
    hasPicture = false;
}

std::string PictureComponent::ToJson() const {
    if (!IsEnabled() || !hasPicture) {
        return "null";
    }
    
    std::ostringstream oss;
    std::string formatUpper = imageFormat;
    std::transform(
        formatUpper.begin(),
        formatUpper.end(),
        formatUpper.begin(),
        [](unsigned char c) { return static_cast<char>(std::toupper(c)); }
    );
    
    oss << "\"imageFormat\":\"" << formatUpper << "\"";
    oss << ",\"imageWidth\":" << originalWidth;
    oss << ",\"imageHeight\":" << originalHeight;
    
    return oss.str();
}

} // namespace OfficeHelper

