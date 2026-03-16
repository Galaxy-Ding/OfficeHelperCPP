#pragma once

#include <vector>
#include <memory>
#include <string>
#include <unordered_map>
#include "models/json/slide_json_data.hpp"
#include "core/writers/openxml_shape_writer.hpp"
#include "pugixml.hpp"

// 前向声明
namespace OfficeHelper {
    class ZipArchive;
    class ZipArchiveWriter;
}

namespace OfficeHelper {

/**
 * OpenXML 幻灯片写入器
 * 负责创建和管理幻灯片的 OpenXML XML 节点
 */
class OpenXmlSlideWriter {
public:
    /**
     * 构造函数
     * @param sourceZip 源 ZIP 归档（用于读取模板文件，可选）
     * @param targetZipWriter 目标 ZIP 写入器（用于写入文件）
     */
    OpenXmlSlideWriter(
        ZipArchive* sourceZip,
        ZipArchiveWriter* targetZipWriter
    );
    
    ~OpenXmlSlideWriter() = default;
    
    /**
     * 创建新幻灯片
     * @param slideIndex 幻灯片索引（0-based）
     * @param slideData 幻灯片数据（可选，用于解析布局）
     * @param presentationDoc presentation.xml 文档（用于添加 sldId）
     * @return 创建的幻灯片 XML 文档，失败返回 nullptr
     */
    std::unique_ptr<pugi::xml_document> CreateSlide(
        int slideIndex,
        const SlideJsonData* slideData,
        pugi::xml_document& presentationDoc
    );
    
    /**
     * 清除幻灯片内容（删除所有形状节点）
     * @param slideDoc 幻灯片 XML 文档
     */
    void ClearSlideContent(pugi::xml_document& slideDoc);
    
    /**
     * 写入幻灯片列表
     * @param slides 幻灯片数据列表
     * @param presentationDoc presentation.xml 文档
     * @param writtenSlides 输出参数：已写入的幻灯片文档映射（路径 -> 文档）
     */
    void WriteSlides(
        const std::vector<SlideJsonData>& slides,
        pugi::xml_document& presentationDoc,
        std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>>& writtenSlides
    );
    
    /**
     * 解析布局：根据 slideData 中的布局信息找到合适的布局文件路径
     * @param slideData 幻灯片数据
     * @return 布局文件路径（如 "slideLayouts/layout1.xml"），失败返回空字符串
     */
    std::string ResolveLayout(const SlideJsonData* slideData);
    
    /**
     * 查找母版：按 MasterId 或 MasterName 查找
     * @param masterId 母版 ID
     * @param masterName 母版名称
     * @return 母版文件路径（如 "slideMasters/master1.xml"），失败返回空字符串
     */
    std::string FindMaster(const std::string& masterId, const std::string& masterName);

    /**
     * 本轮写入是否修改了 presentation.xml（如新增幻灯片关系）
     */
    bool HasPresentationChanges() const { return presentationChanged_; }

private:
    /**
     * 获取下一个可用的关系 ID
     * @param presentationDoc presentation.xml 文档
     * @return 下一个关系 ID（如 "rId1"）
     */
    std::string GetNextRelationshipId(pugi::xml_document& presentationDoc);
    
    /**
     * 更新 presentation.xml.rels 关系文件
     * @param relationshipId 关系 ID
     * @param target 目标文件路径（如 "slides/slide1.xml"）
     * @param type 关系类型（如 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"）
     */
    void UpdatePresentationRelationship(
        const std::string& relationshipId,
        const std::string& target,
        const std::string& type
    );
    
    /**
     * 读取布局文件并返回布局信息
     * @param layoutPath 布局文件路径
     * @return 布局 XML 文档，失败返回 nullptr
     */
    std::unique_ptr<pugi::xml_document> ReadLayoutFile(const std::string& layoutPath);
    
    /**
     * 创建基本的幻灯片 XML 结构
     * @param layoutPath 布局文件路径（可选）
     * @return 幻灯片 XML 文档
     */
    std::unique_ptr<pugi::xml_document> CreateSlideDocument(const std::string& layoutPath = "");
    
    /**
     * 从布局文件复制形状树到幻灯片
     * @param slideDoc 幻灯片文档
     * @param layoutDoc 布局文档
     */
    void CopyLayoutShapesToSlide(
        pugi::xml_document& slideDoc,
        pugi::xml_document& layoutDoc
    );
    
    ZipArchive* sourceZip_;  // 源 ZIP 归档（用于读取模板）
    ZipArchiveWriter* targetZipWriter_;  // 目标 ZIP 写入器
    std::unique_ptr<OpenXmlShapeWriter> shapeWriter_;  // 形状写入器
    
    // 关系 ID 计数器（用于生成唯一的关系 ID）
    int32_t nextRelationshipIdNumber_;
    
    // 幻灯片计数器（用于生成幻灯片文件名）
    int32_t slideCounter_;

    // 本轮写入是否产生了 presentation 级别变更
    bool presentationChanged_ = false;
};

} // namespace OfficeHelper

