#pragma once

#include <string>
#include <map>
#include <list>
#include <unordered_map>
#include <memory>
#include "pugixml.hpp"

namespace OfficeHelper {
    class ZipArchive;
}

namespace OfficeHelper {

/**
 * XML 文档缓存（LRU 实现）
 * 用于缓存已解析的 XML 文档，避免重复加载和解析
 * 由 FontSizeResolver 和 FontNameResolver 共享使用
 * 
 * 特性：
 * - LRU（最近最少使用）淘汰策略
 * - 可配置的最大缓存大小
 * - 按文件前缀清理缓存
 * - 缓存统计信息
 */
class XmlCache {
public:
    /**
     * 构造函数
     * @param zip: ZIP 归档引用
     * @param maxSize: 最大缓存条目数（0 表示无限制，默认 50）
     */
    explicit XmlCache(ZipArchive& zip, size_t maxSize = 50);
    
    /**
     * 获取或加载 XML 文档
     * 如果缓存中已存在，直接返回；否则从 ZIP 中加载并缓存
     * 使用 LRU 策略管理缓存
     * @param path: XML 文件在 ZIP 中的路径
     * @return: XML 文档的引用（如果加载失败，返回空文档）
     */
    const pugi::xml_document& GetOrLoad(const std::string& path);
    
    /**
     * 清除所有缓存
     */
    void Clear();
    
    /**
     * 按文件前缀清理缓存
     * 用于在处理完一个 PPTX 文件后，清理相关缓存
     * @param prefix: 文件路径前缀（如 "ppt/slideLayouts/layout1"）
     */
    void ClearByPrefix(const std::string& prefix);
    
    /**
     * 设置最大缓存大小
     * @param maxSize: 最大缓存条目数（0 表示无限制）
     */
    void SetMaxSize(size_t maxSize);
    
    /**
     * 获取最大缓存大小
     */
    size_t GetMaxSize() const { return maxSize_; }
    
    /**
     * 获取当前缓存大小
     */
    size_t GetCacheSize() const { return cache_.size(); }
    
    /**
     * 获取缓存统计信息
     */
    struct CacheStats {
        size_t cacheSize = 0;           // 当前缓存大小（文档数量）
        size_t maxSize = 0;             // 最大缓存大小
        size_t totalRequests = 0;       // 总请求次数
        size_t cacheHits = 0;           // 缓存命中次数
        size_t cacheMisses = 0;         // 缓存未命中次数
        size_t evictions = 0;           // LRU 淘汰次数
        double hitRate = 0.0;          // 缓存命中率（0.0 - 1.0）
    };
    
    /**
     * 获取缓存统计信息
     */
    CacheStats GetStats() const;
    
    /**
     * 重置统计信息（不清除缓存）
     */
    void ResetStats();

private:
    // LRU 缓存节点
    struct CacheNode {
        std::string key;
        std::shared_ptr<pugi::xml_document> value;
        
        CacheNode(const std::string& k, std::shared_ptr<pugi::xml_document> v)
            : key(k), value(v) {}
    };
    
    // 将节点移动到链表头部（标记为最近使用）
    void MoveToFront(const std::string& key);
    
    // 添加新节点到缓存
    void AddToCache(const std::string& key, std::shared_ptr<pugi::xml_document> doc);
    
    // 删除最久未使用的节点（LRU 淘汰）
    void EvictLRU();
    
    ZipArchive& zip_;
    size_t maxSize_;  // 最大缓存大小（0 表示无限制）
    
    // LRU 数据结构
    std::list<CacheNode> lruList_;  // 双向链表，头部是最新访问的，尾部是最久未访问的
    std::unordered_map<std::string, std::list<CacheNode>::iterator> cache_;  // 快速查找
    
    pugi::xml_document emptyDoc_;  // 用于返回空文档引用
    
    // 统计信息
    mutable size_t totalRequests_ = 0;
    mutable size_t cacheHits_ = 0;
    mutable size_t cacheMisses_ = 0;
    mutable size_t evictions_ = 0;
};

} // namespace OfficeHelper

