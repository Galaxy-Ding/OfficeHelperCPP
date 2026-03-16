#include "core/readers/xml_cache.hpp"
#include "utils/zip_archive.hpp"
#include "utils/logger.hpp"
#include <vector>

namespace OfficeHelper {

XmlCache::XmlCache(ZipArchive& zip, size_t maxSize) 
    : zip_(zip), maxSize_(maxSize) {
}

const pugi::xml_document& XmlCache::GetOrLoad(const std::string& path) {
    // 更新统计信息
    totalRequests_++;
    
    // 检查缓存
    auto it = cache_.find(path);
    if (it != cache_.end()) {
        cacheHits_++;
        // 将节点移动到链表头部（标记为最近使用）
        MoveToFront(path);
        return *(it->second->value);
    }
    
    // 缓存未命中，从 ZIP 加载
    cacheMisses_++;
    try {
        std::string content = zip_.ReadFile(path);
        if (content.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "XmlCache", "GetOrLoad",
                "无法读取文件: " + path);
            return emptyDoc_;
        }
        
        auto doc = std::make_shared<pugi::xml_document>();
        pugi::xml_parse_result result = doc->load_string(content.c_str());
        if (!result) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "XmlCache", "GetOrLoad",
                "解析 XML 失败: " + path + ", 错误: " + result.description());
            return emptyDoc_;
        }
        
        // 存入缓存（使用 LRU 策略）
        AddToCache(path, doc);
        return *doc;
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "XmlCache", "GetOrLoad",
            "加载 XML 文件异常: " + path + ", 错误: " + std::string(ex.what()));
        return emptyDoc_;
    }
}

void XmlCache::Clear() {
    cache_.clear();
    lruList_.clear();
    // 注意：不清除统计信息，如果需要清除统计信息，调用 ResetStats()
}

void XmlCache::ClearByPrefix(const std::string& prefix) {
    if (prefix.empty()) {
        return;
    }
    
    // 查找所有匹配前缀的键
    std::vector<std::string> keysToRemove;
    for (const auto& pair : cache_) {
        if (pair.first.find(prefix) == 0) {
            keysToRemove.push_back(pair.first);
        }
    }
    
    // 删除匹配的缓存项
    for (const auto& key : keysToRemove) {
        auto it = cache_.find(key);
        if (it != cache_.end()) {
            lruList_.erase(it->second);
            cache_.erase(it);
        }
    }
}

void XmlCache::SetMaxSize(size_t maxSize) {
    maxSize_ = maxSize;
    
    // 如果新的大小小于当前缓存大小，需要淘汰一些节点
    while (maxSize_ > 0 && cache_.size() > maxSize_) {
        EvictLRU();
    }
}

void XmlCache::MoveToFront(const std::string& key) {
    auto it = cache_.find(key);
    if (it == cache_.end()) {
        return;
    }
    
    // 将节点移动到链表头部
    auto listIt = it->second;
    lruList_.splice(lruList_.begin(), lruList_, listIt);
}

void XmlCache::AddToCache(const std::string& key, std::shared_ptr<pugi::xml_document> doc) {
    // 如果缓存已满且有限制，先淘汰最久未使用的节点
    if (maxSize_ > 0 && cache_.size() >= maxSize_) {
        EvictLRU();
    }
    
    // 添加到链表头部
    lruList_.emplace_front(key, doc);
    cache_[key] = lruList_.begin();
}

void XmlCache::EvictLRU() {
    if (lruList_.empty()) {
        return;
    }
    
    // 删除链表尾部的节点（最久未使用的）
    auto lastNode = lruList_.back();
    cache_.erase(lastNode.key);
    lruList_.pop_back();
    evictions_++;
}

XmlCache::CacheStats XmlCache::GetStats() const {
    CacheStats stats;
    stats.cacheSize = cache_.size();
    stats.maxSize = maxSize_;
    stats.totalRequests = totalRequests_;
    stats.cacheHits = cacheHits_;
    stats.cacheMisses = cacheMisses_;
    stats.evictions = evictions_;
    
    // 计算命中率
    if (totalRequests_ > 0) {
        stats.hitRate = static_cast<double>(cacheHits_) / static_cast<double>(totalRequests_);
    } else {
        stats.hitRate = 0.0;
    }
    
    return stats;
}

void XmlCache::ResetStats() {
    totalRequests_ = 0;
    cacheHits_ = 0;
    cacheMisses_ = 0;
    evictions_ = 0;
}

} // namespace OfficeHelper

