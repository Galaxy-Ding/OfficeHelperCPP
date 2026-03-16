#pragma once

#include <string>
#include <memory>
#include <unordered_map>
#include <vector>
#include "interfaces/i_element_component.hpp"
#include "models/info/title_detection_info.hpp"

// 前向声明以避免在基类中直接依赖第三方头文件
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {

class ZipArchive;
class ComInteropFontSizeReader;

class BaseElement {
public:
    BaseElement() = default;
    virtual ~BaseElement() = default;
    
    // 元素类型（子类实现）
    virtual std::string GetElementType() const = 0;
    
    // 基本属性
    std::string id;
    std::string name;
    std::string specialType;
    TitleDetectionInfo titleDetection;
    
    // 组件管理
    /**
     * 获取指定类型的组件
     * @tparam T 组件类型
     * @return 组件指针，如果不存在则返回 nullptr
     */
    template<typename T>
    std::shared_ptr<T> GetComponent() const;
    
    /**
     * 添加组件
     * @param component 组件指针
     */
    void AddComponent(std::shared_ptr<IElementComponent> component);
    
    /**
     * 移除组件
     * @param componentType 组件类型名称
     */
    void RemoveComponent(const std::string& componentType);
    
    /**
     * 检查是否有指定类型的组件
     * @param componentType 组件类型名称
     * @return 是否存在
     */
    bool HasComponent(const std::string& componentType) const;
    
    /**
     * 获取所有组件
     * @return 组件列表
     */
    std::vector<std::shared_ptr<IElementComponent>> GetAllComponents() const;
    
    /**
     * 转换为JSON字符串
     * @return JSON字符串
     */
    virtual std::string ToJson() const;

    /**
     * 从 Shape 节点初始化（可选，子类根据需要重写）
     * 这里使用引用以避免对 pugi::xml_node 进行完整类型定义（前向声明即可）
     */
    virtual void InitializeFromShape(
        const pugi::xml_node& /*shapeNode*/,
        ZipArchive& /*zip*/,
        ComInteropFontSizeReader* /*comInteropReader*/ = nullptr,
        int /*slideIndex*/ = -1
    ) {}

protected:
    // 组件存储（类型名称 -> 组件指针）
    std::unordered_map<std::string, std::shared_ptr<IElementComponent>> components_;
};

// 模板方法实现
template<typename T>
std::shared_ptr<T> BaseElement::GetComponent() const {
    // 创建临时对象以获取组件类型名称
    // 注意：这要求 T 有默认构造函数，或者我们可以使用其他方法
    // 更好的方法是让组件类提供静态方法 GetComponentTypeName()
    // 但为了简化，我们使用动态创建的方式
    auto temp = std::make_shared<T>();
    std::string componentType = temp->GetComponentType();
    
    auto it = components_.find(componentType);
    if (it != components_.end()) {
        return std::dynamic_pointer_cast<T>(it->second);
    }
    return nullptr;
}

} // namespace OfficeHelper

