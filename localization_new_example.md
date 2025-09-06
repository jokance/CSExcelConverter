# 新本地化系统示例

## 全局配置示例

首先需要设置全局本地化配置：

```csharp
var globalConfig = new GlobalConfig
{
    // 基础配置
    BaseOutputPath = "./output",
    ClientSubDirectory = "client", 
    ServerSubDirectory = "server",
    
    // 本地化配置
    SupportedLanguages = "en,zh,ja",               // 支持的语言
    DefaultLocalizationMode = LocalizationMode.TextId,  // 默认本地化模式
    PrimaryLanguage = "en",                        // 主语言（Excel中使用的语言）
    LocalizationOutputPath = "Localization"       // 翻译文件输出目录
};
```

## Excel配置示例

### #Setting工作表
| Target | Mode | Mappings | FileName | ExtraParams | Sources | LocalizationMode |
|--------|------|----------|----------|-------------|---------|------------------|
| cs     | dict | Items    | Items.cs |             |         |                  |

**注意**: 不再需要在#Setting中配置Locales，语言配置已移到全局配置中。

### Items工作表
| 描述     | 字段名 | 类型 | 目标 | 数据1        | 数据2         | 数据3        |
|----------|--------|------|------|--------------|---------------|--------------|
| 物品ID   | id     | int  | cs   | 1            | 2             | 3            |
| 物品名称 | name   | text | cs   | Sword        | Shield        | apple#company|
| 物品描述 | desc   | text | cs   | Sharp blade  | Protective gear| Tech company |
| 价格     | price  | int  | cs   | 100          | 150           | 1000         |

**注意**: 第3行数据展示了后缀标识的用法，`apple#company`会生成不同于普通`apple`的TextId。

## 生成的文件结构

```
output/
├── client/
│   └── Items.cs                    # 生成的C#代码
├── TextIds.json                    # 文本ID映射表
└── Localization/
    ├── Translations_EN.json        # 英文翻译模板
    ├── Translations_ZH.json        # 中文翻译模板
    └── Translations_JA.json        # 日文翻译模板
```

## 生成的C#代码 (Items.cs)

```csharp
using System.Collections.Generic;
using System.Collections.Immutable;
using CSExcelConverter.Models;

namespace GameConfig
{
    public static class Items
    {
        public static readonly Dictionary<int, Dictionary<string, object>> ITEMS = new()
        {
            [1] = new Dictionary<string, object>
            {
                ["name"] = "T8B7C4D2F",    // Hash of "Sword"
                ["desc"] = "TA1B2C3D4",   // Hash of "Sharp blade"
                ["price"] = 100,
            },
            [2] = new Dictionary<string, object>
            {
                ["name"] = "T5E6F7A8B",   // Hash of "Shield"
                ["desc"] = "T9F8E7D6C",  // Hash of "Protective gear"
                ["price"] = 150,
            },
            [3] = new Dictionary<string, object>
            {
                ["name"] = "TC7D6E5F4",  // Hash of "apple#company" (different from plain "apple")
                ["desc"] = "TB9A8C7D6",  // Hash of "Tech company"
                ["price"] = 1000,
            },
        };

        public static string GetText(string textId, params object[] args)
        {
            return LocalizationService.Instance.GetText(textId, textId, args);
        }

        public static string GetText(string textId, string defaultText, params object[] args)
        {
            return LocalizationService.Instance.GetText(textId, defaultText, args);
        }
    }
}
```

## 翻译文件示例 (Translations_ZH.json)

```json
{
    "$meta": {
        "Language": "zh",
        "GeneratedTime": "2025-01-20 10:30:00",
        "TotalEntries": 4,
        "Instructions": [
            "请将右侧的原文翻译为对应的目标语言",
            "保持占位符 {0}, {1} 等不变", 
            "如果不需要翻译某个条目，可以删除该行或设置为空字符串"
        ]
    },
    "T8B7C4D2F": {
        "original": "Sword",
        "translation": "剑",
        "context": "Items.name",
        "note": "Row 5"
    },
    "T5E6F7A8B": {
        "original": "Shield", 
        "translation": "盾",
        "context": "Items.name",
        "note": "Row 6"
    },
    "TC7D6E5F4": {
        "original": "apple",
        "translation": "苹果公司",
        "context": "Items.name (suffix: company)",
        "note": "Row 7 - 上下文特定翻译"
    },
    "TA1B2C3D4": {
        "original": "Sharp blade",
        "translation": "锋利的刀刃",
        "context": "Items.desc",
        "note": "Row 5"
    },
    "T9F8E7D6C": {
        "original": "Protective gear",
        "translation": "防护装备", 
        "context": "Items.desc",
        "note": "Row 6"
    },
    "TB9A8C7D6": {
        "original": "Tech company",
        "translation": "科技公司",
        "context": "Items.desc",
        "note": "Row 7"
    }
}
```

## 游戏代码使用示例

### 初始化本地化服务
```csharp
// 在游戏启动时初始化
LocalizationService.Instance.Initialize("./Localization", "en", "en");

// 设置当前语言
LocalizationService.Instance.CurrentLanguage = "zh";
```

### 获取本地化文本
```csharp
// 方法1: 使用生成的帮助方法
var itemId = 1;
var itemName = Items.GetText((string)Items.ITEMS[itemId]["name"]);
var itemDesc = Items.GetText((string)Items.ITEMS[itemId]["desc"]);

// 方法2: 直接使用本地化服务
var textId = (string)Items.ITEMS[itemId]["name"];
var itemName = LocalizationService.Instance.GetText(textId, "Unknown Item");

// 方法3: 使用扩展方法
var itemName = textId.Localize("Unknown Item");

// 带格式化参数的文本
var message = "LEVEL_UP_MESSAGE".Localize("Level {0} unlocked!", newLevel);
```

### 动态语言切换
```csharp
// 切换到中文
LocalizationService.Instance.CurrentLanguage = "zh";

// 检查翻译是否存在
if (LocalizationService.Instance.HasTranslation("ITEMS_NAME_SWORD", "zh"))
{
    var chineseName = "ITEMS_NAME_SWORD".Localize();
}

// 获取统计信息
var stats = LocalizationService.Instance.GetStats();
Console.WriteLine($"支持语言: {string.Join(", ", stats.SupportedLanguages)}");
```

## 优势对比

### 旧方案 (JSON嵌入式)
- ❌ Excel中需要写复杂的JSON格式
- ❌ 所有语言都嵌入在代码中，文件很大
- ❌ 添加新语言需要重新生成代码
- ❌ 翻译人员需要修改Excel文件

### 新方案 (TextId模式)  
- ✅ Excel中只写主语言文本，简单直观
- ✅ 代码文件小，只包含文本ID
- ✅ 运行时动态切换语言，无需重新编译
- ✅ 翻译人员只需要处理JSON文件
- ✅ 支持热重载，开发时可即时查看翻译效果
- ✅ 自动生成文本ID，避免重复和冲突
- ✅ 增量更新，已有翻译不会丢失

## 工作流程

1. **全局配置**: 设置支持的语言列表和本地化模式
2. **配置Excel**: 使用`text`类型标记需要本地化的字段
3. **生成代码**: 运行CSExcelConverter，获得C#代码和翻译模板
4. **提供翻译**: 将翻译模板发给翻译人员
5. **集成翻译**: 将完成的翻译文件放入Localization目录
6. **游戏运行**: 初始化本地化服务，享受多语言支持

## Hash TextId 和后缀标识优势

### 🎯 **Hash TextId 的优势**
✅ **一致性**: 相同文本在所有表格中使用相同的TextId和翻译  
✅ **去重效果**: 自动合并相同文本的翻译工作，减少翻译成本  
✅ **稳定性**: TextId基于内容hash，不会因为位置变化而改变  
✅ **冲突安全**: SHA-256确保不同文本有不同的hash值  

### 🏷️ **后缀标识的威力**
✅ **上下文区分**: `apple` vs `apple#company` 实现不同翻译  
✅ **灵活控制**: 只在需要时添加后缀，大多数文本仍然共享翻译  
✅ **语义清晰**: 后缀提供上下文信息，帮助翻译人员理解  

### 📝 **实际应用场景**
- **按钮文本**: `OK` vs `OK#dialog` vs `OK#confirm`
- **状态词汇**: `close` vs `close#door` vs `close#application`  
- **通用词汇**: `apple` vs `apple#fruit` vs `apple#company`
- **操作动词**: `delete` vs `delete#file` vs `delete#account`

## 系统优势总结

✅ **配置更简洁**: 语言配置全局化，避免重复设置
✅ **Excel更简单**: 不再需要在每个导出配置中设置语言
✅ **翻译共享**: 相同文本自动共享翻译，减少重复工作
✅ **上下文支持**: 后缀标识支持特殊情况的不同翻译
✅ **维护性更好**: Hash-based ID稳定可靠，易于管理