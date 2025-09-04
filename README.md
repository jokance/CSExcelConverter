# C# Excel导出工具

这是一个用于从Excel文件导出C#代码的工具，支持将Excel数据转换为字典和常量格式。

## 功能特性

- 支持Dict模式：将Excel数据导出为C#字典
- 支持Const模式：将Excel数据导出为C#常量
- 支持分别导出到客户端(c)、服务端(s)或两者(cs)
- 支持多种数据类型：int、float、double、bool、string、list
- 通过#Setting工作表配置导出规则

## Excel文件格式

### #Setting工作表配置

| 列 | 说明 | 示例 |
|---|---|---|
| 第1列 | 导出端 | c(客户端), s(服务端), cs(两者) |
| 第2列 | 导出模式 | dict, const |
| 第3列 | Sheet映射 | camera=CAMERA,item=ITEM (dict模式)<br>constants (const模式) |
| 第4列 | 输出文件名 | Config.cs |
| 第5列 | 额外参数 | (预留) |

### Dict模式工作表格式

| 行 | 说明 | 示例 |
|---|---|---|
| 第1行 | 说明文字 | ID, 名称, 数量, 价格 |
| 第2行 | 字段名 | id, name, count, price |
| 第3行 | 数据类型 | int, string, int, float |
| 第4行 | 导出端 | cs, c, s, cs |
| 第5行+ | 数据行 | 1, "道具1", 10, 9.99 |

### Const模式工作表格式

| 列 | 说明 | 示例 |
|---|---|---|
| 第1列 | 常量名 | MAX_LEVEL |
| 第2列 | 导出端 | cs |
| 第3列 | 数据类型 | int |
| 第4列 | 常量值 | 100 |

## 使用方法

```bash
# 编译项目
dotnet build

# 运行工具
dotnet run config.xlsx ./output

# 或者使用编译后的exe
CSExcelConverter.exe config.xlsx ./output
```

## 输出结构

```
output/
├── client/          # 客户端代码
│   └── Config.cs
└── server/          # 服务端代码
    └── Config.cs
```

## 示例输出

### Dict模式输出示例
```csharp
using System.Collections.Generic;

namespace GameConfig
{
    public static class ConfigData
    {
        public static readonly Dictionary<int, Dictionary<string, object>> CAMERA = new()
        {
            [1] = new Dictionary<string, object>
            {
                ["name"] = "主摄像机",
                ["fov"] = 60.0f,
            },
        };
    }
}
```

### Const模式输出示例
```csharp
namespace GameConfig
{
    public static class Constants
    {
        public static readonly int MAX_LEVEL = 100;
        public static readonly string GAME_VERSION = "1.0.0";
    }
}
```

## 依赖库

- EPPlus: 用于读取Excel文件
- .NET 6.0: 运行时环境