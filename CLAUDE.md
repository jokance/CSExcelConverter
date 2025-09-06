# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

CSExcelConverter is a C# Excel configuration export tool that converts Excel data into efficient C# code with dictionary mappings, nested dictionaries, and constants. It supports multiple export modes (Dict, Const, MulDict) and client/server separation.

## Common Commands

### Build and Run
```bash
# Build the project
dotnet build

# Run with command line arguments
dotnet run config.xlsx
dotnet run config.xlsx ./output
dotnet run config.xlsx ./output frontend backend

# Run interactively (no arguments)
dotnet run
```

### Development
```bash
# Restore dependencies
dotnet restore

# Clean build artifacts
dotnet clean

# Run with specific test file
dotnet run test_immutable_list.xlsx ./test_output
```

## Architecture Overview

### Core Components

- **Program.cs**: Entry point with interactive CLI and command-line processing
- **CommandLineProcessor.cs**: Handles command-line argument processing and orchestrates the conversion workflow
- **Services/ExcelReader.cs**: Reads Excel files using EPPlus library, parses #Setting sheet and data sheets
- **Services/CodeGenerator.cs**: Generates C# code for different modes (Dict/Const/MulDict)
- **Models/**: Data models for configuration and export structures

### Key Models

- **ExportConfig**: Configuration from #Setting sheet (target, mode, mappings, filename)
- **DictColumn**: Column definition with type, target, uniqueness constraints
- **ExportTarget**: Client/Server/Both enumeration
- **ExportMode**: Dict/Const/MulDict enumeration

### Data Flow

1. **Excel Reading**: ExcelReader parses #Setting sheet to get export configurations
2. **Sheet Processing**: For each configuration, reads target sheets based on mode
3. **Data Validation**: Validates column types, uniqueness constraints (#unique modifier)
4. **Code Generation**: CodeGenerator creates C# files with appropriate structures
5. **File Output**: Writes to separate client/server directories

### Export Modes

- **Dict Mode**: Creates Dictionary<key, Dictionary<string, object>> structures
- **Const Mode**: Generates static readonly constants
- **MulDict Mode**: Creates nested dictionaries with primary and secondary keys

### Type System

Supports comprehensive type system including:
- Basic types: int, float, double, bool, string
- Collections: list(T) → ImmutableArray<T>
- Dictionaries: dict(K:V) with nesting support
- Type modifiers: #unique for uniqueness validation

### Excel Structure Requirements

- **#Setting Sheet**: Required configuration sheet defining export parameters
- **Data Sheets**: Must follow 4-row header format (description, field names, types, targets)
- **Column Filtering**: Columns starting with # are automatically skipped

## PostProcess System

### Overview

The PostProcess system allows custom modification of exported data through user-defined post-processing files. This enables data transformation, validation, and addition of computed fields or helper methods.

### Usage

1. **Create PostProcess Directory**: Place custom processors in `PostProcess/` directory
2. **Naming Convention**: Use pattern `{ExportFileName}_PostProcess.cs`
   - For `InfoNpc.cs` → `InfoNpc_PostProcess.cs`
   - For `TestItems.cs` → `TestItems_PostProcess.cs`

### PostProcess Interface

Implement `IPostProcessor` interface with three methods:
- `ProcessDictData()`: Handles Dict mode data processing
- `ProcessConstData()`: Handles Const mode data processing  
- `ProcessMulDictData()`: Handles MulDict mode data processing

### Capabilities

- **Data Modification**: Modify existing field values
- **Field Addition**: Add computed fields based on existing data
- **Additional Class Members**: Add constants, properties, and helper methods
- **Custom Using Statements**: Include additional namespaces

### Two Ways to Add Class Members

#### Method 1: Dictionary-Based (Recommended)
```csharp
// Simple and clean way to add fields
result.AdditionalFields["MAX_LEVEL"] = new AdditionalField
{
    Type = "int",
    Value = 100,
    IsConstant = true,
    Comment = "最大等级限制"
};

result.AdditionalFields["NPC_NAMES"] = new AdditionalField
{
    Type = "ImmutableArray<string>",
    Value = new string[] { "张三", "李四" },
    IsReadOnly = true,
    Comment = "NPC名称列表"
};
```

#### Method 2: Traditional Line-by-Line
```csharp
// For complex methods and custom code
result.AdditionalMembers.Add("public static bool IsValid(int id)");
result.AdditionalMembers.Add("{");
result.AdditionalMembers.Add("    return id > 0;");
result.AdditionalMembers.Add("}");
```

### Example Applications

- Value transformation (e.g., modify specific records)
- Computed fields (e.g., `isAdult` based on age)
- Additional constants and helper methods
- Data validation and enrichment

## Localization System

### Overview

The localization system provides efficient multi-language support using a **text ID approach**. Instead of embedding all translations in Excel, you only write the primary language text, and the system generates text IDs for runtime translation lookup.

### Key Benefits

- ✅ **Simple Excel Editing**: Only write primary language text in Excel
- ✅ **Runtime Translation**: Dynamic language switching without rebuilding
- ✅ **Independent Translation Management**: Translators work with separate JSON files
- ✅ **Hash-based Text IDs**: Consistent, collision-resistant text identification
- ✅ **Context Disambiguation**: Same text can have different translations using suffix notation
- ✅ **Fallback Support**: Graceful handling of missing translations

### Configuration

#### Global Localization Configuration

Localization settings are configured globally, not per-export configuration. This ensures consistency across all exports.

**Program.cs or configuration file:**
```csharp
var globalConfig = new GlobalConfig
{
    SupportedLanguages = "en,zh,ja,fr",           // Supported language codes
    DefaultLocalizationMode = LocalizationMode.TextId, // Default mode for all exports
    PrimaryLanguage = "en",                       // Primary language (used in Excel)
    LocalizationOutputPath = "Localization"      // Where to generate translation files
};
```

#### #Setting Sheet Columns (Optional Override)

You can optionally override the global localization mode for specific exports:

| Column | Description | Example |
|--------|-------------|---------|
| **LocalizationMode** | Override global mode for this export | `textid`, `direct`, `embedded` (leave empty to use global default) |

#### Localization Modes

- **TextId Mode** (Recommended): Generate text IDs, translations loaded at runtime
- **Direct Mode**: Use original text directly, no localization
- **Embedded Mode**: Legacy mode with embedded translations (not recommended for new projects)

### Localized String Type: `text` or `text(language)`

Use the `text` type to define localizable string fields:

```excel
// Column type definition
text           // Uses default primary language (en)
text(zh)       // Specifies primary language as Chinese

// Excel cell data format (simple text)
"Hello World"
"你好世界"

// Context disambiguation with suffix notation
"apple"           // Will be translated as "苹果" 
"apple#company"   // Will be translated as "苹果公司"
"apple#fruit"     // Will be translated as "苹果" (if needed to be explicit)
```

#### Hash-based Text IDs

The system generates hash-based text IDs for consistent identification:

- **"Hello World"** → **T8B7C4D2F** (hash of "Hello World")
- **"apple"** → **TA1B2C3D4** (hash of "apple")  
- **"apple#company"** → **T5E6F7A8B** (hash of "apple#company")

This ensures:
- ✅ **Same text = Same ID**: Identical text across different tables shares the same translation
- ✅ **Different context = Different ID**: Using suffix notation creates distinct translations
- ✅ **Collision resistance**: SHA-256 based hashing prevents ID conflicts

### Excel Data Format

#### Example #Setting Sheet
```
| Target | Mode | Mappings | FileName | ExtraParams | Sources | LocalizationMode |
|--------|------|----------|----------|-------------|---------|------------------|
| cs     | dict | Items    | Items.cs |             |         |                  |
```

**Note**: `LocalizationMode` column is optional. If left empty, it uses the global default mode. `Locales` configuration has been moved to global settings.

#### Example Data Sheet (Items)
```
| Description | Field Name | Type     | Target | Row 1 Data          | Row 2 Data            |
|-------------|------------|----------|--------|---------------------|-----------------------|
| Item ID     | id         | int      | cs     | 1                   | 2                     |
| Item Name   | name       | text     | cs     | Sword               | Shield                |
| Description | desc       | text     | cs     | A sharp blade       | Protective gear       |
| Price       | price      | int      | cs     | 100                 | 150                   |
```

**Key Difference**: You only write the primary language text directly in Excel cells. No complex JSON formatting needed!

### Generated Code Examples

#### TextId Mode Output (Recommended)

**Generated C# Code (Items.cs):**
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
                ["name"] = "T8B7C4D2F",     // Hash of "Sword"
                ["desc"] = "TA1B2C3D4",    // Hash of "A sharp blade"
                ["price"] = 100,
            },
            [2] = new Dictionary<string, object>
            {
                ["name"] = "T5E6F7A8B",     // Hash of "Shield" 
                ["desc"] = "T9F8E7D6C",    // Hash of "Protective gear"
                ["price"] = 150,
            },
        };

        /// <summary>
        /// 获取本地化文本，如果找不到翻译则返回文本ID
        /// </summary>
        public static string GetText(string textId, params object[] args)
        {
            return LocalizationService.Instance.GetText(textId, textId, args);
        }

        /// <summary>
        /// 获取本地化文本，指定默认文本
        /// </summary>
        public static string GetText(string textId, string defaultText, params object[] args)
        {
            return LocalizationService.Instance.GetText(textId, defaultText, args);
        }
    }
}
```

#### Generated Support Files

**TextIds.json** (Text ID mapping):
```json
{
    "GeneratedTime": "2025-01-20 10:30:00",
    "TotalEntries": 4,
    "Entries": [
        {
            "TextId": "T8B7C4D2F",
            "OriginalText": "Sword",
            "Context": "Items.name",
            "SheetName": "Items",
            "ColumnName": "name",
            "RowIndex": 5
        },
        {
            "TextId": "TA1B2C3D4",
            "OriginalText": "A sharp blade",
            "Context": "Items.desc",
            "SheetName": "Items",
            "ColumnName": "desc",
            "RowIndex": 5
        },
        {
            "TextId": "T5E6F7A8B",
            "OriginalText": "apple",
            "Context": "Items.name (suffix: company)",
            "SheetName": "Items",
            "ColumnName": "name",
            "RowIndex": 6
        }
        // ... more entries
    ]
}
```

**Translations_ZH.json** (Translation template):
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
    "TA1B2C3D4": {
        "original": "A sharp blade",
        "translation": "锋利的刀刃",
        "context": "Items.desc", 
        "note": "Row 5"
    },
    "T5E6F7A8B": {
        "original": "apple",
        "translation": "苹果公司",
        "context": "Items.name (suffix: company)",
        "note": "Row 6 - Context-specific translation"
    }
    // ... more translations
}
```

### Using Localized Data

#### Runtime Setup
```csharp
using CSExcelConverter.Models;

// Initialize localization service at game startup
LocalizationService.Instance.Initialize(
    localizationPath: "./Localization",  // Directory containing translation JSON files
    defaultLanguage: "en",              // Default language
    fallbackLanguage: "en"              // Fallback when translation missing
);

// Change language dynamically
LocalizationService.Instance.CurrentLanguage = "zh";
```

#### In Game Code
```csharp
// Method 1: Using generated helper methods
var itemName = Items.GetText((string)Items.ITEMS[1]["name"]);

// Method 2: Using LocalizationService directly
var textId = (string)Items.ITEMS[1]["name"];
var itemName = LocalizationService.Instance.GetText(textId, "Default Text");

// Method 3: Using extension methods
var itemName = textId.Localize("Default Text");

// With formatting parameters
var message = Items.GetText("ITEMS_LEVEL_UP_MSG", "Level Up!", playerLevel, newSkill);
```

#### Language Management
```csharp
// Check available languages
var languages = LocalizationService.Instance.SupportedLanguages;

// Check if translation exists
bool hasTranslation = LocalizationService.Instance.HasTranslation("T8B7C4D2F", "zh");

// Get translation statistics
var stats = LocalizationService.Instance.GetStats();
Console.WriteLine($"Total text IDs: {stats.TotalTextIds}");
Console.WriteLine($"Current language: {stats.CurrentLanguage}");

// Reload translations (useful for hot-reloading during development)
LocalizationService.Instance.Reload("./Localization");
```

### Translation Workflow

1. **Global Configuration**: Set supported languages in your global configuration
   ```csharp
   var globalConfig = new GlobalConfig
   {
       SupportedLanguages = "en,zh,ja,fr",
       DefaultLocalizationMode = LocalizationMode.TextId,
       PrimaryLanguage = "en"
   };
   ```

2. **Excel Setup**: Use `text` type columns in your data sheets

3. **Generate Code**: Run CSExcelConverter to generate C# code and translation templates

4. **Translate**: Send `Translations_*.json` files to translators

5. **Deploy**: Include completed translation files with your game build

6. **Runtime**: Initialize LocalizationService and switch languages as needed

### Best Practices

1. **Hash-based Text IDs**: Generated from text content, ensuring consistency across builds
2. **Context Disambiguation**: Use suffix notation (`apple#company`) when same text needs different translations
3. **Shared Translations**: Identical text across tables automatically shares the same translation
4. **Suffix Usage Examples**:
   - `OK` vs `OK#button` vs `OK#dialog`
   - `apple` vs `apple#fruit` vs `apple#company`
   - `close` vs `close#door` vs `close#application`
5. **Translation Management**: Hash-based IDs remain stable, making translation management easier
6. **Performance**: Hash lookup is extremely fast for runtime translation queries

### Advanced Features

#### Custom Text ID Generation
```csharp
// TextIdManager supports custom prefixes and context handling
var textId = textIdManager.GetOrCreateTextId(
    originalText: "Hello World",
    context: "MainMenu.Welcome", 
    sheetName: "UI",
    columnName: "text",
    rowIndex: 10
);
```

#### Translation Validation
```csharp
// Built-in validation for translation completeness
var validator = new TranslationValidator();
var issues = validator.ValidateTranslations("./Localization", requiredLanguages);
foreach (var issue in issues)
{
    Console.WriteLine($"Missing: {issue.TextId} in {issue.Language}");
}
```