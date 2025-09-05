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