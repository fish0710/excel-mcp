# Excel MCP Server

[![smithery badge](https://smithery.ai/badge/@haris-musa/excel-mcp-server)](https://smithery.ai/server/@haris-musa/excel-mcp-server)

A Model Context Protocol (MCP) server implementation that provides Excel file manipulation capabilities without requiring Microsoft Excel installation. This server enables workbook creation, data manipulation, formatting, and advanced Excel features.

## Requirements

-   Python 3.10+
-   MCP SDK 1.2.0+
-   OpenPyXL 3.1.2+

## Components

### Resources

The server provides Excel workbook manipulation through OpenPyXL:

-   Creates and modifies Excel workbooks
-   Manages worksheets and ranges
-   Handles formatting and styles
-   Supports charts and pivot tables

### Tools

This server provides a comprehensive set of Excel manipulation tools. For detailed documentation of all available tools, their parameters, and usage examples, please refer to [TOOLS.md](TOOLS.md).

The tools include capabilities for:

-   Workbook and worksheet management
-   Data reading and writing
-   Formatting and styling
-   Charts and visualizations
-   Pivot tables and data analysis

See [TOOLS.md](TOOLS.md) for complete documentation.

## Features

-   Full Excel Support: Comprehensive Excel functionality
-   Data Manipulation: Read, write, and transform data
-   Advanced Features: Charts, pivot tables, and formatting
-   Error Handling: Comprehensive error handling with clear messages

## Usage

### Environment Configuration

The server can be configured using the following environment variables:

-   `EXCEL_FILES_PATH`: Directory where Excel files will be stored (default: `./excel_files`)

You can set this in different ways:

Windows CMD:

```cmd
set EXCEL_FILES_PATH=C:\path\to\excel\files
uv run excel-mcp-server
```

Windows PowerShell:

```powershell
$env:EXCEL_FILES_PATH="C:\path\to\excel\files"
uv run excel-mcp-server
```

Linux/MacOS:

```bash
export EXCEL_FILES_PATH=/path/to/excel/files
uv run excel-mcp-server
```

Or in Claude Desktop config:

```json
{
    "mcpServers": {
        "excel": {
            "command": "uv run excel-mcp-server",
            "transport": "sse",
            "env": {
                "EXCEL_FILES_PATH": "/path/to/excel/files"
            }
        }
    }
}
```

### Starting the Server

Start the server:

```bash
uv run excel-mcp-server
```

The server will start in SSE mode and wait for connections from MCP clients.

### Connecting in Cursor IDE

After starting the server, connect to the SSE endpoint in Cursor IDE:

```
http://localhost:8000/sse
```

The Excel MCP tools will be available through the agent.

For available tools and their usage, please refer to [TOOLS.md](TOOLS.md).

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 新增功能和性能改进

我们现在使用 pandas 和 numpy 等高性能库来优化 Excel 文件的处理和分析，相比单纯使用 openpyxl，性能提升显著，尤其是在处理大型数据集时。

### 主要优化和新增功能：

1. **高性能数据读取和写入**

    - 使用 pandas 读取和写入 Excel 数据，相比 openpyxl 性能更好
    - 支持批量处理大数据集

2. **数据分析功能**

    - 基本统计分析（均值、最大值、最小值等）
    - 相关性分析
    - 数据分布直方图
    - 数据透视分析

3. **数据格式转换**

    - Excel 转 CSV
    - Excel 转 JSON
    - Excel 转 HTML
    - Excel 转 Parquet（高性能列式存储格式）
    - Excel 转 Feather（快速数据交换格式）

4. **批量公式处理**
    - 批量应用多个公式
    - 数组公式支持
    - 使用 pandas 进行快速计算

## 安装

确保你已经安装了 Python 3.10 或更高版本。

1. 克隆本仓库：

```bash
git clone <repository-url>
cd excel-mcp
```

2. 安装依赖：

```bash
pip install -e .
```

## 环境变量

服务器使用以下环境变量：

-   `EXCEL_FILES_PATH`：Excel 文件存储的路径。默认为`./excel_files`。

## 启动服务器

```bash
excel-mcp-server
```

或者

```bash
python -m excel_mcp
```

## 工具函数

服务器提供以下工具函数：

### 工作簿操作

-   `create_workbook`：创建新的 Excel 工作簿
-   `get_workbook_metadata`：获取工作簿的元数据

### 工作表操作

-   `create_worksheet`：创建新的工作表
-   `copy_worksheet`：复制工作表
-   `delete_worksheet`：删除工作表
-   `rename_worksheet`：重命名工作表

### 单元格和区域操作

-   `merge_cells`：合并单元格
-   `unmerge_cells`：取消合并单元格
-   `copy_range`：复制单元格区域
-   `delete_range`：删除单元格区域
-   `format_range`：格式化单元格区域

### 数据操作

-   `read_data_from_excel`：从 Excel 中读取数据
-   `write_data_to_excel`：向 Excel 写入数据
-   `batch_process_excel_data`：批量处理 Excel 数据（过滤、转换、聚合、排序）
-   `convert_excel_format`：将 Excel 转换为其他格式
-   `analyze_excel_data`：对 Excel 数据进行统计分析

### 公式操作

-   `apply_formula`：应用公式到单元格
-   `validate_formula_syntax`：验证公式语法
-   `batch_apply_excel_formulas`：批量应用多个公式到不同单元格
-   `apply_array_excel_formula`：将数组公式应用到单元格区域
-   `calculate_with_pandas_excel`：使用 pandas 进行高性能计算

### 图表和数据可视化

-   `create_chart`：创建图表
-   `create_pivot_table`：创建数据透视表

### 验证函数

-   `validate_excel_range`：验证 Excel 范围是否存在

### 远程处理

-   `process_excel_from_url`：从 URL 下载 Excel 文件并处理

## 依赖项

-   Python 3.10+
-   mcp[cli] >= 1.2.0
-   openpyxl >= 3.1.2
-   requests >= 2.28.0
-   pandas >= 2.0.0
-   numpy >= 1.24.0
-   xlsxwriter >= 3.1.0
-   pyarrow >= 14.0.0

## 许可证

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
