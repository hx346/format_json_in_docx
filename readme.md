# JSON 格式化与高亮化展示 (JSON Formatter and Syntax Highlighting in Word)

## 项目概述
该项目旨在从 Word 文档中提取和格式化 JSON 数据，使用 Python 脚本将 JSON 数据以美观且易于阅读的方式呈现。它能在 Word 中实现 JSON 语法高亮，区分字段和值，并处理常见的 JSON 错误。

## 功能
- 自动从 Word 文档中提取 JSON 数据。
- 格式化 JSON，支持缩进、换行，并进行语法高亮。
- 识别并纠正 JSON 错误（如括号不匹配、缺少逗号等）。
- 支持自定义颜色样式：字段和值使用不同颜色，数字、布尔值和 null 使用特定颜色。
- 处理 JSON 格式错误，允许逐步修正。

## 安装与依赖
确保你已安装以下 Python 依赖：

```bash
pip install python-docx
```

## 使用方法 (Usage)

1. **准备工作 (Prepare the files)**:
   将你要处理的 Word 文件放置在项目目录下。

2. **运行脚本 (Run the script)**:
   使用以下命令运行脚本：

   Run the script using the following command:

   ```bash
   python format_json_in_docx.py
   ```

   脚本将会读取指定路径的 Word 文档，格式化其中的 JSON 数据，并保存为新的 Word 文件。生成的文件会加上时间戳。

   The script will read the specified Word document, format the JSON data, and save it as a new Word file. The generated file will have a timestamp added to its name.

## 脚本详情 (Script Details)

`format_json_in_docx.py` 脚本实现了以下功能：

The `format_json_in_docx.py` script performs the following functions:

* 解析 Word 文档中的段落，识别 JSON 数据。

* 通过 `json.loads` 尝试解析 JSON 数据。

* 如果 JSON 数据有问题，尝试修正常见的错误，如缺少括号、逗号等。

* 使用不同颜色显示 JSON 的各个部分（字段、值、数字、布尔值等）。

* 结果将写回 Word 文件，并保存为新的文件。

* Parse paragraphs in Word documents to identify JSON data.

* Try to parse the JSON data using `json.loads`.

* If the JSON data has issues, attempt to fix common errors like missing brackets or commas.

* Highlight different parts of the JSON in different colors (fields, values, numbers, booleans, etc.).

* The result is written back to the Word file and saved as a new file.

### 主要函数 (Main Functions)

* `normalize_json_whitespace(s: str)`: 替换 Word 中常见的不可见空白字符为普通空格。
* `try_parse_json(raw_text: str)`: 尝试解析 JSON 数据，修正常见格式问题。
* `write_json_to_cell(cell, obj, indent: int = 0)`: 将 JSON 数据写入 Word 单元格，进行语法高亮。
* `process_elements(elements, doc: Document)`: 处理文档中的每个段落，查找并格式化 JSON 数据。

### 示例 (Example)

输入的 JSON：

```json
{
    "code": "200",
    "message": "SUCCESS",
    "data": {
        "count": 1
    },
    "traceId": "t-bdm-001"
}
```

输出将显示 JSON 内容，并为每个字段和值应用不同的颜色：

The input JSON:

```json
{
    "code": "200",
    "message": "SUCCESS",
    "data": {
        "count": 1
    },
    "traceId": "t-bdm-001"
}
```

输出 (The output):

```json
{
    "code": "200",
    "message": "SUCCESS",
    "data": {
        "count": 1
    },
    "traceId": "t-bdm-001"
}
```

### 输出文件 (Output File)

格式化后的 Word 文件会保存到 `D:/输出` 目录，文件名会根据输入文件名和当前时间戳自动生成。

The formatted Word file will be saved in the `D:/Output` directory, and the filename will be automatically generated based on the input file name and the current timestamp.

## 许可证 (License)

本项目采用 MIT 许可证，详情请参阅 LICENSE 文件。

This project is licensed under the MIT License. See the LICENSE file for details.

