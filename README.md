# Markdown to Word 转换器

这是一个 Dify 工具插件，可以将 Markdown 文本转换为 Word 文档（.docx 格式），支持自定义样式配置。

# 调试

python -m main

## 功能特性

- 支持 Markdown 文本到 Word 文档（.docx）的转换
- 自定义样式配置：
  - 一级标题（H1）样式设置
  - 二级标题（H2）样式设置
  - 三级标题（H3）样式设置
  - 正文样式设置
- 支持字体、字号、颜色自定义
- 内置现代化的默认样式（微软雅黑字体）
- 专业的公文格式页面布局
- 支持列表、段落等基本格式

## 使用方法

1. 在 Dify 平台中安装此插件
2. 在工作流中添加"Markdown to Word"工具
3. 输入你的 Markdown 文本内容
4. （可选）提供 JSON 格式的样式配置
5. 工具将返回转换后的 Word 文档文件

## 样式配置示例

如果不提供样式配置，将使用现代化的默认样式（微软雅黑字体）。你也可以提供自定义样式：

```json
{
  "h1": {
    "font_name": "Microsoft YaHei",
    "font_size": 18,
    "color": "000000",
    "bold": true,
    "alignment": "center"
  },
  "h2": {
    "font_name": "Microsoft YaHei",
    "font_size": 16,
    "color": "000000",
    "bold": true,
    "alignment": "left"
  },
  "h3": {
    "font_name": "Microsoft YaHei",
    "font_size": 14,
    "color": "000000",
    "bold": true,
    "alignment": "left"
  },
  "body": {
    "font_name": "Microsoft YaHei",
    "font_size": 12,
    "color": "000000",
    "bold": false,
    "alignment": "justify",
    "line_spacing": 1.5
  }
}
```

## 支持的格式

- **输入格式**: Markdown 文本
- **输出格式**: Word 文档（.docx）

## 默认样式说明

本工具内置了现代化的默认样式：

- **字体**: 微软雅黑（Microsoft YaHei）- 现代清晰易读
- **一级标题**: 18 号字，加粗，居中对齐
- **二级标题**: 16 号字，加粗，左对齐
- **三级标题**: 14 号字，加粗，左对齐
- **四级标题**: 13 号字，加粗，左对齐
- **正文**: 12 号字，1.5 倍行距，两端对齐
- **页面边距**: 上下 1 英寸，左右 1.25 英寸

## 技术实现

- 使用 python-docx 库生成 Word 文档
- 支持自定义样式和格式设置
- 智能解析 Markdown 语法
- 专业的文档布局和格式

## 安装要求

- Python 3.12+
- dify_plugin >= 0.4.3
- python-docx >= 0.8.11
- markdown >= 3.4.0
- beautifulsoup4 >= 4.9.0

## 打包插件

需前往插件项目的上一级目录，运行以下插件打包命令：

```bash
dify plugin package ./markdown_to_word
```

## 注意事项

- 输出格式为 .docx 格式的 Word 文档
- 默认样式专为学术和军用单位优化
- 支持基本的 Markdown 语法（标题、段落、列表等）
- 复杂的 Markdown 语法会被简化处理

**Author:** xiao-zhang  
**Version:** 0.0.1  
**Type:** tool
