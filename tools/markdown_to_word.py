import io
import json
import tempfile
from collections.abc import Generator
from typing import Any

from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage


class MarkdownToWordTool(Tool):
    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage]:
        # 调试信息：显示接收到的参数
        yield self.create_text_message(f"🔍 接收到的参数: {list(tool_parameters.keys())}")
        yield self.create_text_message(f"🔍 参数详情: {str(tool_parameters)[:200]}...")
        
        # 获取大标题参数（可选）
        main_title = tool_parameters.get("main_title", "").strip()
        
        # 尝试多种方式获取参数
        markdown_text = None
        
        # 方法1：直接获取
        if "markdown_text" in tool_parameters:
            markdown_text = tool_parameters["markdown_text"]
        
        # 方法2：尝试其他可能的键名
        if not markdown_text:
            for key in ["text", "content", "markdown", "input_text"]:
                if key in tool_parameters and tool_parameters[key]:
                    markdown_text = tool_parameters[key]
                    yield self.create_text_message(f"📝 从 '{key}' 参数获取到文本")
                    break
        
        # 调试信息
        yield self.create_text_message(f"📝 Markdown文本: {repr(markdown_text)[:100]}...")
        if main_title:
            yield self.create_text_message(f"📝 大标题: {main_title}")
        
        # 参数验证和处理
        if not markdown_text or markdown_text.strip() == "":
            yield self.create_text_message("❌ 错误：未找到有效的 Markdown 文本")
            yield self.create_text_message("💡 请检查以下几点：")
            yield self.create_text_message("   1. 确保在 Dify 工作流中正确填写了 'Markdown Text' 字段")
            yield self.create_text_message("   2. 如果使用变量，请确保变量有值")
            yield self.create_text_message("   3. 检查上游节点是否正确输出了文本")
            
            # 提供一个示例文本作为备用
            markdown_text = """# 示例文档

## 介绍

这是一个示例 Markdown 文档，因为没有检测到输入文本。

### 功能特性

- 支持标题转换
- 支持段落文本
- 支持列表格式

请在 Dify 工作流中正确配置输入参数。"""
            
            yield self.create_text_message("🔄 使用示例文本继续转换...")
        
        try:
            yield self.create_text_message("📝 开始转换Markdown到Word文档...")
            
            # 转换Markdown到Word
            word_bytes, stats = self._convert_markdown_to_word(markdown_text, main_title)
            
            # 创建临时文件
            with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as temp_file:
                temp_file.write(word_bytes)
                temp_file_path = temp_file.name
            
            yield self.create_text_message("✅ Word文档转换完成！")
            yield self.create_text_message(f"📄 文档解析统计：{stats}")
            yield self.create_text_message(f"📄 文档已生成，包含 {len(markdown_text.split())} 个单词")
            
            # 生成文件名：使用大标题作为文件名，如果没有大标题则使用默认名称
            if main_title:
                # 清理文件名中的非法字符
                filename = main_title.strip()
                # 移除Windows和Unix文件系统中的非法字符
                illegal_chars = ['/', '\\', ':', '*', '?', '"', '<', '>', '|']
                for char in illegal_chars:
                    filename = filename.replace(char, '_')
                filename = f"{filename}.docx"
            else:
                filename = "文档.docx"
            
            # 返回文件
            yield self.create_blob_message(
                blob=word_bytes,
                meta={
                    "mime_type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    "filename": filename
                }
            )
            
        except Exception as e:
            yield self.create_text_message(f"❌ 转换失败: {str(e)}")
            raise RuntimeError(f"Failed to convert Markdown to Word: {str(e)}")
    
    def _get_default_styles(self) -> dict:
        """获取默认样式配置
        
        字体字号要求：
        - 大标题：居中，2号（22pt），方正小标宋
        - 一级标题（#）：一，黑体，三号（16pt），左对齐
        - 二级标题（##）：（一），宋体，小三号（15pt），左对齐
        - 三级标题（###）：1，宋体，小三号（15pt），左对齐
        - 四级标题（####）：（1），宋体，四号（14pt），左对齐
        - 五级标题（#####）：①，宋体，四号（14pt），左对齐
        - 六级标题（######）：a.，宋体，四号（14pt），左对齐
        - 正文：四号（14pt），宋体（中文）/Times New Roman（英文）
        """
        return {
            "main_title": {
                "font_name": "FZXiaoBiaoSong-B05S",  # 方正小标宋
                "font_name_ascii": "FZXiaoBiaoSong-B05S",
                "font_size": 22,  # 2号
                "color": "000000",
                "bold": False,
                "alignment": "center"
            },
            "h1": {
                "font_name": "SimHei",  # 黑体
                "font_name_ascii": "SimHei",
                "font_size": 16,  # 三号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "一、"  # 一级标题前缀
            },
            "h2": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "SimSun",
                "font_size": 15,  # 小三号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "（一）"  # 二级标题前缀
            },
            "h3": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "SimSun",
                "font_size": 15,  # 小三号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "1."  # 三级标题前缀
            },
            "h4": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "SimSun",
                "font_size": 14,  # 四号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "（1）"  # 四级标题前缀
            },
            "h5": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "SimSun",
                "font_size": 14,  # 四号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "①"  # 五级标题前缀
            },
            "h6": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "SimSun",
                "font_size": 14,  # 四号
                "color": "000000",
                "bold": False,
                "alignment": "left",
                "prefix": "a."  # 六级标题前缀
            },
            "body": {
                "font_name": "SimSun",  # 宋体
                "font_name_ascii": "Times New Roman",  # 英文用Times New Roman
                "font_size": 14,  # 四号
                "color": "000000",
                "bold": False,
                "alignment": "justify",
                "line_spacing": 1.5
            }
        }
    
    def _convert_markdown_to_word(self, markdown_text: str, main_title: str = "") -> tuple[bytes, str]:
        """将Markdown文本转换为Word文档"""
        try:
            from docx import Document
            from docx.shared import Inches, Pt, RGBColor, Cm
            from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
            from docx.enum.style import WD_STYLE_TYPE
            import re
            
            # 获取默认样式
            styles = self._get_default_styles()
            
            # 创建新的Word文档
            doc = Document()
            
            # 设置页面边距（符合GB/T 9704-2012党政机关公文格式标准）
            # 上：3.7cm，下：3.5cm，左：2.8cm，右：2.6cm
            sections = doc.sections
            for section in sections:
                section.top_margin = Cm(3.7)  # 3.7cm
                section.bottom_margin = Cm(3.5)  # 3.5cm
                section.left_margin = Cm(2.8)  # 2.8cm
                section.right_margin = Cm(2.6)  # 2.6cm
            
            # 创建自定义样式
            self._create_custom_styles(doc, styles)
            
            # 如果有大标题，先添加大标题
            if main_title:
                self._add_main_title(doc, main_title, styles['main_title'])
                # 添加一个空行
                doc.add_paragraph()
            
            # 初始化标题计数器
            self.h1_counter = 0
            self.h2_counter = 0
            self.h3_counter = 0
            self.h4_counter = 0
            self.h5_counter = 0
            self.h6_counter = 0
            
            # 解析Markdown - 处理转义的换行符
            # 先处理可能的转义换行符
            if '\\n' in markdown_text:
                markdown_text = markdown_text.replace('\\n', '\n')
            
            lines = markdown_text.split('\n')
            
            # 统计解析结果
            h1_count = h2_count = h3_count = h4_count = h5_count = h6_count = para_count = 0
            
            for line in lines:
                line = line.strip()
                if not line:
                    # 添加空段落
                    doc.add_paragraph()
                    continue
                
                # 跳过图表占位符
                if line.startswith('[图表位置：') and line.endswith(']'):
                    continue
                
                # 处理标题（支持有空格和无空格的格式）
                if line.startswith('######'):
                    # 六级标题
                    title_text = line[6:].strip()
                    self._add_heading(doc, title_text, 6, styles['h6'])
                    h6_count += 1
                elif line.startswith('#####'):
                    # 五级标题
                    title_text = line[5:].strip()
                    self._reset_counters_below(5)  # 重置下级计数器
                    self._add_heading(doc, title_text, 5, styles['h5'])
                    h5_count += 1
                elif line.startswith('####'):
                    # 四级标题
                    title_text = line[4:].strip()
                    self._reset_counters_below(4)  # 重置下级计数器
                    self._add_heading(doc, title_text, 4, styles['h4'])
                    h4_count += 1
                elif line.startswith('###'):
                    # 三级标题
                    title_text = line[3:].strip()
                    self._reset_counters_below(3)  # 重置下级计数器
                    self._add_heading(doc, title_text, 3, styles['h3'])
                    h3_count += 1
                elif line.startswith('##'):
                    # 二级标题
                    title_text = line[2:].strip()
                    self._reset_counters_below(2)  # 重置下级计数器
                    self._add_heading(doc, title_text, 2, styles['h2'])
                    h2_count += 1
                elif line.startswith('#'):
                    # 一级标题
                    title_text = line[1:].strip()
                    self._reset_counters_below(1)  # 重置下级计数器
                    self._add_heading(doc, title_text, 1, styles['h1'])
                    h1_count += 1
                # 处理图片
                elif re.match(r'!\[.*?\]\(.*?\)', line):
                    self._add_image(doc, line)
                # 处理列表
                elif line.startswith('- ') or line.startswith('* ') or re.match(r'^\d+\. ', line):
                    self._add_list_item(doc, line, styles['body'])
                # 处理普通段落
                else:
                    self._add_paragraph(doc, line, styles['body'])
                    para_count += 1
            
            # 生成统计信息
            stats = f"H1({h1_count})、H2({h2_count})、H3({h3_count})、H4({h4_count})、H5({h5_count})、H6({h6_count})、段落({para_count})"
            
            # 保存到字节流
            doc_bytes = io.BytesIO()
            doc.save(doc_bytes)
            doc_bytes.seek(0)
            return doc_bytes.getvalue(), stats
            
        except ImportError as e:
            if 'docx' in str(e):
                raise ImportError("缺少必要的库，请安装：pip install python-docx")
            else:
                raise ImportError(f"缺少必要的库: {str(e)}")
        except Exception as e:
            raise RuntimeError(f"转换过程中出错: {str(e)}")
    
    def _create_custom_styles(self, doc, styles: dict):
        """创建自定义样式"""
        try:
            from docx.shared import Pt, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
            from docx.enum.style import WD_STYLE_TYPE
            
            # 创建标题样式
            for level, style_name in [(1, 'h1'), (2, 'h2'), (3, 'h3')]:
                try:
                    style = doc.styles.add_style(f'Custom Heading {level}', WD_STYLE_TYPE.PARAGRAPH)
                    style_config = styles[style_name]
                    
                    # 设置字体
                    font = style.font
                    font.name = style_config.get('font_name', 'SimSun')
                    font.size = Pt(style_config.get('font_size', 12))
                    font.bold = style_config.get('bold', False)
                    
                    # 设置颜色
                    color_hex = style_config.get('color', '000000')
                    if len(color_hex) == 6:
                        r = int(color_hex[0:2], 16)
                        g = int(color_hex[2:4], 16)
                        b = int(color_hex[4:6], 16)
                        font.color.rgb = RGBColor(r, g, b)
                    
                    # 设置对齐方式
                    alignment = style_config.get('alignment', 'left')
                    if alignment == 'center':
                        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif alignment == 'right':
                        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    else:
                        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        
                except Exception:
                    # 如果样式已存在，跳过
                    pass
            
            # 创建正文样式
            try:
                body_style = doc.styles.add_style('Custom Body', WD_STYLE_TYPE.PARAGRAPH)
                body_config = styles['body']
                
                font = body_style.font
                font.name = body_config.get('font_name', 'Microsoft YaHei')
                font.size = Pt(body_config.get('font_size', 12))
                font.bold = body_config.get('bold', False)
                
                # 设置颜色
                color_hex = body_config.get('color', '000000')
                if len(color_hex) == 6:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    font.color.rgb = RGBColor(r, g, b)
                
                # 设置段落格式
                para_format = body_style.paragraph_format
                para_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                para_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                para_format.line_spacing = body_config.get('line_spacing', 1.5)
                para_format.space_after = Pt(6)
                
            except Exception:
                pass
                
        except Exception as e:
            # 如果创建样式失败，继续使用默认样式
            pass
    
    def _add_main_title(self, doc, text: str, style_config: dict):
        """添加大标题"""
        try:
            from docx.shared import Pt, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            
            # 创建段落
            para = doc.add_paragraph()
            run = para.add_run(text)
            
            # 应用字体样式
            font_name = style_config.get('font_name', 'FZXiaoBiaoSong-B05S')
            font_name_ascii = style_config.get('font_name_ascii', font_name)
            
            run.font.name = font_name
            # 强制设置字体
            try:
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii', font_name_ascii)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', font_name)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi', font_name_ascii)
            except:
                pass
            
            run.font.size = Pt(style_config.get('font_size', 22))
            run.font.bold = style_config.get('bold', False)
            run.font.italic = False
            
            # 设置颜色
            color_hex = style_config.get('color', '000000')
            if len(color_hex) == 6:
                try:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                except ValueError:
                    pass
            
            # 设置居中对齐
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 设置段落间距
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(12)
                    
        except Exception as e:
            # 如果添加失败，添加为普通段落
            para = doc.add_paragraph(text)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    def _reset_counters_below(self, level: int):
        """重置指定级别以下的所有计数器"""
        if level <= 1:
            self.h2_counter = 0
            self.h3_counter = 0
            self.h4_counter = 0
            self.h5_counter = 0
            self.h6_counter = 0
        elif level <= 2:
            self.h3_counter = 0
            self.h4_counter = 0
            self.h5_counter = 0
            self.h6_counter = 0
        elif level <= 3:
            self.h4_counter = 0
            self.h5_counter = 0
            self.h6_counter = 0
        elif level <= 4:
            self.h5_counter = 0
            self.h6_counter = 0
        elif level <= 5:
            self.h6_counter = 0
    
    def _get_heading_number(self, level: int, style_config: dict) -> str:
        """获取标题编号 - 层级化编号，遇到上级标题时重置下级编号"""
        if level == 1:
            self.h1_counter += 1
            # 一、二、三、四、五、六、七、八、九、十
            chinese_nums = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
            if self.h1_counter <= 10:
                return f"{chinese_nums[self.h1_counter-1]}、"
            else:
                return f"{self.h1_counter}、"
        elif level == 2:
            self.h2_counter += 1
            # （一）、（二）、（三）、（四）、（五）、（六）、（七）、（八）、（九）、（十）
            chinese_nums = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
            if self.h2_counter <= 10:
                return f"（{chinese_nums[self.h2_counter-1]}）"
            else:
                return f"（{self.h2_counter}）"
        elif level == 3:
            self.h3_counter += 1
            return f"{self.h3_counter}."
        elif level == 4:
            self.h4_counter += 1
            return f"（{self.h4_counter}）"
        elif level == 5:
            self.h5_counter += 1
            # 带圈数字：①②③④⑤⑥⑦⑧⑨⑩
            circled_nums = ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩']
            if self.h5_counter <= 10:
                return circled_nums[self.h5_counter-1]
            else:
                return f"({self.h5_counter})"
        elif level == 6:
            self.h6_counter += 1
            # 小写字母：a. b. c. ...
            if self.h6_counter <= 26:
                return f"{chr(96 + self.h6_counter)}."  # 96 + 1 = 97 = 'a'
            else:
                return f"{self.h6_counter}."
        return ""
    
    def _add_heading(self, doc, text: str, level: int, style_config: dict):
        """添加标题（带自动编号）"""
        try:
            from docx.shared import Pt, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            
            # 获取标题编号
            heading_number = self._get_heading_number(level, style_config)
            
            # 创建段落而不是使用Word的标题样式，以便更好地控制格式
            para = doc.add_paragraph()
            
            # 添加编号和标题文本
            full_text = f"{heading_number}{text}"
            run = para.add_run(full_text)
            
            # 应用字体样式
            font_name = style_config.get('font_name', 'SimSun')
            font_name_ascii = style_config.get('font_name_ascii', font_name)
            
            run.font.name = font_name
            # 强制设置字体
            try:
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii', font_name_ascii)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', font_name)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi', font_name_ascii)
            except:
                pass
            
            run.font.size = Pt(style_config.get('font_size', 14))
            run.font.bold = style_config.get('bold', False)
            run.font.italic = False
            
            # 设置颜色
            color_hex = style_config.get('color', '000000')
            if len(color_hex) == 6:
                try:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                except ValueError:
                    pass  # 颜色格式错误时使用默认颜色
            
            # 设置段落对齐方式
            alignment = style_config.get('alignment', 'left')
            if alignment == 'center':
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif alignment == 'right':
                para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # 设置段落间距
            para.paragraph_format.space_before = Pt(12)
            para.paragraph_format.space_after = Pt(6)
                    
        except Exception as e:
            # 如果添加标题失败，添加为普通段落
            para = doc.add_paragraph(text)
            if para.runs:
                para.runs[0].font.bold = True
    
    def _add_paragraph(self, doc, text: str, style_config: dict):
        """添加段落"""
        try:
            from docx.shared import Pt, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
            
            # 处理粗体和斜体标记
            text = self._process_markdown_formatting(text)
            
            # 直接创建段落并手动设置样式
            para = doc.add_paragraph()
            run = para.add_run(text)
            
            # 应用字体样式（中英文混排）
            font_name = style_config.get('font_name', 'SimSun')
            font_name_ascii = style_config.get('font_name_ascii', 'Times New Roman')
            
            run.font.name = font_name
            # 强制设置字体（中文用宋体，英文用Times New Roman）
            try:
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii', font_name_ascii)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', font_name)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi', font_name_ascii)
            except:
                pass  # 如果强制设置失败，使用基本设置
            
            run.font.size = Pt(style_config.get('font_size', 12))
            run.font.bold = style_config.get('bold', False)
            
            # 设置颜色
            color_hex = style_config.get('color', '000000')
            if len(color_hex) == 6:
                try:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                except ValueError:
                    pass  # 颜色格式错误时使用默认颜色
            
            # 设置段落格式
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para_format = para.paragraph_format
            para_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            para_format.line_spacing = style_config.get('line_spacing', 1.5)
            para_format.space_after = Pt(6)
                
        except Exception as e:
            # 如果添加段落失败，添加简单文本
            doc.add_paragraph(text)
    
    def _add_list_item(self, doc, text: str, style_config: dict):
        """添加列表项"""
        try:
            import re
            from docx.shared import Inches, Pt, RGBColor
            
            # 移除列表标记
            if text.startswith('- ') or text.startswith('* '):
                clean_text = text[2:].strip()
            elif re.match(r'^\d+\. ', text):
                clean_text = re.sub(r'^\d+\. ', '', text).strip()
            else:
                clean_text = text
            
            # 添加为带缩进的段落
            para = doc.add_paragraph()
            
            # 添加项目符号
            run = para.add_run(f"• {clean_text}")
            font_name = style_config.get('font_name', 'SimSun')
            font_name_ascii = style_config.get('font_name_ascii', 'Times New Roman')
            
            run.font.name = font_name
            # 强制设置字体（中文用宋体，英文用Times New Roman）
            try:
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii', font_name_ascii)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', font_name)
                run._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi', font_name_ascii)
            except:
                pass
            
            run.font.size = Pt(style_config.get('font_size', 12))
            
            # 设置颜色
            color_hex = style_config.get('color', '000000')
            if len(color_hex) == 6:
                try:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                except ValueError:
                    pass
            
            # 设置缩进
            para.paragraph_format.left_indent = Inches(0.25)
            para.paragraph_format.space_after = Pt(3)
            
        except Exception as e:
            # 如果添加列表项失败，添加为普通段落
            self._add_paragraph(doc, text, style_config)
    
    def _process_markdown_formatting(self, text: str) -> str:
        """处理Markdown格式标记（简单处理）"""
        import re
        
        # 移除粗体标记
        text = re.sub(r'\*\*(.*?)\*\*', r'\1', text)
        text = re.sub(r'__(.*?)__', r'\1', text)
        
        # 移除斜体标记
        text = re.sub(r'\*(.*?)\*', r'\1', text)
        text = re.sub(r'_(.*?)_', r'\1', text)
        
        # 移除代码标记
        text = re.sub(r'`(.*?)`', r'\1', text)
        
        # 移除链接标记
        text = re.sub(r'\[([^\]]+)\]\([^\)]+\)', r'\1', text)
        
        return text
    
    def _add_image(self, doc, line: str):
        """添加图片到文档"""
        try:
            import re
            import os
            import requests
            from docx.shared import Inches
            from urllib.parse import urlparse
            import tempfile
            
            # 解析图片Markdown语法: ![alt text](image_url)
            match = re.match(r'!\[([^\]]*)\]\(([^\)]+)\)', line.strip())
            if not match:
                # 如果解析失败，作为普通文本处理
                para = doc.add_paragraph(line)
                return
            
            alt_text = match.group(1)
            image_url = match.group(2)
            
            # 不再单独添加图片描述，直接在占位符中显示
            
            # 尝试插入图片 - 改为更简单的占位符方式
            from docx.shared import Pt, RGBColor
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            
            try:
                # 尝试真正插入图片
                if self._is_url(image_url):
                    # 网络图片 - 尝试下载并插入
                    try:
                        self._add_image_from_url(doc, image_url, alt_text)
                    except Exception as download_error:
                        print(f"下载图片失败: {download_error}")
                        # 下载失败，创建一个图片框占位符
                        self._add_image_placeholder(doc, alt_text, image_url)
                        
                elif os.path.exists(image_url):
                    # 本地文件存在，尝试插入
                    try:
                        self._add_image_from_file(doc, image_url, alt_text)
                    except Exception as file_error:
                        print(f"插入本地图片失败: {file_error}")
                        # 插入失败，创建占位符
                        self._add_image_placeholder(doc, alt_text, image_url)
                else:
                    # 图片不存在，创建占位符
                    self._add_image_placeholder(doc, alt_text, image_url)
                    
            except Exception as e:
                print(f"图片处理完全失败: {e}")
                # 完全失败，创建简单占位符
                self._add_image_placeholder(doc, alt_text, image_url)
                
        except Exception as e:
            # 完全失败，作为普通文本处理
            para = doc.add_paragraph(line)
    
    def _is_url(self, string: str) -> bool:
        """检查字符串是否为URL"""
        try:
            from urllib.parse import urlparse
            result = urlparse(string)
            return all([result.scheme, result.netloc])
        except:
            return False
    
    def _add_image_from_url(self, doc, image_url: str, alt_text: str):
        """从URL添加图片"""
        import requests
        import tempfile
        import os
        from docx.shared import Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        try:
            print(f"正在下载图片: {image_url}")
            
            # 设置请求头，模拟浏览器
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
            }
            
            # 下载图片
            response = requests.get(image_url, timeout=30, headers=headers, verify=False)
            response.raise_for_status()
            
            print(f"图片下载成功，大小: {len(response.content)} 字节")
            
            # 获取文件扩展名
            content_type = response.headers.get('content-type', '').lower()
            if 'svg' in content_type:
                # SVG文件需要特殊处理，先转换为PNG
                ext = '.svg'
            elif 'jpeg' in content_type or 'jpg' in content_type:
                ext = '.jpg'
            elif 'png' in content_type:
                ext = '.png'
            elif 'gif' in content_type:
                ext = '.gif'
            else:
                # 从URL推断扩展名
                if image_url.lower().endswith('.svg'):
                    ext = '.svg'
                elif image_url.lower().endswith('.png'):
                    ext = '.png'
                elif image_url.lower().endswith('.jpg') or image_url.lower().endswith('.jpeg'):
                    ext = '.jpg'
                else:
                    ext = '.png'  # 默认
            
            # 保存到临时文件
            with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as temp_file:
                temp_file.write(response.content)
                temp_path = temp_file.name
            
            try:
                # SVG文件需要特殊处理
                if ext == '.svg':
                    print("检测到SVG文件，尝试直接插入...")
                    # 对于SVG，我们创建一个更好的占位符
                    self._add_image_placeholder(doc, alt_text, image_url, is_svg=True)
                else:
                    # 插入图片
                    print(f"插入图片: {temp_path}")
                    para = doc.add_paragraph()
                    run = para.add_run()
                    run.add_picture(temp_path, width=Inches(6))  # 5英寸宽度
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    
                    # 不添加图片说明（已注释掉）
                    # if alt_text:
                    #     caption_para = doc.add_paragraph()
                    #     caption_run = caption_para.add_run(f"图 {alt_text}")
                    #     caption_run.font.name = "Microsoft YaHei"
                    #     caption_run.font.size = Pt(10)
                    #     caption_run.font.italic = True
                    #     caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    
                    print("图片插入成功!")
                    
            finally:
                # 清理临时文件
                try:
                    os.unlink(temp_path)
                except:
                    pass
                    
        except Exception as e:
            print(f"图片下载或插入失败: {str(e)}")
            raise Exception(f"无法从URL加载图片: {str(e)}")
    
    def _add_image_from_file(self, doc, image_path: str, alt_text: str):
        """从本地文件添加图片"""
        from docx.shared import Inches
        
        try:
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            
            para = doc.add_paragraph()
            run = para.add_run()
            run.add_picture(image_path, width=Inches(4))  # 4英寸宽度
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception as e:
            raise Exception(f"无法加载本地图片: {str(e)}")
    
    def _add_image_placeholder(self, doc, alt_text: str, image_url: str, is_svg: bool = False):
        """添加图片占位符"""
        from docx.shared import Pt, RGBColor, Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.shared import OxmlElement, qn
        
        try:
            # 创建一个带边框的图片占位符
            para = doc.add_paragraph()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加图片框
            run = para.add_run()
            
            # 创建一个文本框来模拟图片区域
            placeholder_text = f"📊 {alt_text}" if alt_text else "📊 图表"
            if is_svg:
                placeholder_text = f"📈 {alt_text} (SVG图表)"
            
            # 设置占位符样式
            run.add_text(placeholder_text)
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(16)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 102, 204)  # 蓝色
            
            # 不添加图片来源信息和分隔线（已注释掉）
            # doc.add_paragraph()
            # 
            # info_para = doc.add_paragraph()
            # info_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # info_run = info_para.add_run(f"图片来源: {image_url[:80]}{'...' if len(image_url) > 80 else ''}")
            # info_run.font.name = "Microsoft YaHei"
            # info_run.font.size = Pt(9)
            # info_run.font.color.rgb = RGBColor(128, 128, 128)  # 灰色
            # info_run.font.italic = True
            # 
            # separator_para = doc.add_paragraph()
            # separator_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # separator_run = separator_para.add_run("─" * 50)
            # separator_run.font.color.rgb = RGBColor(200, 200, 200)  # 浅灰色
            
        except Exception as e:
            # 如果创建占位符失败，创建最简单的文本
            para = doc.add_paragraph()
            run = para.add_run(f"[图表: {alt_text}]")
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(12)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
