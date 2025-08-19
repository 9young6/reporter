"""
文档生成器模块
负责生成符合特定格式要求的Word文档，提供了一套完整的接口用于创建专业性能分析报告
"""
import docx
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
import string
from typing import Dict, List, Any, Optional
from datetime import datetime
import logging

# 尝试导入ContentTemplate类
try:
    from core.content_template import ContentTemplate
except ImportError:
    ContentTemplate = None


class DocumentGenerator:
    """
    文档生成器类
    
    用于生成符合特定格式要求的Word文档，包含多级标题、正文、表格和图片占位符等元素。
    该类自动配置了文档的页面设置和样式，使生成的文档具有统一的专业外观。
    
    主要功能：
    - 设置A4页面格式和页边距
    - 创建和应用多种文档样式（标题、正文等）
    - 添加各级标题、正文、图片和表格
    - 支持模板变量占位符，便于后续数据渲染
    - 支持从ContentTemplate配置生成文档，提高通用性
    
    使用示例：
    ```python
    # 创建文档生成器实例
    generator = DocumentGenerator()
    
    # 添加标题和内容
    generator.add_article_title("系统性能分析报告")
    generator.add_heading_1("1. 系统概述")
    generator.add_body_text("本报告分析了系统性能情况...")
    
    # 添加表格和图片占位符
    generator.add_table_placeholder("服务器信息", ["名称", "IP", "状态"])
    generator.add_image_placeholder("CPU使用率趋势")
    
    # 保存文档
    generator.save_document("output/report.docx")
    ```
    
    使用模板配置示例：
    ```python
    # 从模板配置生成文档
    from core.content_template import ContentTemplate
    
    # 创建内容模板
    template = ContentTemplate()
    template.load_from_file("templates/server_report.yaml")
    
    # 创建文档生成器并应用模板
    generator = DocumentGenerator()
    generator.generate_from_template(template, {"period": "2024年5月", "server_count": "10"})
    
    # 保存文档
    generator.save_document("output/server_report.docx")
    ```
    """
    
    def __init__(self, set_chinese_font=True):
        """
        初始化文档生成器
        
        创建一个新的Document对象，并设置好页面格式和文档样式。
        初始化完成后，文档包含以下预设样式：
        - 'Article Title': 文章标题样式（黑体三号，居中，1.5倍行距）
        - 'Author Name': 署名样式（楷体三号，右对齐）
        - 'Heading 1 Custom': 一级标题样式（黑体四号）
        - 'Heading 2 Custom': 二级标题样式（楷体四号）
        - 'Heading 3 Custom': 三级标题样式（宋体四号加粗）
        - 'Body Text Custom': 正文样式（宋体小四号，1.5倍行距）
        """
        self.doc = Document()
        self.logger = logging.getLogger(__name__)
        
        # 设置文档默认字体
        if set_chinese_font:
            self.set_chinese_font()
        
        # 初始化默认样式
        self._init_styles()
        
        self.logger.debug("文档生成器初始化完成")
    
    def set_chinese_font(self):
        """设置中文字体"""
        try:
            # 设置文档默认字体
            self.doc.styles['Normal'].font.name = 'SimSun'  # 宋体
            self.doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
            
            # 设置各级标题字体
            heading_fonts = {
                'Heading 1': 'Microsoft YaHei',  # 微软雅黑
                'Heading 2': 'Microsoft YaHei',
                'Heading 3': 'Microsoft YaHei',
                'Heading 4': 'Microsoft YaHei',
            }
            
            for style_name, font_name in heading_fonts.items():
                if style_name in self.doc.styles:
                    self.doc.styles[style_name].font.name = font_name
                    self.doc.styles[style_name]._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
            
            self.logger.debug("中文字体设置完成")
        except Exception as e:
            self.logger.warning(f"设置中文字体失败: {str(e)}")
    
    def _init_styles(self):
        """初始化文档样式"""
        try:
            # 文章标题样式
            if 'Article Title' not in self.doc.styles:
                title_style = self.doc.styles.add_style('Article Title', WD_STYLE_TYPE.PARAGRAPH)
                title_style.font.name = 'Microsoft YaHei'
                title_style.font.size = Pt(22)
                title_style.font.bold = True
                title_style.font.color.rgb = RGBColor(0, 0, 0)
                title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                title_style.paragraph_format.space_after = Pt(20)
                title_style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
            
            # 作者样式
            if 'Author' not in self.doc.styles:
                author_style = self.doc.styles.add_style('Author', WD_STYLE_TYPE.PARAGRAPH)
                author_style.font.name = 'Microsoft YaHei'
                author_style.font.size = Pt(12)
                author_style.font.italic = True
                author_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                author_style.paragraph_format.space_after = Pt(30)
                author_style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
            
            # 正文样式
            if 'Body Text Custom' not in self.doc.styles:
                body_style = self.doc.styles.add_style('Body Text Custom', WD_STYLE_TYPE.PARAGRAPH)
                body_style.font.name = 'SimSun'
                body_style.font.size = Pt(12)
                body_style.paragraph_format.space_after = Pt(10)
                body_style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
                body_style._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
            
            # 表格标题样式
            if 'Table Title' not in self.doc.styles:
                table_title_style = self.doc.styles.add_style('Table Title', WD_STYLE_TYPE.PARAGRAPH)
                table_title_style.font.name = 'Microsoft YaHei'
                table_title_style.font.size = Pt(12)
                table_title_style.font.bold = True
                table_title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                table_title_style.paragraph_format.space_before = Pt(10)
                table_title_style.paragraph_format.space_after = Pt(5)
                table_title_style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
            
            # 图表标题样式
            if 'Chart Title' not in self.doc.styles:
                chart_title_style = self.doc.styles.add_style('Chart Title', WD_STYLE_TYPE.PARAGRAPH)
                chart_title_style.font.name = 'Microsoft YaHei'
                chart_title_style.font.size = Pt(12)
                chart_title_style.font.bold = True
                chart_title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                chart_title_style.paragraph_format.space_before = Pt(10)
                chart_title_style.paragraph_format.space_after = Pt(5)
                chart_title_style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
            
            self.logger.debug("文档样式初始化完成")
        except Exception as e:
            self.logger.warning(f"初始化样式失败: {str(e)}")
    
    def add_article_title(self, title):
        """
        添加文章标题
        
        Args:
            title (str): 文章标题
        """
        try:
            paragraph = self.doc.add_paragraph(title, style='Article Title')
            self.logger.debug(f"添加文章标题: {title}")
            return paragraph
        except Exception as e:
            self.logger.error(f"添加文章标题失败: {str(e)}")
            return None
    
    def add_author_name(self, author_name):
        """
        添加作者名称
        
        Args:
            author_name (str): 作者名称
        """
        try:
            paragraph = self.doc.add_paragraph(author_name, style='Author')
            
            # 添加日期
            date_str = datetime.now().strftime("%Y年%m月%d日")
            paragraph.add_run(f"  {date_str}")
            
            self.logger.debug(f"添加作者名称: {author_name}")
            return paragraph
        except Exception as e:
            self.logger.error(f"添加作者名称失败: {str(e)}")
            return None
    
    def add_heading_1(self, text):
        """
        添加一级标题
        
        Args:
            text (str): 标题文本
        """
        try:
            heading = self.doc.add_heading(text, level=1)
            self.logger.debug(f"添加一级标题: {text}")
            return heading
        except Exception as e:
            self.logger.error(f"添加一级标题失败: {str(e)}")
            return None
    
    def add_heading_2(self, text):
        """
        添加二级标题
        
        Args:
            text (str): 标题文本
        """
        try:
            heading = self.doc.add_heading(text, level=2)
            self.logger.debug(f"添加二级标题: {text}")
            return heading
        except Exception as e:
            self.logger.error(f"添加二级标题失败: {str(e)}")
            return None
    
    def add_heading_3(self, text):
        """
        添加三级标题
        
        Args:
            text (str): 标题文本
        """
        try:
            heading = self.doc.add_heading(text, level=3)
            self.logger.debug(f"添加三级标题: {text}")
            return heading
        except Exception as e:
            self.logger.error(f"添加三级标题失败: {str(e)}")
            return None
    
    def add_body_text(self, text):
        """
        添加正文文本
        
        Args:
            text (str): 正文文本
        """
        try:
            paragraph = self.doc.add_paragraph(text, style='Body Text Custom')
            self.logger.debug(f"添加正文文本: {text[:30]}...")
            return paragraph
        except Exception as e:
            self.logger.error(f"添加正文文本失败: {str(e)}")
            return None
    
    def add_paragraph_with_style(self, text, style):
        """
        添加带样式的段落
        
        Args:
            text (str): 段落文本
            style (str): 样式名称
        """
        try:
            paragraph = self.doc.add_paragraph(text, style=style)
            self.logger.debug(f"添加带样式的段落: {text[:30]}...")
            return paragraph
        except Exception as e:
            self.logger.error(f"添加带样式的段落失败: {str(e)}")
            return None
    
    def add_image_placeholder(self, description, width_cm=8, height_cm=6):
        """
        添加图片占位符，用于后续渲染时替换为实际图片
        
        Args:
            description (str): 图片描述，用于生成图片变量名
            width_cm (float, optional): 图片宽度，单位厘米，默认为8厘米
            height_cm (float, optional): 图片高度，单位厘米，默认为6厘米
            
        Returns:
            paragraph: 返回创建的图片占位符段落对象
            
        Notes:
            生成的占位符将被转换为模板变量，格式为 "{{ description_image }}"
            其中description中的空格会被下划线替换
            
        Example:
            ```python
            generator.add_image_placeholder("CPU使用率趋势图", width_cm=10, height_cm=7)
            # 会生成占位符 {{ cpu使用率趋势图_image }}
            ```
        """
        # 添加图片描述
        p = self.doc.add_paragraph(f"图片：{description}", style='Body Text Custom')
        
        # 添加图片占位符（实际使用时会被替换为真实图片）
        p_img = self.doc.add_paragraph(f"{{{{ {description.replace(' ', '_').lower()}_image }}}}", style='Body Text Custom')
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p_img
    
    def add_table_placeholder(self, title, headers, rows=3):
        """
        添加表格占位符
        
        Args:
            title (str): 表格标题
            headers (list): 表头列表
            rows (int): 表格行数，默认为3
        """
        try:
            # 添加表格标题
            self.doc.add_paragraph(title, style='Table Title')
            
            # 创建表格
            table = self.doc.add_table(rows=rows+1, cols=len(headers))
            table.style = 'Table Grid'
            
            # 设置表头
            header_row = table.rows[0]
            for i, header in enumerate(headers):
                cell = header_row.cells[i]
                cell.text = header
                # 设置表头粗体
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
            
            # 添加空行
            self.doc.add_paragraph()
            
            self.logger.debug(f"添加表格占位符: {title}, 表头: {headers}")
            return table
        except Exception as e:
            self.logger.error(f"添加表格占位符失败: {str(e)}")
            return None
    
    def add_chart_placeholder(self, title, description=None, width=15, height=7.5):
        """
        添加图表占位符
        
        Args:
            title (str): 图表标题
            description (str): 图表描述，可选
            width (float): 图表宽度(厘米)，默认15厘米
            height (float): 图表高度(厘米)，默认7.5厘米
        """
        try:
            # 添加图表标题
            self.doc.add_paragraph(title, style='Chart Title')
            
            # 添加图表占位符框
            table = self.doc.add_table(rows=1, cols=1)
            table.style = 'Table Grid'
            
            # 设置单元格大小
            cell = table.rows[0].cells[0]
            tc = cell._tc
            tc.width = Cm(width)
            tc.height = Cm(height)
            
            # 在单元格中添加文本
            placeholder_text = f"[图表占位: {title}]"
            cell.text = placeholder_text
            
            # 居中显示占位文本
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加图表描述(如果有)
            if description:
                self.doc.add_paragraph(description)
            
            # 添加空行
            self.doc.add_paragraph()
            
            self.logger.debug(f"添加图表占位符: {title}")
            return table
        except Exception as e:
            self.logger.error(f"添加图表占位符失败: {str(e)}")
            return None
    
    def add_page_break(self):
        """添加分页符"""
        try:
            self.doc.add_page_break()
            self.logger.debug("添加分页符")
        except Exception as e:
            self.logger.error(f"添加分页符失败: {str(e)}")
    
    def add_toc(self, title="目录"):
        """
        添加目录
        
        Args:
            title (str): 目录标题，默认为"目录"
        """
        try:
            self.doc.add_heading(title, level=1)
            
            # 添加目录域代码
            paragraph = self.doc.add_paragraph()
            run = paragraph.add_run()
            
            # 添加目录域
            fld_char = OxmlElement('w:fldChar')
            fld_char.set(qn('w:fldCharType'), 'begin')
            run._r.append(fld_char)
            
            instr_text = OxmlElement('w:instrText')
            instr_text.set(qn('xml:space'), 'preserve')
            instr_text.text = 'TOC \\o "1-3" \\h \\z \\u'
            run._r.append(instr_text)
            
            fld_char = OxmlElement('w:fldChar')
            fld_char.set(qn('w:fldCharType'), 'end')
            run._r.append(fld_char)
            
            # 添加分页符
            self.add_page_break()
            
            self.logger.debug("添加目录")
            return paragraph
        except Exception as e:
            self.logger.error(f"添加目录失败: {str(e)}")
            return None
    
    def generate_from_template(self, content_template, variables=None):
        """
        根据内容模板配置生成文档
        
        Args:
            content_template: ContentTemplate对象
            variables (dict): 用于替换模板中变量的字典
            
        Returns:
            bool: 生成成功返回True，否则返回False
        """
        try:
            if variables is None:
                variables = {}
                
            # 添加文章标题
            if 'title' in content_template.template_data["report"]:
                self.add_article_title(content_template.template_data["report"]['title'])
            
            # 添加作者
            if 'author' in content_template.template_data["report"]:
                self.add_author_name(content_template.template_data["report"]['author'])
            
            # 添加目录
            self.add_toc()
            
            # 处理章节内容
            for section in content_template.get_sections():
                self._process_section(section, content_template, variables, level=1)
            
            self.logger.info("根据内容模板生成文档完成")
            return True
        except Exception as e:
            self.logger.error(f"根据内容模板生成文档失败: {str(e)}")
            return False
    
    def _process_section(self, section, content_template, variables, level=1):
        """
        处理章节
        
        Args:
            section (dict): 章节配置
            content_template: ContentTemplate对象
            variables (dict): 变量字典
            level (int): 章节级别
        """
        # 添加章节标题
        if level == 1:
            self.add_heading_1(section['title'])
        elif level == 2:
            self.add_heading_2(section['title'])
        elif level == 3:
            self.add_heading_3(section['title'])
        else:
            self.add_paragraph_with_style(section['title'], 'Heading 4')
        
        # 添加章节内容
        if 'content' in section and section['content']:
            content = self._replace_variables(section['content'], variables)
            self.add_body_text(content)
        
        # 处理表格
        if 'tables' in section and section['tables']:
            for table_id in section['tables']:
                if table_id in content_template.template_data["tables"]:
                    table_config = content_template.template_data["tables"][table_id]
                    self.add_table_placeholder(
                        table_config['title'],
                        table_config['columns']
                    )
        
        # 处理图表
        if 'charts' in section and section['charts']:
            for chart_id in section['charts']:
                if chart_id in content_template.template_data["charts"]:
                    chart_config = content_template.template_data["charts"][chart_id]
                    self.add_chart_placeholder(
                        chart_config['title'],
                        chart_config.get('description', '')
                    )
        
        # 处理子章节
        if 'subsections' in section and section['subsections']:
            for subsection in section['subsections']:
                self._process_section(subsection, content_template, variables, level=level+1)
    
    def _replace_variables(self, text, variables):
        """
        替换文本中的变量
        
        Args:
            text (str): 包含变量的文本
            variables (dict): 变量字典
            
        Returns:
            str: 替换变量后的文本
        """
        if not text or not variables:
            return text
            
        result = text
        for key, value in variables.items():
            placeholder = "{" + key + "}"
            if placeholder in result:
                result = result.replace(placeholder, str(value))
                
        return result
    
    def save_document(self, filepath):
        """
        保存文档到指定路径
        
        Args:
            filepath (str): 文件保存路径
        
        Returns:
            bool: 保存成功返回True，否则返回False
        """
        try:
            # 确保目录存在
            os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
            
            # 保存文档
            self.doc.save(filepath)
            self.logger.info(f"文档已保存到: {filepath}")
            return True
        except Exception as e:
            self.logger.error(f"保存文档失败: {str(e)}")
            return False


def create_test_document():
    """
    创建测试文档
    
    生成一个包含多种元素的测试文档，包括标题、正文、表格和图片占位符。
    该函数用于演示DocumentGenerator的功能和使用方法。
    
    Returns:
        str: 返回生成的文档路径
        
    Example:
        ```python
        test_doc_path = create_test_document()
        print(f"测试文档已创建: {test_doc_path}")
        ```
    """
    print("开始创建测试文档...")
    
    # 创建文档生成器
    generator = DocumentGenerator()
    
    # 使用模板配置生成文档
    if ContentTemplate is not None:
        try:
            template = ContentTemplate()
            template.create_default_template("server_report")
            
            # 设置变量
            variables = {
                "period": "2024年5月1日至2024年5月31日",
                "server_count": "8"
            }
            
            # 从模板生成文档
            generator.generate_from_template(template, variables)
            
            # 保存文档到测试目录
            output_path = "tests/output/test_document_template.docx"
            generator.save_document(output_path)
            
            print("测试文档创建完成！")
            return output_path
        except Exception as e:
            print(f"使用模板生成文档失败: {e}")
            # 如果模板生成失败，使用传统方式生成
    
    # 传统方式生成文档（作为备选）
    generator = DocumentGenerator()
    
    # 添加文章标题
    generator.add_article_title("系统性能监控报告")
    
    # 添加署名
    generator.add_author_name("技术部 - 监控小组")
    
    # 添加空行
    generator.add_body_text("")
    
    # 添加一级标题
    generator.add_heading_1("1. 系统概述")
    
    # 添加正文
    generator.add_body_text("本报告对系统在{{ report_period }}期间的性能表现进行了全面分析。报告涵盖了{{ system_count }}个关键系统的运行状态、性能指标以及问题分析。")
    
    # 添加图片占位符
    generator.add_image_placeholder("系统架构图")
    
    # 添加二级标题
    generator.add_heading_2("1.1 系统架构")
    
    # 添加正文
    generator.add_body_text("系统采用分布式架构，包含{{ server_count }}台服务器，分别承担不同的业务功能。各服务器之间通过{{ network_type }}网络进行通信。")
    
    # 添加表格占位符
    generator.add_table_placeholder("服务器基本信息", ["服务器名称", "IP地址", "CPU核心数", "内存大小", "存储容量", "运行状态"])
    
    # 添加三级标题
    generator.add_heading_3("1.1.1 网络配置")
    
    # 添加正文
    generator.add_body_text("网络配置详情如下：带宽为{{ network_bandwidth }}，延迟平均为{{ network_latency }}ms。网络设备运行稳定，无重大故障。")
    
    # 添加一级标题
    generator.add_heading_1("2. 性能分析")
    
    # 添加正文
    generator.add_body_text("在监控期间，对各系统的性能指标进行了详细跟踪和分析。主要关注CPU使用率、内存使用率、磁盘I/O和网络流量等关键指标。")
    
    # 添加图片占位符
    generator.add_image_placeholder("CPU使用率趋势图")
    
    # 添加二级标题
    generator.add_heading_2("2.1 CPU性能分析")
    
    # 添加正文
    generator.add_body_text("CPU使用率整体保持在合理范围内，平均使用率为{{ avg_cpu_usage }}%。在业务高峰期，CPU使用率最高达到{{ max_cpu_usage }}%。")
    
    # 添加表格占位符
    generator.add_table_placeholder("CPU使用率统计", ["时间段", "平均使用率", "最高使用率", "最低使用率"])
    
    # 添加二级标题
    generator.add_heading_2("2.2 内存性能分析")
    
    # 添加正文
    generator.add_body_text("内存使用情况总体稳定，各服务器内存使用率均在{{ memory_threshold }}%以下。未发现内存泄漏问题。")
    
    # 添加图片占位符
    generator.add_image_placeholder("内存使用率趋势图")
    
    # 添加表格占位符
    generator.add_table_placeholder("内存使用统计", ["服务器", "总内存", "已用内存", "使用率", "状态"])
    
    # 添加一级标题
    generator.add_heading_1("3. 问题与建议")
    
    # 添加正文
    generator.add_body_text("通过本次监控分析，发现了{{ issue_count }}个需要关注的问题。以下是详细的问题分析和改进建议。")
    
    # 添加表格占位符
    generator.add_table_placeholder("问题汇总", ["问题编号", "问题描述", "严重级别", "影响范围", "建议措施"])
    
    # 添加二级标题
    generator.add_heading_2("3.1 改进建议")
    
    # 添加正文
    generator.add_body_text("基于监控数据分析，建议在以下方面进行系统优化：")
    generator.add_body_text("1. 优化数据库查询性能，减少CPU占用")
    generator.add_body_text("2. 增加服务器内存配置，提升处理能力")
    generator.add_body_text("3. 调整网络配置，优化数据传输效率")
    
    # 保存文档到测试目录
    output_path = "tests/output/test_document_template.docx"
    generator.save_document(output_path)
    
    print("测试文档创建完成！")
    return output_path


if __name__ == "__main__":
    create_test_document() 