#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
标准DOCX模板生成器类

负责创建用于测试DOCX到YAML到DOCX转换的标准模板
"""

import os
import sys
import docx
import logging
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn

# 导入工具类
from src.utils.file_manager import file_manager

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class StandardTemplateGenerator:
    """
    标准DOCX模板生成器类
    
    负责创建用于测试DOCX到YAML到DOCX转换的标准模板
    """
    
    def __init__(self, output_path=None):
        """
        初始化标准模板生成器
        
        参数:
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
        """
        # 如果未指定输出路径，则使用默认路径
        if output_path is None:
            self.output_path = file_manager.get_template_path("standard_template.docx")
        else:
            self.output_path = output_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.output_path)
        file_manager.ensure_dir(output_dir)
        
        logger.info(f"标准模板生成器初始化，输出路径: {self.output_path}")
    
    def create_template(self):
        """
        创建标准文档模板
        
        返回:
            str: 创建的模板文件路径
        """
        logger.info(f"开始创建标准文档模板: {self.output_path}")
        
        # 创建新文档
        doc = docx.Document()
        
        # 设置文档样式
        self.set_document_styles(doc)
        
        # 添加文档标题部分
        self.add_document_header(doc)
        
        # 移除目录部分，直接添加文本格式示例
        self.add_text_formatting_examples(doc)
        
        # 添加列表示例
        self.add_list_examples(doc)
        
        # 添加表格示例
        self.add_table_examples(doc)
        
        # 添加章节结构示例
        self.add_section_structure_examples(doc)
        
        # 添加特殊元素示例
        self.add_special_elements(doc)
        
        # 保存文档
        doc.save(self.output_path)
        logger.info(f"标准文档模板已创建: {self.output_path}")
        
        return self.output_path
    
    def set_document_styles(self, doc):
        """
        设置文档样式
        
        参数:
            doc: docx文档对象
        """
        # 设置默认字体
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'
        font.size = Pt(12)
        
        # 设置标题样式
        for i in range(1, 5):  # 1-4级标题
            heading_name = f'Heading {i}'
            if heading_name in doc.styles:
                heading_style = doc.styles[heading_name]
                heading_font = heading_style.font
                heading_font.name = 'Arial'
                heading_font.size = Pt(16 - 2 * (i - 1))  # 16pt, 14pt, 12pt, 10pt
                heading_font.bold = True
                heading_font.color.rgb = RGBColor(0, 0, 128)  # 深蓝色
        
        # 添加自定义样式
        if 'Quote' not in doc.styles:
            quote_style = doc.styles.add_style('Quote', WD_STYLE_TYPE.PARAGRAPH)
            quote_style.font.italic = True
            quote_style.font.color.rgb = RGBColor(128, 128, 128)  # 灰色
            quote_style.paragraph_format.left_indent = Inches(0.5)
            quote_style.paragraph_format.right_indent = Inches(0.5)
        
        if 'Code' not in doc.styles:
            code_style = doc.styles.add_style('Code', WD_STYLE_TYPE.PARAGRAPH)
            code_style.font.name = 'Courier New'
            code_style.font.size = Pt(10)
            code_style.paragraph_format.left_indent = Inches(0.5)
            code_style.paragraph_format.space_before = Pt(6)
            code_style.paragraph_format.space_after = Pt(6)
        
        # 设置表格样式
        table_style = doc.styles['Table Grid']
        table_style.font.name = 'Calibri'
        table_style.font.size = Pt(11)
    
    def add_document_header(self, doc):
        """
        添加文档标题部分
        
        参数:
            doc: docx文档对象
        """
        # 添加标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('通用报告文档模板')
        run.font.size = Pt(24)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 51, 102)  # 深蓝色
        
        # 添加副标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('适用于各类专业报告和技术文档')
        run.font.size = Pt(16)
        run.font.italic = True
        
        # 添加作者和日期
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run('作者: 文档处理系统')
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run('日期: 2023年12月31日')
        
        # 添加分页符
        doc.add_page_break()
    
    def add_text_formatting_examples(self, doc):
        """
        添加各种文本格式示例
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('1 文本格式示例', level=1)
        
        # 添加普通段落
        doc.add_paragraph('这是一个普通段落，展示默认的文本格式。文档使用Times New Roman字体，12pt字号，并使用标准行距。')
        
        # 添加多种格式的文本
        p = doc.add_paragraph('下面展示不同的文本格式：')
        
        p = doc.add_paragraph('这段文字包含 ')
        p.add_run('粗体文本').bold = True
        p.add_run('、')
        p.add_run('斜体文本').italic = True
        p.add_run(' 和 ')
        p.add_run('带下划线的文本').underline = True
        p.add_run('。')
        
        # 添加不同颜色的文本
        p = doc.add_paragraph('这段文字包含不同颜色: ')
        run = p.add_run('红色')
        run.font.color.rgb = RGBColor(255, 0, 0)
        p.add_run('、')
        run = p.add_run('绿色')
        run.font.color.rgb = RGBColor(0, 128, 0)
        p.add_run(' 和 ')
        run = p.add_run('蓝色')
        run.font.color.rgb = RGBColor(0, 0, 255)
        p.add_run('。')
        
        # 添加不同大小的文本
        p = doc.add_paragraph('这段文字包含不同大小: ')
        run = p.add_run('小号文本')
        run.font.size = Pt(9)
        p.add_run('、')
        run = p.add_run('标准文本')
        run.font.size = Pt(12)
        p.add_run(' 和 ')
        run = p.add_run('大号文本')
        run.font.size = Pt(16)
        p.add_run('。')
        
        # 添加引用样式文本
        doc.add_paragraph('下面是一个引用样式的文本段落：', style='Normal')
        doc.add_paragraph('这是一段引用文本，使用斜体和缩进来区分普通文本。引用通常用于表示从其他来源引用的内容或者特别需要强调的部分。', style='Quote')
        
        # 添加代码样式文本
        doc.add_paragraph('下面是一个代码样式的文本段落：', style='Normal')
        doc.add_paragraph('def hello_world():\n    print("Hello, World!")\n    return True', style='Code')
        
        # 添加多段落文本
        doc.add_heading('1.1 多段落文本', level=2)
        doc.add_paragraph('这是第一段。这段文字主要用来测试多段落的情况。段落是文档的基本结构单位，每个段落可以有自己的样式和格式。')
        doc.add_paragraph('这是第二段。在文档中添加多个段落可以使内容结构更清晰，便于阅读和理解。')
        doc.add_paragraph('这是第三段。通过适当的段落划分，可以让文档内容更有条理性，同时也符合写作规范。')
    
    def add_list_examples(self, doc):
        """
        添加列表示例
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('2 列表示例', level=1)
        
        # 添加无序列表
        doc.add_heading('2.1 无序列表', level=2)
        doc.add_paragraph('以下是无序列表示例：')
        
        doc.add_paragraph('• 苹果', style='List Bullet')
        doc.add_paragraph('• 香蕉', style='List Bullet')
        doc.add_paragraph('• 橙子', style='List Bullet')
        doc.add_paragraph('• 葡萄', style='List Bullet')
        
        # 添加有序列表
        doc.add_heading('2.2 有序列表', level=2)
        doc.add_paragraph('以下是有序列表示例：')
        
        doc.add_paragraph('1. 第一步：准备材料', style='List Number')
        doc.add_paragraph('2. 第二步：混合材料', style='List Number')
        doc.add_paragraph('3. 第三步：烹饪', style='List Number')
        doc.add_paragraph('4. 第四步：装盘上菜', style='List Number')
        
        # 添加多级列表
        doc.add_heading('2.3 多级列表', level=2)
        doc.add_paragraph('以下是多级列表示例：')
        
        doc.add_paragraph('1. 第一章', style='List Number')
        doc.add_paragraph('   a) 第一节', style='List Bullet 2')
        doc.add_paragraph('      i. 小节一', style='List Bullet 3')
        doc.add_paragraph('      ii. 小节二', style='List Bullet 3')
        doc.add_paragraph('   b) 第二节', style='List Bullet 2')
        doc.add_paragraph('2. 第二章', style='List Number')
        doc.add_paragraph('   a) 第一节', style='List Bullet 2')
        doc.add_paragraph('   b) 第二节', style='List Bullet 2')
    
    def add_table_examples(self, doc):
        """
        添加表格示例
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('3 表格示例', level=1)
        
        # 添加简单表格
        doc.add_heading('3.1 简单表格', level=2)
        doc.add_paragraph('以下是一个简单的表格示例：')
        
        # 创建简单表格
        table = doc.add_table(rows=4, cols=3)
        table.style = 'Table Grid'
        
        # 设置表头
        header_cells = table.rows[0].cells
        header_cells[0].text = '姓名'
        header_cells[1].text = '年龄'
        header_cells[2].text = '职业'
        
        # 设置表头格式
        for cell in header_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
        
        # 添加数据
        data = [
            ['张三', '25', '工程师'],
            ['李四', '30', '设计师'],
            ['王五', '35', '医生']
        ]
        
        for i, row_data in enumerate(data):
            row = table.rows[i+1]
            for j, cell_text in enumerate(row_data):
                row.cells[j].text = cell_text
        
        # 添加表格标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run('表3-1 人员信息表')
        
        # 添加复杂表格
        doc.add_heading('3.2 复杂表格', level=2)
        doc.add_paragraph('以下是一个更复杂的表格示例，包含合并单元格和格式化内容：')
        
        # 创建复杂表格
        table = doc.add_table(rows=5, cols=5)
        table.style = 'Table Grid'
        
        # 设置表头
        header_cells = table.rows[0].cells
        header_cells[0].text = '季度'
        header_cells[1].text = '第一季度'
        header_cells[2].text = '第二季度'
        header_cells[3].text = '第三季度'
        header_cells[4].text = '第四季度'
        
        # 合并单元格示例（这里只是模拟，实际需要使用表格合并API）
        row_cells = table.rows[1].cells
        row_cells[0].text = '销售额'
        row_cells[1].text = '￥10,000'
        row_cells[2].text = '￥12,500'
        row_cells[3].text = '￥15,000'
        row_cells[4].text = '￥20,000'
        
        row_cells = table.rows[2].cells
        row_cells[0].text = '成本'
        row_cells[1].text = '￥6,000'
        row_cells[2].text = '￥7,500'
        row_cells[3].text = '￥9,000'
        row_cells[4].text = '￥12,000'
        
        row_cells = table.rows[3].cells
        row_cells[0].text = '利润'
        row_cells[1].text = '￥4,000'
        row_cells[2].text = '￥5,000'
        row_cells[3].text = '￥6,000'
        row_cells[4].text = '￥8,000'
        
        row_cells = table.rows[4].cells
        row_cells[0].text = '利润率'
        row_cells[1].text = '40%'
        row_cells[2].text = '40%'
        row_cells[3].text = '40%'
        row_cells[4].text = '40%'
        
        # 设置表头和第一列格式
        for i in range(5):
            # 设置表头格式
            cell = table.rows[0].cells[i]
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
            
            # 设置第一列格式
            if i > 0:
                cell = table.rows[i].cells[0]
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
        
        # 添加表格标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run('表3-2 季度财务报表')
    
    def add_section_structure_examples(self, doc):
        """
        添加章节结构示例
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('4 章节结构示例', level=1)
        doc.add_paragraph('本章展示不同级别的标题和章节结构。')
        
        # 添加二级标题和内容
        doc.add_heading('4.1 二级标题示例', level=2)
        doc.add_paragraph('这是二级标题下的内容。二级标题通常用于划分一级标题下的主要部分。每个二级标题应该包含相关的内容，形成文档的层次结构。')
        
        # 添加三级标题和内容
        doc.add_heading('4.1.1 三级标题示例', level=3)
        doc.add_paragraph('这是三级标题下的内容。三级标题用于进一步细分二级标题下的内容，提供更详细的分类和组织。')
        
        # 添加四级标题和内容
        doc.add_heading('4.1.1.1 四级标题示例', level=4)
        doc.add_paragraph('这是四级标题下的内容。四级标题用于非常详细的内容分类，通常在复杂文档中使用。')
        
        # 添加另一个二级标题
        doc.add_heading('4.2 另一个二级标题', level=2)
        doc.add_paragraph('这是另一个二级标题下的内容。通过使用不同级别的标题，可以创建清晰的文档结构，便于导航和阅读。')
    
    def add_special_elements(self, doc):
        """
        添加特殊元素示例
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('5 特殊元素示例', level=1)
        
        # 添加分隔线
        doc.add_paragraph('下面是一个分隔线示例：')
        p = doc.add_paragraph()
        p.add_run('_' * 50)
        
        # 添加页眉页脚说明（实际页眉页脚需要使用特定API设置）
        doc.add_paragraph('文档中通常会包含页眉和页脚，用于显示文档标题、页码、日期等信息。')
        
        # 添加超链接
        doc.add_paragraph('文档中可以包含超链接，例如：')
        p = doc.add_paragraph()
        p.add_run('点击访问 ')
        hyperlink_run = p.add_run('Python官网')
        hyperlink_run.font.color.rgb = RGBColor(0, 0, 255)
        hyperlink_run.font.underline = True
        p.add_run('。')
        
        # 添加脚注说明（实际脚注需要使用特定API设置）
        doc.add_paragraph('文档中可以添加脚注来提供额外信息或引用来源。')
        
        # 结束语
        doc.add_heading('6 结论', level=1)
        doc.add_paragraph('本文档展示了通用报告文档中常见的各种元素和格式，包括标题、段落、列表、表格等。这些元素可用于创建结构化的专业报告和技术文档。')
        
        # 添加附录
        doc.add_heading('附录A：参考资料', level=1)
        doc.add_paragraph('1. 专业报告写作指南')
        doc.add_paragraph('2. Python-docx库文档')
        doc.add_paragraph('3. 文档格式规范')

# 主函数
def main():
    """
    主函数，用于测试标准模板生成功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='创建标准DOCX模板')
    parser.add_argument('--output', '-o', help='输出文件路径')
    args = parser.parse_args()
    
    # 创建标准模板生成器实例
    if args.output:
        generator = StandardTemplateGenerator(args.output)
    else:
        generator = StandardTemplateGenerator()
    
    # 创建标准模板
    output_path = generator.create_template()
    
    print(f"标准模板文件已创建: {output_path}")

# 程序入口
if __name__ == "__main__":
    main() 