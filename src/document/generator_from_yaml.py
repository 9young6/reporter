#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
YAML到DOCX生成器类

负责从YAML数据生成DOCX文档
"""

import os
import sys
import docx
import yaml
import logging
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

# 导入工具类
from src.utils.file_manager import file_manager

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class YamlToDocxGenerator:
    """
    YAML到DOCX生成器类
    
    负责从YAML数据生成DOCX文档
    """
    
    def __init__(self, yaml_path, docx_path=None):
        """
        初始化YAML到DOCX生成器
        
        参数:
            yaml_path (str): 输入YAML文件路径
            docx_path (str, optional): 输出DOCX文件路径，如果为None则使用默认路径
        """
        # 设置输入YAML文件路径
        self.yaml_path = yaml_path
        
        # 检查输入文件是否存在
        if not os.path.exists(self.yaml_path):
            logger.error(f"输入文件不存在: {self.yaml_path}")
            raise FileNotFoundError(f"输入文件不存在: {self.yaml_path}")
        
        # 如果未指定输出路径，则使用默认路径
        if docx_path is None:
            # 获取输入文件的文件名（不含扩展名）
            yaml_filename = os.path.basename(self.yaml_path)
            yaml_name = os.path.splitext(yaml_filename)[0]
            
            # 生成输出文件路径
            timestamp = file_manager.get_timestamp()
            self.docx_path = file_manager.get_output_path(f"{yaml_name}_generated_{timestamp}.docx")
        else:
            self.docx_path = docx_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.docx_path)
        file_manager.ensure_dir(output_dir)
        
        logger.info(f"YAML到DOCX生成器初始化，输入文件: {self.yaml_path}")
        logger.info(f"YAML到DOCX生成器初始化，输出文件: {self.docx_path}")
    
    def generate_docx(self):
        """
        从YAML生成DOCX文档
        
        返回:
            str: 输出DOCX文件路径
        """
        logger.info(f"开始从YAML生成DOCX文档: {self.yaml_path}")
        
        # 加载YAML数据
        yaml_data = self.load_yaml()
        
        # 创建新文档
        doc = docx.Document()
        
        # 设置文档样式
        self.set_document_styles(doc)
        
        # 添加文档元数据
        self.add_metadata(doc, yaml_data)
        
        # 添加文档内容
        self.add_content(doc, yaml_data)
        
        # 添加表格
        self.add_tables(doc, yaml_data)
        
        # 保存文档
        doc.save(self.docx_path)
        
        logger.info(f"DOCX文档已生成: {self.docx_path}")
        
        return self.docx_path
    
    def load_yaml(self):
        """
        加载YAML数据
        
        返回:
            dict: YAML数据
        """
        try:
            # 使用UTF-8编码读取YAML文件
            with open(self.yaml_path, 'r', encoding='utf-8') as yaml_file:
                yaml_data = yaml.safe_load(yaml_file)
            
            logger.info(f"已加载YAML数据: {self.yaml_path}")
            return yaml_data
        
        except Exception as e:
            logger.error(f"加载YAML数据失败: {e}")
            raise
    
    def set_document_styles(self, doc):
        """
        设置文档样式
        
        参数:
            doc: docx文档对象
        """
        # 设置默认字体
        style = doc.styles['Normal']
        font = style.font
        font.name = 'SimSun'
        font.size = Pt(12)
        
        # 设置标题样式
        for i in range(1, 4):  # 1-3级标题
            heading_name = f'Heading {i}'
            if heading_name in doc.styles:
                heading_style = doc.styles[heading_name]
                heading_font = heading_style.font
                heading_font.name = 'SimHei'
                heading_font.size = Pt(16 - 2 * (i - 1))  # 16pt, 14pt, 12pt
                heading_font.bold = True
        
        # 添加自定义样式
        # 创建Quote样式
        if 'Quote' not in [s.name for s in doc.styles]:
            quote_style = doc.styles.add_style('Quote', WD_STYLE_TYPE.PARAGRAPH)
            quote_font = quote_style.font
            quote_font.italic = True
            quote_font.name = 'SimSun'
            quote_font.size = Pt(12)
            quote_style.paragraph_format.left_indent = Inches(0.5)
            quote_style.paragraph_format.right_indent = Inches(0.5)
        
        # 创建Code样式
        if 'Code' not in [s.name for s in doc.styles]:
            code_style = doc.styles.add_style('Code', WD_STYLE_TYPE.PARAGRAPH)
            code_font = code_style.font
            code_font.name = 'Courier New'
            code_font.size = Pt(10)
            code_style.paragraph_format.left_indent = Inches(0.5)
            code_style.paragraph_format.space_before = Pt(6)
            code_style.paragraph_format.space_after = Pt(6)
        
        # 确保列表样式存在
        if 'List Bullet' not in [s.name for s in doc.styles]:
            list_style = doc.styles.add_style('List Bullet', WD_STYLE_TYPE.PARAGRAPH)
            list_style.paragraph_format.left_indent = Inches(0.25)
            list_style.paragraph_format.first_line_indent = Inches(-0.25)
        
        if 'List Number' not in [s.name for s in doc.styles]:
            list_style = doc.styles.add_style('List Number', WD_STYLE_TYPE.PARAGRAPH)
            list_style.paragraph_format.left_indent = Inches(0.25)
            list_style.paragraph_format.first_line_indent = Inches(-0.25)
        
        # 设置表格样式
        table_style = doc.styles['Table Grid']
        table_style.font.name = 'SimSun'
        table_style.font.size = Pt(10.5)
    
    def add_metadata(self, doc, yaml_data):
        """
        添加文档元数据
        
        参数:
            doc: docx文档对象
            yaml_data: YAML数据
        """
        # 检查YAML数据中是否包含元数据
        if 'metadata' not in yaml_data:
            logger.warning("YAML数据中不包含元数据")
            return
        
        metadata = yaml_data['metadata']
        
        # 设置文档标题和作者等核心属性
        if 'title' in metadata:
            doc.core_properties.title = metadata['title']
        
        if 'author' in metadata:
            doc.core_properties.author = metadata['author']
        
        # 如果有文档编号，添加到文档中
        if 'document_number' in metadata:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(metadata['document_number']).bold = True
        
        # 如果有文档标题，添加到文档中
        if 'title' in metadata:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(metadata['title'])
            run.font.size = Pt(16)
            run.bold = True
        
        logger.info("已添加文档元数据")
    
    def add_content(self, doc, yaml_data):
        """
        添加文档内容
        
        参数:
            doc: docx文档对象
            yaml_data: YAML数据
        """
        # 检查YAML数据中是否包含章节
        if 'sections' not in yaml_data:
            logger.warning("YAML数据中不包含章节")
            return
        
        sections = yaml_data['sections']
        
        # 遍历章节，确保自然流畅的文档结构，无需目录
        for section in sections:
            # 添加一级标题
            if 'title' in section:
                doc.add_heading(section['title'], level=1)
            
            # 添加章节内容
            if 'content' in section:
                self.add_section_content(doc, section['content'])
            
            # 处理子章节
            if 'subsections' in section:
                for subsection in section['subsections']:
                    # 添加二级标题
                    if 'title' in subsection:
                        doc.add_heading(subsection['title'], level=2)
                    
                    # 添加子章节内容
                    if 'content' in subsection:
                        self.add_section_content(doc, subsection['content'])
                    
                    # 处理子子章节
                    if 'subsections' in subsection:
                        for subsubsection in subsection['subsections']:
                            # 添加三级标题
                            if 'title' in subsubsection:
                                doc.add_heading(subsubsection['title'], level=3)
                            
                            # 添加子子章节内容
                            if 'content' in subsubsection:
                                self.add_section_content(doc, subsubsection['content'])
        
        logger.info("已添加文档内容")
    
    def add_section_content(self, doc, content_items):
        """
        添加章节内容
        
        参数:
            doc: docx文档对象
            content_items: 内容项列表
        """
        for item in content_items:
            # 检查内容项类型
            item_type = item.get('type', 'paragraph')
            text = item.get('text', '')
            
            if item_type == 'paragraph':
                # 添加普通段落
                p = doc.add_paragraph(text)
                
                # 应用样式（如果有）
                if 'style' in item:
                    try:
                        style_name = item['style']
                        # 检查样式是否存在，如不存在则创建
                        if style_name not in [s.name for s in doc.styles]:
                            logger.warning(f"样式不存在，使用默认样式: {style_name}")
                            p.style = 'Normal'
                        else:
                            p.style = style_name
                    except Exception as e:
                        # 如果样式应用失败，使用默认样式
                        logger.warning(f"应用样式失败: {e}")
                        p.style = 'Normal'
            
            elif item_type == 'list_item':
                # 添加列表项
                p = doc.add_paragraph(text, style='List Bullet')
    
    def add_tables(self, doc, yaml_data):
        """
        添加表格
        
        参数:
            doc: docx文档对象
            yaml_data: YAML数据
        """
        # 检查YAML数据中是否包含表格
        if 'tables' not in yaml_data:
            logger.warning("YAML数据中不包含表格")
            return
        
        tables = yaml_data['tables']
        
        # 遍历表格
        for table_info in tables:
            # 获取表格标题
            caption = table_info.get('caption', f"表{table_info.get('index', 0) + 1}")
            
            # 获取表头和行数据
            header = table_info.get('header', [])
            rows = table_info.get('rows', [])
            
            # 如果没有表头或行数据，跳过此表格
            if not header:
                logger.warning(f"表格缺少表头: {caption}")
                continue
            
            # 创建表格
            table = doc.add_table(rows=1, cols=len(header))
            table.style = 'Table Grid'
            
            # 添加表头
            header_cells = table.rows[0].cells
            for i, text in enumerate(header):
                header_cells[i].text = text
                # 加粗表头
                for paragraph in header_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
            
            # 添加表格数据
            for row_data in rows:
                cells = table.add_row().cells
                for i, text in enumerate(row_data):
                    if i < len(cells):
                        cells[i].text = text
            
            # 添加表格标题
            p = doc.add_paragraph(caption)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加空行
            doc.add_paragraph()
        
        logger.info(f"已添加 {len(tables)} 个表格")

# 主函数
def main():
    """
    主函数，用于测试YAML到DOCX生成功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='从YAML生成DOCX文档')
    parser.add_argument('yaml_path', help='输入YAML文件路径')
    parser.add_argument('--output', '-o', help='输出DOCX文件路径')
    args = parser.parse_args()
    
    # 创建YAML到DOCX生成器实例
    generator = YamlToDocxGenerator(args.yaml_path, args.output)
    
    # 生成DOCX文档
    docx_path = generator.generate_docx()
    
    print(f"DOCX文档已生成: {docx_path}")

# 程序入口
if __name__ == "__main__":
    main() 