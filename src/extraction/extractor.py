#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
YAML提取器类

负责从DOCX文档中提取内容并生成YAML
"""

import os
import sys
import docx
import yaml
import logging
import re
from collections import OrderedDict

# 导入工具类
from src.utils.file_manager import file_manager
from src.utils.text_processor import text_processor

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class DocumentExtractor:
    """
    文档提取器类
    
    负责从DOCX文档中提取内容并生成YAML
    """
    
    def __init__(self, docx_path, yaml_path=None):
        """
        初始化文档提取器
        
        参数:
            docx_path (str): 输入DOCX文件路径
            yaml_path (str, optional): 输出YAML文件路径，如果为None则使用默认路径
        """
        # 设置输入DOCX文件路径
        self.docx_path = docx_path
        
        # 检查输入文件是否存在
        if not os.path.exists(self.docx_path):
            logger.error(f"输入文件不存在: {self.docx_path}")
            raise FileNotFoundError(f"输入文件不存在: {self.docx_path}")
        
        # 如果未指定输出路径，则使用默认路径
        if yaml_path is None:
            # 获取输入文件的文件名（不含扩展名）
            docx_filename = os.path.basename(self.docx_path)
            docx_name = os.path.splitext(docx_filename)[0]
            
            # 生成输出文件路径
            timestamp = file_manager.get_timestamp()
            self.yaml_path = file_manager.get_output_path(f"{docx_name}_{timestamp}.yaml")
        else:
            self.yaml_path = yaml_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.yaml_path)
        file_manager.ensure_dir(output_dir)
        
        # 初始化文档结构
        self.doc_structure = OrderedDict()
        
        logger.info(f"文档提取器初始化，输入文件: {self.docx_path}")
        logger.info(f"文档提取器初始化，输出文件: {self.yaml_path}")
    
    def extract_to_yaml(self):
        """
        从文档提取内容并生成YAML
        
        返回:
            str: 输出YAML文件路径
        """
        logger.info(f"开始从文档提取内容: {self.docx_path}")
        
        # 打开文档
        doc = docx.Document(self.docx_path)
        
        # 提取文档元数据
        self.extract_metadata(doc)
        
        # 提取文档结构和内容
        self.extract_content(doc)
        
        # 将提取的内容保存为YAML
        self.save_to_yaml()
        
        logger.info(f"内容提取完成，已保存到: {self.yaml_path}")
        
        return self.yaml_path
    
    def extract_metadata(self, doc):
        """
        提取文档元数据
        
        参数:
            doc: docx文档对象
        """
        # 初始化元数据字典
        metadata = OrderedDict()
        
        # 提取核心属性
        core_props = doc.core_properties
        
        # 文档标题
        if core_props.title:
            metadata['title'] = core_props.title
        
        # 文档作者
        if core_props.author:
            metadata['author'] = core_props.author
        
        # 创建日期
        if core_props.created:
            metadata['created'] = core_props.created.isoformat()
        
        # 修改日期
        if core_props.modified:
            metadata['modified'] = core_props.modified.isoformat()
        
        # 最后修改人
        if core_props.last_modified_by:
            metadata['last_modified_by'] = core_props.last_modified_by
        
        # 修订版本
        if core_props.revision:
            metadata['revision'] = core_props.revision
        
        # 尝试从文档内容提取更多元数据
        self.extract_document_info(doc, metadata)
        
        # 添加到文档结构
        self.doc_structure['metadata'] = metadata
        
        logger.info(f"已提取文档元数据")
    
    def extract_document_info(self, doc, metadata):
        """
        从文档内容中提取文档信息
        
        参数:
            doc: docx文档对象
            metadata: 元数据字典
        """
        # 查找文档编号和标题等信息
        doc_number = None
        doc_title = None
        
        # 遍历前10个段落，尝试查找文档编号和标题
        for i, para in enumerate(doc.paragraphs[:20]):
            text = para.text.strip()
            
            # 尝试匹配文档编号（如GB/T XXXXX-XXXX）
            if re.search(r'GB/T\s+\d+[-—]\d+', text) or re.search(r'GB/T\s+\w+[-—]\d+', text):
                doc_number = text
                metadata['document_number'] = doc_number
            
            # 尝试查找可能的标题（居中且字体较大的段落）
            if text and len(text) > 5 and len(text) < 100:
                # 检查段落格式
                if para.alignment == 1:  # 居中对齐
                    for run in para.runs:
                        # 如果字号较大，可能是标题
                        if hasattr(run.font, 'size') and run.font.size and run.font.size.pt > 14:
                            doc_title = text
                            if 'title' not in metadata:
                                metadata['title'] = doc_title
                            break
    
    def extract_content(self, doc):
        """
        提取文档结构和内容
        
        参数:
            doc: docx文档对象
        """
        # 初始化章节结构
        sections = []
        current_section = None
        current_subsection = None
        current_subsubsection = None
        
        # 记录非结构性内容
        content_items = []
        in_section = False
        
        # 处理表格索引
        tables = []
        table_index = 0
        
        # 遍历段落
        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            
            # 跳过空段落
            if not text:
                continue
            
            # 检查是否是标题行
            is_title, level = text_processor.is_title_line(text, para.style.name if hasattr(para, 'style') else None)
            
            if is_title:
                # 如果之前有收集的内容，添加到当前（子）章节
                if content_items and in_section:
                    if current_subsubsection is not None:
                        current_subsubsection['content'] = content_items
                    elif current_subsection is not None:
                        current_subsection['content'] = content_items
                    elif current_section is not None:
                        current_section['content'] = content_items
                
                # 清空内容列表
                content_items = []
                
                # 根据标题级别处理章节结构
                if level == 1:
                    # 创建新的一级章节
                    current_section = OrderedDict()
                    current_section['title'] = text
                    current_section['level'] = 1
                    clean_title = text_processor.clean_title_text(text)
                    current_section['clean_title'] = clean_title
                    
                    # 处理可能的章节编号
                    match = re.match(r'^(\d+)\s+', text)
                    if match:
                        current_section['number'] = match.group(1)
                    
                    # 添加到章节列表
                    sections.append(current_section)
                    
                    # 重置子章节
                    current_subsection = None
                    current_subsubsection = None
                    in_section = True
                
                elif level == 2 and current_section is not None:
                    # 创建新的二级章节
                    current_subsection = OrderedDict()
                    current_subsection['title'] = text
                    current_subsection['level'] = 2
                    clean_title = text_processor.clean_title_text(text)
                    current_subsection['clean_title'] = clean_title
                    
                    # 处理可能的章节编号
                    match = re.match(r'^(\d+\.\d+)\s+', text)
                    if match:
                        current_subsection['number'] = match.group(1)
                    
                    # 确保当前章节有子章节列表
                    if 'subsections' not in current_section:
                        current_section['subsections'] = []
                    
                    # 添加到子章节列表
                    current_section['subsections'].append(current_subsection)
                    
                    # 重置子子章节
                    current_subsubsection = None
                
                elif level == 3 and current_subsection is not None:
                    # 创建新的三级章节
                    current_subsubsection = OrderedDict()
                    current_subsubsection['title'] = text
                    current_subsubsection['level'] = 3
                    clean_title = text_processor.clean_title_text(text)
                    current_subsubsection['clean_title'] = clean_title
                    
                    # 处理可能的章节编号
                    match = re.match(r'^(\d+\.\d+\.\d+)\s+', text)
                    if match:
                        current_subsubsection['number'] = match.group(1)
                    
                    # 确保当前子章节有子子章节列表
                    if 'subsections' not in current_subsection:
                        current_subsection['subsections'] = []
                    
                    # 添加到子子章节列表
                    current_subsection['subsections'].append(current_subsubsection)
            
            else:
                # 非标题行，添加到内容列表
                content_item = OrderedDict()
                content_item['type'] = 'paragraph'
                content_item['text'] = text
                
                # 检查是否是列表项
                is_list, processed_text = text_processor.process_list_item(text)
                if is_list:
                    content_item['type'] = 'list_item'
                    content_item['text'] = processed_text
                
                # 添加样式信息（如果有）
                if hasattr(para, 'style') and para.style.name != 'Normal':
                    content_item['style'] = para.style.name
                
                # 添加到内容列表
                content_items.append(content_item)
        
        # 处理最后一个章节的内容
        if content_items and in_section:
            if current_subsubsection is not None:
                current_subsubsection['content'] = content_items
            elif current_subsection is not None:
                current_subsection['content'] = content_items
            elif current_section is not None:
                current_section['content'] = content_items
        
        # 处理表格
        for i, table in enumerate(doc.tables):
            table_info = self.extract_table(table, i)
            tables.append(table_info)
        
        # 添加章节结构和表格到文档结构
        self.doc_structure['sections'] = sections
        self.doc_structure['tables'] = tables
        
        logger.info(f"已提取文档结构和内容: {len(sections)} 个章节, {len(tables)} 个表格")
    
    def extract_table(self, table, table_index):
        """
        提取表格内容
        
        参数:
            table: docx表格对象
            table_index: 表格索引
            
        返回:
            dict: 表格信息
        """
        table_info = OrderedDict()
        table_info['index'] = table_index
        
        # 提取表格标题（通常在表格前的段落中）
        table_caption = f"表{table_index + 1}"
        table_info['caption'] = table_caption
        
        # 提取表格数据
        rows = []
        header_row = []
        
        # 提取表头
        if len(table.rows) > 0:
            for cell in table.rows[0].cells:
                header_row.append(cell.text.strip())
        
        table_info['header'] = header_row
        
        # 提取表格内容
        for i, row in enumerate(table.rows):
            if i == 0:  # 跳过表头
                continue
            
            row_data = []
            for cell in row.cells:
                row_data.append(cell.text.strip())
            
            rows.append(row_data)
        
        table_info['rows'] = rows
        table_info['row_count'] = len(table.rows)
        table_info['column_count'] = len(header_row)
        
        return table_info
    
    def save_to_yaml(self):
        """
        将提取的内容保存为YAML
        
        返回:
            bool: 操作是否成功
        """
        try:
            # 将OrderedDict转换为普通dict
            def convert_ordered_dict_to_dict(obj):
                if isinstance(obj, OrderedDict):
                    return dict((k, convert_ordered_dict_to_dict(v)) for k, v in obj.items())
                elif isinstance(obj, list):
                    return [convert_ordered_dict_to_dict(item) for item in obj]
                else:
                    return obj
            
            # 转换数据结构
            yaml_data = convert_ordered_dict_to_dict(self.doc_structure)
            
            # 使用UTF-8编码保存YAML文件
            with open(self.yaml_path, 'w', encoding='utf-8') as yaml_file:
                # 设置YAML格式选项
                yaml.dump(
                    yaml_data, 
                    yaml_file, 
                    default_flow_style=False, 
                    allow_unicode=True, 
                    sort_keys=False
                )
            
            logger.info(f"已将提取内容保存到YAML文件: {self.yaml_path}")
            return True
        
        except Exception as e:
            logger.error(f"保存YAML文件失败: {e}")
            return False

# 主函数
def main():
    """
    主函数，用于测试文档提取功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='从DOCX文档提取内容并生成YAML')
    parser.add_argument('docx_path', help='输入DOCX文件路径')
    parser.add_argument('--output', '-o', help='输出YAML文件路径')
    args = parser.parse_args()
    
    # 创建文档提取器实例
    extractor = DocumentExtractor(args.docx_path, args.output)
    
    # 提取内容并生成YAML
    yaml_path = extractor.extract_to_yaml()
    
    print(f"内容已提取并保存到: {yaml_path}")

# 程序入口
if __name__ == "__main__":
    main() 