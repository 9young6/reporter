#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
.docx文档到YAML配置模板解析器

本模块提供从现有.docx文档中提取结构信息并生成对应YAML配置模板的功能。
支持解析标题、段落、表格、图片等元素，自动识别层级结构。

主要功能：
- 解析.docx文档结构
- 识别标题层级和内容
- 提取表格结构信息
- 识别图片位置和说明
- 生成对应的YAML配置模板
- 支持遥测数据模板生成
"""

import logging
import yaml
import os
import re
from typing import Dict, List, Any, Optional, Tuple
from docx import Document
from docx.document import Document as DocumentType
from docx.text.paragraph import Paragraph
from docx.table import Table

class DocxToYamlParser:
    """
    .docx文档到YAML配置模板解析器
    
    该类负责解析现有的.docx文档，提取其结构信息，
    并生成对应的YAML配置模板用于报告生成。
    """
    
    def __init__(self, enable_telemetry_detection: bool = True):
        """
        初始化解析器
        
        Args:
            enable_telemetry_detection: 是否启用遥测数据检测
        """
        self.logger = logging.getLogger(__name__)
        self.enable_telemetry_detection = enable_telemetry_detection
        
        # 标题模式匹配
        self.title_patterns = [
            r'^(\d+\.?\s*)',  # 数字开头的标题
            r'^([一二三四五六七八九十]+[、.]\s*)',  # 中文数字标题
            r'^([IVXLCDM]+[.]\s*)',  # 罗马数字标题
            r'^([A-Z][.]\s*)',  # 大写字母标题
        ]
        
        # 遥测代号模式
        self.telemetry_patterns = [
            r'TM\d{3,4}',  # TM001, TM0001等
            r'[A-Z]{2,4}_\d{2,4}',  # CPU_01, MEM_001等
            r'遥测代号[:：]\s*([A-Z0-9_,\s]+)',  # 中文遥测代号说明
            r'telemetry[_\s]*code[s]?[:：]\s*([A-Z0-9_,\s]+)',  # 英文遥测代号说明
        ]
        
        # 时间范围模式
        self.time_patterns = [
            r'(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?)',  # 日期格式
            r'(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})',  # ISO格式
            r'(\d{1,2}:\d{2}:\d{2})',  # 时间格式
        ]
        
        # 重置计数器
        self.reset_counters()
    
    def reset_counters(self):
        """重置计数器"""
        self.title_counter = {}
        self.table_counter = 0
        self.image_counter = 0
        self.text_counter = 0
        self.section_counter = 0
    
    def parse_docx_to_yaml(self, docx_path: str, output_yaml_path: str = None) -> Dict[str, Any]:
        """
        解析.docx文档并生成YAML配置
        
        Args:
            docx_path: .docx文档路径
            output_yaml_path: 输出YAML文件路径（可选）
        
        Returns:
            生成的YAML配置字典
        """
        try:
            self.logger.info(f"开始解析文档: {docx_path}")
            
            # 打开文档
            doc = Document(docx_path)
            
            # 重置计数器
            self.reset_counters()
            
            # 解析文档结构
            yaml_config = self._parse_document_structure(doc)
            
            # 如果指定了输出路径，保存YAML文件
            if output_yaml_path:
                self._save_yaml_config(yaml_config, output_yaml_path)
                self.logger.info(f"YAML配置已保存到: {output_yaml_path}")
            
            return yaml_config
            
        except Exception as e:
            self.logger.error(f"解析文档失败: {e}")
            raise
    
    def _parse_document_structure(self, doc: DocumentType) -> Dict[str, Any]:
        """
        解析文档结构
        
        Args:
            doc: Document对象
        
        Returns:
            YAML配置字典
        """
        yaml_config = {
            'report_order': []
        }
        
        current_section = None
        
        for paragraph in doc.paragraphs:
            item = self._process_paragraph(paragraph)
            if item:
                if current_section and item.get('type') != 'title':
                    # 如果在section中且不是标题，添加到section
                    if 'section' not in current_section:
                        current_section['section'] = []
                    current_section['section'].append(item)
                else:
                    # 添加到主report_order
                    yaml_config['report_order'].append(item)
                    
                    # 如果是section标题，开始新的section
                    if item.get('type') == 'title' and item.get('level', 1) > 1:
                        current_section = {
                            'section': [item]
                        }
                        yaml_config['report_order'].append(current_section)
        
        # 处理表格
        for table in doc.tables:
            item = self._process_table(table)
            if item:
                if current_section:
                    if 'section' not in current_section:
                        current_section['section'] = []
                    current_section['section'].append(item)
                else:
                    yaml_config['report_order'].append(item)
        
        return yaml_config
    
    def _process_paragraph(self, paragraph: Paragraph) -> Optional[Dict[str, Any]]:
        """
        处理段落元素
        
        Args:
            paragraph: 段落对象
        
        Returns:
            解析的项目字典
        """
        text = paragraph.text.strip()
        if not text:
            return None
        
        # 检查是否为标题
        title_info = self._detect_title(paragraph)
        if title_info:
            level, title_text = title_info
            self.title_counter[level] = self.title_counter.get(level, 0) + 1
            
            return {
                'title': title_text,
                'level': level,
                'content': "TODO: 添加章节内容描述",
                'type': 'title'
            }
        
        # 检查是否包含遥测相关信息
        if self.enable_telemetry_detection:
            telemetry_info = self._detect_telemetry_content(text)
            if telemetry_info:
                return telemetry_info
        
        # 检查是否包含时间信息
        time_info = self._detect_time_content(text)
        if time_info:
            return time_info
        
        # 普通文本段落
        self.text_counter += 1
        return {
            'text': text,
            'enable_polishing': True
        }
    
    def _detect_title(self, paragraph: Paragraph) -> Optional[Tuple[int, str]]:
        """
        检测标题
        
        Args:
            paragraph: 段落对象
        
        Returns:
            标题信息 (level, text) 或 None
        """
        text = paragraph.text.strip()
        
        # 通过样式检测标题
        if paragraph.style and paragraph.style.name:
            style_name = paragraph.style.name.lower()
            if 'heading' in style_name:
                try:
                    level = int(style_name.split()[-1])
                    return level, text
                except (ValueError, IndexError):
                    pass
            elif 'title' in style_name:
                return 1, text
        
        # 通过文本模式检测标题
        for pattern in self.title_patterns:
            match = re.match(pattern, text)
            if match:
                # 估算标题级别
                prefix = match.group(1)
                if '.' in prefix:
                    # 计算点号数量来确定级别
                    level = prefix.count('.') + 1
                else:
                    level = 2  # 默认二级标题
                
                # 移除标题前缀
                title_text = text[len(prefix):].strip()
                return min(level, 6), title_text  # 最大6级标题
        
        return None
    
    def _detect_telemetry_content(self, text: str) -> Optional[Dict[str, Any]]:
        """
        检测遥测相关内容
        
        Args:
            text: 文本内容
        
        Returns:
            遥测配置字典或None
        """
        # 检测遥测代号
        telemetry_codes = []
        for pattern in self.telemetry_patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            for match in matches:
                if isinstance(match, tuple):
                    codes = match[0].split(',')
                else:
                    codes = [match]
                
                for code in codes:
                    code = code.strip()
                    if code and code not in telemetry_codes:
                        telemetry_codes.append(code)
        
        if telemetry_codes:
            # 检测时间范围
            time_ranges = []
            for pattern in self.time_patterns:
                matches = re.findall(pattern, text)
                time_ranges.extend(matches)
            
            # 判断是表格还是图表
            if any(keyword in text.lower() for keyword in ['表', 'table', '统计', 'statistics']):
                self.table_counter += 1
                return {
                    'table': [{
                        'type': 'range_query',
                        'telemetry_codes': ','.join(telemetry_codes),
                        'start_time': time_ranges[0] if time_ranges else '2024-05-01T00:00:00',
                        'end_time': time_ranges[1] if len(time_ranges) > 1 else '2024-05-02T23:59:59',
                        'description': f'遥测数据统计表 - {text[:50]}...'
                    }]
                }
            
            elif any(keyword in text.lower() for keyword in ['图', 'chart', '趋势', 'trend']):
                self.image_counter += 1
                return {
                    'image': [{
                        'type': 'telemetry',
                        'telemetry_codes': ','.join(telemetry_codes),
                        'start_time': time_ranges[0] if time_ranges else '2024-05-01T00:00:00',
                        'end_time': time_ranges[1] if len(time_ranges) > 1 else '2024-05-02T23:59:59',
                        'title': f'遥测数据趋势图',
                        'width_cm': 15,
                        'description': f'遥测数据可视化 - {text[:50]}...'
                    }]
                }
        
        return None
    
    def _detect_time_content(self, text: str) -> Optional[Dict[str, Any]]:
        """
        检测时间相关内容
        
        Args:
            text: 文本内容
        
        Returns:
            时间配置字典或None
        """
        time_matches = []
        for pattern in self.time_patterns:
            matches = re.findall(pattern, text)
            time_matches.extend(matches)
        
        if time_matches and any(keyword in text for keyword in ['分析时间', '报告时间', '统计时间']):
            return {
                'text': text,
                'enable_polishing': True,
                'type': 'time_info'
            }
        
        return None
    
    def _process_table(self, table: Table) -> Dict[str, Any]:
        """
        处理表格元素
        
        Args:
            table: 表格对象
        
        Returns:
            表格配置字典
        """
        self.table_counter += 1
        
        # 提取表头信息
        headers = []
        if table.rows:
            first_row = table.rows[0]
            for cell in first_row.cells:
                headers.append(cell.text.strip())
        
        # 检测表格类型
        header_text = ' '.join(headers).lower()
        
        if any(keyword in header_text for keyword in ['遥测', 'telemetry', 'tm']):
            return {
                'table': [{
                    'type': 'range_query',
                    'telemetry_codes': 'TM001,TM002,TM003',  # 默认值
                    'start_time': '2024-05-01T00:00:00',
                    'end_time': '2024-05-02T23:59:59',
                    'columns': headers,
                    'description': f'遥测数据表格 - 表{self.table_counter}'
                }]
            }
        
        elif any(keyword in header_text for keyword in ['配置', 'config', '设置', 'setting']):
            return {
                'table': [{
                    'type': 'direct_query',
                    'table_name': 'system_config',  # 默认表名
                    'columns': headers,
                    'condition': "status = 'active'",
                    'description': f'配置信息表格 - 表{self.table_counter}'
                }]
            }
        
        else:
            return {
                'table': [{
                    'type': 'direct_query',
                    'table_name': f'table_{self.table_counter}',
                    'columns': headers,
                    'condition': '',
                    'description': f'数据表格 - 表{self.table_counter}'
                }]
            }
    
    def _save_yaml_config(self, yaml_config: Dict[str, Any], output_path: str):
        """
        保存YAML配置到文件
        
        Args:
            yaml_config: YAML配置字典
            output_path: 输出文件路径
        """
        # 确保输出目录存在
        os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
        
        with open(output_path, 'w', encoding='utf-8') as f:
            yaml.dump(yaml_config, f, allow_unicode=True, default_flow_style=False, indent=2)
    
    def analyze_document_structure(self, docx_path: str) -> Dict[str, Any]:
        """
        分析文档结构统计信息
        
        Args:
            docx_path: .docx文档路径
        
        Returns:
            文档结构统计信息
        """
        try:
            doc = Document(docx_path)
            
            analysis = {
                'total_paragraphs': len(doc.paragraphs),
                'total_tables': len(doc.tables),
                'titles_by_level': {},
                'estimated_sections': 0,
                'has_images': False,
                'telemetry_references': 0,
                'time_references': 0
            }
            
            telemetry_count = 0
            time_count = 0
            
            for paragraph in doc.paragraphs:
                text = paragraph.text.strip()
                if not text:
                    continue
                
                # 检测标题
                title_info = self._detect_title(paragraph)
                if title_info:
                    level, _ = title_info
                    analysis['titles_by_level'][level] = analysis['titles_by_level'].get(level, 0) + 1
                    if level == 2:
                        analysis['estimated_sections'] += 1
                
                # 检测遥测引用
                for pattern in self.telemetry_patterns:
                    if re.search(pattern, text, re.IGNORECASE):
                        telemetry_count += 1
                        break
                
                # 检测时间引用
                for pattern in self.time_patterns:
                    if re.search(pattern, text):
                        time_count += 1
                        break
                
                # 检测图片
                for run in paragraph.runs:
                    if hasattr(run.element, 'xpath') and run.element.xpath('.//a:blip'):
                        analysis['has_images'] = True
                        break
            
            analysis['telemetry_references'] = telemetry_count
            analysis['time_references'] = time_count
            
            return analysis
            
        except Exception as e:
            self.logger.error(f"分析文档结构失败: {e}")
            raise
    
    def generate_enhanced_yaml_template(self, docx_path: str, output_yaml_path: str,
                                       telemetry_codes: List[str] = None,
                                       time_range: Tuple[str, str] = None) -> bool:
        """
        生成增强的YAML模板（包含用户提供的遥测信息）
        
        Args:
            docx_path: .docx文档路径
            output_yaml_path: 输出YAML文件路径
            telemetry_codes: 遥测代号列表
            time_range: 时间范围 (start_time, end_time)
        
        Returns:
            是否成功生成
        """
        try:
            # 基础解析
            yaml_config = self.parse_docx_to_yaml(docx_path)
            
            # 增强遥测信息
            if telemetry_codes:
                self._enhance_telemetry_config(yaml_config, telemetry_codes, time_range)
            
            # 保存增强后的配置
            self._save_yaml_config(yaml_config, output_yaml_path)
            
            self.logger.info(f"增强YAML模板已生成: {output_yaml_path}")
            return True
            
        except Exception as e:
            self.logger.error(f"生成增强YAML模板失败: {e}")
            return False
    
    def _enhance_telemetry_config(self, yaml_config: Dict[str, Any], 
                                 telemetry_codes: List[str],
                                 time_range: Tuple[str, str] = None):
        """
        增强遥测配置信息
        
        Args:
            yaml_config: YAML配置字典
            telemetry_codes: 遥测代号列表
            time_range: 时间范围
        """
        default_start = time_range[0] if time_range else '2024-05-01T00:00:00'
        default_end = time_range[1] if time_range else '2024-05-02T23:59:59'
        codes_str = ','.join(telemetry_codes)
        
        def update_item(item):
            if isinstance(item, dict):
                # 更新表格配置
                if 'table' in item:
                    for table in item['table']:
                        if table.get('type') == 'range_query':
                            table['telemetry_codes'] = codes_str
                            table['start_time'] = default_start
                            table['end_time'] = default_end
                
                # 更新图像配置
                elif 'image' in item:
                    for image in item['image']:
                        if image.get('type') == 'telemetry':
                            image['telemetry_codes'] = codes_str
                            image['start_time'] = default_start
                            image['end_time'] = default_end
                
                # 递归处理section
                elif 'section' in item:
                    for section_item in item['section']:
                        update_item(section_item)
        
        # 更新所有报告项目
        for item in yaml_config['report_order']:
            update_item(item)

def main():
    """主函数 - 演示用法"""
    import argparse
    
    parser = argparse.ArgumentParser(description='解析.docx文档生成YAML配置模板')
    parser.add_argument('input_docx', help='输入的.docx文档路径')
    parser.add_argument('-o', '--output', help='输出YAML文件路径')
    parser.add_argument('--analyze', action='store_true', help='仅分析文档结构')
    parser.add_argument('--telemetry-codes', help='遥测代号列表（逗号分隔）')
    parser.add_argument('--start-time', help='开始时间')
    parser.add_argument('--end-time', help='结束时间')
    
    args = parser.parse_args()
    
    # 设置日志
    logging.basicConfig(level=logging.INFO)
    
    parser_obj = DocxToYamlParser()
    
    if args.analyze:
        # 仅分析文档结构
        analysis = parser_obj.analyze_document_structure(args.input_docx)
        print("文档结构分析:")
        for key, value in analysis.items():
            print(f"  {key}: {value}")
    else:
        # 生成YAML模板
        output_path = args.output or args.input_docx.replace('.docx', '_template.yaml')
        
        if args.telemetry_codes:
            # 生成增强模板
            telemetry_codes = [code.strip() for code in args.telemetry_codes.split(',')]
            time_range = (args.start_time, args.end_time) if args.start_time and args.end_time else None
            
            success = parser_obj.generate_enhanced_yaml_template(
                args.input_docx, output_path, telemetry_codes, time_range
            )
        else:
            # 生成基础模板
            yaml_config = parser_obj.parse_docx_to_yaml(args.input_docx, output_path)
            success = True
        
        if success:
            print(f"✅ YAML模板已生成: {output_path}")
        else:
            print("❌ YAML模板生成失败")

if __name__ == "__main__":
    main() 