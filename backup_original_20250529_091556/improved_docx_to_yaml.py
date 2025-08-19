#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
优化版DOCX到YAML转换器

针对空间站应用有效载荷文档结构专门优化的转换工具
"""

import os
import sys
import yaml
import docx
import logging
import re
import traceback
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

class ImprovedDocxToYamlConverter:
    """优化的DOCX到YAML转换器"""
    
    def __init__(self):
        """初始化转换器"""
        self.doc = None
        self.docx_path = None
        self.yaml_data = {
            "metadata": {
                "title": "",
                "document_id": "",
                "date": "",
                "version": "1.0",
                "description": ""
            },
            "report_order": []
        }
        self.current_section = None
        self.current_level = 0
        self.section_stack = []
        
        # 标题模式匹配
        self.title_patterns = [
            re.compile(r'^(\d+)[\.\s]+(.+)$'),  # 匹配 "1. 标题"
            re.compile(r'^(\d+\.\d+)[\.\s]+(.+)$'),  # 匹配 "1.1 标题"
            re.compile(r'^(\d+\.\d+\.\d+)[\.\s]+(.+)$'),  # 匹配 "1.1.1 标题"
            re.compile(r'^[a-z]\)[\s]*(.+)$'),  # 匹配 "a) 内容"
            re.compile(r'^[a-z][\)）][\s]*(.+)$'),  # 匹配 "a) 内容" 或 "a）内容"
        ]
        
        # 文本清理模式
        self.clean_patterns = [
            (re.compile(r'\s+'), ' '),  # 合并多个空格
            (re.compile(r'^\s+|\s+$'), ''),  # 去除首尾空格
        ]
        
        # 特殊字符映射
        self.char_mapping = {
            '—': '-',  # 替换特殊破折号为标准破折号
            '－': '-',
            '（': '(',
            '）': ')',
            '；': ';',
            '，': ',',
            '。': '.',
            '"': '"',
            '"': '"',
            ''': "'",
            ''': "'",
            '：': ':',
        }
        
        # 已处理的文本，用于避免重复
        self.processed_texts = set()
    
    def normalize_text(self, text):
        """规范化文本，处理特殊字符和格式"""
        if not text:
            return text
            
        # 应用字符映射
        for old, new in self.char_mapping.items():
            text = text.replace(old, new)
        
        # 应用清理模式
        for pattern, replacement in self.clean_patterns:
            text = pattern.sub(replacement, text)
            
        # 替换连续的空格为单个空格
        text = ' '.join(text.split())
        
        return text.strip()
    
    def convert_docx_to_yaml(self, docx_path, yaml_path):
        """将DOCX文档转换为YAML格式"""
        logger.info(f"开始转换DOCX到YAML: {docx_path} -> {yaml_path}")
        
        if not os.path.exists(docx_path):
            logger.error(f"DOCX文件不存在: {docx_path}")
            return False
        
        try:
            # 保存文档路径
            self.docx_path = docx_path
            
            # 读取DOCX文档
            self.doc = docx.Document(docx_path)
            
            # 重置已处理文本集合
            self.processed_texts = set()
            
            # 提取元数据
            self._extract_metadata()
            
            # 处理文档主体内容
            self._process_document_body()
            
            # 处理表格
            self._process_tables()
            
            # 完成最后一个section
            if self.current_section and len(self.current_section) > 0:
                section_item = {"section": self.current_section}
                self.yaml_data["report_order"].append(section_item)
            
            # 保存YAML文件
            with open(yaml_path, 'w', encoding='utf-8') as f:
                yaml.dump(self.yaml_data, f, default_flow_style=False, allow_unicode=True)
            
            logger.info(f"YAML文件已生成: {yaml_path}")
            return True
        
        except Exception as e:
            logger.exception(f"转换DOCX到YAML时出错: {e}")
            traceback.print_exc()  # 打印详细错误信息
            return False
    
    def _extract_metadata(self):
        """提取文档元数据"""
        logger.info("提取文档元数据...")
        
        # 尝试从文档标题获取元数据
        for i, para in enumerate(self.doc.paragraphs[:30]):  # 检查前30个段落
            text = self.normalize_text(para.text)
            
            # 提取标题
            if "设计要求" in text and len(text) < 50:
                self.yaml_data["metadata"]["title"] = text
            
            # 提取文档编号
            if "GB/T" in text or "GB " in text:
                self.yaml_data["metadata"]["document_id"] = text
            
            # 尝试提取日期 - 扩展匹配模式
            date_patterns = [
                r'(\d{4})[-—](\d{1,2})[-—](\d{1,2})',  # 2022-01-01
                r'(\d{4})年(\d{1,2})月(\d{1,2})日',    # 2022年1月1日
                r'(\d{4})\.(\d{1,2})\.(\d{1,2})'       # 2022.01.01
            ]
            
            for pattern in date_patterns:
                date_match = re.search(pattern, text)
                if date_match:
                    self.yaml_data["metadata"]["date"] = f"{date_match.group(1)}-{date_match.group(2)}-{date_match.group(3)}"
                    break
        
        # 如果没有找到标题，使用文件名
        if not self.yaml_data["metadata"]["title"]:
            base_name = os.path.basename(self.docx_path)
            name_without_ext = os.path.splitext(base_name)[0]
            self.yaml_data["metadata"]["title"] = name_without_ext
        
        # 生成描述
        self.yaml_data["metadata"]["description"] = f"由DOCX转换生成的YAML配置，基于{self.yaml_data['metadata']['title']}"
    
    def _process_document_body(self):
        """处理文档主体内容"""
        logger.info("处理文档主体内容...")
        
        self.current_section = []
        last_text = ""
        continuous_sections = []
        
        # 预处理：先提取所有文本并进行规范化
        all_texts = []
        for para in self.doc.paragraphs:
            text = self.normalize_text(para.text)
            if text:
                all_texts.append((para, text))
        
        # 处理段落
        for para, text in all_texts:
            if not text:
                continue
                
            # 防止重复处理相同文本
            if text in self.processed_texts:
                continue
                
            self.processed_texts.add(text)
            
            # 检查是否是标题行
            is_title, title_level, title_text = self._is_title_line(para, text)
            
            if is_title:
                # 如果有累积的连续段落，先处理它们
                if continuous_sections:
                    combined_text = " ".join(continuous_sections)
                    self._add_text(combined_text)
                    continuous_sections = []
                
                self._add_title(title_level, title_text)
                last_text = title_text
            else:
                # 检查是否是模板使用说明部分
                if "模板使用说明" in text or "符号和格式说明" in text or "文档格式检查清单" in text:
                    # 跳过模板说明部分
                    continue
                
                # 处理连续段落的情况
                if len(text) < 100 and not text.endswith(('.', '。', ':', '：', ')', '）')):
                    # 可能是段落的一部分，先累积
                    continuous_sections.append(text)
                else:
                    # 如果有累积的文本，加上当前文本一起处理
                    if continuous_sections:
                        continuous_sections.append(text)
                        combined_text = " ".join(continuous_sections)
                        self._add_text(combined_text)
                        continuous_sections = []
                    else:
                        # 否则直接处理当前文本
                        self._add_text(text)
                    
                    last_text = text
        
        # 处理最后可能剩余的连续段落
        if continuous_sections:
            combined_text = " ".join(continuous_sections)
            self._add_text(combined_text)
    
    def _process_tables(self):
        """处理表格内容"""
        logger.info("处理表格内容...")
        
        for i, table in enumerate(self.doc.tables):
            if not table.rows:
                logger.warning(f"表格 {i+1} 没有行数据，跳过")
                continue
                
            # 提取表头
            headers = []
            if table.rows and table.rows[0].cells:
                for cell in table.rows[0].cells:
                    clean_text = self.normalize_text(cell.text)
                    headers.append(clean_text)
            
            if not headers or all(not h for h in headers):
                logger.warning(f"表格 {i+1} 没有表头，使用默认表头")
                headers = [f"列{j+1}" for j in range(len(table.rows[0].cells) if table.rows and table.rows[0].cells else 0)]
            
            # 提取表格数据
            data = []
            for row_idx, row in enumerate(table.rows):
                if row_idx == 0:  # 跳过表头
                    continue
                    
                row_data = []
                for cell in row.cells:
                    clean_text = self.normalize_text(cell.text)
                    row_data.append(clean_text)
                    
                if any(cell for cell in row_data):  # 只添加非空行
                    data.append(row_data)
            
            # 尝试识别表格标题
            table_title = f"表格{i+1}"
            # 查找表格前的段落，可能包含表格标题
            for para in self.doc.paragraphs:
                if self.normalize_text(para.text).startswith(f"表{i+1}") or self.normalize_text(para.text).startswith(f"表 {i+1}"):
                    table_title = self.normalize_text(para.text)
                    break
            
            # 添加表格到YAML
            table_item = {
                "type": "table",
                "table_type": "direct_data",  # 使用直接数据而非查询
                "title": table_title,
                "description": f"文档中的表格 {i+1}",
                "headers": headers,
                "data": data
            }
            
            self.yaml_data["report_order"].append(table_item)
    
    def _is_title_line(self, para, text):
        """判断段落是否是标题行"""
        if not text:
            return False, 0, ""
        
        # 如果段落已经有标题样式
        if para.style and para.style.name and para.style.name.startswith('Heading'):
            try:
                level = int(para.style.name.replace('Heading ', ''))
                return True, level, text
            except ValueError:
                # 如果无法提取级别，默认为1级
                return True, 1, text
        
        # 使用正则表达式匹配标题模式
        for i, pattern in enumerate(self.title_patterns):
            match = pattern.match(text)
            if match:
                if i <= 2:  # 前三种模式是主标题
                    return True, i + 1, text
                else:  # 后两种是子条目
                    return True, self.current_level + 1, text
        
        # 检查特殊标记和格式
        if text.isupper() and len(text) < 50:  # 全大写可能是标题
            return True, 1, text
        
        if len(text) < 30 and text.endswith(('：', ':')):  # 短文本以冒号结尾可能是标题
            return True, 2, text
        
        # 检查特定的前言、范围等关键词
        special_titles = ["前言", "范围", "规范性引用文件", "术语和定义", "设计依据", "设计原则"]
        if text in special_titles or any(text.startswith(t) for t in special_titles):
            return True, 1, text
        
        return False, 0, text
    
    def _add_title(self, level, text):
        """添加标题到YAML"""
        self.current_level = level
        
        # 规范化标题文本
        clean_text = text
        for pattern in self.title_patterns:
            match = pattern.match(text)
            if match:
                if len(match.groups()) > 1:
                    clean_text = match.group(2)
                else:
                    clean_text = match.group(1)
                break
        
        # 进一步清理标题文本
        clean_text = self.normalize_text(clean_text)
        
        # 创建标题条目
        title_item = {
            "type": "title",
            "title": clean_text,
            "level": level,
            "content": "TODO: 添加章节内容描述"
        }
        
        # 生成唯一ID
        title_id = f"id{len(self.yaml_data['report_order'])}"
        
        # 添加到YAML
        self.yaml_data["report_order"].append({f"&{title_id}": title_item})
        
        # 开始新的section
        if self.current_section and len(self.current_section) > 0:
            section_item = {"section": self.current_section}
            self.yaml_data["report_order"].append(section_item)
        
        self.current_section = [{"*": title_id}]
    
    def _add_text(self, text):
        """添加文本到YAML"""
        # 规范化并清理文本
        clean_text = self.normalize_text(text)
        
        # 如果文本为空或过短，则跳过
        if not clean_text or len(clean_text) < 2:
            return
            
        # 检查是否是模板说明部分
        if "模板使用说明" in clean_text or "符号和格式说明" in clean_text or "文档格式检查清单" in clean_text:
            return
        
        # 跳过占位符文本
        if "【" in clean_text and "】" in clean_text:
            return
            
        text_item = {
            "enable_polishing": True,
            "text": clean_text
        }
        
        # 添加到当前section
        if self.current_section is not None:
            self.current_section.append(text_item)
        else:
            self.yaml_data["report_order"].append(text_item)

def main():
    """主函数"""
    print("=" * 80)
    print("优化版DOCX到YAML转换器")
    print("=" * 80)
    print()
    
    # 处理命令行参数
    import sys
    if len(sys.argv) > 2:
        docx_path = sys.argv[1]
        yaml_path = sys.argv[2]
    else:
        # 默认文件路径
        docx_path = os.path.join(script_dir, "1-空间站应用有效载荷通用设计要求.docx")
        yaml_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求_优化版.yaml")
    
    os.makedirs(os.path.dirname(yaml_path), exist_ok=True)
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        print(f"❌ DOCX文件不存在: {docx_path}")
        return
    
    # 创建转换器
    converter = ImprovedDocxToYamlConverter()
    
    # 执行转换
    print(f"开始转换: {docx_path} -> {yaml_path}")
    success = converter.convert_docx_to_yaml(docx_path, yaml_path)
    
    if success:
        print(f"\n✅ 转换成功！")
        print(f"YAML文件已保存到: {yaml_path}")
        
        # 打印YAML文件的大小
        if os.path.exists(yaml_path):
            size_kb = os.path.getsize(yaml_path) / 1024
            print(f"YAML文件大小: {size_kb:.2f} KB")
    else:
        print(f"\n❌ 转换失败！")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 