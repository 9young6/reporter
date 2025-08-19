#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
直接文本提取工具

专门用于从示例文档中提取文本内容并生成YAML
"""

import os
import sys
import docx
import yaml
import re
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def normalize_text(text):
    """规范化文本，增强处理中文和特殊格式的能力"""
    if not text:
        return ""
    
    # 特殊字符映射 - 扩展以处理更多中文标点和特殊字符
    char_mapping = {
        '—': '-',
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
        '！': '!',
        '？': '?',
        '【': '[',
        '】': ']',
        '…': '...',
        '·': '.',
        '℃': 'C',
        '％': '%',
        '＋': '+',
        '－': '-',
        '×': '*',
        '÷': '/',
        '≤': '<=',
        '≥': '>=',
    }
    
    # 应用字符映射
    for old, new in char_mapping.items():
        text = text.replace(old, new)
    
    # 规范化空白字符
    text = ' '.join(text.split())
    
    # 移除多余的标点符号
    text = re.sub(r'\s+([,.;:!?)])', r'\1', text)
    text = re.sub(r'[(]\s+', r'(', text)
    
    # 处理中文省略号
    text = re.sub(r'…+', '...', text)
    text = re.sub(r'\.{6,}', '...', text)
    
    # 处理特殊格式
    text = re.sub(r'^\s*[a-z]\)\s*', '', text)  # 移除开头的字母编号，如 "a) "
    text = re.sub(r'^\s*\d+\)\s*', '', text)    # 移除开头的数字编号，如 "1) "
    
    return text.strip()

def extract_docx_to_yaml(docx_path, yaml_path):
    """从DOCX文档提取内容并生成YAML，增强对文档结构的识别能力"""
    logger.info(f"从文档提取内容: {docx_path}")
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        logger.error(f"文档不存在: {docx_path}")
        return False
    
    try:
        # 读取DOCX文档
        doc = docx.Document(docx_path)
        
        # 初始化YAML数据结构
        yaml_data = {
            "metadata": {
                "title": "空间站应用有效载荷通用设计要求",
                "document_id": "GB/T 42044—2022",
                "date": "2022-11-09",
                "version": "1.0",
                "description": "空间站应用有效载荷通用设计要求文档"
            },
            "report_order": []
        }
        
        # 预处理：识别文档结构
        document_structure = analyze_document_structure(doc)
        
        # 收集所有段落文本，用于后续处理
        all_paragraphs = []
        for para in doc.paragraphs:
            text = normalize_text(para.text)
            if text:
                all_paragraphs.append((para, text))
        
        # 第一阶段：提取所有标题
        titles = []
        title_indices = []
        for i, (para, text) in enumerate(all_paragraphs):
            is_title, title_level = is_title_line(para, text)
            if is_title:
                titles.append((i, text, title_level))
                title_indices.append(i)
        
        # 第二阶段：处理标题和文本
        current_title_id = 0
        current_section_items = None
        skip_section = False
        
        # 添加文档标题
        if yaml_data["metadata"]["title"]:
            current_title_id += 1
            title_id = f"id{current_title_id}"
            title_item = {
                "type": "title",
                "title": yaml_data["metadata"]["title"],
                "level": 0,
                "content": ""
            }
            yaml_data["report_order"].append({f"&{title_id}": title_item})
            current_section_items = [{"*": title_id}]
        
        # 处理段落和标题
        i = 0
        while i < len(all_paragraphs):
            para, text = all_paragraphs[i]
            
            # 跳过空段落
            if not text:
                i += 1
                continue
            
            # 跳过模板说明部分
            if "模板使用说明" in text or "符号和格式说明" in text or "文档格式检查清单" in text:
                skip_section = True
                i += 1
                continue
            
            if skip_section:
                if text.startswith("1 ") or text.startswith("前言"):
                    skip_section = False
                else:
                    i += 1
                    continue
            
            # 检查是否是标题
            is_title, title_level = is_title_line(para, text)
            
            # 处理标题
            if is_title:
                # 如果有当前章节，先保存
                if current_section_items:
                    yaml_data["report_order"].append({"section": current_section_items})
                
                # 创建新标题
                current_title_id += 1
                title_id = f"id{current_title_id}"
                
                # 清理标题文本
                clean_title = clean_title_text(text)
                
                title_item = {
                    "type": "title",
                    "title": text,  # 保留原始标题文本，包括编号
                    "level": title_level,
                    "content": ""
                }
                
                yaml_data["report_order"].append({f"&{title_id}": title_item})
                current_section_items = [{"*": title_id}]
                i += 1
            else:
                # 处理普通文本
                # 跳过占位符文本
                if "【" in text and "】" in text:
                    i += 1
                    continue
                
                # 跳过图片占位符
                if "[此处添加图片]" in text or "[图片]" in text:
                    i += 1
                    continue
                
                # 确定段落所属的章节
                # 查找当前段落属于哪个标题
                section_text = extract_section_text(all_paragraphs, i, title_indices)
                
                if section_text:
                    # 添加文本到当前章节
                    if current_section_items is not None:
                        current_section_items.append({
                            "enable_polishing": True,
                            "text": section_text
                        })
                
                # 跳到下一个标题或段落
                next_title_idx = next((idx for idx in title_indices if idx > i), len(all_paragraphs))
                i = next_title_idx
        
        # 保存最后一个章节
        if current_section_items:
            yaml_data["report_order"].append({"section": current_section_items})
        
        # 处理表格
        for i, table in enumerate(doc.tables):
            if not table.rows:
                continue
            
            # 提取表头
            headers = []
            if table.rows and table.rows[0].cells:
                for cell in table.rows[0].cells:
                    headers.append(normalize_text(cell.text))
            
            # 提取数据
            data = []
            for row_idx in range(1, len(table.rows)):
                row_data = []
                for cell in table.rows[row_idx].cells:
                    row_data.append(normalize_text(cell.text))
                data.append(row_data)
            
            # 查找表格标题
            table_title = find_table_title(doc, i+1)
            
            # 添加表格到YAML
            table_item = {
                "type": "table",
                "table_type": "direct_data",
                "title": table_title or f"表{i+1}",
                "description": f"文档中的表格 {i+1}",
                "headers": headers,
                "data": data
            }
            
            yaml_data["report_order"].append(table_item)
        
        # 保存YAML文件
        with open(yaml_path, 'w', encoding='utf-8') as f:
            yaml.dump(yaml_data, f, default_flow_style=False, allow_unicode=True)
        
        logger.info(f"YAML文件已生成: {yaml_path}")
        return True
    
    except Exception as e:
        logger.exception(f"提取内容时出错: {e}")
        return False

def analyze_document_structure(doc):
    """分析文档结构，识别章节层次和关系"""
    structure = {
        'titles': [],
        'sections': {}
    }
    
    current_level1 = None
    current_level2 = None
    
    for para in doc.paragraphs:
        text = normalize_text(para.text)
        if not text:
            continue
            
        # 识别标题级别
        is_title, level = is_title_line(para, text)
        if is_title:
            clean_title = clean_title_text(text)
            
            if level == 1:
                current_level1 = clean_title
                current_level2 = None
                structure['titles'].append({
                    'text': clean_title,
                    'level': level,
                    'parent': None
                })
                structure['sections'][clean_title] = []
            elif level == 2 and current_level1:
                current_level2 = clean_title
                structure['titles'].append({
                    'text': clean_title,
                    'level': level,
                    'parent': current_level1
                })
                structure['sections'][current_level1].append(clean_title)
            elif level >= 3 and current_level2:
                structure['titles'].append({
                    'text': clean_title,
                    'level': level,
                    'parent': current_level2
                })
    
    return structure

def is_title_line(para, text):
    """判断段落是否是标题行，返回(是否标题, 标题级别)"""
    if not text:
        return False, 0
    
    # 检查标题样式
    if para.style and para.style.name and para.style.name.startswith('Heading'):
        try:
            level = int(para.style.name.replace('Heading ', ''))
            return True, level
        except ValueError:
            # 如果无法提取级别，默认为1级
            return True, 1
    
    # 检查标题格式
    # 一级标题: "1 标题"
    if re.match(r'^\d+\s+\S', text):
        return True, 1
    # 二级标题: "1.1 标题"
    elif re.match(r'^\d+\.\d+\s+\S', text):
        return True, 2
    # 三级标题: "1.1.1 标题"
    elif re.match(r'^\d+\.\d+\.\d+\s+\S', text):
        return True, 3
    # 前言、参考文献等特殊标题
    elif text in ["前言", "参考文献", "附录A"]:
        return True, 1
    
    return False, 0

def clean_title_text(text):
    """清理标题文本，去除编号"""
    # 移除一级标题的编号："1 标题" -> "标题"
    match = re.match(r'^\d+\s+(.*)', text)
    if match:
        return match.group(1)
    
    # 移除二级标题的编号："1.1 标题" -> "标题"
    match = re.match(r'^\d+\.\d+\s+(.*)', text)
    if match:
        return match.group(1)
    
    # 移除三级标题的编号："1.1.1 标题" -> "标题"
    match = re.match(r'^\d+\.\d+\.\d+\s+(.*)', text)
    if match:
        return match.group(1)
    
    return text

def process_list_item(text):
    """处理列表项，返回(是否列表项, 处理后的文本)"""
    # 检查是否是字母列表项："a) 内容"
    match = re.match(r'^([a-z])[)）]\s*(.*)', text)
    if match:
        return True, f"{match.group(1)}) {match.group(2)}"
    
    # 检查是否是数字列表项："1) 内容"
    match = re.match(r'^(\d+)[)）]\s*(.*)', text)
    if match:
        return True, f"{match.group(1)}) {match.group(2)}"
    
    return False, text

def find_table_title(doc, table_number):
    """查找表格标题"""
    for para in doc.paragraphs:
        text = normalize_text(para.text)
        if f"表{table_number}" in text or f"表 {table_number}" in text:
            return text
    
    return f"表{table_number}"

def extract_section_text(all_paragraphs, start_idx, title_indices):
    """提取段落文本，直到下一个标题"""
    # 查找下一个标题的索引
    next_title_idx = next((idx for idx in title_indices if idx > start_idx), len(all_paragraphs))
    
    # 如果当前段落和下一个标题之间没有文本，返回空
    if next_title_idx <= start_idx + 1:
        return ""
    
    # 收集当前段落到下一个标题之间的所有文本
    section_paragraphs = []
    for i in range(start_idx, next_title_idx):
        _, text = all_paragraphs[i]
        
        # 跳过占位符和图片
        if ("【" in text and "】" in text) or "[此处添加图片]" in text or "[图片]" in text:
            continue
            
        section_paragraphs.append(text)
    
    # 合并段落文本
    if section_paragraphs:
        return " ".join(section_paragraphs)
    
    return ""

def main(docx_path=None, yaml_path=None):
    """主函数"""
    print("=" * 80)
    print("直接文本提取工具")
    print("=" * 80)
    print()
    
    # 处理命令行参数
    import sys
    if not docx_path or not yaml_path:
        if len(sys.argv) > 2:
            docx_path = sys.argv[1]
            yaml_path = sys.argv[2]
        else:
            # 默认文件路径
            docx_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求_示例.docx")
            yaml_path = os.path.join(script_dir, "output", "示例文档_直接提取.yaml")
    
    os.makedirs(os.path.dirname(yaml_path), exist_ok=True)
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        print(f"❌ DOCX文件不存在: {docx_path}")
        return False
    
    # 执行提取
    print(f"开始提取: {docx_path} -> {yaml_path}")
    success = extract_docx_to_yaml(docx_path, yaml_path)
    
    if success:
        print(f"\n✅ 提取成功！")
        print(f"YAML文件已保存到: {yaml_path}")
        
        # 打印YAML文件的大小
        if os.path.exists(yaml_path):
            size_kb = os.path.getsize(yaml_path) / 1024
            print(f"YAML文件大小: {size_kb:.2f} KB")
    else:
        print(f"\n❌ 提取失败！")
    
    print("=" * 80)
    
    return success

if __name__ == "__main__":
    main() 